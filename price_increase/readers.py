"""取り込んだファイル（メール・Excel・PDF・PowerPoint・テキスト）を読み取るモジュール。

ここでは「ファイルから文字や表を取り出す」ことだけを行い、
値上げ情報としての解釈は analyzer.py が担当する。
"""

import datetime
import email
import email.policy
import io
import re
import struct
import unicodedata

JST = datetime.timezone(datetime.timedelta(hours=9))

EXCEL_EXT = (".xlsx", ".xlsm")
IMAGE_EXT = (".png", ".jpg", ".jpeg", ".gif", ".webp")
SUPPORTED_EXT = (".msg", ".eml", ".pdf", ".pptx", ".txt") + EXCEL_EXT + IMAGE_EXT


def norm(value):
    """表記ゆれを吸収した比較用文字列（全角半角・空白の違いを無視）。"""
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    return re.sub(r"\s+", "", text)


def ext_of(name):
    return ("." + name.rsplit(".", 1)[-1]).lower() if "." in name else ""


# ---------------------------------------------------------------- メール
def read_msg(data):
    """Outlook の .msg を読み、件名・差出人・日時・本文・添付を返す。"""
    import olefile

    ole = olefile.OleFileIO(io.BytesIO(data))

    def text(prefix):
        for suffix, enc in (("001F", "utf-16-le"), ("001E", "cp932")):
            path = prefix + suffix
            if ole.exists(path):
                return ole.openstream(path).read().decode(enc, "replace").rstrip("\x00")
        return ""

    body = text("__substg1.0_1000")
    if not body.strip() and ole.exists("__substg1.0_10130102"):
        html = ole.openstream("__substg1.0_10130102").read().decode("utf-8", "replace")
        body = _html_to_text(html)

    received = None
    if ole.exists("__properties_version1.0"):
        raw = ole.openstream("__properties_version1.0").read()
        found = {}
        for i in range(32, len(raw) - 15, 16):
            tag, _flags, val = struct.unpack("<IIQ", raw[i:i + 16])
            if tag in (0x0E060040, 0x00390040) and val:
                found[tag] = val
        val = found.get(0x0E060040) or found.get(0x00390040)
        if val:
            utc = datetime.datetime(1601, 1, 1, tzinfo=datetime.timezone.utc)
            received = (utc + datetime.timedelta(microseconds=val // 10)).astimezone(JST)

    attachments = []
    attach_dirs = sorted({e[0] for e in ole.listdir() if e[0].startswith("__attach_version1.0_")})
    for d in attach_dirs:
        name = text(d + "/__substg1.0_3707") or text(d + "/__substg1.0_3704") or d
        path = d + "/__substg1.0_37010102"
        if ole.exists(path):
            attachments.append((name, ole.openstream(path).read()))
    ole.close()
    return {
        "subject": text("__substg1.0_0037"),
        "sender": text("__substg1.0_0C1A"),
        "received": received,
        "body": body,
        "attachments": attachments,
    }


def read_eml(data):
    """.eml（標準のメール形式）を読む。"""
    msg = email.message_from_bytes(data, policy=email.policy.default)
    received = None
    if msg["Date"]:
        try:
            received = email.utils.parsedate_to_datetime(msg["Date"]).astimezone(JST)
        except (TypeError, ValueError):
            received = None
    body_part = msg.get_body(preferencelist=("plain", "html"))
    body = body_part.get_content() if body_part else ""
    if body_part is not None and body_part.get_content_type() == "text/html":
        body = _html_to_text(body)
    attachments = [
        (part.get_filename(), part.get_payload(decode=True))
        for part in msg.iter_attachments()
        if part.get_filename()
    ]
    return {
        "subject": str(msg["Subject"] or ""),
        "sender": str(msg["From"] or ""),
        "received": received,
        "body": body,
        "attachments": attachments,
    }


def _html_to_text(html):
    html = re.sub(r"(?is)<(script|style).*?</\1>", "", html)
    html = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>", "\n", html)
    text = re.sub(r"<[^>]+>", "", html)
    return re.sub(r"&nbsp;", " ", text)


# ---------------------------------------------------------------- PDF / PowerPoint
def read_pdf_text(data):
    import pdfplumber

    with pdfplumber.open(io.BytesIO(data)) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages)


def read_pptx_text(data):
    import pptx

    pres = pptx.Presentation(io.BytesIO(data))
    lines = []
    for slide in pres.slides:
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                lines.append(shape.text_frame.text)
            if getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    lines.append(" | ".join(cell.text for cell in row.cells))
    return "\n".join(lines)


# ---------------------------------------------------------------- Excel
class Sheet:
    """Excelシート1枚を (行, 列) -> 値 の形で持つ。行・列は1始まり。"""

    def __init__(self, title, cells, max_row, max_col):
        self.title = title
        self.cells = cells
        self.max_row = max_row
        self.max_col = max_col

    def get(self, r, c):
        return self.cells.get((r, c))

    def row_values(self, r):
        return [(c, self.cells[(r, c)]) for c in range(1, self.max_col + 1) if (r, c) in self.cells]

    def find(self, keyword):
        """正規化した文字列に keyword を含むセルの (行, 列) を上から順に返す。"""
        key = norm(keyword)
        return [
            (r, c)
            for (r, c), v in sorted(self.cells.items())
            if isinstance(v, str) and key in norm(v)
        ]


def read_workbook(data):
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    sheets = []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        cells = {}
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if v is None or (isinstance(v, str) and not v.strip()):
                    continue
                cells[(cell.row, cell.column)] = v
        sheets.append(Sheet(ws.title, cells, ws.max_row, ws.max_column))
    return sheets


# ---------------------------------------------------------------- まとめて読む
def read_files(files):
    """[(ファイル名, バイト列)] を読み、種類ごとの読み取り結果のリストを返す。

    メールの添付ファイルは取り出して同じリストに加える（source に元メール名を入れる）。
    """
    results = []
    queue = [(name, data, None) for name, data in files]
    while queue:
        name, data, parent = queue.pop(0)
        ext = ext_of(name)
        item = {"name": name, "ext": ext, "data": data, "parent": parent, "error": None}
        try:
            if ext == ".msg":
                item["kind"] = "mail"
                item["mail"] = read_msg(data)
            elif ext == ".eml":
                item["kind"] = "mail"
                item["mail"] = read_eml(data)
            elif ext in EXCEL_EXT:
                item["kind"] = "excel"
                item["sheets"] = read_workbook(data)
            elif ext == ".pdf":
                item["kind"] = "pdf"
                item["text"] = read_pdf_text(data)
                if not item["text"].strip():
                    item["scanned"] = True
            elif ext == ".pptx":
                item["kind"] = "pptx"
                item["text"] = read_pptx_text(data)
            elif ext in IMAGE_EXT:
                item["kind"] = "image"
                item["error"] = None  # 画像は規則では読めない。AIで読み取る
            elif ext == ".txt":
                item["kind"] = "text"
                item["text"] = _decode_text(data)
            elif ext == ".xls":
                item["kind"] = "unsupported"
                item["error"] = "古いExcel形式（.xls）は読めません。Excelで開いて .xlsx で保存し直してください。"
            else:
                item["kind"] = "unsupported"
                item["error"] = "この形式は読み取りに対応していません（原本として保存のみ）。"
        except Exception as exc:  # 壊れたファイルなどでも他のファイルの処理は続ける
            item["kind"] = item.get("kind", "unsupported")
            item["error"] = f"読み取りに失敗しました: {exc}"
        results.append(item)
        if item.get("kind") == "mail" and not item["error"]:
            for att_name, att_data in item["mail"]["attachments"]:
                queue.append((att_name, att_data, name))
    return results


def _decode_text(data):
    for enc in ("utf-8-sig", "cp932"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", "replace")
