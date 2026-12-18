"""読み取ったファイルから値上げ案件の下書き（一覧の1行分）と自動チェック結果を作るモジュール。

対応する形
- 調達が作る「値上申請書」形式のExcel（ラベル「取引先名」「作成日」「改定理由」などで探す）
- 業者の値上げ明細Excel（見出し「旧単価」「新単価」「数量」「年間影響額」などで列を探す）
- 調達のメール本文（件名・受信日時・「○○千円」・箇条書きの理由）
- 添付のPDF・PowerPoint（期日の記載、「+○○円」、品番の一覧）
"""

import datetime
import math
import re
import statistics
import unicodedata

from readers import norm

THRESHOLD_YEN = 3_000_000  # 展開基準：300万円/年以上
LEAD_DAYS_WARN = 90  # 入手から期日までがこれより短ければ注意

WARN = "要確認"
AI = "AI指摘"  # 生成AIが挙げた確認点（根拠を人が確かめる）
INFO = "参考"

# 見出しの言葉 → 列の種類。上から順に判定する。
COLUMN_KEYWORDS = [
    ("impact", ["年間影響額", "影響額", "影響金額"]),
    ("diff", ["値上額", "値上分", "値上げ額", "値上げ分", "アップ額", "差額"]),
    ("old", ["旧単価", "現単価", "現行単価", "改定前単価", "旧価格", "現行価格"]),
    ("new", ["新単価", "改定単価", "改定後単価", "新価格", "改定後価格"]),
    ("qty", ["年間使用量", "年間数量", "年間使用数", "数量", "使用量"]),
    ("start", ["適用開始日", "適用開始", "適用日", "実施日", "切替日"]),
    ("rate", ["値上げ率", "値上率", "アップ率"]),
    ("customer", ["客先", "納入先", "得意先", "顧客"]),
    ("part", ["品番"]),
    ("name", ["品名", "名称"]),
    ("no", ["no.", "no", "№"]),
]
CORE = ("part", "name", "old", "new", "diff", "qty", "impact")

PART_PREFIX_RE = re.compile(r"\d{6}-[0-9A-Z]{4}")
DEADLINE_KEY = (
    r"(切替時期|切り替え時期|切替日|価格切替|適用開始日|適用開始|適用日|実施日|実施時期|"
    r"改定日|改訂日|改定時期|改訂時期|要求期日|希望日|開始時期)"
)
DEADLINE_RE = re.compile(
    DEADLINE_KEY + r"[^0-9]{0,20}?(20\d{2})\s*[年/.\-]\s*(\d{1,2})(?:\s*[月/.\-]\s*(\d{1,2})\s*日?)?",
    re.S,
)
DATE_IN_NAME_RE = re.compile(r"(20\d{2})[.\-/年](\d{1,2})[.\-/月](\d{1,2})")
PLUS_YEN_RE = re.compile(r"\+\s*([\d,]+(?:\.\d+)?)\s*円")


# ================================================================ 値の変換
def num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = unicodedata.normalize("NFKC", v).replace(",", "").replace("円", "").replace("¥", "").strip()
        try:
            return float(s)
        except ValueError:
            return None
    return None


def to_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    n = num(v)
    if n is not None and 30000 < n < 80000:  # Excelの日付シリアル値
        return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(n))
    if isinstance(v, str):
        return parse_date_text(v)
    return None


def parse_date_text(text):
    t = unicodedata.normalize("NFKC", text)
    m = re.search(r"(20\d{2})\s*[年/.\-]\s*(\d{1,2})\s*[月/.\-]\s*(\d{1,2})", t)
    if m:
        return _safe_date(*m.groups())
    return None


def _safe_date(y, m, d=1):
    try:
        return datetime.date(int(y), int(m), int(d or 1))
    except ValueError:
        return None


def yen(v, digits=0):
    return f"{v:,.{digits}f}"


def k_yen(v):
    return f"{v / 1000:,.0f}千円"


def fmt_price(v):
    return f"{v:,.2f}".rstrip("0").rstrip(".") + "円"


def check(level, title, detail=""):
    return {"level": level, "title": title, "detail": detail}


# ================================================================ 明細表の読み取り
def classify_header(text):
    key = norm(text).lower()
    if not key:
        return None
    for cat, words in COLUMN_KEYWORDS:
        for w in words:
            w = norm(w).lower()
            if cat == "no":
                if key == w:
                    return cat
            elif w in key:
                return cat
    return None


def find_item_table(sheet):
    """品番と単価・数量・影響額の見出しがある行を探し、明細を読み取る。見つからなければ None。"""
    for r in range(1, min(sheet.max_row, 80) + 1):
        row = sheet.row_values(r)
        cols = {}
        for c, v in row:
            if not isinstance(v, str):
                continue
            cat = classify_header(v)
            if cat and cat not in cols:
                cols[cat] = c
        price_like = sum(1 for k in ("old", "new", "diff", "qty", "impact") if k in cols)
        if "part" in cols and price_like >= 3:
            return _read_items(sheet, r, cols)
    return None


def _read_items(sheet, header_row, cols):
    core_max = max(cols[k] for k in CORE if k in cols)
    reason_cols = []
    for c, v in sheet.row_values(header_row):
        if c > core_max and isinstance(v, str) and c not in cols.values():
            if classify_header(v) is None:
                label = re.sub(r"\s+", " ", unicodedata.normalize("NFKC", v)).strip()
                reason_cols.append((c, label))

    items, total, total_row, blank_run = [], None, None, 0
    for r in range(header_row + 1, sheet.max_row + 1):
        vals = sheet.row_values(r)
        if not vals:
            blank_run += 1
            if blank_run >= 5 and items:
                break
            continue
        blank_run = 0
        texts = [norm(v) for _, v in vals if isinstance(v, str)]
        if any("合計" in t or t in ("計", "総計") for t in texts):
            total = num(sheet.get(r, cols["impact"])) if "impact" in cols else None
            total_row = r
            break
        part = sheet.get(r, cols["part"])
        part = str(part).strip() if part is not None else ""
        if not part:
            if "impact" in cols and num(sheet.get(r, cols["impact"])) is not None and items:
                total, total_row = num(sheet.get(r, cols["impact"])), r
                break
            continue
        old = num(sheet.get(r, cols["old"])) if "old" in cols else None
        new = num(sheet.get(r, cols["new"])) if "new" in cols else None
        if old is None and new is None:
            continue
        diff = num(sheet.get(r, cols["diff"])) if "diff" in cols else None
        diff_given = diff is not None
        if diff is None and old is not None and new is not None:
            diff = new - old
        qty = num(sheet.get(r, cols["qty"])) if "qty" in cols else None
        impact = num(sheet.get(r, cols["impact"])) if "impact" in cols else None
        impact_given = impact is not None
        if impact is None and diff is not None and qty is not None:
            impact = diff * qty
        breakdown = {}
        for c, label in reason_cols:
            v = num(sheet.get(r, c))
            if v:
                breakdown[label] = v
        items.append({
            "row": r,
            "part": part,
            "name": str(sheet.get(r, cols["name"]) or "").strip() if "name" in cols else "",
            "old": old,
            "new": new,
            "diff": diff,
            "diff_given": diff_given,
            "qty": qty,
            "impact": impact,
            "impact_given": impact_given,
            "start": to_date(sheet.get(r, cols["start"])) if "start" in cols else None,
            "customer": "",
            "breakdown": breakdown,
        })

    customer_col = cols.get("customer") or _guess_customer_col(sheet, header_row, items, cols, reason_cols)
    if customer_col:
        for it in items:
            v = sheet.get(it["row"], customer_col)
            it["customer"] = str(v).strip() if v is not None else ""

    computed = sum(it["impact"] or 0 for it in items)
    return {
        "sheet": sheet.title,
        "header_row": header_row,
        "cols": cols,
        "reason_cols": [label for _, label in reason_cols],
        "items": items,
        "total": total if total is not None else computed,
        "total_given": total is not None,
        "total_row": total_row,
    }


def _guess_customer_col(sheet, header_row, items, cols, reason_cols):
    """見出しが空欄で、明細行に文字（客先名）が並んでいる列を客先列とみなす。"""
    if not items:
        return None
    used = set(cols.values()) | {c for c, _ in reason_cols}
    for c in range(1, sheet.max_col + 1):
        if c in used or sheet.get(header_row, c) is not None:
            continue
        vals = [sheet.get(it["row"], c) for it in items]
        strs = [v for v in vals if isinstance(v, str) and v.strip() and not PART_PREFIX_RE.search(v)]
        if len(strs) >= max(1, len(items) // 2):
            return c
    return None


# ================================================================ 値上申請書（社内様式）
def is_application(sheet):
    return bool(sheet.find("値上申請書")) or bool(sheet.find("値上げ申請書"))


def parse_application(sheet):
    info = {"sheet": sheet.title, "created": None, "supplier": "", "number": "", "reason": "", "quotes": []}
    for r, c in sheet.find("作成日"):
        info["created"] = parse_date_text(str(sheet.get(r, c))) or to_date(_right_value(sheet, r, c))
        if info["created"]:
            break
    for r, c in sheet.find("取引先名"):
        after = re.split(r"[:：]", str(sheet.get(r, c)), maxsplit=1)
        info["supplier"] = (after[1].strip() if len(after) > 1 else "") or str(_right_value(sheet, r, c) or "").strip()
        if info["supplier"]:
            break
    for r, c in sheet.find("申請書管理"):
        info["number"] = str(_right_value(sheet, r, c) or "").strip()
        break

    starts = sheet.find("改定理由") or sheet.find("値上理由") or sheet.find("値上げ理由")
    if starts:
        start = starts[0][0]
        ends = [r for r, _ in sheet.find("【注") if r > start]
        end = ends[0] if ends else sheet.max_row + 1
        quotes, table_cells = _read_quotes(sheet, start, end)
        info["quotes"] = quotes
        lines = []
        for r in range(start + 1, end):
            parts = [
                str(v).strip() for c, v in sheet.row_values(r)
                if isinstance(v, str) and (r, c) not in table_cells and str(v).strip()
            ]
            if parts:
                lines.append(" ".join(parts))
        info["reason"] = "\n".join(lines)
    return info


def _right_value(sheet, r, c):
    for cc in range(c + 1, sheet.max_col + 1):
        v = sheet.get(r, cc)
        if v is not None:
            return v
    return None


def _read_quotes(sheet, start, end):
    """改定理由欄の中にある相見積の表（品番・価格）を読む。"""
    quotes, table_cells = [], set()
    for r in range(start + 1, end):
        row = sheet.row_values(r)
        part_c = next((c for c, v in row if isinstance(v, str) and norm(v) == "品番"), None)
        price_c = next((c for c, v in row if isinstance(v, str) and ("価格" in norm(v) or "単価" in norm(v))), None)
        if not part_c or not price_c:
            continue
        vendor = ""
        for rr in range(r - 1, start, -1):
            v = sheet.get(rr, part_c)
            if isinstance(v, str) and v.strip():
                vendor = re.sub(r"(様)?(回答|見積|見積書)$", "", v.strip())
                break
        table_cells |= {(r, part_c), (r, price_c)}
        for rr in range(r + 1, end):
            part, price = sheet.get(rr, part_c), num(sheet.get(rr, price_c))
            if part is None or price is None:
                break
            quotes.append({"vendor": vendor, "part": str(part).strip(), "price": price})
            table_cells |= {(rr, part_c), (rr, price_c)}
        break
    return quotes, table_cells


def other_sheet_totals(sheets, skip_title):
    """他のシート（業者の見積明細など）で「合計」行にある年間影響額を探す。"""
    found = []
    for sh in sheets:
        if sh.title == skip_title:
            continue
        best = None
        for r, c in sh.find("合計"):
            for cc, v in sh.row_values(r):
                n = num(v)
                if n is None or isinstance(v, str):
                    continue
                for rr in range(r - 1, max(0, r - 4), -1):
                    head = sh.get(rr, cc)
                    if isinstance(head, str) and "影響額" in norm(head):
                        best = n
        if best is not None:
            found.append((sh.title, best))
    return found


def labeled_prices(sheets, skip_title, label, parts):
    """「現行単価」などのラベルが付いた行から、品番ごとの単価を読む（業者の原価明細シート用）。"""
    out = {}
    for sh in sheets:
        if sh.title == skip_title:
            continue
        for r, c in sh.find(label):
            if norm(sh.get(r, c)) != norm(label):
                continue
            row = sh.row_values(r)
            part = next((str(v).strip() for _, v in row if str(v).strip() in parts), None)
            if not part:
                continue
            for cc, v in row:
                n = num(v)
                if n is None or isinstance(v, str):
                    continue
                for rr in range(r - 1, max(0, r - 12), -1):
                    head = sh.get(rr, cc)
                    if isinstance(head, str):
                        if norm(head) == "単価":
                            out[part] = (sh.title, n)
                        break
    return out


# ================================================================ メール・文章からの読み取り
def clean_subject(subject):
    s = subject or ""
    while True:
        new = re.sub(r"^\s*(fw|fwd|re|転送|返信)\s*[:：]\s*", "", s, flags=re.I)
        if new == s:
            return s.strip()
        s = new


def supplier_from_text(text):
    t = clean_subject(text)
    t = re.sub(r"\.[A-Za-z0-9]+$", "", t)
    m = re.search(r"([^\s_【】\[\]「」:：0-9][^\s_【】\[\]「」:：]*?)(?:様|殿)?(?:の|より|から)?(?:値上|値上げ|価格改定|単価改定)", t)
    return m.group(1) if m else ""


def amount_k_from_text(text):
    t = unicodedata.normalize("NFKC", text or "")
    m = re.search(r"([\d,]+(?:\.\d+)?)\s*千円", t)
    if m:
        return float(m.group(1).replace(",", ""))
    m = re.search(r"([\d,]+(?:\.\d+)?)\s*万円", t)
    if m:
        return float(m.group(1).replace(",", "")) * 10
    return None


def bullets_from_text(text):
    """本文の「・」で始まる箇条書きを理由として拾う。続きの行（金額・品番など）はつなげる。"""
    bullets, current = [], None
    for raw in (text or "").splitlines():
        line = raw.replace("\xa0", " ").strip()
        if not line:
            continue
        if line.startswith(("・", "･", "●", "■", "-", "‐")):
            current = re.sub(r"\s+", " ", line.lstrip("・･●■-‐ ").replace("\u3000", " "))
            bullets.append(current)
        elif current is not None:
            if line.endswith(("。", "ます", "です")) or len(line) > 80:
                current = None
                continue
            bullets[-1] = bullets[-1] + " " + re.sub(r"\s+", " ", line.replace("\u3000", " "))
    return bullets


def deadlines_from_text(text, source):
    out = []
    for m in DEADLINE_RE.finditer(unicodedata.normalize("NFKC", text or "")):
        key, y, mo, d = m.groups()
        dt = _safe_date(y, mo, d)
        if dt:
            label = f"{dt.year}年{dt.month}月" + (f"{dt.day}日" if d else "")
            out.append({"date": dt, "label": label, "source": f"{source}（{key}）"})
    return out


def date_in_filename(name):
    found = [_safe_date(*m.groups()) for m in DATE_IN_NAME_RE.finditer(unicodedata.normalize("NFKC", name))]
    found = [d for d in found if d]
    return found[-1] if found else None


# ================================================================ 自動チェック
def check_table(table, label):
    """明細表1つ分の計算・値上げ率・理由別の加算をチェックする。"""
    out = []
    items = table["items"]

    bad = []
    for it in items:
        o, n, d, q, imp = it["old"], it["new"], it["diff"], it["qty"], it["impact"]
        if it["diff_given"] and o is not None and n is not None and abs(n - o - d) > 0.01 + abs(o) * 0.001:
            bad.append(f"{it['part']}：新単価−旧単価={fmt_price(n - o)} ですが値上額は {fmt_price(d)}")
        if it["impact_given"] and d is not None and q is not None and abs(d * q - imp) > max(1, abs(imp) * 0.001):
            bad.append(f"{it['part']}：値上額×数量={yen(d * q)}円 ですが影響額は {yen(imp)}円")
        if it["breakdown"] and d is not None and abs(sum(it["breakdown"].values()) - d) > 0.01:
            bad.append(f"{it['part']}：理由別の合計 {fmt_price(sum(it['breakdown'].values()))} と値上額 {fmt_price(d)} が不一致")
    if bad:
        out.append(check(WARN, f"{label}：計算が合わない行が{len(bad)}件あります", "\n".join(bad[:10])))

    if table["total_given"]:
        computed = sum(it["impact"] or 0 for it in items)
        if abs(computed - table["total"]) > max(1000, abs(table["total"]) * 0.001):
            out.append(check(WARN, f"{label}：合計欄と明細の合計が一致しません",
                             f"合計欄 {yen(table['total'])}円／明細の合計 {yen(computed)}円"))

    high = [it for it in items if it["old"] and it["diff"] and it["diff"] / it["old"] >= 0.30]
    if high:
        high.sort(key=lambda it: -(it["impact"] or 0))
        lines = [
            f"{it['part']} {it['name']}：{fmt_price(it['old'])}→{fmt_price(it['new'])}"
            f"（+{it['diff'] / it['old'] * 100:.0f}%）年間 {k_yen(it['impact'] or 0)}"
            for it in high[:5]
        ]
        out.append(check(WARN, f"{label}：値上げ率30%以上の品番が{len(high)}件あります", "\n".join(lines)))

    zero_old = [it for it in items if (it["old"] or 0) == 0 and (it["new"] or 0) > 0]
    if zero_old:
        out.append(check(WARN, f"{label}：旧単価0円で新単価だけある品番が{len(zero_old)}件あります（新規品の混在？）",
                         "\n".join(f"{it['part']}：0円→{fmt_price(it['new'])}" for it in zero_old[:5])))

    zero_qty = [it for it in items if it["qty"] is not None and it["qty"] == 0]
    if zero_qty and len(items) >= 5:
        out.append(check(INFO, f"{label}：数量0の品番が{len(zero_qty)}件（全{len(items)}件）あります",
                         "影響額に含まれていません。数量の基準期間（実績か計画か）を調達に確認してください。"))

    for col in table["reason_cols"]:
        out.extend(_check_reason_column(items, col, label))
    return out


def _check_reason_column(items, col, label):
    out = []
    rows = [it for it in items if it["breakdown"].get(col)]
    if not rows:
        return out
    col_impact = sum(it["breakdown"][col] * (it["qty"] or 0) for it in rows)
    percents = [float(x) for x in re.findall(r"(\d+(?:\.\d+)?)\s*%", col)]

    if percents:
        stated = percents[0]
        # 端数の切り上げの影響を避けるため、単価の高い品番から実際の率を見る
        base = 5000 if sum(1 for it in rows if (it["old"] or 0) >= 5000) >= 3 else 1000
        sample = [it["breakdown"][col] / it["old"] for it in rows if (it["old"] or 0) >= base]
        if len(sample) >= 3:
            actual = statistics.median(sample) * 100
            if abs(actual - stated) >= 0.03:
                detail = f"見出しは{stated}%ですが、単価{base:,}円以上の品番で実際に使われている率は約{actual:.2f}%です。"
                if len(percents) >= 3:
                    compound = (math.prod(1 + p / 100 for p in percents[1:]) - 1) * 100
                    if abs(compound - actual) < 0.03:
                        detail += f"各年度の率（{'、'.join(f'{p}%' for p in percents[1:])}）を掛け合わせた値 {compound:.2f}% と一致します。"
                normal = [it for it in rows if not it["old"] or it["breakdown"][col] <= it["old"] * actual / 100 * 3]
                excess = sum(it["breakdown"][col] * (it["qty"] or 0) for it in normal) * (1 - stated / actual)
                detail += f"見出しどおりの率との差は年間約{excess / 1000:,.0f}千円です。"
                out.append(check(WARN, f"「{col}」の率が見出しと違います", detail))
        over = [
            it for it in rows
            if it["old"] and it["breakdown"][col] > it["old"] * stated / 100 * 3
            and it["breakdown"][col] - it["old"] * stated / 100 > 10
        ]
        if over:
            lines = [
                f"{it['part']}：単価{fmt_price(it['old'])}に対し {fmt_price(it['breakdown'][col])}"
                f"（{it['breakdown'][col] / it['old'] * 100:.0f}%、{stated}%なら約{it['old'] * stated / 100:,.0f}円）"
                for it in over[:6]
            ]
            impact = sum(it["impact"] or 0 for it in over)
            out.append(check(WARN, f"「{col}」の欄に、率を大きく超える金額が{len(over)}品番あります（影響額 計{k_yen(impact)}）",
                             "\n".join(lines)))
        small = [it for it in rows if it["old"] and it["old"] < 100 and it["breakdown"][col] / it["old"] > stated / 100 * 2]
        if small:
            min_add = min(it["breakdown"][col] for it in small)
            ex = min(small, key=lambda it: it["old"])
            out.append(check(INFO, f"「{col}」：単価100円未満の{len(small)}品番は、率ではなく最低{fmt_price(min_add)}が加算されています",
                             f"例：{ex['part']} {fmt_price(ex['old'])}→+{fmt_price(ex['breakdown'][col])}"
                             f"（+{ex['breakdown'][col] / ex['old'] * 100:.0f}%）"))
    else:
        values = sorted({it["breakdown"][col] for it in rows})
        if len(rows) >= 5 and len(values) <= 2:
            rates = [it["breakdown"][col] / it["old"] * 100 for it in rows if it["old"]]
            rate_txt = f"この理由だけで値上げ率は{min(rates):.0f}%〜{max(rates):.0f}%になります。" if rates else ""
            out.append(check(WARN, f"「{col}」は単価に関係なく一律 +{'／+'.join(fmt_price(v) for v in values)}（{len(rows)}品番）です",
                             rate_txt + "一律の金額にしている根拠（原価明細など）を調達に確認してください。"))
    return out


def column_tokens(col):
    """理由の列見出しを、本文と照らし合わせるための言葉に分ける（例：「鉛フリー」「東広工業移管」）。"""
    return [
        norm(tok) for tok in re.split(r"[()（）\n/、,・\s]|適正価格化", unicodedata.normalize("NFKC", col))
        if len(norm(tok)) >= 3 and not re.search(r"\d", tok)
    ]


def _related_column(context, column_values):
    """金額の手前の文章に、どの理由の列の言葉が一番近くに出てくるかで列を決める。"""
    ctx = norm(context)
    best, best_pos = None, -1
    for col in column_values:
        for tok in column_tokens(col):
            pos = ctx.rfind(tok)
            if pos > best_pos:
                best, best_pos = col, pos
    return best


def check_amounts_in_text(text, source, known_values, column_values=None):
    """メールや資料に書かれた「+○○円」が、明細の金額に実際にあるかを確かめる。

    column_values（理由の列 → その列の加算額）があれば、記載の前後から列を特定し、
    一番近い金額をその列の中から示す。
    """
    out = []
    t = unicodedata.normalize("NFKC", text or "")
    seen = set()
    for m in PLUS_YEN_RE.finditer(t):
        amount = float(m.group(1).replace(",", ""))
        if amount in seen:
            continue
        seen.add(amount)
        if any(abs(amount - v) < 0.5 for v in known_values):
            continue
        col = _related_column(t[max(0, m.start() - 400):m.start()], column_values or {})
        pool = (column_values or {}).get(col) or known_values
        nearest = min(pool, key=lambda v: abs(v - amount)) if pool else None
        context = t[max(0, m.start() - 25):m.end()].replace("\n", " ").strip()
        detail = f"記載箇所：…{context}"
        if nearest is not None:
            where = f"「{col}」の列で" if col else "明細で"
            detail += f"\n{where}一番近い金額：+{fmt_price(nearest)}"
        out.append(check(WARN, f"{source}の「+{fmt_price(amount)}」が明細の金額に見当たりません", detail))
    return out


def check_doc_coverage(tables, docs):
    """理由の見出しに関係する資料（PDF・PowerPoint）に載っていない品番にも加算されていないかを確かめる。"""
    out = []
    for table in tables:
        for col in table["reason_cols"]:
            tokens = column_tokens(col)
            for doc in docs:
                haystack = norm(doc["name"] + doc["text"])
                if not tokens or not any(tok in haystack for tok in tokens):
                    continue
                doc_parts = set(PART_PREFIX_RE.findall(unicodedata.normalize("NFKC", doc["text"])))
                if not doc_parts:
                    continue
                rows = [it for it in table["items"] if it["breakdown"].get(col)]
                missing = [it for it in rows if it["part"][:11] not in doc_parts]
                if missing:
                    impact = sum(it["impact"] or 0 for it in missing)
                    ex = "、".join(it["part"] for it in missing[:6])
                    out.append(check(
                        WARN,
                        f"「{col}」：資料（{doc['name']}）に載っていない{len(missing)}品番にも加算されています",
                        f"資料に載っている品番は{len(doc_parts)}種類、加算されている品番は{len(rows)}件。"
                        f"資料にない品番の影響額 計{k_yen(impact)}。\n例：{ex}",
                    ))
    return out


# ================================================================ 案件としてまとめる
def analyze(read_results, today=None):
    today = today or datetime.date.today()
    mails = [r for r in read_results if r["kind"] == "mail" and not r["error"]]
    excels = [r for r in read_results if r["kind"] == "excel" and not r["error"]]
    docs = [
        {"name": r["name"], "text": r["text"]}
        for r in read_results if r["kind"] in ("pdf", "pptx", "text") and r.get("text")
    ]

    case = {
        "received": None, "supplier": "", "impact_k": None, "reasons": "", "deadline": None,
        "deadline_label": "", "customers": "", "sources": {}, "checks": [], "tables": [],
        "applications": [], "deadline_candidates": [], "files": [r["name"] for r in read_results],
        "file_errors": [(r["name"], r["error"]) for r in read_results if r["error"]],
    }
    checks = []

    # ---- Excel
    for ex in excels:
        for sh in ex["sheets"]:
            table = find_item_table(sh)
            if is_application(sh):
                app = parse_application(sh)
                app["file"] = ex["name"]
                app["table"] = table
                case["applications"].append(app)
                checks.extend(_check_application(app, ex))
            elif table and table["items"]:
                table["file"] = ex["name"]
                case["tables"].append(table)
    for app in case["applications"]:
        if app["table"]:
            case["tables"].insert(0, {**app["table"], "file": app["file"], "is_application": True})
    for table in case["tables"]:
        label = f"{table['file']}［{table['sheet']}］"
        checks.extend(check_table(table, label))

    # ---- 一覧の項目
    mail = mails[0]["mail"] if mails else None
    if mail and mail["received"]:
        case["received"] = mail["received"].date()
        case["sources"]["received"] = f"メールの受信日時（{mail['received']:%Y/%m/%d %H:%M}）"
    elif case["applications"] and case["applications"][0]["created"]:
        case["received"] = case["applications"][0]["created"]
        case["sources"]["received"] = "申請書の作成日"

    supplier_candidates = []
    for app in case["applications"]:
        if app["supplier"]:
            supplier_candidates.append((app["supplier"], "申請書の取引先名"))
    if mail:
        s = supplier_from_text(mail["subject"])
        if s:
            supplier_candidates.append((s, "メールの件名"))
    for r in read_results:
        s = supplier_from_text(r["name"])
        if s:
            supplier_candidates.append((s, f"ファイル名（{r['name']}）"))
    if supplier_candidates:
        case["supplier"], case["sources"]["supplier"] = supplier_candidates[0]

    table_total = None
    if case["tables"]:
        main = case["tables"][0]
        table_total = main["total"]
        case["impact_k"] = round(table_total / 1000)
        where = "申請書の合計影響額" if main.get("is_application") else f"明細の年間影響額の合計（{main['file']}）"
        case["sources"]["impact"] = where
    mail_k = amount_k_from_text(mail["body"]) if mail else None
    if case["impact_k"] is None and mail_k is not None:
        case["impact_k"] = round(mail_k)
        case["sources"]["impact"] = "メール本文"
    if mail_k is not None and table_total is not None and abs(mail_k - table_total / 1000) > 1:
        checks.append(check(WARN, "メール本文の影響額と明細の合計が一致しません",
                            f"メール：{mail_k:,.0f}千円／明細：{table_total / 1000:,.0f}千円"))

    bullets = bullets_from_text(mail["body"]) if mail else []
    if bullets:
        case["reasons"] = "\n".join(f"・{b}" for b in bullets)
        case["sources"]["reasons"] = "メール本文の箇条書き"
    elif case["applications"] and case["applications"][0]["reason"]:
        case["reasons"] = case["applications"][0]["reason"]
        case["sources"]["reasons"] = "申請書の改定理由欄"
    elif case["tables"] and case["tables"][0]["reason_cols"]:
        case["reasons"] = "\n".join(f"・{c}" for c in case["tables"][0]["reason_cols"])
        case["sources"]["reasons"] = "明細の理由別の列見出し"

    # 期日：申請書の適用開始日 → 本文・資料の「切替時期」など
    cands = []
    for table in case["tables"]:
        starts = sorted({it["start"] for it in table["items"] if it["start"]})
        if starts:
            cands.append({"date": starts[0], "label": f"{starts[0]:%Y/%m/%d}", "source": f"{table['file']} の適用開始日"})
    if mail:
        cands += deadlines_from_text(mail["body"], "メール本文")
    for doc in docs:
        cands += deadlines_from_text(doc["text"], doc["name"])
    case["deadline_candidates"] = cands
    if cands:
        first = min(cands, key=lambda c: c["date"])
        case["deadline"], case["deadline_label"] = first["date"], first["label"]
        case["sources"]["deadline"] = first["source"]
        if not first["source"].endswith("の適用開始日") and len(bullets) > 1:
            checks.append(check(
                INFO, "期日は一部の資料にしか書かれていません",
                f"{first['label']} は {first['source']} の記載です。他の理由の期日は調達に確認してください。",
            ))
        others = [c for c in cands if c is not first]
        if others:
            case["sources"]["deadline"] += "（他の候補：" + "、".join(f"{c['label']} {c['source']}" for c in others) + "）"
    else:
        checks.append(check(WARN, "改訂要求期日が見つかりません", "調達に、いつから値上げを求められているかを確認してください。"))

    customers = {}
    for table in case["tables"][:1]:
        for it in table["items"]:
            if it["customer"]:
                customers[it["customer"]] = customers.get(it["customer"], 0) + (it["impact"] or 0)
    if customers:
        case["customers"] = " / ".join(f"{k} {v / 1000:,.0f}千円" for k, v in sorted(customers.items(), key=lambda x: -x[1]))

    # ---- 文章と明細の照らし合わせ
    column_values, known = {}, set()
    for table in case["tables"]:
        for it in table["items"]:
            for col, v in it["breakdown"].items():
                column_values.setdefault(col, set()).add(v)
                known.add(v)
            if it["diff"]:
                known.add(it["diff"])
    if any(t["reason_cols"] for t in case["tables"]):
        if mail:
            checks.extend(check_amounts_in_text(mail["body"], "メール本文", known, column_values))
        for doc in docs:
            checks.extend(check_amounts_in_text(doc["text"], doc["name"], known, column_values))
        checks.extend(check_doc_coverage(case["tables"], docs))

    if case["deadline"] and case["received"]:
        days = (case["deadline"] - case["received"]).days
        if days < LEAD_DAYS_WARN:
            checks.append(check(
                WARN,
                f"入手から期日まで{days}日しかありません" if days >= 0 else f"入手した時点で期日を{-days}日過ぎています",
                f"入手日 {case['received']:%Y/%m/%d}／期日 {case['deadline_label']}。客先に申請する準備期間が足りません。"
                "調達がいつ業者から申し入れを受けたかも確認してください。",
            ))

    visual = [r["name"] for r in read_results if r["kind"] == "image" or r.get("scanned")]
    if visual:
        checks.append(check(INFO, "文字として読めない資料があります（スキャンしたPDF・画像）",
                            "「AIで読み取る」を使うか、手入力してください：" + "、".join(visual)))

    if table_total is not None and table_total < THRESHOLD_YEN:
        checks.append(check(INFO, "年間影響額が300万円未満です（展開基準の対象外）", f"合計 {k_yen(table_total)}"))

    case["checks"] = sorted(checks, key=lambda c: 0 if c["level"] == WARN else 1)
    return case


def _check_application(app, ex):
    out = []
    table = app["table"]
    created = app["created"]
    name_date = date_in_filename(ex["name"])
    if created and name_date and created != name_date:
        out.append(check(WARN, "ファイル名の日付と申請書の作成日が違います",
                         f"ファイル名：{name_date:%Y/%m/%d}／作成日：{created:%Y/%m/%d}。どちらが正しいか確認してください。"))
    if not table:
        out.append(check(WARN, "申請書の品番表を読み取れませんでした", "見出し（品番・現単価・新単価・年間影響額）を確認してください。"))
        return out
    items = {it["part"]: it for it in table["items"]}

    for q in app["quotes"]:
        it = items.get(q["part"])
        if it and it["new"] is not None and q["price"] < it["new"]:
            out.append(check(
                WARN, f"相見積（{q['vendor'] or '他社'}）のほうが安い品番があります",
                f"{q['part']}：新単価 {fmt_price(it['new'])} ＞ 相見積 {fmt_price(q['price'])}"
                f"（年間 {yen(it['qty'] or 0)}個）。「相見積の結果、妥当」という判断と合いません。",
            ))

    for title, total in other_sheet_totals(ex["sheets"], app["sheet"]):
        if abs(total - table["total"]) > 1000:
            out.append(check(
                WARN, f"申請書の影響額と、業者明細［{title}］の合計が一致しません",
                f"申請書 {k_yen(table['total'])}／業者明細 {k_yen(total)}（差 {k_yen(table['total'] - total)}）",
            ))

    current = labeled_prices(ex["sheets"], app["sheet"], "現行単価", set(items))
    diffs = [
        (p, items[p], price) for p, (_t, price) in current.items()
        if items[p]["old"] is not None and abs(items[p]["old"] - price) > max(0.01, price * 0.005)
    ]
    if diffs:
        unexplained = sum((price - it["old"]) * (it["qty"] or 0) for _p, it, price in diffs)
        lines = [f"{p}：申請書 {fmt_price(it['old'])}／業者明細 {fmt_price(price)}" for p, it, price in diffs]
        out.append(check(
            WARN, "申請書の現単価と、業者明細の現行単価が違います",
            "\n".join(lines) + f"\n業者明細は高い現行単価を前提にしているため、値上額のうち年間約{k_yen(unexplained)}は明細で説明されていません。",
        ))
    return out
