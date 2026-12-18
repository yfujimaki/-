"""値上げ案件の一覧をローカルのSQLiteに保存し、Excelに出力するモジュール。

原本ファイルは data/files/<案件番号>/ に保存する。data/ はGitの管理対象外。
"""

import datetime
import io
import json
import os
import shutil
import sqlite3

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.path.join(DATA_DIR, "cases.db")
FILES_DIR = os.path.join(DATA_DIR, "files")

STATUSES = ["未確認", "調達に確認中", "交渉中", "客先申請準備", "決着"]

SCHEMA = """
CREATE TABLE IF NOT EXISTS cases (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    created_at TEXT NOT NULL,
    received_date TEXT NOT NULL DEFAULT '',
    supplier TEXT NOT NULL DEFAULT '',
    impact_k INTEGER,
    reasons TEXT NOT NULL DEFAULT '',
    deadline TEXT NOT NULL DEFAULT '',
    customers TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT '未確認',
    sales_points TEXT NOT NULL DEFAULT '',
    procurement_answer TEXT NOT NULL DEFAULT '',
    files_json TEXT NOT NULL DEFAULT '[]',
    checks_json TEXT NOT NULL DEFAULT '[]'
);
"""

EDITABLE = (
    "received_date", "supplier", "impact_k", "reasons", "deadline", "customers",
    "status", "sales_points", "procurement_answer",
)


def _conn(db_path):
    os.makedirs(os.path.dirname(db_path), exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.executescript(SCHEMA)
    return conn


def _safe_name(name):
    keep = "".join(ch if ch not in '\\/:*?"<>|' else "_" for ch in name).strip()
    return keep or "file"


def add_case(fields, files, checks=(), db_path=DB_PATH, files_dir=FILES_DIR):
    """案件を1件登録し、原本ファイルを保存する。登録した案件番号を返す。"""
    with _conn(db_path) as conn:
        cur = conn.execute(
            "INSERT INTO cases (created_at, checks_json) VALUES (?, ?)",
            (datetime.datetime.now().isoformat(timespec="seconds"), json.dumps(list(checks), ensure_ascii=False)),
        )
        case_id = cur.lastrowid
    folder = os.path.join(files_dir, str(case_id))
    os.makedirs(folder, exist_ok=True)
    saved = []
    for name, data in files:
        path = os.path.join(folder, _safe_name(name))
        with open(path, "wb") as f:
            f.write(data)
        saved.append(os.path.basename(path))
    update_case(case_id, {**fields, "files_json": json.dumps(saved, ensure_ascii=False)}, db_path=db_path)
    return case_id


def update_case(case_id, fields, db_path=DB_PATH):
    allowed = {k: v for k, v in fields.items() if k in EDITABLE + ("files_json",)}
    if not allowed:
        return
    sets = ", ".join(f"{k} = ?" for k in allowed)
    with _conn(db_path) as conn:
        conn.execute(f"UPDATE cases SET {sets} WHERE id = ?", (*allowed.values(), case_id))


def delete_case(case_id, db_path=DB_PATH, files_dir=FILES_DIR):
    with _conn(db_path) as conn:
        conn.execute("DELETE FROM cases WHERE id = ?", (case_id,))
    shutil.rmtree(os.path.join(files_dir, str(case_id)), ignore_errors=True)


def list_cases(db_path=DB_PATH):
    with _conn(db_path) as conn:
        rows = conn.execute("SELECT * FROM cases ORDER BY received_date DESC, id DESC").fetchall()
    out = []
    for row in rows:
        d = dict(row)
        d["files"] = json.loads(d.pop("files_json") or "[]")
        d["checks"] = json.loads(d.pop("checks_json") or "[]")
        out.append(d)
    return out


def file_path(case_id, name, files_dir=FILES_DIR):
    return os.path.join(files_dir, str(case_id), name)


EXPORT_COLUMNS = [
    ("id", "No.", 6),
    ("received_date", "情報入手日", 12),
    ("supplier", "業者名", 18),
    ("impact_k", "インパクト（千円/年）", 14),
    ("reasons", "理由", 48),
    ("deadline", "改訂要求期日", 13),
    ("customers", "客先別影響", 24),
    ("status", "ステータス", 13),
    ("sales_points", "営業指摘事項", 60),
    ("procurement_answer", "調達回答", 40),
    ("files", "原本ファイル", 36),
]


def export_xlsx(cases):
    """一覧をExcelファイル（バイト列）にする。"""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "値上情報一覧"
    head_fill = PatternFill("solid", fgColor="1F4E78")
    for i, (_key, label, width) in enumerate(EXPORT_COLUMNS, start=1):
        cell = ws.cell(row=1, column=i, value=label)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = width
    for r, case in enumerate(cases, start=2):
        for i, (key, _label, _w) in enumerate(EXPORT_COLUMNS, start=1):
            value = case.get(key)
            if key == "files":
                value = "\n".join(value or [])
            cell = ws.cell(row=r, column=i, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if key == "impact_k":
                cell.number_format = "#,##0"
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
