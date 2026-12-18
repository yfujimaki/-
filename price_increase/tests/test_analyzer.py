"""架空のデータで作ったファイルを使い、読み取りと自動チェックを確かめるテスト。

実際の業者資料はリポジトリに入れない（機密のため）。
"""

import datetime
import io
import os
import sys
from email.message import EmailMessage

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import analyzer  # noqa: E402
import readers  # noqa: E402
import store  # noqa: E402


def xlsx_bytes(build):
    wb = openpyxl.Workbook()
    build(wb)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def application_book(wb):
    ws = wb.active
    ws.title = "申請書"
    ws["B1"] = "　値　上　申　請　書"
    ws["H1"] = "作成日 ：2026年　12月　2日"
    ws["B4"] = " 取引先名："
    ws["C4"] = "㈱テスト製作所"
    for c, v in zip("ABCDFGHIJL", ["No.", "品番", "名称", "現単価", "新単価", "値上分", "年間使用量", "年間影響額", "適用開始日", "値上げ率"]):
        ws[f"{c}7"] = v
    rows = [
        ("111111-000001", 48.3, 59.64, 92772, "客先A"),
        ("222222-000002", 50.55, 62.4, 469665, "客先A"),
        ("333333-000003", 43.44, 55.73, 3068, "客先B"),
    ]
    for i, (part, old, new, qty, cust) in enumerate(rows, start=8):
        ws[f"A{i}"] = i - 7
        ws[f"B{i}"] = part
        ws[f"C{i}"] = "ジョイント"
        ws[f"D{i}"] = old
        ws[f"F{i}"] = new
        ws[f"G{i}"] = new - old
        ws[f"H{i}"] = qty
        ws[f"I{i}"] = (new - old) * qty
        ws[f"J{i}"] = 46388  # 2027/1/1 のシリアル値
        ws[f"K{i}"] = cust
        ws[f"L{i}"] = (new - old) / old
    ws["F11"] = "合計数量・影響額（年）"
    ws["I11"] = sum((n - o) * q for _p, o, n, q, _c in rows)
    ws["A13"] = "【改定理由】"
    ws["B14"] = "材料費と加工費の高騰による値上げです。"
    ws["B20"] = "他社工業回答"
    ws["B21"] = "品番"
    ws["C21"] = "価格"
    ws["B22"] = "222222-000002"
    ws["C22"] = 61
    ws["A27"] = "【注　　意】"
    detail = wb.create_sheet("Sheet1")
    detail["R4"] = "単価"
    detail["B5"] = "111111-000001"
    detail["R5"] = 51.35
    detail["S5"] = "現行単価"
    detail["D32"] = "年間数量"
    detail["E32"] = "年間影響額"
    detail["C33"] = "合計"
    detail["E33"] = 4_835_872


def vendor_book(wb):
    ws = wb.active
    ws.title = "値上げ明細"
    head = ["No.", "ニチロ様品番", "取扱い品番", "品名", "旧単価", "新単価", "値上額", "数量", "年間影響額", None,
            "労務費4.67％\n（24年度1.73％、25年度1.24％＋26年度1.7%）", "移管品\n適正価格化"]
    for c, v in enumerate(head, start=1):
        if v:
            ws.cell(3, c, v)
    rows = []
    for i in range(6):  # 労務費のみ（実際は年度の率を掛け合わせた4.75%）
        old = 6000 + i * 500
        rows.append((f"27{i:04d}-0040P2", old, round(old * 0.0475), 0, 100))
    for i in range(6):  # 移管品：一律+520円
        old = 400 + i * 50
        rows.append((f"67{i:04d}-109002", old, round(old * 0.0475), 520, 10))
    rows.append(("679999-109002", 0, 0, 0, 0))
    for r, (part, old, labor, move, qty) in enumerate(rows, start=4):
        new = old + labor + move if old else 1069
        values = [r - 3, part, "X", "フィルタ", old, new, new - old, qty, (new - old) * qty, None, labor or None, move or None]
        for c, v in enumerate(values, start=1):
            if v is not None:
                ws.cell(r, c, v)


def read_case(files):
    return analyzer.analyze(readers.read_files(files))


def titles(case):
    return [c["title"] for c in case["checks"]]


def test_application_fields_and_checks():
    name = "2026-値上申請-001テスト製作所2026.11.2.xlsx"
    case = read_case([(name, xlsx_bytes(application_book))])
    assert case["supplier"] == "㈱テスト製作所"
    assert case["received"] == datetime.date(2026, 12, 2)
    assert case["deadline"] == datetime.date(2027, 1, 1)
    assert case["impact_k"] == round((11.34 * 92772 + 11.85 * 469665 + 12.29 * 3068) / 1000)
    assert case["customers"].startswith("客先A")
    assert "材料費と加工費" in case["reasons"]
    t = titles(case)
    assert "ファイル名の日付と申請書の作成日が違います" in t
    assert any(x.startswith("相見積（他社工業）のほうが安い") for x in t)
    assert any("業者明細［Sheet1］の合計が一致しません" in x for x in t)
    assert "申請書の現単価と、業者明細の現行単価が違います" in t
    assert "入手から期日まで30日しかありません" in t


def test_vendor_table_checks():
    case = read_case([("サンプル濾器値上資料.xlsx", xlsx_bytes(vendor_book))])
    assert case["supplier"] == "サンプル濾器"
    table = case["tables"][0]
    assert len(table["items"]) == 13
    assert table["reason_cols"][1] == "移管品 適正価格化"
    t = titles(case)
    labor_rate = next(c for c in case["checks"] if "の率が見出しと違います" in c["title"])
    assert "4.74%" in labor_rate["detail"]  # 各年度の率を掛け合わせた値と一致すると説明する
    assert any("一律 +520円（6品番）" in x for x in t)
    assert any("旧単価0円で新単価だけある品番が1件" in x for x in t)
    assert "改訂要求期日が見つかりません" in t


def make_eml(body, attachments):
    msg = EmailMessage()
    msg["Subject"] = "FW: サンプル濾器の値上申請資料"
    msg["From"] = "procurement@example.com"
    msg["Date"] = "Thu, 17 Dec 2026 09:28:00 +0900"
    msg.set_content(body)
    for name, data in attachments:
        msg.add_attachment(data, maintype="application", subtype="octet-stream", filename=name)
    return msg.as_bytes()


def test_mail_with_attachments():
    body = (
        "お疲れ様です。\n\n年間影響額は 99千円/年となります。\n\n"
        "・労務費\n\n・移管品 適正価格化\n\n　+530円\n\n"
        "価格切替時期は2026年12月です。\n\n取り急ぎご連絡いたします。\n"
    )
    eml = make_eml(body, [("明細.xlsx", xlsx_bytes(vendor_book))])
    case = read_case([("mail.eml", eml)])
    assert case["received"] == datetime.date(2026, 12, 17)
    assert case["supplier"] == "サンプル濾器"
    assert case["reasons"].splitlines() == ["・労務費", "・移管品 適正価格化 +530円"]
    assert case["deadline"] == datetime.date(2026, 12, 1)
    t = titles(case)
    assert "メール本文の影響額と明細の合計が一致しません" in t
    miss = next(c for c in case["checks"] if "「+530円」が明細の金額に見当たりません" in c["title"])
    assert "「移管品 適正価格化」の列で一番近い金額：+520円" in miss["detail"]
    assert any(x.startswith("入手した時点で期日を") for x in t)


def test_doc_coverage():
    case = read_case([
        ("明細.xlsx", xlsx_bytes(vendor_book)),
        ("移管品の原価明細.txt", "対象 670000-109002 670001-109002".encode("utf-8")),
    ])
    hit = next(c for c in case["checks"] if "資料（移管品の原価明細.txt）に載っていない" in c["title"])
    assert "4品番" in hit["title"]


def test_bullets_and_supplier_helpers():
    assert analyzer.supplier_from_text("RE: FW: 東京サンプルの値上申請資料") == "東京サンプル"
    assert analyzer.amount_k_from_text("影響額は２４，２４３千円です") == 24243
    assert analyzer.amount_k_from_text("約300万円") == 3000
    assert analyzer.bullets_from_text("・A\n\n　品番＋600円\n\n・B\n\nよろしくお願いします。\n担当") == ["A 品番＋600円", "B"]


def test_unsupported_files_do_not_break(tmp_path):
    case = read_case([("old.xls", b"dummy"), ("broken.xlsx", b"not a zip")])
    errors = dict(case["file_errors"])
    assert ".xlsx で保存し直して" in errors["old.xls"]
    assert "読み取りに失敗しました" in errors["broken.xlsx"]


def test_store_roundtrip(tmp_path):
    db = str(tmp_path / "cases.db")
    files_dir = str(tmp_path / "files")
    case_id = store.add_case(
        {"received_date": "2026/12/17", "supplier": "テスト", "impact_k": 24243, "status": "未確認"},
        [("a/b.xlsx", b"123")], [{"level": "要確認", "title": "t", "detail": ""}],
        db_path=db, files_dir=files_dir,
    )
    cases = store.list_cases(db_path=db)
    assert cases[0]["supplier"] == "テスト" and cases[0]["files"] == ["a_b.xlsx"]
    store.update_case(case_id, {"status": "交渉中"}, db_path=db)
    assert store.list_cases(db_path=db)[0]["status"] == "交渉中"
    data = store.export_xlsx(store.list_cases(db_path=db))
    ws = openpyxl.load_workbook(io.BytesIO(data)).active
    assert ws["D1"].value == "インパクト（千円/年）" and ws["D2"].value == 24243
    store.delete_case(case_id, db_path=db, files_dir=files_dir)
    assert store.list_cases(db_path=db) == []
