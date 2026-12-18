"""AI読み取り部分のテスト。Claude API の代わりに決まった応答を返す模擬クライアントを使う。"""

import datetime
import json
import os
import sys
from types import SimpleNamespace

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import ai_extract  # noqa: E402
import analyzer  # noqa: E402
import readers  # noqa: E402

PDF = b"%PDF-1.4\n%\xe2\xe3\n"  # 中身は読まない（送る形だけ確かめる）


class FakeClient:
    def __init__(self, payload, stop_reason="end_turn"):
        self.calls = []
        text = json.dumps(payload, ensure_ascii=False)
        response = SimpleNamespace(stop_reason=stop_reason, content=[SimpleNamespace(type="text", text=text)])
        self.beta = SimpleNamespace(messages=SimpleNamespace(create=self._create))
        self._response = response

    def _create(self, **kwargs):
        self.calls.append(kwargs)
        return self._response


def ai_payload(**over):
    base = {
        "received_date": "2026-12-10", "supplier": "サンプル工業㈱", "impact_k": 3500.4,
        "impact_note": "値上額×年間数量の合計", "reasons": ["鋼材価格の上昇（+8%）"],
        "deadline_date": "2027-04-01", "deadline_text": "2027年4月納入分から", "customers": None,
        "sources": [{"field": "supplier", "source": "見積書.pdf 1ページ目の宛名"}],
        "concerns": [{"title": "鋼材の上昇率と値上げ率が合わない", "detail": "鋼材+8%に対し単価+25%"}],
    }
    base.update(over)
    return base


def scanned_pdf_case():
    results = [{"name": "見積書.pdf", "ext": ".pdf", "kind": "pdf", "data": PDF, "parent": None,
                "error": None, "text": "", "scanned": True}]
    return results, analyzer.analyze(results, today=datetime.date(2026, 12, 18))


def test_request_shape_and_merge():
    results, case = scanned_pdf_case()
    assert any("文字として読めない資料" in c["title"] for c in case["checks"])
    client = FakeClient(ai_payload())
    ai, skipped = ai_extract.extract(results, client)
    call = client.calls[0]
    assert call["model"] == "claude-opus-5-5"
    assert call["fallbacks"] == "default" and "server-side-fallback-2026-07-01" in call["betas"]
    assert call["output_config"]["format"]["type"] == "json_schema"
    blocks = call["messages"][0]["content"]
    assert any(b["type"] == "document" and b["source"]["media_type"] == "application/pdf" for b in blocks)
    assert skipped == []

    merged = ai_extract.merge(case, ai)
    assert merged["supplier"] == "サンプル工業㈱"
    assert merged["sources"]["supplier"] == "AIの読み取り（見積書.pdf 1ページ目の宛名）"
    assert merged["impact_k"] == 3500
    assert merged["received"] == datetime.date(2026, 12, 10)
    assert merged["deadline"] == datetime.date(2027, 4, 1)
    assert "改訂要求期日が見つかりません" not in [c["title"] for c in merged["checks"]]
    assert not any("文字として読めない資料" in c["title"] for c in merged["checks"])
    ai_checks = [c for c in merged["checks"] if c["level"] == analyzer.AI]
    assert ai_checks[0]["title"] == "鋼材の上昇率と値上げ率が合わない"
    # 元の下書きは変わらない
    assert case["supplier"] == "" and case["impact_k"] is None


def test_rule_values_win_and_differences_are_reported():
    results, case = scanned_pdf_case()
    case = {**case, "supplier": "別名製作所", "impact_k": 1000, "sources": {"supplier": "申請書の取引先名"}}
    merged = ai_extract.merge(case, ai_extract.AIResult(**ai_payload()))
    assert merged["supplier"] == "別名製作所" and merged["impact_k"] == 1000
    diff = next(c for c in merged["checks"] if c["title"].startswith("AIの読み取りと規則での読み取りが違う"))
    assert "インパクト：規則 1,000千円／AI 3,500千円" in diff["detail"]


def test_refusal_and_broken_output_become_japanese_errors():
    results, _case = scanned_pdf_case()
    for client, message in [
        (FakeClient(ai_payload(), stop_reason="refusal"), "AIが読み取りを断りました"),
        (FakeClient({"supplier": "x"}), "AIの回答を読み取れませんでした"),
    ]:
        try:
            ai_extract.extract(results, client)
        except ai_extract.AIError as exc:
            assert message in str(exc)
        else:
            raise AssertionError("AIError が出るはず")


def test_mail_and_image_content():
    import email.message

    msg = email.message.EmailMessage()
    msg["Subject"] = "FW: サンプル工業の値上げ"
    msg["Date"] = "Thu, 10 Dec 2026 09:00:00 +0900"
    msg.set_content("値上げの連絡です。")
    msg.add_attachment(b"\x89PNG\r\n\x1a\n", maintype="image", subtype="png", filename="見積.png")
    results = readers.read_files([("mail.eml", msg.as_bytes()), ("old.xls", b"x")])
    content, skipped = ai_extract.build_content(results)
    assert "件名: FW: サンプル工業の値上げ" in content[0]["text"]
    assert content[1]["text"] == "### 画像「見積.png」（メール「mail.eml」の添付）"
    assert content[2]["source"]["media_type"] == "image/png"
    assert skipped and skipped[0][0] == "old.xls"
