"""業者原本（独自様式のPDF・スキャン画像・Excel・PowerPoint）とメール本文を Claude API に渡し、
一覧の項目と、営業から見て確認すべき点を読み取るモジュール。

- ボタンを押したときだけ呼ぶ（資料を社外のサービスに送るため、案件ごとに利用者が判断する）
- 読み取り結果は下書き。規則で読み取れた値（申請書・明細のExcel）を優先し、空欄だけをAIの値で埋める
"""

import base64
import json
from typing import List, Optional

from pydantic import BaseModel, ValidationError

import analyzer
from readers import norm

MODEL = "claude-opus-5-5"
MAX_FILE_BYTES = 20 * 1024 * 1024  # 1ファイルの上限（リクエスト全体の上限は32MB）
MAX_EXCEL_CHARS = 60_000
IMAGE_TYPES = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".webp": "image/webp"}

SYSTEM_PROMPT = """あなたは部品メーカーの営業部門のアシスタントです。
調達部門から展開された「仕入先（業者）からの値上げ申請」の資料を読み、営業が客先への値上げ申請を準備するための一覧の1行分を作ります。
あわせて、営業の立場から見て業者の説明に不自然な点・根拠が足りない点を挙げ、調達が業者と交渉する材料にします。

読み取りのルール:
- 資料に書かれていることだけを使う。見つからない項目は null（リストは空）にし、推測で埋めない。
- 金額の単位に注意する。impact_k は「年間の影響額（値上げによる支払い増）」を千円単位の数値で返す。
  資料に年間影響額の合計がなく、品番ごとの「値上額×年間数量」から合計を出した場合は、impact_note にそう書く。
- 日付は YYYY-MM-DD 形式。received_date はメールの受信日時、なければ申請書の作成日・資料の日付。
- deadline は業者が値上げを求めている開始時期（適用開始日・切替時期・改定日など）。理由ごとに違う場合は一番早いものを deadline_date にし、deadline_text に内訳を書く。
- supplier は値上げを申請してきた業者の名前（自社名や調達担当者の名前ではない）。
- reasons は値上げ理由を箇条書きの短い文で。金額や率が書かれていれば含める。
- sources には、各項目をどのファイルのどこから読み取ったかを書く。

確認すべき点（concerns）のルール:
- 営業が調達に「確認してほしい」と言える具体的な点だけを最大8件。資料の数字や記述を根拠として示す。
- 例: 説明（メール）と明細の金額の不一致、理由に対して値上げ率が大きすぎる、根拠資料がない・一部の品番しか示されていない、
  相見積や過去の単価と比べて高い、適用開始までの期間が短すぎる、計算が合わない。
- 一般論や、資料から言えないことは書かない。"""


class SourceNote(BaseModel):
    field: str
    source: str


class Concern(BaseModel):
    title: str
    detail: str


class AIResult(BaseModel):
    received_date: Optional[str]
    supplier: Optional[str]
    impact_k: Optional[float]
    impact_note: Optional[str]
    reasons: List[str]
    deadline_date: Optional[str]
    deadline_text: Optional[str]
    customers: Optional[str]
    sources: List[SourceNote]
    concerns: List[Concern]


def _nullable(t):
    return {"anyOf": [{"type": t}, {"type": "null"}]}


OUTPUT_SCHEMA = {
    "type": "object",
    "properties": {
        "received_date": _nullable("string"),
        "supplier": _nullable("string"),
        "impact_k": _nullable("number"),
        "impact_note": _nullable("string"),
        "reasons": {"type": "array", "items": {"type": "string"}},
        "deadline_date": _nullable("string"),
        "deadline_text": _nullable("string"),
        "customers": _nullable("string"),
        "sources": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {"field": {"type": "string"}, "source": {"type": "string"}},
                "required": ["field", "source"],
                "additionalProperties": False,
            },
        },
        "concerns": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {"title": {"type": "string"}, "detail": {"type": "string"}},
                "required": ["title", "detail"],
                "additionalProperties": False,
            },
        },
    },
    "required": [
        "received_date", "supplier", "impact_k", "impact_note", "reasons", "deadline_date",
        "deadline_text", "customers", "sources", "concerns",
    ],
    "additionalProperties": False,
}


class AIError(Exception):
    """利用者に見せるエラー（日本語のメッセージ）。"""


# ================================================================ 送る内容を作る
def _excel_text(sheets):
    from openpyxl.utils import get_column_letter

    parts, total = [], 0
    for sh in sheets:
        lines = [f"--- シート「{sh.title}」 ---"]
        for r in range(1, sh.max_row + 1):
            row = sh.row_values(r)
            if row:
                lines.append(" | ".join(f"{get_column_letter(c)}{r}={v}" for c, v in row))
        text = "\n".join(lines)
        if total + len(text) > MAX_EXCEL_CHARS:
            text = text[: max(0, MAX_EXCEL_CHARS - total)] + "\n（以降は長いため省略）"
        parts.append(text)
        total += len(text)
        if total >= MAX_EXCEL_CHARS:
            break
    return "\n".join(parts)


def build_content(read_results):
    """読み取り済みのファイルから、Claudeに送る content（ブロックのリスト）と、送らなかったファイルの一覧を作る。"""
    content, skipped = [], []
    for r in read_results:
        name, kind = r["name"], r["kind"]
        where = f"（メール「{r['parent']}」の添付）" if r.get("parent") else ""
        if kind == "mail" and not r["error"]:
            m = r["mail"]
            received = f"{m['received']:%Y-%m-%d %H:%M}" if m["received"] else "不明"
            content.append({"type": "text", "text": (
                f"### メール「{name}」\n件名: {m['subject']}\n差出人: {m['sender']}\n受信日時: {received}\n"
                f"添付: {', '.join(n for n, _ in m['attachments']) or 'なし'}\n本文:\n{m['body']}"
            )})
        elif len(r["data"]) > MAX_FILE_BYTES:
            skipped.append((name, "ファイルが大きすぎるため送っていません"))
        elif kind == "pdf":
            content.append({"type": "text", "text": f"### 添付PDF「{name}」{where}"})
            content.append({"type": "document", "source": {
                "type": "base64", "media_type": "application/pdf",
                "data": base64.standard_b64encode(r["data"]).decode("ascii"),
            }})
        elif kind == "image":
            content.append({"type": "text", "text": f"### 画像「{name}」{where}"})
            content.append({"type": "image", "source": {
                "type": "base64", "media_type": IMAGE_TYPES[r["ext"]],
                "data": base64.standard_b64encode(r["data"]).decode("ascii"),
            }})
        elif kind == "excel" and not r["error"]:
            content.append({"type": "text", "text": f"### Excel「{name}」{where}（セル番地=値）\n{_excel_text(r['sheets'])}"})
        elif kind in ("pptx", "text") and r.get("text"):
            label = "PowerPoint" if kind == "pptx" else "テキスト"
            content.append({"type": "text", "text": f"### {label}「{name}」{where}\n{r['text']}"})
        elif kind != "mail":
            skipped.append((name, r["error"] or "読み取りに対応していない形式です"))
    if not content:
        raise AIError("AIに送れる資料がありません。")
    content.append({"type": "text", "text": "以上の資料から、値上げ案件の一覧1行分と、確認すべき点を読み取ってください。"})
    return content, skipped


# ================================================================ 呼び出し
def make_client(api_key=None):
    import anthropic

    return anthropic.Anthropic(api_key=api_key) if api_key else anthropic.Anthropic()


def extract(read_results, client, model=MODEL):
    """Claude API で読み取り、(AIResult, 送らなかったファイル) を返す。失敗時は AIError。"""
    import anthropic

    content, skipped = build_content(read_results)
    try:
        response = client.beta.messages.create(
            model=model,
            max_tokens=16000,
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": content}],
            output_config={"effort": "medium", "format": {"type": "json_schema", "schema": OUTPUT_SCHEMA}},
            # 安全上の判定で断られた場合に、別のモデルで自動的にやり直す
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
        )
    except anthropic.AuthenticationError:
        raise AIError("APIキーが正しくありません。サイドバーで確認してください。")
    except anthropic.PermissionDeniedError:
        raise AIError("このAPIキーではこのモデルを使えません。")
    except anthropic.RateLimitError:
        raise AIError("APIの利用上限に達しました。しばらく待ってからやり直してください。")
    except anthropic.BadRequestError as exc:
        raise AIError(f"リクエストが受け付けられませんでした（資料が大きすぎる可能性があります）：{exc.message}")
    except anthropic.APIStatusError as exc:
        raise AIError(f"APIでエラーが起きました（{exc.status_code}）。時間をおいてやり直してください。")
    except anthropic.APIConnectionError:
        raise AIError("APIに接続できません。社内ネットワークのプロキシ設定などを確認してください。")

    if response.stop_reason == "refusal":
        raise AIError("AIが読み取りを断りました。資料の内容を確認し、手入力してください。")
    if response.stop_reason == "max_tokens":
        raise AIError("AIの回答が長すぎて途中で切れました。資料を減らしてやり直してください。")
    text = next((b.text for b in response.content if b.type == "text"), "")
    try:
        return AIResult.model_validate(json.loads(text)), skipped
    except (json.JSONDecodeError, ValidationError):
        raise AIError("AIの回答を読み取れませんでした。もう一度やり直してください。")


# ================================================================ 規則での読み取り結果と合わせる
def merge(case, ai):
    """空欄の項目をAIの値で埋めた案件の下書きを返す（元の case は変更しない）。

    規則で読み取れた値とAIの値が食い違う場合は「参考」のチェックを足す。
    AIが挙げた確認点は「AI指摘」のチェックとして足す。
    """
    merged = {
        **case,
        "sources": dict(case["sources"]),
        # AIで読んだので、「文字として読めない資料」の案内は外す
        "checks": [c for c in case["checks"] if not c["title"].startswith("文字として読めない資料があります")],
    }
    ai_src = {norm(s.field): s.source for s in ai.sources}

    def src(*keys):
        for k in keys:
            if norm(k) in ai_src:
                return f"AIの読み取り（{ai_src[norm(k)]}）"
        return "AIの読み取り"

    diffs = []
    received = _iso_date(ai.received_date)
    if received and not merged["received"]:
        merged["received"] = received
        merged["sources"]["received"] = src("received_date")
    if ai.supplier:
        if not merged["supplier"]:
            merged["supplier"] = ai.supplier
            merged["sources"]["supplier"] = src("supplier")
        elif norm(ai.supplier).strip("㈱株式会社()") not in norm(merged["supplier"]) and \
                norm(merged["supplier"]).strip("㈱株式会社()") not in norm(ai.supplier):
            diffs.append(f"業者名：規則 {merged['supplier']}／AI {ai.supplier}")
    if ai.impact_k is not None:
        note = f"（{ai.impact_note}）" if ai.impact_note else ""
        if merged["impact_k"] is None:
            merged["impact_k"] = round(ai.impact_k)
            merged["sources"]["impact"] = src("impact_k") + note
        elif abs(merged["impact_k"] - ai.impact_k) > max(1, abs(ai.impact_k) * 0.01):
            diffs.append(f"インパクト：規則 {merged['impact_k']:,}千円／AI {ai.impact_k:,.0f}千円{note}")
    if ai.reasons and not merged["reasons"]:
        merged["reasons"] = "\n".join(f"・{r}" for r in ai.reasons)
        merged["sources"]["reasons"] = src("reasons")
    deadline = _iso_date(ai.deadline_date)
    if deadline or ai.deadline_text:
        if not merged["deadline_label"]:
            merged["deadline"] = deadline
            merged["deadline_label"] = f"{deadline:%Y/%m/%d}" if deadline else ai.deadline_text
            merged["sources"]["deadline"] = src("deadline_date", "deadline") + (f"（{ai.deadline_text}）" if ai.deadline_text else "")
            merged["checks"] = [c for c in merged["checks"] if c["title"] != "改訂要求期日が見つかりません"]
        elif deadline and merged["deadline"] and deadline != merged["deadline"]:
            diffs.append(f"改訂要求期日：規則 {merged['deadline_label']}／AI {deadline:%Y/%m/%d}")
    if ai.customers and not merged["customers"]:
        merged["customers"] = ai.customers
    if diffs:
        merged["checks"].append(analyzer.check(analyzer.INFO, "AIの読み取りと規則での読み取りが違う項目があります", "\n".join(diffs)))
    for c in ai.concerns:
        merged["checks"].append(analyzer.check(analyzer.AI, c.title, c.detail))

    # AIで期日が分かった場合、準備期間のチェックをやり直す
    if merged["deadline"] and merged["received"] and not case["deadline"]:
        days = (merged["deadline"] - merged["received"]).days
        if days < analyzer.LEAD_DAYS_WARN:
            merged["checks"].append(analyzer.check(
                analyzer.WARN, f"入手から期日まで{days}日しかありません" if days >= 0 else f"入手した時点で期日を{-days}日過ぎています",
                f"入手日 {merged['received']:%Y/%m/%d}／期日 {merged['deadline_label']}（AIの読み取り）。客先に申請する準備期間が足りません。",
            ))
    order = {analyzer.WARN: 0, analyzer.AI: 1, analyzer.INFO: 2}
    merged["checks"].sort(key=lambda c: order.get(c["level"], 3))
    merged["ai_used"] = True
    return merged


def _iso_date(text):
    if not text:
        return None
    return analyzer.parse_date_text(text.replace("-", "/"))
