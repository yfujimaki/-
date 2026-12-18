"""値上情報 一覧アプリ（試作版）

調達から届いた値上げ情報（メール・申請書Excel・業者の明細・PDF・PowerPoint）を
ドラッグ＆ドロップで取り込み、一覧の1行（情報入手日・業者名・インパクト・理由・改訂要求期日）の
下書きと、営業から調達に確認すべき点の自動チェックを表示する。確認・修正して登録すると一覧に追加される。
"""

import datetime
import hashlib

import pandas as pd
import streamlit as st

import os

import ai_extract
import analyzer
import readers
import store

st.set_page_config(page_title="値上情報 一覧", page_icon="📈", layout="wide")

LEVEL_ICON = {analyzer.WARN: "⚠️", analyzer.AI: "🤖", analyzer.INFO: "ℹ️"}


def sales_points_text(checks):
    lines = []
    groups = [
        (analyzer.WARN, None),
        (analyzer.AI, "【AIの指摘（根拠を資料で確かめてから使うこと）】"),
    ]
    n = 0
    for level, heading in groups:
        items = [c for c in checks if c["level"] == level]
        if items and heading:
            lines.append(heading)
        for c in items:
            n += 1
            lines.append(f"{n}. {c['title']}")
            if c["detail"]:
                lines.extend("   " + d for d in c["detail"].splitlines())
    return "\n".join(lines)


def show_checks(checks):
    if not checks:
        st.success("自動チェックで気になる点は見つかりませんでした。")
        return
    for c in checks:
        body = f"**{LEVEL_ICON.get(c['level'], '')} {c['title']}**"
        if c["detail"]:
            body += "\n\n" + c["detail"].replace("\n", "  \n")
        if c["level"] == analyzer.WARN:
            st.warning(body)
        elif c["level"] == analyzer.AI:
            with st.container(border=True):
                st.markdown(body)
        else:
            st.info(body)


def show_tables(case):
    for table in case["tables"]:
        items = table["items"]
        title = f"{table['file']}［{table['sheet']}］ {len(items)}品番／年間影響額 {table['total'] / 1000:,.0f}千円"
        with st.expander(title, expanded=False):
            if table["reason_cols"]:
                rows = []
                for col in table["reason_cols"]:
                    hit = [it for it in items if it["breakdown"].get(col)]
                    values = sorted({it["breakdown"][col] for it in hit})
                    rows.append({
                        "理由": col,
                        "品番数": len(hit),
                        "影響額（千円）": round(sum(it["breakdown"][col] * (it["qty"] or 0) for it in hit) / 1000),
                        "加算額": "、".join(analyzer.fmt_price(v) for v in values[:4]) + ("…" if len(values) > 4 else ""),
                    })
                st.markdown("**理由ごとの内訳**")
                st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
            df = pd.DataFrame([
                {
                    "品番": it["part"], "品名": it["name"], "旧単価": it["old"], "新単価": it["new"],
                    "値上額": it["diff"],
                    "値上率%": round(it["diff"] / it["old"] * 100, 1) if it["old"] and it["diff"] is not None else None,
                    "数量": it["qty"], "年間影響額": it["impact"], "客先": it["customer"],
                }
                for it in sorted(items, key=lambda it: -(it["impact"] or 0))
            ])
            st.markdown("**品番ごと（影響額の大きい順）**")
            st.dataframe(df, hide_index=True, width="stretch", height=320)


# ================================================================ 取り込み画面
def page_import():
    st.header("📥 取り込み")
    st.caption(
        "1件の値上げ案件の資料をまとめてドロップしてください。"
        "Outlookのメール（.msg）をドロップすると、添付ファイルも自動で読み込みます。"
    )
    key = f"uploader_{st.session_state.get('uploader_gen', 0)}"
    uploaded = st.file_uploader(
        "ここにファイルをドラッグ＆ドロップ（メール・Excel・PDF・PowerPoint）",
        accept_multiple_files=True,
        type=["msg", "eml", "xlsx", "xlsm", "xls", "pdf", "pptx", "txt", "png", "jpg", "jpeg", "gif", "webp"],
        key=key,
    )
    if not uploaded:
        st.info("申請書のExcelだけ、業者の資料だけ、でも取り込めます。読み取れない項目は手で入力してください。")
        return

    files = [(f.name, f.getvalue()) for f in uploaded]
    digest = hashlib.sha1(b"".join(hashlib.sha1(d).digest() for _n, d in files)).hexdigest()
    if st.session_state.get("digest") != digest:
        with st.spinner("読み取っています…"):
            results = readers.read_files(files)
            st.session_state.digest = digest
            st.session_state.results = results
            st.session_state.case = analyzer.analyze(results)
            st.session_state.pop("ai_case", None)
    results, case = st.session_state.results, st.session_state.case
    case = st.session_state.get("ai_case") or case

    with st.expander(f"読み込んだファイル（{len(results)}件）", expanded=False):
        st.dataframe(pd.DataFrame([
            {
                "ファイル": r["name"],
                "種類": {"mail": "メール", "excel": "Excel", "pdf": "PDF", "pptx": "PowerPoint", "text": "テキスト"}.get(r["kind"], "対象外"),
                "取り出し元": r["parent"] or "",
                "状態": r["error"] or "読み取りOK",
            }
            for r in results
        ]), hide_index=True, width="stretch")

    src = case["sources"]
    left, right = st.columns([1, 1], gap="large")
    with left:
        st.subheader("一覧に登録する内容（下書き）")
        with st.form("case_form"):
            received = st.date_input("情報入手日", value=case["received"] or datetime.date.today(), format="YYYY/MM/DD")
            st.caption("読み取り元：" + src.get("received", "見つからないため今日の日付"))
            supplier = st.text_input("業者名", value=case["supplier"])
            st.caption("読み取り元：" + src.get("supplier", "見つかりません"))
            impact_k = st.number_input("インパクト（千円/年）", value=int(case["impact_k"] or 0), step=1, format="%d")
            st.caption("読み取り元：" + src.get("impact", "見つかりません"))
            if case["impact_k"] is not None and case["impact_k"] < analyzer.THRESHOLD_YEN / 1000:
                st.caption("※300万円未満です（展開基準の対象外）")
            reasons = st.text_area("理由", value=case["reasons"], height=150)
            st.caption("読み取り元：" + src.get("reasons", "見つかりません"))
            deadline = st.text_input("改訂要求期日", value=case["deadline_label"])
            st.caption("読み取り元：" + src.get("deadline", "見つかりません"))
            customers = st.text_input("客先別影響", value=case["customers"], placeholder="例：ヤンマー 6,618千円 / クボタ 38千円")
            status = st.selectbox("ステータス", store.STATUSES, index=0)
            sales_points = st.text_area(
                "営業指摘事項（調達に確認すること）", value=sales_points_text(case["checks"]), height=260,
                help="自動チェックの「要確認」を下書きとして入れています。不要な行は消し、営業として気づいた点を書き足してください。",
            )
            answer = st.text_area("調達回答", value="", height=80)
            submitted = st.form_submit_button("一覧に登録する", type="primary", width="stretch")
        if submitted:
            if not supplier.strip():
                st.error("業者名を入力してください。")
            else:
                case_id = store.add_case(
                    {
                        "received_date": received.strftime("%Y/%m/%d"),
                        "supplier": supplier.strip(),
                        "impact_k": int(impact_k),
                        "reasons": reasons.strip(),
                        "deadline": deadline.strip(),
                        "customers": customers.strip(),
                        "status": status,
                        "sales_points": sales_points.strip(),
                        "procurement_answer": answer.strip(),
                    },
                    files,
                    case["checks"],
                )
                st.session_state.uploader_gen = st.session_state.get("uploader_gen", 0) + 1
                st.session_state.pop("digest", None)
                st.session_state.pop("ai_case", None)
                st.session_state.flash = f"No.{case_id}「{supplier}」を一覧に登録しました。"
                st.rerun()

    with right:
        render_ai_panel(results)
        warns = sum(1 for c in case["checks"] if c["level"] == analyzer.WARN)
        ais = sum(1 for c in case["checks"] if c["level"] == analyzer.AI)
        st.subheader(f"自動チェック（要確認 {warns}件" + (f"／AI指摘 {ais}件" if ais else "") + "）")
        for name, err in case["file_errors"]:
            st.error(f"{name}：{err}")
        show_checks(case["checks"])

    if case["tables"]:
        st.subheader("明細の中身")
        show_tables(case)


# ================================================================ 一覧画面
def page_list():
    st.header("📋 値上情報 一覧")
    cases = store.list_cases()
    if not cases:
        st.info("まだ登録がありません。「取り込み」から登録してください。")
        return

    c1, c2 = st.columns([2, 3])
    status_filter = c1.multiselect("ステータスで絞り込み", store.STATUSES, default=[], placeholder="すべて")
    keyword = c2.text_input("キーワード（業者名・理由・指摘事項）")
    shown = [
        c for c in cases
        if (not status_filter or c["status"] in status_filter)
        and (not keyword or any(keyword in (c[k] or "") for k in ("supplier", "reasons", "sales_points", "procurement_answer")))
    ]
    m1, m2, m3 = st.columns(3)
    m1.metric("件数", f"{len(shown)}件")
    m2.metric("インパクト合計", f"{sum(c['impact_k'] or 0 for c in shown):,}千円/年")
    m3.metric("未決着", f"{sum(1 for c in shown if c['status'] != '決着')}件")

    df = pd.DataFrame([
        {
            "No.": c["id"], "情報入手日": c["received_date"], "業者名": c["supplier"],
            "インパクト（千円）": c["impact_k"], "理由": c["reasons"], "改訂要求期日": c["deadline"],
            "客先別影響": c["customers"], "ステータス": c["status"],
            "営業指摘事項": c["sales_points"], "調達回答": c["procurement_answer"],
        }
        for c in shown
    ])
    edited = st.data_editor(
        df, hide_index=True, width="stretch", key="list_editor",
        disabled=["No."],
        column_config={
            "ステータス": st.column_config.SelectboxColumn(options=store.STATUSES, required=True),
            "インパクト（千円）": st.column_config.NumberColumn(format="localized"),
            "理由": st.column_config.TextColumn(width="large"),
            "営業指摘事項": st.column_config.TextColumn(width="large"),
            "調達回答": st.column_config.TextColumn(width="medium"),
        },
    )
    b1, b2 = st.columns(2)
    if b1.button("表の変更を保存", type="primary", width="stretch"):
        mapping = {
            "情報入手日": "received_date", "業者名": "supplier", "インパクト（千円）": "impact_k",
            "理由": "reasons", "改訂要求期日": "deadline", "客先別影響": "customers",
            "ステータス": "status", "営業指摘事項": "sales_points", "調達回答": "procurement_answer",
        }
        for _, row in edited.iterrows():
            fields = {col: row[label] for label, col in mapping.items()}
            fields["impact_k"] = None if pd.isna(fields["impact_k"]) else int(fields["impact_k"])
            store.update_case(int(row["No."]), fields)
        st.session_state.flash = "変更を保存しました。"
        st.rerun()
    b2.download_button(
        "Excelに出力", data=store.export_xlsx(shown),
        file_name=f"値上情報一覧_{datetime.date.today():%Y%m%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )

    st.subheader("案件の詳細")
    for c in shown:
        with st.expander(f"No.{c['id']} {c['supplier']}｜{c['impact_k'] or 0:,}千円｜{c['status']}"):
            st.markdown("**原本ファイル**")
            for name in c["files"]:
                path = store.file_path(c["id"], name)
                try:
                    with open(path, "rb") as f:
                        st.download_button(name, f.read(), file_name=name, key=f"dl_{c['id']}_{name}")
                except FileNotFoundError:
                    st.caption(f"{name}（ファイルが見つかりません）")
            st.markdown("**登録時の自動チェック**")
            show_checks(c["checks"])
            if st.button("この案件を削除", key=f"del_{c['id']}"):
                store.delete_case(c["id"])
                st.session_state.flash = f"No.{c['id']} を削除しました。"
                st.rerun()


def api_key():
    return st.session_state.get("api_key") or os.environ.get("ANTHROPIC_API_KEY") or ""


def ai_ready():
    """APIキー、または `ant auth login` で保存したサインイン情報があればAIを使える。"""
    return bool(api_key()) or os.path.isdir(os.path.expanduser("~/.config/anthropic"))


def render_ai_panel(results):
    """業者原本をAIで読み取るボタン。押したときだけ資料をClaude APIに送る。"""
    with st.container(border=True):
        st.markdown("**🤖 AIで読み取る（業者原本・スキャンPDF・画像）**")
        st.caption(
            "メール本文と添付資料をClaude（Anthropic社のAI）に送り、空欄の項目を埋め、確認すべき点を挙げさせます。"
            "業者の価格情報が社外に送られるため、社内で承認された範囲で使ってください。"
        )
        if st.session_state.get("ai_case"):
            st.success("AIの読み取り結果を反映しました。🤖の付いた指摘は、根拠を資料で確かめてから使ってください。")
            return
        if not ai_ready():
            st.caption("使うには、サイドバーの「🔑 AI読み取りの設定」でAPIキーを入力してください。")
        if st.button("AIで読み取る", disabled=not ai_ready(), width="stretch"):
            with st.spinner("AIが資料を読んでいます（1〜2分かかることがあります）…"):
                try:
                    ai, skipped = ai_extract.extract(results, ai_extract.make_client(st.session_state.get("api_key")))
                except ai_extract.AIError as exc:
                    st.error(str(exc))
                    return
            st.session_state.ai_case = ai_extract.merge(st.session_state.case, ai)
            if skipped:
                st.session_state.flash = "AIに送らなかったファイル：" + "、".join(f"{n}（{why}）" for n, why in skipped)
            st.rerun()


def main():
    page = st.sidebar.radio("メニュー", ["📥 取り込み", "📋 一覧"], label_visibility="collapsed")
    with st.sidebar.expander("🔑 AI読み取りの設定"):
        if os.environ.get("ANTHROPIC_API_KEY"):
            st.caption("環境変数 ANTHROPIC_API_KEY のキーを使います。")
        st.text_input("APIキー", type="password", key="api_key", help="この画面を閉じると消えます。保存はしません。")
        st.caption(f"モデル：{ai_extract.MODEL}")
    st.sidebar.caption(
        "調達から展開された値上げ情報（300万円/年以上）を取り込み、"
        "営業として客先申請の準備と、調達への指摘に使うための一覧です。"
    )
    if "flash" in st.session_state:
        st.toast(st.session_state.pop("flash"), icon="✅")
    if page.endswith("取り込み"):
        page_import()
    else:
        page_list()


main()
