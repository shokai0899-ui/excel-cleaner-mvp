"""Streamlit 画面。処理ロジックは processor.py に置き、ここは UI だけを担当する。"""

from __future__ import annotations

import hashlib
from datetime import date

import altair as alt
import pandas as pd
import streamlit as st

import processor as proc

# 無料相談用の Google フォーム
CONSULT_FORM_URL = "https://docs.google.com/forms/d/e/1FAIpQLSeAPuvnLu57wgBkWiix2gdq0jM-okOilwLr85gybFipPszjZQ/viewform?usp=header"

DEFAULT_CATEGORY = "商品名"
DEFAULT_VALUE = proc.SALES_COL

st.set_page_config(
    page_title="Excel一括統合＆自動クリーニング",
    page_icon="📊",
    layout="wide",
)


# ---------------------------------------------------------------------------
# 状態管理（サイドバーの設定を変えてもデータが消えないよう session_state に保持）
# ---------------------------------------------------------------------------

def _init_state() -> None:
    defaults = {
        "files": [],  # list[tuple[ファイル名, bytes]]（メモリ上のみ）
        "is_sample": False,
        "upload_sig": None,
        "uploader_key": 0,
    }
    for k, v in defaults.items():
        st.session_state.setdefault(k, v)


def _load_sample() -> None:
    st.session_state.files = proc.make_sample_files()
    st.session_state.is_sample = True


def _clear() -> None:
    st.session_state.files = []
    st.session_state.is_sample = False
    st.session_state.upload_sig = None
    st.session_state.uploader_key += 1  # アップロード欄を空にする


def _sync_uploads(uploaded) -> None:
    """アップロード内容が変わったときだけ保持データを差し替える。"""
    if not uploaded:
        return
    sig = tuple((f.name, f.size, hashlib.sha256(f.getvalue()).hexdigest()) for f in uploaded)
    if sig != st.session_state.upload_sig:
        st.session_state.upload_sig = sig
        st.session_state.files = [(f.name, f.getvalue()) for f in uploaded]
        st.session_state.is_sample = False


def _ensure_choice(key: str, options: list[str], preferred: str) -> None:
    """選択肢が変わっても不正な値が残らないようにし、初期値を選びやすいものにする。"""
    if st.session_state.get(key) not in options:
        st.session_state[key] = preferred if preferred in options else options[0]


_init_state()


# ---------------------------------------------------------------------------
# サイドバー
# ---------------------------------------------------------------------------

with st.sidebar:
    st.header("⚙️ クリーニング設定")
    opts = proc.CleanOptions(
        normalize_columns=st.checkbox("列名の表記ゆれを統一", value=True, key="opt_cols",
                                      help="「 商品名 」「商品名　」などを同じ列として結合します"),
        drop_empty_rows=st.checkbox("空行を削除", value=True, key="opt_empty"),
        normalize_text=st.checkbox("全角・半角を統一", value=True, key="opt_text",
                                   help="全角英数→半角、半角カナ→全角カナ、前後の空白を除去"),
        convert_numeric=st.checkbox("金額・数値を数値化", value=True, key="opt_num",
                                    help="「¥1,200」「1,200円」「１２００」を 1200 に変換"),
        normalize_dates=st.checkbox("日付を YYYY-MM-DD に統一", value=True, key="opt_date"),
        drop_duplicates=st.checkbox("重複行を削除", value=True, key="opt_dup"),
        add_source=st.checkbox("「元ファイル名」列を追加", value=True, key="opt_src"),
        add_sales_amount=st.checkbox("売上金額（単価×数量）を自動計算", value=True, key="opt_sales"),
    )

    st.divider()
    st.header("💰 削減コスト診断")
    monthly_hours = st.number_input("現在の月間手作業時間（時間）", min_value=0.0, max_value=744.0,
                                    value=10.0, step=1.0, key="cost_hours")
    hourly_wage = st.number_input("想定時給（円）", min_value=0, max_value=100_000,
                                  value=1_500, step=100, key="cost_wage")
    reduction_pct = st.slider("自動化で削減できる割合（%）", min_value=10, max_value=100,
                              value=80, step=5, key="cost_rate",
                              help="確認作業などは残る前提で、初期値は80%にしています")


# ---------------------------------------------------------------------------
# ヘッダー・入力
# ---------------------------------------------------------------------------

st.title("📊 Excel・CSV 一括統合＆自動クリーニング")
st.caption("店舗別・月別にバラバラなファイルを、ドラッグ＆ドロップだけで「そのまま提出できるExcel」に。")
st.info(
    "🔒 アップロードされたデータは一時メモリ上のみで処理され、サーバーには一切保存されません"
    "（数MBまでのファイル推奨）。",
)

col_up, col_btn = st.columns([3, 1], vertical_alignment="center")
with col_up:
    uploaded = st.file_uploader(
        "CSV / Excel ファイルをまとめてドラッグ＆ドロップ",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True,
        key=f"uploader_{st.session_state.uploader_key}",
    )
with col_btn:
    st.button("✨ サンプルデータで試す", type="primary", on_click=_load_sample, width="stretch")
    st.button("🗑️ クリア", on_click=_clear, width="stretch", disabled=not st.session_state.files)

_sync_uploads(uploaded)


# ---------------------------------------------------------------------------
# 読込・クリーニング
# ---------------------------------------------------------------------------

def _render_results() -> None:
    loaded: list[proc.LoadedFile] = []
    for name, data in st.session_state.files:
        try:
            loaded.append(proc.read_file(name, data))
        except proc.FileReadError as e:
            st.warning(f"「{name}」をスキップしました：{e}")
    if not loaded:
        return

    df, report = proc.clean_and_merge(loaded, opts)

    if st.session_state.is_sample:
        st.success("サンプルデータ（架空の3店舗分の売上）を読み込みました。下の「ビフォー」と見比べてみてください。")
        with st.expander("🔍 汚い元データ（ビフォー）を見る"):
            for f in loaded:
                st.markdown(f"**{f.name}**　（文字コード: {f.encoding}）")
                st.dataframe(f.df, hide_index=True, width="stretch", height=220)

    st.subheader("✅ クリーニング結果")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("統合したファイル", f"{report.file_count} 件", border=True)
    m2.metric("整理後の行数", f"{report.final_rows:,} 行",
              delta=f"{report.final_rows - report.original_rows:,} 行（元 {report.original_rows:,} 行）",
              delta_color="off", border=True)
    m3.metric("削除した重複・空行", f"{report.removed_rows:,} 行",
              help=f"重複 {report.removed_duplicates} 行 / 空行 {report.removed_empty_rows} 行", border=True)
    m4.metric("表記ゆれ補正", f"{report.fixed_cells:,} セル", border=True)

    details = []
    encodings = "、".join(f"{f.name}（{f.encoding}）" for f in loaded)
    details.append(f"読み込んだファイル: {encodings}")
    if report.date_columns:
        details.append(f"日付として統一した列: {'、'.join(report.date_columns)}")
    if report.numeric_columns:
        details.append(f"数値として扱う列: {'、'.join(report.numeric_columns)}")
    if report.added_columns:
        details.append(f"自動で追加した列: {'、'.join(report.added_columns)}")
    st.caption("　/　".join(details))
    if report.needs_review:
        items = "、".join(f"{c}（{n}件）" for c, n in report.needs_review.items())
        st.warning(f"自動で変換できなかった値があります。Excel で確認してください：{items}")

    st.dataframe(df, hide_index=True, width="stretch", height=360)

    # --- 集計グラフ ---
    st.subheader("📈 自動集計")
    cat_options = [c for c in proc.category_columns(df) if c != proc.SOURCE_COL] or proc.category_columns(df)
    val_options = proc.numeric_columns(df)
    category_col = value_col = None
    if cat_options and val_options:
        _ensure_choice("chart_cat", cat_options, DEFAULT_CATEGORY)
        _ensure_choice("chart_val", val_options, DEFAULT_VALUE)
        c1, c2 = st.columns(2)
        category_col = c1.selectbox("集計の軸（カテゴリ列）", cat_options, key="chart_cat")
        value_col = c2.selectbox("合計する数値列", val_options, key="chart_val")

        summary = proc.summarize(df, category_col, value_col)
        chart_df = summary.head(20).rename(columns={category_col: "category", value_col: "value"})
        chart = (
            alt.Chart(chart_df)
            .mark_bar(color="#1E3A5F", cornerRadiusEnd=3)
            .encode(
                x=alt.X("value:Q", title=f"{value_col}（合計）", axis=alt.Axis(format=",.0f")),
                y=alt.Y("category:N", sort="-x", title=None),
                tooltip=[alt.Tooltip("category:N", title=category_col),
                         alt.Tooltip("value:Q", title=value_col, format=",.0f")],
            )
            .properties(height=max(160, 34 * len(chart_df)))
        )
        st.altair_chart(chart, width="stretch")
        if len(summary) > 20:
            st.caption(f"グラフは上位20件を表示しています（全 {len(summary)} 件は Excel の「自動集計」シートに出力されます）。")
    else:
        st.caption("集計できる数値列が見つかりませんでした（「金額・数値を数値化」がONか確認してください）。")

    # --- ダウンロード ---
    st.subheader("📥 Excel でダウンロード")
    st.caption("1枚目「統合データ」（フィルタ・先頭行固定・桁区切り付き）／ 2枚目「自動集計」（SUM数式・棒グラフ付き）")
    excel_bytes = proc.build_excel(df, report, category_col, value_col)
    st.download_button(
        "📥 整理済みExcelをダウンロード",
        data=excel_bytes,
        file_name=f"統合データ_{date.today():%Y%m%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        on_click="ignore",
    )


if st.session_state.files:
    _render_results()
else:
    st.markdown(
        "#### はじめての方へ\n"
        "1. 右上の **「✨ サンプルデータで試す」** を押すと、汚れた3店舗分の売上データで動きを確認できます。\n"
        "2. 自社のファイルを使う場合は、CSV / Excel をまとめてドラッグ＆ドロップしてください。\n"
        "3. 左のサイドバーで、クリーニング内容のON/OFFと削減コスト診断の条件を変えられます。"
    )


# ---------------------------------------------------------------------------
# 年間削減コスト診断
# ---------------------------------------------------------------------------

st.divider()
st.subheader("💰 年間削減コスト診断")
annual_hours, annual_cost = proc.estimate_savings(monthly_hours, hourly_wage, reduction_pct / 100)
with st.container(border=True):
    k1, k2 = st.columns(2)
    k1.metric("年間削減時間", f"{annual_hours:,.0f} 時間")
    k2.metric("年間削減人件費（目安）", f"{annual_cost:,} 円")
    st.caption(
        f"計算式：月 {monthly_hours:g} 時間 × 12か月 × 削減割合 {reduction_pct}% ＝ {annual_hours:,.0f} 時間、"
        f"× 時給 {hourly_wage:,} 円。条件は左のサイドバーで変更できます。"
    )


# ---------------------------------------------------------------------------
# 相談窓口
# ---------------------------------------------------------------------------

st.divider()
with st.container(border=True):
    st.subheader("🤝 うち特有のExcel作業も自動化したい方へ")
    st.markdown(
        "「毎月の集計に半日かかる」「システムから出したCSVを毎回手で直している」など、"
        "御社ならではの作業もご相談ください。\n\n"
        "現役データサイエンス学部生が、**無料モニター**として自動化の可否と効果を診断します。"
    )
    st.link_button("📝 無料で相談する（Googleフォーム）", CONSULT_FORM_URL, type="primary")
    st.caption("※ 相談の段階で実データを送っていただく必要はありません。")
