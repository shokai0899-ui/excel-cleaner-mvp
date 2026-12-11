"""app.py を Streamlit の AppTest で実際に動かし、例外や警告表示が出ないことを確認する。"""

from __future__ import annotations

from streamlit.testing.v1 import AppTest


def _run_app() -> AppTest:
    at = AppTest.from_file("../app.py", default_timeout=30)
    at.run()
    return at


def test_initial_screen():
    at = _run_app()
    assert not at.exception
    assert any("サーバーには一切保存されません" in i.value for i in at.info)
    assert not at.warning


def test_sample_button_flow():
    at = _run_app()
    at.button[0].click().run()  # ✨ サンプルデータで試す
    assert not at.exception
    assert not at.warning  # 非推奨警告や読込エラーが画面に出ていない
    assert [m.label for m in at.metric][:4] == ["統合したファイル", "整理後の行数", "削除した重複・空行", "表記ゆれ補正"]
    assert at.selectbox(key="chart_cat").value == "商品名"
    assert at.selectbox(key="chart_val").value == "売上金額"

    # サイドバーの設定を変えてもデータが消えない
    at.checkbox(key="opt_src").uncheck().run()
    assert not at.exception
    assert at.session_state.files
    assert at.metric[0].value == "3 件"


def test_cost_diagnosis():
    at = _run_app()
    at.number_input(key="cost_hours").set_value(20.0).run()
    values = {m.label: m.value for m in at.metric}
    assert values["年間削減時間"] == "192 時間"
    assert values["年間削減人件費（目安）"] == "288,000 円"
