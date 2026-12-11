"""processor.py の自動テスト。テスト用データはすべてコード内で生成した架空データ。"""

from __future__ import annotations

import io
import zipfile
from datetime import date

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

import processor as proc

CSV_TEXT = "日付,商品名,単価,数量\n2026/11/01,ｶﾌｪﾗﾃ,¥520,２\n"


# ---------------------------------------------------------------------------
# 読込（文字コード判別）
# ---------------------------------------------------------------------------

@pytest.mark.parametrize(
    ("encoding", "label"),
    [("cp932", "Shift-JIS（cp932）"), ("utf-8", "UTF-8"), ("utf-8-sig", "UTF-8（BOM付き）")],
)
def test_read_csv_encodings(encoding, label):
    text = CSV_TEXT.replace("¥", "￥") if encoding == "cp932" else CSV_TEXT
    loaded = proc.read_file("test.csv", text.encode(encoding))
    assert loaded.encoding == label
    assert list(loaded.df.columns) == ["日付", "商品名", "単価", "数量"]
    assert loaded.df.iloc[0]["商品名"] == "ｶﾌｪﾗﾃ"  # 文字化けしていない


def test_read_xlsx_converts_cells_to_text():
    wb = Workbook()
    ws = wb.active
    ws.append(["日付", "数量"])
    ws.append([date(2026, 11, 5), 3])
    buf = io.BytesIO()
    wb.save(buf)
    loaded = proc.read_file("test.xlsx", buf.getvalue())
    assert loaded.encoding == "Excel"
    assert loaded.df.iloc[0].tolist() == ["2026-11-05", "3"]


def test_read_unsupported_and_broken_files():
    with pytest.raises(proc.FileReadError):
        proc.read_file("memo.txt", b"abc")
    with pytest.raises(proc.FileReadError):
        proc.read_file("broken.xlsx", b"not an excel file")
    with pytest.raises(proc.FileReadError):
        proc.read_file("empty.csv", b"")


# ---------------------------------------------------------------------------
# 値の解釈
# ---------------------------------------------------------------------------

@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("¥1,200", 1200), ("￥1,200", 1200), ("1,200円", 1200), ("１２００", 1200),
        ("1200", 1200), ("△500", -500), ("▲500", -500), ("(500)", -500), ("12.5", 12.5),
        ("\\980", 980),  # Shift-JIS の ¥ がバックスラッシュとして読まれたケース
        ("abc", None), ("", None), ("2026/11/01", None),
    ],
)
def test_parse_number(raw, expected):
    assert proc.parse_number(raw) == expected


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("2026/11/01", date(2026, 11, 1)), ("2026-11-01", date(2026, 11, 1)),
        ("2026/1/5", date(2026, 1, 5)), ("2026年11月3日", date(2026, 11, 3)),
        ("２０２６／１１／０１", date(2026, 11, 1)), ("2026-11-01 09:30:00", date(2026, 11, 1)),
        ("令和8年11月1日", date(2026, 11, 1)), ("R8.11.1", date(2026, 11, 1)),
        ("平成元年1月8日", date(1989, 1, 8)),
        ("2026/13/45", None), ("11/01", None), ("カフェラテ", None),
    ],
)
def test_parse_date(raw, expected):
    assert proc.parse_date(raw) == expected


def test_normalize_text():
    assert proc.normalize_text("ｶﾌｪﾗﾃ") == "カフェラテ"
    assert proc.normalize_text("ﾌﾞﾚﾝﾄﾞ") == "ブレンド"  # 濁点も結合される
    assert proc.normalize_text("　ＡＢＣ１２３ ") == "ABC123"
    assert proc.normalize_text("   ") is None


def test_normalize_column_names():
    assert proc.normalize_column_names([" 商品名 ", "単価　", "", "単価"]) == ["商品名", "単価", "列3", "単価_2"]


# ---------------------------------------------------------------------------
# 統合・クリーニング
# ---------------------------------------------------------------------------

def _file(name: str, rows: list[list], columns: list[str]) -> proc.LoadedFile:
    return proc.LoadedFile(name=name, df=pd.DataFrame(rows, columns=columns, dtype=object), encoding="test")


@pytest.fixture
def dirty_files():
    a = _file(
        "a.csv",
        [
            ["2026/11/01", "ｶﾌｪﾗﾃ", "¥520", "２"],
            ["2026-11-02", "チーズケーキ ", "600円", "1"],
            [None, None, None, None],                 # 空行
            ["2026/11/01", "ｶﾌｪﾗﾃ", "¥520", "２"],   # 完全重複
            ["  ", "", None, " "],                    # 空白だけの行も空行扱い
        ],
        [" 日付 ", "商品名", "単価", "数量 "],
    )
    b = _file(
        "b.xlsx",
        [
            ["2026-11-01", "カフェラテ", "520", "2"],  # a の1行目と表記違いの同一データ → 重複
            ["2026年11月3日", "サンドイッチ", "1,780", "3"],
        ],
        ["日付", "商品名　", "単価 ", "数量"],
    )
    return [a, b]


def test_clean_and_merge_full(dirty_files):
    df, report = proc.clean_and_merge(dirty_files)

    # 列名ゆれで列が分裂していない（元ファイル名 + 4列 + 売上金額）
    assert list(df.columns) == ["元ファイル名", "日付", "商品名", "単価", "数量", "売上金額"]

    # 空行2・重複2（a内の完全重複 + 表記違いの b の行）
    assert report.file_count == 2
    assert report.original_rows == 7
    assert report.removed_empty_rows == 2
    assert report.removed_duplicates == 2
    assert report.final_rows == len(df) == 3

    # 日付統一・金額数値化・売上金額
    assert df["日付"].tolist() == ["2026-11-01", "2026-11-02", "2026-11-03"]
    assert df["単価"].tolist() == [520, 600, 1780]
    assert str(df["単価"].dtype) == "Int64"
    assert df["売上金額"].tolist() == [1040, 600, 5340]
    assert df["商品名"].tolist() == ["カフェラテ", "チーズケーキ", "サンドイッチ"]
    assert df["元ファイル名"].tolist() == ["a.csv", "a.csv", "b.xlsx"]

    assert report.date_columns == ["日付"]
    assert report.numeric_columns == ["単価", "数量", "売上金額"]
    assert report.added_columns == ["売上金額"]
    assert report.fixed_cells > 0
    assert report.needs_review == {}


def test_options_off_keeps_raw(dirty_files):
    opts = proc.CleanOptions(
        normalize_columns=True, drop_empty_rows=False, normalize_text=False, convert_numeric=False,
        normalize_dates=False, drop_duplicates=False, add_source=False, add_sales_amount=True,
    )
    df, report = proc.clean_and_merge(dirty_files, opts)
    assert "元ファイル名" not in df.columns
    assert "売上金額" not in df.columns  # 数値化していないので計算しない
    assert len(df) == 7
    assert report.removed_rows == 0
    assert df["単価"].iloc[0] == "¥520"


def test_numeric_detection_skips_codes_and_reports_failures():
    f = _file(
        "c.csv",
        [["0012", "1,000", "-"], ["0345", "2,000", "500"], ["0999", "3,000", "要確認"],
         ["0100", "4,000", "700"], ["0200", "5,000", "800"], ["0300", "6,000", "900"]],
        ["品番", "金額", "値引"],
    )
    df, report = proc.clean_and_merge([f])
    assert df["品番"].tolist()[0] == "0012"  # 先頭0のコードは数値化しない
    assert df["金額"].tolist() == [1000, 2000, 3000, 4000, 5000, 6000]
    assert report.needs_review == {"値引": 1}  # 「-」は空欄扱い、「要確認」は変換失敗


def test_sample_data_pipeline():
    files = [proc.read_file(n, b) for n, b in proc.make_sample_files()]
    assert [f.encoding for f in files] == ["Shift-JIS（cp932）", "Excel", "UTF-8（BOM付き）"]
    df, report = proc.clean_and_merge(files)
    assert report.removed_duplicates > 0 and report.removed_empty_rows > 0
    assert {"日付", "店舗", "商品名", "単価", "数量", "売上金額", "担当者"} <= set(df.columns)
    assert df["日付"].str.fullmatch(r"\d{4}-\d{2}-\d{2}").all()
    # 半角カナ・全角などの表記ゆれが5商品に集約されている
    assert set(df["商品名"]) == {"ブレンドコーヒー", "カフェラテ", "チーズケーキ", "サンドイッチ", "コーヒー豆(200g)"}
    assert (df["売上金額"] == df["単価"] * df["数量"]).all()


def test_summarize_and_savings():
    df = pd.DataFrame({"商品名": ["A", "B", "A", None], "売上金額": pd.array([100, 300, 250, 50], dtype="Int64")})
    s = proc.summarize(df, "商品名", "売上金額")
    assert s["商品名"].tolist() == ["A", "B", "(空欄)"]
    assert s["売上金額"].tolist() == [350, 300, 50]
    assert proc.estimate_savings(10, 1500, 0.8) == (96.0, 144000)
    assert proc.estimate_savings(-5, 1500) == (0, 0)


# ---------------------------------------------------------------------------
# Excel 出力
# ---------------------------------------------------------------------------

def test_build_excel(dirty_files):
    df, report = proc.clean_and_merge(dirty_files)
    data = proc.build_excel(df, report, "商品名", "売上金額")

    wb = load_workbook(io.BytesIO(data))
    assert wb.sheetnames == ["統合データ", "自動集計"]

    ws = wb["統合データ"]
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == "A1:F4"
    assert ws["A1"].font.bold and ws["A1"].fill.fgColor.rgb.endswith("1E3A5F")
    assert ws["D2"].value == 520 and ws["D2"].number_format == "#,##0"
    assert ws["B2"].is_date  # 日付はExcelの日付型で出力
    assert ws.column_dimensions["A"].width >= 8

    ws2 = wb["自動集計"]
    assert [c.value for c in ws2[1]] == ["商品名", "売上金額（合計）", "構成比"]
    assert [ws2.cell(row=r, column=1).value for r in range(2, 5)] == ["サンドイッチ", "カフェラテ", "チーズケーキ"]
    assert ws2["A5"].value == "総計"
    assert ws2["B5"].value == "=SUM(B2:B4)"
    assert len(ws2._charts) == 1

    with zipfile.ZipFile(io.BytesIO(data)) as z:
        assert any(n.startswith("xl/charts/chart") for n in z.namelist())


def test_build_excel_without_numeric_columns():
    df = pd.DataFrame({"メモ": ["a", "b"]})
    data = proc.build_excel(df, proc.CleanReport(), None, None)
    wb = load_workbook(io.BytesIO(data))
    assert wb.sheetnames == ["統合データ", "自動集計"]
    assert "ありませんでした" in wb["自動集計"]["A1"].value
