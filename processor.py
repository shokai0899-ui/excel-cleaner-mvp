"""ファイル読込・統合・クリーニング・Excel出力・削減コスト診断のロジック。

Streamlit に依存しない純粋な処理だけを置く（pytest でテストしやすくするため）。
アップロードされたデータはすべてメモリ上（bytes / BytesIO）で扱い、ディスクには書き込まない。
"""

from __future__ import annotations

import io
import math
import random
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SOURCE_COL = "元ファイル名"
SALES_COL = "売上金額"
PRICE_COL = "単価"
QTY_COL = "数量"
BLANK_LABEL = "(空欄)"

# 列の型を自動判定するときの閾値（空欄以外の値のうち何割が解釈できれば変換するか）
DETECT_RATIO = 0.8
# 「空欄」とみなす記号（数値・日付列の判定で失敗扱いにしない）
PLACEHOLDERS = {"-", "ー", "―", "－", "なし", "N/A", "n/a", "NA", "null", "NULL"}
# 数値に見えても数値化しない列（先頭の 0 が消えると困るコード類）
ID_LIKE_WORDS = ("コード", "ID", "Id", "id", "番号", "No", "NO", "電話", "TEL", "Tel", "郵便", "〒")

HEADER_FILL = PatternFill(fill_type="solid", fgColor="1E3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill(fill_type="solid", fgColor="E8EEF6")
THIN_BORDER = Border(bottom=Side(style="thin", color="C7D0DD"))


class FileReadError(Exception):
    """ファイルを読み込めなかったときのエラー（メッセージは画面にそのまま表示できる日本語）。"""


@dataclass
class LoadedFile:
    name: str
    df: pd.DataFrame  # 全セルを文字列（または欠損）として読み込んだ「元データ」
    encoding: str  # 表示用（例: "Shift-JIS（cp932）", "Excel"）


@dataclass
class CleanOptions:
    normalize_columns: bool = True
    drop_empty_rows: bool = True
    normalize_text: bool = True
    convert_numeric: bool = True
    normalize_dates: bool = True
    drop_duplicates: bool = True
    add_source: bool = True
    add_sales_amount: bool = True


@dataclass
class CleanReport:
    file_count: int = 0
    original_rows: int = 0
    final_rows: int = 0
    removed_empty_rows: int = 0
    removed_duplicates: int = 0
    fixed_cells: int = 0
    numeric_columns: list[str] = field(default_factory=list)
    date_columns: list[str] = field(default_factory=list)
    added_columns: list[str] = field(default_factory=list)
    # 列名 → 変換できず要確認になったセル数
    needs_review: dict[str, int] = field(default_factory=dict)

    @property
    def removed_rows(self) -> int:
        return self.removed_empty_rows + self.removed_duplicates


# ---------------------------------------------------------------------------
# 読込
# ---------------------------------------------------------------------------

def detect_encoding(data: bytes) -> tuple[str, str]:
    """CSV の文字コードを判定し、(Pythonでの名前, 表示名) を返す。"""
    if data.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig", "UTF-8（BOM付き）"
    for enc, label in (("utf-8", "UTF-8"), ("cp932", "Shift-JIS（cp932）")):
        try:
            data.decode(enc)
        except UnicodeDecodeError:
            continue
        return enc, label
    raise FileReadError("文字コードを判別できませんでした（UTF-8 / Shift-JIS で保存し直してください）。")


def _to_text(v: object) -> str | None:
    """セルの値を文字列にそろえる（Excel の日付・数値も一旦文字列にして同じ処理に通す）。"""
    if v is None:
        return None
    if isinstance(v, (pd.Timestamp, datetime)):
        if pd.isna(v):
            return None
        if (v.hour, v.minute, v.second) == (0, 0, 0):
            return v.strftime("%Y-%m-%d")
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        if math.isnan(v):
            return None
        if v.is_integer():
            return str(int(v))
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return str(v)


def _as_text_frame(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.columns = [(_to_text(c) or "") for c in df.columns]
    for i in range(out.shape[1]):
        out.isetitem(i, out.iloc[:, i].map(_to_text))
    return out


def read_file(name: str, data: bytes) -> LoadedFile:
    """CSV / xlsx / xls のバイト列を DataFrame に読み込む（ディスクには保存しない）。"""
    lower = name.lower()
    try:
        if lower.endswith(".csv"):
            enc, label = detect_encoding(data)
            text = data.decode(enc)
            df = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False, na_values=[""])
            first_line = text.split("\n", 1)[0]
            if df.shape[1] == 1 and "\t" in first_line:  # タブ区切りだった場合
                df = pd.read_csv(io.StringIO(text), sep="\t", dtype=str, keep_default_na=False, na_values=[""])
        elif lower.endswith((".xlsx", ".xls")):
            engine = "xlrd" if lower.endswith(".xls") else "openpyxl"
            df = pd.read_excel(io.BytesIO(data), sheet_name=0, dtype=object, engine=engine)
            label = "Excel"
        else:
            raise FileReadError("対応していない形式です（.csv / .xlsx / .xls のみ）。")
    except FileReadError:
        raise
    except pd.errors.EmptyDataError as e:
        raise FileReadError("ファイルが空です。") from e
    except Exception as e:  # 壊れたファイル等。詳細は画面に出さない
        raise FileReadError("ファイルを読み込めませんでした（破損・パスワード付き・形式違いの可能性）。") from e
    return LoadedFile(name=name, df=_as_text_frame(df), encoding=label)


# ---------------------------------------------------------------------------
# 値の正規化・解釈
# ---------------------------------------------------------------------------

def normalize_text(v: object) -> object:
    """NFKC 正規化（全角英数→半角、半角カナ→全角カナ）＋前後空白除去。空になったら欠損。"""
    if not isinstance(v, str):
        return v
    s = unicodedata.normalize("NFKC", v).strip()
    return s if s else None


def _dedupe_names(names: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    result = []
    for n in names:
        if n in seen:
            seen[n] += 1
            result.append(f"{n}_{seen[n]}")
        else:
            seen[n] = 1
            result.append(n)
    return result


def normalize_column_names(columns) -> list[str]:
    names = []
    for i, c in enumerate(columns, start=1):
        s = unicodedata.normalize("NFKC", str(c)).strip()
        names.append(s or f"列{i}")
    return _dedupe_names(names)


_NUM_RE = re.compile(r"\d+(?:\.\d+)?")


def parse_number(v: object) -> float | None:
    """「¥1,200」「1,200円」「１２００」「△500」「(500)」などを数値にする。解釈できなければ None。"""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return None if (isinstance(v, float) and math.isnan(v)) else float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip()
    s = re.sub(r"[\s,¥\\円$]", "", s)
    negative = False
    if s[:1] in ("△", "▲", "-", "−"):
        negative, s = True, s[1:]
    elif s.startswith("(") and s.endswith(")"):
        negative, s = True, s[1:-1]
    if not _NUM_RE.fullmatch(s):
        return None
    n = float(s)
    return -n if negative else n


_DATE_RE = re.compile(
    r"(\d{4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})\s*日?(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?"
)
_WAREKI_RE = re.compile(r"(令和|平成|昭和|R|H|S)\s*(\d{1,2}|元)\s*[年/\-.]\s*(\d{1,2})\s*[月/\-.]\s*(\d{1,2})\s*日?")
_ERA_BASE = {"令和": 2018, "R": 2018, "平成": 1988, "H": 1988, "昭和": 1925, "S": 1925}
_COMPACT_RE = re.compile(r"(\d{4})(\d{2})(\d{2})")


def parse_date(v: object, allow_compact: bool = False) -> date | None:
    """日付の表記ゆれ（2026/11/01, 2026-11-01, 2026年11月1日, R8.11.1 など）を解釈する。"""
    if not isinstance(v, str):
        return None
    s = unicodedata.normalize("NFKC", v).strip()
    try:
        if m := _DATE_RE.fullmatch(s):
            return date(int(m[1]), int(m[2]), int(m[3]))
        if m := _WAREKI_RE.fullmatch(s):
            year = 1 if m[2] == "元" else int(m[2])
            return date(_ERA_BASE[m[1]] + year, int(m[3]), int(m[4]))
        if allow_compact and (m := _COMPACT_RE.fullmatch(s)):
            return date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:  # 2026/13/45 のような存在しない日付
        return None
    return None


def _is_blank(v: object) -> bool:
    if isinstance(v, str):
        return v.strip() == ""
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def _is_placeholder(v: object) -> bool:
    return isinstance(v, str) and unicodedata.normalize("NFKC", v).strip() in PLACEHOLDERS


def _text_values(s: pd.Series) -> list[str]:
    return [v for v in s.tolist() if isinstance(v, str) and not _is_blank(v) and not _is_placeholder(v)]


# ---------------------------------------------------------------------------
# 統合・クリーニング
# ---------------------------------------------------------------------------

def clean_and_merge(files: list[LoadedFile], opts: CleanOptions | None = None) -> tuple[pd.DataFrame, CleanReport]:
    """複数ファイルを縦に結合し、オプションに応じてクリーニングする。"""
    opts = opts or CleanOptions()
    report = CleanReport(file_count=len(files), original_rows=sum(len(f.df) for f in files))
    if not files:
        return pd.DataFrame(), report

    frames = []
    for f in files:
        df = f.df.copy()
        if opts.normalize_columns:
            df.columns = normalize_column_names(df.columns)
        else:
            df.columns = _dedupe_names([str(c) for c in df.columns])
        if opts.add_source:
            if SOURCE_COL in df.columns:
                df = df.drop(columns=SOURCE_COL)
            df.insert(0, SOURCE_COL, f.name)
        frames.append(df)
    merged = pd.concat(frames, ignore_index=True, sort=False)
    data_cols = [c for c in merged.columns if c != SOURCE_COL]

    # 1) 全列が空の行を削除
    if opts.drop_empty_rows and data_cols:
        blank = merged[data_cols].map(_is_blank).all(axis=1)
        report.removed_empty_rows = int(blank.sum())
        merged = merged.loc[~blank].reset_index(drop=True)

    # 2) 文字列の NFKC 正規化
    if opts.normalize_text:
        for c in data_cols:
            old = merged[c]
            new = old.map(normalize_text)
            report.fixed_cells += sum(
                1 for a, b in zip(old.tolist(), new.tolist()) if isinstance(a, str) and a != b
            )
            merged[c] = new

    # 3) 日付列の検出と YYYY-MM-DD への統一
    if opts.normalize_dates:
        for c in data_cols:
            values = _text_values(merged[c])
            if not values:
                continue
            compact = any(w in c for w in ("日付", "年月日", "date", "Date"))
            ok = sum(parse_date(v, compact) is not None for v in values)
            if ok / len(values) < DETECT_RATIO:
                continue
            report.date_columns.append(c)
            report.fixed_cells += sum(
                1 for v in values if (d := parse_date(v, compact)) is not None and d.isoformat() != v
            )
            if ok < len(values):
                report.needs_review[c] = len(values) - ok

            def _fmt(v: object, compact: bool = compact) -> object:
                d = parse_date(v, compact)
                return d.isoformat() if d is not None else v  # 解釈できない値は元のまま残す

            merged[c] = merged[c].map(_fmt)

    # 4) 金額・数値列の検出と数値型への変換
    if opts.convert_numeric:
        for c in data_cols:
            if c in report.date_columns or any(w in c for w in ID_LIKE_WORDS):
                continue
            values = _text_values(merged[c])
            if not values:
                continue
            normed = [unicodedata.normalize("NFKC", v).strip() for v in values]
            if any(re.fullmatch(r"0\d+", v) for v in normed):  # 先頭0のコード類は数値化しない
                continue
            parsed = [parse_number(v) for v in values]
            ok = sum(p is not None for p in parsed)
            if ok / len(values) < DETECT_RATIO:
                continue
            report.numeric_columns.append(c)
            report.fixed_cells += sum(
                1 for v, p in zip(normed, parsed) if p is not None and not _NUM_RE.fullmatch(v)
            )
            if ok < len(values):
                report.needs_review[c] = len(values) - ok
            nums = [parse_number(v) if isinstance(v, str) else None for v in merged[c].tolist()]
            if all(n is None or float(n).is_integer() for n in nums):
                merged[c] = pd.array([None if n is None else int(n) for n in nums], dtype="Int64")
            else:
                merged[c] = pd.array(nums, dtype="Float64")

    # 5) 重複行の削除（元ファイル名は比較対象外 → 同じファイルを2回入れても重複扱い）
    if opts.drop_duplicates and data_cols:
        before = len(merged)
        merged = merged.drop_duplicates(subset=data_cols).reset_index(drop=True)
        report.removed_duplicates = before - len(merged)

    # 6) 売上金額（単価×数量）の自動計算
    if (
        opts.add_sales_amount
        and PRICE_COL in merged.columns
        and QTY_COL in merged.columns
        and pd.api.types.is_numeric_dtype(merged[PRICE_COL])
        and pd.api.types.is_numeric_dtype(merged[QTY_COL])
    ):
        name = SALES_COL if SALES_COL not in merged.columns else f"{SALES_COL}(単価×数量)"
        loc = list(merged.columns).index(QTY_COL) + 1
        merged.insert(loc, name, merged[PRICE_COL] * merged[QTY_COL])
        report.added_columns.append(name)
        report.numeric_columns.append(name)

    report.final_rows = len(merged)
    return merged, report


# ---------------------------------------------------------------------------
# 集計・コスト診断
# ---------------------------------------------------------------------------

def numeric_columns(df: pd.DataFrame) -> list[str]:
    return [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c])]


def category_columns(df: pd.DataFrame) -> list[str]:
    nums = set(numeric_columns(df))
    return [c for c in df.columns if c not in nums]


def summarize(df: pd.DataFrame, category_col: str, value_col: str) -> pd.DataFrame:
    """カテゴリ列ごとに数値列を合計し、降順に並べた表を返す。"""
    keys = df[category_col].map(lambda v: BLANK_LABEL if _is_blank(v) else str(v))
    values = pd.to_numeric(df[value_col], errors="coerce")
    grouped = values.groupby(keys, sort=False).sum().sort_values(ascending=False, kind="stable")
    return pd.DataFrame({category_col: grouped.index.astype(object), value_col: grouped.to_numpy()})


def estimate_savings(monthly_hours: float, hourly_wage: float, reduction_rate: float = 0.8) -> tuple[float, int]:
    """(年間削減時間, 年間削減人件費の目安[円]) を返す。"""
    annual_hours = max(monthly_hours, 0) * 12 * min(max(reduction_rate, 0), 1)
    return annual_hours, round(annual_hours * max(hourly_wage, 0))


# ---------------------------------------------------------------------------
# Excel 出力
# ---------------------------------------------------------------------------

def _cell_value(v: object) -> object:
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if hasattr(v, "item"):  # numpy の数値型 → Python の数値型
        return v.item()
    return v


def _display_width(v: object) -> int:
    if v is None:
        return 0
    s = f"{v:,}" if isinstance(v, (int, float)) and not isinstance(v, bool) else str(v)
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in s)


def _style_header(ws, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22


def _autofit(ws, widths: dict[int, int]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(max(w + 3, 8), 60)


def _write_data_sheet(ws, df: pd.DataFrame, report: CleanReport) -> None:
    columns = list(df.columns)
    ws.append(columns)
    num_formats: dict[int, str] = {}
    date_cols: set[int] = set()
    for i, c in enumerate(columns, start=1):
        if pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c]):
            num_formats[i] = "#,##0" if pd.api.types.is_integer_dtype(df[c]) else "#,##0.00"
        elif c in report.date_columns:
            date_cols.add(i)

    widths = {i: _display_width(c) + 2 for i, c in enumerate(columns, start=1)}  # +2 はフィルタボタン分
    for r, row in enumerate(df.itertuples(index=False, name=None), start=2):
        for i, v in enumerate(row, start=1):
            v = _cell_value(v)
            if i in date_cols and isinstance(v, str) and len(v) == 10:
                try:
                    v = date.fromisoformat(v)
                except ValueError:
                    pass
            cell = ws.cell(row=r, column=i, value=v)
            if i in num_formats:
                cell.number_format = num_formats[i]
            elif isinstance(v, date):
                cell.number_format = "yyyy-mm-dd"
            if r <= 1001:  # 列幅計算は先頭1000行で十分
                widths[i] = max(widths[i], 10 if isinstance(v, date) else _display_width(v))

    _style_header(ws, len(columns))
    ws.freeze_panes = "A2"
    if columns:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(len(df) + 1, 1)}"
    _autofit(ws, widths)


def _write_summary_sheet(ws, df: pd.DataFrame, category_col: str | None, value_col: str | None) -> None:
    if not category_col or not value_col or category_col not in df.columns or value_col not in df.columns:
        ws["A1"] = "集計できる「カテゴリ列」と「数値列」の組み合わせがありませんでした。"
        ws.column_dimensions["A"].width = 70
        return

    summary = summarize(df, category_col, value_col)
    n = len(summary)
    total_row = n + 2
    ws.append([category_col, f"{value_col}（合計）", "構成比"])
    for r, (cat, val) in enumerate(summary.itertuples(index=False, name=None), start=2):
        ws.cell(row=r, column=1, value=_cell_value(cat))
        ws.cell(row=r, column=2, value=_cell_value(val)).number_format = "#,##0"
        ws.cell(row=r, column=3, value=f"=IF($B${total_row}=0,0,B{r}/$B${total_row})").number_format = "0.0%"
        for col in (1, 2, 3):
            ws.cell(row=r, column=col).border = THIN_BORDER

    ws.cell(row=total_row, column=1, value="総計")
    ws.cell(row=total_row, column=2, value=f"=SUM(B2:B{n + 1})").number_format = "#,##0"
    ws.cell(row=total_row, column=3, value=f"=SUM(C2:C{n + 1})").number_format = "0.0%"
    for col in (1, 2, 3):
        cell = ws.cell(row=total_row, column=col)
        cell.font = Font(bold=True)
        cell.fill = TOTAL_FILL

    _style_header(ws, 3)
    ws.freeze_panes = "A2"
    widths = {1: max([_display_width(category_col), 4] + [_display_width(v) for v in summary[category_col].head(1000)])}
    widths[2] = max(_display_width(f"{value_col}（合計）"), max((_display_width(_cell_value(v)) for v in summary[value_col]), default=0) + 2)
    widths[3] = 8
    _autofit(ws, widths)

    if n == 0:
        return
    n_chart = min(n, 20)  # 項目が多すぎるとグラフが読めないため上位20件
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = f"{category_col}別 {value_col}" + ("（上位20件）" if n > n_chart else "")
    chart.y_axis.title = value_col
    chart.x_axis.title = category_col
    chart.y_axis.numFmt = "#,##0"
    chart.x_axis.delete = False  # 新しい Excel で軸が消える問題への対策
    chart.y_axis.delete = False
    chart.legend = None
    data = Reference(ws, min_col=2, min_row=1, max_row=1 + n_chart)
    cats = Reference(ws, min_col=1, min_row=2, max_row=1 + n_chart)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = "1E3A5F"
    chart.width = 22
    chart.height = 11
    ws.add_chart(chart, "E2")


def build_excel(
    df: pd.DataFrame,
    report: CleanReport,
    category_col: str | None = None,
    value_col: str | None = None,
) -> bytes:
    """「統合データ」「自動集計」の2シート構成の xlsx をメモリ上で作り、バイト列で返す。"""
    wb = Workbook()
    ws_data = wb.active
    ws_data.title = "統合データ"
    _write_data_sheet(ws_data, df, report)
    ws_sum = wb.create_sheet("自動集計")
    _write_summary_sheet(ws_sum, df, category_col, value_col)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# デモ用サンプルデータ（すべて架空のデータ）
# ---------------------------------------------------------------------------

_PRODUCTS = [
    # (正しい表記, 汚い表記のバリエーション, 単価)
    ("ブレンドコーヒー", ["ブレンドコーヒー", "ブレンドコーヒー ", "ﾌﾞﾚﾝﾄﾞｺｰﾋｰ"], 450),
    ("カフェラテ", ["カフェラテ", "ｶﾌｪﾗﾃ"], 520),
    ("チーズケーキ", ["チーズケーキ", " チーズケーキ"], 600),
    ("サンドイッチ", ["サンドイッチ", "ｻﾝﾄﾞｲｯﾁ"], 780),
    ("コーヒー豆(200g)", ["コーヒー豆(200g)", "コーヒー豆（２００ｇ）"], 1500),
]
_STAFF = ["佐藤", "鈴木", "高橋", "田中"]


def _dirty_price(rng: random.Random, price: int) -> str:
    z = str(price).translate(str.maketrans("0123456789", "０１２３４５６７８９"))
    return rng.choice([f"¥{price:,}", f"{price:,}円", z, str(price), f"￥{price}"])


def _dirty_qty(rng: random.Random, qty: int) -> str:
    return rng.choice([str(qty), str(qty), chr(ord("０") + qty)])


def _dirty_date(rng: random.Random, d: date) -> str:
    return rng.choice([d.strftime("%Y/%m/%d"), d.strftime("%Y-%m-%d"), f"{d.year}年{d.month}月{d.day}日"])


def _sample_rows(rng: random.Random, store: str, n: int) -> list[list[str]]:
    rows = []
    start = date(2026, 11, 1)
    for _ in range(n):
        _, variants, price = rng.choice(_PRODUCTS)
        d = start + timedelta(days=rng.randrange(30))
        rows.append([
            _dirty_date(rng, d), store, rng.choice(variants),
            _dirty_price(rng, price), _dirty_qty(rng, rng.randint(1, 5)), rng.choice(_STAFF),
        ])
    rows.sort(key=lambda r: parse_date(r[0]) or start)
    return rows


def _inject_dirt(rng: random.Random, rows: list[list[str]], n_dup: int, n_blank: int) -> list[list[str] | None]:
    """完全重複行と空行を混ぜる。None は空行を表す。"""
    out: list[list[str] | None] = list(rows)
    for _ in range(n_dup):
        i = rng.randrange(len(out))
        out.insert(i + 1, list(out[i]))  # type: ignore[arg-type]
    for _ in range(n_blank):
        out.insert(rng.randrange(1, len(out)), None)
    return out


def make_sample_files(seed: int = 2026) -> list[tuple[str, bytes]]:
    """「あえて汚い」架空の売上データ（渋谷店CSV[Shift-JIS]・新宿店Excel・池袋店CSV[UTF-8]）を生成する。"""
    rng = random.Random(seed)
    files: list[tuple[str, bytes]] = []

    def to_csv(header: list[str], rows: list[list[str] | None], encoding: str) -> bytes:
        lines = [",".join(header)]
        for r in rows:
            lines.append("," * (len(header) - 1) if r is None else ",".join(f'"{v}"' if "," in v else v for v in r))
        text = "\r\n".join(lines) + "\r\n"
        if encoding == "cp932":  # Shift-JIS に半角¥は無いので全角￥にする（実務ファイルと同じ）
            text = text.replace("¥", "￥")
        return text.encode(encoding)

    # 渋谷店: Shift-JIS(cp932) の CSV。列名の前後に空白
    rows = _inject_dirt(rng, _sample_rows(rng, "渋谷店", 18), n_dup=2, n_blank=2)
    header = [" 日付 ", "店舗", " 商品名 ", "単価", "数量 ", "担当者"]
    files.append(("渋谷店_売上_2026年11月.csv", to_csv(header, rows, "cp932")))

    # 新宿店: Excel。列名に全角スペース・全角文字
    rows = _inject_dirt(rng, _sample_rows(rng, "新宿店", 16), n_dup=2, n_blank=2)
    wb = Workbook()
    ws = wb.active
    ws.title = "11月売上"
    ws.append(["日付", "店舗　", "商品名　", "単価 ", "数量", "担当者　"])
    for r in rows:
        ws.append([None] * 6 if r is None else r)
    buf = io.BytesIO()
    wb.save(buf)
    files.append(("新宿店_売上_2026年11月.xlsx", buf.getvalue()))

    # 池袋店: UTF-8(BOM付き) の CSV
    rows = _inject_dirt(rng, _sample_rows(rng, "池袋店", 14), n_dup=1, n_blank=1)
    header = ["日付", " 店舗", "商品名", " 単価", "数量", "担当者 "]
    files.append(("池袋店_売上_2026年11月.csv", to_csv(header, rows, "utf-8-sig")))
    return files
