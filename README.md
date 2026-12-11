# 📊 Excel・CSV 一括統合＆自動クリーニング＆年間削減コスト診断

店舗別・月別にバラバラな Excel / CSV を、ドラッグ＆ドロップだけで「そのまま提出できる Excel」にまとめる無料ツールです。
ログイン不要・データ保存なし。**「✨ サンプルデータで試す」** ボタンで、開いて5秒で動きを確認できます。

## できること
- 複数の `.csv` / `.xlsx` / `.xls` を一括で読み込み、縦に結合
- 文字コード（UTF-8 / UTF-8 BOM付き / Shift-JIS(cp932)）を自動判別して文字化けを防止
- 自動クリーニング（サイドバーでON/OFF）
  - 列名の表記ゆれ統一（「 商品名 」「商品名　」→「商品名」）
  - 空行・重複行の削除
  - 全角英数→半角、半角カナ→全角カナ、前後の空白除去
  - 金額（`¥1,200` / `1,200円` / `１２００` / `△500`）の数値化
  - 日付（`2026/11/01` / `2026-11-01` / `2026年11月1日` / `R8.11.1`）を `YYYY-MM-DD` に統一
  - 「元ファイル名」列の追加、「単価×数量」から「売上金額」を自動計算
- 整えた Excel をダウンロード
  - 1枚目「統合データ」：色付きヘッダー・先頭行固定・フィルタ・桁区切り・列幅自動調整
  - 2枚目「自動集計」：降順の集計表、`=SUM()` 数式の総計行、棒グラフ
- 年間削減コスト診断（月間作業時間 × 時給 × 削減割合）

## 🔒 データの取り扱い
アップロードされたファイルはサーバーのメモリ上だけで処理し、ディスクやデータベースには一切保存しません。ページを閉じると破棄されます。

---

## ローカルでの起動方法（Windows / PowerShell）

```powershell
# 1. 初回のみ：仮想環境を作ってパッケージを入れる
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements-dev.txt

# 2. 毎回：仮想環境を有効化してから起動
.\.venv\Scripts\Activate.ps1
streamlit run app.py        # ブラウザで http://localhost:8501 が開きます（停止は Ctrl + C）

# テストの実行
pytest
```

> `Activate.ps1` で「スクリプトの実行が無効」と出た場合は、一度だけ
> `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` を実行してください。

Mac / Linux の場合は `source .venv/bin/activate` で有効化します。

## Streamlit Community Cloud への公開手順

1. **GitHub に Public リポジトリを作成して push する**
   ```powershell
   git add .
   git commit -m "first commit"
   git remote add origin https://github.com/<あなたのユーザー名>/excel-cleaner-mvp.git
   git push -u origin main
   ```
   push 前に `git status` で、`.venv` や実データの Excel/CSV が含まれていないことを確認してください（`.gitignore` で除外済み）。
2. [share.streamlit.io](https://share.streamlit.io) に GitHub アカウントでログイン
3. **「Create app」→「Deploy a public app from GitHub」** を選び、以下を指定
   - Repository: `<あなたのユーザー名>/excel-cleaner-mvp`
   - Branch: `main`
   - Main file path: `app.py`
   - App URL: 好きなサブドメイン（例: `excel-cleaner`）
4. **「Advanced settings」で Python バージョンを選択**（3.11 以上。選べる中で最新のものを推奨）
5. 「Deploy」を押すと数分で公開されます。以降は GitHub に push するたびに自動で更新されます。

Cloud では `requirements.txt`（本番用パッケージ）と `.streamlit/config.toml`（テーマ・アップロード上限）が自動で読み込まれます。

## ファイル構成
```
app.py                 # Streamlit の画面
processor.py           # 読込・クリーニング・Excel出力・コスト診断のロジック
tests/                 # pytest の自動テスト
.streamlit/config.toml # テーマ・アップロード上限
requirements.txt       # 本番用パッケージ
requirements-dev.txt   # 開発用パッケージ（pytest）
```

サンプルデータはすべて架空の店舗・商品・人名で、コード内で自動生成しています。
