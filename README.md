# eBay Data Fetcher

eBayの特定セラーの出品データを取得し、Excelファイルに出力するデスクトップアプリケーション。

## 概要

セラー名・ウォッチ数・販売数の閾値を指定すると、eBay Finding APIとスクレイピングを組み合わせて商品情報を収集し、`.xlsx` 形式で保存します。

## 機能

- セラー名を指定して全出品商品を取得
- ウォッチ数・販売数でフィルタリング
- 商品詳細ページをスクレイピングして販売数を取得
- 結果を Excel ファイルに出力（`{seller_name}_ebay_data_{date}.xlsx`）
- tkinter による GUI（進捗バー付き）

## 出力項目

| 項目 | 説明 |
|------|------|
| Item ID | 商品ID |
| Title | 商品タイトル |
| URL | 商品ページURL |
| 販売価格 / 通貨 | 現在価格と通貨 |
| Location | 出品者所在地 |
| Watch | ウォッチ数 |
| Total Sold | 総販売数 |
| 販売開始 / 販売日数 | 出品日と経過日数 |
| Condition | 商品状態 |
| 販売状態 | アクティブ等の状態 |
| offer | ベストオファー有無 |
| handlingTime | 発送準備日数 |
| ジャンル | カテゴリ名 |

## セットアップ

### 必要条件

- Python 3.10 以上
- [Poetry](https://python-poetry.org/)

### インストール

```bash
git clone <repository-url>
cd ebay_scrayping
poetry install
```

### eBay API キーの設定

[ebay_scrayping.py](ebay_scrayping.py) の以下の変数を自身の API キーに書き換えてください。

```python
ebay_app_id = "YOUR_APP_ID"
clientSecret = "YOUR_CLIENT_SECRET"
```

eBay Developer アカウントは [https://developer.ebay.com](https://developer.ebay.com) から取得できます。

## 使い方

```bash
poetry run python ebay_scrayping.py
```

1. **Seller Name** にeBayのセラーIDを入力
2. **Watch Count** にフィルタするウォッチ数の最小値を入力
3. **Sold Count** にフィルタする販売数の最小値を入力
4. **Submit** をクリックして実行
5. 完了後、カレントディレクトリに `{seller_name}_ebay_data_{date}.xlsx` が生成されます

## 依存ライブラリ

| ライブラリ | 用途 |
|-----------|------|
| requests | HTTP リクエスト |
| beautifulsoup4 (bs4) | HTML スクレイピング |
| lxml | HTMLパーサー |
| openpyxl | Excel ファイル生成 |
| pandas | データ処理 |
| tqdm | 進捗バー表示 |
| pytz | タイムゾーン処理 |
