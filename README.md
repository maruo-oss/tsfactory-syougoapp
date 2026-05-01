# カタログ照合アプリ

Google Apps Script で構築したカタログOCR・商品マスタ照合・顧客フォーマット出力Webアプリ。

## 概要

商品部のデザイナーから受領するカタログ（PDF/画像）をGemini Vision APIでOCRし、商品マスタと照合・編集して顧客別フォーマットに出力するワークフローを支援します。

## 機能

- **📊 全体一覧** — 案件をステータス別にカンバン表示
- **📂 カタログ解析** — Driveフォルダ内のカタログを一括OCR
- **🔗 照合・編集** — 商品マスタとの差分表示、インライン編集
- **📚 商品マスタ** — マスタの閲覧・CSV取込・編集

## 技術スタック

- Google Apps Script (V8)
- HtmlService（フロントエンド）
- Google Spreadsheet（データ保存）
- Google Drive（ファイル保管）
- Gemini API (Vision) — OCR

## セットアップ

詳細は [`要件定義書.md`](./要件定義書.md) の「デプロイ手順」を参照。

### 必要なスクリプトプロパティ

| キー | 用途 |
|---|---|
| `GEMINI_API_KEY` | Gemini API キー |
| `GEMINI_MODEL` | 使用モデル（任意、既定 `gemini-2.5-flash`） |
| `CATALOG_FOLDER_ID` | 原本カタログのDriveフォルダID |
| `MASTER_SHEET_ID` | 商品マスタSpreadsheet ID（ネイティブGoogle Sheets） |
| `OUTPUT_FOLDER_ID` | 顧客フォーマット出力先（Phase 2） |
| `CUSTOMER_TEMPLATE_FOLDER_ID` | 顧客テンプレートフォルダ（Phase 2） |

## ファイル構成

```
gas/
├── appsscript.json
├── Code.gs                 # RPC エントリ
├── OcrService.gs           # Gemini API
├── CatalogFolderService.gs # フォルダ一括解析
├── MasterService.gs        # マスタ閲覧
├── MasterEditService.gs    # マスタ編集
├── SheetService.gs         # 案件管理 CRUD
├── Setup.gs                # シート初期化
├── index.html              # UI
├── ui_css.html             # スタイル
└── ui_js.html              # フロントJS
```

## ライセンス

社内利用。
