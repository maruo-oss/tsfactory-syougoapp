// =====================================================
// シート初期化スクリプト
// バインドされたSpreadsheetに「案件管理」「抽出データ」シートを
// ヘッダー付きで自動生成する。
// 既に存在する場合はヘッダーを上書きするか確認するダイアログを出す。
// =====================================================

const SHEET_PROJECT = "案件管理";
const SHEET_EXTRACT = "抽出データ";

const HEADERS_PROJECT = [
  "案件ID",
  "カタログファイル名",
  "カタログFileID",
  "取込日時",
  "ステータス",
  "担当者",
  "商品件数",
  "入荷予定日",
  "メーカー締切",
  "出力済顧客",
  "備考",
];

const HEADERS_EXTRACT = [
  "案件ID",
  "商品行No",
  "シリーズ",
  "商品名",
  "入数",
  "サイズ",
  "パッケージサイズ",
  "容量",
  "BOX構成",
  "重さ",
  "材質",
  "原産国",
  "上代",
  "発注先コード",
  "メーカー品番",
  "JANコード",
  "マスタ照合結果",
  "補完済",
];

const STATUS_VALUES = ["解析済み", "解析編集済み", "照合済み", "最終編集済み"];
const MATCH_VALUES = ["一致", "差分あり", "未登録"];

// ---------- メニュー登録 ----------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("カタログ照合アプリ")
    .addItem("シート初期化（ヘッダー作成）", "initializeSheets")
    .addSeparator()
    .addItem("スクリプトプロパティ確認", "showScriptProperties")
    .addToUi();
}

// ---------- 初期化メイン ----------
function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  setupSheet_(ss, SHEET_PROJECT, HEADERS_PROJECT, (sheet) => {
    const statusCol = HEADERS_PROJECT.indexOf("ステータス") + 1;
    const range = sheet.getRange(2, statusCol, sheet.getMaxRows() - 1, 1);
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(STATUS_VALUES, true)
      .setAllowInvalid(false)
      .build();
    range.setDataValidation(rule);
  });

  setupSheet_(ss, SHEET_EXTRACT, HEADERS_EXTRACT, (sheet) => {
    const matchCol = HEADERS_EXTRACT.indexOf("マスタ照合結果") + 1;
    const matchRange = sheet.getRange(2, matchCol, sheet.getMaxRows() - 1, 1);
    matchRange.setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(MATCH_VALUES, true)
        .setAllowInvalid(true)
        .build()
    );
    const doneCol = HEADERS_EXTRACT.indexOf("補完済") + 1;
    const doneRange = sheet.getRange(2, doneCol, sheet.getMaxRows() - 1, 1);
    doneRange.insertCheckboxes();
  });

  setupPromptSheet_(ss);

  ui.alert("初期化完了", "「案件管理」「抽出データ」「プロンプトシート」を準備しました。", ui.ButtonSet.OK);
}

// ---------- プロンプトシート初期化 ----------
// 既存セルに内容があれば上書きせず保持。空ならデフォルトプロンプトを書き込む。
function setupPromptSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_PROMPT);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_PROMPT);
  }
  const cell = sheet.getRange(1, 1);
  const current = String(cell.getValue() || "").trim();
  if (!current) {
    cell.setValue(DEFAULT_OCR_PROMPT);
  }
  cell.setWrap(true);
  cell.setVerticalAlignment("top");
  sheet.setColumnWidth(1, 720);
  sheet.setRowHeight(1, 600);
}

// ---------- 内部ユーティリティ ----------
function setupSheet_(ss, name, headers, onAfter) {
  let sheet = ss.getSheetByName(name);
  const ui = SpreadsheetApp.getUi();

  if (sheet) {
    const res = ui.alert(
      `シート「${name}」は既に存在します`,
      "ヘッダーを上書きしますか？（データはそのまま残ります）",
      ui.ButtonSet.YES_NO
    );
    if (res !== ui.Button.YES) return;
  } else {
    sheet = ss.insertSheet(name);
  }

  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers]);
  headerRange
    .setFontWeight("bold")
    .setBackground("#4f46e5")
    .setFontColor("#ffffff")
    .setHorizontalAlignment("center");

  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);

  const lastCol = sheet.getMaxColumns();
  if (lastCol > headers.length) {
    sheet.deleteColumns(headers.length + 1, lastCol - headers.length);
  }

  if (typeof onAfter === "function") onAfter(sheet);
}

// ---------- スクリプトプロパティ確認 ----------
function showScriptProperties() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const required = [
    "GEMINI_API_KEY",
    "GEMINI_MODEL",
    "OUTPUT_FOLDER_ID",
    "CATALOG_FOLDER_ID",
    "CATALOG_PROCESSED_FOLDER_ID",
    "MASTER_SHEET_ID",
    "CUSTOMER_TEMPLATE_FOLDER_ID",
  ];
  const lines = required.map((k) => {
    const v = props[k];
    const status = v ? "✓ 設定済" : "✗ 未設定";
    const display = k === "GEMINI_API_KEY" && v ? v.slice(0, 6) + "..." : (v || "(未設定)");
    return `${status}  ${k} = ${display}`;
  });
  SpreadsheetApp.getUi().alert("スクリプトプロパティ", lines.join("\n"), SpreadsheetApp.getUi().ButtonSet.OK);
}
