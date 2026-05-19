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
    .addItem("抽出データのゴースト行を掃除", "cleanExtractGhostRows")
    .addSeparator()
    .addItem("スクリプトプロパティ確認", "showScriptProperties")
    .addToUi();
}

// ---------- ゴースト行掃除 ----------
// 抽出データ シートで案件ID列が空の行を全て削除する。
// 過去の insertCheckboxes() で生まれた残骸（全列空 + 末尾に false が並ぶ行）を一掃する。
function cleanExtractGhostRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const sheet = ss.getSheetByName(SHEET_EXTRACT);
  if (!sheet) {
    ui.alert("「抽出データ」シートが見つかりません。シート初期化を先に実行してください。");
    return;
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    ui.alert("掃除対象なし", "「抽出データ」にはまだデータがありません。", ui.ButtonSet.OK);
    return;
  }
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

  // 案件ID が空の連続行範囲を収集
  const ranges = [];
  let start = -1;
  for (let i = 0; i <= ids.length; i++) {
    const isEmpty = (i < ids.length) && !String(ids[i][0] || "").trim();
    if (isEmpty && start < 0) start = i;
    else if (!isEmpty && start >= 0) {
      ranges.push({ start: start + 2, count: i - start });
      start = -1;
    }
  }

  if (!ranges.length) {
    ui.alert("掃除対象なし", "案件IDが空の行はありませんでした。", ui.ButtonSet.OK);
    return;
  }

  const totalDelete = ranges.reduce((s, r) => s + r.count, 0);
  const ok = ui.alert(
    "ゴースト行を削除しますか？",
    "案件IDが空の行を " + totalDelete + " 行削除します。\n（チェックボックスの残骸など、案件と紐付かないデータ）",
    ui.ButtonSet.YES_NO
  );
  if (ok !== ui.Button.YES) return;

  // 下から削除（インデックスのずれ回避）
  for (let i = ranges.length - 1; i >= 0; i--) {
    sheet.deleteRows(ranges[i].start, ranges[i].count);
  }

  ui.alert("完了", totalDelete + " 行を削除しました。", ui.ButtonSet.OK);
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
    // 補完済列はチェックボックスの「データ検証」のみ適用（セルには値を書き込まない）。
    // insertCheckboxes() を使うと全行に false が書き込まれ getLastRow が膨らむため避ける。
    const doneCol = HEADERS_EXTRACT.indexOf("補完済") + 1;
    const doneRange = sheet.getRange(2, doneCol, sheet.getMaxRows() - 1, 1);
    doneRange.setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireCheckbox()
        .build()
    );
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
