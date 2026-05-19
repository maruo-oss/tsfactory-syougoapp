// =====================================================
// Code.gs — Webアプリエントリポイント・RPC関数
// =====================================================

/** Webアプリとして開かれた時に呼ばれる */
function doGet() {
  return HtmlService.createTemplateFromFile("index")
    .evaluate()
    .setTitle("カタログOCR & 商品マスタ照合アプリ")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/** index.html から <?!= include('xxx') ?> で読み込むためのヘルパ */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/** スクリプトプロパティ取得（必須キーが欠けていたら例外） */
function getProp_(key, required) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  if (required && !v) throw new Error(`スクリプトプロパティ「${key}」が未設定です`);
  return v;
}

// ---------- フロントから呼ばれるRPC ----------

/** CATALOG_FOLDER_ID 内のカタログを一括解析 */
function rpcAnalyzeCatalogFolder() {
  Logger.log("rpcAnalyzeCatalogFolder: 呼び出された");
  try {
    Logger.log("rpcAnalyzeCatalogFolder: CatalogFolderService.analyzeAll を呼ぶ");
    const result = CatalogFolderService.analyzeAll();
    Logger.log("rpcAnalyzeCatalogFolder: 成功 result=" + JSON.stringify(result));
    return { ok: true, data: result };
  } catch (e) {
    Logger.log("rpcAnalyzeCatalogFolder: 例外発生 message=" + (e && e.message) + " stack=" + (e && e.stack));
    return { ok: false, error: e.message };
  }
}

/** 診断用：現在スクリプトがバインドされているSpreadsheetの情報を出力 */
function debugActiveSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    Logger.log("ERROR: バインドされたSpreadsheetがありません（スタンドアロンスクリプト）");
    return;
  }
  Logger.log("=== 現在のActiveSpreadsheet ===");
  Logger.log("名前: " + ss.getName());
  Logger.log("ID:   " + ss.getId());
  Logger.log("URL:  " + ss.getUrl());
  Logger.log("");
  Logger.log("=== シート一覧 ===");
  ss.getSheets().forEach((sh) => {
    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    const hidden = sh.isSheetHidden() ? " [非表示]" : "";
    Logger.log("'" + sh.getName() + "' rows=" + lastRow + " cols=" + lastCol + hidden);
  });
  Logger.log("");
  Logger.log("=== 抽出データ シート先頭5行 ===");
  const ex = ss.getSheetByName("抽出データ");
  if (!ex) {
    Logger.log("ERROR: 抽出データ シートが見つかりません");
    return;
  }
  const lastRow = ex.getLastRow();
  const lastCol = ex.getLastColumn();
  Logger.log("lastRow=" + lastRow + " lastCol=" + lastCol);
  if (lastRow >= 1) {
    const data = ex.getRange(1, 1, Math.min(lastRow, 5), lastCol).getValues();
    data.forEach((row, i) => Logger.log("row[" + (i + 1) + "]: " + JSON.stringify(row)));
  }
}

/** 商品マスタ全件をフロントへ返す（照合表示・差分計算は当面フロント側でも見せたいため） */
function rpcLoadMaster() {
  try {
    const rows = MasterService.loadAll();
    return { ok: true, data: rows };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/** 案件＋抽出データを保存（既存案件は上書き） */
function rpcSaveProject(project, products) {
  try {
    const caseId = SheetService.saveProject(project, products);
    return { ok: true, data: { caseId: caseId } };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/** 案件一覧を取得 */
function rpcListProjects() {
  try {
    return { ok: true, data: SheetService.listProjects() };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/** 案件詳細（抽出データ含む）を取得 */
function rpcGetProject(caseId) {
  try {
    return { ok: true, data: SheetService.getProject(caseId) };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/** マスタを保存（全件上書き） */
function rpcSaveMaster(headers, rows) {
  try {
    const result = MasterEditService.saveAll(headers, rows);
    return { ok: true, data: result };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/** マスタCSVを取込 (mode: 'overwrite' or 'append') */
function rpcImportMasterCsv(csvText, mode) {
  try {
    const result = MasterEditService.importCsv(csvText, mode);
    return { ok: true, data: result };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/** 商品マスタのスプレッドシートURLを返す */
function rpcGetMasterSheetUrl() {
  try {
    const ssId = getProp_("MASTER_SHEET_ID", true);
    const ss = SpreadsheetApp.openById(ssId);
    return { ok: true, data: { url: ss.getUrl() } };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/** 案件のステータスを更新 */
function rpcUpdateStatus(caseId, status) {
  try {
    return { ok: true, data: SheetService.updateStatus(caseId, status) };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/** スクリプトプロパティの設定状況を返す（API Keyは伏字） */
function rpcGetPropsStatus() {
  const required = [
    "GEMINI_API_KEY",
    "GEMINI_MODEL",
    "OUTPUT_FOLDER_ID",
    "CATALOG_FOLDER_ID",
    "MASTER_SHEET_ID",
    "CUSTOMER_TEMPLATE_FOLDER_ID",
  ];
  const props = PropertiesService.getScriptProperties().getProperties();
  const status = required.map((k) => ({
    key: k,
    set: !!props[k],
    value: k === "GEMINI_API_KEY" && props[k] ? props[k].slice(0, 6) + "..." : (props[k] || ""),
  }));
  return { ok: true, data: status };
}
