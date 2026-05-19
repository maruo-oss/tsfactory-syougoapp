// =====================================================
// SheetService.gs — 案件管理(親) と 抽出データ(子) の永続化
// =====================================================

const SheetService = (function () {

  const PRODUCT_FIELDS = [
    "series", "name", "quantity", "size", "package_size",
    "capacity", "box_spec",
    "weight", "material", "origin",
    "price", "supplier_code", "maker_code", "jan"
  ];

  function getSheets_() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectSheet = ss.getSheetByName(SHEET_PROJECT);
    const extractSheet = ss.getSheetByName(SHEET_EXTRACT);
    if (!projectSheet || !extractSheet) {
      throw new Error("案件管理 または 抽出データ シートが存在しません。メニューから「シート初期化」を実行してください。");
    }
    return { ss: ss, projectSheet: projectSheet, extractSheet: extractSheet };
  }

  function generateCaseId_(projectSheet) {
    const tz = Session.getScriptTimeZone() || "Asia/Tokyo";
    const today = Utilities.formatDate(new Date(), tz, "yyyyMMdd");
    const lastRow = projectSheet.getLastRow();
    let seq = 1;
    if (lastRow >= 2) {
      const ids = projectSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      const todays = ids
        .map((r) => String(r[0] || ""))
        .filter((id) => id.indexOf("J" + today + "-") === 0)
        .map((id) => parseInt(id.split("-")[1], 10) || 0);
      if (todays.length) seq = Math.max.apply(null, todays) + 1;
    }
    return "J" + today + "-" + ("000" + seq).slice(-3);
  }

  function findProjectRow_(projectSheet, caseId) {
    const lastRow = projectSheet.getLastRow();
    if (lastRow < 2) return -1;
    const target = String(caseId);
    const ids = projectSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === target) return i + 2;
    }
    return -1;
  }

  function deleteExtractRowsByCaseId_(extractSheet, caseId) {
    const lastRow = extractSheet.getLastRow();
    if (lastRow < 2) return;
    const target = String(caseId);
    const ids = extractSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]) === target) {
        extractSheet.deleteRow(i + 2);
      }
    }
  }

  // 案件ID列に実際の値がある最後の行 + 1 を返す（getLastRow はチェックボックス等の
  // ゴーストデータで膨らむことがあるため、列1の実データだけを基準にする）
  function findExtractAppendRow_(extractSheet) {
    const lastRow = extractSheet.getLastRow();
    if (lastRow < 2) return 2;
    const ids = extractSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0] || "").trim()) return i + 3;
    }
    return 2;
  }

  /**
   * project: { caseId?, catalogFileName, catalogFileId, status, owner,
   *            shipping_date, deadline, supplier_code, customers, memo }
   * products: [{ series, name, ..., jan, match_status, completed }]
   */
  function saveProject(project, products) {
    const lock = LockService.getDocumentLock();
    lock.waitLock(15000);
    try {
      const { projectSheet, extractSheet } = getSheets_();
      let caseId = project.caseId;
      let row = caseId ? findProjectRow_(projectSheet, caseId) : -1;
      const tz = Session.getScriptTimeZone() || "Asia/Tokyo";
      const now = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");

      if (!caseId || row < 0) {
        caseId = caseId || generateCaseId_(projectSheet);
        row = projectSheet.getLastRow() + 1;
      }

      const projectRow = [
        caseId,
        project.catalogFileName || "",
        project.catalogFileId || "",
        project.takenAt || now,
        project.status || "解析済み",
        project.owner || Session.getActiveUser().getEmail(),
        (products || []).length,
        project.shipping_date || "",
        project.deadline || "",
        project.customers || "",
        project.memo || ""
      ];
      projectSheet.getRange(row, 1, 1, projectRow.length).setValues([projectRow]);

      // 子テーブル：いったん削除して入れ直す
      Logger.log("saveProject: caseId=" + caseId + " products.length=" + (products ? products.length : -1) + " extractSheet=" + extractSheet.getName());
      deleteExtractRowsByCaseId_(extractSheet, caseId);
      if (products && products.length) {
        const rows = products.map((p, i) => [
          caseId,
          i + 1,
          p.series || "",
          p.name || "",
          p.quantity || "",
          p.size || "",
          p.package_size || "",
          p.capacity || "",
          p.box_spec || "",
          p.weight || "",
          p.material || "",
          p.origin || "",
          p.price || "",
          p.supplier_code || "",
          p.maker_code || "",
          p.jan || "",
          p.match_status || "",
          p.completed === true
        ]);
        const startRow = findExtractAppendRow_(extractSheet);
        Logger.log("saveProject: writing " + rows.length + " rows at row " + startRow + " (案件ID基準), cols=" + rows[0].length + ", extractSheet.getLastRow=" + extractSheet.getLastRow());
        extractSheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
        Logger.log("saveProject: extract write OK");
      }
      return caseId;
    } finally {
      lock.releaseLock();
    }
  }

  // google.script.run の戻り値に Date が含まれるとシリアライズに失敗するため、
  // セル値は文字列・数値・bool のみに正規化する。
  function normalizeCell_(v) {
    if (v == null) return "";
    if (v instanceof Date) {
      const tz = Session.getScriptTimeZone() || "Asia/Tokyo";
      return Utilities.formatDate(v, tz, "yyyy-MM-dd HH:mm:ss");
    }
    if (typeof v === "number" || typeof v === "boolean") return v;
    return String(v);
  }

  function rowToObject_(headers, row) {
    const obj = {};
    for (let i = 0; i < headers.length; i++) {
      const key = String(headers[i] || "");
      if (!key) continue;
      obj[key] = normalizeCell_(row[i]);
    }
    return obj;
  }

  function listProjects() {
    const { projectSheet } = getSheets_();
    const lastRow = projectSheet.getLastRow();
    if (lastRow < 2) return [];
    const values = projectSheet.getRange(2, 1, lastRow - 1, projectSheet.getLastColumn()).getValues();
    const headers = projectSheet.getRange(1, 1, 1, projectSheet.getLastColumn()).getValues()[0];
    return values.map((r) => rowToObject_(headers, r));
  }

  function getProject(caseId) {
    const { projectSheet, extractSheet } = getSheets_();
    const projHeaders = projectSheet.getRange(1, 1, 1, projectSheet.getLastColumn()).getValues()[0];
    const row = findProjectRow_(projectSheet, caseId);
    if (row < 0) throw new Error("案件IDが見つかりません: " + caseId);
    const projRow = projectSheet.getRange(row, 1, 1, projHeaders.length).getValues()[0];
    const project = rowToObject_(projHeaders, projRow);

    const lastRow = extractSheet.getLastRow();
    const products = [];
    if (lastRow >= 2) {
      const exHeaders = extractSheet.getRange(1, 1, 1, extractSheet.getLastColumn()).getValues()[0];
      const exData = extractSheet.getRange(2, 1, lastRow - 1, exHeaders.length).getValues();
      const target = String(caseId);
      for (const r of exData) {
        if (String(r[0]) === target) {
          products.push(rowToObject_(exHeaders, r));
        }
      }
      products.sort((a, b) => (Number(a["商品行No"]) || 0) - (Number(b["商品行No"]) || 0));
    }
    return { project: project, products: products };
  }

  function updateStatus(caseId, status) {
    const lock = LockService.getDocumentLock();
    lock.waitLock(10000);
    try {
      const { projectSheet } = getSheets_();
      const row = findProjectRow_(projectSheet, caseId);
      if (row < 0) throw new Error("案件IDが見つかりません: " + caseId);
      const headers = projectSheet.getRange(1, 1, 1, projectSheet.getLastColumn()).getValues()[0];
      const idx = headers.indexOf("ステータス");
      if (idx < 0) throw new Error("ステータス列が見つかりません");
      projectSheet.getRange(row, idx + 1).setValue(status);
      return { caseId: caseId, status: status };
    } finally {
      lock.releaseLock();
    }
  }

  function getProcessedFileIds() {
    const { projectSheet } = getSheets_();
    const lastRow = projectSheet.getLastRow();
    if (lastRow < 2) return new Set();
    const lastCol = projectSheet.getLastColumn();
    const headers = projectSheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const fileIdIdx = headers.indexOf("カタログFileID");
    if (fileIdIdx < 0) return new Set();
    const values = projectSheet.getRange(2, fileIdIdx + 1, lastRow - 1, 1).getValues();
    const set = new Set();
    values.forEach(function (r) {
      const v = String(r[0] || "").trim();
      if (v) set.add(v);
    });
    return set;
  }

  return {
    saveProject: saveProject,
    listProjects: listProjects,
    getProject: getProject,
    getProcessedFileIds: getProcessedFileIds,
    updateStatus: updateStatus,
    PRODUCT_FIELDS: PRODUCT_FIELDS
  };
})();
