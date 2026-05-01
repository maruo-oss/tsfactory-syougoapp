// =====================================================
// MasterEditService.gs — 商品マスタの編集系（取込・更新・追加）
// 閲覧系は MasterService.loadAll() を継続利用
// =====================================================

const MasterEditService = (function () {

  function getMasterSheet_() {
    const ssId = getProp_("MASTER_SHEET_ID", true);
    const ss = SpreadsheetApp.openById(ssId);
    return ss.getSheets()[0];
  }

  /** rows: Array<Object>, headers: Array<string> でマスタを完全上書き */
  function saveAll(headers, rows) {
    if (!Array.isArray(headers) || !headers.length) {
      throw new Error("ヘッダーが空です");
    }
    const lock = LockService.getDocumentLock();
    lock.waitLock(20000);
    try {
      const sheet = getMasterSheet_();
      sheet.clearContents();
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      if (rows && rows.length) {
        const matrix = rows.map(function (r) {
          return headers.map(function (h) { return r[h] != null ? r[h] : ""; });
        });
        sheet.getRange(2, 1, matrix.length, headers.length).setValues(matrix);
      }
      return { saved: rows ? rows.length : 0, headers: headers };
    } finally {
      lock.releaseLock();
    }
  }

  /** 既存に追記 */
  function appendRows(rows) {
    if (!rows || !rows.length) return { appended: 0 };
    const lock = LockService.getDocumentLock();
    lock.waitLock(20000);
    try {
      const sheet = getMasterSheet_();
      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow < 1) throw new Error("マスタにヘッダーがありません。先に取込実行してください。");
      const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
      const matrix = rows.map(function (r) {
        return headers.map(function (h) { return r[h] != null ? r[h] : ""; });
      });
      sheet.getRange(lastRow + 1, 1, matrix.length, headers.length).setValues(matrix);
      return { appended: rows.length };
    } finally {
      lock.releaseLock();
    }
  }

  /** サーバ側CSVパーサ（引用符・カンマ・改行対応） */
  function parseCsv(text) {
    const rows = [];
    let row = [], field = "", inQuote = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuote) {
        if (ch === '"' && text[i + 1] === '"') { field += '"'; i++; }
        else if (ch === '"') inQuote = false;
        else field += ch;
      } else {
        if (ch === '"') inQuote = true;
        else if (ch === ',') { row.push(field); field = ""; }
        else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ""; }
        else if (ch === '\r') { /* skip */ }
        else field += ch;
      }
    }
    if (field.length > 0 || row.length > 0) { row.push(field); rows.push(row); }
    if (rows.length === 0) return { headers: [], rows: [] };
    const headers = rows[0].map(function (h) { return String(h).trim(); });
    const dataRows = rows.slice(1)
      .filter(function (r) { return r.some(function (c) { return c && c.trim().length > 0; }); })
      .map(function (r) {
        const obj = {};
        headers.forEach(function (h, i) { obj[h] = (r[i] || "").trim(); });
        return obj;
      });
    return { headers: headers, rows: dataRows };
  }

  /** mode: 'overwrite' | 'append' */
  function importCsv(csvText, mode) {
    const parsed = parseCsv(csvText);
    if (mode === "append") {
      return appendRows(parsed.rows);
    } else {
      return saveAll(parsed.headers, parsed.rows);
    }
  }

  return {
    saveAll: saveAll,
    appendRows: appendRows,
    importCsv: importCsv,
    parseCsv: parseCsv
  };
})();
