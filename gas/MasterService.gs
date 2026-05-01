// =====================================================
// MasterService.gs — 商品マスタの読み込み・索引生成
// =====================================================

const MasterService = (function () {

  function loadAll() {
    const ssId = getProp_("MASTER_SHEET_ID", true);
    const ss = SpreadsheetApp.openById(ssId);
    const sheet = ss.getSheets()[0];
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return { headers: [], rows: [] };

    const headers = values[0].map((h) => String(h).trim());
    const rows = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (row.every((c) => c === "" || c === null)) continue;
      const obj = {};
      for (let j = 0; j < headers.length; j++) {
        obj[headers[j]] = row[j] == null ? "" : String(row[j]).trim();
      }
      rows.push(obj);
    }
    return { headers: headers, rows: rows };
  }

  return { loadAll: loadAll };
})();
