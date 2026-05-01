// =====================================================
// CatalogFolderService.gs — CATALOG_FOLDER_ID 内のファイルを順次OCR
// =====================================================

const CatalogFolderService = (function () {

  function analyzeAll() {
    const folderId = getProp_("CATALOG_FOLDER_ID", true);
    const folder = DriveApp.getFolderById(folderId);
    const files = folder.getFiles();

    const processedIds = SheetService.getProcessedFileIds();

    let processed = 0;
    let skipped = 0;
    const errors = [];
    const newCaseIds = [];

    while (files.hasNext()) {
      const file = files.next();
      const fileId = file.getId();
      const fileName = file.getName();
      const mime = file.getMimeType();

      if (!/^image\/|application\/pdf/.test(mime)) {
        continue;
      }
      if (processedIds.has(fileId)) {
        skipped++;
        continue;
      }

      try {
        const blob = file.getBlob();
        const base64 = Utilities.base64Encode(blob.getBytes());
        const ocr = OcrService.extract(base64, mime);

        const project = {
          catalogFileName: fileName,
          catalogFileId: fileId,
          status: "読込済",
          shipping_date: (ocr.page_info && ocr.page_info.shipping_date) || "",
          deadline: (ocr.page_info && ocr.page_info.deadline) || "",
          supplier_code: (ocr.page_info && ocr.page_info.supplier_code) || "",
          memo: ""
        };
        const products = (ocr.products || []).map(function (p) {
          return {
            series: p.series || "",
            name: p.name || "",
            quantity: p.quantity || "",
            size: p.size || "",
            package_size: p.package_size || "",
            weight: p.weight || "",
            material: p.material || "",
            origin: p.origin || "",
            target_age: p.target_age || "",
            price: p.price || "",
            maker_code: p.maker_code || "",
            jan: p.jan || "",
            match_status: "",
            completed: false
          };
        });

        const caseId = SheetService.saveProject(project, products);
        newCaseIds.push(caseId);
        processed++;
      } catch (e) {
        errors.push(fileName + ": " + e.message);
      }
    }

    return {
      processed: processed,
      skipped: skipped,
      errors: errors,
      newCaseIds: newCaseIds,
      folderName: folder.getName()
    };
  }

  return { analyzeAll: analyzeAll };
})();
