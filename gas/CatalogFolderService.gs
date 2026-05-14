// =====================================================
// CatalogFolderService.gs — CATALOG_FOLDER_ID 内のファイルを順次OCR
// =====================================================

const CatalogFolderService = (function () {

  function analyzeAll() {
    const folderId = getProp_("CATALOG_FOLDER_ID", true);
    Logger.log("analyzeAll: CATALOG_FOLDER_ID 値=[" + folderId + "] 長さ=" + folderId.length + " 実行ユーザ=" + Session.getActiveUser().getEmail());
    const folder = DriveApp.getFolderById(folderId);
    Logger.log("analyzeAll: 処理前フォルダ='" + folder.getName() + "' id=" + folderId);
    const files = folder.getFiles();

    // 処理後フォルダ（任意、未設定なら移動しない）
    const processedFolderId = getProp_("CATALOG_PROCESSED_FOLDER_ID", false);
    let processedFolder = null;
    if (processedFolderId) {
      try {
        processedFolder = DriveApp.getFolderById(processedFolderId);
        Logger.log("analyzeAll: 処理後フォルダ='" + processedFolder.getName() + "' id=" + processedFolderId);
      } catch (e) {
        throw new Error("CATALOG_PROCESSED_FOLDER_ID のフォルダを開けません: " + e.message);
      }
    } else {
      Logger.log("analyzeAll: 処理後フォルダ未設定（ファイル移動しない）");
    }

    const processedIds = SheetService.getProcessedFileIds();
    Logger.log("analyzeAll: 既処理FileID件数=" + processedIds.size);

    let processed = 0;
    let skipped = 0;
    let moved = 0;
    let seenCount = 0;
    const errors = [];
    const newCaseIds = [];

    while (files.hasNext()) {
      const file = files.next();
      const fileId = file.getId();
      const fileName = file.getName();
      const mime = file.getMimeType();
      seenCount++;
      Logger.log("analyzeAll: file[" + seenCount + "] name='" + fileName + "' mime=" + mime + " id=" + fileId);

      if (!/^image\/|application\/pdf/.test(mime)) {
        Logger.log("  → mime不一致でスキップ");
        continue;
      }
      if (processedIds.has(fileId)) {
        Logger.log("  → 既処理FileIDのためスキップ");
        skipped++;
        continue;
      }
      Logger.log("  → 処理対象。OCR開始");

      try {
        const blob = file.getBlob();
        const base64 = Utilities.base64Encode(blob.getBytes());
        const ocr = OcrService.extract(base64, mime);

        const project = {
          catalogFileName: fileName,
          catalogFileId: fileId,
          status: "解析済み",
          shipping_date: (ocr.page_info && ocr.page_info.shipping_date) || "",
          deadline: (ocr.page_info && ocr.page_info.deadline) || "",
          memo: ""
        };
        const products = (ocr.products || []).map(function (p) {
          return {
            series: p.series || "",
            name: p.name || "",
            quantity: p.quantity || "",
            size: p.size || "",
            package_size: p.package_size || "",
            capacity: p.capacity || "",
            box_spec: p.box_spec || "",
            weight: p.weight || "",
            material: p.material || "",
            origin: p.origin || "",
            price: p.price || "",
            supplier_code: p.supplier_code || "",
            maker_code: p.maker_code || "",
            jan: p.jan || "",
            match_status: "",
            completed: false
          };
        });

        const caseId = SheetService.saveProject(project, products);
        newCaseIds.push(caseId);
        processed++;

        // OCR成功時のみ「処理後フォルダ」に移動
        if (processedFolder) {
          try {
            file.moveTo(processedFolder);
            moved++;
          } catch (mvErr) {
            errors.push(fileName + ": 処理は成功したがファイル移動に失敗 - " + mvErr.message);
          }
        }
      } catch (e) {
        errors.push(fileName + ": " + e.message);
      }
    }

    Logger.log("analyzeAll: 完了 seenCount=" + seenCount + " processed=" + processed + " skipped=" + skipped + " moved=" + moved + " errors=" + errors.length);

    return {
      processed: processed,
      skipped: skipped,
      moved: moved,
      errors: errors,
      newCaseIds: newCaseIds,
      folderName: folder.getName(),
      processedFolderName: processedFolder ? processedFolder.getName() : null
    };
  }

  return { analyzeAll: analyzeAll };
})();
