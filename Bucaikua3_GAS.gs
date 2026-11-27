function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    const action = params.action;

    if (action === "get_records") {
      return bucaikua3GetRecords(params.sheetId, params.sheetName);
    }

    if (action === "generate_suwen") {
      return bucaikua3GenerateSuwen(
        params.templateId,
        params.folderId,
        params.titlePrefix,
        params.records
      );
    }

    return bucaikua3JsonResponse({ status: "error", message: "不支援的 action：" + action });
  } catch (err) {
    return bucaikua3JsonResponse({ status: "error", message: err.toString() });
  }
}

function bucaikua3GetRecords(sheetId, sheetName) {
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    return bucaikua3JsonResponse({ status: "error", message: "找不到補財庫工作表：" + sheetName });
  }

  const data = sheet.getDataRange().getDisplayValues();
  if (data.length === 0) {
    return bucaikua3JsonResponse({ status: "success", headers: [], records: [] });
  }

  const headers = data[0].map((h) => h.trim());
  const records = data.slice(1).map((row, idx) => {
    const obj = { _rowIndex: idx + 2 };
    headers.forEach((h, i) => {
      if (h) obj[h] = row[i];
    });
    return obj;
  });

  return bucaikua3JsonResponse({ status: "success", headers: headers, records: records });
}

function bucaikua3GenerateSuwen(templateId, folderId, titlePrefix, records) {
  const folder = DriveApp.getFolderById(folderId);
  const templateFile = DriveApp.getFileById(templateId);
  const token = ScriptApp.getOAuthToken();
  const files = [];

  (records || []).forEach((rec) => {
    const docName = `${titlePrefix}_${rec["No"] || ""}_${rec["姓名"] || "信士"}`;
    const copyFile = templateFile.makeCopy(docName, folder);
    const doc = DocumentApp.openById(copyFile.getId());
    const body = doc.getBody();

    // 依補財庫疏文標籤替換
    const fixedTags = {
      "«No»": rec["No"] || "",
      "«信士女»": rec["信士女"] || "",
      "«:»": rec["信士女"] ? ":" : "",
      "«：»": rec["信士女"] ? "：" : "",
      "«姓名»": rec["姓名"] || "",
      "«本命坤命»": rec["本命坤命"] || "",
      "«生辰年月日»": rec["生辰年月日"] || "",
      "«生辰»": rec["生辰"] || "",
      "«時»": rec["生辰"] ? "時" : "",
      "«住址»": rec["住址"] || "",
      "«歲次»": rec["歲次"] || ""
    };

    Object.entries(rec).forEach(([key, val]) => {
      if (!key.startsWith("_")) {
        body.replaceText(`«${key}»`, String(val ?? ""));
      }
    });

    Object.entries(fixedTags).forEach(([tag, val]) => {
      body.replaceText(tag, String(val ?? ""));
    });

    doc.saveAndClose();

    const exportUrl = `https://docs.google.com/feeds/download/documents/export/Export?id=${copyFile.getId()}&exportFormat=docx`;
    const resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: "Bearer " + token }
    });

    files.push({
      fileName: `${docName}.docx`,
      docxBase64: Utilities.base64Encode(resp.getBlob().getBytes()),
      docUrl: copyFile.getUrl()
    });
  });

  return bucaikua3JsonResponse({ status: "success", files: files });
}

function bucaikua3JsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}