function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    const action = params.action;

    if (action === "get_records") {
      return bycaikua3GetRecords(params.sheetId, params.sheetName);
    }

    if (action === "generate_suwen") {
      return bycaikua3GenerateSuwen(
        params.templateId,
        params.folderId,
        params.titlePrefix,
        params.records
      );
    }

    return bycaikua3JsonResponse({ status: "error", message: "不支援的 action：" + action });
  } catch (err) {
    return bycaikua3JsonResponse({ status: "error", message: err.toString() });
  }
}

function bycaikua3GetRecords(sheetId, sheetName) {
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    return bycaikua3JsonResponse({ status: "error", message: "找不到補運工作表：" + sheetName });
  }

  const data = sheet.getDataRange().getDisplayValues();
  if (data.length === 0) {
    return bycaikua3JsonResponse({ status: "success", headers: [], records: [] });
  }

  const headers = data[0].map((h) => h.trim());
  const records = data.slice(1).map((row, idx) => {
    const obj = { _rowIndex: idx + 2 };
    headers.forEach((h, i) => {
      if (h) obj[h] = row[i];
    });
    return obj;
  });

  return bycaikua3JsonResponse({ status: "success", headers: headers, records: records });
}

function bycaikua3OpenDocWithRetry(fileId, maxRetries = 4) {
  let lastError = null;
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      Utilities.sleep(500 * attempt);
      return DocumentApp.openById(fileId);
    } catch (err) {
      lastError = err;
    }
  }
  throw new Error(
    `openById 失敗（fileId: ${fileId}）：${lastError ? lastError.toString() : "未知錯誤"}`
  );
}

function bycaikua3EscapeRegex(str) {
  return String(str).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function bycaikua3ReplaceRecordTags(body, rec) {
  const noVal = rec["No"] ?? rec["No."] ?? "";
  const xinShiNvVal = rec["信士女"] ?? rec["信士/女"] ?? "";
  const mingVal = rec["本命坤命"] ?? rec["本命/坤命"] ?? "";
  const shengChenVal = rec["生辰"] ?? "";

  const fixedTags = {
    "«No»": noVal,
    "«No.»": noVal,
    "«信士女»": xinShiNvVal,
    "«信士/女»": xinShiNvVal,
    "«：»": xinShiNvVal ? "：" : "",
    "«:»": xinShiNvVal ? ":" : "",
    "«姓名»": rec["姓名"] ?? "",
    "«本命坤命»": mingVal,
    "«本命/坤命»": mingVal,
    "«生辰年月日»": rec["生辰年月日"] ?? "",
    "«生辰»": shengChenVal,
    "«時»": shengChenVal ? "時" : "",
    "«住址»": rec["住址"] ?? "",
    "«歲次»": rec["歲次"] ?? ""
  };

  Object.entries(rec).forEach(([key, val]) => {
    if (!key.startsWith("_")) {
      body.replaceText(bycaikua3EscapeRegex(`«${key}»`), String(val ?? ""));
    }
  });

  Object.entries(fixedTags).forEach(([tag, val]) => {
    body.replaceText(bycaikua3EscapeRegex(tag), String(val ?? ""));
  });
}

function bycaikua3AppendElement(targetBody, element) {
  const type = element.getType();

  if (type === DocumentApp.ElementType.PARAGRAPH) {
    targetBody.appendParagraph(element.copy());
  } else if (type === DocumentApp.ElementType.TABLE) {
    targetBody.appendTable(element.copy());
  } else if (type === DocumentApp.ElementType.LIST_ITEM) {
    targetBody.appendListItem(element.copy());
  } else if (type === DocumentApp.ElementType.HORIZONTAL_RULE) {
    targetBody.appendHorizontalRule();
  }
}

function bycaikua3GenerateSuwen(templateId, folderId, titlePrefix, records) {
  const list = Array.isArray(records) ? records : [];
  if (list.length === 0) {
    return bycaikua3JsonResponse({ status: "error", message: "沒有勾選任何資料可產出疏文。" });
  }

  const folder = DriveApp.getFolderById(folderId);
  const templateFile = DriveApp.getFileById(templateId);
  const mimeType = templateFile.getMimeType();

  if (mimeType !== MimeType.GOOGLE_DOCS) {
    return bycaikua3JsonResponse({
      status: "error",
      message: `範本檔不是原生 Google 文件（目前 MimeType：${mimeType}）。請在 Google 雲端硬碟開啟範本後點選「檔案 > 另存為 Google 文件」，再更新 secrets.toml 的範本 ID。`
    });
  }

  const mergedName = `${titlePrefix}_合併疏文_${list.length}筆`;
  const mergedFile = templateFile.makeCopy(mergedName, folder);

  // 先開啟範本取得結構藍圖，再開啟合併檔進行替換與接續
  const templateDoc = bycaikua3OpenDocWithRetry(templateId);
  const templateBody = templateDoc.getBody();
  const templateChildCount = templateBody.getNumChildren();
  const templateElements = [];
  for (let c = 0; c < templateChildCount; c++) {
    templateElements.push(templateBody.getChild(c));
  }

  const mergedDoc = bycaikua3OpenDocWithRetry(mergedFile.getId());
  const mergedBody = mergedDoc.getBody();

  // 第 1 筆直接套用
  bycaikua3ReplaceRecordTags(mergedBody, list[0]);

  // 第 2 筆起插入分頁符號並接續範本內容
  for (let i = 1; i < list.length; i++) {
    mergedBody.appendPageBreak();
    templateElements.forEach((el) => {
      bycaikua3AppendElement(mergedBody, el);
    });
    bycaikua3ReplaceRecordTags(mergedBody, list[i]);
  }

  mergedDoc.saveAndClose();

  const token = ScriptApp.getOAuthToken();
  const exportUrl = `https://docs.google.com/feeds/download/documents/export/Export?id=${mergedFile.getId()}&exportFormat=docx`;
  const resp = UrlFetchApp.fetch(exportUrl, {
    headers: { Authorization: "Bearer " + token }
  });

  return bycaikua3JsonResponse({
    status: "success",
    files: [
      {
        fileName: `${mergedName}.docx`,
        docxBase64: Utilities.base64Encode(resp.getBlob().getBytes()),
        docUrl: mergedFile.getUrl()
      }
    ]
  });
}

function bycaikua3JsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}