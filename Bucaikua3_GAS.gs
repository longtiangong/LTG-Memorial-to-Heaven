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
      // 第一次嘗試不延遲，失敗重試時才 sleep
      if (attempt > 1) {
        Utilities.sleep(500 * (attempt - 1));
      }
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

/**
 * 預先編譯單筆資料的所有替換規則（避免在每個元素內重複計算正則表達式）
 */
function bycaikua3BuildReplacements(rec) {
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

  const rules = [];

  Object.entries(rec).forEach(([key, val]) => {
    if (!key.startsWith("_")) {
      rules.push({
        pattern: bycaikua3EscapeRegex(`«${key}»`),
        value: String(val ?? "")
      });
    }
  });

  Object.entries(fixedTags).forEach(([tag, val]) => {
    rules.push({
      pattern: bycaikua3EscapeRegex(tag),
      value: String(val ?? "")
    });
  });

  return rules;
}

/**
 * 僅針對單一元素（Paragraph / Table / ListItem）進行替換，不掃描整份文件
 */
function bycaikua3ReplaceElementTags(element, rules) {
  const type = element.getType();
  if (
    type === DocumentApp.ElementType.PARAGRAPH ||
    type === DocumentApp.ElementType.TABLE ||
    type === DocumentApp.ElementType.LIST_ITEM
  ) {
    for (let r = 0; r < rules.length; r++) {
      element.replaceText(rules[r].pattern, rules[r].value);
    }
  }
}

function bycaikua3AppendElement(targetBody, element) {
  const type = element.getType();

  if (type === DocumentApp.ElementType.PARAGRAPH) {
    targetBody.appendParagraph(element);
  } else if (type === DocumentApp.ElementType.TABLE) {
    targetBody.appendTable(element);
  } else if (type === DocumentApp.ElementType.LIST_ITEM) {
    targetBody.appendListItem(element);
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

  // 取得範本結構藍圖
  const templateDoc = bycaikua3OpenDocWithRetry(templateId);
  const templateBody = templateDoc.getBody();
  const templateChildCount = templateBody.getNumChildren();
  const templateElements = [];
  for (let c = 0; c < templateChildCount; c++) {
    templateElements.push(templateBody.getChild(c));
  }

  const mergedDoc = bycaikua3OpenDocWithRetry(mergedFile.getId());
  const mergedBody = mergedDoc.getBody();

  // 第 1 筆直接針對現有合併檔內容做替換（此時文件只有 1 頁，速度極快）
  const firstRules = bycaikua3BuildReplacements(list[0]);
  for (let r = 0; r < firstRules.length; r++) {
    mergedBody.replaceText(firstRules[r].pattern, firstRules[r].value);
  }

  // 第 2 筆起：先在記憶體中複製單一元素並替換完文字，再 append 到主文件
  for (let i = 1; i < list.length; i++) {
    mergedBody.appendPageBreak();
    const rules = bycaikua3BuildReplacements(list[i]);

    for (let c = 0; c < templateElements.length; c++) {
      const clonedEl = templateElements[c].copy();
      bycaikua3ReplaceElementTags(clonedEl, rules);
      bycaikua3AppendElement(mergedBody, clonedEl);
    }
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