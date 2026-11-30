/**
 * 首次部署或新增「Google Docs API」服務後，請在 GAS 編輯器手動執行一次此函式完成授權，
 * 完成後請記得「部署 > 管理部署作業 > 編輯 > 新版本」。
 */
function testAuth() {
  Logger.log("DriveApp 授權正常：" + DriveApp.getRootFolder().getName());
  if (typeof Docs === "undefined" || !Docs.Documents) {
    throw new Error("尚未在左側「服務」加入 Google Docs API（識別碼：Docs）。");
  }
  const doc = Docs.Documents.create({ title: "DocsAPI授權測試暫存檔_可刪除" });
  Docs.Documents.get(doc.documentId);
  DriveApp.getFileById(doc.documentId).setTrashed(true);
  Logger.log("Google Docs API 授權正常！");
}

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

function bycaikua3BuildTagMap(rec) {
  const noVal = rec["No"] ?? rec["No."] ?? "";
  const xinShiNvVal = rec["信士女"] ?? rec["信士/女"] ?? "";
  const mingVal = rec["本命坤命"] ?? rec["本命/坤命"] ?? "";
  const shengChenVal = rec["生辰"] ?? "";

  const tagMap = {};

  Object.entries(rec).forEach(([key, val]) => {
    if (!key.startsWith("_")) {
      tagMap[`«${key}»`] = String(val ?? "");
    }
  });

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

  Object.entries(fixedTags).forEach(([tag, val]) => {
    tagMap[tag] = String(val ?? "");
  });

  return tagMap;
}

function bycaikua3BatchUpdateWithRetry(documentId, requests, maxRetries = 4) {
  if (!requests || requests.length === 0) return;

  let lastError = null;
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      Utilities.sleep(300 * attempt);
      return Docs.Documents.batchUpdate({ requests: requests }, documentId);
    } catch (err) {
      lastError = err;
    }
  }
  throw new Error(`Docs API batchUpdate 失敗（docId: ${documentId}）：${lastError}`);
}

function bycaikua3ReplaceAllTagsInDoc(documentId, rec) {
  const tagMap = bycaikua3BuildTagMap(rec);
  const requests = Object.entries(tagMap).map(([placeholder, replaceText]) => ({
    replaceAllText: {
      containsText: {
        text: placeholder,
        matchCase: true
      },
      replaceText: replaceText
    }
  }));
  bycaikua3BatchUpdateWithRetry(documentId, requests);
}

/**
 * 擷取文件 body 內可安全複製的純文字/段落內容（不含尾端換行符號）
 * 作為分頁後接續每筆疏文的基礎內容
 */
function bycaikua3ExtractTemplatePlainBlocks(documentId) {
  const doc = Docs.Documents.get(documentId);
  const content = (doc.body && doc.body.content) || [];
  const lines = [];

  content.forEach((el) => {
    if (el.paragraph && el.paragraph.elements) {
      let lineText = "";
      el.paragraph.elements.forEach((pe) => {
        if (pe.textRun && typeof pe.textRun.content === "string") {
          lineText += pe.textRun.content;
        }
      });
      lines.push(lineText.replace(/\n$/, ""));
    }
  });

  return lines.join("\n");
}

function bycaikua3AppendPageAndBlock(documentId, blockText) {
  const doc = Docs.Documents.get(documentId);
  const content = (doc.body && doc.body.content) || [];
  const lastEl = content[content.length - 1];
  const insertIndex = lastEl && lastEl.endIndex ? Math.max(1, lastEl.endIndex - 1) : 1;

  const requests = [
    {
      insertPageBreak: {
        location: { index: insertIndex }
      }
    }
  ];

  if (blockText && blockText.length > 0) {
    requests.push({
      insertText: {
        location: { index: insertIndex + 1 },
        text: blockText
      }
    });
  }

  bycaikua3BatchUpdateWithRetry(documentId, requests);
}

function bycaikua3ExportDocxBase64(fileId) {
  const token = ScriptApp.getOAuthToken();
  const exportUrl = `https://docs.google.com/feeds/download/documents/export/Export?id=${fileId}&exportFormat=docx`;
  const resp = UrlFetchApp.fetch(exportUrl, {
    headers: { Authorization: "Bearer " + token },
    muteHttpExceptions: true
  });

  if (resp.getResponseCode() !== 200) {
    throw new Error(`匯出 Word 失敗（HTTP ${resp.getResponseCode()}）：${resp.getContentText()}`);
  }

  return Utilities.base64Encode(resp.getBlob().getBytes());
}

function bycaikua3GenerateSuwen(templateId, folderId, titlePrefix, records) {
  const list = Array.isArray(records) ? records : [];
  if (list.length === 0) {
    return bycaikua3JsonResponse({ status: "error", message: "沒有勾選任何資料可產出疏文。" });
  }

  if (typeof Docs === "undefined" || !Docs.Documents) {
    return bycaikua3JsonResponse({
      status: "error",
      message: "請先在 GAS 編輯器左側「服務」加入 Google Docs API（識別碼：Docs）並重新部署。"
    });
  }

  const folder = DriveApp.getFolderById(folderId);
  const templateFile = DriveApp.getFileById(templateId);
  const mimeType = templateFile.getMimeType();

  if (mimeType !== MimeType.GOOGLE_DOCS) {
    return bycaikua3JsonResponse({
      status: "error",
      message: `範本檔不是原生 Google 文件（目前 MimeType：${mimeType}）。請在 Google 雲端硬碟開啟範本後點選「檔案 > 另存為 Google 文件」，再更新範本 ID。`
    });
  }

  const templateBlockText = bycaikua3ExtractTemplatePlainBlocks(templateId);

  // 只建立唯一一份合併檔
  const mergedName = `${titlePrefix}_合併疏文_${list.length}筆`;
  const mergedFile = templateFile.makeCopy(mergedName, folder);
  const mergedDocId = mergedFile.getId();

  Utilities.sleep(600);

  // 第 1 筆直接替換
  bycaikua3ReplaceAllTagsInDoc(mergedDocId, list[0]);

  // 第 2 筆起接續在同一個檔案內分頁並替換
  for (let i = 1; i < list.length; i++) {
    bycaikua3AppendPageAndBlock(mergedDocId, templateBlockText);
    bycaikua3ReplaceAllTagsInDoc(mergedDocId, list[i]);
  }

  return bycaikua3JsonResponse({
    status: "success",
    files: [
      {
        fileName: `${mergedName}.docx`,
        docxBase64: bycaikua3ExportDocxBase64(mergedDocId),
        docUrl: mergedFile.getUrl()
      }
    ]
  });
}

function bycaikua3JsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}