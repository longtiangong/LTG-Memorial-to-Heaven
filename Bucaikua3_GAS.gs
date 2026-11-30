/**
 * 不要擷取純文字重新插入，直接讀取範本文件的 body.content 結構，此版本OK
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
 * 清理段落樣式，保留字體、對齊、縮排、行距等所有排版格式，並移除唯讀欄位
 */
function bycaikua3CleanParagraphStyle(style) {
  if (!style) return null;
  const copy = JSON.parse(JSON.stringify(style));
  delete copy.headingId;
  return copy;
}

/**
 * 清理文字樣式，保留字型、大小、粗體、斜體、底線、顏色等完整格式
 */
function bycaikua3CleanTextStyle(style) {
  if (!style) return null;
  const copy = JSON.parse(JSON.stringify(style));
  delete copy.link;
  return copy;
}

/**
 * 將單一段落的文字與完整樣式（段落樣式 + 各片段文字樣式）寫入指定 index
 * 回傳寫入後的新游標 index
 */
function bycaikua3WriteFormattedParagraph(requests, paragraph, startIndex, isLastInDoc) {
  let cursor = startIndex;
  const elements = paragraph.elements || [];
  let fullText = "";
  const runSpans = [];

  elements.forEach((pe) => {
    if (pe.textRun && typeof pe.textRun.content === "string") {
      let text = pe.textRun.content;
      if (isLastInDoc) {
        text = text.replace(/\n$/, "");
      }
      if (text.length > 0) {
        runSpans.push({
          start: cursor,
          end: cursor + text.length,
          textStyle: bycaikua3CleanTextStyle(pe.textRun.textStyle)
        });
        fullText += text;
        cursor += text.length;
      }
    }
  });

  if (fullText.length > 0) {
    requests.push({
      insertText: {
        location: { index: startIndex },
        text: fullText
      }
    });
  }

  const pStyle = bycaikua3CleanParagraphStyle(paragraph.paragraphStyle);
  const pEnd = Math.max(startIndex, cursor);
  if (pStyle && Object.keys(pStyle).length > 0 && pEnd >= startIndex) {
    requests.push({
      updateParagraphStyle: {
        range: {
          startIndex: startIndex,
          endIndex: isLastInDoc ? pEnd : Math.max(startIndex + 1, pEnd)
        },
        paragraphStyle: pStyle,
        fields: "*"
      }
    });
  }

  runSpans.forEach((span) => {
    if (span.textStyle && Object.keys(span.textStyle).length > 0 && span.end > span.start) {
      requests.push({
        updateTextStyle: {
          range: {
            startIndex: span.start,
            endIndex: span.end
          },
          textStyle: span.textStyle,
          fields: "*"
        }
      });
    }
  });

  return cursor;
}

/**
 * 在文件尾端插入分頁符號，並完整複製範本的排版結構（含段落樣式、字型大小、表格框線、儲存格樣式）
 */
function bycaikua3AppendFormattedTemplatePage(targetDocId, templateDoc) {
  const targetDoc = Docs.Documents.get(targetDocId);
  const targetContent = (targetDoc.body && targetDoc.body.content) || [];
  const lastTargetEl = targetContent[targetContent.length - 1];
  const pageBreakIndex = lastTargetEl && lastTargetEl.endIndex
    ? Math.max(1, lastTargetEl.endIndex - 1)
    : 1;

  // 1. 先插入分頁符號
  bycaikua3BatchUpdateWithRetry(targetDocId, [
    {
      insertPageBreak: {
        location: { index: pageBreakIndex }
      }
    }
  ]);

  const templateContent = (templateDoc.body && templateDoc.body.content) || [];
  // 過濾掉開頭的 sectionBreak
  const blocks = templateContent.filter((el) => el.paragraph || el.table);

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const el = blocks[bIdx];
    const isLastBlock = bIdx === blocks.length - 1;

    // 每次插入區塊前取得最新文件尾端位置，確保 index 絕對精準
    const curDoc = Docs.Documents.get(targetDocId);
    const curContent = (curDoc.body && curDoc.body.content) || [];
    const curLastEl = curContent[curContent.length - 1];
    const insertIdx = curLastEl && curLastEl.endIndex
      ? Math.max(1, curLastEl.endIndex - 1)
      : 1;

    if (el.paragraph) {
      const reqs = [];
      bycaikua3WriteFormattedParagraph(reqs, el.paragraph, insertIdx, isLastBlock);
      if (reqs.length > 0) {
        bycaikua3BatchUpdateWithRetry(targetDocId, reqs);
      }
    } else if (el.table) {
      const table = el.table;
      const rows = table.rows || (table.tableRows ? table.tableRows.length : 0);
      const cols = table.columns || (table.tableRows && table.tableRows[0] && table.tableRows[0].tableCells
        ? table.tableRows[0].tableCells.length
        : 0);

      if (rows > 0 && cols > 0) {
        // 2. 插入相同行列數的表格
        bycaikua3BatchUpdateWithRetry(targetDocId, [
          {
            insertTable: {
              rows: rows,
              columns: cols,
              location: { index: insertIdx }
            }
          }
        ]);

        // 3. 重新讀取剛建立的表格，取得每個儲存格的實際 startIndex 與 tableStartLocation
        const afterTableDoc = Docs.Documents.get(targetDocId);
        const afterContent = (afterTableDoc.body && afterTableDoc.body.content) || [];
        let createdTableEl = null;
        for (let k = afterContent.length - 1; k >= 0; k--) {
          if (afterContent[k].table) {
            createdTableEl = afterContent[k];
            break;
          }
        }

        if (createdTableEl && createdTableEl.table) {
          const tableStartIdx = createdTableEl.startIndex;
          const styleReqs = [];

          // 套用欄寬屬性
          if (table.tableStyle && Array.isArray(table.tableStyle.tableColumnProperties)) {
            table.tableStyle.tableColumnProperties.forEach((colProp, colIdx) => {
              if (colProp && colProp.width) {
                styleReqs.push({
                  updateTableColumnProperties: {
                    tableStartLocation: { index: tableStartIdx },
                    columnIndices: [colIdx],
                    tableColumnProperties: {
                      widthType: colProp.widthType || "FIXED_WIDTH",
                      width: colProp.width
                    },
                    fields: "*"
                  }
                });
              }
            });
          }

          // 套用列高屬性
          (table.tableRows || []).forEach((tRow, rIdx) => {
            if (tRow.tableRowStyle && tRow.tableRowStyle.minRowHeight) {
              styleReqs.push({
                updateTableRowStyle: {
                  tableStartLocation: { index: tableStartIdx },
                  rowIndices: [rIdx],
                  tableRowStyle: {
                    minRowHeight: tRow.tableRowStyle.minRowHeight
                  },
                  fields: "*"
                }
              });
            }
          });

          // 從右下角往左上角反向填入儲存格內容與儲存格框線/背景樣式，避免 index 位移
          const srcRows = table.tableRows || [];
          const dstRows = createdTableEl.table.tableRows || [];

          for (let r = srcRows.length - 1; r >= 0; r--) {
            const srcCells = (srcRows[r] && srcRows[r].tableCells) || [];
            const dstCells = (dstRows[r] && dstRows[r].tableCells) || [];

            for (let c = srcCells.length - 1; c >= 0; c--) {
              const srcCell = srcCells[c];
              const dstCell = dstCells[c];
              if (!srcCell || !dstCell) continue;

              // 套用儲存格樣式（框線、底色、內距、垂直對齊）
              if (srcCell.tableCellStyle) {
                const cellStyleCopy = JSON.parse(JSON.stringify(srcCell.tableCellStyle));
                styleReqs.push({
                  updateTableCellStyle: {
                    tableRange: {
                      tableCellLocation: {
                        tableStartLocation: { index: tableStartIdx },
                        rowIndex: r,
                        columnIndex: c
                      },
                      rowSpan: 1,
                      columnSpan: 1
                    },
                    tableCellStyle: cellStyleCopy,
                    fields: "*"
                  }
                });
              }

              // 填入儲存格內各段落文字與樣式
              const dstCellParagraph = dstCell.content && dstCell.content[0];
              const cellStartIdx = dstCellParagraph && dstCellParagraph.startIndex
                ? dstCellParagraph.startIndex
                : null;

              if (cellStartIdx !== null && Array.isArray(srcCell.content)) {
                const cellParagraphs = srcCell.content.filter((item) => item.paragraph);
                let cellCursor = cellStartIdx;
                cellParagraphs.forEach((pItem, pIdx) => {
                  const isLastCellPara = pIdx === cellParagraphs.length - 1;
                  cellCursor = bycaikua3WriteFormattedParagraph(
                    styleReqs,
                    pItem.paragraph,
                    cellCursor,
                    isLastCellPara
                  );
                });
              }
            }
          }

          if (styleReqs.length > 0) {
            bycaikua3BatchUpdateWithRetry(targetDocId, styleReqs);
          }
        }
      }
    }
  }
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

  // 讀取完整範本結構（含字型、段落排版、表格框線與儲存格樣式）
  const templateDoc = Docs.Documents.get(templateId);

  // 只建立唯一一份合併檔
  const mergedName = `${titlePrefix}_合併疏文_${list.length}筆`;
  const mergedFile = templateFile.makeCopy(mergedName, folder);
  const mergedDocId = mergedFile.getId();

  Utilities.sleep(600);

  // 第 1 筆直接替換
  bycaikua3ReplaceAllTagsInDoc(mergedDocId, list[0]);

  // 第 2 筆起：插入分頁並完整複製範本格式後再替換標籤
  for (let i = 1; i < list.length; i++) {
    bycaikua3AppendFormattedTemplatePage(mergedDocId, templateDoc);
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