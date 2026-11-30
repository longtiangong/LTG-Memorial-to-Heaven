/**
 * 86筆OK，
 * 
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

function bycaikua3ApplyTagMapToText(text, tagMap) {
  if (!text || !tagMap) return text;
  let result = text;
  Object.entries(tagMap).forEach(([placeholder, replaceText]) => {
    if (result.indexOf(placeholder) !== -1) {
      result = result.split(placeholder).join(replaceText);
    }
  });
  return result;
}

function bycaikua3BatchUpdateWithRetry(documentId, requests, maxRetries = 4) {
  if (!requests || requests.length === 0) return;

  // 若單次請求數量龐大，自動分塊送出避免超過 Docs API 單次 payload 上限
  const CHUNK_SIZE = 400;
  for (let offset = 0; offset < requests.length; offset += CHUNK_SIZE) {
    const chunk = requests.slice(offset, offset + CHUNK_SIZE);
    let lastError = null;
    for (let attempt = 1; attempt <= maxRetries; attempt++) {
      try {
        Docs.Documents.batchUpdate({ requests: chunk }, documentId);
        lastError = null;
        break;
      } catch (err) {
        lastError = err;
        if (attempt < maxRetries) {
          Utilities.sleep(250 * attempt);
        }
      }
    }
    if (lastError) {
      throw new Error(`Docs API batchUpdate 失敗（docId: ${documentId}）：${lastError}`);
    }
  }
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

function bycaikua3CleanParagraphStyle(style) {
  if (!style) return null;
  const copy = JSON.parse(JSON.stringify(style));
  delete copy.headingId;
  return copy;
}

function bycaikua3CleanTextStyle(style) {
  if (!style) return null;
  const copy = JSON.parse(JSON.stringify(style));
  delete copy.link;
  return copy;
}

/**
 * 將單一段落的文字（已套用該筆資料的 tagMap 替換）與完整樣式寫入指定 startIndex
 * 注意：pe.textRun.content 本身已含結尾 '\n'，只有最後一個區塊才需去除尾端 '\n'
 */
function bycaikua3WriteFormattedParagraph(requests, paragraph, startIndex, isLastInSegment, tagMap) {
  let cursor = startIndex;
  const elements = paragraph.elements || [];
  let fullText = "";
  const runSpans = [];

  elements.forEach((pe) => {
    if (pe.textRun && typeof pe.textRun.content === "string") {
      let text = pe.textRun.content;
      if (tagMap) {
        text = bycaikua3ApplyTagMapToText(text, tagMap);
      }
      if (isLastInSegment) {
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
          endIndex: isLastInSegment ? pEnd : Math.max(startIndex + 1, pEnd)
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

function bycaikua3GetDocEndIndex(doc) {
  const content = (doc.body && doc.body.content) || [];
  const lastEl = content[content.length - 1];
  return lastEl && lastEl.endIndex ? Math.max(1, lastEl.endIndex - 1) : 1;
}

/**
 * 一次將第 2 筆至最後一筆的所有頁面（含分頁符號、段落樣式、字型、表格與該筆資料內容）
 * 批次寫入目標文件，將 Docs.Documents.get 降到最低，86 筆以上也能在數秒內完成
 */
function bycaikua3AppendAllRemainingPages(targetDocId, templateDoc, remainingRecords) {
  if (!remainingRecords || remainingRecords.length === 0) return;

  const templateContent = (templateDoc.body && templateDoc.body.content) || [];
  const blocks = templateContent.filter((el) => el.paragraph || el.table);
  const hasTable = blocks.some((el) => Boolean(el.table));

  // 取得第 1 筆替換完成後的文件結尾位置
  let doc = Docs.Documents.get(targetDocId);
  let insertIdx = bycaikua3GetDocEndIndex(doc);

  // 【高速路徑】若範本為純段落結構（無表格），全程免再呼叫 Docs.Documents.get，一次批次送出全部頁面
  if (!hasTable) {
    const allReqs = [];

    for (let rIdx = 0; rIdx < remainingRecords.length; rIdx++) {
      const isLastRecord = rIdx === remainingRecords.length - 1;
      const tagMap = bycaikua3BuildTagMap(remainingRecords[rIdx]);

      // 插入分頁符號（佔用 1 個字元位置）
      allReqs.push({
        insertPageBreak: {
          location: { index: insertIdx }
        }
      });
      insertIdx += 1;

      for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
        const isVeryLastBlock = isLastRecord && (bIdx === blocks.length - 1);
        insertIdx = bycaikua3WriteFormattedParagraph(
          allReqs,
          blocks[bIdx].paragraph,
          insertIdx,
          isVeryLastBlock,
          tagMap
        );
      }
    }

    bycaikua3BatchUpdateWithRetry(targetDocId, allReqs);
    return;
  }

  // 【含表格路徑】逐筆建立分頁與表格結構，並直接填入該筆替換後的文字
  for (let rIdx = 0; rIdx < remainingRecords.length; rIdx++) {
    const isLastRecord = rIdx === remainingRecords.length - 1;
    const tagMap = bycaikua3BuildTagMap(remainingRecords[rIdx]);

    bycaikua3BatchUpdateWithRetry(targetDocId, [
      {
        insertPageBreak: {
          location: { index: insertIdx }
        }
      }
    ]);
    insertIdx += 1;

    let pendingParagraphReqs = [];

    for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
      const el = blocks[bIdx];
      const isVeryLastBlock = isLastRecord && (bIdx === blocks.length - 1);

      if (el.paragraph) {
        insertIdx = bycaikua3WriteFormattedParagraph(
          pendingParagraphReqs,
          el.paragraph,
          insertIdx,
          isVeryLastBlock,
          tagMap
        );
      } else if (el.table) {
        if (pendingParagraphReqs.length > 0) {
          bycaikua3BatchUpdateWithRetry(targetDocId, pendingParagraphReqs);
          pendingParagraphReqs = [];
        }

        const table = el.table;
        const rows = table.rows || (table.tableRows ? table.tableRows.length : 0);
        const cols = table.columns || (table.tableRows && table.tableRows[0] && table.tableRows[0].tableCells
          ? table.tableRows[0].tableCells.length
          : 0);

        if (rows > 0 && cols > 0) {
          bycaikua3BatchUpdateWithRetry(targetDocId, [
            {
              insertTable: {
                rows: rows,
                columns: cols,
                location: { index: insertIdx }
              }
            }
          ]);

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

            (table.tableRows || []).forEach((tRow, rowIdx) => {
              if (tRow.tableRowStyle && tRow.tableRowStyle.minRowHeight) {
                styleReqs.push({
                  updateTableRowStyle: {
                    tableStartLocation: { index: tableStartIdx },
                    rowIndices: [rowIdx],
                    tableRowStyle: {
                      minRowHeight: tRow.tableRowStyle.minRowHeight
                    },
                    fields: "*"
                  }
                });
              }
            });

            const srcRows = table.tableRows || [];
            const dstRows = createdTableEl.table.tableRows || [];

            for (let r = srcRows.length - 1; r >= 0; r--) {
              const srcCells = (srcRows[r] && srcRows[r].tableCells) || [];
              const dstCells = (dstRows[r] && dstRows[r].tableCells) || [];

              for (let c = srcCells.length - 1; c >= 0; c--) {
                const srcCell = srcCells[c];
                const dstCell = dstCells[c];
                if (!srcCell || !dstCell) continue;

                if (srcCell.tableCellStyle) {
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
                      tableCellStyle: JSON.parse(JSON.stringify(srcCell.tableCellStyle)),
                      fields: "*"
                    }
                  });
                }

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
                      isLastCellPara,
                      tagMap
                    );
                  });
                }
              }
            }

            if (styleReqs.length > 0) {
              bycaikua3BatchUpdateWithRetry(targetDocId, styleReqs);
            }

            const updatedDoc = Docs.Documents.get(targetDocId);
            insertIdx = bycaikua3GetDocEndIndex(updatedDoc);
          }
        }
      }
    }

    if (pendingParagraphReqs.length > 0) {
      bycaikua3BatchUpdateWithRetry(targetDocId, pendingParagraphReqs);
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

  const templateDoc = Docs.Documents.get(templateId);

  const mergedName = `${titlePrefix}_合併疏文_${list.length}筆`;
  const mergedFile = templateFile.makeCopy(mergedName, folder);
  const mergedDocId = mergedFile.getId();

  // 第 1 筆直接替換
  bycaikua3ReplaceAllTagsInDoc(mergedDocId, list[0]);

  // 第 2 筆至最後一筆一次批次建立與填入資料
  if (list.length > 1) {
    bycaikua3AppendAllRemainingPages(mergedDocId, templateDoc, list.slice(1));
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