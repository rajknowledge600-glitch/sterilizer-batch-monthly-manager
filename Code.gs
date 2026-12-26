const CLOUD_STATE_FILE_NAME = 'sterilizer_cloud_state.json';
const CLOUD_STATE_FILE_ID = '1__WijkuSM6CTatqJbEcEg5eVqjkSsR-B';
const HTML_BACKUP_FILE_NAME = 'Sterilizer_Batch_Monthly_Manager_Backup.html';
const HTML_BACKUP_FILE_ID = '1rEZ1VY_jw21enfz4rgyI1cX6WZ9gLDDI';
const DRIVE_BACKUP_FOLDER_ID = '1OKrcVQMr0GulxEKrPPek5pfJGuhhN6wL';
const DEFAULT_MASTER_SHEET_NAME = 'Sterilizer_Master_Sheet';
const DEFAULT_MASTER_SHEET_ID = '1EKzdCCfx6hJ5n6m0M7HO_iD30d7zVllldnaFaRWHNrI';
const DEFAULT_MASTER_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1EKzdCCfx6hJ5n6m0M7HO_iD30d7zVllldnaFaRWHNrI/edit';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sterilizer Batch & Monthly Excel Manager')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    if (body && body.action === 'saveBackup') {
      const result = { ok: true };
      if (typeof body.json === 'string' && body.json.length > 0) {
        result.json = saveCloudState(body.json);
      }
      if (typeof body.html === 'string' && body.html.length > 0) {
        result.html = saveHtmlBackupToDrive(body.html);
      }
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Unknown action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrOverwriteDriveFile_(fileId, fileName, content, mimeType) {
  if (fileId) {
    try {
      const exactFile = DriveApp.getFileById(fileId);
      if (exactFile && !exactFile.isTrashed()) {
        exactFile.setContent(content);
        return exactFile;
      }
    } catch (e) {}
  }
  if (DRIVE_BACKUP_FOLDER_ID) {
    try {
      const folder = DriveApp.getFolderById(DRIVE_BACKUP_FOLDER_ID);
      const inFolder = folder.getFilesByName(fileName);
      if (inFolder.hasNext()) {
        const f = inFolder.next();
        f.setContent(content);
        return f;
      }
      return folder.createFile(fileName, content, mimeType);
    } catch (e) {}
  }
  const files = DriveApp.getFilesByName(fileName);
  if (files.hasNext()) {
    const f = files.next();
    f.setContent(content);
    return f;
  }
  return DriveApp.createFile(fileName, content, mimeType);
}

function saveCloudState(payloadStr) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const file = getOrOverwriteDriveFile_(CLOUD_STATE_FILE_ID, CLOUD_STATE_FILE_NAME, payloadStr, MimeType.PLAIN_TEXT);
    return { ok: true, fileId: file.getId(), fileName: CLOUD_STATE_FILE_NAME };
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function loadCloudState() {
  try {
    let file = null;
    try {
      const f = DriveApp.getFileById(CLOUD_STATE_FILE_ID);
      if (f && !f.isTrashed()) file = f;
    } catch (e) {}
    if (!file) {
      const files = DriveApp.getFilesByName(CLOUD_STATE_FILE_NAME);
      if (files.hasNext()) file = files.next();
    }
    if (!file) return { ok: true, data: null };
    const content = file.getBlob().getDataAsString();
    if (!content) return { ok: true, data: null };
    return { ok: true, data: JSON.parse(content) };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function saveHtmlBackupToDrive(htmlContent) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const file = getOrOverwriteDriveFile_(HTML_BACKUP_FILE_ID, HTML_BACKUP_FILE_NAME, htmlContent, MimeType.HTML);
    return { ok: true, fileId: file.getId(), fileName: HTML_BACKUP_FILE_NAME, fileUrl: file.getUrl() };
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// ==================== TWO-WAY GOOGLE SHEET AUTO-SYNC ====================

function extractSpreadsheetId_(identifier) {
  const str = String(identifier || '').trim();
  if (!str) return null;
  const urlMatch = str.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (urlMatch && urlMatch[1]) return urlMatch[1];
  if (/^[a-zA-Z0-9-_]{25,}$/.test(str) && str.indexOf(' ') === -1) return str;
  return null;
}

function resolveOrCreateSpreadsheet_(identifier, createIfMissing) {
  const raw = String(identifier || '').trim();
  const target = raw || DEFAULT_MASTER_SHEET_NAME;

  // 1) Explicit URL or ID always wins
  const possibleId = extractSpreadsheetId_(target);
  if (possibleId) {
    try {
      return SpreadsheetApp.openById(possibleId);
    } catch (e) {
      throw new Error('Spreadsheet ID open nahi ho payi (' + possibleId + '): ' + e.message);
    }
  }

  // 2) For the default Master Sheet name, ALWAYS open the pinned Master Sheet ID first
  //    so duplicate files with the same name in Drive can never hijack the sync.
  if (target.toLowerCase() === DEFAULT_MASTER_SHEET_NAME.toLowerCase() && DEFAULT_MASTER_SHEET_ID) {
    try {
      return SpreadsheetApp.openById(DEFAULT_MASTER_SHEET_ID);
    } catch (e) {
      // Fallback to Drive name lookup only if the pinned ID is inaccessible
    }
  }

  // 3) Match by exact name, picking the most recently updated non-trashed Google Sheet
  const files = DriveApp.getFilesByName(target);
  let bestFile = null;
  let bestTime = -1;
  while (files.hasNext()) {
    const f = files.next();
    if (!f.isTrashed() && f.getMimeType() === MimeType.GOOGLE_SHEETS) {
      const t = f.getLastUpdated().getTime();
      if (t > bestTime) {
        bestTime = t;
        bestFile = f;
      }
    }
  }
  if (bestFile) {
    return SpreadsheetApp.openById(bestFile.getId());
  }

  if (createIfMissing) {
    return SpreadsheetApp.create(target);
  }
  return null;
}

function formatCellDate_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    const dd = String(val.getDate()).padStart(2, '0');
    const mm = String(val.getMonth() + 1).padStart(2, '0');
    const yyyy = val.getFullYear();
    return dd + '.' + mm + '.' + yyyy;
  }
  return String(val == null ? '' : val).trim();
}

function readSheetsDataFromSpreadsheet_(ss) {
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const sheetsMap = {};
  const mergesMap = {};
  const allSheets = ss.getSheets();

  allSheets.forEach((sh, sIdx) => {
    const sName = sh.getName();
    const dataRange = sh.getDataRange();
    const values = dataRange.getValues();
    if (!values || values.length < 2) {
      if (allSheets.length === 1) {
        sheetsMap[sName] = [];
        mergesMap[sName] = [];
      }
      return;
    }

    const headers = values[0].map(h => String(h || '').toLowerCase().replace(/[^a-z0-9]/g, ''));
    const findCol = (patterns) => headers.findIndex(h => patterns.some(p => h.includes(p)));

    const colName = findCol(['productname', 'name', 'item', 'product', 'description']);
    const colLot = findCol(['lotno', 'lot', 'batch']);
    const colRef = findCol(['refno', 'gtin', 'ref', 'reference', 'barcode', 'code']);
    const colDate = findCol(['sterilizerdate', 'date', 'sterilizer']);
    const colCtn = findCol(['ctnno', 'ctn', 'carton', 'box']);
    const colQty = findCol(['qty', 'quantity', 'count']);

    // Map 1-based sheet column -> canonical field key
    const sheetColToKey = {};
    if (colName >= 0) sheetColToKey[colName + 1] = 'name';
    if (colLot >= 0) sheetColToKey[colLot + 1] = 'lotNo';
    if (colRef >= 0) sheetColToKey[colRef + 1] = 'refNo';
    if (colDate >= 0) sheetColToKey[colDate + 1] = 'date';
    if (colCtn >= 0) sheetColToKey[colCtn + 1] = 'ctn';
    if (colQty >= 0) sheetColToKey[colQty + 1] = 'qty';

    // Collect merged ranges so slave rows under merged CTN/cells are never dropped
    let rawMerges = [];
    try {
      rawMerges = dataRange.getMergedRanges() || [];
    } catch (e) {
      rawMerges = [];
    }
    const mergeRowSet = {};
    const validMerges = [];
    rawMerges.forEach((mr) => {
      const rStart = mr.getRow();
      const rEnd = mr.getLastRow();
      const cStart = mr.getColumn();
      const cEnd = mr.getLastColumn();
      if (rEnd < 2) return;
      const adjRStart = Math.max(2, rStart);
      if (rEnd > adjRStart || cEnd > cStart) {
        validMerges.push({ rStart: adjRStart, rEnd: rEnd, cStart: cStart, cEnd: cEnd });
        for (let rr = adjRStart; rr <= rEnd; rr++) {
          mergeRowSet[rr] = true;
        }
      }
    });

    const rows = [];
    const sheetRowToOutIdx = {};
    for (let r = 1; r < values.length; r++) {
      const sheetRow1Based = r + 1;
      const row = values[r];
      const name = colName >= 0 ? String(row[colName] == null ? '' : row[colName]).trim() : '';
      const lotNo = colLot >= 0 ? String(row[colLot] == null ? '' : row[colLot]).trim() : '';
      const refNo = colRef >= 0 ? String(row[colRef] == null ? '' : row[colRef]).trim() : '';
      const rawDate = colDate >= 0 ? row[colDate] : '';
      const dateStr = rawDate instanceof Date
        ? Utilities.formatDate(rawDate, tz, 'dd.MM.yyyy')
        : formatCellDate_(rawDate);
      const ctn = colCtn >= 0 ? String(row[colCtn] == null ? '' : row[colCtn]).trim() : '';
      const qty = colQty >= 0 ? String(row[colQty] == null ? '' : row[colQty]).trim() : '';

      if (!refNo && !name && !lotNo && !ctn && !qty && !mergeRowSet[sheetRow1Based]) continue;
      sheetRowToOutIdx[sheetRow1Based] = rows.length;
      rows.push({
        id: 'gs_' + Date.now() + '_' + sIdx + '_' + r,
        refNo: refNo,
        name: name,
        lotNo: lotNo,
        date: dateStr,
        ctn: ctn,
        qty: qty
      });
    }

    const outMerges = [];
    validMerges.forEach((m) => {
      let firstIdx = null;
      let lastIdx = null;
      for (let rr = m.rStart; rr <= m.rEnd; rr++) {
        if (sheetRowToOutIdx[rr] !== undefined) {
          if (firstIdx === null) firstIdx = sheetRowToOutIdx[rr];
          lastIdx = sheetRowToOutIdx[rr];
        }
      }
      if (firstIdx === null || lastIdx === null) return;
      if (firstIdx === lastIdx && m.cStart === m.cEnd) return;
      outMerges.push({
        rowStart: firstIdx,
        rowEnd: lastIdx,
        colStart: m.cStart,
        colEnd: m.cEnd,
        colKeyStart: sheetColToKey[m.cStart] || '',
        colKeyEnd: sheetColToKey[m.cEnd] || ''
      });
    });

    if (rows.length > 0 || allSheets.length === 1) {
      sheetsMap[sName] = rows;
      mergesMap[sName] = outMerges;
    }
  });

  return { sheets: sheetsMap, merges: mergesMap };
}

function checkAndPullGoogleSheet(sheetIdentifier, lastKnownUpdatedAt) {
  try {
    const ss = resolveOrCreateSpreadsheet_(sheetIdentifier, false);
    if (!ss) {
      return { ok: false, notFound: true, error: 'Google Sheet not found. Click "Push to Sheet" once to auto-create it.' };
    }
    const file = DriveApp.getFileById(ss.getId());
    const sheetUpdatedAt = file.getLastUpdated().getTime();
    const knownTs = Number(lastKnownUpdatedAt || 0);

    if (knownTs > 0 && sheetUpdatedAt <= knownTs) {
      return {
        ok: true,
        changed: false,
        sheetUpdatedAt: sheetUpdatedAt,
        spreadsheetId: ss.getId(),
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl()
      };
    }

    const data = readSheetsDataFromSpreadsheet_(ss);
    return {
      ok: true,
      changed: true,
      sheetUpdatedAt: sheetUpdatedAt,
      spreadsheetId: ss.getId(),
      spreadsheetName: ss.getName(),
      spreadsheetUrl: ss.getUrl(),
      sheets: data.sheets,
      merges: data.merges
    };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function syncAppToSheet(sheetIdentifier, sheetsPayload, expectedUpdatedAt, forceOverwrite, mergesPayload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = resolveOrCreateSpreadsheet_(sheetIdentifier, true);

    // Version check to prevent accidental overwrite of newer Master Sheet edits
    if (!forceOverwrite && expectedUpdatedAt) {
      const serverUpdatedAt = DriveApp.getFileById(ss.getId()).getLastUpdated().getTime();
      if (serverUpdatedAt > Number(expectedUpdatedAt)) {
        return {
          ok: false,
          conflict: true,
          serverUpdatedAt: serverUpdatedAt,
          error: 'Master Sheet mein naya edit hua hai! Pehle Pull (Alt+R) karein ya Force Push confirm karein.'
        };
      }
    }

    const sheetNames = Object.keys(sheetsPayload || {});
    if (sheetNames.length === 0) {
      return { ok: false, error: 'No sheets to sync.' };
    }

    const header = ['Product Name', 'Lot No.', 'Ref. No.', 'Sterilizer Date', 'CTN/NO', 'Qty'];
    let totalRows = 0;
    let totalSentMerges = 0;
    let appliedMerges = 0;
    const mergeErrors = [];

    sheetNames.forEach((tabName) => {
      let sh = ss.getSheetByName(tabName);
      if (!sh) {
        sh = ss.insertSheet(tabName);
      }

      // Break ALL existing merges on the full sheet (not just getDataRange)
      const maxRows = Math.max(1, sh.getMaxRows());
      const maxCols = Math.max(1, sh.getMaxColumns());
      try {
        sh.getRange(1, 1, maxRows, maxCols).breakApart();
      } catch (e) {
        // Fallback to getDataRange if full range fails
        try { sh.getDataRange().breakApart(); } catch (e2) {}
      }

      sh.clearContents();
      const rawTabRows = Array.isArray(sheetsPayload[tabName]) ? sheetsPayload[tabName] : [];
      const rows = rawTabRows.map((r) => [
        r && r.name != null ? String(r.name) : '',
        r && r.lotNo != null ? String(r.lotNo) : '',
        r && r.refNo != null ? String(r.refNo) : '',
        r && r.date != null ? String(r.date) : '',
        r && r.ctn != null ? String(r.ctn) : (r && r.ctnNo != null ? String(r.ctnNo) : ''),
        r && r.qty != null ? String(r.qty) : ''
      ]);
      totalRows += rows.length;

      // Ensure sheet has enough rows & columns before writing
      const allValues = [header].concat(rows);
      if (sh.getMaxRows() < allValues.length) {
        sh.insertRowsAfter(sh.getMaxRows(), allValues.length - sh.getMaxRows());
      }
      if (sh.getMaxColumns() < header.length) {
        sh.insertColumnsAfter(sh.getMaxColumns(), header.length - sh.getMaxColumns());
      }

      sh.getRange(1, 1, allValues.length, header.length).setNumberFormat('@').setValues(allValues);
      sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
      sh.setFrozenRows(1);

      // Flush values before applying merges
      SpreadsheetApp.flush();

      // Apply merged cells (deduplicated & validated, with explicit error logging)
      const tabMerges = (mergesPayload && Array.isArray(mergesPayload[tabName])) ? mergesPayload[tabName] : [];
      totalSentMerges += tabMerges.length;
      const seenMergeKeys = {};
      tabMerges.forEach((m) => {
        try {
          if (!m) return;
          const r1 = Math.max(2, Math.floor(Number(m.sheetRowStart)));
          const r2 = Math.min(allValues.length, Math.floor(Number(m.sheetRowEnd)));
          const c1 = Math.max(1, Math.floor(Number(m.sheetColStart)));
          const c2 = Math.min(header.length, Math.floor(Number(m.sheetColEnd)));
          if (!r1 || !r2 || !c1 || !c2 || r2 < r1 || c2 < c1) return;
          if (r1 === r2 && c1 === c2) return;
          const key = r1 + ':' + r2 + ':' + c1 + ':' + c2;
          if (seenMergeKeys[key]) return;
          seenMergeKeys[key] = true;

          const rng = sh.getRange(r1, c1, r2 - r1 + 1, c2 - c1 + 1);
          rng.merge();
          rng.setVerticalAlignment('middle');
          rng.setHorizontalAlignment('center');
          appliedMerges++;
        } catch (mergeErr) {
          if (mergeErrors.length < 10) {
            mergeErrors.push(tabName + ' [' + m.sheetRowStart + '-' + m.sheetRowEnd + ', C' + m.sheetColStart + '-' + m.sheetColEnd + ']: ' + mergeErr.message);
          }
        }
      });
    });

    const defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && !sheetsPayload['Sheet1'] && ss.getSheets().length > 1) {
      if (defaultSheet.getLastRow() <= 1) {
        ss.deleteSheet(defaultSheet);
      }
    }

    SpreadsheetApp.flush();
    const sheetUpdatedAt = DriveApp.getFileById(ss.getId()).getLastUpdated().getTime();
    return {
      ok: true,
      sheetUpdatedAt: sheetUpdatedAt,
      spreadsheetId: ss.getId(),
      spreadsheetName: ss.getName(),
      spreadsheetUrl: ss.getUrl(),
      syncedTabs: sheetNames.length,
      totalRows: totalRows,
      sentMerges: totalSentMerges,
      appliedMerges: appliedMerges,
      mergeErrors: mergeErrors
    };
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function testSheetAuth() {
  const ss = SpreadsheetApp.create('TEMP_AUTH_TEST');
  DriveApp.getFileById(ss.getId()).setTrashed(true);
  return { ok: true, message: 'Google Sheets permission authorized!' };
}

// ==================== GMAIL REPORT HELPER (OPTIONAL) ====================

/**
 * Send a report or file attachment via Gmail from Apps Script.
 * Supports base64Data for Excel/PDF/TXT attachments (avoid .js attachments as Gmail blocks them).
 */
function sendReportViaGmail(toEmail, subject, bodyText, attachmentName, base64Data, mimeType) {
  try {
    const recipient = String(toEmail || '').trim();
    if (!recipient) {
      return { ok: false, error: 'Recipient email address is required.' };
    }
    const mailSubject = String(subject || 'Sterilizer Batch & Monthly Report');
    const mailBody = String(bodyText || 'Please find the attached report.');
    const options = {};

    if (attachmentName && base64Data) {
      const safeName = String(attachmentName).replace(/\.js$/i, '.txt');
      const safeMime = String(mimeType || 'application/octet-stream');
      const decodedBytes = Utilities.base64Decode(base64Data);
      options.attachments = [Utilities.newBlob(decodedBytes, safeMime, safeName)];
    }

    GmailApp.sendEmail(recipient, mailSubject, mailBody, options);
    return { ok: true, message: 'Email sent successfully to ' + recipient };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function testGmailAuth() {
  try {
    const quota = MailApp.getRemainingDailyQuota();
    return { ok: true, remainingDailyQuota: quota, message: 'Gmail permission authorized!' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}
