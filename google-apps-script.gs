/**
 * Data Information System - Google Sheets Live Auto-Sync (Google Apps Script)
 * ---------------------------------------------------------------------------
 * Supports dynamic sheet tabs (custom tables), dynamic column add/rename/delete,
 * plain-text preservation, and two-way schema/row pull.
 */

const STATE_SHEET_NAME = '_AppSyncState';
const CHUNK_SIZE = 40000;

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function writeTableSheet(ss, sheetName, headers, rows) {
  const sheet = getOrCreateSheet(ss, sheetName);
  sheet.clearContents();
  sheet.clearFormats();

  const safeHeaders = Array.isArray(headers) ? headers : [];
  const safeRows = Array.isArray(rows) ? rows : [];
  const colCount = safeHeaders.length;
  if (colCount === 0) return;

  const headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange.setValues([safeHeaders]);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#1e3a8a');
  headerRange.setFontColor('#ffffff');
  headerRange.setHorizontalAlignment('center');
  headerRange.setVerticalAlignment('middle');
  sheet.setFrozenRows(1);

  if (safeRows.length > 0) {
    const normalizedRows = safeRows.map(r => {
      const arr = Array.isArray(r) ? r.slice(0, colCount) : [];
      while (arr.length < colCount) arr.push('');
      return arr.map(v => (v === null || v === undefined ? '' : v));
    });

    const dataRange = sheet.getRange(2, 1, normalizedRows.length, colCount);
    dataRange.setNumberFormat('@');
    dataRange.setValues(normalizedRows.map(row => row.map(cell => (typeof cell === 'number' ? cell : String(cell)))));
    dataRange.setVerticalAlignment('middle');
  }

  try {
    sheet.autoResizeColumns(1, colCount);
  } catch (e) {}
}

function writeSyncStateSheet(ss, payload) {
  const sheet = getOrCreateSheet(ss, STATE_SHEET_NAME);
  sheet.clearContents();

  const fullStateJson = JSON.stringify(payload.fullState || {});
  const chunks = [];
  for (let i = 0; i < fullStateJson.length; i += CHUNK_SIZE) {
    chunks.push([fullStateJson.slice(i, i + CHUNK_SIZE)]);
  }
  if (chunks.length === 0) chunks.push(['{}']);

  const metaRows = [
    ['Key', 'Value'],
    ['updatedAt', String(payload.updatedAt || new Date().toISOString())],
    ['lastModifiedBy', String(payload.lastModifiedBy || 'unknown')],
    ['syncReason', String(payload.syncReason || 'auto_sync')],
    ['chunkCount', String(chunks.length)]
  ];

  sheet.getRange(1, 1, metaRows.length, 2).setNumberFormat('@').setValues(metaRows);
  sheet.getRange(1, 3, 1, 1).setValue('StateChunks');
  sheet.getRange(2, 3, chunks.length, 1).setNumberFormat('@').setValues(chunks);

  try {
    if (!sheet.isSheetHidden()) {
      sheet.hideSheet();
    }
  } catch (e) {}
}

function readSyncStateSheet(ss) {
  const sheet = ss.getSheetByName(STATE_SHEET_NAME);
  if (!sheet) return null;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const metaValues = sheet.getRange(1, 1, Math.min(lastRow, 10), 2).getValues();
  const meta = {};
  metaValues.forEach(r => {
    if (r[0]) meta[String(r[0])] = r[1];
  });

  const chunkCount = parseInt(meta.chunkCount || '0', 10) || Math.max(0, lastRow - 1);
  let jsonStr = '';
  if (chunkCount > 0 && lastRow >= 2) {
    const chunkRows = sheet.getRange(2, 3, Math.min(chunkCount, lastRow - 1), 1).getValues();
    jsonStr = chunkRows.map(r => String(r[0] || '')).join('');
  }

  let fullState = null;
  try {
    if (jsonStr) fullState = JSON.parse(jsonStr);
  } catch (e) {
    fullState = null;
  }

  return {
    updatedAt: meta.updatedAt || '',
    lastModifiedBy: meta.lastModifiedBy || '',
    syncReason: meta.syncReason || '',
    fullState: fullState
  };
}

function readSheetData(sheet) {
  if (!sheet || sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) {
    return { headers: [], objects: [] };
  }
  const dataRange = sheet.getDataRange();
  const values = dataRange.getDisplayValues();
  const richTextValues = dataRange.getRichTextValues();
  const formulas = dataRange.getFormulas();
  const headers = values[0].map(h => String(h || '').trim()).filter(Boolean);
  const rawHeaders = values[0].map(h => String(h || '').trim());
  const objects = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row.some(cell => String(cell || '').trim() !== '')) continue;
    const obj = {};
    for (let c = 0; c < rawHeaders.length; c++) {
      if (!rawHeaders[c]) continue;
      let value = row[c];
      if (/profile\s*photo|photo|ဓာတ်ပုံ/i.test(rawHeaders[c])) {
        const richText = richTextValues[i][c];
        const runs = richText ? richText.getRuns() : [];
        const linkedRun = runs.find(run => run.getLinkUrl());
        const linkUrl = richText?.getLinkUrl() || linkedRun?.getLinkUrl();
        const formulaUrl = String(formulas[i][c] || '').match(/(?:HYPERLINK|IMAGE)\(\s*"((?:""|[^"])*)"/i);
        value = linkUrl || (formulaUrl ? formulaUrl[1].replace(/""/g, '"') : value);
      }
      obj[rawHeaders[c]] = value;
    }
    objects.push(obj);
  }
  return { headers, objects };
}

function readSheetObjects(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  return readSheetData(sheet).objects;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Handle renamed custom sheets first
    if (Array.isArray(payload.renamedSheets)) {
      payload.renamedSheets.forEach(item => {
        if (item && item.from && item.to && item.from !== item.to) {
          const oldSheet = ss.getSheetByName(item.from);
          const targetExists = ss.getSheetByName(item.to);
          if (oldSheet && !targetExists) {
            try { oldSheet.setName(item.to); } catch (err) {}
          }
        }
      });
    }

    const sheets = payload.sheets || {};
    const sheetOrder = Array.isArray(payload.sheetOrder) && payload.sheetOrder.length
      ? payload.sheetOrder
      : Object.keys(sheets);

    let syncedCount = 0;
    sheetOrder.forEach(sheetName => {
      const cfg = sheets[sheetName];
      if (cfg && Array.isArray(cfg.headers)) {
        writeTableSheet(ss, sheetName, cfg.headers, cfg.rows || []);
        syncedCount++;
      }
    });

    // Remove deleted custom sheets if requested and safe (> 1 sheet left)
    if (Array.isArray(payload.deletedSheets)) {
      payload.deletedSheets.forEach(name => {
        if (!name || name === STATE_SHEET_NAME || sheets[name]) return;
        const delSheet = ss.getSheetByName(name);
        if (delSheet && ss.getSheets().length > 1) {
          try { ss.deleteSheet(delSheet); } catch (err) {}
        }
      });
    }

    if (payload.fullState) {
      writeSyncStateSheet(ss, payload);
    }

    SpreadsheetApp.flush();

    return jsonResponse({
      ok: true,
      updatedAt: payload.updatedAt || new Date().toISOString(),
      spreadsheetName: ss.getName(),
      spreadsheetUrl: ss.getUrl(),
      syncedSheetCount: syncedCount
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'ping';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const stateInfo = readSyncStateSheet(ss);

    if (action === 'pull_users') {
      const usersRows = readSheetObjects(ss, 'Users');
      return jsonResponse({
        ok: true,
        updatedAt: stateInfo ? stateInfo.updatedAt : '',
        fullState: stateInfo && stateInfo.fullState ? { userData: stateInfo.fullState.userData || [] } : null,
        allSheets: { Users: { rows: usersRows } }
      });
    }

    if (action === 'pull') {
      const allSheets = {};
      const sheetOrder = [];
      ss.getSheets().forEach(s => {
        const name = s.getName();
        if (name === STATE_SHEET_NAME) return;
        sheetOrder.push(name);
        const parsed = readSheetData(s);
        allSheets[name] = {
          headers: parsed.headers,
          rows: parsed.objects
        };
      });

      return jsonResponse({
        ok: true,
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl(),
        updatedAt: stateInfo ? stateInfo.updatedAt : '',
        lastModifiedBy: stateInfo ? stateInfo.lastModifiedBy : '',
        fullState: stateInfo ? stateInfo.fullState : null,
        sheetOrder: sheetOrder,
        allSheets: allSheets,
        sheetTables: {
          NameList_Master: readSheetObjects(ss, 'NameList_Master'),
          Security_Duty: readSheetObjects(ss, 'လုံခြုံရေးတာဝန်'),
          Armory_Stock: readSheetObjects(ss, 'ကြီးကြပ်ကန့်သတ်ပစ္စည်း'),
          Dependents: readSheetObjects(ss, 'ရဲမေ-မှီခိုသူ'),
          Prod_Statement: readSheetObjects(ss, 'ထုတ်လုပ်မှုရှင်းတမ်း'),
          Announcement: readSheetObjects(ss, 'Announcement')
        }
      });
    }

    return jsonResponse({
      ok: true,
      status: 'connected',
      spreadsheetName: ss.getName(),
      spreadsheetUrl: ss.getUrl(),
      updatedAt: stateInfo ? stateInfo.updatedAt : '',
      lastModifiedBy: stateInfo ? stateInfo.lastModifiedBy : ''
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}
