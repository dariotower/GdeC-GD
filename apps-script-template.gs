const SHEET_ID = '1Te3ZBbOVbl80QT2t6d596x-lBNWBrdS9xFldHeYrgFU';
const SHEET_NAME = 'gdc_projects';
const CACHE_TTL_SEC = 300;

function getSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) throw new Error(`No existe la hoja ${SHEET_NAME}`);
  return sh;
}

function getHeaders_(sheet) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('gdc_headers');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  const lastCol = Math.max(1, sheet.getLastColumn());
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  cache.put('gdc_headers', JSON.stringify(headers), CACHE_TTL_SEC);
  return headers;
}

function getColumnIndexMap_(headers) {
  const map = {};
  headers.forEach((h, i) => map[h] = i + 1);
  return map;
}

function clearSchemaCache_() {
  CacheService.getScriptCache().remove('gdc_headers');
}

function rowToObject_(headers, row) {
  const obj = {};
  headers.forEach((h, i) => obj[h] = row[i]);
  ['answers', 'review_answers'].forEach((key) => {
    if (typeof obj[key] === 'string' && obj[key]) {
      try { obj[key] = JSON.parse(obj[key]); } catch (e) {}
    }
  });
  return obj;
}

function rowToSummaryObject_(headers, row) {
  const idx = {};
  headers.forEach((h, i) => idx[h] = i);
  const pick = (key) => idx[key] != null ? row[idx[key]] : '';
  return {
    project_id: pick('project_id'),
    project_title: pick('project_title'),
    owner_name: pick('owner_name'),
    owner_email: pick('owner_email'),
    completion_percent: Number(pick('completion_percent') || 0),
    completed_questions: Number(pick('completed_questions') || 0),
    last_completed_question: pick('last_completed_question'),
    gdc_nps_value_v1: pick('gdc_nps_value_v1'),
    gdc_nps_label_v1: pick('gdc_nps_label_v1'),
    gdc_nps_group_v1: normalizeNpsGroupCell_(pick('gdc_nps_group_v1')),
    created_at: pick('created_at'),
    updated_at: pick('updated_at'),
    answers: {
      project_state: {
        completion_percent: Number(pick('completion_percent') || 0),
        done_questions: Number(pick('completed_questions') || 0),
        last_completed_question: pick('last_completed_question') || ''
      },
      gdc_nps_value_v1: pick('gdc_nps_value_v1') || '',
      gdc_nps_label_v1: pick('gdc_nps_label_v1') || '',
      gdc_nps_group_v1: normalizeNpsGroupCell_(pick('gdc_nps_group_v1')) || ''
    },
    review_answers: {
      nps_value: pick('gdc_nps_value_v1') || '',
      nps_label: pick('gdc_nps_label_v1') || '',
      nps_group: normalizeNpsGroupCell_(pick('gdc_nps_group_v1')) || ''
    }
  };
}


function normalizeNpsGroupCell_(value) {
  if (value == null || value === '') return '';
  if (Object.prototype.toString.call(value) === '[object Date]') {
    const day = String(value.getDate());
    const month = String(value.getMonth() + 1);
    return day + '-' + month;
  }
  const raw = String(value).trim();
  const iso = raw.match(/^(\d{4})-(\d{2})-(\d{2})(?:T.*)?$/);
  if (iso) {
    return String(Number(iso[3])) + '-' + String(Number(iso[2]));
  }
  return raw;
}

function normalizeEmail_(value) {
  return String(value || '').trim().toLowerCase();
}

function serializeProject_(payload) {
  const now = new Date().toISOString();
  return {
    project_id: String(payload.project_id || ''),
    project_title: String(payload.project_title || ''),
    owner_name: String(payload.owner_name || ''),
    owner_email: normalizeEmail_(payload.owner_email || ''),
    answers: JSON.stringify(payload.answers || {}),
    review_answers: JSON.stringify(payload.review_answers || {}),
    completion_percent: Number((payload.answers && payload.answers.project_state && payload.answers.project_state.completion_percent) || payload.completion_percent || 0),
    completed_questions: Number((payload.answers && payload.answers.project_state && payload.answers.project_state.done_questions) || payload.completed_questions || 0),
    last_completed_question: String((payload.answers && payload.answers.project_state && payload.answers.project_state.last_completed_question) || payload.last_completed_question || ''),
    gdc_nps_value_v1: String((payload.review_answers && payload.review_answers.nps_value) || (payload.answers && payload.answers.gdc_nps_value_v1) || payload.gdc_nps_value_v1 || ''),
    gdc_nps_label_v1: String((payload.review_answers && payload.review_answers.nps_label) || (payload.answers && payload.answers.gdc_nps_label_v1) || payload.gdc_nps_label_v1 || ''),
    gdc_nps_group_v1: String((payload.review_answers && payload.review_answers.nps_group) || (payload.answers && payload.answers.gdc_nps_group_v1) || payload.gdc_nps_group_v1 || ''),
    created_at: String(payload.created_at || now),
    updated_at: String(payload.updated_at || now)
  };
}

function getRowCount_(sheet) {
  return Math.max(0, sheet.getLastRow() - 1);
}

function findRowByExactValue_(sheet, columnIndex, value) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const needle = String(value || '');
  if (!needle) return 0;
  const range = sheet.getRange(2, columnIndex, lastRow - 1, 1);
  const finder = range.createTextFinder(needle).matchEntireCell(true).findNext();
  return finder ? finder.getRow() : 0;
}

function findRowsByExactValue_(sheet, columnIndex, value) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const needle = String(value || '');
  if (!needle) return [];
  const range = sheet.getRange(2, columnIndex, lastRow - 1, 1);
  const matches = range.createTextFinder(needle).matchEntireCell(true).findAll() || [];
  return matches.map(r => r.getRow());
}

function getRowObjectByRowNumber_(sheet, headers, rowNumber) {
  if (!rowNumber || rowNumber < 2) return null;
  const row = sheet.getRange(rowNumber, 1, 1, headers.length).getDisplayValues()[0];
  return rowToObject_(headers, row);
}

function findRowByProjectId_(sheet, projectId, headers, colMap) {
  const columnIndex = colMap.project_id;
  if (!columnIndex) throw new Error('Falta la columna project_id');
  return findRowByExactValue_(sheet, columnIndex, projectId);
}

function upsertProject_(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getSheet_();
    const data = serializeProject_(payload || {});
    if (!data.project_id) throw new Error('Falta project_id');

    const headers = getHeaders_(sheet);
    const colMap = getColumnIndexMap_(headers);
    const rowNumber = findRowByProjectId_(sheet, data.project_id, headers, colMap);

    const npsGroupCol = colMap.gdc_nps_group_v1;
    if (npsGroupCol) sheet.getRange(2, npsGroupCol, Math.max(1, sheet.getMaxRows() - 1), 1).setNumberFormat('@');
    if (rowNumber) {
      const current = getRowObjectByRowNumber_(sheet, headers, rowNumber) || {};
      if ((!data.created_at || data.created_at === '') && current.created_at) data.created_at = current.created_at;
      const finalRow = headers.map((h) => (data[h] != null && data[h] !== '') ? data[h] : (current[h] != null ? current[h] : ''));
      sheet.getRange(rowNumber, 1, 1, finalRow.length).setValues([finalRow]);
    } else {
      const finalRow = headers.map((h) => data[h] != null ? data[h] : '');
      sheet.appendRow(finalRow);
    }

    return getProjectById_(data.project_id);
  } finally {
    lock.releaseLock();
  }
}

function getProjectById_(projectId) {
  const sheet = getSheet_();
  const headers = getHeaders_(sheet);
  const colMap = getColumnIndexMap_(headers);
  const rowNumber = findRowByProjectId_(sheet, projectId, headers, colMap);
  return getRowObjectByRowNumber_(sheet, headers, rowNumber);
}

function getProjectsByEmail_(ownerEmail) {
  const email = normalizeEmail_(ownerEmail);
  const sheet = getSheet_();
  const headers = getHeaders_(sheet);
  const colMap = getColumnIndexMap_(headers);
  const columnIndex = colMap.owner_email;
  if (!columnIndex) throw new Error('Falta la columna owner_email');

  const rowNumbers = findRowsByExactValue_(sheet, columnIndex, email);
  return rowNumbers
    .map((rowNumber) => getRowObjectByRowNumber_(sheet, headers, rowNumber))
    .filter(Boolean)
    .sort((a, b) => String(b.updated_at || '').localeCompare(String(a.updated_at || '')));
}

function getAllProjects_(limit) {
  const sheet = getSheet_();
  const headers = getHeaders_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
  return values
    .map((row) => rowToObject_(headers, row))
    .sort((a, b) => String(b.updated_at || '').localeCompare(String(a.updated_at || '')))
    .slice(0, Number(limit || 1000));
}

function getAdminList_(limit) {
  const sheet = getSheet_();
  const headers = getHeaders_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
  return values
    .map((row) => rowToSummaryObject_(headers, row))
    .sort((a, b) => String(b.updated_at || '').localeCompare(String(a.updated_at || '')))
    .slice(0, Number(limit || 1000));
}

function deleteProject_(projectId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getSheet_();
    const headers = getHeaders_(sheet);
    const colMap = getColumnIndexMap_(headers);
    const rowNumber = findRowByProjectId_(sheet, projectId, headers, colMap);
    if (rowNumber) sheet.deleteRow(rowNumber);
    return true;
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const action = e.parameter.action || '';
    if (action === 'getProjectById') return jsonResponse_({ ok: true, data: getProjectById_(e.parameter.project_id) });
    if (action === 'getProjectsByEmail') return jsonResponse_({ ok: true, data: getProjectsByEmail_(e.parameter.owner_email) });
    if (action === 'getAllProjects') return jsonResponse_({ ok: true, data: getAllProjects_(e.parameter.limit) });
    if (action === 'getAdminList') return jsonResponse_({ ok: true, data: getAdminList_(e.parameter.limit) });
    return jsonResponse_({ ok: false, error: 'Acción GET no reconocida.' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String((err && err.message) || err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const action = body.action || '';
    if (action === 'upsertProject') return jsonResponse_({ ok: true, data: upsertProject_(body.payload || {}) });
    if (action === 'deleteProject') return jsonResponse_({ ok: true, data: deleteProject_(body.project_id) });
    return jsonResponse_({ ok: false, error: 'Acción POST no reconocida.' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String((err && err.message) || err) });
  }
}
