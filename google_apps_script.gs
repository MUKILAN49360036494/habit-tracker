const SHEET_NAME = 'HAPID State';
const STATE_CELL = 'A2';
const UPDATED_AT_CELL = 'B2';

function getOrCreateStateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  sheet.getRange('A1:B1').setValues([['State', 'Updated At']]);
  sheet.setFrozenRows(1);
  return sheet;
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const sheet = getOrCreateStateSheet_();
    const rawState = sheet.getRange(STATE_CELL).getValue();
    const updatedAt = sheet.getRange(UPDATED_AT_CELL).getValue();
    let state = null;
    if (rawState && String(rawState).trim() !== '') {
      state = JSON.parse(rawState);
    }
    return jsonResponse_({ ok: true, state: state, updatedAt: updatedAt || null });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || 'Failed to read HAPID state.' });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Missing POST body.');
    }
    const body = JSON.parse(e.postData.contents);
    const stateToSave = body.state !== undefined ? body.state : body;
    if (!Array.isArray(stateToSave.habits) ||
        typeof stateToSave.logs !== 'object' ||
        typeof stateToSave.taskLogs !== 'object') {
      throw new Error('Invalid HAPID state.');
    }
    const now = new Date().toISOString();
    const sheet = getOrCreateStateSheet_();
    sheet.getRange(STATE_CELL).setValue(JSON.stringify(stateToSave));
    sheet.getRange(UPDATED_AT_CELL).setValue(now);
    return jsonResponse_({ ok: true, updatedAt: now });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || 'Failed to save HAPID state.' });
  }
}
