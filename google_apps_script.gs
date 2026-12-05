const HAPID_STATE_SHEET = 'HAPID State';

function doGet(e) {
  try {
    const sheet = getOrCreateStateSheet();
    const raw = sheet.getRange('A1').getValue();
    const state = raw ? JSON.parse(raw) : { habits: [], logs: {}, taskLogs: {} };
    return jsonResponse({ ok: true, habits: state.habits || [], logs: state.logs || {}, taskLogs: state.taskLogs || {}, updatedAt: state.updatedAt || null });
  } catch (error) {
    return jsonResponse({ ok: false, error: error.message });
  }
}

function doPost(e) {
  try {
    const state = JSON.parse(e.postData.contents);
    if (!Array.isArray(state.habits) || typeof state.logs !== 'object' || typeof state.taskLogs !== 'object') {
      throw new Error('Invalid HAPID state');
    }
    const sheet = getOrCreateStateSheet();
    sheet.getRange('A1').setValue(JSON.stringify({
      habits: state.habits,
      logs: state.logs,
      taskLogs: state.taskLogs,
      updatedAt: state.updatedAt || new Date().toISOString()
    }));
    return jsonResponse({ ok: true, updatedAt: state.updatedAt || new Date().toISOString() });
  } catch (error) {
    return jsonResponse({ ok: false, error: error.message });
  }
}

function getOrCreateStateSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(HAPID_STATE_SHEET);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(HAPID_STATE_SHEET);
    sheet.getRange('A1').setValue(JSON.stringify({ habits: [], logs: {}, taskLogs: {}, updatedAt: null }));
  }
  return sheet;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
