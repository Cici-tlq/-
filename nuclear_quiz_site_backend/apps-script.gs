// 曙暮核光 · 核认知人格问卷 Google Apps Script 后台
// 复制到 Google Sheet 的 Apps Script 中，修改 ADMIN_TOKEN 后部署为 Web App。

const SHEET_NAME = 'responses';
const SUBMIT_TOKEN = 'shumuguang_submit_2026';
const ADMIN_TOKEN = '请把这里改成你自己的后台读取密钥';

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  sh.clear();
  sh.appendRow(['serverTime','clientTime','age','identity','major','typeCode','personaKey','personaName','q17','q18','rawJson']);
}

function doPost(e) {
  try {
    if ((e.parameter.action || '') !== 'submit') return text_('bad action');
    if ((e.parameter.token || '') !== SUBMIT_TOKEN) return text_('bad token');
    const payload = JSON.parse(e.parameter.payload || '{}');
    const record = payload.record || {};
    getSheet_().appendRow([
      new Date(),
      record.timestamp || '',
      record.age || '',
      record.identity || '',
      record.major || '',
      record.typeCode || '',
      record.personaKey || '',
      record.personaName || '',
      answerText_(record, 17),
      answerText_(record, 18),
      JSON.stringify(payload)
    ]);
    return text_('ok');
  } catch (err) {
    return text_('error: ' + err);
  }
}

function doGet(e) {
  const callback = e.parameter.callback || 'callback';
  if ((e.parameter.action || '') !== 'list') return jsonp_(callback, { error: 'bad action' });
  if ((e.parameter.token || '') !== ADMIN_TOKEN) return jsonp_(callback, { error: 'bad admin token' });
  const rows = getSheet_().getDataRange().getValues().slice(1);
  const records = [];
  rows.forEach(r => {
    try {
      const payload = JSON.parse(r[10] || '{}');
      const record = payload.record || {};
      record.serverTime = r[0];
      records.push(record);
    } catch (err) {}
  });
  return jsonp_(callback, { records });
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['serverTime','clientTime','age','identity','major','typeCode','personaKey','personaName','q17','q18','rawJson']);
  }
  return sh;
}

function answerText_(record, id) {
  const item = (record.readableAnswers || {})[String(id)] || (record.readableAnswers || {})[id];
  return item && item.text ? item.text : '';
}

function text_(s) {
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.TEXT);
}

function jsonp_(callback, data) {
  return ContentService.createTextOutput(callback + '(' + JSON.stringify(data) + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}
