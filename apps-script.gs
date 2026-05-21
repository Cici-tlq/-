// Google Apps Script 后台。复制到 Google Sheet 的 Apps Script 中。
// 部署为 Web App 后，把 URL 填到 index.html 和 admin.html 的 CONFIG.googleScriptUrl。
const TOKEN='shumuguang2026';
const SHEET_NAME='responses';
function setup(){const ss=SpreadsheetApp.getActiveSpreadsheet();let sh=ss.getSheetByName(SHEET_NAME)||ss.insertSheet(SHEET_NAME);sh.clear();sh.appendRow(['serverTime','rawJson']);}
function doPost(e){try{if(e.parameter.token!==TOKEN)return out('bad token','TEXT');const ss=SpreadsheetApp.getActiveSpreadsheet();let sh=ss.getSheetByName(SHEET_NAME)||ss.insertSheet(SHEET_NAME);sh.appendRow([new Date(),e.parameter.payload||'{}']);return out('ok','TEXT')}catch(err){return out('error '+err,'TEXT')}}
function doGet(e){if(e.parameter.token!==TOKEN)return js(e.parameter.callback,{records:[],error:'bad token'});const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);if(!sh)return js(e.parameter.callback,{records:[]});const vals=sh.getDataRange().getValues().slice(1);const records=vals.map(r=>{try{return JSON.parse(r[1]||'{}')}catch(e){return null}}).filter(Boolean);return js(e.parameter.callback,{records})}
function out(t,type){return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.TEXT)}
function js(cb,data){return ContentService.createTextOutput((cb||'callback')+'('+JSON.stringify(data)+');').setMimeType(ContentService.MimeType.JAVASCRIPT)}
