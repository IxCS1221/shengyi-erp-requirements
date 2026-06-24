/**
 * 盛毅 ERP 需求收集與追蹤系統 - Apps Script 後端
 * 把這份檔案貼到 Google Sheet 的「擴充功能 > Apps Script」，然後部署成網頁應用程式。
 */

var SHEET_NAME = '需求列表';

var FIELDS = [
  'id', 'date', 'department', 'requester', 'module', 'type', 'priority', 'frequency',
  'title', 'asIs', 'toBe', 'hasScreenshot', 'involvedDepts', 'involvedFields',
  'noMasterRule', 'needApi', 'apiSpecs', 'engScope', 'engDbChange', 'engHours', 'resolution'
];

var HEADERS = [
  '編號', '提出日期', '提出部門', '提出人員', '受影響模組', '問題類型', '優先等級', '發生頻率',
  '問題/需求標題', '目前現況與痛點(As-Is)', '期望改善後狀態(To-Be)', '是否有截圖或範例資料',
  '涉及部門', '涉及資料欄位', '不在主檔時處理方式(PM定義)', '是否需要API串接/外部系統(PM定義)',
  'API串接規格與目的(PM定義)', '工程師判斷：影響範圍', '工程師判斷：需調整資料庫',
  '工程師判斷：預估工時/難度', '是否納入.NET新版重寫(決議)'
];

function getSheet_() {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
    }
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatDate_(d) {
  return Utilities.formatDate(d, 'Asia/Taipei', 'yyyy/MM/dd');
}

function doGet(e) {
  var sheet = getSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return jsonResponse_({ ok: true, data: [] });
  }
  var rows = sheet.getRange(2, 1, lastRow - 1, FIELDS.length).getValues();
  var data = rows
    .map(function (row) {
      var obj = {};
      FIELDS.forEach(function (f, i) {
        obj[f] = row[i] === undefined || row[i] === null ? '' : String(row[i]);
      });
      return obj;
    })
    .filter(function (obj) { return obj.id; });
  return jsonResponse_({ ok: true, data: data });
}

function doPost(e) {
  var sheet = getSheet_();
  var body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse_({ ok: false, error: '無法解析請求內容' });
  }

  var action = body.action;
  var data = body.data || {};

  if (action === 'create') {
    var lastRow = sheet.getLastRow();
    var nextId = String(lastRow);
    var item = {};
    FIELDS.forEach(function (f) { item[f] = data[f] !== undefined ? data[f] : ''; });
    item.id = nextId;
    item.date = formatDate_(new Date());

    var rowValues = FIELDS.map(function (f) { return item[f]; });
    sheet.appendRow(rowValues);
    return jsonResponse_({ ok: true, data: item });
  }

  if (action === 'update') {
    var id = String(data.id || '');
    var lastRow2 = sheet.getLastRow();
    if (lastRow2 < 2) {
      return jsonResponse_({ ok: false, error: '找不到資料' });
    }
    var ids = sheet.getRange(2, 1, lastRow2 - 1, 1).getValues().map(function (r) { return String(r[0]); });
    var idx = ids.indexOf(id);
    if (idx === -1) {
      return jsonResponse_({ ok: false, error: '找不到編號 ' + id });
    }
    var rowNum = idx + 2;
    var rowValues2 = FIELDS.map(function (f) { return data[f] !== undefined ? data[f] : ''; });
    sheet.getRange(rowNum, 1, 1, FIELDS.length).setValues([rowValues2]);
    return jsonResponse_({ ok: true, data: data });
  }

  return jsonResponse_({ ok: false, error: '未知的 action：' + action });
}
