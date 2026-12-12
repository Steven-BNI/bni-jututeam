// ============================================================================
// LINE userId & 會員主檔後端 (Google Apps Script, 綁定在 Google 試算表)
// 支援：
// 1. POST action='saveLineUser'：新增或更新 LINE 使用者與基本資料（姓名/分會/手機/Email）
// 2. GET  action='getLineUser'&userId=xxx：依 userId 查詢已存資料供表單自動帶入
// 3. POST action='saveRegistration'：培訓報名副本（正式版照常寫入，這裡另存一份對照）
// ============================================================================
var REG_SHEET_NAME = '培訓報名';
var REG_HEADERS = [
  '寫入時間', 'userId', 'LINE顯示名稱',
  '培訓名稱', '培訓日期', '地點',
  '姓名', '分會', '手機', 'Email', '餐點',
  '身份', '金額', '付款方式', 'ATM末五碼',
  '正式寫入結果', '正式回應訊息', '前端送出時間'
];

function getRegSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(REG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(REG_SHEET_NAME);
    sh.appendRow(REG_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, REG_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#CF2030')
      .setFontColor('#ffffff');
  }
  return sh;
}

function saveRegistration_(body) {
  function s(v) { return v === undefined || v === null ? '' : String(v).trim(); }
  var now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
  var row = [
    now, s(body.userId), s(body.displayName),
    s(body.trainingName), s(body.trainingDate), s(body.location),
    s(body.name), s(body.chapter), s(body.phone), s(body.email), s(body.meal),
    s(body.identity), s(body.fee), s(body.payMethod), s(body.atmLast5),
    s(body.prodStatus), s(body.prodMessage), s(body.timestamp)
  ];
  var sh = getRegSheet_();
  var r = sh.getLastRow() + 1;
  // 整列設為純文字，避免手機開頭 0、ATM 末五碼被吃掉
  sh.getRange(r, 1, 1, REG_HEADERS.length).setNumberFormat('@').setValues([row]);
  return jsonOut_({ status: 'ok', message: '已寫入培訓報名副本' });
}
var LINE_SHEET_NAME = 'LINE使用者';
var LINE_HEADERS = [
  'userId', '顯示名稱', '頭像網址',
  '中文姓名', '分會', '手機', 'Email',
  '首次建立時間', '最後更新時間'
];

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getLineSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(LINE_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(LINE_SHEET_NAME);
    sh.appendRow(LINE_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, LINE_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#06C755')
      .setFontColor('#ffffff');
    // 手機欄位設為純文字避免開頭 0 消失
    sh.getRange(2, 6, 2000, 1).setNumberFormat('@');
  }
  return sh;
}

function findLineUserRow_(sh, userId) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return null;
  var rows = sh.getRange(2, 1, lastRow - 1, LINE_HEADERS.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === userId) {
      return { rowNum: i + 2, vals: rows[i] };
    }
  }
  return null;
}

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action === 'getLineUser') {
    var userId = String((e.parameter && e.parameter.userId) || '').trim();
    if (!userId) {
      return jsonOut_({ status: 'error', message: '缺少 userId' });
    }
    var found = findLineUserRow_(getLineSheet_(), userId);
    if (!found) {
      return jsonOut_({ status: 'ok', found: false });
    }
    var v = found.vals;
    return jsonOut_({
      status: 'ok',
      found: true,
      user: {
        userId: String(v[0] || ''),
        displayName: String(v[1] || ''),
        pictureUrl: String(v[2] || ''),
        name: String(v[3] || ''),
        chapter: String(v[4] || ''),
        phone: String(v[5] || ''),
        email: String(v[6] || '')
      }
    });
  }
  return jsonOut_({ status: 'ok', service: 'line-user-store' });
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'saveRegistration') {
      return saveRegistration_(body);
    }
    if (body.action !== 'saveLineUser') {
      return jsonOut_({ status: 'error', message: '未知的 action' });
    }

    var userId = String(body.userId || '').trim();
    if (!userId) {
      return jsonOut_({ status: 'error', message: '缺少 userId' });
    }

    var displayName = String(body.displayName || '').trim();
    var pictureUrl = String(body.pictureUrl || '').trim();
    var name = String(body.name || '').trim();
    var chapter = String(body.chapter || '').trim();
    var phone = String(body.phone || '').trim();
    var email = String(body.email || '').trim();

    var sh = getLineSheet_();
    var now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
    var found = findLineUserRow_(sh, userId);

    if (found) {
      var old = found.vals;
      var updatedRow = [
        userId,
        displayName || String(old[1] || ''),
        pictureUrl || String(old[2] || ''),
        name || String(old[3] || ''),
        chapter || String(old[4] || ''),
        phone || String(old[5] || ''),
        email || String(old[6] || ''),
        old[7] || now,
        now
      ];
      sh.getRange(found.rowNum, 1, 1, LINE_HEADERS.length).setValues([updatedRow]);
      return jsonOut_({ status: 'ok', updated: true, message: '已更新 LINE 使用者資料' });
    }

    sh.appendRow([userId, displayName, pictureUrl, name, chapter, phone, email, now, now]);
    return jsonOut_({ status: 'ok', created: true, message: '已新增 LINE 使用者資料' });
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.message });
  }
}
