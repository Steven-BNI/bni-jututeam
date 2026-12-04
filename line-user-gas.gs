// ============================================================================
// LINE userId & 顯示名稱存檔後端 (Google Apps Script, 綁定在測試 Google 試算表)
// ============================================================================
var LINE_SHEET_NAME = 'LINE使用者';
var LINE_HEADERS = ['userId', '顯示名稱', '頭像網址', '首次建立時間', '最後更新時間'];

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
  }
  return sh;
}

function doGet() {
  return jsonOut_({ status: 'ok', service: 'line-user-store' });
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action !== 'saveLineUser') {
      return jsonOut_({ status: 'error', message: '未知的 action' });
    }

    var userId = String(body.userId || '').trim();
    var displayName = String(body.displayName || '').trim();
    var pictureUrl = String(body.pictureUrl || '').trim();
    if (!userId) {
      return jsonOut_({ status: 'error', message: '缺少 userId' });
    }

    var sh = getLineSheet_();
    var now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
    var lastRow = sh.getLastRow();

    if (lastRow >= 2) {
      var ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]).trim() === userId) {
          var rowNum = i + 2;
          sh.getRange(rowNum, 2, 1, 2).setValues([[displayName, pictureUrl]]);
          sh.getRange(rowNum, 5).setValue(now);
          return jsonOut_({ status: 'ok', updated: true, message: '已更新 LINE 使用者資料' });
        }
      }
    }

    sh.appendRow([userId, displayName, pictureUrl, now, now]);
    return jsonOut_({ status: 'ok', created: true, message: '已新增 LINE 使用者資料' });
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.message });
  }
}

