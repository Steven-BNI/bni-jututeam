// ============================================================================
// 聚團隊 LINE 會員後台 (Google Apps Script, 綁定在「聚團隊會員資料」試算表)
// 版本：2026-12-13 v2（會員名單比對＋身分標籤＋LINE 本人驗證）
//
// 分頁：
//   LINE使用者：每位登入過會員中心的 LINE 帳號（程式自動維護）
//   會員名單  ：Steven 自己維護，欄位：分會｜姓名｜身分｜綁定LINE（程式自動填）｜備註
//   培訓報名  ：測試環境的報名副本（正式環境不寫）
//
// 安全：所有讀寫會員資料的動作，都要帶 LINE ID token，
//       後台向 LINE 驗證過才知道「是誰」，不相信前端傳來的 userId。
// ============================================================================

// LINE Login Channel ID（= LIFF ID 「-」前面那段數字）。可用多個，逗號分隔。
var LINE_CHANNEL_IDS = ['1603565170'];

var LINE_SHEET_NAME = 'LINE使用者';
var LINE_HEADERS = [
  'userId', '顯示名稱', '頭像網址',
  '中文姓名', '分會', '手機', 'Email',
  '首次建立時間', '最後更新時間', '會員狀態', '身分'
];

var ROSTER_SHEET_NAME = '會員名單';
var ROSTER_HEADERS = ['分會', '姓名', '身分', '綁定LINE（自動）', '備註'];

var REG_SHEET_NAME = '培訓報名';
var REG_HEADERS = [
  '寫入時間', 'userId', 'LINE顯示名稱',
  '培訓名稱', '培訓日期', '地點',
  '姓名', '分會', '手機', 'Email', '餐點',
  '身份', '金額', '付款方式', 'ATM末五碼',
  '正式寫入結果', '正式回應訊息', '前端送出時間'
];

// ---------------------------------------------------------------------------
// 共用工具
// ---------------------------------------------------------------------------
function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function now_() {
  return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
}

function str_(v) {
  return v === undefined || v === null ? '' : String(v).trim();
}

// 防止有人輸入 =、+、-、@ 開頭的字被試算表當成公式
function safe_(v) {
  var s = str_(v).slice(0, 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function safePhone_(v) {
  return str_(v).replace(/[^\d+]/g, '').slice(0, 20);
}

// 姓名比對用：去掉空白、英文、數字、符號，統一常見異體字
var VARIANTS_ = {
  '凃': '涂', '臺': '台', '勲': '勳', '峯': '峰', '羣': '群', '裏': '裡',
  '綉': '繡', '甯': '寧', '恆': '恒', '眞': '真', '冲': '沖', '叶': '葉',
  '啓': '啟', '敎': '教', '温': '溫', '黄': '黃', '吴': '吳', '赵': '趙'
};
function normName_(s) {
  s = str_(s).normalize('NFKC');
  s = s.replace(/[\sA-Za-z0-9_.\-()（）\[\]【】,，、・·'"’]/g, '');
  return s.split('').map(function (c) { return VARIANTS_[c] || c; }).join('');
}
function normChapter_(s) {
  s = str_(s).normalize('NFKC').replace(/\s/g, '');
  s = s.replace(/BNI/ig, '').replace(/籌備會|籌備|分會/g, '');
  return s.split('').map(function (c) { return VARIANTS_[c] || c; }).join('');
}

function splitTags_(s) {
  return str_(s).split(/[,，、\/;；\s]+/).map(function (t) { return t.trim(); })
    .filter(function (t) { return t; });
}

// ---------------------------------------------------------------------------
// LINE 本人驗證：把 ID token 拿去問 LINE，回傳真正的 userId
// ---------------------------------------------------------------------------
function verifyIdToken_(idToken) {
  if (!idToken) return { ok: false, code: 'NO_ID_TOKEN' };
  var lastErr = '';
  for (var i = 0; i < LINE_CHANNEL_IDS.length; i++) {
    var res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
      method: 'post',
      payload: { id_token: idToken, client_id: LINE_CHANNEL_IDS[i] },
      muteHttpExceptions: true
    });
    var data = {};
    try { data = JSON.parse(res.getContentText()); } catch (e) {}
    if (res.getResponseCode() === 200 && data.sub) {
      return { ok: true, userId: data.sub, name: data.name || '', picture: data.picture || '' };
    }
    lastErr = (data && (data.error_description || data.error)) || ('HTTP ' + res.getResponseCode());
  }
  var expired = /expired/i.test(lastErr);
  return { ok: false, code: expired ? 'TOKEN_EXPIRED' : 'TOKEN_INVALID', message: lastErr };
}

// ---------------------------------------------------------------------------
// 分頁
// ---------------------------------------------------------------------------
function getLineSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(LINE_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(LINE_SHEET_NAME);
    sh.appendRow(LINE_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(2, 6, 2000, 1).setNumberFormat('@');
  }
  // 舊版只有 9 欄，補上新欄位標題
  var head = sh.getRange(1, 1, 1, LINE_HEADERS.length).getValues()[0];
  if (str_(head[9]) !== LINE_HEADERS[9] || str_(head[10]) !== LINE_HEADERS[10]) {
    sh.getRange(1, 1, 1, LINE_HEADERS.length).setValues([LINE_HEADERS]);
  }
  sh.getRange(1, 1, 1, LINE_HEADERS.length)
    .setFontWeight('bold').setBackground('#06C755').setFontColor('#ffffff');
  return sh;
}

function getRosterSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(ROSTER_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ROSTER_SHEET_NAME);
    sh.appendRow(ROSTER_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ROSTER_HEADERS.length)
      .setFontWeight('bold').setBackground('#CF2030').setFontColor('#ffffff');
  } else {
    // 若只填了 分會/姓名/身分 三欄，補上第 4、5 欄標題
    var head = sh.getRange(1, 1, 1, ROSTER_HEADERS.length).getValues()[0];
    if (!str_(head[3])) sh.getRange(1, 4).setValue(ROSTER_HEADERS[3]);
    if (!str_(head[4])) sh.getRange(1, 5).setValue(ROSTER_HEADERS[4]);
  }
  return sh;
}

function findLineUserRow_(sh, userId) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return null;
  var rows = sh.getRange(2, 1, lastRow - 1, LINE_HEADERS.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (str_(rows[i][0]) === userId) return { rowNum: i + 2, vals: rows[i] };
  }
  return null;
}

// ---------------------------------------------------------------------------
// 會員判斷：
// 1. 會員名單「綁定LINE」欄已是此人 → 會員（也可由 Steven 手動貼 userId 綁定）
// 2. 否則用 分會＋姓名 比對；該列還沒綁定 → 自動綁定給此人
// 3. 該列已綁定給別人 → 「重複，待確認」，不給會員權限
// ---------------------------------------------------------------------------
function resolveRole_(userId, name, chapter) {
  var sh = getRosterSheet_();
  var lastRow = sh.getLastRow();
  var result = { isMember: false, status: '訪客', tags: [], rosterName: '', rosterChapter: '' };
  if (lastRow < 2) return result;
  var rows = sh.getRange(2, 1, lastRow - 1, 4).getValues();

  for (var i = 0; i < rows.length; i++) {
    if (str_(rows[i][3]) === userId && str_(rows[i][1])) {
      return { isMember: true, status: '會員', tags: splitTags_(rows[i][2]),
               rosterName: str_(rows[i][1]), rosterChapter: str_(rows[i][0]) };
    }
  }

  var nName = normName_(name), nChap = normChapter_(chapter);
  if (!nName || !nChap) return result;

  for (var j = 0; j < rows.length; j++) {
    if (normName_(rows[j][1]) === nName && normChapter_(rows[j][0]) === nChap) {
      var bound = str_(rows[j][3]);
      if (!bound) {
        sh.getRange(j + 2, 4).setValue(userId);
        return { isMember: true, status: '會員', tags: splitTags_(rows[j][2]),
                 rosterName: str_(rows[j][1]), rosterChapter: str_(rows[j][0]) };
      }
      var note = str_(sh.getRange(j + 2, 5).getValue());
      var flag = '重複綁定待確認：' + userId;
      if (note.indexOf(userId) === -1) {
        sh.getRange(j + 2, 5).setValue(note ? note + '；' + flag : flag);
      }
      result.status = '重複，待確認';
      return result;
    }
  }
  return result;
}

function roleOut_(role) {
  return { isMember: role.isMember, status: role.status, tags: role.tags,
           rosterName: role.rosterName, rosterChapter: role.rosterChapter };
}

// ---------------------------------------------------------------------------
// 動作
// ---------------------------------------------------------------------------
function getMe_(body) {
  var v = verifyIdToken_(body.idToken);
  if (!v.ok) return jsonOut_({ status: 'error', code: v.code, message: v.message || '' });

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getLineSheet_();
    var found = findLineUserRow_(sh, v.userId);
    var user = null, role;
    if (found) {
      var x = found.vals;
      user = { userId: v.userId, displayName: str_(x[1]), pictureUrl: str_(x[2]),
               name: str_(x[3]), chapter: str_(x[4]), phone: str_(x[5]), email: str_(x[6]) };
      role = resolveRole_(v.userId, user.name, user.chapter);
      sh.getRange(found.rowNum, 10, 1, 2).setValues([[role.status, role.tags.join(', ')]]);
    } else {
      role = resolveRole_(v.userId, '', '');
    }
    return jsonOut_({ status: 'ok', found: !!found, user: user, role: roleOut_(role) });
  } finally {
    lock.releaseLock();
  }
}

function saveLineUser_(body) {
  var v = verifyIdToken_(body.idToken);
  if (!v.ok) return jsonOut_({ status: 'error', code: v.code, message: v.message || '' });

  var userId = v.userId;
  var displayName = safe_(body.displayName || v.name);
  var pictureUrl = str_(body.pictureUrl || v.picture).slice(0, 500);
  var name = safe_(body.name);
  var chapter = safe_(body.chapter);
  var phone = safePhone_(body.phone);
  var email = safe_(body.email);

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getLineSheet_();
    var now = now_();
    var found = findLineUserRow_(sh, userId);
    var role = resolveRole_(userId, name, chapter);
    var tagsText = role.tags.join(', ');

    if (found) {
      var old = found.vals;
      var row = [
        userId,
        displayName || str_(old[1]),
        pictureUrl || str_(old[2]),
        name || str_(old[3]),
        chapter || str_(old[4]),
        phone || str_(old[5]),
        email || str_(old[6]),
        old[7] || now,
        now,
        role.status,
        tagsText
      ];
      sh.getRange(found.rowNum, 6).setNumberFormat('@');
      sh.getRange(found.rowNum, 1, 1, LINE_HEADERS.length).setValues([row]);
    } else {
      var r = sh.getLastRow() + 1;
      sh.getRange(r, 6).setNumberFormat('@');
      sh.getRange(r, 1, 1, LINE_HEADERS.length).setValues([[
        userId, displayName, pictureUrl, name, chapter, phone, email, now, now, role.status, tagsText
      ]]);
    }
    return jsonOut_({
      status: 'ok',
      message: found ? '已更新會員資料' : '已新增會員資料',
      role: roleOut_(role)
    });
  } finally {
    lock.releaseLock();
  }
}

// 測試環境的培訓報名副本（正式網站不會呼叫）
function getRegSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(REG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(REG_SHEET_NAME);
    sh.appendRow(REG_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, REG_HEADERS.length)
      .setFontWeight('bold').setBackground('#CF2030').setFontColor('#ffffff');
  }
  return sh;
}

function saveRegistration_(body) {
  var row = [
    now_(), safe_(body.userId), safe_(body.displayName),
    safe_(body.trainingName), safe_(body.trainingDate), safe_(body.location),
    safe_(body.name), safe_(body.chapter), safePhone_(body.phone), safe_(body.email), safe_(body.meal),
    safe_(body.identity), safe_(body.fee), safe_(body.payMethod), safe_(body.atmLast5),
    safe_(body.prodStatus), safe_(body.prodMessage), safe_(body.timestamp)
  ];
  var sh = getRegSheet_();
  var r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, REG_HEADERS.length).setNumberFormat('@').setValues([row]);
  return jsonOut_({ status: 'ok', message: '已寫入培訓報名副本' });
}

// ---------------------------------------------------------------------------
// 入口
// ---------------------------------------------------------------------------
function doGet(e) {
  // 舊版的 getLineUser（只靠 userId 查資料）已停用，避免個資外洩
  return jsonOut_({ status: 'ok', service: 'juteam-line-member', version: '2026-12-13-v2' });
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'getMe') return getMe_(body);
    if (body.action === 'saveLineUser') return saveLineUser_(body);
    if (body.action === 'saveRegistration') return saveRegistration_(body);
    return jsonOut_({ status: 'error', message: '未知的 action' });
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.message });
  }
}

// 在 Apps Script 編輯器手動執行一次，建立「會員名單」分頁並完成授權
function setupSheets() {
  getLineSheet_();
  getRosterSheet_();
}

// 第一次部署後執行一次：讓 Google 開放「連線至外部服務（LINE 驗證）」權限
function authorizeLine() {
  UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify?access_token=test', { muteHttpExceptions: true });
}
