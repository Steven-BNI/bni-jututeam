// ============================================================================
// BNI 聚團隊網站 - 環境切換設定檔
// ============================================================================
// 開發／測試時請保持 'test'；準備發布回正式環境時，將下方改為 'prod' 即可。
var BNI_ENV = 'test';

var BNI_ENVIRONMENTS = {
  // 測試環境：請填入測試帳號（例如 ly3cboss@gmail.com）部署的新網址與試算表 ID
  // 留空 '' 時不會寫入任何正式資料庫，確保正式資料安全。
  test: {
    MAIN_GAS_URL: 'https://script.google.com/macros/s/AKfycbw_oBJiRPMDgyOxznlD6fRSBta8jP42aSAsqRtWwxJUFejmV1SX14tjnzfKNNf0ONQ/exec',
    HANDBOOK_GAS_URL: '',
    DASHBOARD_SHEET_ID: '',
    WEEKLY_SHEET_ID: '',
    LIFF_ID: '1603565170-6GcnhxVZ'
  },

  // 正式環境：原本線上使用的資料庫與 Apps Script 設定
  prod: {
    MAIN_GAS_URL: 'https://script.google.com/macros/s/AKfycbx4RlPROgjqOPWaI76XZ6Lh4kZIQMww5IeiDTIUM2y8VuBGf9OCPWoQHT4JNTl6OOWPYw/exec',
    HANDBOOK_GAS_URL: 'https://script.google.com/macros/s/AKfycbym_ZJ9nRHSmIKFyNCaaooXWVDgJomRv16KDI-I1qGMnX8deKXkAQN8uJeuruz53qXOcA/exec',
    DASHBOARD_SHEET_ID: '1gD7k1ZI81gSC5FbkiimFAiHm0AvbBQI0k0jFRfKXJsA',
    WEEKLY_SHEET_ID: '1Z6ZUPXNRtmQrE-xMNXoKGrJctz5qzWcI-kdGrtJU1tU',
    LIFF_ID: ''
  }
};

window.BNI_ENV = BNI_ENV;
window.BNI_CONFIG = BNI_ENVIRONMENTS[BNI_ENV] || BNI_ENVIRONMENTS.test;

