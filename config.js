// ============================================================================
// BNI 聚團隊網站 - 環境切換設定檔
// ============================================================================
// 依網址自動切換：正式網域 juteam.com.tw → 'prod'；其他（juteam-test.github.io、本機）→ 'test'。
// 同一份程式可同時放在正式站與測試站，不必在上線前手動改這裡。
var BNI_PROD_HOSTS = ['juteam.com.tw', 'www.juteam.com.tw'];
var BNI_ENV = BNI_PROD_HOSTS.indexOf(String(location.hostname).toLowerCase()) > -1 ? 'prod' : 'test';

var BNI_ENVIRONMENTS = {
  // 測試環境：ly3cboss@gmail.com 部署的測試試算表，與正式資料隔離
  test: {
    MAIN_GAS_URL: '',
    // LINE 會員資料（line-user-gas.gs）：會員中心存檔、報名自動帶入、測試環境的報名副本
    LINE_USER_GAS_URL: 'https://script.google.com/macros/s/AKfycbw_oBJiRPMDgyOxznlD6fRSBta8jP42aSAsqRtWwxJUFejmV1SX14tjnzfKNNf0ONQ/exec',
    HANDBOOK_GAS_URL: '',
    DASHBOARD_SHEET_ID: '',
    WEEKLY_SHEET_ID: '',
    LIFF_ID: '1603565170-6GcnhxVZ'
  },

  // 正式環境：原本線上使用的資料庫與 Apps Script 設定
  prod: {
    MAIN_GAS_URL: 'https://script.google.com/macros/s/AKfycbx4RlPROgjqOPWaI76XZ6Lh4kZIQMww5IeiDTIUM2y8VuBGf9OCPWoQHT4JNTl6OOWPYw/exec',
    // 正式會員資料試算表：bluephone168@gmail.com 雲端的活頁簿（2026/12/13 部署，與測試環境分開）。
    // 之後要換成另一份試算表時，只要改這一行。
    LINE_USER_GAS_URL: 'https://script.google.com/macros/s/AKfycbyOvbzvrjPdmDh8pjmmQ2pzav-wBuYhe-GQpyrfaTwycZZnbx2YBUJkdKj3HcWIMm4jEQ/exec',
    HANDBOOK_GAS_URL: 'https://script.google.com/macros/s/AKfycbym_ZJ9nRHSmIKFyNCaaooXWVDgJomRv16KDI-I1qGMnX8deKXkAQN8uJeuruz53qXOcA/exec',
    DASHBOARD_SHEET_ID: '1gD7k1ZI81gSC5FbkiimFAiHm0AvbBQI0k0jFRfKXJsA',
    WEEKLY_SHEET_ID: '1Z6ZUPXNRtmQrE-xMNXoKGrJctz5qzWcI-kdGrtJU1tU',
    // 藍宇3C Channel 的 LIFF，Endpoint URL：https://juteam.com.tw/
    LIFF_ID: '1603565170-6GcnhxVZ'
  }
};

window.BNI_ENV = BNI_ENV;
window.BNI_CONFIG = BNI_ENVIRONMENTS[BNI_ENV] || BNI_ENVIRONMENTS.test;
