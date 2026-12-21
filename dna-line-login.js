/* BNI 聚團隊｜DnA 專區 LINE 登入（取代帳號密碼）
   需先載入：LINE LIFF SDK、config.js、liff-helper.js，並放在 <head>
   - 已有 DnA 通行證：不做任何事
   - 在 LINE 裡打開：畫面先顯示「正在登入」，用 LINE 身分換通行證後直接進入，不會看到密碼畫面
   - 電腦瀏覽器：顯示「用 LINE 登入」按鈕
   - 帳號密碼只留一個小小的「備用登入」連結，LINE 出狀況時使用 */
(function () {
  var MAIN_GAS_URL = 'https://script.google.com/macros/s/AKfycbx4RlPROgjqOPWaI76XZ6Lh4kZIQMww5IeiDTIUM2y8VuBGf9OCPWoQHT4JNTl6OOWPYw/exec';
  if (sessionStorage.getItem('dna_token')) return;
  if (sessionStorage.getItem('dna_use_password') === '1') return; // 使用者選了備用登入

  var css = document.createElement('style');
  css.textContent =
    'html.dna-lp body > *:not(#bni-gate):not(#dna-lp-card):not(#bni-open-line){display:none !important}' +
    'html.dna-lp:not(.dna-lp-card)::after{content:"正在用 LINE 登入 DnA 專區…";position:fixed;inset:0;display:flex;align-items:center;' +
    'justify-content:center;background:#0D0D14;color:#C9A84C;font:16px system-ui,sans-serif;z-index:99990}' +
    '#dna-lp-card{position:fixed;inset:0;z-index:99990;display:flex;align-items:center;justify-content:center;background:#0D0D14;padding:24px;' +
    'font-family:"Noto Sans TC",system-ui,sans-serif}' +
    '#dna-lp-card .c{max-width:400px;width:100%;background:#16161f;border:1px solid #2b2b38;border-top:5px solid #C9A84C;border-radius:14px;' +
    'padding:28px 22px;text-align:center;color:#eee}' +
    '#dna-lp-card h2{margin:0 0 10px;font-size:20px;color:#C9A84C}' +
    '#dna-lp-card p{margin:0 0 18px;font-size:14px;line-height:1.7;color:#bbb}' +
    '#dna-lp-card button{display:block;width:100%;padding:13px;border:0;border-radius:10px;background:#06C755;color:#fff;font-size:16px;font-weight:700;cursor:pointer}' +
    '#dna-lp-card a{display:inline-block;margin-top:16px;font-size:12px;color:#777;text-decoration:underline;cursor:pointer}';
  document.head.appendChild(css);
  document.documentElement.classList.add('dna-lp');

  function usePassword() {
    sessionStorage.setItem('dna_use_password', '1');
    document.documentElement.classList.remove('dna-lp', 'dna-lp-card');
    var c = document.getElementById('dna-lp-card');
    if (c) c.remove();
  }

  function card(title, msg, withLoginBtn) {
    document.documentElement.classList.add('dna-lp-card');
    var c = document.getElementById('dna-lp-card');
    if (!c) { c = document.createElement('div'); c.id = 'dna-lp-card'; document.body.appendChild(c); }
    c.innerHTML = '<div class="c"><h2>' + title + '</h2><p>' + msg + '</p>' +
      (withLoginBtn ? '<button id="dnaLpLogin">用 LINE 登入</button>' : '') +
      '<a id="dnaLpPw">管理員備用登入</a></div>';
    if (withLoginBtn) document.getElementById('dnaLpLogin').onclick = function () { window.BNI_LIFF.startLineLogin(); };
    document.getElementById('dnaLpPw').onclick = usePassword;
  }

  function esc(s) { return String(s || '').replace(/[<>&]/g, ''); }

  async function run() {
    if (typeof window.liff === 'undefined' || !window.BNI_LIFF) {
      card('暫時無法使用 LINE 登入', '請重新整理頁面再試一次。', false);
      return;
    }
    try {
      var profile = await window.BNI_LIFF.initAndGetLineProfile({ autoLogin: false });
      if (!profile) return; // 正在導向 LINE 登入
      if (profile.notLoggedIn && profile.needLineApp && window.BNI_LIFF.showOpenInLine) {
        window.BNI_LIFF.showOpenInLine();
        return;
      }
      if (profile.notLoggedIn) {
        card('DnA 專區', '請用 LINE 登入，系統會依會員名單確認您的 DnA 身分。', true);
        return;
      }
      var idToken = window.liff.getIDToken && window.liff.getIDToken();
      if (!idToken) { card('無法取得 LINE 身分', '請關閉頁面後重新開啟。', false); return; }
      var res = await fetch(MAIN_GAS_URL, { method: 'POST', body: JSON.stringify({ action: 'dnaLineLogin', idToken: idToken }) });
      var data = await res.json();
      if (data.status === 'ok') {
        sessionStorage.setItem('dna_token', data.token);
        sessionStorage.setItem('dna_name', data.name);
        sessionStorage.setItem('dna_isManager', data.isManager ? '1' : '0');
        sessionStorage.setItem('dna_mustChange', '0');
        sessionStorage.setItem('dna_personalMsg', data.personalMessage || '');
        location.reload(); // 畫面維持「正在登入」，重新載入後直接進入系統
        return;
      }
      if (data.code === 'TOKEN_EXPIRED') {
        card('LINE 登入已過期', '請關閉頁面後，從 LINE 選單重新開啟 DnA 專區。', !window.liff.isInClient());
        return;
      }
      card('無法進入 DnA 專區', esc(data.message || '請聯繫區域辦公室。'), false);
    } catch (e) {
      card('連線失敗', '請檢查網路後重新開啟頁面。', false);
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', run);
  } else {
    run();
  }
})();
