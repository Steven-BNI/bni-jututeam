/* BNI 聚團隊｜DnA 專區 LINE 免密碼登入
   需先載入：LINE LIFF SDK、config.js、liff-helper.js
   沒有 DnA 通行證時，自動用 LINE 身分向主後台換一張；失敗就保留原本的帳號密碼登入。 */
(function () {
  var MAIN_GAS_URL = 'https://script.google.com/macros/s/AKfycbx4RlPROgjqOPWaI76XZ6Lh4kZIQMww5IeiDTIUM2y8VuBGf9OCPWoQHT4JNTl6OOWPYw/exec';
  var TRIED_KEY = 'dna_line_tried';

  if (sessionStorage.getItem('dna_token')) return;
  if (sessionStorage.getItem(TRIED_KEY)) return;

  function note(msg, isErr) {
    var box = document.getElementById('dnaLineNote');
    if (!box) {
      box = document.createElement('div');
      box.id = 'dnaLineNote';
      box.style.cssText = 'position:fixed;left:50%;top:16px;transform:translateX(-50%);z-index:100000;max-width:92%;' +
        'padding:10px 16px;border-radius:10px;font:14px/1.6 system-ui,sans-serif;box-shadow:0 4px 16px rgba(0,0,0,.15)';
      document.body.appendChild(box);
    }
    box.style.background = isErr ? '#FFF4E5' : '#E8F7EE';
    box.style.color = isErr ? '#8A4B00' : '#0B6B3A';
    box.textContent = msg;
    if (isErr) setTimeout(function () { if (box.parentNode) box.remove(); }, 9000);
  }

  async function run() {
    if (typeof window.liff === 'undefined' || !window.BNI_LIFF) return;
    try {
      var profile = await window.BNI_LIFF.initAndGetLineProfile({ autoLogin: false });
      if (!profile || profile.notLoggedIn) return; // 沒登入 LINE（例如電腦瀏覽器）→ 用原本密碼登入
      var idToken = window.liff.getIDToken && window.liff.getIDToken();
      if (!idToken) return;
      sessionStorage.setItem(TRIED_KEY, '1');
      note('正在用 LINE 身分登入 DnA 專區…');
      var res = await fetch(MAIN_GAS_URL, { method: 'POST', body: JSON.stringify({ action: 'dnaLineLogin', idToken: idToken }) });
      var data = await res.json();
      if (data.status === 'ok') {
        sessionStorage.setItem('dna_token', data.token);
        sessionStorage.setItem('dna_name', data.name);
        sessionStorage.setItem('dna_isManager', data.isManager ? '1' : '0');
        sessionStorage.setItem('dna_mustChange', '0');
        sessionStorage.setItem('dna_personalMsg', data.personalMessage || '');
        location.reload();
        return;
      }
      note('LINE 自動登入未完成：' + (data.message || '請改用帳號密碼登入'), true);
    } catch (e) {
      note('LINE 自動登入失敗，請改用帳號密碼登入', true);
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', run);
  } else {
    run();
  }
})();
