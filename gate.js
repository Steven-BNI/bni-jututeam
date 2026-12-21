/* BNI 聚團隊｜會員頁面門禁
   用法（放在 <head>，需先載入 LIFF SDK、config.js、liff-helper.js）：
     <script src="gate.js?v=1" data-require="member"></script>   限聚團隊會員
     <script src="gate.js?v=1" data-require="dna"></script>      限 DnA（身分標籤含 DnA）
   注意：這是「分流」用的門禁，真正敏感的資料仍需後台自己檢查。 */
(function () {
  var me = document.currentScript;
  var need = ((me && me.getAttribute('data-require')) || 'member').toLowerCase();
  var NEED_TAG = need === 'dna' ? 'DnA' : '';

  var css = document.createElement('style');
  css.id = 'bni-gate-css';
  css.textContent =
    'html.bni-gating body > *:not(#bni-gate):not(#bni-open-line){display:none !important}' +
    '#bni-gate{position:fixed;inset:0;z-index:99999;display:flex;align-items:center;justify-content:center;' +
    'background:#FAF8F4;font-family:"Noto Sans TC",system-ui,-apple-system,sans-serif;padding:24px;color:#0D0D14}' +
    '#bni-gate .g-card{max-width:420px;width:100%;background:#fff;border-radius:14px;padding:28px 24px;' +
    'box-shadow:0 8px 30px rgba(0,0,0,.08);text-align:center;border-top:6px solid #E8001D}' +
    '#bni-gate .g-ico{font-size:40px;line-height:1;margin-bottom:10px}' +
    '#bni-gate h2{margin:0 0 10px;font-size:20px}' +
    '#bni-gate p{margin:0 0 18px;font-size:15px;line-height:1.7;color:#444}' +
    '#bni-gate a,#bni-gate button{display:block;width:100%;box-sizing:border-box;margin:10px 0 0;padding:13px;border-radius:10px;' +
    'font-size:16px;font-weight:700;text-decoration:none;border:0;cursor:pointer}' +
    '#bni-gate .g-pri{background:#E8001D;color:#fff}' +
    '#bni-gate .g-line{background:#06C755;color:#fff}' +
    '#bni-gate .g-sec{background:#f1ede6;color:#0D0D14}' +
    '#bni-gate .g-spin{width:34px;height:34px;border:4px solid #eee;border-top-color:#E8001D;border-radius:50%;' +
    'margin:6px auto 14px;animation:bnig 0.9s linear infinite}' +
    '@keyframes bnig{to{transform:rotate(360deg)}}' +
    'html.bni-gating:not(.bni-boxed)::before{content:"正在確認會員身分…";position:fixed;inset:0;display:flex;' +
    'align-items:center;justify-content:center;background:#FAF8F4;color:#444;font:16px system-ui,sans-serif;z-index:99998}';
  document.head.appendChild(css);
  document.documentElement.classList.add('bni-gating');

  var here = (location.pathname.split('/').pop() || 'index.html') + location.search;

  function box(html) {
    var g = document.getElementById('bni-gate');
    if (!g) {
      g = document.createElement('div');
      g.id = 'bni-gate';
      document.body.appendChild(g);
    }
    g.innerHTML = '<div class="g-card">' + html + '</div>';
    document.documentElement.classList.add('bni-boxed');
    return g;
  }

  function open() {
    finished = true;
    document.documentElement.classList.remove('bni-gating');
    var g = document.getElementById('bni-gate');
    if (g) g.remove();
  }

  function passes(role) {
    if (!role || !role.isMember) return false;
    if (NEED_TAG) return window.BNI_LIFF.hasTag(role, NEED_TAG);
    return true;
  }

  var step = '準備中';
  function showLoading(msg) {
    step = msg || step;
    box('<div class="g-spin"></div><p style="margin:0">' + step + '…</p>');
  }

  function showLogin() {
    finished = true;
    box('<div class="g-ico">🔐</div><h2>請先登入 LINE</h2>' +
      '<p>這個頁面限聚團隊會員使用，請用 LINE 登入確認身分。</p>' +
      '<button class="g-line" id="bniGateLogin">用 LINE 登入</button>' +
      '<a class="g-sec" href="index.html">返回首頁</a>');
    document.getElementById('bniGateLogin').onclick = function () { window.BNI_LIFF.startLineLogin(); };
  }

  function showBlocked(role) {
    finished = true;
    var mc = 'member-center.html?from=' + encodeURIComponent(here);
    if (NEED_TAG && role && role.isMember) {
      box('<div class="g-ico">🔒</div><h2>此區限 DnA 成員</h2>' +
        '<p>您是聚團隊會員，但目前沒有 DnA 權限。<br>如有疑問，請聯繫區域辦公室。</p>' +
        '<a class="g-sec" href="index.html">返回首頁</a>');
      return;
    }
    if (role && role.status === '重複，待確認') {
      box('<div class="g-ico">⚠️</div><h2>身分需要確認</h2>' +
        '<p>您填寫的姓名已綁定另一個 LINE 帳號。<br>請聯繫區域辦公室協助確認。</p>' +
        '<a class="g-sec" href="index.html">返回首頁</a>');
      return;
    }
    box('<div class="g-ico">🔒</div><h2>此功能限聚團隊會員</h2>' +
      '<p>如果您是聚團隊夥伴，請先到會員中心填寫<b>姓名與分會</b>（約 30 秒），系統比對後就能使用。</p>' +
      '<a class="g-pri" href="' + mc + '">前往會員中心</a>' +
      '<a class="g-sec" href="chapters.html">還不是會員？認識我們的分會</a>' +
      '<a class="g-sec" href="index.html">返回首頁</a>');
  }

  var finished = false;
  function showError(msg) {
    finished = true;
    box('<div class="g-ico">😥</div><h2>暫時無法確認身分</h2>' +
      '<p>' + String(msg || '請稍後再試').replace(/[<>&]/g, '') + '</p>' +
      '<button class="g-pri" onclick="location.reload()">重新整理</button>' +
      '<a class="g-sec" href="index.html">返回首頁</a>');
  }

  async function run() {
    if (typeof window.liff === 'undefined') { showError('LINE 元件載入失敗，請重新整理（錯誤：SDK）'); return; }
    if (!window.BNI_LIFF) { showError('頁面元件載入失敗（錯誤：helper）'); return; }
    var cached = window.BNI_LIFF.getCachedRole();
    if (passes(cached)) { open(); return; }
    showLoading('正在連線 LINE');
    setTimeout(function () {
      if (!finished) showError('連線逾時（停在：' + step + '）。請關閉頁面重新開啟，若仍相同請截圖給管理員。');
    }, 15000);
    try {
      var r = await window.BNI_LIFF.getMemberRole({
        autoLogin: true, force: !!cached,
        onStep: function (m) { if (!finished) showLoading(m); }
      });
      if (r.redirecting) return;
      if (r.notLoggedIn && r.needLineApp && window.BNI_LIFF.showOpenInLine) { finished = true; window.BNI_LIFF.showOpenInLine(); return; }
      if (r.notLoggedIn) { showLogin(); return; }
      if (r.error) { showError(r.error.message); return; }
      if (passes(r.role)) { open(); return; }
      // 第一次使用（還沒填過會員資料）：直接帶到會員中心，填完自動回來
      if (r.found === false && !(r.role && r.role.status === '重複，待確認')) {
        finished = true;
        showLoading('第一次使用，正在前往會員中心');
        location.replace('member-center.html?first=1&from=' + encodeURIComponent(here));
        return;
      }
      showBlocked(r.role);
    } catch (e) {
      showError(e && e.message);
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', run);
  } else {
    run();
  }
})();
