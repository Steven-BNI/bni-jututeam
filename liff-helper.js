// ============================================================================
// BNI 聚團隊 - 共用 LIFF 抓取與存檔工具
// 需先載入：LINE LIFF SDK + config.js
// ============================================================================
(function (global) {
  var STORAGE_KEY = 'bni_line_profile';
  var LOGIN_GUARD_KEY = 'bni_liff_login_ts';

  function getCachedProfile() {
    try {
      var raw = localStorage.getItem(STORAGE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch (e) {
      return null;
    }
  }

  function setCachedProfile(profile) {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(profile));
    } catch (e) {
      // ignore storage quota errors
    }
  }

  function cleanUrlForLogin() {
    var u = new URL(global.location.href);
    u.searchParams.delete('code');
    u.searchParams.delete('state');
    u.searchParams.delete('liffClientId');
    u.searchParams.delete('liffRedirectUri');
    u.searchParams.delete('error');
    u.searchParams.delete('error_description');
    return u.toString();
  }

  function startLineLogin() {
    try {
      sessionStorage.setItem(LOGIN_GUARD_KEY, String(Date.now()));
    } catch (e) {}
    global.liff.login({ redirectUri: cleanUrlForLogin() });
  }

  async function initAndGetLineProfile(options) {
    options = options || {};
    var liffId = (global.BNI_CONFIG && global.BNI_CONFIG.LIFF_ID) || '';
    if (!liffId) {
      throw new Error('尚未在 config.js 設定 LIFF_ID');
    }
    if (typeof global.liff === 'undefined') {
      throw new Error('尚未載入 LINE LIFF SDK');
    }

    await global.liff.init({ liffId: liffId });

    if (!global.liff.isLoggedIn()) {
      var params = new URLSearchParams(global.location.search);
      var hasOAuthReturn = params.has('code') || params.has('error');
      var lastTry = 0;
      try { lastTry = Number(sessionStorage.getItem(LOGIN_GUARD_KEY) || '0'); } catch (e) {}
      var recentlyTried = (Date.now() - lastTry) < 15000;

      if (options.autoLogin === true && !global.liff.isInClient() && !hasOAuthReturn && !recentlyTried) {
        startLineLogin();
        return null;
      }
      return { notLoggedIn: true };
    }

    try { sessionStorage.removeItem(LOGIN_GUARD_KEY); } catch (e) {}
    var p = await global.liff.getProfile();
    var profile = {
      userId: p.userId || '',
      displayName: p.displayName || '',
      pictureUrl: p.pictureUrl || '',
      updatedAt: new Date().toISOString()
    };
    setCachedProfile(profile);
    return profile;
  }

  async function saveLineProfileToGas(profile, extra) {
    var gasUrl = (global.BNI_CONFIG && global.BNI_CONFIG.LINE_USER_GAS_URL) || '';
    if (!gasUrl) {
      return {
        ok: false,
        skipped: true,
        message: '尚未在 config.js 設定 LINE_USER_GAS_URL，目前僅暫存於瀏覽器本機。'
      };
    }

    extra = extra || {};
    var payload = {
      action: 'saveLineUser',
      userId: profile.userId,
      displayName: profile.displayName,
      pictureUrl: profile.pictureUrl || '',
      name: extra.name || '',
      chapter: extra.chapter || '',
      phone: extra.phone || '',
      email: extra.email || ''
    };

    var res = await fetch(gasUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    var data = await res.json();
    return {
      ok: data && (data.status === 'ok' || data.success === true),
      data: data,
      message: (data && data.message) || '已儲存至試算表'
    };
  }

  async function fetchLineUserFromGas(userId) {
    var gasUrl = (global.BNI_CONFIG && global.BNI_CONFIG.LINE_USER_GAS_URL) || '';
    if (!gasUrl || !userId) {
      return { ok: false, skipped: true, user: null };
    }
    var url = gasUrl + '?action=getLineUser&userId=' + encodeURIComponent(userId);
    var res = await fetch(url);
    var data = await res.json();
    return {
      ok: data && data.status === 'ok',
      found: !!(data && data.found),
      user: (data && data.user) || null
    };
  }

  // 培訓報名副本：只在測試環境寫入 LINE_USER_GAS_URL（正式環境不送）
  // 最多等 4 秒，不影響正式報名與付款跳轉
  async function saveRegistrationCopyToGas(payload) {
    var gasUrl = (global.BNI_CONFIG && global.BNI_CONFIG.LINE_USER_GAS_URL) || '';
    if (global.BNI_ENV !== 'test' || !gasUrl) {
      return { ok: false, skipped: true };
    }
    var body = JSON.stringify(Object.assign({}, payload, { action: 'saveRegistration' }));
    var send = fetch(gasUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: body,
      keepalive: true
    }).then(function (r) { return r.json(); })
      .then(function (d) { return { ok: !!(d && d.status === 'ok'), data: d }; });
    var timeout = new Promise(function (resolve) {
      setTimeout(function () { resolve({ ok: false, timeout: true }); }, 4000);
    });
    try {
      return await Promise.race([send, timeout]);
    } catch (e) {
      return { ok: false, error: e && e.message };
    }
  }

  global.BNI_LIFF = {
    saveRegistrationCopyToGas: saveRegistrationCopyToGas,
    getCachedProfile: getCachedProfile,
    setCachedProfile: setCachedProfile,
    initAndGetLineProfile: initAndGetLineProfile,
    startLineLogin: startLineLogin,
    saveLineProfileToGas: saveLineProfileToGas,
    fetchLineUserFromGas: fetchLineUserFromGas
  };
})(window);
