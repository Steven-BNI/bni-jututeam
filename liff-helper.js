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

    if (!global.__bniLiffInit) global.__bniLiffInit = global.liff.init({ liffId: liffId });
    await global.__bniLiffInit;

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

  // ---- LINE 本人驗證用的 ID token ----
  function getIdToken() {
    try { return (global.liff && global.liff.getIDToken && global.liff.getIDToken()) || ''; }
    catch (e) { return ''; }
  }

  async function postGas(payload) {
    var gasUrl = (global.BNI_CONFIG && global.BNI_CONFIG.LINE_USER_GAS_URL) || '';
    if (!gasUrl) return { skipped: true };
    var res = await fetch(gasUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    return await res.json();
  }

  // ---- 會員身分快取（12 小時）----
  var ROLE_KEY = 'bni_member_role';
  var ROLE_TTL = 12 * 60 * 60 * 1000;
  function getCachedRole(userId) {
    try {
      var r = JSON.parse(localStorage.getItem(ROLE_KEY) || 'null');
      if (!r || !r.role) return null;
      if (userId && r.userId !== userId) return null;
      if (Date.now() - (r.ts || 0) > ROLE_TTL) return null;
      return r.role;
    } catch (e) { return null; }
  }
  function setCachedRole(userId, role) {
    try { localStorage.setItem(ROLE_KEY, JSON.stringify({ userId: userId, role: role, ts: Date.now() })); } catch (e) {}
  }
  function clearCachedRole() {
    try { localStorage.removeItem(ROLE_KEY); } catch (e) {}
  }
  function hasTag(role, tag) {
    if (!role || !role.tags) return false;
    var t = String(tag).toLowerCase();
    return role.tags.some(function (x) { return String(x).toLowerCase() === t; });
  }

  // token 過期時重新登入（LINE 裡重新整理一次；外部瀏覽器重新登入）
  function reloginForToken() {
    var key = 'bni_token_retry';
    var last = 0;
    try { last = Number(sessionStorage.getItem(key) || '0'); } catch (e) {}
    if (Date.now() - last < 20000) return false;
    try { sessionStorage.setItem(key, String(Date.now())); } catch (e) {}
    if (global.liff.isInClient()) {
      global.location.reload();
    } else {
      try { global.liff.logout(); } catch (e) {}
      startLineLogin();
    }
    return true;
  }

  function errOut(data) {
    var code = (data && data.code) || '';
    var msg = (data && data.message) || '';
    if (code === 'NO_ID_TOKEN') msg = '無法取得 LINE 身分憑證（LIFF 需開啟 openid 權限）';
    if (code === 'TOKEN_EXPIRED' || code === 'TOKEN_INVALID') msg = 'LINE 登入已過期，請重新開啟頁面';
    return { ok: false, code: code, message: msg || '後台回應錯誤' };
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
    var data = await postGas({
      action: 'saveLineUser',
      idToken: getIdToken(),
      displayName: profile.displayName,
      pictureUrl: profile.pictureUrl || '',
      name: extra.name || '',
      chapter: extra.chapter || '',
      phone: extra.phone || '',
      email: extra.email || ''
    });
    if (!data || data.status !== 'ok') {
      if (data && (data.code === 'TOKEN_EXPIRED' || data.code === 'TOKEN_INVALID')) reloginForToken();
      return errOut(data);
    }
    if (data.role) setCachedRole(profile.userId, data.role);
    return { ok: true, data: data, role: data.role || null, message: data.message || '已儲存' };
  }

  // 讀取自己的資料與身分（需 LINE 本人驗證）。userId 參數保留相容，實際以 token 為準。
  async function fetchLineUserFromGas(userId) {
    var gasUrl = (global.BNI_CONFIG && global.BNI_CONFIG.LINE_USER_GAS_URL) || '';
    if (!gasUrl) return { ok: false, skipped: true, user: null };
    var data = await postGas({ action: 'getMe', idToken: getIdToken() });
    if (!data || data.status !== 'ok') {
      if (data && (data.code === 'TOKEN_EXPIRED' || data.code === 'TOKEN_INVALID')) reloginForToken();
      var e = errOut(data);
      e.user = null;
      return e;
    }
    if (data.role) setCachedRole(userId || (data.user && data.user.userId) || '', data.role);
    return { ok: true, found: !!data.found, user: data.user || null, role: data.role || null };
  }

  // 取得目前登入者的會員身分；未登入 LINE 回傳 { notLoggedIn: true }
  async function getMemberRole(options) {
    options = options || {};
    var say = options.onStep || function () {};
    say('正在連線 LINE');
    var profile = await initAndGetLineProfile({ autoLogin: !!options.autoLogin });
    if (!profile) return { redirecting: true };
    if (profile.notLoggedIn) return { notLoggedIn: true };
    if (!options.force) {
      var cached = getCachedRole(profile.userId);
      if (cached) return { profile: profile, role: cached, cached: true };
    }
    say('正在確認會員身分');
    var res = await fetchLineUserFromGas(profile.userId);
    if (!res.ok) return { profile: profile, error: res };
    return { profile: profile, role: res.role, user: res.user };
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
    fetchLineUserFromGas: fetchLineUserFromGas,
    getMemberRole: getMemberRole,
    getCachedRole: getCachedRole,
    clearCachedRole: clearCachedRole,
    hasTag: hasTag
  };
})(window);
