/* BNI 新北市西A區｜聚團隊 共用導覽列與頁尾（全站只需在這裡改一次）
   所有連結用相對路徑，之後換網域不需要修改。 */
(function () {
  var file = (location.pathname.split('/').pop() || 'index.html').toLowerCase();
  /* 全站同一套選單，順序同首頁：公開項目 + 夥伴專區下拉 */
  var items = [
    { t: '近期活動', h: 'index.html#events', k: [] },
    { t: '分會資訊', h: 'chapters.html', k: ['chapters.html'] },
    { t: '見證案例', h: 'cases.html', k: ['cases.html'] },
    { t: '拓展海外', h: 'global.html', k: ['global.html'] },
    { t: '認識聚團隊', h: 'index.html#about', k: [] }
  ];
  /* 夥伴專區下拉：之後接上 LINE 登入時，只要在這裡加驗證即可 */
  var partner = [
    { t: '培訓報名', h: 'training.html', need: 'member', k: ['training.html', 'register.html', 'register-return.html', 'cancel-request.html', 'checkin.html', 'training-checkin.html', 'feedback.html'] },
    { t: '籌備分會進度', h: 'founding.html', k: ['founding.html', 'jusheng-chains.html'] },
    { t: '成員介紹', h: 'members.html', need: 'member', k: ['members.html'] },
    { t: 'BNI活動行事曆', h: 'calendar.html', k: ['calendar.html'] },
    { t: '金質獎章榮耀牆', h: 'gold.html', k: ['gold.html'] },
    { t: '時間效益試算', h: 'calculator.html', k: ['calculator.html'] },
    { t: '會員中心', h: 'member-center.html', k: ['member-center.html'] },
    { t: '分會報名狀況', h: 'chapter-status.html', need: 'cr', k: ['chapter-status.html'] },
    { t: 'DnA 專區', h: 'dna-home.html', need: 'dna', k: ['dna-home.html', 'dna-index.html', 'dna-rules.html', 'dashboard.html', 'weekly.html'], sep: true }
  ];

  /* 依會員身分顯示選單：訪客看不到會員項目；DnA 項目只給身分含 DnA 的人
     身分來自會員中心／會員頁面確認後的暫存（bni_member_role） */
  var myRole = null;
  try { myRole = (JSON.parse(localStorage.getItem('bni_member_role') || 'null') || {}).role || null; } catch (e) {}
  var isMember = !!(myRole && myRole.isMember);
  var isDnA = isMember && (myRole.tags || []).some(function (x) { return String(x).toLowerCase() === 'dna'; });
  partner = partner.filter(function (m) {
    if (m.need === 'member') return isMember;
    if (m.need === 'dna') return isDnA;
    if (m.need === 'cr') return isMember && (myRole.tags || []).some(function (x) {
      return ['ed','執董','執行董事','辦公室','董事顧問','大使','活動協調統籌','主席','活動協調員','活動協調'].indexOf(String(x).toLowerCase()) > -1;
    });
    return true;
  });

  function getSavedMember() {
    var line = null, member = null;
    try { line = JSON.parse(localStorage.getItem('bni_line_profile') || 'null'); } catch (e) {}
    try { member = JSON.parse(localStorage.getItem('bni_member_profile') || 'null'); } catch (e) {}
    var display = (member && member.name) || (line && line.displayName) || '';
    var avatar = (line && line.pictureUrl) || '';
    return { display: display, avatar: avatar };
  }

  function escHtml(s) {
    return String(s || '').replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  var saved = getSavedMember();
  var memberBadge = '<a href="member-center.html" class="sn-member' + (file === 'member-center.html' ? ' on' : '') + '">' +
    (saved.avatar ? '<img class="sn-avatar" src="' + escHtml(saved.avatar) + '" alt="">' : '<span class="sn-avatar-ico">👤</span>') +
    '<span>' + (saved.display ? escHtml(saved.display) : '會員中心') + '</span></a>';

  function on(k) { return k.indexOf(file) > -1 ? ' class="on"' : ''; }
  var partnerOn = partner.some(function (m) { return m.k.indexOf(file) > -1; });

  var html = '<div class="sn-in">' +
    '<a class="sn-brand" href="index.html"><span class="sn-logo">聚</span><span><b>BNI 新北市西A區</b><small>聚團隊</small></span></a>' +
    '<button class="sn-burger" type="button" aria-label="選單">☰</button>' +
    '<nav class="sn-menu">' +
    items.map(function (i) { return '<a href="' + i.h + '"' + on(i.k) + '>' + i.t + '</a>'; }).join('') +
    '<div class="sn-more sn-partner"><button type="button" class="sn-cta' + (partnerOn ? ' cur' : '') + '">夥伴專區 ▾</button><div class="sn-drop">' +
    partner.map(function (i) { return '<a href="' + i.h + '"' + (i.sep ? ' class="sep' + (i.k.indexOf(file) > -1 ? ' on' : '') + '"' : on(i.k)) + '>' + i.t + '</a>'; }).join('') +
    '</div></div>' +
    memberBadge +
    '</nav></div>';

  var nav = document.createElement('header');
  nav.className = 'sn';
  nav.innerHTML = html;

  function mount() {
    var old = document.getElementById('site-nav');
    if (old) { old.replaceWith(nav); } else { document.body.insertBefore(nav, document.body.firstChild); }
    nav.querySelector('.sn-burger').addEventListener('click', function () { nav.classList.toggle('open'); });
    var mb = nav.querySelector('.sn-more > button');
    if (mb) {
    mb.addEventListener('click', function (e) { e.stopPropagation(); mb.parentNode.classList.toggle('open'); });
    document.addEventListener('click', function () { mb.parentNode.classList.remove('open'); });
    }

    if (!document.querySelector('.footer, .sf')) {
      var f = document.createElement('footer');
      f.className = 'sf';
      f.innerHTML = '<b>聚團隊</b>BNI 新北市西A區　板橋・土城・三峽';
      document.body.appendChild(f);
    }
  }
  if (document.readyState === 'loading') { document.addEventListener('DOMContentLoaded', mount); } else { mount(); }
})();
