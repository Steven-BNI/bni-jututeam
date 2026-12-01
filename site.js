/* BNI 新北市西A區｜聚團隊 共用導覽列與頁尾（全站只需在這裡改一次）
   所有連結用相對路徑，之後換網域不需要修改。 */
(function () {
  var file = (location.pathname.split('/').pop() || 'index.html').toLowerCase();
  var items = [
    { t: '關於我們', h: 'index.html#about', k: [] },
    { t: '分會資訊', h: 'index.html#chapters', k: [] },
    { t: '培訓公告', h: 'training.html', k: ['training.html', 'register.html', 'register-return.html', 'cancel-request.html', 'checkin.html', 'training-checkin.html', 'feedback.html'] },
    { t: '行事曆', h: 'calendar.html', k: ['calendar.html'] }
  ];
  var more = [
    { t: '籌備分會進度', h: 'founding.html', k: ['founding.html', 'jusheng-chains.html'] },
    { t: '金質獎章榮耀牆', h: 'gold.html', k: ['gold.html'] },
    { t: '成員介紹', h: 'members.html', k: ['members.html'] },
    { t: '分會週報', h: 'weekly.html', k: ['weekly.html'] },
    { t: '時間效益試算', h: 'calculator.html', k: ['calculator.html'] }
  ];
  var dna = ['dna-home.html', 'dna-index.html', 'dna-rules.html', 'dashboard.html'];

  function on(k) { return k.indexOf(file) > -1 ? ' class="on"' : ''; }
  var moreOn = more.some(function (m) { return m.k.indexOf(file) > -1; });

  var isHome = ['index.html', '', 'chapters.html', 'cases.html'].indexOf(file) > -1;
  if (isHome) {
    /* 首頁與公開頁給訪客看：只放公開內容，內部頁面入口收進「夥伴專區」 */
    items = [
      { t: '分會資訊', h: 'chapters.html', k: ['chapters.html'] },
      { t: '見證案例', h: 'cases.html', k: ['cases.html'] },
      { t: '近期活動', h: 'index.html#events', k: [] },
      { t: '認識聚團隊', h: 'index.html#about', k: [] }
    ];
    more = [];
  }
  /* 夥伴專區下拉：之後接上 LINE 登入時，只要在這裡加驗證即可 */
  var partner = [
    { t: '培訓報名', h: 'training.html' },
    { t: '行事曆', h: 'calendar.html' },
    { t: '成員介紹', h: 'members.html' },
    { t: '時間效益試算', h: 'calculator.html' },
    { t: '金質獎章榮耀牆', h: 'gold.html' },
    { t: '籌備分會進度', h: 'founding.html' },
    { t: 'DnA 專區', h: 'dna-home.html', sep: true }
  ];
  var html = '<div class="sn-in">' +
    '<a class="sn-brand" href="index.html"><span class="sn-logo">聚</span><span><b>BNI 新北市西A區</b><small>聚團隊</small></span></a>' +
    '<button class="sn-burger" type="button" aria-label="選單">☰</button>' +
    '<nav class="sn-menu">' +
    items.map(function (i) { return '<a href="' + i.h + '"' + on(i.k) + '>' + i.t + '</a>'; }).join('') +
    (isHome ? '' : '<div class="sn-more"><button type="button"' + (moreOn ? ' style="color:#fff;box-shadow:inset 0 -2px 0 #E8001D"' : '') + '>更多 ▾</button><div class="sn-drop">' +
    more.map(function (i) { return '<a href="' + i.h + '"' + on(i.k) + '>' + i.t + '</a>'; }).join('') +
    '</div></div>') +
    (isHome ? '<div class="sn-more sn-partner"><button type="button" class="sn-cta">夥伴專區 ▾</button><div class="sn-drop">' +
      partner.map(function (i) { return '<a href="' + i.h + '"' + (i.sep ? ' class="sep"' : '') + '>' + i.t + '</a>'; }).join('') +
      '</div></div>' : '<a class="sn-cta" href="dna-home.html">DnA 專區</a>') +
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
