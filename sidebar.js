/* sidebar.js (v59) — panneau de navigation latéral gauche pour les pages d'administration.
 * S'affiche après la connexion (le script surveille l'appel « accountLogin ») avec les rubriques autorisées pour le niveau du compte.
 * Ajouter une rubrique = ajouter une ligne dans ITEMS ci-dessous. */
(function () {
  'use strict';
  var ITEMS = [
    { href: 'Accueil.html', icon: '🏠', label: 'Accueil' },
    { href: 'index.html', icon: '📝', label: 'Enquêtes', only: ['admin'] },
    { href: 'AdminDashboard.html', icon: '📊', label: 'Tableau de bord', not: ['comptable'] },
    { href: 'AdminSuivi.html', icon: '📈', label: 'Suivi de la collecte', only: ['admin', 'superviseur', 'superviseur_act'] },
    { href: 'FactureSuperviseur.html', icon: '🧾', label: 'Ma facture', only: ['superviseur', 'superviseur_act'] },
    { href: 'AdminRapport.html', icon: '📑', label: 'Rapports', only: ['admin'] },
    { href: 'AdminAttestations.html', icon: '🎓', label: 'Attestations', only: ['admin'] },
    { href: 'AdminExport.html', icon: '📥', label: 'Exports Excel', only: ['admin'] },
    { href: 'Compta.html', icon: '💳', label: 'Comptabilité', only: ['admin', 'comptable'] },
    { href: 'AdminComptes.html', icon: '👥', label: 'Comptes', only: ['admin'] },
    { href: 'AdminAccueil.html', icon: '🖼️', label: "Gérer l'accueil", only: ['admin'] },
    { href: 'AdminQR.html', icon: '⚙️', label: 'Administration', only: ['admin'] }
  ];
  var LV = { admin: 'Administrateur', superviseur: 'Superviseur', superviseur_act: "Superviseur d'activité", zone: 'Zone sanitaire', departement: 'Département', commune: 'Commune', hopital: 'Hôpital', comptable: 'Comptable', national: 'National', responsable: 'Responsable' };
  /* Responsable (droits cochés par l'administrateur) : une rubrique n'apparaît que si le droit correspondant est accordé. */
  function hasMod(dr, m) { return !!(dr && dr.mods && dr.mods.indexOf(m) > -1); }
  var RESP = {
    'index.html': function () { return false; },
    'FactureSuperviseur.html': function (dr) { return hasMod(dr, 'suivi'); },
    'Accueil.html': function () { return true; },
    'AdminDashboard.html': function (dr) { return !!(dr && dr.mods && dr.mods.some(function (m) { return m.indexOf('dash_') === 0; })); },
    'AdminSuivi.html': function (dr) { return hasMod(dr, 'suivi'); },
    'Compta.html': function (dr) { return hasMod(dr, 'compta_view'); },
    'AdminAccueil.html': function (dr) { return hasMod(dr, 'accueil'); }
  };
  var page = (location.pathname.split('/').pop() || 'index.html');
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function css() {
    if (document.getElementById('sideNavCss')) return;
    var s = document.createElement('style'); s.id = 'sideNavCss';
    s.textContent =
      '#sideNav{position:fixed;top:0;left:0;bottom:0;width:236px;background:#0f4c81;color:#fff;z-index:9000;display:flex;flex-direction:column;box-shadow:2px 0 10px rgba(0,0,0,.18);font-family:inherit;overflow-y:auto;transition:transform .2s}' +
      '#sideNav .sn-h{padding:18px 16px 12px;font-weight:700;font-size:1.02rem;border-bottom:1px solid rgba(255,255,255,.18)}' +
      '#sideNav .sn-h small{display:block;font-weight:400;font-size:.78rem;opacity:.85;margin-top:4px}' +
      '#sideNav nav{flex:1;padding:10px 8px;display:flex;flex-direction:column;gap:2px}' +
      '#sideNav nav a{display:flex;align-items:center;gap:10px;padding:11px 12px;border-radius:10px;color:#fff;text-decoration:none;font-size:.93rem;line-height:1.2}' +
      '#sideNav nav a:hover{background:rgba(255,255,255,.14)}' +
      '#sideNav nav a.on{background:#fff;color:#0f4c81;font-weight:700}' +
      '#sideNav .sn-out{margin:10px;padding:11px;border:1px solid rgba(255,255,255,.45);background:transparent;color:#fff;border-radius:10px;cursor:pointer;font-size:.9rem}' +
      '#sideNav .sn-out:hover{background:rgba(255,255,255,.14)}' +
      '#sideBtn{display:none;position:fixed;top:8px;left:8px;z-index:9001;background:#0f4c81;color:#fff;border:0;border-radius:10px;width:42px;height:42px;font-size:1.3rem;cursor:pointer;box-shadow:0 1px 6px rgba(0,0,0,.3)}' +
      '#sideOv{display:none;position:fixed;inset:0;background:rgba(0,0,0,.4);z-index:8999}' +
      'body.hasSide{padding-left:236px}' +
      'body.hasSide header nav,body.hasSide header>a{display:none!important}' +
      '@media (max-width:900px){body.hasSide{padding-left:0}#sideNav{transform:translateX(-105%)}body.sideOpen #sideNav{transform:none}body.sideOpen #sideOv{display:block}#sideBtn{display:block}body.sideOpen #sideBtn{left:246px}body.hasSide header{padding-left:58px}}' +
      '#sideNav .sn-h{position:relative;padding-right:44px}' +
      '#sideNav .sn-fold{position:absolute;top:12px;right:8px;width:30px;height:30px;border:1px solid rgba(255,255,255,.45);background:transparent;color:#fff;border-radius:8px;cursor:pointer;font-size:1rem;line-height:1;padding:0}' +
      '#sideNav .sn-fold:hover{background:rgba(255,255,255,.18)}' +
      'body.hasSide{transition:padding-left .2s}' +
      '@media (min-width:901px){body.hasSide.sideHide{padding-left:0}body.hasSide.sideHide #sideNav{transform:translateX(-105%);box-shadow:none}body.hasSide.sideHide #sideBtn{display:block}body.hasSide.sideHide header{padding-left:58px}}' +
      '@media (max-width:900px){#sideNav .sn-fold{display:none}}' +
      '@media print{#sideNav,#sideBtn,#sideOv{display:none!important}body.hasSide{padding-left:0!important}}';
    document.head.appendChild(s);
  }
  function allowed(it, lv, dr) { if (lv === 'responsable') return !!RESP[it.href] && RESP[it.href](dr); return (!it.only || it.only.indexOf(lv) > -1) && (!it.not || it.not.indexOf(lv) < 0); }
  function removeSide() {
    ['sideNav', 'sideBtn', 'sideOv'].forEach(function (i) { var e = document.getElementById(i); if (e) e.parentNode.removeChild(e); });
    document.body.classList.remove('hasSide', 'sideOpen');
  }
  function mount(inner) {
    var box = document.createElement('div');
    box.innerHTML = inner;
    while (box.firstChild) document.body.appendChild(box.firstChild);
    document.body.classList.add('hasSide');
    var close = function () { document.body.classList.remove('sideOpen'); };
    /* v109 : sur ordinateur, la bande latérale se replie (bouton « ‹ ») et se déplie (bouton ☰) ; le choix est mémorisé */
    var wide = function () { return window.innerWidth > 900; };
    var fold = function (hide) { document.body.classList.toggle('sideHide', hide); try { localStorage.setItem('sideCollapsed', hide ? '1' : '0'); } catch (e) {} };
    try { if (localStorage.getItem('sideCollapsed') === '1') document.body.classList.add('sideHide'); } catch (e) {}
    var fb = document.getElementById('sideFold'); if (fb) fb.onclick = function () { fold(true); };
    document.getElementById('sideBtn').onclick = function () { if (wide()) fold(!document.body.classList.contains('sideHide')); else document.body.classList.toggle('sideOpen'); };
    document.getElementById('sideOv').onclick = close;
  }
  /* Menu d'avant connexion : « Connexion » pour tout le monde (les enquêteurs qui scannent leur QR n'en ont pas besoin) */
  function buildPublic() {
    if (document.getElementById('sideNav')) return;
    css();
    mount('<aside id="sideNav"><div class="sn-h">Satisfaction<small>Plateforme de suivi</small><button class="sn-fold" id="sideFold" title="Replier le menu" aria-label="Replier le menu">‹</button></div><nav>' +
      '<a href="Accueil.html"' + (page === 'Accueil.html' ? ' class="on"' : '') + '><span>🏠</span><span>Accueil</span></a>' +
      '<a href="Connexion.html"' + (page === 'Connexion.html' ? ' class="on"' : '') + '><span>🔐</span><span>Connexion</span></a>' +
      '</nav></aside><button id="sideBtn" aria-label="Menu">☰</button><div id="sideOv"></div>');
  }
  /* Première page utile d'un compte (après connexion) */
  function home(level, droits) {
    var lv = String(level || '');
    for (var i = 0; i < ITEMS.length; i++) {
      var it = ITEMS[i];
      if (it.href === 'Accueil.html' || it.href === 'index.html') continue;
      if (allowed(it, lv, droits)) return it.href;
    }
    return 'index.html';
  }
  function build(level, label, droits, titre) {
    removeSide();
    css();
    var lv = String(level || '');
    var links = ITEMS.filter(function (it) { return allowed(it, lv, droits); }).map(function (it) {
      return '<a href="' + it.href + '"' + (it.href === page ? ' class="on"' : '') + '><span>' + it.icon + '</span><span>' + esc(it.label) + '</span></a>';
    }).join('');
    var who = esc(label || '') + (titre ? ' · ' + esc(titre) : (LV[lv] && LV[lv] !== label ? ' · ' + LV[lv] : ''));
    mount('<aside id="sideNav"><div class="sn-h">Satisfaction<small>👤 ' + who + '</small><button class="sn-fold" id="sideFold" title="Replier le menu" aria-label="Replier le menu">‹</button></div><nav>' + links + '</nav><button class="sn-out" id="snOut">🚪 Déconnexion</button></aside><button id="sideBtn" aria-label="Menu">☰</button><div id="sideOv"></div>');
    if (lv === 'admin') pollBadges();
    document.getElementById('snOut').onclick = function () {
      var lo = document.getElementById('logout') || document.getElementById('logoutBtn');
      if (lo) lo.click(); else { try { if (window.AdmSession) AdmSession.clear(); } catch (e) {} location.href = 'Connexion.html'; }
    };
  }
  /* v78 : badges d'alerte pour l'administrateur — enquêteurs à admettre (Attestations) et téléphones à autoriser (Suivi) */
  var badgeTimer = 0, baseTitle = document.title;
  function setBadge(href, n) {
    var a = document.querySelector('#sideNav nav a[href="' + href + '"]'); if (!a) return;
    var b = a.querySelector('.sn-b'); if (b) b.parentNode.removeChild(b);
    if (n > 0) { b = document.createElement('span'); b.className = 'sn-b'; b.textContent = n; b.title = n + ' en attente'; b.style.cssText = 'margin-left:auto;background:#e11d48;color:#fff;border-radius:999px;min-width:20px;padding:1px 7px;font-size:.75rem;font-weight:700;text-align:center'; a.appendChild(b); }
  }
  function pollBadges() {
    clearTimeout(badgeTimer);
    try {
      var s = JSON.parse(localStorage.getItem('adm_session') || 'null');
      if (!s || !s.token || typeof window.callApi !== 'function') return;
      window.callApi('pendingAlerts', { token: s.token }).then(function (r) {
        if (!r || !r.ok) return;
        setBadge('AdminAttestations.html', r.enq || 0); setBadge('AdminSuivi.html', r.tel || 0);
        var t = (r.enq || 0) + (r.tel || 0); document.title = (t ? '(' + t + ') ' : '') + baseTitle.replace(/^\(\d+\) /, '');
      }, function () {});
    } catch (e) {}
    badgeTimer = setTimeout(pollBadges, 60000);
  }
  function wrap() {
    if (typeof window.callApi !== 'function' || window.callApi.__side) return;
    var orig = window.callApi;
    var w = function (action) {
      var p = orig.apply(this, arguments);
      if (action === 'accountLogin' && p && typeof p.then === 'function') p.then(function (r) { if (r && r.ok && r.account) build(r.account.level, r.account.label || r.account.username, r.account.droits, r.account.titre); }, function () {});
      return p;
    };
    w.__side = true; window.callApi = w;
  }
  wrap();
  window.NavSide = { build: build, buildPublic: buildPublic, home: home, remove: removeSide };
  /* À l'ouverture de n'importe quelle page qui charge ce fichier : session valide -> onglets du compte ; sinon -> « Connexion ».
     Pas de menu pour un enquêteur qui a déjà scanné le QR de son activité. */
  function init() {
    try {
      var enq = localStorage.getItem('qr_token_zone') || localStorage.getItem('qr_token_hopital');
      var s = window.AdmSession ? AdmSession.restore() : null;
      if (s) return;                       // restore() a construit le menu du compte
      if (/Admin|Compta|Connexion/.test(page) || !enq) buildPublic();
    } catch (e) { try { buildPublic(); } catch (x) {} }
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
