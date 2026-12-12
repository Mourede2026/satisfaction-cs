// Configuration + accès enquêteur par code (un code par niveau : zone sanitaire / hôpital)
/* Installation obligatoire de l'application (PWA) : tant que l'application n'est pas installée sur l'appareil, un écran bloque tout le reste.
   Si elle est déjà installée (ouverture depuis l'icône, ou installation déjà faite sur cet appareil), l'écran n'apparaît pas.
   Le lien ouvert (ex. code QR de l'activité) est mémorisé et rouvert automatiquement dans l'application installée. */
(function () {
  'use strict';
  var LS = { get: function (k) { try { return localStorage.getItem(k); } catch (e) { return null; } }, set: function (k, v) { try { localStorage.setItem(k, v); } catch (e) {} }, del: function (k) { try { localStorage.removeItem(k); } catch (e) {} } };
  function standalone() {
    try {
      return ['standalone', 'fullscreen', 'minimal-ui', 'window-controls-overlay'].some(function (m) { return window.matchMedia('(display-mode: ' + m + ')').matches; }) || navigator.standalone === true;
    } catch (e) { return navigator.standalone === true; }
  }
  var inApp = standalone();
  if (inApp) {
    LS.set('app_installed', '1');
    // reprise du lien ouvert avant l'installation (Android / ordinateur : le stockage est partagé avec le navigateur)
    try {
      var p = JSON.parse(LS.get('app_pending_link') || 'null');
      if (p) {
        LS.del('app_pending_link');
        var u = new URL(p.u, location.href);
        if (u.origin === location.origin && Date.now() - p.t < 864e5 && u.href !== location.href && /(^|\/)(Accueil\.html)?$/.test(location.pathname)) location.replace(u.href);
      }
    } catch (e) {}
    return;
  }
  if (LS.get('app_installed') === '1') return;            // déjà installée sur cet appareil : on continue

  // Ordinateur : l'installation n'est pas obligatoire (la plateforme s'ouvre dans le navigateur) ; on la propose seulement, sans bloquer
  var uaD = navigator.userAgent || '';
  var touchApple = /iPad|iPhone|iPod/.test(uaD) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  var mobileUA = (navigator.userAgentData && navigator.userAgentData.mobile === true) || /Android|Mobi|Tablet|Silk|Kindle|PlayBook|webOS|BlackBerry|IEMobile|Opera Mini/i.test(uaD);
  if (!touchApple && !mobileUA) {
    window.addEventListener('beforeinstallprompt', function (e) {
      e.preventDefault();
      var t = parseInt(LS.get('app_offer_hidden') || '0', 10);
      if (t && Date.now() - t < 6048e5) return;            // refusé récemment : on ne redemande pas avant 7 jours
      var show = function () {
        var b = document.createElement('div'), pad = document.body.style.paddingTop;
        b.setAttribute('role', 'button'); b.tabIndex = 0;
        b.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:2147483000;background:#0f4c81;color:#fff;padding:11px 44px 11px 16px;text-align:center;cursor:pointer;box-shadow:0 2px 10px rgba(0,0,0,.25);font:600 .92rem system-ui,-apple-system,Segoe UI,Roboto,sans-serif';
        b.innerHTML = '📲 Installez l\'application <u>Ets MOUREDE &amp; Associés</u> sur cet ordinateur — <u>cliquez ici pour installer</u><span id="ofN" role="button" aria-label="Fermer" style="position:absolute;right:14px;top:8px;font-size:1.15rem;cursor:pointer">✕</span>';
        document.body.appendChild(b);
        document.body.style.paddingTop = (parseInt(getComputedStyle(document.body).paddingTop, 10) || 0) + b.offsetHeight + 'px';
        var close = function () { b.remove(); document.body.style.paddingTop = pad; };
        var go = function () { close(); e.prompt(); e.userChoice.then(function (r) { if (r && r.outcome === 'accepted') LS.set('app_installed', '1'); }); };
        b.onclick = function (ev) { if (ev.target && ev.target.id === 'ofN') { LS.set('app_offer_hidden', String(Date.now())); close(); } else go(); };
        b.onkeydown = function (ev) { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); go(); } };
      };
      if (document.body) show(); else document.addEventListener('DOMContentLoaded', show);
    });
    return;
  }

  // Application non installée : on mémorise le lien demandé puis on bloque
  window.__INSTALL_BLOCKED = true;                         // les pages (ex. Acces.html) n'exécutent rien tant que l'application n'est pas installée
  LS.set('app_pending_link', JSON.stringify({ u: location.href, t: Date.now() }));
  var ua = navigator.userAgent || '';
  var isIOS = /iPad|iPhone|iPod/.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  var inAppBrowser = /FBAN|FBAV|Instagram|WhatsApp|Line\/|Snapchat|TikTok|MicroMessenger|; wv\)|GSA\//.test(ua);
  var safariIOS = isIOS && /Safari/.test(ua) && !/CriOS|FxiOS|EdgiOS|OPiOS|FBAN|FBAV|Instagram/.test(ua);
  var deferred = null, done = false;

  var css = document.createElement('style');
  css.textContent = '#instGate{position:fixed;inset:0;z-index:2147483647;background:#0f4c81;color:#fff;display:flex;align-items:center;justify-content:center;padding:20px;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;overflow:auto}' +
    '#instGate .c{max-width:420px;width:100%;background:#fff;color:#1f2937;border-radius:18px;padding:26px 22px;text-align:center;box-shadow:0 8px 30px rgba(0,0,0,.35)}' +
    '#instGate img{width:84px;height:84px;border-radius:18px;margin-bottom:10px}' +
    '#instGate h1{margin:0 0 8px;font-size:1.25rem;color:#0f4c81}#instGate p{margin:8px 0;font-size:.95rem;line-height:1.45}' +
    '#instGate button{width:100%;margin-top:14px;padding:14px;border:0;border-radius:12px;background:#0f4c81;color:#fff;font-weight:700;font-size:1.05rem;cursor:pointer;font-family:inherit}' +
    '#instGate button:disabled{opacity:.55}#instGate .st{background:#eef4fb;border-radius:12px;padding:10px 12px;text-align:left;font-size:.9rem;margin-top:10px}' +
    '#instGate .ok{color:#1a7f4b;font-weight:700}';
  document.head ? document.head.appendChild(css) : document.addEventListener('DOMContentLoaded', function () { document.head.appendChild(css); });

  var box;
  function mount() {
    if (box) return;
    box = document.createElement('div'); box.id = 'instGate'; box.setAttribute('role', 'dialog'); box.setAttribute('aria-modal', 'true');
    document.body.appendChild(box);
    document.documentElement.style.overflow = 'hidden';
    draw();
  }
  function draw() {
    if (!box) return;
    var h = '<div class="c"><img src="icon-192.png" alt=""><h1>Installez l\'application pour continuer</h1>';
    if (done) {
      h += '<p class="ok">✅ Application installée.</p><p>Fermez cette page et <b>ouvrez l\'application depuis son icône</b> (écran d\'accueil ou liste des applications). Votre lien sera repris automatiquement.</p>';
    } else if (inAppBrowser) {
      h += '<p>Ce navigateur intégré ne permet pas l\'installation. Ouvrez ce lien dans <b>' + (isIOS ? 'Safari' : 'Chrome') + '</b> (menu ⋮ ou « Partager » → « Ouvrir dans le navigateur »).</p><button id="igCopy">Copier le lien</button>';
    } else if (isIOS) {
      h += safariIOS ? '<p>Sur iPhone / iPad :</p><div class="st">1. Touchez le bouton <b>Partager</b> ⬆️ (en bas de l\'écran)<br>2. Choisissez <b>« Sur l\'écran d\'accueil »</b><br>3. Touchez <b>Ajouter</b>, puis ouvrez l\'application depuis son icône.</div>'
                         : '<p>Sur iPhone / iPad, ouvrez ce lien dans <b>Safari</b> pour installer l\'application.</p><button id="igCopy">Copier le lien</button>';
    } else if (deferred) {
      h += '<p>L\'application est nécessaire pour utiliser cette plateforme. L\'installation est rapide et gratuite.</p><button id="igInst">📲 Installer l\'application</button>';
    } else {
      h += '<p>L\'application est nécessaire pour utiliser cette plateforme.</p><div class="st">Ouvrez le menu du navigateur (<b>⋮</b> ou <b>⋯</b>) puis choisissez <b>« Installer l\'application »</b> (ou « Ajouter à l\'écran d\'accueil »).</div><p style="font-size:.8rem;color:#6b7280">Si l\'option n\'apparaît pas, utilisez Google Chrome ou Microsoft Edge.</p>';
    }
    h += '</div>';
    box.innerHTML = h;
    var b = document.getElementById('igInst');
    if (b) b.onclick = function () {
      b.disabled = true; var d = deferred; deferred = null;
      d.prompt(); d.userChoice.then(function (r) { if (r && r.outcome === 'accepted') { done = true; LS.set('app_installed', '1'); } draw(); }).catch(draw);
    };
    var c = document.getElementById('igCopy');
    if (c) c.onclick = function () { try { navigator.clipboard.writeText(location.href).then(function () { c.textContent = '✅ Lien copié'; }); } catch (e) { c.textContent = location.href; } };
  }
  window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); deferred = e; draw(); });
  window.addEventListener('appinstalled', function () { done = true; LS.set('app_installed', '1'); draw(); });
  if (document.body) mount(); else document.addEventListener('DOMContentLoaded', mount);
})();

const API_URL_DEFAULT = "https://script.google.com/macros/s/AKfycbxY-sGm3CvMKZd8tt5vMWdVJ8TUROwU9Wctk0swuHOZUccfKz3wgt_c9o0Gpk2YzY3o/exec";
// L'adresse du serveur peut être corrigée depuis la page Administration (stockée sur l'appareil)
// Nouveau déploiement : si l'adresse d'origine a changé, on abandonne l'ancienne adresse corrigée à la main sur l'appareil
(function () {
  try {
    if (localStorage.getItem("api_default_seen") !== API_URL_DEFAULT) {
      localStorage.removeItem("api_url");
      localStorage.setItem("api_default_seen", API_URL_DEFAULT);
    }
  } catch (e) {}
})();
function apiUrl() { return localStorage.getItem("api_url") || API_URL_DEFAULT; }
const API_URL = API_URL_DEFAULT;
const QR_KEYS = { zone: "qr_token_zone", hopital: "qr_token_hopital" };
const QR_KEY = QR_KEYS.zone; // compatibilité

// Migration de l'ancien code unique (avant la séparation zone / hôpital)
(function () {
  try {
    var t = localStorage.getItem("qr_token");
    if (t) {
      var lv = localStorage.getItem("qr_role") === "enqueteur_hopital" ? "hopital" : "zone";
      if (!localStorage.getItem(QR_KEYS[lv])) localStorage.setItem(QR_KEYS[lv], t);
      localStorage.removeItem("qr_token"); localStorage.removeItem("qr_role");
    }
  } catch (e) {}
})();

// Niveau de la page courante : les formulaires hôpital ont "Hopital" dans leur nom
function pageLevel() { return /Hopital/i.test(location.pathname) ? "hopital" : "zone"; }
function getQr(level) { return localStorage.getItem(QR_KEYS[level || pageLevel()]) || ""; }
function getQrLabel(level) { return localStorage.getItem(QR_KEYS[level || pageLevel()] + "_label") || ""; }
function setQr(level, token, label) {
  localStorage.setItem(QR_KEYS[level], token);
  localStorage.setItem(QR_KEYS[level] + "_label", label || "");
}
function clearQr(level) {
  localStorage.removeItem(QR_KEYS[level]); localStorage.removeItem(QR_KEYS[level] + "_label"); localStorage.removeItem(QR_KEYS[level] + "_act");
}
// Enquêteur inscrit (nom, prénom, numéro) : saisi une seule fois par activité, mémorisé avec le code de l'activité
function getEnq(level) {
  try {
    var e = JSON.parse(localStorage.getItem("enq_" + (level || pageLevel())) || "null");
    return e && e.id && e.code && e.code === getQr(level) ? e : null;
  } catch (x) { return null; }
}
function setEnq(level, e) {
  try {
    localStorage.setItem("enq_" + level, JSON.stringify(e));
    localStorage.setItem("enq_last", JSON.stringify({ nom: e.nom, prenom: e.prenom, numero: e.numero }));
  } catch (x) {}
}
function clearEnq(level) { try { localStorage.removeItem("enq_" + level); } catch (x) {} }
// Enquêteur déjà inscrit pour ce code d'activité (quel que soit le niveau) : sert à pré-remplir la page Facture
function getEnqByCode(code) {
  var f = null;
  ["zone", "hopital"].forEach(function (lv) { try { var e = JSON.parse(localStorage.getItem("enq_" + lv) || "null"); if (e && e.id && code && e.code === code) f = e; } catch (x) {} });
  return f;
}
function lastEnqIdent() { try { return JSON.parse(localStorage.getItem("enq_last") || "null") || {}; } catch (x) { return {}; } }
// Activité scannée (nom, cible, formulaires autorisés, dates) : mémorisée avec le code
function getActivity(level) { try { return JSON.parse(localStorage.getItem(QR_KEYS[level || pageLevel()] + "_act") || "null"); } catch (e) { return null; } }
function setActivity(level, a) { if (a) localStorage.setItem(QR_KEYS[level] + "_act", JSON.stringify(a)); else localStorage.removeItem(QR_KEYS[level] + "_act"); }
// Clé de formulaire (pour restreindre ce qu'une activité autorise)
function formKeyOf(file) { return /Cogecs/i.test(file) ? "cogecs" : /Communaute/i.test(file) ? "communaute" : /Usagers/i.test(file) ? "usagers" : ""; }
function activityAllows(a, key) { return !a || !a.forms || !a.forms.length || a.forms.indexOf(key) > -1; }

function callApi(action, data, password) {
  if (!apiUrl() || apiUrl().indexOf("COLLEZ_ICI") !== -1) {
    return Promise.reject(new Error("API_URL non configurée : modifiez config.js"));
  }
  // Enquêteur inscrit : son identifiant accompagne chaque réponse (le serveur y associe prénom et numéro) ; pas pour les formulaires du personnel
  if (/^submit/.test(action) && data && !data._enq) { var _e = getEnq(); if (_e) data._enq = _e.id; }   // v84 : y compris le personnel (le serveur ne le rattache que si c'est l'enquêteur qui l'a rempli)
  if (/^submit/.test(action) && data && !data._cid) data._cid = (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : Date.now() + '-' + Math.random().toString(16).slice(2);
  return fetch(apiUrl(), {
    method: "POST",
    headers: { "Content-Type": "text/plain;charset=utf-8" },
    body: JSON.stringify({ action: action, data: data, password: password, qr: getQr() })
  }).catch(function () {
    throw new Error("Serveur injoignable : vérifiez la connexion Internet et le déploiement Apps Script (accès « Tout le monde »).");
  }).then(function (r) {
    if (!r.ok) throw new Error("Réponse HTTP " + r.status + " du serveur.");
    return r.text();
  }).then(function (t) {
    var j;
    try { j = JSON.parse(t); } catch (e) {
      throw new Error("Réponse invalide : dans Apps Script, déployez en « Exécuter en tant que : Moi » et « Accès : Tout le monde », puis vérifiez API_URL dans config.js.");
    }
    if (j && j.error === "QR_INVALID" && window.qrExit) window.qrExit();
    if (j && j.ok === false && window.AdmSession && AdmSession.active && /session (invalide|expir)/i.test(String(j.error || ""))) AdmSession.expired();
    return j;
  });
}

// Les formulaires d'enquête (hors Personnel, en accès libre) exigent le code du niveau.
// Il est saisi une seule fois, revérifié toutes les 60 s et à chaque envoi :
// si l'administrateur le change ou le désactive, l'accès est coupé (les réponses en attente sont conservées).
(function () {
  if (!/Form(?!Personnel)[A-Za-z]*\.html$/.test(location.pathname)) return;
  var level = pageLevel(), here = location.pathname.split("/").pop();
  // Une activité qui n'autorise pas ce formulaire : retour à la liste des formulaires de l'activité
  var act0 = getActivity(level);
  if (act0 && !activityAllows(act0, formKeyOf(here))) { location.replace("index.html#" + level); return; }
  var to = function (extra) { return "Acces.html?level=" + level + "&next=" + encodeURIComponent(here) + (extra || ""); };
  window.qrExit = function () { clearQr(level); location.replace(to("&expired=1")); };
  if (!getQr(level)) { location.replace(to()); return; }
  // Première connexion dans une activité : l'enquêteur renseigne d'abord nom, prénom et numéro d'enquêteur
  // v71 : inscription (page Facture et attestation) puis admission par l'administrateur avant d'ouvrir un formulaire
  var _e0 = getEnq(level);
  if (getActivity(level) && !(_e0 && _e0.admis)) { location.replace("Facture.html"); return; }
  function verify() {
    if (!navigator.onLine) return;
    callApi("checkQr", { token: getQr(level), level: level }).then(function (r) {
      if (r && r.ok && !r.valid) window.qrExit();
    }).catch(function () {});
    var en = getEnq(level);   // admission retirée (ou enquêteur supprimé) : retour à la page Facture et attestation
    if (en && getActivity(level)) callApi("enqStatus", { code: getQr(level), id: en.id, dev: (typeof getDeviceId === "function" ? getDeviceId() : "") }).then(function (r) {
      if (r && r.ok && !(r.known && r.admis && (!r.appareil || r.appareil === "OK"))) { en.admis = false; setEnq(level, en); location.replace("Facture.html"); }
    }).catch(function () {});
  }
  verify();
  setInterval(verify, 60000);
})();

/* Avant le début de l'activité : on peut se connecter, s'inscrire et parcourir les formulaires, mais pas enregistrer de réponse.
   Non inscrit (retour arrière depuis l'inscription) : même chose, l'envoi demande d'abord l'inscription. */
function actNotStarted(a) {
  if (!a || !a.debut) return false;
  var d = new Date(), t = d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2);
  return t < a.debut;
}
function frDate(s) { var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ""); return m ? m[3] + "/" + m[2] + "/" + m[1] : (s || ""); }
document.addEventListener("click", function (e) {
  if (!/Form(?!Personnel)[A-Za-z]*\.html$/.test(location.pathname)) return;
  var b = e.target && e.target.closest ? e.target.closest("#submitBtn") : null; if (!b) return;
  var lv = pageLevel(), a = getActivity(lv), msg = "";
  if (actNotStarted(a)) msg = "⏳ L'activité commence le " + frDate(a.debut) + " : vous pouvez consulter le formulaire, mais l'enregistrement des réponses ne sera possible qu'à partir de cette date.";
  else if (a && !(getEnq(lv) && getEnq(lv).admis)) msg = "👤 Votre inscription doit d'abord être validée par l'administrateur (page Facture et attestation).";
  if (!msg) return;
  e.preventDefault(); e.stopImmediatePropagation();
  var g = document.getElementById("actGate");
  if (g) { g.textContent = msg; g.scrollIntoView({ block: "center" }); }
  else alert(msg);
}, true);

// Bandeau « Activité » en haut des formulaires d'enquête + restriction de la commune quand l'activité en désigne
document.addEventListener("DOMContentLoaded", function () {
  if (!/Form(?!Personnel)[A-Za-z]*\.html$/.test(location.pathname)) return;
  var a = getActivity(); if (!a) return;
  var d = document.createElement("div");
  d.style.cssText = "background:#e6f6ee;color:#1a7f4b;padding:8px 14px;font-size:.85rem;text-align:center";
  d.textContent = "📅 Activité : " + a.name + (a.cible ? " — " + a.cible : "");
  var en = getEnq();
  if (en) {
    d.appendChild(document.createTextNode(" · 👤 " + en.prenom + " (N° " + en.numero + ") "));
    var ch = document.createElement("a"); ch.href = "Enqueteur.html?change=1&level=" + pageLevel() + "&next=" + encodeURIComponent(location.pathname.split("/").pop());
    ch.textContent = "Ce n'est pas moi"; ch.style.cssText = "color:#0f4c81;margin-left:4px"; d.appendChild(ch);
  }
  var g = document.createElement("div"); g.id = "actGate";
  g.style.cssText = "background:#fff4e5;color:#8a4b00;padding:8px 14px;font-size:.85rem;text-align:center";
  if (actNotStarted(a)) g.textContent = "⏳ L'activité commence le " + frDate(a.debut) + " : vous pouvez consulter le formulaire, mais l'enregistrement des réponses ne sera possible qu'à partir de cette date.";
  else if (!en) { g.appendChild(document.createTextNode("👤 Vous n'êtes pas encore inscrit comme enquêteur. ")); var rg = document.createElement("a"); rg.href = "Enqueteur.html?level=" + pageLevel() + "&next=" + encodeURIComponent(location.pathname.split("/").pop()); rg.textContent = "S'inscrire"; rg.style.cssText = "color:#0f4c81;font-weight:600"; g.appendChild(rg); }
  else g = null;
  var anchor = document.getElementById("status-banner") || document.querySelector("main");
  if (g && anchor && anchor.parentNode) anchor.parentNode.insertBefore(g, anchor);
  if (anchor && anchor.parentNode) anchor.parentNode.insertBefore(d, anchor);
});
if ('serviceWorker' in navigator) { window.addEventListener('load', function () { navigator.serviceWorker.register('sw.js').catch(function () {}); }); }

// Lien direct « solo » (?solo=1) : le formulaire du personnel s'ouvre seul, sans lien de retour vers l'accueil
(function () {
  if (!/[?&]solo=1/.test(location.search) || !/FormPersonnel/.test(location.pathname)) return;
  document.addEventListener("DOMContentLoaded", function () {
    var a = document.querySelectorAll("a.back");
    for (var i = 0; i < a.length; i++) a[i].parentNode.removeChild(a[i]);
  });
})();


// Identifiant unique de ce téléphone (créé au premier usage, conservé sur l'appareil) : sert à contrôler le plafond quotidien par téléphone.
function getDeviceId() {
  try {
    var d = localStorage.getItem('device_id');
    if (!d) { d = 'D' + ((window.crypto && crypto.randomUUID) ? crypto.randomUUID().replace(/-/g, '').slice(0, 12) : (Date.now().toString(36) + Math.random().toString(36).slice(2, 8))).toUpperCase(); localStorage.setItem('device_id', d); }
    return d;
  } catch (e) { return ''; }
}

/* ===== Session d'administration partagée entre toutes les pages (v50) =====
 * Après une connexion, le jeton est gardé sur l'appareil : les autres pages et onglets d'administration s'ouvrent sans nouvelle saisie.
 * La session prend fin : par « Déconnexion » (dans n'importe quel onglet), après 7 jours sans ouvrir l'application, ou si le serveur la refuse (compte désactivé/supprimé, mot de passe changé). */
// v86 : pas de déconnexion automatique tant que l'application est utilisée. La session ne se ferme que par « Déconnexion »,
// par l'administrateur (compte désactivé/supprimé, mot de passe changé) ou après 7 jours sans ouvrir l'application.
var ADM_IDLE_MS = 7 * 24 * 60 * 60 * 1000;   // même durée que SESSION_IDLE_PURGE_MS dans Code.gs
var AdmSession = (function () {
  var K = 'adm_session', last = 0, o = { active: false };
  function read() { try { return JSON.parse(localStorage.getItem(K) || 'null'); } catch (e) { return null; } }
  function clear() { try { localStorage.removeItem(K); } catch (e) {} o.active = false; }
  function save(r) {
    if (!r || !r.token || !r.account) return;
    var n = Date.now();
    try { localStorage.setItem(K, JSON.stringify({ token: r.token, account: r.account, at: n, seen: n })); } catch (e) {}
    o.active = true;
  }
  /** Reprend la session enregistrée si elle est valide et si le niveau du compte convient à la page (levels vide = tous). */
  function restore(levels) {
    var s = read(), n = Date.now();
    if (!s || !s.token || !s.account) return null;
    if (n - (s.seen || 0) > ADM_IDLE_MS) { clear(); return null; }
    if (levels && levels.length && levels.indexOf(s.account.level) < 0) return null;
    o.active = true; s.seen = n;
    try { localStorage.setItem(K, JSON.stringify(s)); } catch (e) {}
    try { if (window.NavSide) NavSide.build(s.account.level, s.account.label || s.account.username, s.account.droits, s.account.titre); } catch (e) {}
    return { token: s.token, account: s.account };
  }
  function touch() {
    if (!o.active) return;
    var n = Date.now(); if (n - last < 30000) return; last = n;
    var s = read(); if (s) { s.seen = n; try { localStorage.setItem(K, JSON.stringify(s)); } catch (e) {} }
  }
  function expired() { clear(); location.reload(); }
  o.save = save; o.restore = restore; o.clear = clear; o.touch = touch; o.expired = expired;
  ['click', 'keydown', 'touchstart', 'scroll'].forEach(function (ev) { document.addEventListener(ev, touch, { passive: true, capture: true }); });
  // Déconnexion explicite (bouton de la page ou du panneau latéral) : ferme la session sur le serveur, puis efface la session locale
  function serverLogout(tok) {
    if (!tok) return;
    try { fetch(apiUrl(), { method: 'POST', keepalive: true, headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'logout', data: { token: tok } }) }).catch(function () {}); } catch (e) {}
  }
  document.addEventListener('click', function (e) { var t = e.target && e.target.closest ? e.target.closest('#logout,#logoutBtn,#snOut') : null; if (t) { var s = read(); serverLogout(s && s.token); clear(); } }, true);
  // Déconnexion faite dans un autre onglet : cet onglet se verrouille aussi
  window.addEventListener('storage', function (e) { if (e.key === K && !e.newValue && o.active) { o.active = false; location.reload(); } });
  return o;
})();


/* Points de référence des centres (facultatif) : nom du centre EXACTEMENT comme dans la feuille -> [latitude, longitude, rayon en km].
   Ex. : "CS Djidja": [7.3433, 2.0933, 3]. Un centre listé ici est dessiné sur la carte (cercle) et sert de référence pour repérer les questionnaires
   remplis hors zone ; sans entrée, la référence est le centre de gravité des positions enregistrées pour ce centre. */
const CENTRE_REF = {};


/* ===== Connexion par QR personnel (v59) =====
 * Le QR d'un compte ouvre « Page.html?k=CLE » : la clé est échangée contre une session (comme une connexion par mot de passe),
 * retirée de l'adresse, puis la page se recharge connectée. Une clé refusée affiche un message en haut de la page. */
(function () {
  var k = '';
  try { k = new URLSearchParams(location.search).get('k') || ''; } catch (e) {}
  if (!k || !/^[0-9a-fA-F]{64}$/.test(k)) return;
  function clean() { var u = new URL(location.href); u.searchParams.delete('k'); return u.pathname.split('/').pop() + (u.search || '') + (u.hash || ''); }
  callApi('accountQrLogin', { key: k }).then(function (r) {
    if (r && r.ok) { AdmSession.save(r); location.replace(clean()); return; }
    var msg = (r && r.error) || 'Code QR refusé.';
    try { history.replaceState(null, '', clean()); } catch (e) {}
    function show() {
      var d = document.createElement('div');
      d.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:9999;background:#fdecea;color:#b42318;padding:12px 16px;text-align:center;font:600 .92rem system-ui,sans-serif;border-bottom:1px solid #f3b9b3';
      d.textContent = '⚠️ ' + msg; document.body.appendChild(d);
    }
    if (document.readyState !== 'loading') show(); else document.addEventListener('DOMContentLoaded', show);
  }).catch(function () { /* hors connexion : la page s'affiche normalement */ });
})();
