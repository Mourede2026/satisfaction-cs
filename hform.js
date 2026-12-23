/* Moteur des formulaires hôpital : construit le questionnaire à partir de window.HFORM
   (schéma issu des fichiers XLSForm), gère conditions d'affichage, listes en cascade,
   envoi, file d'attente hors connexion et position GPS. */
(function () {
  var S = window.HFORM, STORE_LABELS = true; // true : le libellé du choix est enregistré ; false : son code
  var QUEUE_KEY = 'queue_' + S.key, DRAFT_KEY = 'draft_' + S.key, stash = {}, nMissing = 0, submitting = false, ans = {}, byName = {}, lastPos = null, t0 = new Date();
  var ENQ = (typeof getEnq === 'function') ? getEnq() : null; // enquêteur inscrit : le champ « Enqueteur » est renseigné automatiquement (prénom)
  S.fields.forEach(function (f) { byName[f.name] = f; });
  function $(id) { return document.getElementById(id); }
  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

  /* ---------- logique ---------- */
  function condTrue(c) {
    var v = ans[c.f], has = Array.isArray(v) ? v.indexOf(c.v) > -1 : v === c.v;
    return c.op === '=' ? has : !has;
  }
  function relOk(rel) { return !rel || rel.some(function (g) { return g.every(condTrue); }); }
  function visible(f) { var g = f.g != null ? S.groups[f.g] : null; return (!g || relOk(g.rel)) && relOk(f.rel); }
  function opts(f) {
    var l = S.lists[f.list] || [];
    if (!f.flt) return l;
    var p = ans[f.flt.field];
    return p ? l.filter(function (o) { return o[f.flt.col] === p; }) : [];
  }
  function labelOf(f, n) { var o = (S.lists[f.list] || []).filter(function (x) { return x.n === n; })[0]; return o ? o.l : n; }
  function empty(v) { return v === undefined || v === null || v === '' || (Array.isArray(v) && !v.length); }

  /* ---------- rendu ---------- */
  function ctl(f) {
    var n = f.name, v = ans[n], h = '';
    if (f.type === 'select_one' || f.type === 'select_multiple') {
      var o = opts(f), multi = f.type === 'select_multiple';
      if (!multi && (f.flt || o.length > 7)) {
        h = '<select data-n="' + n + '"><option value="">' + (f.flt && !ans[f.flt.field] ? '-- Choisir d\'abord la question précédente --' : '-- Choisir --') + '</option>' +
          o.map(function (x) { return '<option value="' + esc(x.n) + '"' + (v === x.n ? ' selected' : '') + '>' + esc(x.l) + '</option>'; }).join('') + '</select>';
      } else {
        h = '<div class="options' + (f.app === 'horizontal' ? ' row' : '') + '">' + o.map(function (x, i) {
          var on = multi ? (v || []).indexOf(x.n) > -1 : v === x.n;
          return '<label class="opt' + (on ? ' selected' : '') + '"><input type="' + (multi ? 'checkbox' : 'radio') + '" name="r_' + n + '" data-n="' + n + '" value="' + esc(x.n) + '"' + (on ? ' checked' : '') + '><span>' + esc(x.l) + '</span></label>';
        }).join('') + '</div>';
      }
    } else if (f.type === 'text') {
      h = f.app === 'multiline' ? '<textarea data-n="' + n + '">' + esc(v) + '</textarea>' : '<input type="text" data-n="' + n + '" value="' + esc(v) + '">';
    } else if (f.type === 'integer') {
      var c = f.con || {};
      h = '<input type="number" inputmode="numeric" data-n="' + n + '" value="' + esc(v) + '"' + (c.min != null ? ' min="' + c.min + '"' : '') + (c.max != null ? ' max="' + c.max + '"' : '') + '>';
      if (c.min != null && c.max != null) h += '<div class="hint">Entre ' + c.min + ' et ' + c.max + '</div>';
      else if (c.max != null) h += '<div class="hint">Maximum : ' + c.max + '</div>';
    } else if (f.type === 'geopoint') {
      h = '<button type="button" class="secondary" data-gps="' + n + '">📍 Enregistrer la position GPS</button><div class="hint" id="gps_' + n + '">' + (v ? '✅ Position enregistrée (précision ' + Math.round(+v.split(' ')[3]) + ' m)' : 'Aucune position enregistrée') + '</div>';
    }
    return h;
  }
  /* v81 : les repères ${champ} d'un libellé sont remplacés par la réponse déjà choisie (ex. « service de ${A1a} » → « service de Maternité »). */
  function lab(f) {
    var t = String(f.label || ''); if (t.indexOf('${') < 0) return t;
    function val(name) {
      var g = byName[name], v = ans[name]; if (!g || v == null || v === '' || (Array.isArray(v) && !v.length)) return '';
      return Array.isArray(v) ? v.map(function (x) { return labelOf(g, x); }).join(', ') : (g.type === 'select_one' ? labelOf(g, v) : String(v));
    }
    t = t.replace(/\bservice de \$\{([^}]+)\}/g, function (m, n) { var v = val(n); if (!v) return 'service consulté'; return 'service ' + ( /^[AEIOUYÉÈÊÂÎÔ]/i.test(v) ? "d'" + v : 'de ' + v); });
    return t.replace(/\$\{([^}]+)\}/g, function (m, n) { return val(n) || 'ce service'; });
  }
  function renderCtl(f) { var c = $('c_' + f.name); if (c && f.type !== 'note') c.innerHTML = ctl(f); }
  function field(f) {
    var star = f.req ? '<span class="req"> *</span>' : '';
    if (ENQ && f.name === 'Enqueteur') { ans[f.name] = ENQ.prenom; return '<div class="field" id="q_Enqueteur"><label class="qlabel">Enquêteur</label><div id="c_Enqueteur" style="padding:10px 12px;background:#eef3f8;border-radius:10px">👤 <b>' + esc(ENQ.prenom) + '</b> <small style="color:#6b7280">· N° ' + esc(ENQ.numero) + '</small></div><div class="ferr" id="e_Enqueteur"></div></div>'; }
    if (f.type === 'geopoint') return '';   // GPS : jamais affiché ni demandé, relevé en arrière-plan (voir gpsQuiet)
    if (f.type === 'note') return '<div class="field note" id="q_' + f.name + '"><p>' + esc(f.label) + '</p></div>';
    return '<div class="field" id="q_' + f.name + '"><label class="qlabel"><span class="lt">' + esc(lab(f)) + '</span>' + star + '</label>' +
      (f.hint && f.type !== 'geopoint' ? '<div class="hint" style="margin:-4px 0 6px">' + esc(f.hint) + '</div>' : '') +
      (f.hint && f.type === 'geopoint' ? '<div class="hint" style="margin:-4px 0 6px">' + esc(f.hint) + '</div>' : '') +
      '<div id="c_' + f.name + '">' + ctl(f) + '</div><div class="ferr" id="e_' + f.name + '"></div></div>';
  }
  function render() {
    var used = {}, html = '';
    S.fields.forEach(function (f) { if (f.g != null) used[f.g] = 1; });
    S.groups.forEach(function (g, i) { if (!used[i] && g.title) html += '<div class="group intro" id="g_' + i + '"><p>' + esc(g.title) + '</p></div>'; });
    var cur = -2, open = false;
    S.fields.forEach(function (f) {
      var g = f.g == null ? -1 : f.g;
      if (g !== cur) {
        if (open) html += '</div>';
        html += '<div class="group" id="g_' + (g < 0 ? 'x' + S.fields.indexOf(f) : g) + '"><h2>' + esc(g < 0 ? '📍 Identification' : S.groups[g].title) + '</h2>';
        cur = g; open = true;
      }
      html += field(f);
    });
    if (open) html += '</div>';
    $('fieldsRoot').innerHTML = html;
    recompute();
  }
  function cascade(n) { S.fields.forEach(function (g) { if (g.flt && g.flt.field === n) { delete ans[g.name]; renderCtl(g); cascade(g.name); } }); }
  function recompute() {
    for (var i = 0; i < 8; i++) {
      var changed = false;
      S.fields.forEach(function (f) {
        var vis = visible(f), w = $('q_' + f.name);
        if (w) w.classList.toggle('hidden', !vis);
        if (w && String(f.label || '').indexOf('${') > -1) { var lt = w.querySelector('.lt'); if (lt) lt.textContent = lab(f); }
        if (!vis && ans[f.name] !== undefined) { stash[f.name] = ans[f.name]; delete ans[f.name]; renderCtl(f); cascade(f.name); changed = true; }
        else if (vis && ans[f.name] === undefined && stash[f.name] !== undefined) {   // la question réapparaît : on lui rend sa réponse (un appui par erreur sur une réponse « parent » n'efface plus tout)
          var sv = stash[f.name]; delete stash[f.name];
          var okv = (f.type === 'select_one' || f.type === 'select_multiple') ? [].concat(sv).every(function (x) { return opts(f).some(function (o) { return o.n === x; }); }) : true;
          if (okv && !empty(sv)) { ans[f.name] = sv; renderCtl(f); changed = true; }
        }
      });
      if (!changed) break;
    }
    S.groups.forEach(function (g, k) { var e = $('g_' + k); if (e) e.classList.toggle('hidden', !relOk(g.rel)); });
  }

  /* ---------- événements ---------- */
  var root = $('fieldsRoot');
  root.addEventListener('change', function (e) {
    var t = e.target, n = t.getAttribute('data-n'); if (!n) return; var f = byName[n];
    if (t.type === 'radio') ans[n] = t.value;
    else if (t.type === 'checkbox') {
      var set = (ans[n] || []).slice(), i = set.indexOf(t.value);
      if (t.checked && i < 0) set.push(t.value); if (!t.checked && i > -1) set.splice(i, 1);
      var order = opts(f).map(function (o) { return o.n; });
      set.sort(function (a, b) { return order.indexOf(a) - order.indexOf(b); });
      if (set.length) ans[n] = set; else delete ans[n];
    } else if (t.tagName === 'SELECT') { if (t.value) ans[n] = t.value; else delete ans[n]; }
    else return;
    if (t.type === 'radio' || t.type === 'checkbox') renderCtl(f);
    clearErr(n); cascade(n); recompute(); saveDraft();
  });
  root.addEventListener('input', function (e) {
    var t = e.target, n = t.getAttribute('data-n'); if (!n || (t.tagName !== 'INPUT' && t.tagName !== 'TEXTAREA') || t.type === 'radio' || t.type === 'checkbox') return;
    var f = byName[n]; if (t.value === '') delete ans[n]; else ans[n] = t.value;
    if (f.type === 'integer') t.style.borderColor = badInt(f) ? '#c0392b' : '#dfe4ea';
    clearErr(n); recompute(); saveDraft();
  });
  root.addEventListener('click', function (e) {
    var b = e.target.closest('[data-gps]'); if (!b) return;
    var n = b.getAttribute('data-gps'), info = $('gps_' + n);
    if (!navigator.geolocation) { info.textContent = '⚠️ GPS non disponible sur cet appareil.'; return; }
    info.textContent = 'Recherche de la position…'; b.disabled = true;
    navigator.geolocation.getCurrentPosition(function (p) {
      b.disabled = false; lastPos = p;
      ans[n] = p.coords.latitude + ' ' + p.coords.longitude + ' ' + (p.coords.altitude || 0) + ' ' + (p.coords.accuracy || 0);
      info.textContent = '✅ Position enregistrée (précision ' + Math.round(p.coords.accuracy || 0) + ' m)';
    }, function () { b.disabled = false; info.textContent = '⚠️ Position impossible. Activez la localisation et réessayez.'; }, { enableHighAccuracy: true, timeout: 20000, maximumAge: 0 });
  });

  /* Position GPS relevée en arrière-plan : aucune question, aucun champ obligatoire, aucun blocage si elle est refusée ou indisponible. */
  var gpsBusy = false;
  function gpsQuiet() {
    if (gpsBusy || !navigator.geolocation) return; gpsBusy = true;
    try {
      navigator.geolocation.getCurrentPosition(function (p) { lastPos = p; gpsBusy = false; }, function () { gpsBusy = false; }, { enableHighAccuracy: true, timeout: 10000, maximumAge: 120000 });
    } catch (x) { gpsBusy = false; }
  }

  /* ---------- validation et envoi ---------- */
  function badInt(f) {
    var v = ans[f.name]; if (empty(v)) return false; var n = Number(v), c = f.con || {};
    return isNaN(n) || (c.min != null && n < c.min) || (c.max != null && n > c.max);
  }
  /* Dès qu'une question surlignée reçoit une réponse, son surlignage rouge disparaît (il restait affiché et faisait croire qu'elle n'était pas remplie). */
  function clearErr(n) { var w = $('q_' + n), er = $('e_' + n); if (w) w.style.outline = ''; if (er && !(byName[n].type === 'integer' && badInt(byName[n]))) er.textContent = ''; }
  /* Brouillon : le questionnaire en cours est gardé sur le téléphone (rechargement de la page, appli mise en veille puis rouverte, coupure de courant). */
  var draftT = 0;
  function saveDraft() { clearTimeout(draftT); draftT = setTimeout(function () { try { localStorage.setItem(DRAFT_KEY, JSON.stringify({ ans: ans, t0: t0.toISOString(), ts: Date.now() })); } catch (e) {} }, 400); }
  function dropDraft() { clearTimeout(draftT); try { localStorage.removeItem(DRAFT_KEY); } catch (e) {} }
  function validate() {
    var first = null, extra = []; nMissing = 0;
    S.fields.forEach(function (f) {
      var w = $('q_' + f.name), er = $('e_' + f.name); if (!w || f.type === 'note') return;
      w.style.outline = ''; if (er) er.textContent = '';
      if (w.classList.contains('hidden')) return;
      var msg = '';
      if (f.req && empty(ans[f.name])) msg = 'Réponse obligatoire.';
      else if (f.type === 'integer' && badInt(f)) msg = f.cmsg || 'Valeur hors limites.';
      if (msg) { nMissing++; w.style.outline = '2px solid #c0392b'; if (er) er.textContent = msg; if (!first) first = w; if (f.req && f.flt && empty(ans[f.name]) && empty(ans[f.flt.field])) extra.push(f.flt.field); }
    });
    // une liste dépend d'une question précédente restée vide (ex. zone sanitaire → formation sanitaire) : on surligne aussi cette question, qui est celle à renseigner d'abord
    extra.forEach(function (n) {
      var w = $('q_' + n), er = $('e_' + n); if (!w || w.classList.contains('hidden') || w.style.outline) return;
      w.style.outline = '2px solid #c0392b'; if (er) er.textContent = "À renseigner d'abord : la question suivante en dépend."; nMissing++;
      if (!first || (w.compareDocumentPosition(first) & Node.DOCUMENT_POSITION_FOLLOWING)) first = w;
    });
    return first;
  }
  function out(f, v) {
    if (f.type === 'select_one') return STORE_LABELS ? labelOf(f, v) : v;
    if (f.type === 'select_multiple') return STORE_LABELS ? v.map(function (x) { return labelOf(f, x); }).join(', ') : v.join(' ');
    if (f.type === 'integer') return Number(v);
    return v;
  }
  function payload() {
    var d = {};
    S.fields.forEach(function (f) { if (f.type !== 'note' && !empty(ans[f.name])) d[f.name] = out(f, ans[f.name]); });
    d.today = new Date().toISOString().slice(0, 10); d._t_start = t0.toISOString(); d._t_end = new Date().toISOString(); d._dev = (typeof getDeviceId === 'function') ? getDeviceId() : '';
    var g = S.fields.filter(function (f) { return f.type === 'geopoint' && ans[f.name]; })[0], p;
    if (g) { p = ans[g.name].split(' '); d['_start-geopoint_latitude'] = +p[0]; d['_start-geopoint_longitude'] = +p[1]; d['_start-geopoint_altitude'] = +p[2]; d['_start-geopoint_precision'] = +p[3]; }
    else if (lastPos) { d['_start-geopoint_latitude'] = lastPos.coords.latitude; d['_start-geopoint_longitude'] = lastPos.coords.longitude; d['_start-geopoint_altitude'] = lastPos.coords.altitude || ''; d['_start-geopoint_precision'] = lastPos.coords.accuracy || ''; }
    return d;
  }
  /* Enregistrer : la réponse est d'abord mise à l'abri sur le téléphone, puis envoyée en arrière-plan. Un seul appui suffit : l'enquêteur n'attend plus le serveur
     (parfois lent) et ne perd rien en cas d'échec ; l'envoi est repris automatiquement jusqu'à réussite. */
  window.onSubmit = function () {
    if (submitting) return;
    gpsQuiet();   // rafraîchit la position sans attendre ni bloquer l'envoi
    var em = $('errorMsg'); em.style.display = 'none';
    var bad = validate();
    if (bad) { em.textContent = '⚠️ ' + nMissing + ' question' + (nMissing > 1 ? 's' : '') + ' obligatoire' + (nMissing > 1 ? 's' : '') + ' sans réponse (en rouge). Répondez-y, puis appuyez de nouveau sur Enregistrer.'; em.style.display = 'block'; bad.scrollIntoView({ behavior: 'smooth', block: 'center' }); return; }
    submitting = true; setTimeout(function () { submitting = false; }, 700);
    var data = payload();
    queue(data);                         // 1) sauvegarde locale immédiate
    reset();                             // 2) formulaire vierge pour la personne suivante
    if (!navigator.onLine) { toast('✅ Réponse enregistrée sur ce téléphone (hors connexion) : envoi automatique dès le retour du réseau.'); return; }
    toast('✅ Réponse enregistrée sur ce téléphone, envoi en cours…');
    window.syncQueue(false);             // 3) envoi au serveur en arrière-plan
  };
  function getQ() { try { return JSON.parse(localStorage.getItem(QUEUE_KEY) || '[]'); } catch (e) { return []; } }
  function setQ(q) { localStorage.setItem(QUEUE_KEY, JSON.stringify(q)); }
  function queue(d) { if (!d._cid) d._cid = (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : Date.now() + '-' + Math.random().toString(16).slice(2); var q = getQ(); if (!q.some(function (x) { return x._cid === d._cid; })) q.push(d); setQ(q); badge(); }
  function badge() {
    var q = getQ(), el = $('qCount'), b = $('status-banner');
    if (q.length) { el.style.display = 'inline-block'; el.textContent = q.length; } else el.style.display = 'none';
    if (!navigator.onLine) { b.className = 'offline'; b.textContent = '⚠️ Hors connexion — les réponses seront sauvegardées localement.'; }
    else if (q.length && secFullMsg) { b.className = 'offline'; b.textContent = secFullMsg; }
    else if (q.length) { b.className = 'queued'; b.textContent = q.length + ' réponse(s) en attente de synchronisation.'; }
    else { b.className = ''; b.textContent = ''; }
  }
  var syncing = false;
  var secFullMsg = '';
  function errText(e, r) {
    e = String(e || '');
    if (e === 'QUOTA_ATTEINT') { secFullMsg = (r && r.cible === 'personnel') ? '⛔ Le nombre de personnel est atteint : ne collectez plus de personnel. Vous pouvez continuer les usagers et la communauté.' : '⛔ Nombre maximal atteint : plus aucune réponse n\'est acceptée. N\'en collectez plus et prévenez l\'administrateur.'; return secFullMsg; }
    if (e === 'SECTION_COMPLETE') { secFullMsg = '⛔ Section « ' + ((r && r.section) || '') + ' » : quota atteint, plus aucune réponse n\'est acceptée. Vos réponses restent sur ce téléphone : attendez votre nouvelle affectation par l\'administrateur.'; return secFullMsg; }
    if (/^APPAREIL_/.test(e)) return '📱 Téléphone non autorisé par l\'administrateur : réponses gardées sur ce téléphone.';
    if (e === 'ENQ_NON_ADMIS' || e === 'ENQ_NON_INSCRIT') return '👤 Inscription à valider par l\'administrateur : réponses gardées sur ce téléphone.';
    if (e === 'ACT_PAS_COMMENCEE') return '⏳ L\'activité n\'a pas encore commencé : réponses gardées sur ce téléphone.';
    return 'Le serveur est occupé : réponses gardées sur ce téléphone, nouvel essai automatique.';
  }
  window.syncQueue = function (manual) {
    if (syncing) return;
    if (!getQ().length) { if (manual) toast('Aucune réponse en attente.'); return; }
    if (!navigator.onLine) { if (manual) toast('Toujours hors connexion.'); return; }
    syncing = true; secFullMsg = '';
    var skipped = {}, sent = 0, lastErr = '';
    function stop(m) { syncing = false; badge(); if (m) toast(m); }
    (function next() {
      var item = getQ().filter(function (x) { return !skipped[x._cid]; })[0];
      if (!item) {
        var left = getQ().length;
        stop(left ? (sent ? '✅ ' + sent + ' envoyée(s) · ' + left + ' encore en attente. ' : '') + (lastErr || '') : (sent ? '✅ Réponse envoyée au serveur.' : (manual ? '✅ Synchronisation terminée.' : '')));
        return;
      }
      callApi(S.fn, item).then(function (r) {
        if (r && r.ok) { setQ(getQ().filter(function (x) { return x._cid !== item._cid; })); sent++; badge(); }
        else { skipped[item._cid] = 1; lastErr = errText(r && r.error, r); }   // une réponse en échec ne bloque plus celles qui suivent
        next();
      }).catch(function () { stop(manual || sent ? 'Connexion instable : réponses gardées sur ce téléphone, nouvel essai automatique.' : ''); });
    })();
  };
  setInterval(function () { if (navigator.onLine && getQ().length) window.syncQueue(false); }, 30000);
  function reset() { ans = {}; stash = {}; dropDraft(); t0 = new Date(); gpsQuiet(); render(); window.scrollTo({ top: 0, behavior: 'smooth' }); }
  function toast(m) { var t = $('toast'); t.textContent = m; t.style.display = 'block'; clearTimeout(toast.t); toast.t = setTimeout(function () { t.style.display = 'none'; }, 6000); }
  window.addEventListener('online', function () { badge(); window.syncQueue(false); });
  window.addEventListener('offline', badge);
  document.title = S.title; $('ftitle').textContent = S.emoji + ' ' + S.title;
  var restored = false;
  try { var dr = JSON.parse(localStorage.getItem(DRAFT_KEY) || 'null'); if (dr && dr.ans && Date.now() - dr.ts < 6 * 3600 * 1000 && Object.keys(dr.ans).length) { ans = dr.ans; if (dr.t0) t0 = new Date(dr.t0); restored = true; } } catch (e) {}
  render(); badge(); window.syncQueue(false);
  if (restored) toast('📝 Votre questionnaire en cours a été restauré.');
  gpsQuiet();
  document.addEventListener('visibilitychange', function () { if (!document.hidden) gpsQuiet(); });
})();
