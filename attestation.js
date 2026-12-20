/* Attestation de bonne fin d'exécution (enquêteur de terrain, superviseur de proximité, coordonnateur) — génération d'un PDF d'une page, non modifiable.
   Reproduit le canevas Word fourni (zone sanitaire / hôpital). Aucune donnée n'est envoyée : tout se fait dans le navigateur.
   Dépend de jsPDF (window.jspdf) pour l'assemblage du PDF. Les polices et images sont dans le dossier att/. */
(function (g) {
  var PW = 841.89, PH = 595.28;            // A4 paysage en points
  var DPI = 300, S = DPI / 72;              // résolution de rendu (300 dpi)
  var MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  var SIGNATAIRE = { nom: 'KABA M. M. Sandra M.', fonction: 'La Directrice' };
  var QUALITE_DEFAUT = 'Enquêteur (trice) de Terrain';
  /* Trois modèles de texte (même présentation) selon la fonction exercée ; la zone sanitaire ou l'hôpital vient de l'activité. */
  var FONCTIONS = {
    enqueteur: { label: 'Enquêteur', qualite: QUALITE_DEFAUT,
      corps: 'A ce titre, il/elle a réalisé les interviews auprès des usagers selon le questionnaire; collecté fidèlement les réponses et noté les observations; respecté les règles d’éthique et de confidentialité; remonté les difficultés rencontrées au superviseur; assuré la qualité de la saisie initiale via tablette ou smartphone. Il/elle a accompli ces tâches avec sérieux, rigueur et professionnalisme, conformément aux outils méthodologiques et numériques mis à disposition.' },
    superviseur: { label: 'Superviseur', qualite: 'Superviseur de proximité',
      corps: 'A ce titre, il/elle a encadré et accompagné les enquêteurs dans leur site d\'interview; contrôlé la qualité des données collectées (cohérence, exhaustivité); organisé la logistique quotidienne (planning, affectation des sites); servi de relais entre enquêteurs et coordination centrale; identifié et résolu rapidement les problèmes opérationnels. Il/elle a accompli ces tâches avec sérieux, rigueur et professionnalisme, conformément aux outils méthodologiques et numériques mis à disposition.' },
    coordonnateur: { label: 'Coordonnateur', qualite: 'Coordonateur des activités & Gestionnaire de données',
      corps: 'A ce titre, il/elle a proposé le protocole du projet; élaboré et digitalisé les différents outils de collecte de données (Kobotoolbox, Google Forms, Google Sheets, Apps Script, formulaires web); planifié et piloté l’ensemble du processus d’enquête; assuré la formation et le briefing des équipes; suivi l’avancement et ajusté les ressources au besoin; centralisé, nettoyé et validé les bases de données; produit des tableaux de bord, synthèses et rapports pour la direction; veillé à la confidentialité et à l’intégrité des informations recueillies. Il/elle a accompli ces tâches avec sérieux, rigueur et professionnalisme, conformément aux outils méthodologiques et numériques mis à disposition.' }
  };
  function fonctionOf(d) { return FONCTIONS[d && d.fonction] ? d.fonction : 'enqueteur'; }
  var assets = null;
  /* Cadre de l'enquête : le choix de l'administrateur (zone sanitaire, hôpital de zone, CHD, centre de santé ou autre structure) détermine la formulation, avec les bons articles et élisions. */
  var CADRES = {
    zone: { label: 'Zone sanitaire', pre: 'de la Zone Sanitaire ', lie: false, fic: 'Zone_Sanitaire' },
    hz: { label: 'Hôpital de zone', pre: 'de l’Hôpital de zone ', lie: true, fic: 'Hopital' },
    chd: { label: 'Centre hospitalier départemental (CHD)', pre: 'du Centre Hospitalier Départemental ', lie: true, fic: 'CHD' },
    cs: { label: 'Centre de santé', pre: 'du Centre de Santé ', lie: true, fic: 'Centre_de_Sante' },
    autre: { label: 'Autre structure', pre: '', lie: true, fic: 'Structure' }
  };
  function cadreOf(d) { var c = d && d.cadre; return CADRES[c] ? c : (d && d.level === 'hopital' ? 'hz' : 'zone'); }
  /** Type de structure pour « Autre » : doit commencer par « du », « de la », « de l’ », « des » ou « d’ ». */
  function autreValide(s) { return /^(du|des|de la|de l['’]|d['’])/i.test(String(s || '').trim()); }
  /** Liaison correcte avant le nom : Kandi -> « de Kandi », Allada -> « d’Allada », Borgou -> « du Borgou » (si saisi « Le Borgou »), « du Borgou » est conservé. */
  function liaison(nom) {
    var l = String(nom || '').trim(), m;
    if ((m = l.match(/^(du|des|de la|de l['’]|d['’])\s*(.*)$/i))) {
      var p = m[1].toLowerCase().replace(/'/g, '’'); return { prep: /['’]$/.test(p) ? p : p + ' ', nom: m[2] };
    }
    if ((m = l.match(/^(le|la|les|l['’])\s*(.*)$/i))) {
      var a = m[1].toLowerCase(); return { prep: a === 'le' ? 'du ' : a === 'la' ? 'de la ' : a === 'les' ? 'des ' : 'de l’', nom: m[2] };
    }
    return { prep: /^[aeiouyàâäéèêëîïôöùûü]/i.test(l) ? 'd’' : 'de ', nom: l };
  }
  /** {pre, lib} : texte normal puis nom en gras, ex. « de l’Hôpital de zone de » + « Kandi ». */
  function cadreParts(d) {
    var C = CADRES[cadreOf(d)], lib = String(d.libelle || '').trim();
    var pre = (cadreOf(d) === 'autre' ? String(d.cadreAutre || '') : C.pre).replace(/\s+/g, ' ').trim();
    if (!C.lie) return { pre: pre + ' ', lib: lib };
    var L = liaison(lib); return { pre: pre + ' ' + L.prep, lib: L.nom };
  }
  /** Phrase complète (aperçu côté administrateur). */
  function cadrePhrase(d) { var p = cadreParts(d); return 'Dans le cadre de l’enquête de satisfaction des usagers menée au sein ' + p.pre + p.lib; }

  function frDate(iso) {
    var m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? m[3] + ' ' + MOIS[+m[2] - 1] + ' ' + m[1] : '';
  }
  function loadImg(src) {
    return new Promise(function (res, rej) { var i = new Image(); i.onload = function () { res(i); }; i.onerror = function () { rej(new Error('Image introuvable : ' + src)); }; i.src = src; });
  }
  function loadFont(family, url, weight, style) {
    var f = new FontFace(family, 'url(' + url + ')', { weight: weight, style: style || 'normal' });
    return f.load().then(function (ff) { document.fonts.add(ff); return ff; });
  }
  function loadAssets() {
    if (assets) return assets;
    assets = Promise.all([
      loadImg('att/cadre.jpg'), loadImg('att/logo.png'), loadImg('att/tampon.png'),
      loadFont('AttNarrow', 'att/narrow.woff', '400'), loadFont('AttNarrow', 'att/narrow-bold.woff', '700'),
      loadFont('AttGeorgia', 'att/gelasio-bold.woff', '700'), loadFont('AttGeorgia', 'att/gelasio-bolditalic.woff', '700', 'italic')
    ]).then(function (r) { return { cadre: r[0], logo: r[1], tampon: r[2] }; }).catch(function (e) { assets = null; throw e; });
    return assets;
  }

  var NARROW = function (pt, bold) { return (bold ? '700 ' : '400 ') + pt + 'px AttNarrow, "Arial Narrow", "Liberation Sans Narrow", Arial, sans-serif'; };
  var GEORGE = function (pt, italic) { return '700 ' + (italic ? 'italic ' : '') + pt + 'px AttGeorgia, Georgia, serif'; };

  function runsWidth(cx, runs, pt) {
    var w = 0; runs.forEach(function (r) { cx.font = NARROW(pt, r.b); w += cx.measureText(r.t).width; }); return w;
  }
  function drawRuns(cx, runs, x, y, pt, extraSpace) {
    runs.forEach(function (r) {
      cx.font = NARROW(pt, r.b);
      if (!extraSpace) { cx.fillText(r.t, x, y); x += cx.measureText(r.t).width; return; }
      // justification : l'espace excédentaire est réparti sur les espaces
      r.t.split(/( )/).forEach(function (part) {
        if (part === ' ') { x += cx.measureText(' ').width + extraSpace; }
        else if (part) { cx.fillText(part, x, y); x += cx.measureText(part).width; }
      });
    });
  }
  /** Découpe des segments (texte + gras) en lignes, aux espaces, sans dépasser maxW. */
  function wrap(cx, runs, pt, maxW) {
    var toks = [];
    runs.forEach(function (r) { r.t.split(/( )/).forEach(function (p) { if (p !== '') toks.push({ t: p, b: r.b }); }); });
    var lines = [], cur = [], w = 0;
    toks.forEach(function (tk) {
      cx.font = NARROW(pt, tk.b); var tw = cx.measureText(tk.t).width;
      if (tk.t === ' ') { if (cur.length) { cur.push(tk); w += tw; } return; }
      if (w + tw > maxW && cur.length) {
        while (cur.length && cur[cur.length - 1].t === ' ') cur.pop();
        lines.push(cur); cur = []; w = 0;
      }
      cur.push(tk); w += tw;
    });
    while (cur.length && cur[cur.length - 1].t === ' ') cur.pop();
    if (cur.length) lines.push(cur);
    return lines.map(function (l) { // fusionne les jetons voisins de même style
      var out = []; l.forEach(function (t) { var p = out[out.length - 1]; if (p && p.b === t.b) p.t += t.t; else out.push({ t: t.t, b: t.b }); }); return out;
    });
  }

  /** Données : {nom, prenom, fonction:'enqueteur'|'superviseur'|'coordonnateur', level:'zone'|'hopital', cadre:'zone'|'hz'|'chd'|'cs'|'autre', cadreAutre, libelle, debut, fin, annee, lieu, dateSignature, qualite} */
  function render(d) {
    return loadAssets().then(function (A) {
      var cv = document.createElement('canvas'); cv.width = Math.round(PW * S); cv.height = Math.round(PH * S);
      var cx = cv.getContext('2d');
      cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height);
      cx.setTransform(S, 0, 0, S, 0, 0);
      cx.imageSmoothingQuality = 'high'; cx.textBaseline = 'alphabetic';
      // fond (cadre bleu) et logo
      cx.drawImage(A.cadre, 0, -15, 842.2, 610.5);
      cx.drawImage(A.logo, 244.5, 21, 353.1, 47.5);
      // titre
      cx.textAlign = 'center'; cx.fillStyle = '#1A1A2E'; cx.font = GEORGE(28); cx.fillText('ATTESTATION', PW / 2, 93.7);
      cx.fillStyle = '#1E4696'; cx.font = NARROW(12, true); cx.fillText("DE BONNE FIN D'EXÉCUTION", PW / 2, 118.8);
      // « La soussignée … »
      cx.textAlign = 'left'; cx.fillStyle = '#000';
      drawRuns(cx, [{ t: 'La soussignée Madame ', b: 0 }, { t: SIGNATAIRE.nom, b: 1 }, { t: ', ', b: 0 }, { t: "Directrice de l'Etablissement MOUREDE & ASSOCIES", b: 1 }, { t: ', atteste que le/la nommé(e) :', b: 0 }], 90.5, 144.3, 13);
      // nom complet (adapté si très long)
      var full = String(d.nom || '').toUpperCase() + ' ' + String(d.prenom || ''), sz = 22;
      cx.font = GEORGE(sz, true); while (cx.measureText(full).width > 640 && sz > 12) { sz -= 1; cx.font = GEORGE(sz, true); }
      cx.textAlign = 'center'; cx.fillStyle = '#142A5A'; cx.fillText(full, PW / 2, 179.8);
      cx.fillStyle = '#000'; cx.font = NARROW(13); cx.fillText('a effectivement participé en tant que', PW / 2, 206.8);
      var FN = FONCTIONS[fonctionOf(d)], q = FN.qualite, qs = 20; // intitulé imposé selon la fonction (enquêteur, superviseur, coordonnateur), non modifiable
      cx.font = GEORGE(qs, true); while (cx.measureText(q).width > 640 && qs > 12) { qs -= 1; cx.font = GEORGE(qs, true); }
      cx.fillStyle = '#142A5A'; cx.fillText(q, PW / 2, 240.6);
      // corps
      cx.textAlign = 'left'; cx.fillStyle = '#000';
      var X0 = 55.1, W = 732.3, GAP = 6.1, Y0 = 273.1, LIMIT = 411, y = Y0;
      var CP = cadreParts(d);
      var A1 = [{ t: 'Dans le cadre de l’enquête de satisfaction des usagers menée au sein ' + CP.pre, b: 0 }, { t: CP.lib, b: 1 },
        { t: " au titre de l'année ", b: 0 }, { t: String(d.annee || ''), b: 1 }, { t: ' du ', b: 0 }, { t: frDate(d.debut), b: 1 }, { t: ' au ', b: 0 }, { t: frDate(d.fin), b: 1 }, { t: '.', b: 0 }];
      var B1 = [{ t: FN.corps, b: 0 }];
      // 13 pt comme le canevas d'origine ; le corps est réduit par pas de 0,5 pt s'il est plus long (coordonnateur…) pour rester au-dessus de la signature
      var fs = 13, lay;
      for (;;) {
        var pitch = fs * 1.6;
        lay = [A1, B1].map(function (para) { return wrap(cx, para, fs, W); });
        var nl = lay[0].length + lay[1].length;
        if (Y0 + nl * pitch + 2 * GAP <= LIMIT || fs <= 10.5) break;
        fs -= 0.5;
      }
      lay.forEach(function (lines) {
        lines.forEach(function (ln, i) {
          var last = i === lines.length - 1, extra = 0;
          if (!last) { var sp = 0; ln.forEach(function (r) { sp += (r.t.match(/ /g) || []).length; }); extra = sp ? (W - runsWidth(cx, ln, fs)) / sp : 0; }
          drawRuns(cx, ln, X0, y, fs, extra);
          if (!last) y += pitch;
        });
        y += pitch + GAP;
      });
      cx.font = NARROW(13); cx.fillText('La présente attestation est délivrée pour servir et valoir ce que de droit.', X0, y);
      y += 14.3 + 0;                                  // « Fait à … » (aligné à droite)
      cx.textAlign = 'right'; cx.fillText('Fait à ' + String(d.lieu || '') + ', le ' + frDate(d.dateSignature), 752, y);
      // signature : titre, tampon + signature, nom
      cx.textAlign = 'center';
      cx.font = NARROW(13, true); cx.fillText(SIGNATAIRE.fonction, 448, 434.0);
      cx.drawImage(A.tampon, 314.4, 421.6, 148.3, 97.75);
      cx.fillText(SIGNATAIRE.nom, 450, 510.4);
      // pied de page
      cx.textAlign = 'left';
      drawRuns(cx, [{ t: 'RCCM :', b: 1 }, { t: ' RB/ODH/10-A-028   ', b: 0 }, { t: 'IFU :', b: 1 }, { t: ' 3 2010 0030 3210   ', b: 0 }, { t: 'Tél :', b: 1 }, { t: ' 00229 01 97 51 81 22 – 01 97 34 73 26', b: 0 }], 35.2, 550.0, 10);
      return cv;
    });
  }

  function jsPDFClass() { return g.jspdf && g.jspdf.jsPDF; }
  function randomPwd() { var a = new Uint8Array(16); (g.crypto || g.msCrypto).getRandomValues(a); return Array.prototype.map.call(a, function (b) { return ('0' + b.toString(16)).slice(-2); }).join(''); }

  /** Blob PDF d'une page. L'image est aplatie (le texte n'est plus modifiable) et le PDF est protégé contre la modification. */
  function toPdfBlob(d) {
    var J = jsPDFClass(); if (!J) return Promise.reject(new Error('Bibliothèque PDF non chargée (connexion Internet requise).'));
    return render(d).then(function (cv) {
      var doc = new J({ orientation: 'landscape', unit: 'pt', format: 'a4', compress: true, encryption: { userPermissions: ['print'], ownerPassword: randomPwd() } });
      doc.setProperties({ title: 'Attestation de bonne fin d\'exécution — ' + d.nom + ' ' + d.prenom, subject: 'Enquête de satisfaction', author: 'Ets MOUREDE & Associés', creator: 'Ets MOUREDE & Associés' });
      doc.addImage(cv.toDataURL('image/jpeg', 0.93), 'JPEG', 0, 0, PW, PH, undefined, 'FAST');
      cv.width = cv.height = 1;
      return doc.output('blob');
    });
  }
  function slug(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Za-z0-9]+/g, '_').replace(/^_|_$/g, ''); }
  function fileName(d) { var f = fonctionOf(d); return 'Attestation_' + (f === 'enqueteur' ? '' : FONCTIONS[f].label + '_') + CADRES[cadreOf(d)].fic + '_' + slug(String(d.nom || '').toUpperCase()) + '_' + slug(d.prenom) + '.pdf'; }

  g.Attestation = { render: render, toPdfBlob: toPdfBlob, fileName: fileName, frDate: frDate, loadAssets: loadAssets, QUALITE_DEFAUT: QUALITE_DEFAUT, FONCTIONS: FONCTIONS, MOIS: MOIS, CADRES: CADRES, cadreOf: cadreOf, cadreParts: cadreParts, cadrePhrase: cadrePhrase, autreValide: autreValide };
})(window);
