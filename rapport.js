/* rapport.js — contenu automatique des rapports et présentations (v28)
 * Construit, à partir des données renvoyées par le serveur (action reportData) et des informations saisies par l'administrateur,
 * un « modèle » de rapport (titres, textes, tableaux, graphiques) puis le transforme en Word (.docx) et en PowerPoint (.pptx).
 * Zone sanitaire : format ZoBoZa 2026. Hôpital : canevas 2026 des hôpitaux de zone. */
(function (root) {
  'use strict';
  var BRAND = '0F4C81', GOOD = '2E9E5B', BAD = 'C0392B', GREY = '6B7280', LIGHT = 'E8F0F8', AMBER = 'D98E04';
  var CIBLE_LABEL = { usagers: 'Usagers des services de santé', personnels: 'Personnel soignant', cogecs: 'Membres des COGECS' };
  var CIBLE_COURT = { usagers: 'Usagers', personnels: 'Personnel soignant', cogecs: 'COGECS' };

  /* ---------- utilitaires ---------- */
  function isNum(v) { return typeof v === 'number' && isFinite(v); }
  function f1(v) { return isNum(v) ? (Math.round(v * 10) / 10).toFixed(1).replace('.', ',') : '—'; }
  function pc(v) { return isNum(v) ? f1(v) + ' %' : '—'; }
  function fN(v) { return String(v).replace(/\B(?=(\d{3})+(?!\d))/g, '\u00A0'); }
  function parseNum(s) { var d = String(s === null || s === undefined ? '' : s).replace(/[\s\u00A0\u202F]/g, '').replace(/[^0-9,.]/g, '').replace(',', '.'); var v = parseFloat(d); return isFinite(v) ? v : 0; }
  /** Densité (hab/km²) calculée à partir de la population et de la superficie saisies. */
  function density(P) { P = P || {}; var pop = parseNum(P.population), sup = parseNum(P.superficie); return { pop: pop, sup: sup, dens: pop > 0 && sup > 0 ? Math.round(pop / sup) : 0 }; }
  /** Phrase « chiffres clés » : superficie, population, densité calculée, population cible. */
  function chiffresCles(P) {
    P = P || {}; var d = density(P), t = [];
    if (P.superficie) t.push('une superficie de ' + P.superficie + (/km/i.test(P.superficie) ? '' : ' km²'));
    if (P.population) t.push('une population estimée à ' + P.population + ' habitants' + (d.dens ? ', soit une densité de ' + fN(d.dens) + ' habitants par km²' : ''));
    if (P.populationCible) t.push('une population cible de ' + P.populationCible + ' personnes');
    return t.length ? 'Elle présente ' + t.join(', ') + '.' : '';
  }
  function extraFigs(M, P, sec) { ((P && P.figures) || []).forEach(function (f) { if (f && f.src && f.section === sec) M.image(f.legende || 'Figure', f.src); }); }
  function b(v) { return '**' + v + '**'; }
  function mean(a) { var s = 0, n = 0; a.forEach(function (v) { if (isNum(v)) { s += v; n++; } }); return n ? s / n : null; }
  function roman(n) { var m = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']], r = ''; m.forEach(function (p) { while (n >= p[0]) { r += p[1]; n -= p[0]; } }); return r; }
  function qual(v) { if (!isNum(v)) return 'non évalué'; return v >= 85 ? 'très satisfaisant' : v >= 70 ? 'satisfaisant' : v >= 50 ? 'moyennement satisfaisant' : 'insatisfaisant'; }
  function delta(a, bb) { if (!isNum(a) || !isNum(bb)) return '—'; var d = Math.round((a - bb) * 10) / 10; return (d >= 0 ? '+' : '-') + f1(Math.abs(d)); }
  function cleanDom(n) { return String(n).replace(/^\d+\.\s*/, ''); }
  function cap(s) { s = String(s || ''); return s.charAt(0).toUpperCase() + s.slice(1); }
  function frDate(s) { return s ? String(s).split('-').reverse().join('/') : ''; }
  function plural(n, s, p) { return n + ' ' + (n > 1 ? (p || s + 's') : s); }
  function listFr(a) { a = a.filter(Boolean); if (a.length <= 1) return a.join(''); return a.slice(0, -1).join(', ') + ' et ' + a[a.length - 1]; }
  function sortDesc(arr, key) { return arr.slice().sort(function (x, y) { return (y[key] === null ? -1 : y[key]) - (x[key] === null ? -1 : x[key]); }); }
  function pctOf(n, t) { return t > 0 ? Math.round(n / t * 1000) / 10 : null; }
  function colorFor(v, m) { return isNum(m) ? (v >= m ? GOOD : BAD) : BRAND; }

  /* ---------- constructeur du modèle ---------- */
  function Model() { this.blocks = []; this.nt = 0; this.nf = 0; }
  Model.prototype.h = function (l, t, o) { this.blocks.push({ t: 'h' + l, text: t, noNum: o && o.noNum }); };
  Model.prototype.p = function (t) { if (t) this.blocks.push({ t: 'p', text: t }); };
  Model.prototype.bullets = function (a) { a = (a || []).filter(Boolean); if (a.length) this.blocks.push({ t: 'ul', items: a }); };
  Model.prototype.table = function (cap, head, rows, o) { o = o || {}; this.nt++; this.blocks.push({ t: 'table', no: this.nt, caption: cap, head: head, rows: rows, lastBold: !!o.lastBold, boldRows: o.boldRows || [], note: o.note || '', first: o.first || 'left' }); };
  Model.prototype.chart = function (cap, spec) { this.nf++; this.blocks.push({ t: 'chart', no: this.nf, caption: cap, spec: spec }); };
  Model.prototype.image = function (cap, src) { if (!src) return; this.nf++; this.blocks.push({ t: 'image', no: this.nf, caption: cap, src: src }); };
  Model.prototype.pb = function () { this.blocks.push({ t: 'pb' }); };
  Model.prototype.tables = function () { return this.blocks.filter(function (x) { return x.t === 'table'; }); };
  Model.prototype.figures = function () { return this.blocks.filter(function (x) { return x.t === 'chart' || x.t === 'image'; }); };

  /* ---------- phrases d'analyse ---------- */
  /** rows = [{name, score}] (formations sanitaires) ; renvoie la phrase « moyenne / mieux notée / moins bien notée ». */
  function domainSentence(scope, avg, rows, unit) {
    var ok = rows.filter(function (r) { return isNum(r.score); }), t = 'Dans ' + scope + ', ce domaine obtient une moyenne de ' + b(pc(avg)) + ' (' + b(qual(avg)) + ').';
    if (ok.length >= 2) {
      var s = sortDesc(ok, 'score'), hi = s[0], lo = s[s.length - 1];
      t += ' ' + cap(unit.best) + ' est ' + hi.name + ' (' + b(pc(hi.score)) + '), contre ' + lo.name + ' (' + b(pc(lo.score)) + ') pour ' + unit.worst + ', soit un écart de ' + f1(hi.score - lo.score) + ' points entre ' + unit.plural + '.';
    } else if (ok.length === 1) t += ' Un seul élément est évalué : ' + ok[0].name + ' (' + b(pc(ok[0].score)) + ').';
    return t;
  }
  var UNIT_FS = { best: 'la formation sanitaire la mieux notée', worst: 'la moins bien notée', plural: 'formations sanitaires' };
  var UNIT_COM = { best: 'la commune la mieux notée', worst: 'la moins bien notée', plural: 'communes' };
  /** Appréciation globale : domaines au-dessus / en dessous de la moyenne. */
  function globalAppraisal(scope, level, domains, scores, label) {
    var avg = mean(scores), up = [], down = [];
    domains.forEach(function (d, i) { if (!isNum(scores[i])) return; (scores[i] >= avg ? up : down).push({ n: cleanDom(d), s: scores[i] }); });
    var t = 'Sur les ' + domains.length + ' domaines évalués ' + scope + ', ' + up.length + ' ont obtenu un score supérieur ou égal à la moyenne ' + level + ', fixée à ' + b(pc(avg)) + (up.length ? ' : ' + up.map(function (x) { return '« ' + x.n + ' »'; }).join(', ') : '') + '.';
    if (down.length) t += '\n' + 'Les domaines en dessous de cette moyenne sont : ' + down.map(function (x) { return x.n + ' (' + b(pc(x.s)) + ')'; }).join(', ') + '.';
    return t;
  }

  /* ---------- recommandations types ---------- */
  var RECO = {
    'Accueil et orientation': "Améliorer l'accueil et l'orientation des usagers (signalétique, agent d'accueil, courtoisie) dans les formations sanitaires les moins bien notées.",
    'Information et communication': "Renforcer l'information et la communication avec les usagers (explications sur l'état de santé, le traitement et les coûts) dans les formations où ces items sont faibles.",
    'Qualité de l’examen et de l’écoute': "Consolider la qualité de l'examen clinique et de l'écoute des patients, en particulier dans les formations sanitaires les moins bien notées.",
    'Soins et continuité': "Renforcer la continuité des soins et le suivi des patients après la consultation.",
    'Respect, intimité et confidentialité': "Garantir le respect de l'intimité et de la confidentialité des patients dans toutes les salles de soins.",
    'Accessibilité financière et médicaments': "Renforcer la disponibilité et l'accessibilité financière des médicaments dans les formations sanitaires les moins bien notées sur cette dimension.",
    'Environnement et hygiène': "Améliorer l'hygiène et l'entretien des locaux (propreté, toilettes, points d'eau, salles d'attente).",
    'Équité, respect et compétence du personnel': "Renforcer l'équité, le respect et la compétence du personnel soignant (formation continue, supervision, prise en charge sans discrimination).",
    'Transparence et pratiques abusives': "Lutter contre les pratiques abusives et renforcer la transparence (affichage des tarifs, délivrance systématique de justificatifs, tolérance zéro pour les sollicitations indues).",
    'Rapidité et réactivité de la prise en charge': "Réduire les temps d'attente et améliorer la réactivité de la prise en charge, y compris aux heures creuses.",
    'Vaccination': "Améliorer l'organisation de la vaccination (temps d'attente, information des mères, disponibilité des vaccins).",
    'Ressources matérielles et infrastructures': "Doter les formations sanitaires des équipements, consommables et infrastructures nécessaires à des soins de qualité.",
    'Organisation du travail et charge professionnelle': "Rééquilibrer la répartition des tâches et alléger la charge de travail du personnel soignant.",
    'Valorisation, reconnaissance et perspectives professionnelles': "Mettre en place un plan de reconnaissance et de valorisation du personnel soignant (perspectives de carrière, motivation).",
    'Relations interpersonnelles et climat social': "Entretenir un climat social apaisé dans les équipes (gestion constructive des conflits, soutien entre collègues).",
    'Protocoles, directives et communication institutionnelle': "Rendre les protocoles et les directives du Bureau de Zone Sanitaire accessibles et mieux communiqués aux agents.",
    'Compétences techniques et fiabilité de l’équipe': "Renforcer les compétences techniques des équipes par des formations ciblées.",
    'Supervision, encadrement et formation': "Renforcer la supervision et l'encadrement technique du personnel, en particulier dans les formations sanitaires les moins bien notées.",
    'Information et charte des droits des patients': "Améliorer l'information des usagers sur leurs droits et devoirs (Charte, personne de confiance, refus de traitement).",
    'Pratiques éthiques et relation patient': "Veiller aux pratiques éthiques et à la qualité de la relation soignant-patient (consentement, confidentialité, dignité).",
    'Gouvernance et collaboration avec le COGECS': "Dynamiser la collaboration entre le personnel et le COGECS (réunions régulières, gestion des conflits, sensibilisation communautaire).",
    'Gouvernance et gestion du centre de santé': "Dynamiser la gouvernance et la transparence des COGECS, notamment sur la gestion des ressources et les rapports transmis à la coordination de zone.",
    'Collaboration interne avec le personnel soignant': "Renforcer la collaboration entre les COGECS et le personnel soignant.",
    'Relation avec la coordination de zone sanitaire': "Renforcer le dialogue entre les COGECS et la coordination de zone sanitaire.",
    'Capacités et moyens des membres du COGECS': "Former les membres des COGECS à leurs rôles et responsabilités et leur fournir des outils (manuels, guides, fiches)."
  };
  function recoFor(dom) { var k = cleanDom(dom); return RECO[k] || null; }


  /** Années antérieures saisies à la main (P.histoAnnees + P.histo) : ajoute data.manual (colonnes de comparaison) et, à défaut de période de référence, data.compare. */
  function hNum(v) { var t = String(v === null || v === undefined ? '' : v).replace(/[\s\u00A0\u202F%]/g, '').replace(',', '.'); if (t === '') return null; var x = parseFloat(t); return isFinite(x) && x >= 0 && x <= 100 ? x : null; }
  function hAvg(a) { a = a.filter(isNum); return a.length ? a.reduce(function (t, x) { return t + x; }, 0) / a.length : null; }
  function withHisto(data, P, level) {
    var yrs = ((P && P.histoAnnees) || []).map(String).sort(), H = (P && P.histo) || {};
    if (!data || !yrs.length) return data;
    var man = [];
    yrs.forEach(function (y) {
      var h = H[y] || {};
      if (level === 'hopital') {
        var ci = {}, vu = hNum(h.u), vp = hNum(h.p), vc = hNum(h.c);
        if (vu !== null) ci.usagers = { o: vu }; if (vp !== null) ci.personnel = { o: vp }; if (vc !== null) ci.communaute = { o: vc };
        var g = hNum(h.g); if (g === null) g = hAvg([vu, vp, vc]);
        if (g !== null) man.push({ label: y, combined: g, cibles: ci });
      } else {
        var z = {}, zu = hNum(h.u), zp = hNum(h.p), zc = hNum(h.c);
        if (zu !== null) z.usagers = { o: zu }; if (zp !== null) z.personnels = { o: zp }; if (zc !== null) z.cogecs = { o: zc };
        var zg = hNum(h.g); if (zg === null) zg = hAvg([zu, zp, zc]);
        var bc = {};
        Object.keys(h.com || {}).forEach(function (cn) {
          var r = h.com[cn] || {}, o = {}, a = hNum(r.u), b2 = hNum(r.p), c2 = hNum(r.c);
          if (a !== null) o.usagers = { o: a }; if (b2 !== null) o.personnels = { o: b2 }; if (c2 !== null) o.cogecs = { o: c2 };
          var cg = hAvg([a, b2, c2]); if (cg !== null) { o.combined = cg; bc[cn] = o; }
        });
        if (zg !== null) { z.combined = zg; man.push({ label: y, sum: { zone: z, byCommune: bc } }); }
      }
    });
    if (!man.length) return data;
    var d = {}; Object.keys(data).forEach(function (k) { d[k] = data[k]; });
    d.manual = man;
    var ok = level === 'hopital' ? (data.compare && isNum(data.compare.combined)) : (data.compare && data.compare.sum && data.compare.sum.zone && isNum(data.compare.sum.zone.combined));
    if (!ok) { var l = man[man.length - 1]; d.compare = level === 'hopital' ? { labels: [l.label], combined: l.combined, cibles: l.cibles, _fromManual: true } : { labels: [l.label], sum: l.sum, _fromManual: true }; }
    return d;
  }
  root.RapportBase = { BRAND: BRAND, GOOD: GOOD, BAD: BAD, GREY: GREY, LIGHT: LIGHT, AMBER: AMBER, CIBLE_LABEL: CIBLE_LABEL, CIBLE_COURT: CIBLE_COURT, isNum: isNum, fN: fN, parseNum: parseNum, density: density, chiffresCles: chiffresCles, extraFigs: extraFigs, f1: f1, pc: pc, b: b, mean: mean, roman: roman, qual: qual, delta: delta, cleanDom: cleanDom, cap: cap, frDate: frDate, plural: plural, listFr: listFr, sortDesc: sortDesc, pctOf: pctOf, colorFor: colorFor, Model: Model, domainSentence: domainSentence, globalAppraisal: globalAppraisal, UNIT_FS: UNIT_FS, UNIT_COM: UNIT_COM, RECO: RECO, recoFor: recoFor, withHisto: withHisto };
})(typeof window !== 'undefined' ? window : globalThis);
/* ===== Zone sanitaire : modèle de rapport (format ZoBoZa 2026) ===== */
(function (root) {
  'use strict';
  var B = root.RapportBase, f1 = B.f1, pc = B.pc, b = B.b, mean = B.mean, isNum = B.isNum, delta = B.delta;
  var CL = B.CIBLE_LABEL, CC = B.CIBLE_COURT, KEYS = ['usagers', 'personnels', 'cogecs'];
  var DE = { usagers: 'des usagers', personnels: 'du personnel soignant', cogecs: 'des membres des COGECS' };
  var DEL = { usagers: 'des usagers des services de santé', personnels: 'du personnel soignant', cogecs: 'des membres des COGECS' };
  var PAR = { usagers: 'par les usagers des services de santé', personnels: 'par le personnel soignant', cogecs: 'par les membres des COGECS' };

  function ctx(data, P) {
    var c = { data: data, P: P || {}, main: data.main, communes: data.communes || [], domains: data.domains };
    c.zone = (P && P.nomZone) || String(data.zone || '').replace(/^(zone sanitaire|zs)\s+/i, '') || 'la zone';
    c.ZONE = c.zone.toUpperCase();
    c.edition = (P && P.edition) || (data.end ? String(data.end).slice(0, 4) : String(new Date().getFullYear()));
    c.periode = (P && P.periodeTexte) || (data.periodLabels && data.periodLabels.length ? data.periodLabels.join(' + ') : c.edition);
    c.fs = Object.keys(c.main.byStructure || {}).sort(function (x, y) { return x.localeCompare(y, 'fr'); });
    c.fsOf = function (com) { return c.fs.filter(function (s) { return c.main.byStructure[s].commune === com; }); };
    c.n = c.main.n || {};
    c.total = (c.n.usagers || 0) + (c.n.personnels || 0) + (c.n.cogecs || 0);
    c.quota = Number((P && P.quotaUsagers) || 60) || 60;
    c.com = function (cn) { return /^[AEIOUYÉÈ]/i.test(cn) ? "d'" + cn : 'de ' + cn; };
    return c;
  }
  function fsRows(c, key, com, dom) {
    return c.fsOf(com).filter(function (s) { return c.main.byStructure[s][key]; }).map(function (s) { var g = c.main.byStructure[s][key]; return { name: s, n: g.n, score: g.d[dom] }; });
  }
  function crossTable(M, cap, communes, cats, getCounts, labelFirst) {
    var tot = {}, perCom = communes.map(function (c) { var o = getCounts(c) || {}; Object.keys(o).forEach(function (k) { tot[k] = (tot[k] || 0) + o[k]; }); return o; });
    var sums = perCom.map(function (o) { return cats.reduce(function (s, k) { return s + (o[k] || 0); }, 0); }), gt = sums.reduce(function (a, x) { return a + x; }, 0);
    var head = [labelFirst || '']; communes.forEach(function (c) { head.push(c, '%'); }); head.push('Total', '%');
    var rows = cats.map(function (k) {
      var r = [k]; communes.forEach(function (c, i) { var n = perCom[i][k] || 0; r.push(String(n), pc(B.pctOf(n, sums[i]))); });
      var t = cats.length ? (tot[k] || 0) : 0; r.push(String(t), pc(B.pctOf(t, gt))); return r;
    });
    var last = ['Total']; communes.forEach(function (c, i) { last.push(String(sums[i]), sums[i] ? '100,0 %' : '—'); }); last.push(String(gt), gt ? '100,0 %' : '—'); rows.push(last);
    M.table(cap, head, rows, { lastBold: true });
    return { tot: tot, gt: gt, perCom: perCom, sums: sums };
  }
  function topCat(tot, gt) { var k = Object.keys(tot).sort(function (a, z) { return tot[z] - tot[a]; })[0]; return k ? { k: k, p: B.pctOf(tot[k], gt) } : null; }

  /* ---------- texte fixe adapté du protocole ZoBoZa ---------- */
  function intro(M, c) {
    var P = c.P, comT = B.listFr(c.communes), fsT = P.nbFsPub ? ' dotées de ' + P.nbFsPub + ' formations sanitaires publiques' + (P.nbFsPriv ? ' et ' + P.nbFsPriv + ' privées' : '') : '';
    M.h(1, 'Introduction', { noNum: true });
    M.p("La satisfaction en milieu de soins est une composante essentielle de la qualité des services de santé. Elle reflète la réaction des usagers face aux évènements marquant leur contact avec les formations sanitaires, influencée par leurs attentes, leurs expériences et le contexte dans lequel les soins sont délivrés.");
    M.p("Depuis 2021, les zones sanitaires du Bénin ont l'obligation réglementaire de réaliser au moins une enquête annuelle de satisfaction des usagers. Cet indicateur, inscrit dans le cadre de performance, vise à objectiver la perception des soins par les bénéficiaires et à orienter les actions d'amélioration.");
    M.p("La zone sanitaire " + c.zone + (P.departement ? ", située dans le département " + (/^[AEIOUYÉ]/i.test(P.departement) ? "de l'" : "du ") + P.departement : '') + ", regroupe les communes de " + (comT || '—') + fsT + '. Ces structures de premier niveau constituent le socle de l’accès aux soins pour les populations.');
    M.p("La présente enquête de satisfaction (" + c.periode + ") s'inscrit dans une logique de gouvernance participative et de gestion fondée sur les preuves. Elle vise à recueillir la voix des usagers, du personnel et des membres des COGECS, à identifier les domaines à améliorer et à orienter les décisions vers des actions concrètes.");
    if (P.introExtra) M.p(P.introExtra);
    M.h(1, 'Justification');
    M.p("La satisfaction des usagers est reconnue comme un indicateur fondamental de la qualité des soins et de la performance des systèmes de santé. Elle reflète la capacité des structures sanitaires à répondre aux besoins réels des populations.");
    M.p("Dans la zone sanitaire " + c.zone + ", les formations sanitaires de premier niveau constituent le principal point d'accès aux soins. Ces structures sont confrontées à des défis persistants : insuffisance de ressources, affluence, exigences croissantes des usagers. Le personnel soignant évolue dans un environnement marqué par une charge de travail élevée et une reconnaissance parfois limitée, ce qui affecte sa motivation et la qualité des soins.");
    M.p("Dans ce contexte, l'enquête de satisfaction apparaît comme une démarche essentielle pour :");
    M.bullets(['recueillir la voix des usagers et du personnel ;', 'identifier les domaines critiques à améliorer ;', 'renforcer la redevabilité des structures sanitaires ;', "orienter les décisions locales vers des actions concrètes et ciblées."]);
    M.h(1, 'Cadre conceptuel');
    M.p("La satisfaction des usagers en milieu de soins est une notion complexe, influencée par plusieurs facteurs qui interagissent tout au long du parcours de prise en charge. Pour en faciliter l’analyse et la compréhension, il est nécessaire de disposer d’un cadre conceptuel structuré, permettant de situer les éléments clés du processus et d’en clarifier les relations. Ce cadre sert de base méthodologique pour l’élaboration des outils de mesure, l’interprétation des résultats et l’orientation des actions d’amélioration. Il offre une lecture cohérente du cheminement qui conduit à la satisfaction, en tenant compte des influences croisées entre les différents niveaux d’intervention.");
    M.h(2, 'Chaîne de production de la satisfaction', { noNum: false });
    if (root.CADRE_IMG && root.CADRE_IMG.zone) M.image('Chaîne de production de la satisfaction', root.CADRE_IMG.zone);
    M.h(2, 'Description du cadre conceptuel', { noNum: false });
    M.p("Ce cadre repose sur une logique systémique, où la satisfaction n’est pas considérée comme une donnée brute ou spontanée, mais comme un **résultat construit** à partir d’interactions entre plusieurs groupes de variables. Il s’agit d’un modèle relationnel, dynamique et interprétatif, qui permet de comprendre comment les perceptions se forment et comment elles peuvent être influencées.");
    M.bullets(["**Le patient et ses caractéristiques :** point d’entrée du système"]);
    M.p("Le patient constitue le point de départ du processus. Il entre dans le système de soins avec un ensemble de caractéristiques personnelles, sociales, culturelles et comportementales qui façonnent ses attentes et sa manière d’interagir avec le service. Ces caractéristiques ne sont pas neutres : elles influencent la lecture que le patient fera de chaque situation, la sensibilité à certains détails, et la tolérance aux contraintes ou aux écarts.");
    M.p("Mais cette influence n’est pas unidirectionnelle. Le patient **n’est pas un simple récepteur** : il interagit avec le service, pose des questions, exprime des besoins, réagit aux comportements du personnel. C’est pourquoi la relation entre le patient et le service de santé est représentée par une **flèche bidirectionnelle** : elle traduit une **interaction réciproque**, où chacun influence l’autre.");
    M.bullets(["**Le service de santé :** dispositif institutionnel et espace d’interaction"]);
    M.p("Le service de santé représente l’offre institutionnelle mise à disposition. Il est structuré autour d’un environnement physique, d’un plateau technique et d’un personnel soignant. Cette offre est conçue selon des normes, mais elle est **expérimentée** par le patient dans un contexte relationnel.");
    M.p("L’interaction entre le patient et le service est donc centrale : elle constitue le **lieu de production de l’expérience vécue**. Le service ne se contente pas de délivrer des soins ; il les met en scène, les explique, les adapte. De son côté, le patient ne se contente pas de recevoir : il interprète, juge, et parfois même influence la manière dont le service est rendu.");
    M.p("Cette interaction produit des **perceptions concrètes**, qui seront ensuite traduites en dimensions évaluatives.");
    M.bullets(["**Les dimensions de la satisfaction :** grille perceptive de l’expérience"]);
    M.p("Les dimensions de la satisfaction représentent les **éléments évalués** par le patient à partir de son expérience. Elles traduisent les points de contact entre le vécu du patient et l’organisation du service : accueil, information, confidentialité, efficacité, disponibilité, écoute, rapidité, sécurité, etc.");
    M.p("Ces dimensions ne sont pas toutes perçues de la même manière, et leur importance peut varier selon le profil du patient. Mais leur ensemble constitue une **grille d’analyse** qui permet de structurer le jugement. Elles sont le produit de l’interaction, mais aussi le support de l’évaluation.");
    M.bullets(["**La satisfaction globale :** résultat synthétique du processus"]);
    M.p("La satisfaction globale est une **synthèse perceptive**. Elle ne se réduit pas à une seule dimension, mais elle résulte de l’évaluation cumulée de plusieurs aspects du service. Elle peut être exprimée spontanément ou mesurée à travers des outils standardisés.");
    M.p("Elle est utile pour orienter les décisions institutionnelles, améliorer les pratiques, renforcer la confiance, et ajuster les dispositifs en fonction des attentes réelles des usagers.");
    M.h(1, 'Objectifs');
    M.h(2, 'Objectif général', { noNum: true });
    M.p("Évaluer le niveau de satisfaction des usagers, du personnel soignant et des membres des COGECS dans les formations sanitaires de la zone sanitaire " + c.zone + " (" + c.periode + ").");
    M.h(2, 'Objectifs spécifiques', { noNum: true });
    M.bullets(["Évaluer le niveau de satisfaction des usagers dans chacun des centres de santé de la zone sanitaire ;", "Identifier les domaines de soins jugés insatisfaisants par les usagers ;", "Recueillir les besoins exprimés par le personnel soignant en lien avec la qualité des soins et leur motivation professionnelle ;", "Apprécier le fonctionnement des Comités de Gestion des Centres de Santé (COGECS) et leur collaboration avec le personnel ;", "Comparer, lorsque cela est pertinent, les résultats obtenus à ceux des périodes ou éditions précédentes ;", "Proposer des recommandations concrètes pour améliorer la qualité des soins."]);
  }
  function cadre(M, c) {
    var P = c.P;
    M.h(1, "Cadre d'étude");
    if (P.cadreTexte) { var cl = String(P.cadreTexte).split(/\n+/); cl.forEach(function (x, ix) { if (ix === cl.length - 1 && cl.length > 1 && P.carte) M.image('Carte sanitaire de la zone sanitaire ' + c.ZONE, P.carte); M.p(x); }); if (cl.length === 1 && P.carte) M.image('Carte sanitaire de la zone sanitaire ' + c.ZONE, P.carte); if (!/densit/i.test(P.cadreTexte) && B.chiffresCles(P)) M.p(B.chiffresCles(P)); B.extraFigs(M, P, 'cadre'); return; }
    var t = 'La zone sanitaire ' + c.zone + ' regroupe les communes de ' + (B.listFr(c.communes) || '—') + '.';
    if (P.superficie) t += ' Elle couvre une superficie estimée à ' + P.superficie + '.';
    if (P.population) { var dn = B.density(P); t += ' Sa population est estimée à ' + P.population + ' habitants' + (dn.dens ? ', soit une densité de ' + B.fN(dn.dens) + ' habitants par km²' : '') + '.'; }
    if (P.nbFsPub) t += ' Les soins y sont assurés par un réseau de ' + P.nbFsPub + ' formations sanitaires publiques' + (P.nbFsPriv ? ' et ' + P.nbFsPriv + ' privées' : '') + '.';
    M.p(t);
    if (P.limites) M.p(P.limites);
    if (P.carte) { M.p('La figure ci-dessous présente la carte sanitaire de la zone et ses limites.'); M.image('Carte sanitaire de la zone sanitaire ' + c.ZONE, P.carte); }
    B.extraFigs(M, P, 'cadre');
    M.p("L'étude s'est déroulée dans " + (P.nbCentresZone ? 'l’ensemble des ' + P.nbCentresZone : 'les') + ' centres de santé couverts par la collecte, selon des critères de localisation, de fréquentation et de diversité fonctionnelle, ainsi que sur la base des décisions de couverture prises par l’équipe de coordination de la zone.');
  }
  function methodes(M, c) {
    var P = c.P, nCom = c.communes.length, perCom = c.communes.map(function (cn) { return c.fsOf(cn).length + ' pour ' + cn; });
    M.h(1, 'Méthodologie');
    M.h(2, "Type d'étude");
    M.p("Il s'agit d'une étude transversale descriptive, menée dans la zone sanitaire " + c.zone + ", sur " + b(c.fs.length + ' centres de santé') + " (" + B.listFr(perCom) + "), au moyen d'équipes déployées en parallèle par commune. Elle décrit le niveau de satisfaction des usagers communautaires, des membres COGECS et du personnel soignant vis-à-vis des services offerts dans les formations sanitaires.");
    M.h(2, 'Population cible');
    M.p("L'étude concerne trois groupes principaux :");
    M.bullets([b('Le personnel soignant') + ' exerçant dans les formations sanitaires de la zone.', b('Les usagers communautaires') + ', c’est-à-dire les personnes vivant dans les villages et quartiers environnants ayant consulté une formation sanitaire au cours des trois (03) derniers mois, ainsi que leurs accompagnateurs.', b('Les membres du COGECS') + ' : essentiellement le président, le secrétaire et le vérificateur des centres de santé.']);
    M.p("Les usagers présents dans les centres au moment de l'enquête n'ont pas été inclus.");
    if (P.populationCible) M.p('La population cible de l’enquête est estimée à ' + b(P.populationCible) + ' personnes.');
    M.h(2, 'Méthode de recrutement des participants');
    M.p(b('Usagers communautaires. ') + "Un quota de " + c.quota + " usagers par centre de santé a été retenu. Au total " + (c.n.usagers || 0) + " usagers ont été enquêtés dans " + c.fs.length + " centres de santé.");
    M.p(b('Personnel soignant. ') + "La participation s'est faite exclusivement sur une base volontaire, sans quota prédéfini, afin d'encourager une expression libre et spontanée. " + (c.n.personnels || 0) + " agents ont répondu.");
    M.p(b('Membres COGECS. ') + "Les trois membres clés (président, secrétaire, vérificateur) ont été sollicités dans chaque centre de santé ; seuls les membres effectivement disponibles ont été retenus. " + (c.n.cogecs || 0) + " membres ont répondu.");
    M.h(2, 'Outils et techniques de collecte de données');
    M.p("La collecte a été réalisée avec la plateforme numérique de collecte de l'étude (application web installable sur smartphone ou tablette, fonctionnant hors connexion avec synchronisation automatique). Les usagers et les membres des COGECS ont été interrogés en face-à-face par des enquêteurs formés ; le personnel soignant a rempli un formulaire numérique auto-administré, accessible par un lien ou un QR code, de façon volontaire et confidentielle. Chaque questionnaire porte un identifiant unique et l'enquêteur est identifié par son numéro, ce qui permet un suivi quotidien de la qualité des données.");
    M.h(2, "Variables de l'évaluation");
    M.p("Les variables de l'évaluation sont regroupées en domaines de satisfaction :");
    KEYS.forEach(function (k) { M.p(b(CL[k] + ' (' + c.domains[k].length + ' domaines)')); M.bullets(c.domains[k].map(B.cleanDom)); });
    M.p("Chaque domaine est décliné en plusieurs questions spécifiques formulées de manière à capter les perceptions, les expériences et les jugements des répondants. L'outil de collecte reprend le questionnaire validé, afin de préserver la comparabilité des résultats d'une période à l'autre.");
    M.h(2, 'Traitement et analyse des données');
    M.p("À la fin de la collecte (ou à chaque point d'étape pendant la collecte), les données sont vérifiées afin d'assurer leur complétude et leur cohérence : un questionnaire trop court, ou commencé trop tôt après le précédent, est rejeté. L'analyse descriptive utilise des mesures de fréquence ; les scores sont calculés automatiquement par la plateforme.");
    M.p("Chaque question associée à un domaine de satisfaction est ramenée à un score maximal de 1 point. Pour les questions à deux modalités, les réponses sont cotées 0 ou 1 ; pour trois modalités, 0 – 0,5 – 1 ; pour quatre modalités, 0 – 0,33 – 0,66 – 1 ; pour cinq modalités, 0 – 0,25 – 0,50 – 0,75 – 1. Le score d'un domaine est la moyenne des scores obtenus, et la satisfaction générale d'une cible est la moyenne de l'ensemble des domaines. Le score global combiné est la moyenne des scores des cibles.");
    M.p("Le niveau de satisfaction est apprécié selon l'échelle suivante : " + b('très satisfaisant') + ' (85 % et plus), ' + b('satisfaisant') + ' (70 à 84,9 %), ' + b('moyennement satisfaisant') + ' (50 à 69,9 %) et ' + b('insatisfaisant') + ' (moins de 50 %). L’analyse se fait à trois niveaux :');
    M.bullets([b('Au niveau des centres de santé,') + ' le score de chaque domaine est calculé pour l’ensemble des participants du centre ; les domaines inférieurs au niveau moyen du centre sont considérés comme non satisfaisants.', b('Au niveau communal,') + ' le score est la moyenne des scores des centres de santé de la commune, qui sert de seuil pour distinguer les centres performants des centres non performants.', b('Au niveau de la zone sanitaire,') + ' la moyenne des scores des communes est utilisée comme seuil de référence, afin d’identifier la commune la moins satisfaite.']);
    M.h(2, 'Considérations éthiques');
    M.bullets(["Respect strict des principes éthiques liés à la collecte de données en milieu sanitaire.", "Aucune information nominative recueillie ; réponses traitées de manière anonyme et confidentielle.", "Participation entièrement volontaire ; chaque enquêté est informé de l'objectif de l'étude et de son droit de refuser ou d'interrompre sa participation à tout moment, sans conséquence sur les soins reçus.", "Enquêteurs formés à l'éthique de l'enquête : respect de la vie privée, neutralité, non-influence des réponses.", "Aucune pression exercée sur les usagers et aucun avantage proposé en échange de leur participation.", "Données utilisées exclusivement à des fins d'analyse institutionnelle et d'amélioration de la qualité des soins ; diffusion des résultats de manière agrégée."]);
    B.extraFigs(M, P, 'methodes');
    M.h(2, 'Calendrier et organisation');
    M.p("La collecte s'est déroulée " + (c.data.start ? 'du ' + B.frDate(c.data.start) + ' au ' + B.frDate(c.data.end) : 'sur la période de l’enquête') + (P.calendrierExtra ? '. ' + P.calendrierExtra : '.') + " L'enquête s'est articulée autour des étapes suivantes :");
    M.bullets(['finalisation et validation du protocole ;', 'recrutement et formation des enquêteurs, avec pré-test du questionnaire ;', 'collecte des données sur le terrain avec des équipes déployées en parallèle par commune ;', 'supervision quotidienne de la qualité des données depuis le tableau de suivi ;', 'nettoyage, apurement et analyse des données ;', 'rédaction du rapport et restitution des résultats aux acteurs de la zone sanitaire.']);
  }

  /* ---------- résultats ---------- */
  function description(M, c) {
    var d = c.data.demo, P = c.P;
    M.h(1, 'Résultats de l’enquête ' + c.edition);
    M.h(2, 'Description de la population enquêtée');
    var rows = c.communes.map(function (cn) { var n = c.main.byCommune[cn]; var u = n.usagers ? n.usagers.n : 0, p = n.personnels ? n.personnels.n : 0, g = n.cogecs ? n.cogecs.n : 0, t = u + p + g; return [cn, String(u), pc(B.pctOf(u, t)), String(p), pc(B.pctOf(p, t)), String(g), pc(B.pctOf(g, t)), String(t)]; });
    var tu = c.n.usagers || 0, tp = c.n.personnels || 0, tg = c.n.cogecs || 0;
    rows.push([c.zone, String(tu), pc(B.pctOf(tu, c.total)), String(tp), pc(B.pctOf(tp, c.total)), String(tg), pc(B.pctOf(tg, c.total)), String(c.total)]);
    M.p('Au total, ' + b(c.total) + ' personnes ont été enquêtées dans la zone sanitaire : ' + b(tu) + ' usagers (' + b(pc(B.pctOf(tu, c.total))) + '), ' + b(tp) + ' agents du personnel soignant (' + b(pc(B.pctOf(tp, c.total))) + ') et ' + b(tg) + ' membres de COGECS (' + b(pc(B.pctOf(tg, c.total))) + ').');
    M.table('Répartition des personnes enquêtées par commune et par cible (usagers, personnel soignant, COGECS), zone sanitaire ' + c.ZONE + ', ' + c.edition, ['Commune', 'Usagers', '%', 'Personnel', '%', 'COGECS', '%', 'Total'], rows, { lastBold: true });
    M.chart('Répartition des enquêtés par cible et par commune, zone sanitaire ' + c.ZONE + ', ' + c.edition, { kind: 'cluster', labels: c.communes, series: [{ name: 'Usagers', values: c.communes.map(function (cn) { return (c.main.byCommune[cn].usagers || {}).n || 0; }) }, { name: 'Personnel', values: c.communes.map(function (cn) { return (c.main.byCommune[cn].personnels || {}).n || 0; }) }, { name: 'COGECS', values: c.communes.map(function (cn) { return (c.main.byCommune[cn].cogecs || {}).n || 0; }) }], unit: '', integer: true });
    // Usagers
    M.h(3, 'Caractéristiques sociodémographiques des usagers');
    var ageMoy = c.communes.map(function (cn) { return cn + ' ' + f1((d.usagers[cn] || {}).ageMoy) + ' ans'; });
    var allAges = mean(c.communes.map(function (cn) { return (d.usagers[cn] || {}).ageMoy; }));
    M.p("L'âge moyen était de " + b(f1(allAges) + ' ans') + ' (' + ageMoy.join(', ') + ').');
    var ageT = crossTable(M, "Répartition des usagers enquêtés selon la tranche d'âge, par commune, zone sanitaire " + c.ZONE + ', ' + c.edition, c.communes, ['Moins de 25 ans', 'Entre 25 et 50 ans', 'Plus de 50 ans'], function (cn) { return d.usagers[cn].age; }, "Tranche d'âge");
    var ta = topCat(ageT.tot, ageT.gt); if (ta) M.p('La catégorie « ' + ta.k + ' » est la plus représentée parmi les usagers enquêtés (' + b(pc(ta.p)) + ' sur l’ensemble de la zone).');
    crossTable(M, 'Répartition des usagers enquêtés selon le sexe, par commune, zone sanitaire ' + c.ZONE + ', ' + c.edition, c.communes, ['Féminin', 'Masculin'], function (cn) { return d.usagers[cn].sexe; }, 'Sexe');
    crossTable(M, "Répartition des usagers enquêtés selon le niveau d'instruction, par commune, zone sanitaire " + c.ZONE + ', ' + c.edition, c.communes, ['Non scolarisé', 'Alphabétisé', 'Primaire', 'Secondaire', 'Universitaire'], function (cn) { return d.usagers[cn].scolarite; }, "Niveau d'instruction");
    var pro = {}; c.communes.forEach(function (cn) { var o = d.usagers[cn].profession || {}; Object.keys(o).forEach(function (k) { pro[k] = (pro[k] || 0) + o[k]; }); });
    var proCats = Object.keys(pro).sort(function (x, y) { return pro[y] - pro[x]; });
    if (proCats.length) crossTable(M, 'Répartition des usagers enquêtés selon la profession, par commune, zone sanitaire ' + c.ZONE + ', ' + c.edition, c.communes, proCats, function (cn) { return d.usagers[cn].profession; }, 'Profession');
    // Personnel
    M.h(3, 'Caractéristiques sociodémographiques du personnel soignant');
    var ageP = mean(c.communes.map(function (cn) { return (d.personnels[cn] || {}).ageMoy; }));
    M.p("L'âge moyen du personnel soignant enquêté était de " + b(f1(ageP) + ' ans') + '.');
    crossTable(M, 'Répartition du personnel soignant enquêté selon le sexe, par commune, zone sanitaire ' + c.ZONE + ', ' + c.edition, c.communes, ['Féminin', 'Masculin'], function (cn) { return d.personnels[cn].sexe; }, 'Sexe');
    crossTable(M, "Répartition du personnel soignant enquêté selon le niveau d'instruction, par commune, zone sanitaire " + c.ZONE + ', ' + c.edition, c.communes, ['Non scolarisé', 'Alphabétisé', 'Primaire', 'Secondaire', 'Universitaire'], function (cn) { return d.personnels[cn].scolarite; }, "Niveau d'instruction");
  }
  /** Verbatims « ce que les gens n'ont pas aimé » (et propositions) d'une cible, pour une commune (cn) ou pour toute la zone (cn = null). */
  function verbSection(M, c, k, cn) {
    var V = (c.data && c.data.verbatims) || {}, L = Array.isArray(V) ? { usagers: V, cogecs: [], personnels: [] } : V, rows = (L[k] || []).filter(function (r) { return !cn || r.commune === cn; });
    if (k === 'personnels') { return; }
    if (!rows.length) return;
    var who = k === 'usagers' ? 'les usagers' : 'les membres des COGECS', where = cn ? 'dans la commune ' + c.com(cn) : 'dans la zone sanitaire';
    var RV = root.RapportVerb, ttl = 'Ce que ' + who + ' n’ont pas aimé', G = cn ? 'la formation sanitaire' : 'la commune';
    if (!RV) return;
    var neg = k === 'usagers' ? rows.map(function (r) { return r.texte; }) : rows.reduce(function (a2, r) { return a2.concat([r.frustre, r.defis]); }, []);
    var th = RV.analyse(neg, 'neg');
    if (th.length) { M.h(4, k === 'usagers' ? ttl : 'Frustrations et défis des membres des COGECS'); M.p('Les propos recueillis ' + where + ' (' + th.total + ' réponses exploitables) sont regroupés par thème, avec un verbatim représentatif et les services concernés.'); M.table(ttl + ' ' + where + ', ' + c.ZONE + ' en ' + c.edition, RV.HEAD, RV.rows(th), {}); }
    if (k === 'cogecs') { var sg = RV.analyse(rows.map(function (r) { return r.propose; }), 'sug'); if (sg.length) { M.h(4, 'Ce que proposent les membres des COGECS'); M.table('Propositions des membres des COGECS ' + where + ', ' + c.ZONE + ' en ' + c.edition, ['Thématique prioritaire', 'Effectif', 'Verbatim représentatif', 'Services concernés'], RV.rows(sg), {}); } }
  }
  function communeSection(M, c, cn, idx) {
    var n = '2.' + (idx + 1), cm = c.main.byCommune[cn], fs = c.fsOf(cn), sub = 0;
    M.h(2, 'Présentation des données de satisfaction dans la commune ' + c.com(cn));
    KEYS.forEach(function (k) {
      if (!cm[k] || !cm[k].n) return;
      M.h(3, CL[k]);
      M.p('Le tableau ci-après présente, domaine par domaine, le score de satisfaction obtenu par chaque formation sanitaire de la commune ' + c.com(cn) + ' auprès ' + DEL[k] + '. La moyenne de ces formations sanitaires constitue le niveau de satisfaction de la commune pour le domaine concerné.');
      c.domains[k].forEach(function (dom, i) {
        var rows = fsRows(c, k, cn, dom), avg = cm[k].d[dom];
        M.h(4, (i + 1) + '. ' + B.cleanDom(dom));
        M.p(B.domainSentence('la commune ' + c.com(cn), avg, rows, B.UNIT_FS));
        if ((c.P.commentaires || {})[k + '|' + cn + '|' + dom]) M.p(c.P.commentaires[k + '|' + cn + '|' + dom]);
        M.table('Score de satisfaction ' + DEL[k] + ' pour le domaine « ' + B.cleanDom(dom) + ' », par centre de santé, commune ' + c.com(cn) + ', ' + c.edition, ['Formation sanitaire', 'N', 'Score (%)'], rows.map(function (r) { return [r.name, String(r.n), f1(r.score)]; }).concat([['Moyenne commune ' + c.com(cn), '', f1(avg)]]), { lastBold: true });
      });
      var scores = c.domains[k].map(function (d) { return cm[k].d[d]; });
      M.h(3, 'Appréciation globale du niveau de satisfaction ' + DE[k] + ' dans la commune ' + c.com(cn));
      M.p(B.globalAppraisal('dans la commune ' + c.com(cn), 'communale', c.domains[k], scores));
      M.chart('Appréciation globale de la satisfaction ' + DEL[k] + ' par domaine, commune ' + c.com(cn) + ', ' + c.edition, { kind: 'bar', labels: c.domains[k].map(B.cleanDom), values: scores, mean: B.mean(scores), horizontal: true });
      verbSection(M, c, k, cn);
    });
    // global commune
    M.h(3, 'Niveau de satisfaction globale de la commune ' + c.com(cn));
    var rows = fs.map(function (s) { var g = c.main.byStructure[s]; return { name: s, u: g.usagers ? g.usagers.o : null, g: g.cogecs ? g.cogecs.o : null, p: g.personnels ? g.personnels.o : null, c: g.combined }; });
    M.p('Le score global de la commune ' + c.com(cn) + ' est de ' + b(pc(cm.combined)) + ' (' + b(B.qual(cm.combined)) + '), moyenne des scores des usagers (' + pc((cm.usagers || {}).o) + '), du personnel soignant (' + pc((cm.personnels || {}).o) + ') et des COGECS (' + pc((cm.cogecs || {}).o) + ').');
    M.table('Niveau de satisfaction globale, par centre de santé, commune ' + c.com(cn) + ', ' + c.edition, ['Formation sanitaire', 'Usagers', 'COGECS', 'Personnel', 'Score global (%)'], rows.map(function (r) { return [r.name, f1(r.u), f1(r.g), f1(r.p), f1(r.c)]; }).concat([['Commune ' + cn, f1((cm.usagers || {}).o), f1((cm.cogecs || {}).o), f1((cm.personnels || {}).o), f1(cm.combined)]]), { lastBold: true });
    var avgFs = B.mean(rows.map(function (r) { return r.c; }));
    M.chart('Niveau de satisfaction globale par centre de santé, commune ' + c.com(cn) + ', ' + c.edition, { kind: 'bar', labels: rows.map(function (r) { return r.name; }), values: rows.map(function (r) { return r.c; }), mean: avgFs, horizontal: true });
  }
  function zoneSection(M, c, no) {
    var zn = c.main.zone, cs = c.communes;
    M.h(2, 'Présentation des données de satisfaction dans la zone sanitaire');
    KEYS.forEach(function (k) {
      if (!zn[k] || !zn[k].n) return;
      M.h(3, CL[k]);
      M.p('Le tableau ci-après présente, domaine par domaine, les scores de satisfaction obtenus ' + PAR[k] + ' au niveau de la zone sanitaire. Le score de la zone est la moyenne des scores des communes.');
      var rows = c.domains[k].map(function (dom) { var line = [B.cleanDom(dom)]; cs.forEach(function (cn) { line.push(f1((c.main.byCommune[cn][k] || {}).d ? c.main.byCommune[cn][k].d[dom] : null)); }); line.push(f1(zn[k].d[dom])); return line; });
      rows.push(['Moyenne'].concat(cs.map(function (cn) { return f1((c.main.byCommune[cn][k] || {}).o); }), [f1(zn[k].o)]));
      M.table('Score de satisfaction ' + DEL[k] + ' par domaine et par commune, zone sanitaire ' + c.ZONE + ', ' + c.edition, ['Domaine'].concat(cs, ['Zone sanitaire']), rows, { lastBold: true });
      c.domains[k].forEach(function (dom, i) {
        var cr = cs.map(function (cn) { return { name: 'la commune ' + c.com(cn), score: (c.main.byCommune[cn][k] || { d: {} }).d[dom] }; });
        M.p(b((i + 1) + '. ' + B.cleanDom(dom)) + ' — ' + B.domainSentence('la zone sanitaire', zn[k].d[dom], cr, B.UNIT_COM));
      });
      var scores = c.domains[k].map(function (d) { return zn[k].d[d]; });
      M.h(3, 'Appréciation globale du niveau de satisfaction ' + DE[k] + ' dans la zone sanitaire');
      M.p(B.globalAppraisal('dans la zone sanitaire', 'de la zone', c.domains[k], scores));
      M.chart('Appréciation globale de la satisfaction ' + DEL[k] + ' par domaine, zone sanitaire ' + c.ZONE + ', ' + c.edition, { kind: 'bar', labels: c.domains[k].map(B.cleanDom), values: scores, mean: B.mean(scores), horizontal: true });
      verbSection(M, c, k, null);
    });
  }
  function synthese(M, c) {
    M.h(2, 'Synthèse comparative et classement des formations sanitaires');
    var cs = c.communes, zn = c.main.zone, sc = cs.map(function (cn) { return { name: cn, s: c.main.byCommune[cn].combined }; }), srt = B.sortDesc(sc.map(function (x) { return { name: x.name, score: x.s }; }), 'score');
    M.h(3, 'Score global de satisfaction par commune');
    if (srt.length > 1) M.p('Le score global combiné va de ' + b(pc(srt[srt.length - 1].score)) + ' à ' + srt[srt.length - 1].name + ' à ' + b(pc(srt[0].score)) + ' à ' + srt[0].name + ', soit un écart de ' + f1(srt[0].score - srt[srt.length - 1].score) + ' points.');
    M.table('Score global de satisfaction combiné, par commune, zone sanitaire ' + c.ZONE + ', ' + c.edition, ['Commune', 'Score global (%)'], sc.map(function (x) { return [x.name, f1(x.s)]; }), {});
    M.chart('Score global de satisfaction par commune, zone sanitaire ' + c.ZONE + ', ' + c.edition, { kind: 'bar', labels: cs, values: sc.map(function (x) { return x.s; }), mean: zn.combined });
    M.h(3, 'Score global de satisfaction par cible pour la zone sanitaire');
    var cib = KEYS.filter(function (k) { return zn[k]; }).map(function (k) { return { k: k, s: zn[k].o }; }), cs2 = B.sortDesc(cib.map(function (x) { return { name: CC[x.k], score: x.s }; }), 'score');
    var t = 'Le score combiné de satisfaction de la zone sanitaire s’établit à ' + b(pc(zn.combined)) + ' (' + b(B.qual(zn.combined)) + ').';
    if (cs2.length > 1) t += ' La cible la plus satisfaite est « ' + cs2[0].name + ' » (' + b(pc(cs2[0].score)) + ') et la moins satisfaite « ' + cs2[cs2.length - 1].name + ' » (' + b(pc(cs2[cs2.length - 1].score)) + ').';
    M.p(t);
    M.table('Score global de satisfaction combiné et par cible, zone sanitaire ' + c.ZONE + ', ' + c.edition, ['Cible', 'Score global ZS (%)'], cib.map(function (x) { return [CC[x.k], f1(x.s)]; }).concat([['Score combiné', f1(zn.combined)]]), { lastBold: true });
    M.chart('Satisfaction globale par cible, zone sanitaire ' + c.ZONE + ', ' + c.edition, { kind: 'bar', labels: cib.map(function (x) { return CC[x.k]; }).concat(['Score combiné']), values: cib.map(function (x) { return x.s; }).concat([zn.combined]), mean: zn.combined });
    M.h(3, 'Classement des formations sanitaires');
    var rk = c.fs.map(function (s) { var g = c.main.byStructure[s]; return { name: s, com: g.commune, u: g.usagers ? g.usagers.o : null, g: g.cogecs ? g.cogecs.o : null, p: g.personnels ? g.personnels.o : null, score: g.combined }; });
    rk = B.sortDesc(rk, 'score');
    if (rk.length > 2) M.p('La formation sanitaire la mieux classée est ' + rk[0].name + ' (' + rk[0].com + ', ' + b(pc(rk[0].score)) + ') ; la moins bien classée est ' + rk[rk.length - 1].name + ' (' + rk[rk.length - 1].com + ', ' + b(pc(rk[rk.length - 1].score)) + '). ' + rk.filter(function (r) { return isNum(r.score) && r.score < zn.combined; }).length + ' formations sanitaires sur ' + rk.length + ' sont en dessous de la moyenne de la zone (' + pc(zn.combined) + ').');
    M.table('Classement des formations sanitaires selon le score global de satisfaction, zone sanitaire ' + c.ZONE + ', ' + c.edition, ['Rang', 'Formation sanitaire', 'Commune', 'Usagers', 'COGECS', 'Personnel', 'Score global (%)'], rk.map(function (r, i) { return [String(i + 1), r.name, r.com, f1(r.u), f1(r.g), f1(r.p), f1(r.score)]; }), {});
  }
  /** Évolution : comparaison à une édition précédente (data.compare) et/ou entre périodes du rapport (data.byPeriod). */
  function evolution(M, c) {
    var d = c.data, cmp = d.compare, bp = d.byPeriod || [], cs = c.communes, zn = c.main.zone, man = d.manual || [];
    var cols = [];
    man.forEach(function (x) { cols.push({ label: x.label, sum: x.sum }); });
    if (cmp && !cmp._fromManual && cmp.sum && cmp.sum.zone && isNum(cmp.sum.zone.combined)) cols.push({ label: cmp.labels.join(' + '), sum: cmp.sum });
    var nPre = cols.length, cl = cols.map(function (x) { return x.label; });
    bp.forEach(function (p) { cols.push({ label: p.label, sum: p.sum }); });
    if (!cols.length) return;
    M.h(2, nPre ? 'Comparaison des niveaux de satisfaction' : 'Évolution du niveau de satisfaction entre les périodes');
    var heads = cols.map(function (x) { return x.label + ' (%)'; });
    M.p('Cette section compare les niveaux de satisfaction obtenus ' + (nPre ? 'à ceux de ' + cl.join(', ') : 'entre les périodes du rapport (' + bp.map(function (p) { return p.label; }).join(', ') + ')') + ', par commune et pour la zone sanitaire, puis par cible enquêtée.');
    M.h(3, 'Évolution par commune et pour la zone sanitaire');
    var rows = cs.map(function (cn) { var line = [cn]; cols.forEach(function (x) { var bc = x.sum.byCommune[cn]; line.push(f1(bc ? bc.combined : null)); }); line.push(f1(c.main.byCommune[cn].combined)); line.push(cols.length ? delta(c.main.byCommune[cn].combined, cols[0].sum.byCommune[cn] ? cols[0].sum.byCommune[cn].combined : null) : '—'); return line; });
    rows.push(['Zone sanitaire ' + c.zone].concat(cols.map(function (x) { return f1(x.sum.zone.combined); }), [f1(zn.combined), delta(zn.combined, cols[0].sum.zone.combined)]));
    var first = cols[0], dz = isNum(zn.combined) && isNum(first.sum.zone.combined) ? zn.combined - first.sum.zone.combined : null;
    if (isNum(dz)) M.p('À l’échelle de la zone sanitaire, le niveau de satisfaction passe de ' + b(pc(first.sum.zone.combined)) + ' (' + first.label + ') à ' + b(pc(zn.combined)) + ' (' + (bp.length ? 'ensemble de la période' : c.periode) + '), soit une ' + (dz >= 0 ? 'progression' : 'baisse') + ' de ' + b(f1(Math.abs(dz)) + ' points') + '.');
    M.table('Évolution du niveau de satisfaction globale par commune et pour la zone sanitaire ' + c.ZONE, ['Commune / Zone'].concat(heads, [(bp.length ? 'Ensemble' : c.edition) + ' (%)', 'Évolution (points)']), rows, { lastBold: true });
    M.chart('Évolution du niveau de satisfaction par commune et zone sanitaire', { kind: 'cluster', labels: cs.concat(['Zone']), series: cols.map(function (x) { return { name: x.label, values: cs.map(function (cn) { var bc = x.sum.byCommune[cn]; return bc ? bc.combined : null; }).concat([x.sum.zone.combined]) }; }).concat([{ name: bp.length ? 'Ensemble' : c.edition, values: cs.map(function (cn) { return c.main.byCommune[cn].combined; }).concat([zn.combined]) }]), unit: ' %', max: 100 });
    M.h(3, 'Évolution par cible enquêtée');
    var rows2 = KEYS.filter(function (k) { return zn[k]; }).map(function (k) { var line = [CC[k]]; cols.forEach(function (x) { line.push(f1(x.sum.zone[k] ? x.sum.zone[k].o : null)); }); line.push(f1(zn[k].o)); line.push(delta(zn[k].o, cols[0].sum.zone[k] ? cols[0].sum.zone[k].o : null)); return line; });
    M.table('Évolution du niveau de satisfaction globale par cible enquêtée, zone sanitaire ' + c.ZONE, ['Cible'].concat(heads, [(bp.length ? 'Ensemble' : c.edition) + ' (%)', 'Évolution (points)']), rows2, {});
    var best = KEYS.filter(function (k) { return zn[k] && cols[0].sum.zone[k]; }).map(function (k) { return { name: CC[k], score: zn[k].o - cols[0].sum.zone[k].o }; });
    if (best.length > 1) { best = B.sortDesc(best, 'score'); M.p('La plus forte évolution concerne « ' + best[0].name + ' » (' + (best[0].score >= 0 ? '+' : '') + f1(best[0].score) + ' points) ; la plus faible concerne « ' + best[best.length - 1].name + ' » (' + (best[best.length - 1].score >= 0 ? '+' : '') + f1(best[best.length - 1].score) + ' points).'); }
    M.chart('Évolution du niveau de satisfaction par cible enquêtée', { kind: 'cluster', labels: KEYS.filter(function (k) { return zn[k]; }).map(function (k) { return CC[k]; }), series: cols.map(function (x) { return { name: x.label, values: KEYS.filter(function (k) { return zn[k]; }).map(function (k) { return x.sum.zone[k] ? x.sum.zone[k].o : null; }) }; }).concat([{ name: bp.length ? 'Ensemble' : c.edition, values: KEYS.filter(function (k) { return zn[k]; }).map(function (k) { return zn[k].o; }) }]), unit: ' %', max: 100 });
    if (man.length) {
      M.h(3, 'Évolution par commune et par cible enquêtée');
      var rows3 = [], curLab = (bp.length ? 'Ensemble' : c.edition) + ' (%)';
      cs.forEach(function (cn) {
        KEYS.forEach(function (k) {
          var cur = (c.main.byCommune[cn][k] || {}).o, line = [cn, CC[k]], any = isNum(cur);
          cols.forEach(function (x) { var bcx = x.sum.byCommune && x.sum.byCommune[cn], v = bcx && bcx[k] ? bcx[k].o : null; if (isNum(v)) any = true; line.push(f1(v)); });
          var f0 = cols[0].sum.byCommune && cols[0].sum.byCommune[cn] && cols[0].sum.byCommune[cn][k] ? cols[0].sum.byCommune[cn][k].o : null;
          line.push(f1(cur)); line.push(delta(cur, f0));
          if (any) rows3.push(line);
        });
      });
      if (rows3.length) M.table('Évolution du niveau de satisfaction par commune et par cible enquêtée, zone sanitaire ' + c.ZONE, ['Commune', 'Cible'].concat(heads, [curLab, 'Évolution (points)']), rows3, {});
    }
  }
  function recoList(c) {
    if (c.P.recos && c.P.recos.length) return c.P.recos;
    var zn = c.main.zone, out = [], seen = {};
    KEYS.forEach(function (k) {
      if (!zn[k]) return;
      var low = c.domains[k].map(function (d) { return { d: d, s: zn[k].d[d] }; }).filter(function (x) { return isNum(x.s); }).sort(function (a, z) { return a.s - z.s; }).slice(0, 2);
      low.forEach(function (x) { var r = B.recoFor(x.d); if (r && !seen[r]) { seen[r] = 1; out.push(r); } });
    });
    out.push('Partager les résultats de ce rapport avec chaque formation sanitaire pour l’élaboration d’un plan d’amélioration local.');
    out.push('Reconduire cette évaluation régulièrement afin de suivre l’évolution de la satisfaction dans le temps, par commune et par formation sanitaire.');
    return out;
  }
  function conclusion(M, c) {
    var zn = c.main.zone, parts = KEYS.filter(function (k) { return zn[k]; }).map(function (k) { return ({ usagers: 'les usagers', personnels: 'le personnel soignant', cogecs: 'les membres des COGECS' })[k] + ' (' + b(pc(zn[k].o)) + ')'; });
    M.h(1, 'Conclusion', { noNum: true });
    if (c.P.conclusionTexte) { String(c.P.conclusionTexte).split(/\n+/).forEach(function (x) { M.p(x); }); }
    else {
      var rk = B.sortDesc(c.fs.map(function (s) { return { name: s, score: c.main.byStructure[s].combined }; }), 'score');
      M.p("L'évaluation conduite dans la zone sanitaire " + c.zone + " (" + c.periode + ") révèle un niveau de satisfaction global " + b(B.qual(zn.combined)) + ' (' + b(pc(zn.combined)) + '), avec les résultats suivants par cible : ' + B.listFr(parts) + '.');
      if (rk.length > 2) M.p("L'analyse par commune et par formation sanitaire met en évidence des disparités : les scores vont de " + pc(rk[rk.length - 1].score) + ' (' + rk[rk.length - 1].name + ') à ' + pc(rk[0].score) + ' (' + rk[0].name + '). Les efforts doivent porter prioritairement sur les domaines les moins bien notés et sur les formations sanitaires en dessous de la moyenne de la zone.');
    }
    B.extraFigs(M, c.P, 'resultats');
    M.h(1, 'Recommandations', { noNum: true });
    M.bullets(recoList(c));
    M.h(1, 'Annexes', { noNum: true });
    B.extraFigs(M, c.P, 'annexes');
    M.p('Domaines de satisfaction évalués :');
    KEYS.forEach(function (k) { M.p(b(CL[k])); M.bullets(c.domains[k].map(B.cleanDom)); });
  }


  var MOIS = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'];
  function moisAnnee(iso) { var d = iso ? new Date(iso) : new Date(); if (isNaN(d)) d = new Date(); return MOIS[d.getMonth()] + ' ' + d.getFullYear(); }
  var NOMBRE = { 1: 'un', 2: 'deux', 3: 'trois', 4: 'quatre', 5: 'cinq', 6: 'six', 7: 'sept', 8: 'huit', 9: 'neuf', 10: 'dix', 11: 'onze', 12: 'douze', 13: 'treize' };
  function resumeZone(c) {
    var zn = c.main.zone, d = c.data, P = c.P, cmp = d.compare && d.compare.sum && d.compare.sum.zone && isNum(d.compare.sum.zone.combined) ? d.compare : null;
    var tot = c.total, cs = c.communes;
    var cib = KEYS.filter(function (k) { return zn[k] && isNum(zn[k].o); }).map(function (k) { return { k: k, o: zn[k].o }; }).sort(function (a, z) { return z.o - a.o; });
    var NOM = { usagers: 'les usagers', personnels: 'le personnel soignant', cogecs: 'les membres des COGECS' };
    var low = cib.length ? cib[cib.length - 1] : null, lowDom = null;
    if (low) { var ds = c.domains[low.k].map(function (x) { return { n: B.cleanDom(x), s: zn[low.k].d[x] }; }).filter(function (x) { return isNum(x.s); }).sort(function (a, z) { return a.s - z.s; }); lowDom = ds[0]; }
    var prog = cmp ? (zn.combined >= cmp.sum.zone.combined ? 'en progression' : 'en baisse') + ' par rapport à ' + cmp.labels.join(' + ') + ' (' + b(pc(cmp.sum.zone.combined)) + '), ' : '';
    var cpart = cs.map(function (cn) { return b(pc(c.main.byCommune[cn].combined)) + ' à ' + cn; });
    var r = [];
    r.push({ label: 'Introduction', text: "La satisfaction des usagers et du personnel de santé est un indicateur clé de performance et de qualité des services. Dans la zone sanitaire " + cs.join('–') + ' (' + c.ZONE + "), l'évaluation de cette satisfaction constitue un outil stratégique pour orienter les décisions, renforcer la confiance des populations et améliorer la gouvernance locale." });
    r.push({ label: 'Objectifs', text: "L'étude " + c.edition + " vise à mesurer le niveau de satisfaction des usagers communautaires, du personnel soignant et des membres des COGECS, à identifier les domaines prioritaires d'amélioration et à comparer les résultats entre communes, cibles" + (cmp ? ' et avec ' + cmp.labels.join(' + ') : '') + '.' });
    r.push({ label: 'Méthodes', text: "Une enquête transversale a été menée en " + c.edition + " dans " + c.fs.length + " centres de santé de la zone, auprès de " + b(B.fN(tot)) + " participants, répartis entre les usagers (" + B.fN(c.n.usagers || 0) + ', soit ' + pc(B.pctOf(c.n.usagers || 0, tot)) + '), le personnel soignant (' + B.fN(c.n.personnels || 0) + ', soit ' + pc(B.pctOf(c.n.personnels || 0, tot)) + ') et les membres des COGECS (' + (c.n.cogecs || 0) + ', soit ' + pc(B.pctOf(c.n.cogecs || 0, tot)) + '). Les données ont été collectées par questionnaires structurés couvrant ' + (NOMBRE[c.domains.usagers.length] || c.domains.usagers.length) + ' domaines de satisfaction pour les usagers, ' + (NOMBRE[c.domains.personnels.length] || c.domains.personnels.length) + ' pour le personnel soignant et ' + (NOMBRE[c.domains.cogecs.length] || c.domains.cogecs.length) + ' pour les membres des COGECS.' });
    r.push({ label: 'Résultats', text: "L'enquête de satisfaction menée en " + c.edition + ' dans la zone sanitaire ' + c.ZONE + ' révèle un niveau global de satisfaction combiné de ' + b(pc(zn.combined)) + ', ' + prog + 'avec ' + (cs.length > 1 ? 'des disparités entre communes : ' + B.listFr(cpart) : 'un résultat de ' + cpart.join('')) + '.' + (cib.length > 1 ? ' Par cible, ' + B.listFr(cib.slice(0, cib.length - 1).map(function (x) { return NOM[x.k] + ' (' + b(pc(x.o)) + ')'; })) + ' affichent les niveaux de satisfaction les plus élevés, tandis que ' + NOM[low.k] + ' reste la cible la moins satisfaite (' + b(pc(low.o)) + ')' + (lowDom ? ', notamment sur le domaine « ' + lowDom.n + ' » (' + pc(lowDom.s) + ')' : '') + '.' : '') });
    r.push({ label: 'Conclusion', text: "L'édition " + c.edition + ' met en évidence un niveau de satisfaction ' + b(B.qual(zn.combined)) + ' dans la zone sanitaire ' + c.ZONE + (cmp ? ', ' + prog.replace(/, $/, '') : '') + '. ' + (low ? cap1(NOM[low.k]) + ' demeure la cible prioritaire pour les actions d’amélioration' + (lowDom ? ', en particulier sur le domaine « ' + lowDom.n + ' »' : '') + '.' : '') });
    return r;
  }
  function cap1(s) { return s.charAt(0).toUpperCase() + s.slice(1); }
  function buildZone(data, P) {
    data = B.withHisto(data, P, 'zone');
    var c = ctx(data, P), M = new B.Model();
    intro(M, c); cadre(M, c); methodes(M, c); description(M, c);
    c.communes.forEach(function (cn, i) { communeSection(M, c, cn, i); });
    zoneSection(M, c); synthese(M, c); evolution(M, c); conclusion(M, c);
    return { model: M, ctx: c, meta: { kind: 'zone', title: 'ÉVALUATION DE LA SATISFACTION DES USAGERS DE LA ZONE SANITAIRE ' + c.ZONE, sub: 'Édition ' + c.edition + ' — ' + c.periode, edition: c.edition, consultant: (P && P.consultant) || 'Ets MOUREDE & Associés', commanditaire: (P && P.commanditaire) || 'Administration de la Zone Sanitaire', presentateur: (P && P.presentateur) || 'Équipe de Consultants', draft: !!(P && P.statut !== 'final'), generatedAt: data.generatedAt, structure: c.zone, scope: 'zone', logo: (P && P.logo) || '', cover: { direction: 'DIRECTION DEPARTEMENTALE DE LA SANTE DU ' + String((P && P.departement) || '…').toUpperCase(), ligne2: 'ZONE SANITAIRE ' + String((P && P.nomCouverture) || c.communes.join(' – ') || c.zone).toUpperCase(), titre: 'EVALUATION DE LA SATISFACTION DES USAGERS DE LA ZONE SANITAIRE ' + String((P && P.nomCouverture) || c.communes.join('-') || c.zone).toUpperCase(), realisePar: 'Réalisée par l’' + ((P && P.consultant) || 'Ets MOUREDE & Associés'), date: (P && P.dateRapport) || moisAnnee(data.generatedAt) }, fontSz: 24 }, recos: recoList(c), resume: resumeZone(c), motsCles: 'Évaluation, satisfaction, performance sanitaire, ZS-' + c.zone };
  }
  root.RapportZone = { build: buildZone, ctx: ctx, fsRows: fsRows, recoList: recoList, KEYS: KEYS };
})(typeof window !== 'undefined' ? window : globalThis);
/* ===== Hôpital de zone : modèle de rapport au canevas 2026 (plan des rapports HZ Kandi / Malanville / Pobè / Bassila 2026) ===== */
(function (root) {
  'use strict';
  var B = root.RapportBase, f1 = B.f1, pc = B.pc, b = B.b, mean = B.mean, isNum = B.isNum, delta = B.delta;
  var HK = ['usagers', 'personnel', 'communaute'];
  var HL = { usagers: 'Usagers de l’hôpital', personnel: 'Personnel de l’hôpital', communaute: 'Communauté' };
  var HDE = { usagers: 'des usagers', personnel: 'du personnel', communaute: 'de la communauté' };
  var MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  var NW = { 0: 'zéro', 1: 'un', 2: 'deux', 3: 'trois', 4: 'quatre', 5: 'cinq', 6: 'six', 7: 'sept', 8: 'huit', 9: 'neuf', 10: 'dix', 11: 'onze', 12: 'douze', 13: 'treize', 14: 'quatorze', 15: 'quinze' };
  function nw(n) { return (NW[n] !== undefined ? NW[n] : String(n)) + ' (' + (n < 10 ? '0' : '') + n + ')'; }
  function lab(c) { var L = root.HLABELS || {}; return (L[c] || c).replace(/\s+/g, ' ').replace(/\?$/, ' ?'); }
  function periodTxt(d) {
    if (!d.start) return '';
    var a = String(d.start).split('-'), z = String(d.end || d.start).split('-');
    if (a[0] === z[0] && a[1] === z[1]) return 'du ' + Number(a[2]) + ' au ' + Number(z[2]) + ' ' + MOIS[Number(z[1]) - 1] + ' ' + z[0];
    return 'du ' + Number(a[2]) + ' ' + MOIS[Number(a[1]) - 1] + ' ' + a[0] + ' au ' + Number(z[2]) + ' ' + MOIS[Number(z[1]) - 1] + ' ' + z[0];
  }
  function ctx(data, P) {
    P = P || {};
    var c = { data: data, P: P, ci: data.cibles };
    c.name = P.nomAffiche || P.nomHopital || data.hopital || 'l’hôpital';
    typeStructure(c);
    c.HZ = 'HZ-' + c.nm; c.NAME = c.nm.toUpperCase(); /* libellés de base, adaptés par c.fix pour un CHD */
    c.zone = (P.nomZoneSanitaire || P.zone || '').replace(/^(zone sanitaire|zs)\s+/i, '').trim() || c.nm;
    c.edition = P.edition || (data.end ? String(data.end).slice(0, 4) : String(new Date().getFullYear()));
    c.periode = P.periodeTexte || periodTxt(data) || (data.periodLabels && data.periodLabels.length ? data.periodLabels.join(' + ') : c.edition);
    c.n = {}; HK.forEach(function (k) { c.n[k] = c.ci[k] ? c.ci[k].n : 0; });
    c.total = c.n.usagers + c.n.personnel + c.n.communaute;
    c.sub = function (t) { return String(t).replace(/\{HZ\}/g, c.HZ).replace(/\{NOM\}/g, c.nm).replace(/\{ZONE\}/g, c.zone).replace(/\{PERIODE\}/g, c.periode).replace(/\{ANNEE\}/g, c.edition); };
    return c;
  }
  /* v124 : un CHD reste un CHD (et un CHU ou un autre hôpital garde son nom) : jamais « hôpital de zone » ni « HZ » devant. */
  var CHD_DE = { 'alibori': 'de l’Alibori', 'atacora': 'de l’Atacora', 'atlantique': 'de l’Atlantique', 'borgou': 'du Borgou', 'collines': 'des Collines', 'couffo': 'du Couffo', 'donga': 'de la Donga', 'littoral': 'du Littoral', 'mono': 'du Mono', 'oueme': 'de l’Ouémé', 'oueme-plateau': 'de l’Ouémé-Plateau', 'plateau': 'du Plateau', 'zou': 'du Zou', 'zou-collines': 'du Zou et des Collines' };
  /* Types : centre de santé (cs), hôpital de zone (hz), CHD, CHUD. L'utilisateur choisit le type (« Type de structure ») et écrit le reste du nom ;
   * sans choix, le type est reconnu dans le nom. Tout type déjà écrit devant le nom est retiré : jamais « hôpital de zone de CHD … ». */
  var PREFIXES = [
    ['chud', /^(?:chud(?:-?[a-z]{1,3})?(?![a-zà-ÿ])|centre hospitalier (?:et )?universitaire (?:et )?départemental(?![a-zà-ÿ]))/i],
    ['chd', /^(?:chd|cht|centre hospitalier départemental)(?![a-zà-ÿ])/i],
    ['hz', /^(?:hôpital de zone|hopital de zone|hz|h\.z\.?)(?![a-zà-ÿ])/i],
    ['cs', /^(?:centre de santé|centre de sante|cs[ca]?)(?![a-zà-ÿ])/i]
  ];
  var LIAISON = /^[\s\-–:.]*(?:(?:de la|de l['’]|de l’|du|des|de)\s+|d['’]\s*|(?<=de l['’]))?/i;
  function separerType(nom) {
    var n = String(nom).trim(), type = '';
    for (var i = 0; i < 5; i++) {
      var trouve = PREFIXES.filter(function (p) { return p[1].test(n); })[0]; if (!trouve) break;
      type = trouve[0];
      n = n.replace(trouve[1], '').replace(/^[\s\-–:.]+/, '').replace(/^(?:de la |de l['’]\s*|du |des |de |d['’]\s*)/i, '').trim();
    }
    return { type: type, nom: n };
  }
  function typeStructure(c) {
    var brut = String(c.name).trim(), sp = separerType(brut), choix = c.P.typeStructure || '';
    c.type = choix || sp.type || 'hz';
    c.nm = sp.nom || (c.type === 'chd' || c.type === 'chud' ? 'département' : brut);
    if (!choix && !sp.type) {
      if (/^(chu|cnhu|centre|clinique|polyclinique)(?![a-zà-ÿ])/i.test(brut) || (/^hôpital(?![a-zà-ÿ])/i.test(brut) && !/^hôpital de [A-ZÀ-Ý]/.test(brut))) c.type = 'autre';
      else c.nm = brut.replace(/^hôpital\s+(de\s+|d['’]\s*)?/i, '') || brut;
    }
    var cle = c.nm.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s*[\/ -]\s*/g, '-');
    var dep = CHD_DE[cle] || (cle === 'borgou-alibori' ? 'du Borgou et de l’Alibori' : c.nm), de = /^[AEIOUYÉÈ]/i.test(c.nm) ? 'd’' + c.nm : 'de ' + c.nm;
    if (c.type === 'chd') { c.court = 'CHD ' + c.nm; c.long = 'Centre Hospitalier Départemental ' + dep; }
    else if (c.type === 'chud') { c.court = 'CHUD ' + c.nm; c.long = 'Centre Hospitalier Universitaire Départemental ' + dep; }
    else if (c.type === 'cs') { c.court = 'CS ' + c.nm; c.long = 'centre de santé ' + de; }
    else if (c.type === 'autre') { c.nm = brut; c.court = brut; c.long = brut; }
    else { c.court = 'HZ-' + c.nm; c.long = 'hôpital de zone ' + de; }
    c.fix = function (t) {
      if (typeof t !== 'string') return t;
      var x = function (v) { return v.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }, N = x(c.nm), fem = /^(clinique|polyclinique)/i.test(c.long);
      var art = function (avant, nom) {
        var a = avant.toLowerCase().replace(/'/g, '’'), r = a === 'à l’' ? (fem ? 'à la ' : 'au ') : a === 'de l’' ? (fem ? 'de la ' : 'du ') : (fem ? 'la ' : 'le ');
        if (avant.length > 2 && avant === avant.toUpperCase()) return (r + nom).toUpperCase();
        return (avant.charAt(0) !== avant.charAt(0).toLowerCase() ? r.charAt(0).toUpperCase() + r.slice(1) : r) + nom;
      };
      /* « hôpital de zone de CHD X » (ancienne saisie) → « CHD X » */
      t = t.replace(/(?:hôpital de zone|hz)[\s-]+(?:de\s+(?:la\s+|l['’]\s*)?|du\s+|d['’]\s*)?(?=(?:CHD|CHUD|CHU|centre (?:de santé|hospitalier))(?![a-zà-ÿ]))/gi, '')
           .replace(/((?:à |de )?l['’])(?=(?:CHD|CHUD)(?![a-zà-ÿ]))/gi, function (m0, a) { return art(a, ''); });
      if (c.type === 'hz') return t;
      var sigle = { chd: 'CHD', chud: 'CHUD', cs: 'centre de santé', autre: 'hôpital' }[c.type];
      t = t
        .replace(new RegExp('((?:à |de )?l[\'’])(?:hôpital de zone (?:de |d[\'’])?' + N + '|HZ[- ]' + N + ')', 'gi'), function (m0, a) { return art(a, /hz/i.test(m0.slice(a.length, a.length + 2)) ? c.court : c.long); })
        .replace(new RegExp('HÔPITAL DE ZONE (?:DE |D[\'’])?' + x(c.nm.toUpperCase()), 'g'), c.long.toUpperCase())
        .replace(new RegExp('[Hh]ôpital de [Zz]one (?:de |d[\'’])?' + N, 'g'), c.long.charAt(0).toUpperCase() + c.long.slice(1))
        .replace(new RegExp('HZ[- ]' + N, 'gi'), c.court)
        .replace(/((?:à |de )?l['’])hôpital de zone/gi, function (m0, a) { return art(a, sigle); })
        .replace(/hôpitaux de zone/gi, 'hôpitaux').replace(/hôpital de zone/gi, sigle);
      if (c.type === 'cs') t = t.replace(/((?:à |de )?l['’])hôpital(?![a-zà-ÿ])/gi, function (m0, a) { return art(a, 'centre de santé'); });
      return t.replace(/\b(CHD|CHUD|CS)( \1)+\b/g, '$1');
    };
  }
  /** Applique c.fix à tous les textes d'un objet (blocs du rapport, couverture, résumé). */
  function fixTout(c, o) {
    if (!o) return o;
    Object.keys(o).forEach(function (k) { if (/^(src|photo|logo|carte)$/.test(k)) return; var v = o[k]; if (typeof v === 'string') o[k] = c.fix(v); else if (v && typeof v === 'object') fixTout(c, v); });
    return o;
  }
  /** « À la Direction … : texte » → groupes par destinataire. */
  function groupesRecos(recos) {
    var g = [], by = {};
    (recos || []).forEach(function (r) {
      var m = /^\s*((?:À|A|Au|Aux|Pour)\s[^:]{2,90}?)\s*:\s*(.+)$/.exec(String(r)), q = m ? m[1] : '', t = m ? m[2] : String(r);
      if (!by[q]) g.push(by[q] = { qui: q, items: [] });
      by[q].items.push(t.charAt(0).toUpperCase() + t.slice(1));
    });
    return g;
  }
  function emit(M, c, arr) { (arr || []).forEach(function (x) { if (x.t === 'ul') M.bullets(x.items.map(c.sub)); else M.p(c.sub(x.text)); }); }
  function cnt(o, k) { return o && o[k] ? o[k] : 0; }
  function sumVals(o) { return Object.keys(o || {}).reduce(function (s, k) { return s + o[k]; }, 0); }
  function top(o) { var k = Object.keys(o || {}).sort(function (a, z) { return o[z] - o[a]; })[0]; return k; }

  /* tableau « profil » : groupes Ambulatoire / Hospitalisé */
  function profilTable(M, c, cap, A, H, groups) {
    var head = ['', 'Ambulatoire (n= ' + A.n + ') n', '%', 'Hospitalisé (n= ' + H.n + ') n', '%'], rows = [], bold = [];
    groups.forEach(function (g) {
      var cats = g.cats || Array.from(new Set(Object.keys(A[g.key] || {}).concat(Object.keys(H[g.key] || {})))).sort(function (x, z) { return ((H[g.key] || {})[z] || 0) + ((A[g.key] || {})[z] || 0) - (((H[g.key] || {})[x] || 0) + ((A[g.key] || {})[x] || 0)); });
      if (!cats.length) return;
      bold.push(rows.length); rows.push([g.title, '', '', '', '']);
      var ta = sumVals(A[g.key]), th = sumVals(H[g.key]);
      cats.forEach(function (k) { var a = cnt(A[g.key], k), h = cnt(H[g.key], k); rows.push([k, String(a), f1(B.pctOf(a, ta)), String(h), f1(B.pctOf(h, th))]); });
    });
    if (rows.length) M.table(cap, head, rows, { boldRows: bold });
  }
  function simpleTable(M, cap, first, obj, order) {
    var cats = order || Object.keys(obj || {}).sort(function (x, z) { return obj[z] - obj[x]; }), t = sumVals(obj);
    if (!t) return null;
    M.table(cap, [first, 'Effectif', '%'], cats.filter(function (k) { return obj[k]; }).map(function (k) { return [k, String(obj[k]), f1(B.pctOf(obj[k], t))]; }).concat([['Total', String(t), '100,0']]), { lastBold: true });
    return { top: top(obj), p: B.pctOf(obj[top(obj)], t), t: t };
  }

  function lgam(x) { var c = [76.18009172947146, -86.50532032941677, 24.01409824083091, -1.231739572450155, 0.1208650973866179e-2, -0.5395239384953e-5], y = x, t = x + 5.5, s = 1.000000000190015; t -= (x + 0.5) * Math.log(t); for (var j = 0; j < 6; j++) { y += 1; s += c[j] / y; } return -t + Math.log(2.5066282746310005 * s / x); }
  function betacf(a, b, x) { var qab = a + b, qap = a + 1, qam = a - 1, c = 1, d = 1 - qab * x / qap, F = 1e-300; if (Math.abs(d) < F) d = F; d = 1 / d; var h = d; for (var m = 1; m <= 200; m++) { var m2 = 2 * m, aa = m * (b - m) * x / ((qam + m2) * (a + m2)); d = 1 + aa * d; if (Math.abs(d) < F) d = F; c = 1 + aa / c; if (Math.abs(c) < F) c = F; d = 1 / d; h *= d * c; aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2)); d = 1 + aa * d; if (Math.abs(d) < F) d = F; c = 1 + aa / c; if (Math.abs(c) < F) c = F; d = 1 / d; var del = d * c; h *= del; if (Math.abs(del - 1) < 3e-12) break; } return h; }
  function ibeta(x, a, b) { if (x <= 0) return 0; if (x >= 1) return 1; var bt = Math.exp(lgam(a + b) - lgam(a) - lgam(b) + a * Math.log(x) + b * Math.log(1 - x)); return x < (a + 1) / (a + b + 2) ? bt * betacf(a, b, x) / a : 1 - bt * betacf(b, a, 1 - x) / b; }
  /** p bilatéral du test t de Welch (variances inégales) */
  function welchP(n1, m1, v1, n2, m2, v2) { if (!(n1 > 1 && n2 > 1) || !isNum(m1) || !isNum(m2) || !isNum(v1) || !isNum(v2)) return null; var se2 = v1 / n1 + v2 / n2; if (!(se2 > 0)) return null; var t = (m1 - m2) / Math.sqrt(se2), df = se2 * se2 / ((v1 / n1) * (v1 / n1) / (n1 - 1) + (v2 / n2) * (v2 / n2) / (n2 - 1)); return ibeta(df / (df + t * t), df / 2, 0.5); }
  function buildHosp(data, P) {
    P = P || {};
    data = B.withHisto(data, P, 'hopital');
    var c = ctx(data, P), M = new B.Model(), ci = c.ci, T = root.HZT || {}, HZ = c.HZ, Y = c.edition;
    var cmp = data.compare && isNum(data.compare.combined) ? data.compare : null;
    var bp = data.byPeriod || [];
    var u = ci.usagers, split = u && u.hospitalise && u.hospitalise.n && u.ambulatoire && u.ambulatoire.n;
    /* --- Introduction --- */
    M.h(1, 'Introduction', { noNum: true });
    if (T.intro1) M.p(c.sub(T.intro1));
    M.p("A cet effet, l'Hôpital de zone de " + c.nm + " a initié pour le compte de l'année " + Y + ", la réalisation d'une enquête de satisfaction des clients afin de prouver scientifiquement les faiblesses et les domaines de soins à améliorer pour le bien-être des populations. La présente enquête permettra aussi de voir non seulement le niveau de satisfaction chez les usagers mais également d'apprécier le niveau de motivation du personnel.");
    if (P.introExtra) M.p(P.introExtra);
    M.h(1, 'Chaîne de production de la satisfaction');
    if (root.CADRE_IMG && root.CADRE_IMG.hopital) M.image('Chaîne de production de la satisfaction', root.CADRE_IMG.hopital);
    /* --- Objectifs --- */
    M.h(1, 'Objectifs');
    M.h(2, 'Objectif général');
    M.p("Evaluer le niveau de satisfaction des usagers à l'Hôpital de " + c.nm + ' en ' + Y + '.');
    M.h(2, 'Objectifs spécifiques');
    M.bullets(["Déterminer le niveau de satisfaction des usagers en cours de séjour (hospitalisés et ambulatoires), usagers exéatés et usagers professionnels sur les prestations de soins à l'Hôpital de " + c.nm + ' ;', "Déterminer les domaines d'insatisfaction des usagers à l'Hôpital de " + c.nm + ' ;', 'Identifier quelques facteurs influençant la satisfaction des usagers ;', "Proposer des approches d'amélioration de la satisfaction de l'Hôpital de " + c.nm + '.']);
    /* --- Généralités --- */
    M.h(1, 'Généralités');
    M.h(2, 'Concept de satisfaction'); emit(M, c, T.concept);
    M.h(2, 'Mesure et évaluation de la satisfaction'); emit(M, c, T.mesure);
    /* --- Cadre et méthodes --- */
    M.h(1, "Cadre et méthodes d'étude");
    M.h(2, "Cadre d'étude");
    M.h(3, 'Présentation de la zone sanitaire ' + c.zone);
    if (P.presZone) { String(P.presZone).split(/\n+/).forEach(function (x) { M.p(x); }); if (!/densit/i.test(P.presZone) && B.chiffresCles(P)) M.p('La zone sanitaire ' + c.zone + ' ' + B.chiffresCles(P).replace(/^Elle présente/, 'présente')); }
    else M.p('La zone sanitaire ' + c.zone + (P.departement ? " est l'une des zones sanitaires du département " + (/^[AEIOUYÉ]/i.test(P.departement) ? "de l'" : 'du ') + P.departement : '') + '.' + (P.superficie ? ' Sa superficie est de ' + P.superficie + '.' : '') + (P.population ? ' Sa population est estimée à ' + P.population + ' habitants' + (B.density(P).dens ? ', soit une densité de ' + B.fN(B.density(P).dens) + ' habitants par km²' : '') + '.' : '') + (P.nbFsPub ? ' Elle compte ' + P.nbFsPub + ' formations sanitaires publiques, dont l’hôpital de zone' + (P.nbFsPriv ? ', et ' + P.nbFsPriv + ' formations sanitaires privées' : '') + '.' : ''));
    if (P.carte) { M.p('La figure ci-dessous présente la carte sanitaire de la zone et ses limites.'); M.image('Carte géographique de la Zone Sanitaire ' + c.zone, P.carte); }
    M.h(3, "Présentation de l'hôpital de zone " + c.zone);
    if (P.presHopital) String(P.presHopital).split(/\n+/).forEach(function (x) { M.p(x); });
    else M.p("L'Hôpital de Zone de " + c.zone + ' est un établissement hospitalier de première référence pour la zone sanitaire' + (P.departement ? ', installé dans le département ' + (/^[AEIOUYÉ]/i.test(P.departement) ? "de l'" : 'du ') + P.departement : '') + '.');
    if (P.photo) M.image("Hôpital de zone de " + c.nm, P.photo);
    B.extraFigs(M, P, 'cadre');
    M.h(2, "Méthodes d'étude");
    if (P.populationCible) M.p('La population cible de l’enquête est estimée à ' + b(P.populationCible) + ' personnes.');
    M.h(3, "Type d'étude");
    M.p("Il s'agit d'une étude transversale descriptive, conduite sur une période définie, " + c.periode + ", visant à recueillir des données auprès des usagers et acteurs du système de soins au moment de leur contact ou de leur séjour à l'Hôpital de Zone de " + c.nm + ". Ce type d'étude permet de dresser un état des lieux des perceptions et niveaux de satisfaction sans établir de lien de causalité, en s'appuyant sur une collecte simultanée des informations à l'aide d'outils structurés.");
    M.h(3, "Population d'étude");
    M.p("La population d'étude est constituée de l'ensemble des personnes directement ou indirectement impliquées dans l'expérience de soins au sein de l'HZ " + c.nm + ' durant la période d’enquête. Elle se répartit comme suit :');
    M.p(b('Cible primaire'));
    M.bullets(["Les usagers en cours de séjour ayant fréquenté l'Hôpital de Zone de " + c.nm + ' en consultation externe ou en hospitalisation pendant la période ' + c.periode + ' ;', "Les usagers exéatés au moment de l'enquête ;", 'Les usagers professionnels, en tant qu’acteurs clés de la relation de soins.']);
    M.p(b('Cible secondaire'));
    M.bullets(["Les parents ou accompagnateurs des usagers ayant consulté l'HZ " + c.nm + ' durant la période d’enquête, notamment pour les patients mineurs, dépendants ou en situation de vulnérabilité.']);
    M.h(3, "Taille de l'échantillon"); emit(M, c, T.taille);
    M.h(3, "Technique d'échantillonnage et de collecte de données");
    (function () { var dd = (data.start && data.end) ? Math.round((new Date(data.end) - new Date(data.start)) / 86400000) + 1 : 0; (T.technique || []).forEach(function (x) { var tx = c.sub(x.text || ''); if (dd > 0 && dd <= 15) tx = tx.replace(/\b[a-zéèû]+ \(\d+\) jours/i, nw(dd).replace(/^zéro/, 'zéro') + ' jours'); M.p(tx); }); })();
    M.h(3, "Variables de l'étude");
    M.p("La variable dépendante de l'étude était la satisfaction du client. Elle est évaluée sur " + nw((ci.usagers ? ci.usagers.cats.length : 9) + (ci.personnel ? ci.personnel.cats.length : 5)) + ' domaines dont ' + nw(ci.usagers ? ci.usagers.cats.length : 9) + ' chez les usagers et ' + nw(ci.personnel ? ci.personnel.cats.length : 5) + " chez le personnel. Le taux de satisfaction revenait à la moyenne de la satisfaction de chacun des domaines d'évaluations chez les usagers. Il faut ajouter que chaque domaine était satisfait si le taux obtenu était supérieur ou égal à la satisfaction globale.");
    M.p('Les domaines d’évaluation étaient :');
    M.bullets(['La satisfaction des clients externes (' + nw(ci.usagers ? ci.usagers.cats.length : 9) + ' domaines) à savoir : l’accueil, l’information sur les soins, la prise en charge, l’assurance de l’intimité, l’efficacité des soins/prestations, le coût des soins, la disponibilité des médicaments, l’environnement et le séjour, la rapidité et l’intensité des prestations', 'La satisfaction du personnel (' + nw(ci.personnel ? ci.personnel.cats.length : 5) + ' domaines) à savoir : les conditions de travail, la motivation au travail, l’information, la compétence professionnelle des collègues et la gestion de la ressource humaine']);
    M.h(3, "Explication de chaque domaine d'évaluation");
    function expl(list) { (list || []).forEach(function (d, i) { M.p(b((i + 1) + '. ' + d.t)); String(d.p || '').split(/\n+/).forEach(function (x) { if (/^- /.test(x)) M.bullets([x.replace(/^- /, '')]); else M.p(x); }); }); }
    M.p(b('Chez les patients')); expl(T.pat);
    M.p(b('Chez le personnel')); expl(T.per);
    M.h(3, 'Traitement des données'); emit(M, c, T.traitement);
    if (T.ponderation) M.p(c.sub(T.ponderation));
    M.h(3, 'Analyse de données');
    M.h(4, 'Évaluation de la satisfaction par domaine'); emit(M, c, T.analyse0);
    M.h(4, 'Evaluation de la satisfaction par groupes cibles'); emit(M, c, T.analyse1);
    M.h(4, 'Evaluation de la satisfaction de tous les usagers.'); emit(M, c, T.analyse2);
    if (P.parService && u && u.parService && u.parService.services && u.parService.services.length) { M.h(4, 'Analyse par service'); M.p('La satisfaction des usagers en cours de séjour a été analysée service par service, selon le service consulté déclaré par l’usager (même grille de domaines et de questions pour chaque service). Seuls les services comptant au moins ' + u.parService.min + ' usagers enquêtés sont présentés séparément. Les usagers professionnels et les usagers exéatés sont analysés pour l’ensemble de l’hôpital.'); }
    M.h(3, 'Considérations éthiques et déontologique'); emit(M, c, T.ethique);
    B.extraFigs(M, P, 'methodes');
    /* --- Résultats --- */
    M.h(1, 'Résultats');
    var nPat = c.n.usagers, nH = u && u.hospitalise ? u.hospitalise.n : 0, nA = u && u.ambulatoire ? u.ambulatoire.n : 0;
    M.p('Au total, ' + b(c.total) + " usagers ont fait l'objet de l'étude dont " + b(nPat) + ' usagers en cours de séjour' + (split ? ' (' + nH + ' hospitalisés ou parents contre ' + nA + ' ambulatoires)' : '') + ', ' + b(c.n.personnel) + ' usagers professionnels et ' + b(c.n.communaute) + ' usagers exéatés. Les résultats de notre étude sont présentés selon le plan suivant :');
    M.bullets(["Description de l'échantillon", 'Mesure de la satisfaction chez les usagers', 'Autres paramètres']);
    M.h(2, "Description de l'échantillon");
    function demoRows(d, groups) {
      var rows = [], bold = [];
      groups.forEach(function (g) {
        var o = d[g.key] || {}, cats = g.cats || Object.keys(o).sort(function (x, z) { return o[z] - o[x]; }), tt = sumVals(o);
        if (!tt) return; bold.push(rows.length); rows.push([g.title, '', '']);
        cats.forEach(function (k) { rows.push([k, String(cnt(o, k)), f1(B.pctOf(cnt(o, k), tt))]); });
      });
      return { rows: rows, bold: bold };
    }
    var AGE3 = ['Moins de 25 ans', 'Entre 25 et 50 ans', 'Plus de 50 ans'];
    if (u && u.n) {
      M.h(3, 'Population des patients enquêtés');
      var dA = u.demoAmb || { n: 0 }, dH = u.demoHosp || { n: 0 }, d = u.demo;
      var tS = sumVals(d.sexe), mas = cnt(d.sexe, 'Masculin'), fem = cnt(d.sexe, 'Féminin');
      var ta = d.age || {}, tA = sumVals(ta), a2550 = cnt(ta, 'Entre 25 et 50 ans');
      var tp = top(d.profession), tp2 = Object.keys(d.profession || {}).sort(function (x, z) { return d.profession[z] - d.profession[x]; }), ti = top(d.instruction), tv = Object.keys(d.provenance || {}).sort(function (x, z) { return d.provenance[z] - d.provenance[x]; }), tvT = sumVals(d.provenance), tpT = sumVals(d.profession);
      M.p('La majorité des usagers en cours de séjour enquêtés étaient de sexe ' + (fem >= mas ? 'féminin' : 'masculin') + ', représentant ' + b(pc(B.pctOf(Math.max(mas, fem), tS))) + " de l'échantillon contre " + pc(B.pctOf(Math.min(mas, fem), tS)) + ' pour le sexe ' + (fem >= mas ? 'masculin' : 'féminin') + '. ' + (tA ? 'Près de ' + b(pc(B.pctOf(a2550, tA))) + ' des usagers interrogés étaient âgés de 25 à 50 ans' + (d.ageMoy ? ' (âge moyen : ' + f1(d.ageMoy) + ' ans)' : '') + '. ' : '') + (ti ? "Sur le plan du niveau d'instruction, le groupe le plus représenté était « " + ti + ' » (' + pc(B.pctOf(d.instruction[ti], sumVals(d.instruction))) + ').' : ''));
      if (tp) M.p("Concernant les activités principales des usagers, « " + tp2[0] + ' » prédominait avec ' + pc(B.pctOf(d.profession[tp2[0]], tpT)) + (tp2[1] ? ', suivi par « ' + tp2[1] + ' » (' + pc(B.pctOf(d.profession[tp2[1]], tpT)) + ')' : '') + (tp2[2] ? ' et « ' + tp2[2] + ' » (' + pc(B.pctOf(d.profession[tp2[2]], tpT)) + ')' : '') + '.');
      if (tv.length) M.p("Les usagers de l'hôpital provenaient majoritairement des communes de " + B.listFr(tv.slice(0, 3).map(function (x) { return x + ' (' + pc(B.pctOf(d.provenance[x], tvT)) + ')'; })) + '.');
      profilTable(M, c, 'Répartition des Usagers en cours de séjour selon leur profil sociodémographique, ' + HZ + ' en ' + Y, dA, dH, [{ title: 'Sexe', key: 'sexe', cats: ['Féminin', 'Masculin'] }, { title: 'Age', key: 'age', cats: AGE3 }, { title: 'Provenance', key: 'provenance' }, { title: 'Profession', key: 'profession' }, { title: "Niveau d'instruction", key: 'instruction' }]);
    }
    var pe = ci.personnel;
    if (pe && pe.n) {
      M.h(3, 'Population des personnels enquêtés');
      var dp = pe.demo || {}, fP = cnt(dp.sexe, 'Féminin'), mP = cnt(dp.sexe, 'Masculin'), tsP = sumVals(dp.sexe), taP = sumVals(dp.age);
      M.p('Le sexe ' + (fP >= mP ? 'féminin' : 'masculin') + ' dominait la population des personnels enquêtés avec ' + pc(B.pctOf(Math.max(fP, mP), tsP)) + ' contre ' + pc(B.pctOf(Math.min(fP, mP), tsP)) + ' chez le sexe ' + (fP >= mP ? 'masculin' : 'féminin') + '. ' + (taP ? 'Notons que ' + pc(B.pctOf(cnt(dp.age, 'Entre 25 et 50 ans'), taP)) + ' avaient un âge compris entre 25 et 50 ans' + (dp.ageMoy ? ' ; avec une moyenne d’âge de ' + Math.round(dp.ageMoy) + ' ans' : '') + '.' : ''));
      var rp = demoRows(dp, [{ title: 'Sexe', key: 'sexe', cats: ['Féminin', 'Masculin'] }, { title: 'Age', key: 'age', cats: AGE3 }]);
      if (rp.rows.length) M.table('Répartition des Personnels selon leur profil sociodémographique, ' + HZ + ' en ' + Y, ['', 'Effectif', 'Proportion (%)'], rp.rows, { boldRows: rp.bold });
    }
    var co = ci.communaute;
    if (co && co.n) {
      M.h(3, 'Population des communautés');
      var dc = co.demo || {}, fC = cnt(dc.sexe, 'Féminin'), mC = cnt(dc.sexe, 'Masculin'), tsC = sumVals(dc.sexe), taC = sumVals(dc.age);
      M.p('Le sexe ' + (fC >= mC ? 'féminin' : 'masculin') + ' dominait la population des communautés enquêtées avec ' + pc(B.pctOf(Math.max(fC, mC), tsC)) + ' contre ' + pc(B.pctOf(Math.min(fC, mC), tsC)) + ' chez le sexe ' + (fC >= mC ? 'masculin' : 'féminin') + (dc.ageMoy ? ' avec un âge moyen de ' + Math.round(dc.ageMoy) + ' ans' : '') + (taC ? ', majoritairement compris entre 25 et 50 ans chez ' + pc(B.pctOf(cnt(dc.age, 'Entre 25 et 50 ans'), taC)) : '') + '.');
      var rc = demoRows(dc, [{ title: 'Sexe', key: 'sexe', cats: ['Féminin', 'Masculin'] }, { title: 'Age', key: 'age', cats: AGE3 }, { title: 'Profession', key: 'profession' }, { title: "Niveau d'instruction", key: 'instruction' }]);
      if (rc.rows.length) M.table("Répartition des communautés enquêtées à l'" + HZ + ' selon leur profil sociodémographique en ' + Y, ['', 'n', '%'], rc.rows, { boldRows: rc.bold });
    }
    /* --- Évaluation de la satisfaction (ordre du modèle : usagers en cours de séjour, professionnels, exéatés) --- */
    M.h(2, 'Evaluation de la satisfaction des usagers en ' + Y);
    var NA = function (v) { return isNum(v) ? f1(v) : 'NA'; };
    var CAPW = { usagers: 'des usagers en cours de séjour', personnel: 'des usagers professionnels', communaute: 'des usagers exéatés' };
    var DT = {
      usagers: ['Accueil des usagers', "L'information et la communication", 'Prise en charge', "Le respect de l'intimité", 'Efficacité des services', 'Disponibilité des produits', 'Coût des soins', 'Environnement de séjour', 'Rapidité et Intensité des services'],
      personnel: ['Conditions de travail', 'Motivations au travail', 'Informations et communication', 'Compétences des collègues', "Gestion de l'hôpital"],
      communaute: ['Accueil', 'Information', 'Prise en charge', 'Intimité', 'Efficacité des services', 'Coût des services', 'Disponibilité des produits', 'Environnement de séjour', 'Intensité des services']
    };
    var DCAP = {
      usagers: ["sur l'accueil", "de l'information reçue", 'de la Prise en charge', "du respect de l'intimité", "de l'efficacité des services reçus", 'de la disponibilité des produits prescrits', 'du coût des soins reçus', "de l'environnement de séjour", 'de la rapidité des services'],
      personnel: ['des conditions de travail', 'des motivations au travail', "de l'information", 'des compétences de leurs collègues', "de la gestion de l'hôpital"],
      communaute: ["de l'accueil", "de l'information", 'de la Prise en charge', "du respect de l'intimité", "de l'efficacité des services", 'du coût des services', 'de la disponibilité des produits prescrits par les prestataires', "de l'environnement de séjour", 'de la rapidité des services']
    };
    var DART = {
      usagers: ["l'Accueil", "l'Information", 'la Prise en charge', "le Respect de l'intimité", "l'Efficacité des services", 'la Disponibilité des produits', 'le Coût des soins', "l'Environnement de séjour", "l'Intensité des services"],
      personnel: ['les Conditions de travail', 'les Motivations au travail', "l'Information", 'la Compétence des collègues', "la Gestion de l'hôpital"],
      communaute: ["l'Accueil", "l'Information", 'la Prise en charge', "le Respect de l'intimité", "l'Efficacité des services", 'le Coût des prestations', 'la Disponibilité des produits', "l'Environnement de séjour", "l'Intensité des services"]
    };
    var DLC = {   /* « pour ce qui concerne … » */
      personnel: ['les conditions de travail', 'les motivations au travail', 'les informations au sein de l’hôpital', 'les compétences des collègues', 'la gestion de l’hôpital'],
      communaute: ['l’accueil au sein de l’hôpital', 'l’information au sein de l’hôpital', 'la prise en charge au sein de l’hôpital', 'le respect de l’intimité', 'l’efficacité des services au sein de l’hôpital', 'le coût des services de santé', 'la disponibilité des produits prescrits', 'l’environnement de séjour', 'la rapidité des services']
    };
    var WHO = { usagers: 'des usagers en cours de séjour', personnel: 'des usagers professionnels', communaute: 'des usagers exéatés' };
    function okNames(k) { var t = ci[k]; return t && t.cats && t.cats.length === DT[k].length; }
    function dtitle(k, i, cn) { return okNames(k) ? DT[k][i] : cn; }
    function dart(k, i, cn) { return okNames(k) ? DART[k][i] : cn; }
    function lowItems(items, n, thr) { return items.filter(function (x) { return isNum(x.s) && x.s < thr; }).sort(function (x, z) { return x.s - z.s; }).slice(0, n); }
    function leadSentence(k, i, cn, sc, h, a, items, sp) {
      var S = b(pc(sc)), H = pc(h), A = pc(a);
      if (k === 'usagers' && sp && okNames(k)) {
        var T2 = [
          "La satisfaction de l'accueil à l'" + HZ + ' était de ' + S + ' (avec ' + H + ' chez les hospitalisés contre ' + A + ' chez les ambulatoires). Le tableau ci-dessous présente la répartition de cette satisfaction par niveau d’appréciation.',
          'Parmi les enquêtés, ' + H + ' hospitalisés contre ' + A + ' en ambulatoire étaient satisfaits quant à la communication sur les soins. Ainsi la satisfaction des informations reçues sur les soins reçus était de ' + S + '.',
          'Quant à la prise en charge, les perceptions sont présentées dans le tableau suivant et le taux de satisfaction de la prise en charge est de ' + S + '.',
          "L'assurance de l'intimité était satisfaite chez " + S + ' des patients (' + H + ' chez les hospitalisés contre ' + A + ' chez les ambulatoires). Le tableau ci-dessous présente les données.',
          "De façon générale, l'efficacité des services de santé reçus était satisfaite à " + S + ' pour ' + H + ' chez les hospitalisés contre ' + A + ' chez les ambulatoires. Le tableau ci-dessous présente les données.',
          'En général, la disponibilité des produits de santé prescrits était de ' + S + ' avec ' + H + ' chez les hospitalisés contre ' + A + ' chez les ambulatoires. Le tableau ci-dessous présente les données.',
          'La satisfaction globale du coût des soins était de ' + S + ' pour ' + H + ' chez les Hospitalisés contre ' + A + ' chez les ambulatoires. Le tableau suivant présente les données.',
          "La satisfaction globale de l'environnement de séjour était de " + S + ' pour ' + H + ' chez les Hospitalisés contre ' + A + ' chez les ambulatoires. Le tableau suivant présente les données.',
          "La satisfaction globale de l'intensité des services était de " + S + ' avec ' + H + ' chez les Hospitalisés contre ' + A + ' chez les ambulatoires. Le tableau suivant présente les données.'
        ];
        return T2[i];
      }
      if (k === 'usagers') return 'La satisfaction sur « ' + cn + ' » à l’' + HZ + ' était de ' + S + (sp ? ' (' + H + ' chez les hospitalisés contre ' + A + ' chez les ambulatoires)' : '') + '. Le tableau ci-dessous présente les données.';
      var lc = okNames(k) ? DLC[k][i] : 'le domaine « ' + cn + ' »', low = lowItems(items, k === 'personnel' ? 2 : 1, 70), tail = '';
      if (items.length > 1 && low.length) tail = k === 'personnel' ? ' Les points les moins bien évalués sont ' + B.listFr(low.map(function (x) { return '« ' + x.t + ' » (' + pc(x.s) + ')'; })) + '.' : ' Le point le moins bien évalué est « ' + low[0].t + ' » (' + pc(low[0].s) + ').';
      if (k === 'personnel') return 'Pour ce qui concerne ' + lc + ', ' + S + ' des usagers professionnels enquêtés étaient satisfaits.' + tail;
      return 'Pour ce qui concerne ' + lc + ', les usagers exéatés s’estimaient satisfaits à ' + S + '.' + tail;
    }
    function deC(s) { return /^le /.test(s) ? s.replace(/^le /, 'du ') : /^les /.test(s) ? s.replace(/^les /, 'des ') : 'de ' + s; }
    function globalSentence(k, t, dn) {
      var nm = dn.map(function (x) { return dart(k, x.i, x.n) + ' (' + pc(x.s) + ')'; }), nmD = nm.length ? [deC(nm[0])].concat(nm.slice(1)) : nm;
      if (k === 'usagers') return 'Au total ' + nw(t.cats.length) + ' domaines de satisfaction ont été évalués chez les patients. A l’issu de cette évaluation, il se révèle un taux global de satisfaction de ' + b(pc(t.all.o)) + ' chez les usagers en cours de séjour avec ' + nw(dn.length) + ' domaine(s) non satisfait(s)' + (dn.length ? '. Il s’agit ' + B.listFr(nmD) + '.' : '.') + ' Le diagramme ci-dessous présente la répartition de ces différents domaines évalués.';
      if (k === 'personnel') return 'Au total ' + nw(t.cats.length) + ' domaines de satisfaction ont été évalués chez les personnels. A l’issu de cette évaluation, il se révèle un taux global de satisfaction de ' + b(pc(t.all.o)) + ' avec ' + nw(dn.length) + ' domaine(s) non satisfait(s)' + (dn.length ? '. Il s’agit ' + B.listFr(nmD) + '.' : '.') + ' Le diagramme ci-dessous présente la répartition de ces différents domaines évalués.';
      return 'Sur ' + nw(t.cats.length) + ' domaines appréciés, ' + nw(dn.length) + ' domaine(s) sont restés non satisfaits pour un taux global de ' + b(pc(t.all.o)) + '.' + (dn.length ? ' Les domaines non satisfaits étaient ' + B.listFr(nm) + '.' : '') + ' Le diagramme ci-dessous fait le point des domaines évalués.';
    }
    var secH = { usagers: 'Mesure de la satisfaction des usagers en cours de séjour', personnel: 'Mesure de la satisfaction chez les usagers professionnels', communaute: 'Mesure de la satisfaction des usagers exéatés' };
    var glH = { usagers: 'Evaluation globale de la satisfaction des usagers en cours de séjour', personnel: 'Evaluation globale de la satisfaction des usagers professionnels', communaute: 'Mesure globale de la satisfaction des usagers exéatés' };
    var figCap = { usagers: 'Niveau global de satisfaction des usagers en cours de séjour par domaine, ' + HZ + ' en ' + Y + '.', personnel: 'Niveau global de satisfaction des usagers professionnels par domaine, ' + HZ + ' en ' + Y, communaute: 'Présentation des domaines de satisfaction chez les usagers exéatés de l’hôpital de zone de ' + c.nm + ' en ' + Y + '.' };
    var nonSat = {};
    /* v99 : blocs d'un domaine ; réutilisés tels quels pour chaque service (sv = nom du service, '' = analyse globale) */
    function domBlocks(k, t, sp, sv) {
      var SVX = sv ? ', service ' + sv : '';
      t.cats.forEach(function (cn, i) {
        var items = (t.all.items[cn] || []), ih = sp ? (t.hospitalise.items[cn] || []) : [], ia = sp ? (t.ambulatoire.items[cn] || []) : [], sc = t.all.cats[cn];
        M.p(b(dtitle(k, i, cn)));
        M.p(leadSentence(k, i, cn, sc, sp ? t.hospitalise.cats[cn] : null, sp ? t.ambulatoire.cats[cn] : null, items, sp));
        if (items.length > 1) {
          var rows = items.map(function (it, j) { var line = [it.t || lab(it.c)]; if (sp) line.push(NA(ih[j] ? ih[j].s : null), NA(ia[j] ? ia[j].s : null)); line.push(f1(it.s)); return line; });
          rows.push([cn].concat(sp ? [NA(t.hospitalise.cats[cn]), NA(t.ambulatoire.cats[cn])] : [], [f1(sc)]));
          var cap1 = okNames(k) ? DCAP[k][i] : 'sur « ' + cn + ' »';
          M.table('Répartition ' + WHO[k] + ' selon leur satisfaction ' + cap1 + ', ' + HZ + ' en ' + Y + SVX, [k === 'usagers' ? 'Client' : k === 'personnel' ? 'Personnel' : 'Usagers exéatés'].concat(sp ? ['Hospitalisés', 'Ambulatoire'] : [], ['Moyenne']), rows, { lastBold: true, note: sp ? 'NA : Donnée non prise en compte' : '' });
        }
        if (k === 'usagers' && root.RapportVerb) {
          var dTx = root.RapportVerb.split(t.texts).neg;
          var dTh = root.RapportVerb.inDomain(root.RapportVerb.analyse(dTx, 'neg', { max: 40 }), cn).slice(0, 6);
          if (dTh.length) { M.p(b('Ce qu’ils n’ont pas aimé vis-à-vis de ' + dtitle(k, i, cn).toLowerCase().replace(/^l’|^le |^la /, ''))); M.table('Motifs d’insatisfaction : ' + cn.toLowerCase() + ', ' + HZ + ' en ' + Y + SVX, root.RapportVerb.HEAD, root.RapportVerb.rowsM(dTh), {}); }
        }
        var TT = k === 'usagers' && i === 0 && !sv && root.CroisesHop && root.CroisesHop.tenues(u.tenues);
        if (TT) {
          M.p('Une répartition selon la tenue des agents qui auraient irrité les patients par leurs propos ou manières et selon leur service nous permet d’avoir les informations ci-dessous. Au total, ' + TT.n + ' tenues ont été citées. Le service le plus concerné est « ' + TT.services[0] + ' ».');
          M.table('Répartition des tenues des agents qui ont irrité par les propos ou manières selon le service, ' + HZ + ' en ' + Y, TT.head, TT.rows.concat([TT.total]), { lastBold: true });
        }
      });
    }
    /* v99 : analyse par service des usagers (case « Analyse par service » cochée par l'administrateur) */
    function serviceBlocks(t, PS) {
      var S = PS.services.filter(function (x) { return x.t && x.t.n; });
      if (!S.length) return;
      var sc = function (x) { return isNum(x.t.all.o) ? x.t.all.o : -1; };
      var ord = S.slice().sort(function (x, z) { return sc(z) - sc(x); }), hi = ord[0], lo = ord[ord.length - 1];
      M.h(4, 'Satisfaction des usagers selon le service consulté');
      M.p('Pour ce rapport, la satisfaction des usagers en cours de séjour est analysée service par service (service consulté, indiqué par chaque usager). ' + nw(S.length) + ' service' + (S.length > 1 ? 's comptent' : ' compte') + ' au moins ' + PS.min + ' usagers enquêtés : ' + B.listFr(S.map(function (x) { return x.nom + ' (' + x.n + ')'; })) + '.' + (ord.length > 1 ? ' Le service le mieux évalué est ' + b(hi.nom) + ' (' + b(pc(hi.t.all.o)) + ') et le moins bien évalué est ' + b(lo.nom) + ' (' + b(pc(lo.t.all.o)) + ').' : ''));
      if (PS.exclus && PS.exclus.length) M.p('Les services suivants comptent moins de ' + PS.min + ' usagers enquêtés et ne sont pas analysés séparément ; leurs réponses restent comptées dans l’analyse globale : ' + B.listFr(PS.exclus.map(function (x) { return x.nom + ' (' + x.n + ')'; })) + '.');
      if (PS.sansService) M.p(PS.sansService + ' usager' + (PS.sansService > 1 ? 's n’ont' : ' n’a') + ' pas indiqué le service consulté : ' + (PS.sansService > 1 ? 'leurs réponses sont' : 'sa réponse est') + ' comptée' + (PS.sansService > 1 ? 's' : '') + ' dans l’analyse globale uniquement.');
      var pages = Math.ceil(ord.length / 6);
      for (var a = 0; a < ord.length; a += 6) {
        var ch = ord.slice(a, a + 6), rows = t.cats.map(function (cn, i) { return [dtitle('usagers', i, cn)].concat(ch.map(function (x) { return f1(x.t.all.cats[cn]); })); });
        rows.push(['Taux global de satisfaction'].concat(ch.map(function (x) { return f1(x.t.all.o); })));
        rows.push(['Usagers enquêtés (n)'].concat(ch.map(function (x) { return String(x.n); })));
        M.table('Niveau de satisfaction des usagers par domaine et par service, ' + HZ + ' en ' + Y + (pages > 1 ? ' (' + (a / 6 + 1) + '/' + pages + ')' : ''), ['Domaine'].concat(ch.map(function (x) { return x.nom; })), rows, { boldRows: [rows.length - 2] });
      }
      if (ord.length > 1) M.chart('Taux global de satisfaction des usagers selon le service consulté, ' + HZ + ' en ' + Y + '.', { kind: 'bar', labels: ord.map(function (x) { return x.nom; }), values: ord.map(function (x) { return x.t.all.o; }), mean: t.all.o, meanLabel: 'moyenne de l’hôpital', name: 'Score (%)' });
      S.forEach(function (sv) {
        var st = sv.t, sps = !!(st.hospitalise && st.hospitalise.n && st.ambulatoire && st.ambulatoire.n);
        M.h(4, 'Service : ' + sv.nom + ' (n = ' + sv.n + ')');
        M.p('Dans le service « ' + sv.nom + ' », ' + sv.n + ' usagers ont été enquêtés' + (sps ? ' (' + st.hospitalise.n + ' hospitalisés ou parents contre ' + st.ambulatoire.n + ' ambulatoires)' : '') + '. Le taux global de satisfaction y est de ' + b(pc(st.all.o)) + ' (' + b(B.qual(st.all.o)) + ').');
        domBlocks('usagers', st, sps, sv.nom);
        var dnS = []; st.cats.forEach(function (n, i) { var s2 = st.all.cats[n]; if (isNum(s2) && s2 < st.all.o) dnS.push({ n: n, i: i, s: s2 }); });
        M.p(globalSentence('usagers', st, dnS));
        M.chart('Niveau de satisfaction par domaine, service ' + sv.nom + ', ' + HZ + ' en ' + Y + '.', { kind: 'bar', labels: st.cats.map(function (n, i) { return dtitle('usagers', i, n); }), values: st.cats.map(function (n) { return st.all.cats[n]; }), mean: st.all.o, meanLabel: 'moyenne du service', name: 'Score (%)' });
      });
      var TT0 = root.CroisesHop && root.CroisesHop.tenues(u.tenues);
      if (TT0) {
        M.p('Une répartition selon la tenue des agents qui auraient irrité les patients par leurs propos ou manières et selon leur service nous permet d’avoir les informations ci-dessous. Au total, ' + TT0.n + ' tenues ont été citées. Le service le plus concerné est « ' + TT0.services[0] + ' ».');
        M.table('Répartition des tenues des agents qui ont irrité par les propos ou manières selon le service, ' + HZ + ' en ' + Y, TT0.head, TT0.rows.concat([TT0.total]), { lastBold: true });
      }
    }
    ['usagers', 'personnel', 'communaute'].forEach(function (k) {
      var t = ci[k]; if (!t || !t.n) return;
      M.h(3, secH[k]);
      var sp = k === 'usagers' && split;
      var PS = k === 'usagers' && P.parService && t.parService && t.parService.services && t.parService.services.length ? t.parService : null;
      if (PS) serviceBlocks(t, PS); else domBlocks(k, t, sp, '');
      var dn = [], up = [];
      t.cats.forEach(function (n, i) { var s = t.all.cats[n]; if (!isNum(s)) return; (s >= t.all.o ? up : dn).push({ n: n, i: i, s: s }); });
      nonSat[k] = dn;
      M.h(3, glH[k]);
      M.p(globalSentence(k, t, dn));
      M.chart(figCap[k], { kind: 'bar', labels: t.cats.map(function (n, i) { return dtitle(k, i, n); }), values: t.cats.map(function (n) { return t.all.cats[n]; }), mean: t.all.o, meanLabel: 'moyenne', name: 'Score (%)' });
    });
    /* --- comparaison usagers en cours de séjour / exéatés (test t de Welch par domaine) --- */
    var U1 = ci.usagers, C1 = ci.communaute;
    if (U1 && U1.n && C1 && C1.n && okNames('usagers') && okNames('communaute')) {
      M.h(3, 'Comparaison des domaines évalués entre usagers en cours de séjour et usagers exéatés');
      var cmpR = U1.cats.map(function (n, i) {
        var cn = C1.cats[i], su = U1.all.cats[n], sc2 = C1.all.cats[cn], du = (U1.all.dom || {})[n], dc2 = (C1.all.dom || {})[cn];
        var p = du && dc2 ? welchP(du.n, du.m, du.v, dc2.n, dc2.m, dc2.v) : null;
        return { i: i, a: DART.usagers[i].replace(/^l'(.)/, function (m0, x) { return "l'" + x.toLowerCase(); }).replace(/^(la|le) (.)/, function (m0, y, x) { return y + ' ' + x.toLowerCase(); }), su: su, sc: sc2, p: p, sig: p !== null ? p < 0.05 : (isNum(su) && isNum(sc2) && Math.abs(su - sc2) >= 5) };
      }).filter(function (x) { return isNum(x.su) && isNum(x.sc); });
      var hu = cmpR.filter(function (x) { return x.sig && x.su > x.sc; }), hc = cmpR.filter(function (x) { return x.sig && x.sc > x.su; }), ns = cmpR.filter(function (x) { return !x.sig; });
      var fm = function (x, pu) { return x.a + ' (' + pc(pu ? x.su : x.sc) + ' contre ' + pc(pu ? x.sc : x.su) + ')'; };
      M.p('L’analyse des niveaux de satisfaction entre les usagers en cours de séjour et ceux exéatés révèle des variations parfois marquées selon les domaines évalués. ' + (hu.length ? 'Les usagers en cours de séjour se montrent plus satisfaits en matière de ' + B.listFr(hu.map(function (x) { return fm(x, true); })) : '') + (hu.length && hc.length ? ', tandis que les exéatés expriment une meilleure perception de ' : (hc.length ? 'Les exéatés expriment une meilleure perception de ' : '')) + (hc.length ? B.listFr(hc.map(function (x) { return fm(x, false); })) : '') + (hu.length || hc.length ? '. ' : '') + (ns.length ? 'En revanche, les niveaux de satisfaction concernant ' + B.listFr(ns.map(function (x) { return x.a; })) + ' sont proches entre les deux groupes.' : ''));
      var sg = cmpR.filter(function (x) { return x.sig; }), hasP = cmpR.some(function (x) { return x.p !== null; });
      var pf = function (p) { return p === null ? '' : (p < 0.001 ? 'p < 0,001' : 'p = ' + f1(Math.round(p * 100) / 100).replace(/^(\d+),0$/, '$1,00').replace(/^(\d),(\d)$/, '$1,$2' + '0')); };
      M.p('Les tests statistiques (test t de Student pour échantillons indépendants à variances inégales) réalisés sur les ' + nw(cmpR.length) + ' domaines ont révélé ' + (sg.length ? 'une différence significative entre les deux groupes pour ' + nw(sg.length) + ' domaine' + (sg.length > 1 ? 's' : '') + ' (' + B.listFr(sg.map(function (x) { return x.a; })) + ' ; p < 0,05)' : 'aucune différence significative entre les deux groupes') + '. ' + (ns.length ? 'Aucune différence significative n’a été observée pour ' + B.listFr(ns.map(function (x) { return x.a + (x.p !== null ? ' (' + pf(x.p) + ')' : ''); })) + '. ' : '') + (hasP ? '' : '(Test non calculable : effectifs insuffisants ; écart de 5 points retenu comme repère.) ') + 'Les écarts significatifs traduisent des expériences différenciées selon le moment du parcours.');
      if (root.RapportVerb) {
        var allTx = []; ['usagers', 'communaute'].forEach(function (kk) { allTx = allTx.concat(root.RapportVerb.split(ci[kk] && ci[kk].texts).neg); });
        var thm = root.RapportVerb.analyse(allTx, 'neg', { max: 40 }).filter(function (x) { return x.motif && !/^Autres/.test(x.motif); }).slice(0, 4);
        if (thm.length) M.p('Par ailleurs, l’analyse qualitative des verbatims confirme que certains domaines méritent une attention particulière, notamment : ' + B.listFr(thm.map(function (x) { return x.motif.toLowerCase(); })) + '. Ces signaux sont opérationnellement pertinents et doivent être pris en compte dans les actions d’amélioration continue.');
      }
      M.chart('Comparaison des domaines de satisfaction entre patients actuels et communautés environnants l’hôpital de zone ' + c.nm + ' en ' + Y, { kind: 'cluster', labels: U1.cats.map(function (n, i) { return DT.communaute[i] === 'Intimité' ? "Respect de l'intimité" : DT.communaute[i]; }), series: [{ name: 'Usagers en cours de séjour', values: U1.cats.map(function (n) { return U1.all.cats[n]; }) }, { name: 'Usagers exéatés', values: C1.cats.map(function (n) { return C1.all.cats[n]; }) }], unit: ' %', max: 100 });
    }
    /* --- global tous usagers --- */
    var cib = HK.filter(function (k) { return ci[k] && ci[k].n; }).map(function (k) { return { k: k, s: ci[k].all.o }; });
    var sU = ci.usagers ? ci.usagers.all.o : null, sP = ci.personnel ? ci.personnel.all.o : null, sC = ci.communaute ? ci.communaute.all.o : null, sExt = B.mean([sU, sC]);
    M.h(3, 'Evaluation globale de la satisfaction des usagers en ' + Y);
    var seg = [];
    if (ci.usagers && ci.usagers.n) seg.push(nw(nonSat.usagers.length) + ' domaine(s) non satisfait(s) sur ' + nw(ci.usagers.cats.length) + ' chez les usagers en cours de séjour avec un taux de satisfaction de ' + b(pc(sU)));
    if (ci.personnel && ci.personnel.n) seg.push(nw(nonSat.personnel.length) + ' domaine(s) sur ' + nw(ci.personnel.cats.length) + ' chez les usagers professionnels avec un taux de ' + b(pc(sP)));
    if (ci.communaute && ci.communaute.n) seg.push(nw(nonSat.communaute.length) + ' domaine(s) non satisfait(s) sur ' + nw(ci.communaute.cats.length) + ' avec un taux de ' + b(pc(sC)) + ' chez les usagers exéatés');
    M.p('L’évaluation de la satisfaction des usagers du ' + HZ + ' faite en ' + Y + ' a révélé ' + B.listFr(seg) + '. Le niveau global de satisfaction est de ' + b(pc(data.combined)) + ' (' + b(B.qual(data.combined)) + ')' + (isNum(sExt) && ci.usagers && ci.communaute ? ', tandis que la moyenne de satisfaction chez l’ensemble des patients s’établit à ' + b(pc(sExt)) : '') + '.' + (isNum(sP) && isNum(data.combined) ? ' L’analyse montre que les usagers internes affichent un niveau de satisfaction ' + (sP >= data.combined ? 'supérieur' : 'inférieur') + ' à la moyenne' + (isNum(sExt) ? ', tandis que les usagers externes se situent ' + (sExt >= data.combined ? 'au-dessus' : 'légèrement en dessous') : '') + '.' : ''));
    var gl = [], gv = [];
    if (ci.usagers && ci.usagers.n) { gl.push('Usagers en cours de séjour'); gv.push(sU); }
    if (ci.communaute && ci.communaute.n) { gl.push('Usagers exéatés'); gv.push(sC); }
    if (ci.personnel && ci.personnel.n) { gl.push('Usagers professionnels'); gv.push(sP); }
    M.chart('Satisfaction globale des usagers de l’' + HZ + ' en ' + Y + '.', { kind: 'bar', labels: gl, values: gv, mean: data.combined, meanLabel: 'satisfaction globale', name: 'Score (%)' });
    /* --- évolution --- */
    var cols = [];
    (data.manual || []).forEach(function (x) { cols.push({ label: x.label, d: x }); });
    if (cmp && !cmp._fromManual) cols.push({ label: cmp.labels.join(' + '), d: cmp });
    bp.forEach(function (p) { cols.push({ label: p.label, d: p }); });
    var lastLab = bp.length ? bp[bp.length - 1].label : Y;
    M.h(3, 'Comparaison du niveau de satisfaction des usagers' + (cols.length ? ' entre ' + cols[0].label + ' et ' + lastLab : ' dans le temps'));
    if (!cols.length) M.p('Aucune période de référence n’a été sélectionnée pour ce rapport : sélectionnez une période de comparaison (ex. l’année précédente) ou saisissez les années antérieures pour obtenir l’évolution de la satisfaction.');
    else {
      var ex = function (d) { var cb = d.cibles || {}; return B.mean([cb.usagers ? cb.usagers.o : null, cb.communaute ? cb.communaute.o : null]); };
      var inn = function (d) { var cb = d.cibles || {}; return cb.personnel ? cb.personnel.o : null; };
      var allC = cols.map(function (x) { return { label: x.label, ext: ex(x.d), int: inn(x.d), g: x.d.combined }; }).concat([{ label: bp.length ? 'Ensemble' : Y, ext: sExt, int: sP, g: data.combined }]);
      var fi = allC[0], la = allC[allC.length - 1], dz = isNum(la.g) && isNum(fi.g) ? la.g - fi.g : null;
      M.p('Le niveau global de satisfaction passe de ' + b(pc(fi.g)) + ' (' + fi.label + ') à ' + b(pc(la.g)) + ' (' + la.label + '), soit une ' + (isNum(dz) && dz < 0 ? 'baisse' : 'progression') + ' de ' + b(f1(Math.abs(isNum(dz) ? dz : 0)) + ' points') + '. ' + (isNum(la.ext) ? 'La satisfaction des usagers externes est de ' + b(pc(la.ext)) + (isNum(fi.ext) ? ' (contre ' + pc(fi.ext) + ' en ' + fi.label + ')' : '') + ' et celle des usagers internes de ' + b(pc(la.int)) + (isNum(fi.int) ? ' (contre ' + pc(fi.int) + ')' : '') + '.' : ''));
      var evR = [['Usagers internes (personnel)'].concat(allC.map(function (x) { return f1(x.int); }), [delta(la.int, fi.int)]), ['Usagers externes (patients et exéatés)'].concat(allC.map(function (x) { return f1(x.ext); }), [delta(la.ext, fi.ext)]), ['Score global'].concat(allC.map(function (x) { return f1(x.g); }), [delta(la.g, fi.g)])];
      M.table('Evolution des niveaux de satisfaction des usagers internes et externes, ' + HZ, ['Indicateur'].concat(allC.map(function (x) { return x.label + ' (%)'; }), ['Évolution (points)']), evR, { lastBold: true });
      M.chart('Evolution des niveaux de satisfactions des usagers internes et externes entre ' + fi.label + ' et ' + la.label + '.', { kind: 'cluster', labels: allC.map(function (x) { return x.label; }), series: [{ name: 'Usagers internes', values: allC.map(function (x) { return x.int; }) }, { name: 'Usagers externes', values: allC.map(function (x) { return x.ext; }) }, { name: 'Score global', values: allC.map(function (x) { return x.g; }) }], unit: ' %', max: 100 });
    }
    /* --- verbatims (ce qui n'a pas plu / propositions) --- */
    (function () {
      var V = root.RapportVerb; if (!V) return;
      var NAMES = { usagers: ['Ce que les patients n’ont pas aimé', 'Recommandations pour améliorer les services de l’hôpital'], personnel: ['Ce qui frustre le personnel', 'Ce que propose le personnel pour améliorer la satisfaction des usagers'], communaute: ['Perceptions critiques des usagers exéatés sur la gestion hospitalière', 'Ce que proposent les communautés pour améliorer la satisfaction'] };
      ['usagers', 'personnel', 'communaute'].forEach(function (k) {
        var t = ci[k]; if (!t || !t.n) return;
        var sp = V.split(t.texts);
        [[NAMES[k][0], V.parDomaine(sp.neg, 'neg', 4), ['Domaine d’insatisfaction', 'Réponses', 'Motifs cités', 'Verbatims']], [NAMES[k][1], V.parDomaine(sp.sug, 'sug', 4), ['Domaine concerné', 'Réponses', 'Propositions', 'Verbatims']]].forEach(function (x) {
          if (!x[1].length) M.p(b(x[0]));
          if (x[1].length) M.table(x[0] + ', ' + HZ + ' en ' + Y, x[2], x[1].map(function (g) { return [g.domaine, String(g.n), V.motifsTexte(g), V.enumerer(g.verbatims)]; }), {});
          else M.p('Aucune réponse exploitable n’a été recueillie sur ce point.');
        });
      });
    })();
    /* --- autres paramètres --- */
    M.h(2, 'Autres paramètres');
    if (u && u.n && u.autres) {
      var AA = u.autres;
      M.h(3, 'Les pratiques parallèles');
      M.p('Pour ce qui concerne les pratiques parallèles de vente illicite de produits, détournement de malades, sollicitation de cadeaux, les résultats sont présentés dans les tableaux ci-dessous.');
      var PR = [['AA1', 'Patient ayant subi la pratique de vente illicite de médicament', 'Vente illicite de médicament'], ['AA2', 'Détournement des malades', 'Détournement des malades'], ['AA3', 'Sollicitation de cadeaux', 'Sollicitation de cadeaux']], prr = [], prb = [];
      PR.forEach(function (x) {
        var o = AA[x[0]] || {}, t0 = sumVals(o); if (!t0) return;
        prb.push(prr.length); prr.push([x[1], '', '']);
        ['Non', 'Oui', 'Ne sait pas'].forEach(function (lv) { var n0 = 0; Object.keys(o).forEach(function (kk) { if (kk.toLowerCase() === lv.toLowerCase()) n0 += o[kk]; }); if (n0 || lv !== 'Ne sait pas') prr.push([lv, String(n0), f1(B.pctOf(n0, t0))]); });
      });
      var j4 = AA.AA4 || {}, j4t = sumVals(j4);
      if (j4t) { prb.push(prr.length); prr.push(['Prestation non justifiée', '', '']); prr.push(['Oui', String(cnt(j4, 'Non')), f1(B.pctOf(cnt(j4, 'Non'), j4t))]); prr.push(['Non', String(cnt(j4, 'Oui')), f1(B.pctOf(cnt(j4, 'Oui'), j4t))]); }
      if (prr.length) M.table('Répartition des usagers victimes des pratiques parallèles, ' + HZ + ' en ' + Y, ['', 'Effectif', 'Proportion (%)'], prr, { boldRows: prb });
      var TP = root.CroisesHop && root.CroisesHop.pratiques(u.pratSvc);
      if (TP) {
        M.p('La répartition de ces pratiques dans les différents services identifiés permet de confirmer que les services les plus concernés sont : ' + B.listFr(TP.tetes) + '.');
        M.table('Répartition des Services/Unités selon des pratiques parallèles, ' + HZ + ' en ' + Y, TP.head, TP.rows, {});
      }
      M.h(3, "Adoption de l'hôpital pour les soins");
      var i1 = AA.I1 || {}, i2 = AA.I2 || {}, t1 = sumVals(i1), t2 = sumVals(i2);
      var cmR = ci.communaute && ci.communaute.raisons, cmN = ci.communaute ? ci.communaute.n : 0, autre = cmR ? cnt(cmR, 'J\'ai déjà choisi un autre centre') : 0;
      var ps = pc(B.pctOf(cnt(i1, 'Oui'), t1)), rs2 = pc(B.pctOf(cnt(i2, 'Oui'), t2));
      M.p('Chez les usagers en séjour, ' + b(ps) + ' déclarent vouloir adopter le centre pour leurs soins, et ' + b(rs2) + ' sont prêts à le recommander à d’autres.' + (cnt(i1, 'Ne sait pas') || cnt(i2, 'Ne sait pas') ? ' Toutefois, les taux d’indécision restent élevés : ' + pc(B.pctOf(cnt(i1, 'Ne sait pas'), t1)) + ' ne savent pas s’ils adopteront le centre, et ' + pc(B.pctOf(cnt(i2, 'Ne sait pas'), t2)) + ' hésitent à le recommander, face aux refus explicites (' + pc(B.pctOf(cnt(i1, 'Non'), t1)) + ' et ' + pc(B.pctOf(cnt(i2, 'Non'), t2)) + ').' : ''));
      if (cmN) M.p('Chez les usagers exéatés, l’adoption est de ' + b(pc(100 - B.pctOf(autre, cmN))) + ' de réponses positives contre ' + pc(B.pctOf(autre, cmN)) + ' de personnes ayant déjà choisi un autre centre.');
      M.h(3, "Raisons du choix de l'hôpital");
      var RS = u.raisons || {}, rkU = Object.keys(RS).sort(function (x, z) { return RS[z] - RS[x]; }), nU = u.n || 1, RC2 = cmR || {}, rkC = Object.keys(RC2).sort(function (x, z) { return RC2[z] - RC2[x]; });
      if (sumVals(RS)) M.p('Chez les usagers en séjour, les raisons les plus citées pour le choix de l’hôpital sont « ' + rkU[0] + ' » (' + b(pc(B.pctOf(RS[rkU[0]], nU))) + ')' + (rkU[1] ? ', « ' + rkU[1] + ' » (' + pc(B.pctOf(RS[rkU[1]], nU)) + ')' : '') + '.' + (sumVals(RC2) ? ' Chez les usagers exéatés, qui s’expriment sur les raisons pour lesquelles ils reviendraient, ce sont « ' + rkC[0] + ' » (' + b(pc(B.pctOf(RC2[rkC[0]], cmN))) + ')' + (rkC[1] ? ' et « ' + rkC[1] + ' » (' + pc(B.pctOf(RC2[rkC[1]], cmN)) + ')' : '') + ' qui dominent.' : ''));
      var rr = [], rb = [];
      if (sumVals(RS)) { rb.push(rr.length); rr.push(['Raisons du choix du centre chez les usagers en séjour', '', '']); ['Réputation', 'Proximité', 'Coût / Tarifs pratiqués', 'Recommandation/Relation', 'Cas référé'].forEach(function (kk) { rr.push([kk, String(RS[kk] || 0), f1(B.pctOf(RS[kk] || 0, nU))]); }); }
      if (sumVals(RC2)) { rb.push(rr.length); rr.push(['Raisons de retour éventuel chez les usagers exéatés (% des usagers exéatés)', '', '']); ['Qualité des prestations', 'Proximité', 'Coût / Tarifs pratiqués', 'Cas référé', 'J\'ai déjà choisi un autre centre'].forEach(function (kk) { rr.push([kk, String(RC2[kk] || 0), f1(B.pctOf(RC2[kk] || 0, cmN))]); }); }
      if (rr.length) M.table("Répartition des usagers en fonction des raisons du choix ou d'adoption de l'Hôpital", ['', 'Effectif', 'Proportion (%)'], rr, { boldRows: rb });
    }
    /* --- recommandations, conclusion, annexes --- */
    B.extraFigs(M, P, 'resultats');
    var recos = hospRecos(c);
    M.h(1, 'Recommandations');
    groupesRecos(recos).forEach(function (g) { if (g.qui) M.p(b(g.qui)); M.bullets(g.items); });
    M.h(1, 'Conclusion', { noNum: true });
    if (P.conclusionTexte) String(P.conclusionTexte).split(/\n+/).forEach(function (x) { M.p(x); });
    else M.p("L'évaluation conduite à l'" + HZ + ' (' + c.periode + ') révèle un niveau de satisfaction global ' + b(B.qual(data.combined)) + ' (' + b(pc(data.combined)) + '), avec ' + B.listFr(cib.map(function (x) { return HDE[x.k] + ' (' + b(pc(x.s)) + ')'; })) + (cmp && isNum(cmp.combined) ? '. Par rapport à ' + cmp.labels.join(' + ') + ' (' + pc(cmp.combined) + '), le niveau de satisfaction est ' + (data.combined >= cmp.combined ? 'en progression' : 'en baisse') : '') + '. Les efforts doivent porter en priorité sur les domaines les moins bien notés.');
    M.h(1, 'ANNEXES', { noNum: true });
    B.extraFigs(M, P, 'annexes');
    M.p('Critères de validation : domaines de satisfaction et questions de l’enquête.');
    HK.forEach(function (k) {
      var t = ci[k]; if (!t || !t.cats) return;
      var rows = []; t.cats.forEach(function (cn) { (t.all.items[cn] || []).forEach(function (it, j) { rows.push([j === 0 ? cn : '', it.t || lab(it.c)]); }); });
      if (rows.length) M.table('Critères de validation des domaines de satisfaction ' + CAPW[k] + ', ' + HZ + ' en ' + Y, ['Domaine', 'Question'], rows, {});
    });
    var resume = hospResume(c, cib, cmp);
    var meta = hospMeta(c, P, data);
    fixTout(c, M.blocks); fixTout(c, meta); fixTout(c, resume);
    return { model: M, ctx: c, meta: meta, recos: recos, resume: resume, motsCles: c.fix('Évaluation, satisfaction, hôpital de zone, ' + HZ) };
  }
  function lowDomain(ci, k) { var t = ci[k]; if (!t || !t.cats) return null; var a = t.cats.map(function (n) { return { n: n, s: t.all.cats[n] }; }).filter(function (x) { return isNum(x.s); }).sort(function (x, z) { return x.s - z.s; }); return a[0] || null; }
  function hospResume(c, cib, cmp) {
    var data = c.data, ci = c.ci, nm = c.nm, HZ = c.HZ, srt = cib.slice().sort(function (a, z) { return z.s - a.s; }), low = srt[srt.length - 1], ld = low ? lowDomain(ci, low.k) : null;
    return [
      { label: 'Introduction', text: "La satisfaction en milieu de soins est définie comme la réaction de l'individu aux évènements marquants son contact avec les services de soins. Soucieux du niveau de satisfaction de ses usagers afin de l’améliorer, l’Hôpital de Zone de " + nm + " s'est inscrit dans une démarche d'évaluation de la satisfaction des usagers et des prestataires." },
      { label: 'Objectifs', text: "Déterminer le niveau de satisfaction des usagers (hospitalisés, ambulatoires et des communautés environnantes) sur les prestations de soins à l’" + HZ + ", déterminer les domaines d’insatisfaction des usagers, analyser les variations de satisfaction dans le temps et proposer des approches d’amélioration." },
      { label: 'Méthodes', text: "Étude transversale descriptive et comparative menée à l’" + HZ + ' (' + c.periode + ') auprès de ' + b(B.fN(c.total)) + ' personnes : ' + HK.map(function (k) { return B.fN(c.n[k]) + ' ' + ({ usagers: 'usagers', personnel: 'membres du personnel', communaute: 'personnes de la communauté' })[k]; }).join(', ') + '. Les scores sont calculés par domaine de satisfaction à partir des réponses cotées de 0 à 1.' },
      { label: 'Résultats', text: 'Le niveau global de satisfaction de l’' + HZ + ' est de ' + b(pc(data.combined)) + ' (' + b(B.qual(data.combined)) + ')' + (cmp ? ', ' + (data.combined >= cmp.combined ? 'en progression' : 'en baisse') + ' par rapport à ' + cmp.labels.join(' + ') + ' (' + pc(cmp.combined) + ')' : '') + '. ' + srt.map(function (x) { return 'Satisfaction ' + HDE[x.k] + ' : ' + b(pc(x.s)); }).join(' ; ') + '.' + (ld ? ' Le domaine le moins bien noté ' + HDE[low.k] + ' est « ' + ld.n + ' » (' + pc(ld.s) + ').' : '') },
      { label: 'Conclusion', text: 'L’évaluation révèle un niveau de satisfaction ' + b(B.qual(data.combined)) + ' à l’' + HZ + '. ' + (low ? 'La satisfaction ' + HDE[low.k] + ' est la plus faible et appelle des actions d’amélioration prioritaires' + (ld ? ', en particulier sur « ' + ld.n + ' »' : '') + '.' : '') }
    ];
  }
  function commanditaire(c, P) {
    var v = String(P.commanditaire || '').replace(/^\s*commandité[e]?\s+par\s*:?\s*/i, '').trim();
    if (!v || /^administration\s+(?:de\s+l['’]\s*|du\s+|de\s+la\s+|de\s+)?(?:hôpital|hopital|hz|chd|chud|cht|centre|cs)(?![a-zà-ÿ])/i.test(v))
      return c.fix('Administration de l’' + (c.type === 'autre' ? c.nm : 'Hôpital de zone de ' + c.nm)).replace(/l’(?=Clinique|Polyclinique)/, 'la ');
    return c.fix(v);
  }
  function hospMeta(c, P, data) {
    var dd = data.generatedAt ? new Date(data.generatedAt) : new Date(), zoneTxt = c.zone === c.nm && !(P.nomZoneSanitaire || P.zone) ? '' : c.zone.toUpperCase();
    var mo = MOIS[dd.getMonth()]; mo = mo.charAt(0).toUpperCase() + mo.slice(1);
    return { kind: 'hopital', title: 'ÉVALUATION DE LA SATISFACTION DES CLIENTS — ' + c.NAME, sub: 'Édition ' + c.edition + ' — ' + c.periode, edition: c.edition, consultant: P.consultant || 'Ets MOUREDE & Associés', commanditaire: commanditaire(c, P), presentateur: P.presentateur || 'Équipe de Consultants', draft: P.statut !== 'final', generatedAt: data.generatedAt, structure: c.name, scope: 'hopital', logo: P.logo || '', fontSz: 26,
      photo: P.photo || '',
      cover: { hopital: true, ligne1: zoneTxt ? 'ZONE SANITAIRE ' + zoneTxt : '', ligne2: 'HÔPITAL DE ZONE DE ' + c.nm.toUpperCase(), titre: 'Évaluation de la satisfaction des clients de l’hôpital de zone de ' + c.nm + (zoneTxt ? ' (' + zoneTxt.toLowerCase().replace(/(^|[\s-])([a-zàâçéèêëîïôûùüÿœ])/g, function (_, a, l) { return a + l.toUpperCase(); }).replace(/\b(Ii|Iii|Iv|Vi|Vii|Viii|Ix|Xi|V|X)\b/g, function (r) { return r.toUpperCase(); }) + ')' : ''), realisePar: 'Réalisée par l’' + (P.consultant || 'Ets MOUREDE & Associés'), commanditePar: 'Commanditée par :', commanditaire: commanditaire(c, P), date: 'Réalisation : ' + (P.dateRapport || (mo + ' ' + dd.getFullYear())) } };
  }
  /* Recommandations (v125) : une liste sans destinataire. Chacune regroupe, pour un même thème, les améliorations
   * attendues au vu des plaintes, des propositions des usagers et des domaines les moins satisfaisants. */
  var THEMES = [
    { t: 'Améliorer l’accueil et la relation avec les usagers', d: /accueil/, v: ['accueil'],
      m: { 'Cris et propos blessants des sages-femmes': 'en mettant fin aux cris à la maternité', 'Paroles blessantes et manque de respect': 'en exigeant de chaque agent un langage respectueux', 'Mauvais accueil': 'en formant les agents à l’accueil des usagers', 'Négligence et indifférence du personnel': 'en assurant des passages réguliers auprès des patients et une réponse rapide à leurs appels', 'Usage du téléphone portable pendant le service': 'en encadrant l’usage du téléphone personnel pendant le service', 'Traitement de faveur accordé à certains patients': 'en traitant tous les patients sur un pied d’égalité' },
      p: { 'Améliorer l’accueil et le comportement des agents': 'en suivant les plaintes sur le comportement des agents' },
      base: ['en désignant des agents chargés d’accueillir et d’orienter les usagers', 'en recueillant et en traitant régulièrement les plaintes'] },
    { t: 'Réduire les délais d’attente', d: /rapidit|intensit|attente/, v: ['rapidit|intensit'],
      m: { 'File d’attente trop longue': 'en instaurant un ordre de passage visible qui réserve la priorité aux urgences', 'Attente excessive et lenteur': 'en faisant respecter les horaires de consultation et de soins', 'Retard des résultats d’analyses': 'en accélérant la remise des résultats d’examens' },
      p: { 'Réduire les files d’attente et augmenter caisses et points de pharmacie': 'en renforçant les caisses et les points de pharmacie aux heures d’affluence' },
      base: ['en simplifiant le circuit du patient', 'en suivant périodiquement les temps d’attente dans chaque service'] },
    { t: 'Renforcer la continuité et la qualité de la prise en charge', d: /prise en charge|soin|efficacit/, v: ['prise en charge', 'efficac'],
      m: { 'Insuffisance de personnel': 'en recrutant le personnel qualifié qui manque', 'Absence ou retard des médecins et spécialistes': 'en garantissant la présence des médecins spécialistes à toute heure', 'Patient retenu malgré la guérison ou l’indigence': 'en réglant sans délai la situation des patients guéris ou démunis retenus à l’hôpital' },
      p: { 'Recruter du personnel qualifié': 'en recrutant le personnel qualifié qui manque', 'Doter l’hôpital en équipements et matériel': 'en dotant les services des équipements nécessaires' },
      base: ['en organisant le suivi quotidien des patients hospitalisés', 'en analysant régulièrement les cas de retard ou d’échec de prise en charge'] },
    { t: 'Mieux informer les patients et leurs accompagnants', d: /information|communication/, v: ['information'],
      m: { 'Manque d’information et de communication': 'en donnant à chaque patient des explications claires dans sa langue' },
      p: { 'Informer et orienter les usagers': 'en améliorant la signalisation et l’orientation dans l’hôpital' },
      base: ['en affichant clairement les circuits, les horaires et les tarifs', 'en laissant au patient le temps de poser ses questions'] },
    { t: 'Garantir l’intimité et la confidentialité', d: /intimit|confidential/, v: ['intimit'],
      m: { 'Manque d’intimité et de confidentialité': 'en équipant les salles de paravents ou de rideaux' },
      p: {}, base: ['en limitant la présence de tiers pendant les examens et les soins', 'en préservant le secret des informations médicales'] },
    { t: 'Assurer la disponibilité des médicaments et des produits', d: /produit|medicament/, v: ['produits'],
      m: { 'Médicaments et produits indisponibles': 'en prévenant les ruptures par un suivi régulier des stocks et des commandes anticipées', 'Ordonnances répétées et produits non utilisés': 'en contrôlant les prescriptions et en restituant les produits non utilisés' },
      p: { 'Assurer la disponibilité des médicaments': 'en rendant les produits essentiels accessibles à toute heure à la pharmacie' },
      base: ['en informant les prescripteurs des produits en rupture'] },
    { t: 'Rendre les coûts des soins plus accessibles et transparents', d: /cout|tarif/, v: ['co[uû]t'],
      m: { 'Coût élevé des médicaments et des actes': 'en réexaminant les tarifs jugés élevés', 'Écart entre le montant payé et le reçu / problème de monnaie': 'en délivrant un reçu conforme pour tout paiement et en veillant au rendu de la monnaie' },
      p: { 'Réduire les coûts et aider les patients démunis': 'en facilitant la prise en charge des patients démunis' },
      base: ['en affichant les tarifs à chaque point de paiement'] },
    { t: 'Améliorer le cadre et les conditions de séjour', d: /environn|sejour|hygien/, v: ['environn'],
      m: { 'Manque d’eau et toilettes insuffisantes ou sales': 'en garantissant l’eau dans des toilettes propres en nombre suffisant', 'Manque de propreté et d’hygiène': 'en renforçant le nettoyage des salles et de la cour', 'Insuffisance de lits, matelas et places': 'en augmentant les lits, les matelas et la literie', 'Absence de sièges ou de bancs d’attente': 'en installant des sièges dans les espaces d’attente', 'Chaleur, ventilateurs en panne et moustiques': 'en protégeant les patients contre la chaleur comme contre les moustiques', 'Gardiennage payant et sécurité perturbant le repos': 'en réorganisant le gardiennage et la sécurité pour préserver le repos des patients' },
      p: { 'Augmenter les lits, la literie et les places d’attente': 'en aménageant davantage de places d’hospitalisation et d’attente', 'Améliorer l’eau, l’hygiène et l’entretien des toilettes': 'en contrôlant chaque jour l’entretien des toilettes' },
      base: ['en établissant un planning d’entretien contrôlé des locaux', 'en programmant la réparation des installations défectueuses'] }
  ];
  var THEMES_P = [
    { t: 'Améliorer les conditions de travail du personnel', d: /condition|competence|collegue/,
      m: { 'Surcharge de travail et stress': 'en répartissant équitablement la charge de travail', 'Repos, congés et gardes non respectés': 'en respectant les repos, les congés et les tours de garde', 'Manque de matériel et d’équipements': 'en mettant à disposition le matériel de travail nécessaire', 'Insécurité et agressivité des gardes-malades': 'en protégeant les agents contre les agressions' },
      p: { 'Respecter les repos, gardes et conditions de travail': 'en planifiant les gardes à l’avance', 'Renforcer la formation et l’encadrement': 'en organisant la formation continue et l’encadrement des agents' },
      base: ['en dotant les services du matériel essentiel', 'en planifiant la formation continue des agents'] },
    { t: 'Renforcer la motivation du personnel et le dialogue interne', d: /motivation|information|communication|gestion/,
      m: { 'Insuffisance des salaires, primes et retards de paiement': 'en payant les primes à date fixe selon des critères connus', 'Manque de reconnaissance et d’encouragement': 'en valorisant les efforts et les bonnes pratiques', 'Menaces, sanctions et communication jugée violente': 'en instaurant une communication respectueuse entre responsables et agents', 'Précarité et inégalités entre catégories d’agents': 'en traitant équitablement les différentes catégories d’agents', 'Décisions prises sans associer le personnel': 'en associant le personnel aux décisions qui le concernent' },
      p: { 'Augmenter les salaires, primes et motivations': 'en revoyant le dispositif de motivation selon les ressources disponibles' },
      base: ['en tenant des réunions de service régulières avec restitution de la gestion'] }
  ];
  function sansAcc(x) { return String(x || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase(); }
  /* recommandations automatiques d'une ancienne version restées dans le champ de saisie : on les régénère */
  var ANCIENNE = /^\s*(Priorité \d|Améliorer le domaine «|Suivi : traduire|Partager les résultats avec les services|Reconduire l’évaluation|(À la Direction (de l’hôpital|du CHD)|Aux chefs de service et aux surveillants|Au responsable de la pharmacie|Au personnel de santé) : )/;
  function phrase(titre, l) { return titre + ' ' + (l.length > 1 ? l.slice(0, -1).join(', ') + ' et ' + l[l.length - 1] : l[0]) + '.'; }
  function hospRecos(c) {
    if (c.P.recos && c.P.recos.length && !c.P.recos.every(function (r) { return ANCIENNE.test(r); })) return c.P.recos;
    var ci = c.ci, V = root.RapportVerb, plaintes = {}, props = {}, domaines = [];
    HK.forEach(function (k) {
      var t = ci[k]; if (!t || !t.n) return;
      t.cats.forEach(function (n) { var s = t.all.cats[n]; if (isNum(s)) domaines.push({ n: sansAcc(n), s: s, bas: s < t.all.o, p: k === 'personnel' }); });
      if (!V) return;
      var sp = V.split(t.texts);
      [[sp.neg, 'neg', plaintes], [sp.sug, 'sug', props]].forEach(function (x) { V.analyse(x[0], x[1], { max: 99 }).forEach(function (m) { x[2][m.motif] = (x[2][m.motif] || 0) + m.n; }); });
    });
    var out = [];
    [[THEMES, false], [THEMES_P, true]].forEach(function (g) {
      g[0].map(function (th) {
        var bas = domaines.filter(function (d) { return d.p === g[1] && d.bas && th.d.test(d.n); }), dits = [], poids = 0;
        [[th.m, plaintes], [th.p, props]].forEach(function (x) { Object.keys(x[0]).forEach(function (nom) { var n = x[1][nom]; if (n) { dits.push({ txt: x[0][nom], n: n }); poids += n; } }); });
        if (!dits.length && !bas.length) return null;
        var l = dits.sort(function (a, z) { return z.n - a.n; }).map(function (x) { return x.txt; }).filter(function (x, i, t) { return t.indexOf(x) === i; });
        if (bas.length || l.length < 2) th.base.forEach(function (x) { if (l.length < 3 && l.indexOf(x) < 0) l.push(x); });
        return { txt: phrase(th.t, l.slice(0, 4)), bas: bas.length ? Math.min.apply(null, bas.map(function (d) { return d.s; })) : 101, poids: poids };
      }).filter(Boolean).sort(function (a, z) { return a.bas - z.bas || z.poids - a.poids; }).forEach(function (r) { out.push(c.fix(r.txt)); });
    });
    out.push('Mettre en œuvre ces recommandations à travers un plan d’action daté, avec des responsables désignés, un suivi trimestriel et une nouvelle enquête de satisfaction pour mesurer les progrès.');
    return out;
  }
  root.RapportHosp = { groupes: groupesRecos, welchP: welchP, build: buildHosp, ctx: ctx, recoList: function (data, P) { return hospRecos(ctx(data, P)); }, HK: HK, HL: HL };
})(typeof window !== 'undefined' ? window : globalThis);
/* ===== Graphiques (canvas), aperçu HTML et export Word ===== */
(function (root) {
  'use strict';
  var B = root.RapportBase, f1 = B.f1, isNum = B.isNum;
  var PAL = ['0F4C81', 'F59E0B', '2E9E5B', 'C0392B', '7C3AED', '0891B2'];

  /* numérotation des titres : 1, 1.1, 1.1.1 (les titres « noNum » ne sont pas numérotés) */
  function numberize(blocks) {
    var a = 0, b2 = 0, c2 = 0;
    blocks.forEach(function (x) {
      if (x.t === 'h1') { if (x.noNum) { x.num = ''; return; } a++; b2 = 0; c2 = 0; x.num = a + '.'; }
      else if (x.t === 'h2') { if (x.noNum) { x.num = ''; return; } b2++; c2 = 0; x.num = (a || 1) + '.' + b2 + '.'; }
      else if (x.t === 'h3') { if (x.noNum) { x.num = ''; return; } c2++; x.num = (a || 1) + '.' + (b2 || 1) + '.' + c2 + '.'; }
    });
  }
  function richRuns(text, o) {
    var out = [], parts = String(text).split('**');
    parts.forEach(function (s, i) { if (s) out.push({ text: s, bold: i % 2 === 1 }); });
    return out;
  }
  function wrapText(ctx, text, maxW, maxLines) {
    var words = String(text).split(/\s+/), lines = [], cur = '';
    words.forEach(function (w) { var t = cur ? cur + ' ' + w : w; if (ctx.measureText(t).width > maxW && cur) { lines.push(cur); cur = w; } else cur = t; });
    if (cur) lines.push(cur);
    if (lines.length > maxLines) { lines = lines.slice(0, maxLines); lines[maxLines - 1] = lines[maxLines - 1].replace(/.{0,3}$/, '…'); }
    return lines;
  }
  /** Dessine un graphique : bar (vertical/horizontal, couleur selon la moyenne) ou cluster (barres groupées). */
  function drawChart(spec, W) {
    W = W || 900;
    var n = spec.labels.length, horizontal = spec.kind === 'bar' && (spec.horizontal || n > 7), H;
    if (spec.kind === 'cluster') H = 440; else H = horizontal ? Math.max(260, 90 + n * 34) : 420;
    var cv = document.createElement('canvas'), S = 2; cv.width = W * S; cv.height = H * S;
    var g = cv.getContext('2d'); g.scale(S, S); g.fillStyle = '#fff'; g.fillRect(0, 0, W, H);
    g.font = '13px Calibri, Arial, sans-serif'; g.textBaseline = 'middle';
    var pct = spec.unit !== '' && !spec.integer, max = spec.max || (pct ? 100 : Math.max.apply(null, [1].concat(spec.kind === 'cluster' ? [].concat.apply([], spec.series.map(function (s) { return s.values.map(function (v) { return isNum(v) ? v : 0; }); })) : spec.values.map(function (v) { return isNum(v) ? v : 0; }))) * 1.15);
    if (!pct && !spec.max) max = Math.ceil(max);
    var fmt = function (v) { return isNum(v) ? (pct ? f1(v) : String(Math.round(v))) : '—'; };
    function grid(x0, x1, y0, y1, vert) {
      g.strokeStyle = '#e5e7eb'; g.fillStyle = '#6b7280'; g.lineWidth = 1; g.font = '11px Calibri, Arial, sans-serif';
      for (var i = 0; i <= 5; i++) {
        var v = max * i / 5;
        if (vert) { var y = y1 - (y1 - y0) * i / 5; g.beginPath(); g.moveTo(x0, y); g.lineTo(x1, y); g.stroke(); g.textAlign = 'right'; g.fillText(fmt(v), x0 - 6, y); }
        else { var x = x0 + (x1 - x0) * i / 5; g.beginPath(); g.moveTo(x, y0); g.lineTo(x, y1); g.stroke(); g.textAlign = 'center'; g.fillText(fmt(v), x, y1 + 12); }
      }
      g.font = '13px Calibri, Arial, sans-serif';
    }
    if (spec.kind === 'bar' && horizontal) {
      var lw = Math.min(300, W * 0.38), x0 = lw + 10, x1 = W - 60, y0 = 34, y1 = H - 44, bh = (y1 - y0) / n;
      grid(x0, x1, y0, y1, false);
      spec.labels.forEach(function (l, i) {
        var v = spec.values[i], yc = y0 + bh * i + bh / 2, w = isNum(v) ? (x1 - x0) * Math.min(v, max) / max : 0;
        g.fillStyle = '#1f2937'; g.textAlign = 'right'; var lines = wrapText(g, l, lw, 2);
        lines.forEach(function (t, k) { g.fillText(t, lw, yc + (k - (lines.length - 1) / 2) * 14); });
        g.fillStyle = '#' + B.colorFor(v, spec.mean); g.fillRect(x0, yc - bh * 0.32, w, bh * 0.64);
        g.fillStyle = '#1f2937'; g.textAlign = 'left'; g.fillText(isNum(v) ? fmt(v) + (pct ? ' %' : '') : '—', x0 + w + 6, yc);
      });
      if (isNum(spec.mean)) { var mx = x0 + (x1 - x0) * spec.mean / max; g.save(); g.setLineDash([6, 4]); g.strokeStyle = '#0f4c81'; g.lineWidth = 2; g.beginPath(); g.moveTo(mx, y0 - 8); g.lineTo(mx, y1); g.stroke(); g.restore(); g.fillStyle = '#0f4c81'; g.font = 'bold 12px Calibri, Arial, sans-serif'; g.textAlign = 'center'; g.fillText('Moyenne ' + f1(spec.mean) + ' %', Math.min(Math.max(mx, x0 + 50), x1 - 40), 14); }
    } else if (spec.kind === 'bar') {
      var x0 = 50, x1 = W - 20, y0 = 20, y1 = H - 70, bw = (x1 - x0) / n;
      grid(x0, x1, y0, y1, true);
      spec.labels.forEach(function (l, i) {
        var v = spec.values[i], h = isNum(v) ? (y1 - y0) * Math.min(v, max) / max : 0, xc = x0 + bw * i + bw / 2;
        g.fillStyle = '#' + B.colorFor(v, spec.mean); g.fillRect(xc - bw * 0.3, y1 - h, bw * 0.6, h);
        if (isNum(v)) { var tx = fmt(v), tw = g.measureText(tx).width + 8, by = y1 - Math.min(h, 24) - 2 + (h < 26 ? 0 : 0); g.fillStyle = '#fff'; g.fillRect(xc - tw / 2, by, tw, 20); g.strokeStyle = '#000'; g.lineWidth = 0.6; g.strokeRect(xc - tw / 2, by, tw, 20); g.fillStyle = '#000'; g.textAlign = 'center'; g.fillText(tx, xc, by + 10.5); }
        g.fillStyle = '#1f2937'; g.textAlign = 'center';
        wrapText(g, l, bw - 6, 3).forEach(function (t, k) { g.fillText(t, xc, y1 + 16 + k * 14); });
      });
      if (isNum(spec.mean)) {
        var my = y1 - (y1 - y0) * spec.mean / max; g.strokeStyle = '#000'; g.lineWidth = 2.5; g.beginPath(); g.moveTo(x0 + bw * 0.2, my); g.lineTo(x1 - bw * 0.2, my); g.stroke();
        var bx = x1 - bw * 0.5, bwid = 92, bh2 = 44, byy = Math.max(2, my - bh2 - 22);   /* petite bulle ovale « Moyenne : xx,x% » */
        g.fillStyle = '#fff'; g.strokeStyle = '#c00000'; g.lineWidth = 1.5; g.beginPath(); g.ellipse(bx, byy + bh2 / 2, bwid / 2, bh2 / 2, 0, 0, 2 * Math.PI); g.fill(); g.stroke();
        g.beginPath(); g.moveTo(bx - 10, byy + bh2 - 3); g.lineTo(bx, my); g.lineTo(bx + 8, byy + bh2 - 2); g.closePath(); g.fillStyle = '#fff'; g.fill(); g.stroke();
        g.fillStyle = '#fff'; g.fillRect(bx - 12, byy + bh2 - 6, 18, 5);
        g.fillStyle = '#1f4e79'; g.font = 'bold 13px Calibri, Arial, sans-serif'; g.textAlign = 'center'; g.fillText('Moyenne :', bx, byy + bh2 / 2 - 8); g.fillText(f1(spec.mean) + '%', bx, byy + bh2 / 2 + 8); g.font = '13px Calibri, Arial, sans-serif';
      }
    } else {
      var x0 = 50, x1 = W - 20, y0 = 40, y1 = H - 60, gw = (x1 - x0) / n, ns = spec.series.length, bw2 = gw * 0.8 / ns;
      grid(x0, x1, y0, y1, true);
      spec.labels.forEach(function (l, i) {
        var xs = x0 + gw * i + gw * 0.1;
        spec.series.forEach(function (s, k) {
          var v = s.values[i], h = isNum(v) ? (y1 - y0) * Math.min(v, max) / max : 0;
          g.fillStyle = '#' + PAL[k % PAL.length]; g.fillRect(xs + bw2 * k, y1 - h, bw2 - 2, h);
          if (isNum(v)) { g.fillStyle = '#1f2937'; g.textAlign = 'center'; g.font = '11px Calibri, Arial, sans-serif'; g.fillText(fmt(v), xs + bw2 * k + bw2 / 2 - 1, y1 - h - 8); g.font = '13px Calibri, Arial, sans-serif'; }
        });
        g.fillStyle = '#1f2937'; g.textAlign = 'center'; wrapText(g, l, gw - 6, 2).forEach(function (t, k) { g.fillText(t, x0 + gw * i + gw / 2, y1 + 16 + k * 14); });
      });
      var lx = x0; spec.series.forEach(function (s, k) { g.fillStyle = '#' + PAL[k % PAL.length]; g.fillRect(lx, 12, 14, 14); g.fillStyle = '#1f2937'; g.textAlign = 'left'; g.fillText(s.name, lx + 20, 19); lx += g.measureText(s.name).width + 50; });
    }
    if (spec.kind === 'bar' && isNum(spec.mean)) { g.fillStyle = '#' + B.GOOD; g.fillRect(W - 290, H - 22, 10, 10); g.fillStyle = '#6b7280'; g.font = '11px Calibri, Arial, sans-serif'; g.textAlign = 'left'; g.fillText('Domaine satisfait', W - 276, H - 17); g.fillStyle = '#' + B.BAD; g.fillRect(W - 170, H - 22, 10, 10); g.fillStyle = '#6b7280'; g.fillText('Domaine non satisfait', W - 156, H - 17); }
    return cv;
  }
  function chartImage(spec, W) {
    var cv = drawChart(spec, W), url = cv.toDataURL('image/png'), bin = atob(url.split(',')[1]), u = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
    return { data: u, url: url, w: cv.width / 2, h: cv.height / 2 };
  }

  /* ---------- aperçu HTML ---------- */
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function rich(s) { return esc(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>'); }
  function toHtml(res, withCharts) {
    var M = res.model, m = res.meta; numberize(M.blocks);
    var h = ['<div class="rp">'];
    h.push('<div class="cover"><div class="ct">' + esc(m.title) + '</div><div class="cs">' + esc(m.sub) + '</div><div class="cm">Réalisée par : ' + esc(m.consultant) + ' — Commanditée par : ' + esc(m.commanditaire) + '</div>' + (m.draft ? '<div class="dr">VERSION PROVISOIRE — rapport en cours de rédaction, données arrêtées au ' + esc(new Date(m.generatedAt || Date.now()).toLocaleString('fr-FR')) + '</div>' : '') + '</div>');
    M.blocks.forEach(function (x) {
      if (x.t === 'h1') h.push('<h2>' + esc((x.num ? x.num + ' ' : '') + x.text) + '</h2>');
      else if (x.t === 'h2') h.push('<h3>' + esc((x.num ? x.num + ' ' : '') + x.text) + '</h3>');
      else if (x.t === 'h3') h.push('<h4>' + esc((x.num ? x.num + ' ' : '') + x.text) + '</h4>');
      else if (x.t === 'h4') h.push('<h5>' + esc(x.text) + '</h5>');
      else if (x.t === 'p') x.text.split('\n').forEach(function (l) { h.push('<p>' + rich(l) + '</p>'); });
      else if (x.t === 'ul') h.push('<ul>' + x.items.map(function (i) { return '<li>' + rich(i) + '</li>'; }).join('') + '</ul>');
      else if (x.t === 'table') {
        h.push('<div class="cap">Tableau ' + B.roman(x.no) + ' : ' + esc(x.caption) + '</div><div class="tw"><table><thead><tr>' + x.head.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody>' + x.rows.map(function (r, i) { return '<tr' + ((x.lastBold && i === x.rows.length - 1) || (x.boldRows || []).indexOf(i) >= 0 ? ' class="lb"' : '') + '>' + r.map(function (c, j) { return '<td' + (j ? ' class="n"' : '') + '>' + esc(c).replace(/\n/g, '<br>') + '</td>'; }).join('') + '</tr>'; }).join('') + '</tbody></table></div>');
      } else if (x.t === 'chart') {
        h.push('<div class="fg">' + (withCharts ? '<img src="' + chartImage(x.spec, 900).url + '" alt="">' : '') + '<div class="cap">Figure ' + x.no + ' : ' + esc(x.caption) + '</div></div>');
      } else if (x.t === 'image') {
        h.push('<div class="fg"><img src="' + esc(x.src) + '" alt=""><div class="cap">Figure ' + x.no + ' : ' + esc(x.caption) + '</div></div>');
      } else if (x.t === 'pb') h.push('<hr>');
    });
    h.push('</div>');
    return h.join('');
  }

  function toDocx(res) { return root.RapportWord.toDocx(res); }
  root.RapportDoc = { drawChart: drawChart, chartImage: chartImage, toHtml: toHtml, toDocx: toDocx, numberize: numberize, esc: esc };
})(typeof window !== 'undefined' ? window : globalThis);
/* ===== Export Word au canevas 2026 : Arial Narrow 12, tableaux bleus, graphiques Word natifs modifiables, couverture à logos ===== */
(function (root) {
  'use strict';
  var B = root.RapportBase, f1 = B.f1, isNum = B.isNum;
  var NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
  var BASE = 24;
  var RF = '<w:rFonts w:ascii="Arial Narrow" w:hAnsi="Arial Narrow" w:cs="Arial Narrow"/>';
  function X(s) { return String(s === null || s === undefined ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function rpr(o) {
    o = o || {};
    return '<w:rPr>' + RF + (o.b ? '<w:b/><w:bCs/>' : '') + (o.i ? '<w:i/><w:iCs/>' : '') + '<w:color w:val="' + (o.color || '000000') + '"/>' + (o.sp ? '<w:spacing w:val="' + o.sp + '"/>' : '') + ((o.sz || (BASE !== 24 ? BASE : 0)) ? '<w:sz w:val="' + (o.sz || BASE) + '"/><w:szCs w:val="' + (o.sz || BASE) + '"/>' : '') + (o.hl ? '<w:shd w:val="clear" w:color="auto" w:fill="' + o.hl + '"/>' : '') + '</w:rPr>';
  }
  function run(t, o) { return '<w:r>' + rpr(o) + '<w:t xml:space="preserve">' + X(t) + '</w:t></w:r>'; }
  function runs(text, o) {
    o = o || {}; var out = '';
    String(text).split('**').forEach(function (s, i) { if (s) out += run(s, { b: o.b || i % 2 === 1, i: o.i, color: o.color, sz: o.sz, sp: o.sp, hl: o.hl }); });
    return out;
  }
  function ppr(o) {
    o = o || {};
    var s = '<w:pPr>';
    if (o.style) s += '<w:pStyle w:val="' + o.style + '"/>';
    if (o.keepNext) s += '<w:keepNext/>';
    if (o.keepLines) s += '<w:keepLines/>';
    if (o.pb) s += '<w:pageBreakBefore/>';
    if (o.numId) s += '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="' + o.numId + '"/></w:numPr>';
    if (o.border) s += '<w:pBdr>' + ['top', 'left', 'bottom', 'right'].map(function (k) { return '<w:' + k + ' w:val="single" w:sz="' + (o.border.sz || 12) + '" w:space="' + (o.border.space || 6) + '" w:color="' + o.border.color + '"/>'; }).join('') + '</w:pBdr>';
    if (o.fill) s += '<w:shd w:val="clear" w:color="auto" w:fill="' + o.fill + '"/>';
    s += '<w:spacing' + (o.before !== undefined ? ' w:before="' + o.before + '"' : '') + ' w:after="' + (o.after === undefined ? 0 : o.after) + '" w:line="' + (o.line || 360) + '" w:lineRule="auto"/>';
    if (o.ind) s += '<w:ind' + (o.ind.left !== undefined ? ' w:left="' + o.ind.left + '"' : '') + (o.ind.right !== undefined ? ' w:right="' + o.ind.right + '"' : '') + (o.ind.hanging ? ' w:hanging="' + o.ind.hanging + '"' : '') + '/>';
    s += '<w:jc w:val="' + (o.jc || 'both') + '"/>';
    if (o.outline !== undefined) s += '<w:outlineLvl w:val="' + o.outline + '"/>';
    s += '<w:rPr>' + RF + '<w:color w:val="000000"/></w:rPr>';
    if (o.sect) s += o.sect;
    return s + '</w:pPr>';
  }
  function para(text, o) { o = o || {}; return '<w:p>' + ppr(o) + runs(text, o) + '</w:p>'; }
  function fld(instr, cached, o) {
    return '<w:r>' + rpr(o) + '<w:fldChar w:fldCharType="begin"/></w:r><w:r>' + rpr(o) + '<w:instrText xml:space="preserve"> ' + instr + ' </w:instrText></w:r><w:r>' + rpr(o) + '<w:fldChar w:fldCharType="separate"/></w:r>' + run(cached, o) + '<w:r>' + rpr(o) + '<w:fldChar w:fldCharType="end"/></w:r>';
  }
  function pbreak() { return '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>'; }

  /* ---------- tableaux ---------- */
  function tbl(head, rows, o) {
    o = o || {}; var nc = head.length, TW = 8700;
    var first = nc <= 2 ? 5400 : nc === 3 ? 4300 : nc <= 5 ? 2800 : nc <= 7 ? 2300 : 1900, other = Math.floor((TW - first) / Math.max(1, nc - 1)), widths = [first].concat(new Array(nc - 1).fill(other));
    if (head.indexOf('Verbatims') === 3) widths = [1650, 1100, 2350, 3600];
    if (head.indexOf('Verbatim représentatif') === 2) widths = [2100, 900, 4100, 1600];
    var sz = nc >= 10 ? 18 : nc >= 7 ? 20 : nc >= 5 ? 22 : BASE, long = rows.length > 25;
    function cell(txt, j, fill, bold, keep) {
      return '<w:tc><w:tcPr><w:tcW w:w="' + widths[j] + '" w:type="dxa"/>' + (fill ? '<w:shd w:val="clear" w:color="auto" w:fill="' + fill + '"/>' : '') + '<w:tcMar><w:top w:w="60" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tcMar><w:vAlign w:val="center"/></w:tcPr>' +
        String(txt).split('\n').map(function (l) { return '<w:p>' + ppr({ keepNext: keep, jc: j === 0 || /\n|^• |^1\. «/.test(String(txt)) ? 'left' : 'center', line: 276 }) + run(l, { b: bold, sz: sz }) + '</w:p>'; }).join('') + '</w:tc>';
    }
    var bd = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(function (k) { return '<w:' + k + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>'; }).join('');
    var s = '<w:tbl><w:tblPr><w:tblW w:w="' + TW + '" w:type="dxa"/><w:tblBorders>' + bd + '</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>' + widths.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join('') + '</w:tblGrid>';
    s += '<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>' + head.map(function (h, j) { return cell(h, j, '2E75B6', true, true); }).join('') + '</w:tr>';
    rows.forEach(function (r, i) {
      var last = o.lastBold && i === rows.length - 1, isLast = i === rows.length - 1, grp = (o.boldRows || []).indexOf(i) >= 0;
      s += '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + r.map(function (c, j) { return cell(c, j, last ? 'D9E2F3' : (grp ? 'F2F2F2' : (j === 0 ? 'F2F2F2' : null)), last || grp, !long && !isLast); }).join('') + '</w:tr>';
    });
    return s + '</w:tbl>' + '<w:p><w:pPr><w:spacing w:after="120" w:line="240" w:lineRule="auto"/></w:pPr></w:p>';
  }

  /* ---------- graphiques Word natifs (données dans le graphique, mise en forme modifiable) ---------- */
  function strLit(a) { return '<c:strLit><c:ptCount val="' + a.length + '"/>' + a.map(function (v, i) { return '<c:pt idx="' + i + '"><c:v>' + X(v) + '</c:v></c:pt>'; }).join('') + '</c:strLit>'; }
  function numLit(a) { return '<c:numLit><c:formatCode>0.0</c:formatCode><c:ptCount val="' + a.length + '"/>' + a.map(function (v, i) { return isNum(v) ? '<c:pt idx="' + i + '"><c:v>' + v + '</c:v></c:pt>' : ''; }).join('') + '</c:numLit>'; }
  function dLbls(int, boxed) { return '<c:dLbls><c:numFmt formatCode="' + (int ? '0' : '0.0') + '" sourceLinked="0"/>' + (boxed ? '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr>' : '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>') + '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + (boxed ? 1000 : 900) + '"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial Narrow"/></a:defRPr></a:pPr><a:endParaRPr lang="fr-FR"/></a:p></c:txPr><c:dLblPos val="' + (boxed ? 'inBase' : 'outEnd') + '"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'; }
  function barSer(i, name, color, cats, vals, int, boxed) { return '<c:ser><c:idx val="' + i + '"/><c:order val="' + i + '"/><c:tx><c:v>' + X(name) + '</c:v></c:tx><c:spPr><a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/>' + dLbls(int, boxed) + '<c:cat>' + strLit(cats) + '</c:cat><c:val>' + numLit(vals) + '</c:val></c:ser>'; }
  /** Bulle (nuage ovale) « Moyenne : xx,x % » accrochée au dernier point de la ligne de moyenne. */
  function meanBubble(idx, m) {
    var C15 = 'http://schemas.microsoft.com/office/drawing/2012/chart', run = function (t) { return '<a:r><a:rPr lang="fr-FR" sz="1000" b="1"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill><a:latin typeface="Arial Narrow"/></a:rPr><a:t>' + X(t) + '</a:t></a:r>'; };
    var off = '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';
    return '<c:dLbls><c:dLbl><c:idx val="' + idx + '"/><c:layout/><c:tx><c:rich><a:bodyPr wrap="square" lIns="38100" tIns="19050" rIns="38100" bIns="19050" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr sz="1000" b="1"/></a:pPr>' + run('Moyenne :') + '<a:br><a:rPr lang="fr-FR" sz="1000" b="1"/></a:br>' + run(f1(m) + '%') + '</a:p></c:rich></c:tx>' +
      '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></c:spPr><c:dLblPos val="t"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>' +
      '<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="' + C15 + '"><c15:spPr xmlns:c15="' + C15 + '"><a:prstGeom prst="wedgeEllipseCallout"><a:avLst/></a:prstGeom></c15:spPr><c15:layout/></c:ext></c:extLst></c:dLbl>' + off + '</c:dLbls>';
  }
  function chartXml(spec) {
    var cats = spec.labels.map(String), n = cats.length, bars = '', line = '', all = [], pct = !spec.integer;
    if (spec.kind === 'cluster') {
      var pal = ['2E75B6', 'F59E0B', '00B050', 'C00000', '7C3AED', '0891B2'];
      spec.series.forEach(function (s, k) { bars += barSer(k, s.name, pal[k % pal.length], cats, s.values, spec.integer); s.values.forEach(function (v) { if (isNum(v)) all.push(v); }); });
    } else {
      var m = spec.mean, vals = spec.values;
      vals.forEach(function (v) { if (isNum(v)) all.push(v); });
      if (isNum(m)) {
        bars += barSer(0, 'Domaine non satisfait', 'FF0000', cats, vals.map(function (v) { return isNum(v) && v < m ? v : null; }), false, true);
        bars += barSer(1, 'Domaine satisfait', '00B050', cats, vals.map(function (v) { return isNum(v) && v >= m ? v : null; }), false, true);
        line = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser><c:idx val="2"/><c:order val="2"/><c:tx><c:v>' + X(spec.meanLabel || 'moyenne') + '</c:v></c:tx><c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>' + meanBubble(n - 1, m) + '<c:cat>' + strLit(cats) + '</c:cat><c:val>' + numLit(cats.map(function () { return Math.round(m * 10) / 10; })) + '</c:val><c:smooth val="0"/></c:ser><c:marker val="1"/><c:axId val="50010"/><c:axId val="50020"/></c:lineChart>';
      } else bars += barSer(0, spec.name || 'Score (%)', '2E75B6', cats, vals, false, true);
    }
    var mx = pct ? 100 : null, mn = null;
    if (pct && all.length) { var lo = Math.min.apply(null, all); if (lo >= 60) mn = Math.floor((lo - 12) / 10) * 10; else mn = 0; }
    if (!pct) { mn = 0; }
    var rot = '0';
    var cat = '<c:catAx><c:axId val="50010"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:txPr><a:bodyPr rot="' + rot + '" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + (n > 9 ? 800 : 900) + '"><a:latin typeface="Arial Narrow"/></a:defRPr></a:pPr><a:endParaRPr lang="fr-FR"/></a:p></c:txPr><c:crossAx val="50020"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>';
    var val = '<c:valAx><c:axId val="50020"/><c:scaling><c:orientation val="minMax"/>' + (mx !== null ? '<c:max val="' + mx + '"/>' : '') + (mn !== null ? '<c:min val="' + mn + '"/>' : '') + '</c:scaling><c:delete val="1"/><c:axPos val="l"/><c:numFmt formatCode="0" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="50010"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang val="fr-FR"/><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' + bars + '<c:gapWidth val="' + (spec.kind === 'cluster' ? 80 : 50) + '"/>' + (spec.kind === 'cluster' ? '' : '<c:overlap val="100"/>') + '<c:axId val="50010"/><c:axId val="50020"/></c:barChart>' + line + cat + val + '</c:plotArea><c:legend><c:legendPos val="b"/>' + (line ? '<c:legendEntry><c:idx val="2"/><c:delete val="1"/></c:legendEntry>' : '') + '<c:overlay val="0"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:latin typeface="Arial Narrow"/></a:defRPr></a:pPr><a:endParaRPr lang="fr-FR"/></a:p></c:txPr></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr><a:latin typeface="Arial Narrow"/></a:defRPr></a:pPr><a:endParaRPr lang="fr-FR"/></a:p></c:txPr></c:chartSpace>';
  }
  function chartPara(rid, id, h) {
    return '<w:p><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5760000" cy="' + h + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="' + id + '" name="Graphique ' + id + '"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="' + rid + '"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  /* ---------- images ancrées (couverture) ---------- */
  function anchorImg(id, rid, cx, cy, x, y, behind, z) {
    return '<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="' + z + '" behindDoc="' + (behind ? 1 : 0) + '" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>' + x + '</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>' + y + '</wp:posOffset></wp:positionV><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="' + id + '" name="Image ' + id + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="' + id + '" name="Image ' + id + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
  }
  function imgSize(u8) {   // dimensions PNG / JPEG
    var d = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    if (u8[0] === 0x89 && u8[1] === 0x50) return { w: d.getUint32(16), h: d.getUint32(20), ext: 'png' };
    var i = 2; while (i < u8.length) { if (u8[i] !== 0xFF) { i++; continue; } var m = u8[i + 1]; if (m >= 0xC0 && m <= 0xC3) return { h: d.getUint16(i + 5), w: d.getUint16(i + 7), ext: 'jpeg' }; i += 2 + d.getUint16(i + 2); }
    return { w: 1, h: 1, ext: 'png' };
  }
  function fitBox(sz, bw, bh) { var r = Math.min(bw / sz.w, bh / sz.h); return { cx: Math.round(sz.w * r), cy: Math.round(sz.h * r) }; }
  function dataUrlToU8(u) { var m = /^data:image\/(png|jpe?g|gif);base64,(.*)$/i.exec(u || ''); if (!m) return null; var bin = atob(m[2]), a = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) a[i] = bin.charCodeAt(i); return a; }

  var ASSETS = null;
  function loadAssets(base) {
    if (ASSETS) return Promise.resolve(ASSETS);
    base = base || 'modele/';
    function get(n) { return fetch(base + n).then(function (r) { if (!r.ok) throw new Error('Ressource introuvable : ' + n); return r.arrayBuffer(); }); }
    return Promise.all([get('modele-2026.docx'), get('ministere.png'), get('bandeau.png'), get('fond.jpg')]).then(function (a) { ASSETS = { modele: a[0], ministere: new Uint8Array(a[1]), bandeau: new Uint8Array(a[2]), fond: new Uint8Array(a[3]) }; return ASSETS; });
  }

  function summaryParas(res, sz) { sz = sz || 22; return (res.resume || []).map(function (s, i) { return para('**' + s.label + ' :** ' + s.text, { sz: sz, line: 300, after: Math.round(sz * 7), jc: 'both' }); }).join(''); }
  /** Taille de police (demi-points) pour que le résumé remplisse le cadre arrondi : la plus grande taille qui tient, entre 10 et 14 pt. */
  function fitResumeSize(res, availPt, widthPt) {
    var items = (res.resume || []).map(function (s) { return String(s.label + ' : ' + s.text).replace(/\*\*/g, '').length; }).concat([('Mots clés : ' + (res.motsCles || '')).length]);
    for (var sz = 28; sz >= 20; sz -= 2) {
      var pt = sz / 2, cpl = Math.max(20, Math.floor(widthPt / (pt * 0.42))), h = 0;
      items.forEach(function (n) { h += Math.ceil(n / cpl) * pt * 1.15 * 1.25 + pt * 0.7; });
      if (h <= availPt * 0.93) return sz;
    }
    return 20;
  }

  /** Assemble le .docx : parties de style du rapport 2026 + contenu généré. */
  function toDocx(res) {
    var Z = root.JSZip; if (!Z) return Promise.reject(new Error('Bibliothèque JSZip non chargée.'));
    var M = res.model, m = res.meta, blocks = M.blocks; root.RapportDoc.numberize(blocks); BASE = m.fontSz || 24;
    return loadAssets().then(function (A) { return Z.loadAsync(A.modele).then(function (zip) {
      var tp = res.templateParts || {}; Object.keys(tp).forEach(function (n) { zip.file(n, tp[n]); });   /* v99 : styles, listes, pied de page de l'ancien rapport importé */
      var rels = [], ct = [], nextId = 20, chartN = 0, docId = 100, media = {};
      function addRel(type, target) { var id = 'rId' + (nextId++); rels.push('<Relationship Id="' + id + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + type + '" Target="' + target + '"/>'); return id; }
      function addMedia(name, u8) { zip.file('word/media/' + name, u8); return addRel('image', 'media/' + name); }
      /* ----- couverture ----- */
      var PW = 7560000, PH = 10692000, rFond = addMedia('fond.jpg', A.fond), rMin = addMedia('ministere.png', A.ministere), rBan = addMedia('bandeau.png', A.bandeau), logo = dataUrlToU8(m.logo), rLogo = null, lsz = null;
      var szMin = imgSize(A.ministere), bMin = fitBox(szMin, 2394342, 800000), szBan = imgSize(A.bandeau);
      if (logo) { lsz = imgSize(logo); rLogo = addMedia('logo-centre.' + lsz.ext, logo); }
      var anchors = anchorImg(1, rFond, PW, PH, 0, 0, true, 251650000) + anchorImg(2, rBan, 2615565, Math.round(2615565 * szBan.h / szBan.w), Math.round((PW - 2615565) / 2), 560000, false, 251651000) + anchorImg(3, rMin, bMin.cx, bMin.cy, 545465, 820000, false, 251652000) + anchorImg(4, rBan, 2615565, Math.round(2615565 * szBan.h / szBan.w), Math.round((PW - 2615565) / 2), 10050000, false, 251653000);
      if (rLogo) { var lb = fitBox(lsz, 900000, 900000); anchors += anchorImg(5, rLogo, lb.cx, lb.cy, PW - 1417 * 635 - lb.cx - 200000, 780000, false, 251654000); }
      var cv = m.cover, cover, HOSP = !!cv.hopital, BLUE = '1F3864', ADR = cv.adresse && cv.adresse.length ? cv.adresse : ['Adresse postale : BP 01-882', 'Tel : +229 21 33 2178/ 21 33 21 63', 'Adresse mail : sante.infos@gouv.bj', 'Site web : www.sante.gouv.bj'];
      /* v106 : couverture à cadres positionnés sur la page (comme les rapports 2026), donc stable dans Word comme dans LibreOffice */
      var boxN = 10;
      function tbox(x, y, cx, cy, inner, o) {
        o = o || {}; var id = boxN++;
        var fill = o.fill ? '<a:solidFill><a:srgbClr val="' + o.fill + '"/></a:solidFill>' : '<a:noFill/>';
        var ln = o.line ? '<a:ln w="28575"><a:solidFill><a:srgbClr val="' + o.line + '"/></a:solidFill></a:ln>' : '<a:ln><a:noFill/></a:ln>';
        return '<w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="' + (251660000 + id) + '" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>' + x + '</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>' + y + '</wp:posOffset></wp:positionV><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="' + id + '" name="Cadre ' + id + '"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="' + (o.round ? 'roundRect' : 'rect') + '"><a:avLst/></a:prstGeom>' + fill + ln + (o.fx ? '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="16200000" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT/></a:sp3d>' : '') + '</wps:spPr><wps:txbx><w:txbxContent>' + inner + '</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="' + (o.ins === undefined ? 0 : o.ins) + '" tIns="' + (o.tins || 0) + '" rIns="' + (o.ins === undefined ? 0 : o.ins) + '" bIns="' + (o.bins || 0) + '" anchor="' + (o.anchor || 't') + '"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>';
      }
      var LM = 540000, CW = PW - 2 * LM, boxes = '';
      boxes += tbox(PW - 545465 - 2700000, 640000, 2700000, 760000, ADR.map(function (l) { return para(l, { sz: 16, jc: 'right', after: 0, line: 240, color: '000000' }); }).join(''));
      var l1 = HOSP ? cv.ligne1 : cv.direction, l2 = cv.ligne2, hd = '';
      if (l1) hd += para(l1, { b: true, sz: 22, sp: 60, jc: 'center', after: 100, line: 276 });
      if (l2) hd += para(l2, { b: true, sz: 22, sp: 60, jc: 'center', after: 0, line: 276 });
      boxes += tbox(LM, 1900000, CW, 700000, hd);
      var tH = HOSP ? 1000000 : 900000;
      boxes += tbox(LM, 2800000, CW, tH, para(cv.titre, { b: !HOSP, sz: HOSP ? 36 : 30, jc: 'center', after: 0, line: 300, color: '000000' }), { round: true, fill: 'D9E2F3', line: 'C00000', anchor: 'ctr', ins: 180000 });
      var yy = 2800000 + tH + 330000;
      var photo = HOSP ? dataUrlToU8(m.photo) : null;
      if (photo) {
        var psz = imgSize(photo), pb = fitBox(psz, 4600000, 2600000), prid = addMedia('photo-structure.' + psz.ext, photo);
        anchors += anchorImg(6, prid, pb.cx, pb.cy, Math.round((PW - pb.cx) / 2), yy, false, 251655000); yy += pb.cy + 260000;
      } else yy += HOSP ? 500000 : 0;
      boxes += tbox(LM, yy, CW, 420000, para(cv.realisePar || ('Réalisée par l’' + (m.consultant || '')), { b: true, sz: 24, jc: 'center', after: 0, color: BLUE }));
      if (HOSP) {
        var cp = String(cv.commanditePar || 'Commanditée par :'), cm = cp.match(/^([^:]+:)\s*(\S.*)$/), cLab = cm ? cm[1] : cp, cTxt = cm ? cm[2] : (cv.commanditaire || m.commanditaire || '');   /* accepte aussi la ligne complète reprise d'un ancien rapport */
        boxes += tbox(LM + 360000, yy + 1150000, 4800000, 800000, para(cLab, { b: true, sz: 22, jc: 'left', after: 60, color: BLUE }) + para(cTxt, { sz: 20, jc: 'left', after: 0, color: BLUE }));
      }
      var dtxt = String(cv.date || '');
      if (HOSP) boxes += tbox(LM, 8950000, CW, 330000, para('© ' + dtxt, { sz: 20, jc: 'right', after: 0, color: BLUE }));
      else boxes += tbox(Math.round(PW * 0.40), 7600000, Math.round(PW * 0.5), 330000, para(dtxt, { b: true, sz: 22, jc: 'right', after: 0, color: BLUE }));
      cover = '<w:p>' + ppr({ line: 240 }) + anchors + boxes + '</w:p>';
      var pgb = '<w:pgBorders w:display="firstPage" w:offsetFrom="page">' + ['top', 'left', 'bottom', 'right'].map(function (k) { return '<w:' + k + ' w:val="twistedLines2" w:sz="18" w:space="24" w:color="2F5496"/>'; }).join('') + '</w:pgBorders>';
      var sect1 = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1135" w:right="1841" w:bottom="1135" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>' + (HOSP ? '' : pgb) + '<w:cols w:space="708"/></w:sectPr>';
      cover += '<w:p>' + ppr({ sect: sect1, line: 240 }) + '</w:p>';
      /* ----- résumé + sommaire + listes ----- */
      var ftRid = addRel('footer', 'footer1.xml');
      /* v107 : cadre du résumé arrondi (comme les rapports 2026), positionné sur la page */
      var RT = 1300000, RW = 2087880, RH = 411480, RBH = 7900000, RTOP = 330000 + RH + 170000, RBOT = 380000, RSIDE = 380000;
      var rsz = fitResumeSize(res, (RBH - RTOP - RBOT) / 12700, (PW - 1280000 - 2 * RSIDE) / 12700);   /* v108 : le texte occupe le cadre */
      var resInner = summaryParas(res, rsz) + para('Mots clés : ' + (res.motsCles || ''), { b: true, sz: rsz, jc: 'center', hl: 'FAA394', fill: 'FAA394', line: 300, before: Math.round(rsz * 5) });
      var resBox = '<w:p>' + ppr({ line: 240 }) + tbox(640000, RT, PW - 1280000, RBH, resInner, { round: true, line: 'C00000', ins: RSIDE, tins: RTOP, bins: RBOT, anchor: 't' }) +
        tbox(Math.round((PW - RW) / 2), RT + 330000, RW, RH, para('RESUME', { b: true, sz: 24, jc: 'center', after: 0, line: 240, color: '1F4E79' }), { round: true, fill: 'F2F2F2', line: 'C00000', fx: true, anchor: 'ctr', ins: 91440 }) + '</w:p>';
      function tocEntries(filter, styleOf) {
        var items = blocks.filter(filter), out = '';
        items.forEach(function (x, i) {
          var txt = styleOf.text(x), first = i === 0, last = i === items.length - 1;
          out += '<w:p><w:pPr><w:pStyle w:val="' + styleOf.style(x) + '"/><w:spacing w:after="60"/></w:pPr>' + (first ? '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ' + styleOf.instr + ' </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' : '') + run(txt, { sz: 22 }) + (last ? '<w:r><w:fldChar w:fldCharType="end"/></w:r>' : '') + '</w:p>';
        });
        return out || '<w:p/>';
      }
      var heads = blocks.filter(function (x) { return /^h[123]$/.test(x.t); });
      var toc = para('Sommaire', { b: true, sz: 28, jc: 'center', after: 200, outline: 0, pb: true }) + tocEntries(function (x) { return /^h[12]$/.test(x.t); }, { instr: 'TOC \\o "1-2" \\h \\z \\u', style: function (x) { return 'TM' + x.t.charAt(1); }, text: function (x) { return (x.num ? x.num + ' ' : '') + x.text; } });
      var lot = para('Liste des tableaux', { b: true, sz: 28, jc: 'left', after: 200, outline: 0, pb: true }) + tocEntries(function (x) { return x.t === 'table'; }, { instr: 'TOC \\h \\z \\c "Tableau"', style: function () { return 'Tabledesillustrations'; }, text: function (x) { return 'Tableau ' + B.roman(x.no) + ' : ' + x.caption; } });
      var lof = para('Liste des figures', { b: true, sz: 28, jc: 'left', after: 200, outline: 0, pb: true }) + tocEntries(function (x) { return x.t === 'chart' || x.t === 'image'; }, { instr: 'TOC \\h \\z \\c "Figure"', style: function () { return 'Tabledesillustrations'; }, text: function (x) { return 'Figure ' + x.no + ' : ' + x.caption; } });
      var sect2 = '<w:sectPr><w:footerReference w:type="default" r:id="' + ftRid + '"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1560" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/><w:pgNumType w:fmt="lowerRoman" w:start="1"/><w:cols w:space="708"/></w:sectPr>';
      var front = resBox + toc + lot + lof + '<w:p>' + ppr({ sect: sect2, line: 240 }) + '</w:p>';
      /* ----- corps ----- */
      var body = '', FIRSTBODY = true;
      blocks.forEach(function (x, bi) {
        if (x.t === 'h1') {
          var big = !x.noNum || /^(Introduction|Conclusion|Recommandations|Annexes)$/.test(x.text);
          if (x.noNum) body += para(x.text, { b: true, pb: !FIRSTBODY && big, outline: 0, keepNext: true, after: 120 }); else body += '<w:p>' + ppr({ style: 'Titre1', pb: !FIRSTBODY, before: 0, after: 120, outline: undefined }).replace('<w:rPr>' + RF + '<w:color w:val="000000"/></w:rPr>', '<w:rPr>' + RF + '<w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>') + run((x.num ? x.num + ' ' : '') + x.text, { b: true, sz: 24 }) + '</w:p>';
          FIRSTBODY = false;
        } else if (x.t === 'h2') body += '<w:p>' + ppr({ style: 'Titre2', keepNext: true, before: 160, after: 80 }) + run((x.num ? x.num + ' ' : '') + x.text, { b: true, sz: 24 }) + '</w:p>';
        else if (x.t === 'h3') body += '<w:p>' + ppr({ style: 'Titre3', keepNext: true, before: 160, after: 80 }) + run((x.num ? x.num + ' ' : '') + x.text, { b: true, sz: 24 }) + '</w:p>';
        else if (x.t === 'h4') body += para(x.text, { b: true, keepNext: true, before: 80 });
        else if (x.t === 'p') x.text.split('\n').forEach(function (l) { body += para(l); });
        else if (x.t === 'ul') x.items.forEach(function (it) { body += para(it, { numId: 3 }); });
        else if (x.t === 'table') {
          body += '<w:p>' + ppr({ keepNext: true, keepLines: true, before: 120, after: 60 }) + run('Tableau ', { b: true }) + fld('SEQ Tableau \\* ROMAN', B.roman(x.no), { b: true }) + run(' : ' + x.caption, { b: true }) + '</w:p>' + tbl(x.head, x.rows, { lastBold: x.lastBold, boldRows: x.boldRows }) + (x.note ? para(x.note, { sz: 18, i: true, line: 276, after: 120 }) : '');
        } else if (x.t === 'chart') {
          chartN++; var rid = addRel('chart', 'charts/chart' + chartN + '.xml');
          zip.file('word/charts/chart' + chartN + '.xml', chartXml(Object.assign({ meanLabel: x.spec.meanLabel || (/commune/i.test(x.caption) ? 'moyenne communale' : /zone/i.test(x.caption) ? 'moyenne de la zone' : 'moyenne') }, x.spec)));
          ct.push('<Override PartName="/word/charts/chart' + chartN + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>');
          body += chartPara(rid, 200 + chartN, x.spec.labels.length > 8 ? 3700000 : 3200000) + '<w:p>' + ppr({ keepLines: true, before: 60, after: 160 }) + run('Figure ', { b: true }) + fld('SEQ Figure \\* ARABIC', String(x.no), { b: true }) + run(' : ' + x.caption, { b: true }) + '</w:p>';
        } else if (x.t === 'image') {
          var iu = dataUrlToU8(x.src);
          if (iu) {
            var isz = imgSize(iu), irid = addMedia('figure' + x.no + '.' + isz.ext, iu), iw = 5400000, ih = Math.round(iw * isz.h / isz.w); if (ih > 5200000) { ih = 5200000; iw = Math.round(ih * isz.w / isz.h); }
            body += '<w:p><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + iw + '" cy="' + ih + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="' + (300 + x.no) + '" name="Figure ' + x.no + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="' + (300 + x.no) + '" name="Figure ' + x.no + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + irid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + iw + '" cy="' + ih + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>' + '<w:p>' + ppr({ keepLines: true, before: 60, after: 160 }) + run('Figure ', { b: true }) + fld('SEQ Figure \\* ARABIC', String(x.no), { b: true }) + run(' : ' + x.caption, { b: true }) + '</w:p>';
          }
        } else if (x.t === 'pb') body += pbreak();
      });
      var sect3 = '<w:sectPr><w:footerReference w:type="default" r:id="' + ftRid + '"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/><w:pgNumType w:start="1"/><w:cols w:space="708"/></w:sectPr>';
      var doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ' + NS + '><w:body>' + cover + front + body + sect3 + '</w:body></w:document>';
      zip.file('word/document.xml', doc);
      /* ----- relations, types de contenu, réglages ----- */
      var fixed = [['styles', 'styles.xml', 'rId1'], ['numbering', 'numbering.xml', 'rId2'], ['settings', 'settings.xml', 'rId3'], ['fontTable', 'fontTable.xml', 'rId4'], ['webSettings', 'webSettings.xml', 'rId5'], ['footnotes', 'footnotes.xml', 'rId6'], ['endnotes', 'endnotes.xml', 'rId7'], ['theme', 'theme/theme1.xml', 'rId8']];
      var fx = fixed.map(function (f) { return '<Relationship Id="' + f[2] + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + f[0] + '" Target="' + f[1] + '"/>'; }).join('');
      zip.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + fx + rels.join('') + '</Relationships>');
      var W = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
      zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/><Override PartName="/word/document.xml" ContentType="' + W + 'document.main+xml"/><Override PartName="/word/styles.xml" ContentType="' + W + 'styles+xml"/><Override PartName="/word/numbering.xml" ContentType="' + W + 'numbering+xml"/><Override PartName="/word/settings.xml" ContentType="' + W + 'settings+xml"/><Override PartName="/word/fontTable.xml" ContentType="' + W + 'fontTable+xml"/><Override PartName="/word/webSettings.xml" ContentType="' + W + 'webSettings+xml"/><Override PartName="/word/footnotes.xml" ContentType="' + W + 'footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="' + W + 'endnotes+xml"/><Override PartName="/word/footer1.xml" ContentType="' + W + 'footer+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' + ct.join('') + '</Types>');
      zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>');
      zip.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + X(m.title) + '</dc:title><dc:creator>' + X(m.consultant) + '</dc:creator></cp:coreProperties>');
      zip.remove('README.txt');
      return zip.file('word/settings.xml').async('string').then(function (s) {
        if (!/updateFields/.test(s)) s = s.replace(/(<w:settings[^>]*>)/, '$1<w:updateFields w:val="true"/>');
        zip.file('word/settings.xml', s);
        return zip.generateAsync({ type: 'blob', mimeType: W + 'document', compression: 'DEFLATE' });
      });
    }); });
  }
  root.RapportWord = { toDocx: toDocx, loadAssets: loadAssets, chartXml: chartXml };
})(typeof window !== 'undefined' ? window : globalThis);
/* ===== Export PowerPoint au style de la présentation ZoBoZa 2026 (pptxgenjs) : graphiques natifs modifiables ===== */
(function (root) {
  'use strict';
  var B = root.RapportBase, f1 = B.f1, isNum = B.isNum;
  var AR = 'Arial', IMP = 'Impact', RED = 'C00000', ORG = 'ED7D31', NAVY = '002060', GRN = '1E8E3E', BAD = 'C0392B';
  function plain(s) { return String(s).replace(/\*\*/g, ''); }
  function shortT(s, n) { s = plain(s); return s.length > n ? s.slice(0, n - 1) + '…' : s; }
  function noAcc(s) { return String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase(); }
  function u8(url) { var m = /^data:image\/(png|jpe?g|gif);base64,(.*)$/i.exec(url || ''); return m ? url : null; }
  var CAB = null;
  function loadCabinet(base) {
    if (CAB !== null) return Promise.resolve(CAB);
    return fetch((base || 'modele/') + 'cabinet.png').then(function (r) { return r.ok ? r.arrayBuffer() : null; }).then(function (b) {
      if (!b) return (CAB = '');
      var u = new Uint8Array(b), s = ''; for (var i = 0; i < u.length; i += 8192) s += String.fromCharCode.apply(null, u.subarray(i, i + 8192));
      return (CAB = 'data:image/png;base64,' + btoa(s));
    }).catch(function () { return (CAB = ''); });
  }
  function fsTitle(cap) {
    var mm = /Score de satisfaction (.+?) pour le domaine « (.+?) », par centre de santé, (commune .+?|hôpital .+?)(?:, (?:20\d\d))?$/.exec(cap);
    if (!mm) return cap.replace(/^Score de satisfaction /, '').replace(/, (20\d\d)$/, '');
    var c = /usagers/.test(mm[1]) ? 'Usagers' : /personnel/.test(mm[1]) ? 'Personnel soignant' : /COGECS/.test(mm[1]) ? 'Membres COGECS' : mm[1];
    return c + ' — Domaine « ' + mm[2] + ' » — ' + mm[3].charAt(0).toUpperCase() + mm[3].slice(1);
  }
  function toPptx(res) {
    /* Hôpital : on remplit le canevas PowerPoint (modele/modele_hopital.pptx) ; repli sur la génération classique si le canevas est indisponible. */
    if (res.meta && res.meta.scope === 'hopital' && root.RapportModelePpt) {
      if (res.pptOpt && res.pptOpt.imported) return root.RapportModelePpt.build(res, res.pptOpt);   /* ancien fichier importé : pas de repli silencieux sur un autre modèle */
      return root.RapportModelePpt.build(res).catch(function (e) { if (root.console) console.warn('Canevas PowerPoint indisponible, génération classique :', e); return loadCabinet().then(function (cab) { return build(res, cab); }); });
    }
    return loadCabinet().then(function (cab) { return build(res, cab); });
  }
  function build(res, cab) {
    var P = new root.PptxGenJS(), m = res.meta, M = res.model, W = 13.33;
    P.layout = 'LAYOUT_WIDE'; P.title = m.title; P.author = m.consultant; P.company = String(m.consultant).replace(/&/g, '&amp;');
    root.RapportDoc.numberize(M.blocks);
    var section = '';
    function frame(titleBig, boxText, boxW) {
      var s = P.addSlide(); s.background = { color: 'FFFFFF' };
      s.addShape(P.ShapeType.line, { x: 0, y: 0.1, w: W, h: 0, line: { color: 'F8CBAD', width: 1.5 } });
      s.addShape(P.ShapeType.line, { x: 0, y: 7.38, w: W, h: 0, line: { color: 'F8CBAD', width: 1.5 } });
      if (titleBig) s.addText(noAcc(titleBig), { x: 0.5, y: 0.2, w: W - 1, h: 0.75, fontFace: IMP, fontSize: 36, color: '0D1B2A', align: 'center', valign: 'middle', fit: 'shrink' });
      if (boxText) s.addText(plain(boxText), { x: (W - (boxW || 10.5)) / 2, y: 1.05, w: boxW || 10.5, h: 0.62, fontFace: AR, fontSize: boxText.length > 95 ? 13 : 16, bold: true, color: '000000', align: 'center', valign: 'middle', line: { color: m.draft ? RED : ORG, width: 1.5 }, fit: 'shrink' });
      s.addShape(P.ShapeType.rect, { x: W - 0.9, y: 6.95, w: 0.5, h: 0.35, fill: { color: 'FFFFFF' }, line: { color: ORG, width: 1 } });
      s.slideNumber = { x: W - 0.9, y: 6.95, w: 0.5, h: 0.35, fontFace: AR, fontSize: 11, color: '404040', align: 'center' };
      if (m.draft) s.addText('PROVISOIRE', { x: 0.35, y: 6.95, w: 1.6, h: 0.32, fontFace: AR, fontSize: 10, bold: true, color: RED, align: 'center', valign: 'middle', line: { color: RED, width: 1 } });
      return s;
    }
    function divider(text) { var s = frame(null, null); s.addText(plain(text), { x: 2.2, y: 2.9, w: W - 4.4, h: 1.2, fontFace: AR, fontSize: 28, bold: true, color: '000000', align: 'center', valign: 'middle', line: { color: ORG, width: 2 }, fit: 'shrink' }); }
    function bullets(title, items, sz, box, per) {
      per = per || 6;
      for (var i = 0; i < items.length; i += per) {
        var s = frame(title, box || null, 9);
        s.addText(items.slice(i, i + per).map(function (t) { return { text: shortT(t, 380), options: { bullet: true, breakLine: true } }; }), { x: 0.9, y: box ? 1.9 : 1.3, w: W - 1.8, h: box ? 4.9 : 5.5, fontFace: AR, fontSize: sz || 17, color: '1F2937', valign: 'top', paraSpaceAfter: 10, fit: 'shrink' });
      }
    }
    function textSlide(title, items) {
      var s = frame(title, null);
      s.addText(items.map(function (t) { return { text: shortT(t, 700), options: { breakLine: true } }; }), { x: 0.9, y: 1.3, w: W - 1.8, h: 5.5, fontFace: AR, fontSize: 16, color: '1F2937', valign: 'top', paraSpaceAfter: 12, lineSpacingMultiple: 1.3, align: 'justify', fit: 'shrink' });
    }
    /* v47 : textes longs répartis sur plusieurs diapositives (cadre conceptuel, cadre d'étude) */
    function longText(title, box, paras, sz) {
      var chunks = [], cur = [], len = 0;
      (paras || []).forEach(function (t) {
        t = plain(t).trim(); if (!t) return;
        var parts = t.length > 850 ? (t.match(/[^.!?]+[.!?]+\s*|[^.!?]+$/g) || [t]) : [t], acc = '';
        parts.forEach(function (q) { if (acc && (acc + q).length > 850) { if (len + acc.length > 1000 && cur.length) { chunks.push(cur); cur = []; len = 0; } cur.push(acc.trim()); len += acc.length; acc = ''; } acc += q; });
        if (acc) { if (len + acc.length > 1000 && cur.length) { chunks.push(cur); cur = []; len = 0; } cur.push(acc.trim()); len += acc.length; }
      });
      if (cur.length) chunks.push(cur);
      chunks.forEach(function (ch, k) {
        var s = frame(title, box ? box + (chunks.length > 1 ? ' (' + (k + 1) + '/' + chunks.length + ')' : '') : null, 11.5);
        s.addText(ch.map(function (t) { return { text: t, options: { breakLine: true } }; }), { x: 0.9, y: box ? 1.9 : 1.3, w: W - 1.8, h: box ? 4.9 : 5.5, fontFace: AR, fontSize: sz || 15, color: '1F2937', valign: 'top', paraSpaceAfter: 10, lineSpacingMultiple: 1.2, align: 'left', fit: 'shrink' });
      });
    }
    function imgSlide(title, caption, data) {
      var si = frame(title, caption, 10.5); try { si.addImage({ data: data, x: 2.2, y: 1.85, w: W - 4.4, h: 4.9, sizing: { type: 'contain', w: W - 4.4, h: 4.9 } }); } catch (er) {}
    }
    function richSection(title, i0, blocks) {
      var j = i0 + 1, paras = [], box = null;
      function flush() { if (paras.length) { longText(title, box, paras); paras = []; } }
      while (j < blocks.length && blocks[j].t !== 'h1') {
        var y = blocks[j];
        if (y.t === 'h2' || y.t === 'h3') { flush(); box = y.text.replace(/^[\d.]+\s*/, ''); }
        else if (y.t === 'p') paras.push(y.text);
        else if (y.t === 'ul') y.items.forEach(function (t) { paras.push('• ' + t); });
        else if (y.t === 'image') { flush(); imgSlide(title, y.caption, y.src); }
        j++;
      }
      flush(); return j;
    }
    function chartSlide(title, spec, box) {
      var s = frame(title, box || title);
      var labels = spec.labels.slice(), values = spec.values ? spec.values.slice() : null;
      if (spec.kind === 'bar') {
        var idx = labels.map(function (l, i) { return i; }); if (!spec.keepOrder) idx.sort(function (a, z) { return (isNum(values[z]) ? values[z] : -1) - (isNum(values[a]) ? values[a] : -1); });
        labels = idx.map(function (i) { return spec.labels[i]; }); values = idx.map(function (i) { return isNum(spec.values[i]) ? spec.values[i] : 0; });
        var mean = spec.mean, n = labels.length, lo = Math.min.apply(null, values.filter(function (v) { return v > 0; }).concat([100])), min = (!spec.integer && lo >= 60) ? Math.floor((lo - 12) / 10) * 10 : 0;
        var common = { x: 0.6, y: 1.8, w: W - 1.2, h: 4.95, valAxisHidden: true, valGridLine: { style: 'none' }, catAxisLabelFontSize: n > 8 ? 10 : 12, catAxisLabelFontFace: AR, catAxisLabelRotate: 0, showLegend: false, dataLabelColor: isNum(spec.mean) ? 'FFFFFF' : '000000', dataLabelFontBold: true, dataLabelPosition: isNum(spec.mean) ? 'inBase' : 'outEnd', valAxisMinVal: min, valAxisMaxVal: spec.integer ? undefined : 100, dataLabelFontSize: 11, dataLabelFormatCode: spec.integer ? '0' : '0.0', showValue: true, barGapWidthPct: 35 };
        var barData = [{ name: 'Score (%)', labels: labels, values: values }], colors = values.map(function (v) { return B.colorFor(v, mean) === B.GOOD ? GRN : isNum(mean) ? BAD : '2E75B6'; });
        if (isNum(mean)) {
          try {
            s.addChart([{ type: P.charts.BAR, data: barData, options: { barDir: 'col', chartColors: colors, barGapWidthPct: 35 } }, { type: P.charts.LINE, data: [{ name: 'moyenne', labels: labels, values: labels.map(function () { return Math.round(mean * 10) / 10; }) }], options: { chartColors: ['000000'], lineSize: 2, lineDataSymbol: 'none', lineDash: 'solid', showValue: false } }], common);
          } catch (e) { s.addChart(P.charts.BAR, barData, Object.assign({ barDir: 'col', chartColors: colors }, common)); }
          /* petite bulle ovale « Moyenne : xx,x% » sur la ligne de moyenne (position estimée de la ligne) */
          var top = common.y + 0.15, bot = common.y + common.h - (n > 5 ? 0.85 : 0.6), ly = bot - (mean - min) / (100 - min) * (bot - top), bw3 = 1.35, bh3 = 0.72;
          s.addShape('wedgeEllipseCallout', { x: common.x + common.w - bw3 - 0.35, y: Math.max(1.5, ly - bh3 - 0.28), w: bw3, h: bh3, fill: { color: 'FFFFFF' }, line: { color: 'C00000', width: 1.25 }, rectRadius: 0 });
          s.addText([{ text: 'Moyenne :', options: { breakLine: true } }, { text: f1(mean) + '%' }], { x: common.x + common.w - bw3 - 0.35, y: Math.max(1.5, ly - bh3 - 0.28), w: bw3, h: bh3, fontFace: AR, fontSize: 12, bold: true, color: '1F4E79', align: 'center', valign: 'middle', margin: 0 });
          s.addShape('rect', { x: 4.2, y: 6.93, w: 0.16, h: 0.16, fill: { color: BAD }, line: { color: BAD } }); s.addText('Domaine non satisfait', { x: 4.42, y: 6.85, w: 2.1, h: 0.32, fontFace: AR, fontSize: 13, color: '000000', margin: 0 });
          s.addShape('rect', { x: 6.8, y: 6.93, w: 0.16, h: 0.16, fill: { color: GRN }, line: { color: GRN } }); s.addText('Domaine satisfait', { x: 7.02, y: 6.85, w: 2, h: 0.32, fontFace: AR, fontSize: 13, color: '000000', margin: 0 });
        } else s.addChart(P.charts.BAR, barData, Object.assign({ barDir: 'col', chartColors: colors }, common));
      } else {
        var cols = ['2E75B6', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
        s.addChart(P.charts.BAR, spec.series.map(function (x) { return { name: x.name, labels: spec.labels, values: x.values.map(function (v) { return isNum(v) ? v : 0; }) }; }), { x: 0.6, y: 1.8, w: W - 1.2, h: 5.0, barDir: 'col', chartColors: cols.slice(0, spec.series.length), showLegend: true, legendPos: 'b', legendFontSize: 12, valAxisHidden: true, valGridLine: { style: 'none' }, catAxisLabelFontSize: 12, showValue: true, dataLabelFontSize: 11, dataLabelFormatCode: spec.integer ? '0' : '0.0', valAxisMinVal: 0, valAxisMaxVal: spec.integer ? undefined : 100, barGapWidthPct: 60 });
      }
    }
    function tableSlide(title, head, rows, lastBold) {
      var per = 10, nc = head.length, chunks = Math.max(1, Math.ceil(rows.length / per));
      for (var k = 0; k < chunks; k++) {
        var part = rows.slice(k * per, (k + 1) * per), s = frame(section ? section : null, title + (chunks > 1 ? ' (' + (k + 1) + '/' + chunks + ')' : ''), 11.5);
        var fW = nc <= 3 ? 6 : Math.min(3.6, (W - 1.6) * 0.28), colW = [fW].concat(new Array(nc - 1).fill((W - 1.6 - fW) / Math.max(1, nc - 1)));
        var data = [head.map(function (c) { return { text: String(c), options: { bold: true, color: '000000', fill: { color: '2E75B6' }, align: 'center', valign: 'middle' } }; })];
        part.forEach(function (r, i) { var last = lastBold && k === chunks - 1 && i === part.length - 1; data.push(r.map(function (c, j) { return { text: String(c), options: { bold: last, align: j ? 'center' : 'left', valign: 'middle', fill: { color: last ? 'D9E2F3' : 'FFFFFF' } } }; })); });
        s.addTable(data, { x: 0.8, y: 1.95, w: W - 1.6, colW: colW, fontFace: AR, fontSize: nc >= 7 ? 11 : 13, border: { type: 'solid', pt: 0.75, color: '000000' }, rowH: 0.4, autoPage: false });
      }
    }
    /* ----- présentation hôpital : plan des présentations HZ 2026 (Kandi, Malanville, Pobè, Bassila) ----- */
    function hospDeck() {
      var c = res.ctx, ci = c.ci, data = c.data, P = c.P, T = root.HZT || {}, HZ = c.HZ, Y = c.edition, HKs = ['usagers', 'personnel', 'communaute'];
      var LAB = root.HLABELS || {}, labH = function (k) { return String(LAB[k] || k).replace(/\s+/g, ' ').replace(/\?$/, ' ?'); };
      var split = ci.usagers && ci.usagers.hospitalise && ci.usagers.hospitalise.n && ci.usagers.ambulatoire && ci.usagers.ambulatoire.n;
      var PLN = ['INTRODUCTION', 'CADRE CONCEPTUEL', 'OBJECTIFS', 'METHODES', 'RESULTATS', 'SUGGESTION/RECOMMANDATIONS', 'CONCLUSION'], pl = frame('Plan', null), c6 = ['ED7D31', '70AD47', 'FFC000', '7030A0', '2E75B6', 'C00000', '00B0F0'];
      PLN.forEach(function (t, i) { pl.addText(t, { x: 3.7, y: 1.2 + i * 0.78, w: 5.9, h: 0.55, fontFace: AR, fontSize: 16, bold: true, align: 'center', valign: 'middle', color: '000000', fill: { color: 'FFFFFF' }, line: { color: c6[i], width: 2 }, rectRadius: 0.2 }); });
      var sub = function (t) { return c.sub(t); };
      divider('Introduction & Cadre conceptuel');
      textSlide('Introduction', [sub(T.intro1 || '').split('. ').slice(0, 4).join('. ') + '.', c.fix("L'Hôpital de zone de " + c.nm) + ' a initié, pour le compte de l’année ' + Y + ', une enquête de satisfaction des clients afin de prouver scientifiquement les faiblesses et les domaines de soins à améliorer pour le bien-être des populations.']);
      if (root.CADRE_IMG && root.CADRE_IMG.hopital) { var scc = frame('Chaîne de production de la satisfaction', null); try { scc.addImage({ data: root.CADRE_IMG.hopital, x: 1.6, y: 1.5, w: W - 3.2, h: 5.2, sizing: { type: 'contain', w: W - 3.2, h: 5.2 } }); } catch (er) {} }
      else textSlide('Cadre conceptuel', (T.cadre || []).filter(function (x) { return x.t === 'p'; }).slice(0, 4).map(function (x) { return sub(x.text); }));
      if (root.CADRE_IMG && root.CADRE_IMG.hopital && (T.cadre || []).length) longText('Cadre conceptuel', 'Description du cadre conceptuel', (T.cadre || []).filter(function (x) { return x.t === 'p'; }).map(function (x) { return sub(x.text); }));
      divider('Objectifs');
      bullets('Objectifs', ['**Objectif général :** Evaluer la satisfaction des usagers à l’' + HZ + ' en ' + Y + '.', 'Déterminer le niveau de satisfaction des usagers en cours de séjour (hospitalisés et ambulatoires), usagers exéatés et usagers professionnels sur les prestations de soins à l’' + HZ + ' ;', 'Déterminer les domaines d’insatisfaction des usagers à l’' + HZ + ' ;', 'Identifier quelques facteurs influençant la satisfaction des usagers ;', 'Proposer des approches d’amélioration de la satisfaction de l’' + HZ + '.'], 16);
      divider('Méthodes');
      if (P.presZone) longText('Cadre d’étude', 'Présentation de la zone sanitaire ' + c.zone, String(P.presZone).split(/\n+/));
      var cmz = u8(P.carte); if (cmz) imgSlide('Cadre d’étude', 'Carte géographique de la Zone Sanitaire ' + c.zone, cmz);
      if (P.presHopital) longText('Cadre d’étude', c.fix('Présentation de l’hôpital de zone ' + c.zone), String(P.presHopital).split(/\n+/));
      var phz = u8(P.photo); if (phz) imgSlide('Cadre d’étude', c.fix('Hôpital de zone de ' + c.nm), phz);
      var sz = frame('Méthodes', 'Présentation de l’' + HZ, 8);
      sz.addText([P.superficie ? 'Superficie : ' + P.superficie : '', P.population ? 'Population estimée : ' + P.population + ' habitants' + (B.density(P).dens ? ' (densité : ' + B.fN(B.density(P).dens) + ' hab./km²)' : '') : '', P.populationCible ? 'Population cible : ' + P.populationCible : '', P.nbFsPub ? P.nbFsPub + ' formations sanitaires publiques' + (P.nbFsPriv ? ' et ' + P.nbFsPriv + ' privées' : '') : '', 'Hôpital de première référence pour la zone sanitaire ' + c.zone].filter(Boolean).map(function (t) { return { text: t, options: { bullet: true, breakLine: true } }; }), { x: 0.8, y: 1.9, w: 5.8, h: 4.6, fontFace: AR, fontSize: 16, color: '1F2937', valign: 'top', paraSpaceAfter: 10 });
      var cm = u8(P.carte); if (cm) { try { sz.addImage({ data: cm, x: 7.0, y: 1.9, w: 5.6, h: 4.7, sizing: { type: 'contain', w: 5.6, h: 4.7 } }); } catch (er) {} }
      (function () { var ps = frame('Méthodes', 'Critères de pondération', 10); ps.addText([{ text: 'Chez les patients', options: { bold: true, breakLine: true, fontSize: 18 } }, { text: 'Pas du tout compétents = 0 ; Compétents = 0,5 ; Très compétents = 1', options: { bullet: true, breakLine: true, fontSize: 16 } }, { text: 'Très chers = 0 ; Chers = 0,5 ; Abordables = 1', options: { bullet: true, breakLine: true, fontSize: 16 } }, { text: 'Chez le personnel', options: { bold: true, breakLine: true, fontSize: 18 } }, { text: 'Non = 0 ; Pas tellement = 0,5 ; Oui = 1', options: { bullet: true, breakLine: true, fontSize: 16 } }, { text: 'Mauvaises = 0 ; Acceptables = 0,5 ; Bonnes = 1', options: { bullet: true, breakLine: true, fontSize: 16 } }], { x: 0.9, y: 1.9, w: W - 1.8, h: 4.6, fontFace: AR, color: '1F2937', valign: 'top', paraSpaceAfter: 10 }); })();
      bullets('Critères d’appréciation (Clients)', ['Accueil', 'Information sur les soins', 'Prise en charge', 'Assurance de l’intimité', 'Efficacité des soins/prestations', 'Coût des soins', 'Disponibilité des médicaments', 'Environnement de séjour', 'Rapidité et l’intensité des prestations'], 15, null, 9);
      if (ci.personnel) bullets('Critères d’appréciation (Personnel)', ['Conditions de travail', 'Motivation au travail', 'Information', 'Compétence des collègues', 'Gestion de la ressource humaine'], 16);
      bullets('Population source de l’enquête', ((T.population || []).filter(function (x) { return x.t === 'ul'; })[0] || { items: [] }).items.map(sub), 16);
      var dJ = (data.start && data.end) ? Math.round((new Date(data.end) - new Date(data.start)) / 86400000) + 1 : 0;
      bullets('Echantillon et techniques', [ci.usagers.n + ' patients ou accompagnants' + (split ? ' (' + ci.usagers.hospitalise.n + ' hospitalisés contre ' + ci.usagers.ambulatoire.n + ' ambulatoires)' : '') + ' : Choix accidentel', c.n.communaute + ' patients en communauté : Choix accidentel', c.n.personnel + ' Personnels : Choix volontaire', 'Collecte digitalisée' + (dJ > 0 && dJ <= 31 ? ' pendant ' + dJ + ' jours' : '')], 16);
      bullets('Considérations éthiques', ['Consentement éclairé verbal des enquêtés.', 'Assurance de l’adhésion volontaire, de l’anonymat et de la confidentialité.', 'Autorisation de l’autorité administrative obtenue.'], 18);
      var rs = frame('Résultats', null); ['1. Description de la population', '2. Satisfaction des Patients', '3. Satisfaction des personnels', '4. Autres aspects'].forEach(function (t, i) { rs.addText(t, { x: 3.2, y: 1.5 + i * 0.9, w: 6.9, h: 0.6, fontFace: AR, fontSize: 18, bold: true, align: 'center', valign: 'middle', line: { color: c6[i], width: 2 }, rectRadius: 0.2 }); });
      var cnt = { 'Ambulatoire': split ? ci.usagers.ambulatoire.n : 0, 'Hospitalisés': split ? ci.usagers.hospitalise.n : ci.usagers.n, 'Communautés': c.n.communaute, 'Personnels': c.n.personnel };
      chartSlide('Résultats', { kind: 'bar', labels: Object.keys(cnt), values: Object.keys(cnt).map(function (k) { return cnt[k]; }), integer: true, keepOrder: true }, 'Description des enquêtés');
      function demoSlide(titre, d) {
        d = d || {}; var rows = [];
        [['Sexe', d.sexe], ['Âge', d.age], ['Profession', d.profession], ['Niveau d’instruction', d.instruction]].forEach(function (g) { var o = g[1] || {}, ks = Object.keys(o).sort(function (a, z) { return o[z] - o[a]; }).slice(0, g[0] === 'Sexe' || g[0] === 'Âge' ? 6 : 3), tt = Object.keys(o).reduce(function (a, k) { return a + o[k]; }, 0); ks.forEach(function (k) { rows.push([g[0] + ' : ' + k, String(o[k]), f1(B.pctOf(o[k], tt))]); }); });
        if (rows.length) tableSlide(titre, ['Caractéristique', 'Effectif', '%'], rows, false);
      }
      demoSlide('Description des Patients internes enquêtés', ci.usagers.demo);
      if (ci.communaute) demoSlide('Description des Communautés enquêtées', ci.communaute.demo);
      if (ci.personnel) demoSlide('Description des Personnels enquêtés', ci.personnel.demo);
      var CIBN = { usagers: 'Patients', personnel: 'Personnels', communaute: 'Communautés' };
      function sumV(o) { return Object.keys(o || {}).reduce(function (a, z) { return a + o[z]; }, 0); }
      function domSlides(k, tOver, svc, noDetail) {
        var t = tOver || ci[k]; if (!t || !t.n) return; var sp = k === 'usagers' && (tOver ? !!(t.hospitalise && t.hospitalise.n && t.ambulatoire && t.ambulatoire.n) : split);
        if (!noDetail) divider(svc ? 'Service : ' + svc : CIBN[k]);
        if (noDetail) { var TT1 = root.CroisesHop && root.CroisesHop.tenues(t.tenues); if (TT1) tableSlide('Tenue des agents qui parlent mal des patients', TT1.head, TT1.rows.concat([TT1.total]), true); }
        if (!noDetail) t.cats.forEach(function (cn, di) {
          var items = t.all.items[cn] || [], ih = sp ? t.hospitalise.items[cn] || [] : [], ia = sp ? t.ambulatoire.items[cn] || [] : [], na = function (v) { return isNum(v) ? f1(v) : 'NA'; };
          var rows = items.map(function (it, j) { var l = [shortT(it.t || labH(it.c), 95)]; if (sp) l.push(na(ih[j] ? ih[j].s : null), na(ia[j] ? ia[j].s : null)); l.push(f1(it.s)); return l; });
          rows.push([cn].concat(sp ? [na(t.hospitalise.cats[cn]), na(t.ambulatoire.cats[cn])] : [], [f1(t.all.cats[cn])]));
          var head = [k === 'usagers' ? 'Client' : CIBN[k]].concat(sp ? ['Hospitalisés', 'Ambulatoires'] : [], ['Moyenne']), ch = Math.ceil(rows.length / 12), per = Math.ceil(rows.length / ch);
          for (var q = 0; q < ch; q++) {
            var part = rows.slice(q * per, (q + 1) * per), s = frame('Résultats', (di + 1) + '. ' + cn + (svc ? ' — ' + svc : '') + (ch > 1 ? ' (' + (q + 1) + '/' + ch + ')' : ''), 9);
            var colW = sp ? [7.3, 1.7, 1.7, 1.4] : [10.6, 1.6], data2 = [head.map(function (h) { return { text: h, options: { bold: true, color: '000000', fill: { color: '2E75B6' }, align: 'center', valign: 'middle' } }; })];
            part.forEach(function (r, i) { var last = q === ch - 1 && i === part.length - 1; data2.push(r.map(function (x, j) { return { text: String(x), options: { bold: last, align: j ? 'center' : 'left', valign: 'middle', fill: { color: last ? 'D9E2F3' : 'FFFFFF' } } }; })); });
            s.addTable(data2, { x: 0.6, y: 1.95, w: colW.reduce(function (a, z) { return a + z; }, 0), colW: colW, fontFace: AR, fontSize: 11, border: { type: 'solid', pt: 0.75, color: '000000' }, rowH: 0.4, autoPage: false });
          }
          var TT = k === 'usagers' && di === 0 && !svc && root.CroisesHop && root.CroisesHop.tenues(t.tenues);
          if (TT) tableSlide('Tenue des agents qui parlent mal des patients', TT.head, TT.rows.concat([TT.total]), true);
        });
        if (!svc) divider('Evaluation de la satisfaction globale ' + ({ usagers: 'des patients', personnel: 'des personnels', communaute: 'des communautés' })[k]);
        var sc = t.cats.map(function (n) { return t.all.cats[n]; });
        chartSlide('Résultats', { kind: 'bar', labels: t.cats, values: sc, mean: t.all.o, keepOrder: true }, 'Evaluation globale de la satisfaction chez ' + (svc ? 'les patients du service ' + svc : ({ usagers: 'les patients', personnel: 'les personnels', communaute: 'les communautés' })[k]) + ' : ' + f1(t.all.o) + ' %');
        if (k === 'usagers' && !svc && ci.usagers.autres) {
          divider('Pratiques parallèles');
          var AA = ci.usagers.autres, nU = ci.usagers.n || 1, ci1 = function (o, v) { var q = 0; Object.keys(o || {}).forEach(function (z) { if (z.toLowerCase() === v) q += o[z]; }); return q; };
          var vi = ci1(AA.AA1, 'oui'), dt = ci1(AA.AA2, 'oui'), sc2 = ci1(AA.AA3, 'oui'), nj = ci1(AA.AA4, 'non'), nsp = ci1(AA.AA1, 'ne sait pas') + ci1(AA.AA2, 'ne sait pas') + ci1(AA.AA3, 'ne sait pas');
          var ps2 = frame('Résultats', 'Pratiques parallèles', 9);
          ps2.addText('Seuls ' + vi + ' patients (' + f1(B.pctOf(vi, nU)) + ' %) ont déclaré avoir été victimes de vente illicite de médicaments, ' + dt + ' de détournement et ' + sc2 + ' de sollicitation de cadeaux ; ' + nj + ' patients (' + f1(B.pctOf(nj, nU)) + ' %) n’ont pas reçu de justificatif de paiement.' + (nsp ? ' Environ ' + f1(B.pctOf(nsp, nU * 3)) + ' % ne savaient pas.' : ''), { x: 0.9, y: 1.9, w: W - 1.8, h: 2.0, fontFace: AR, fontSize: 18, color: '1F2937', valign: 'top' });
          var prr = [['Vente illicite de médicament', String(vi), f1(B.pctOf(vi, nU))], ['Détournement des malades', String(dt), f1(B.pctOf(dt, nU))], ['Sollicitation de cadeaux', String(sc2), f1(B.pctOf(sc2, nU))], ['Prestation non justifiée', String(nj), f1(B.pctOf(nj, nU))]];
          var pd = [['Pratique signalée', 'Oui (n)', '%'].map(function (h) { return { text: h, options: { bold: true, fill: { color: '2E75B6' }, align: 'center' } }; })]; prr.forEach(function (x) { pd.push(x.map(function (v, j2) { return { text: v, options: { align: j2 ? 'center' : 'left' } }; })); });
          ps2.addTable(pd, { x: 1.6, y: 4.0, w: W - 3.2, colW: [(W - 3.2) - 4.4, 2.2, 2.2], fontFace: AR, fontSize: 14, border: { type: 'solid', pt: 0.75, color: '000000' }, rowH: 0.4 });
          var TP = root.CroisesHop && root.CroisesHop.pratiques(ci.usagers.pratSvc);
          if (TP) tableSlide('Pratiques parallèles par service', TP.head, TP.rows);
        }
      }
      var PSV = c.P && c.P.parService && ci.usagers.parService && ci.usagers.parService.services && ci.usagers.parService.services.length ? ci.usagers.parService : null;
      if (PSV) {
        var okS = PSV.services.filter(function (x) { return x.t && x.t.n; });
        divider('Patients : analyse par service');
        chartSlide('Résultats', { kind: 'bar', labels: okS.map(function (x) { return x.nom; }), values: okS.map(function (x) { return x.t.all.o; }), mean: ci.usagers.all.o, keepOrder: false }, 'Satisfaction des patients selon le service consulté');
        tableSlide('Satisfaction des patients par service', ['Service', 'Patients (n)', 'Taux global (%)'], okS.map(function (x) { return [x.nom, String(x.n), f1(x.t.all.o)]; }), false);
        okS.forEach(function (x) { domSlides('usagers', x.t, x.nom); });
        domSlides('usagers', null, null, true);
      } else domSlides('usagers');
      domSlides('communaute'); domSlides('personnel');
      var cib = HKs.filter(function (k) { return ci[k] && ci[k].n; });
      divider('Evaluation de la satisfaction globale des usagers');
      chartSlide('Résultats', { kind: 'bar', labels: cib.map(function (k) { return ({ usagers: 'Patients', personnel: 'Personnels', communaute: 'Communautés' })[k]; }).concat(['Satisfaction globale']), values: cib.map(function (k) { return ci[k].all.o; }).concat([data.combined]), mean: data.combined, keepOrder: true }, 'Evaluation globale de la satisfaction chez les usagers : ' + f1(data.combined) + ' %');
      var cols = (data.manual || []).map(function (x) { return { label: x.label, d: x }; }); if (data.compare && !data.compare._fromManual && isNum(data.compare.combined)) cols.push({ label: data.compare.labels.join(' + '), d: data.compare }); (data.byPeriod || []).forEach(function (p) { cols.push({ label: p.label, d: p }); });
      if (cols.length) {
        var last = cols[cols.length - 1], cur = (data.byPeriod || []).length ? 'Ensemble' : Y;
        tableSlide('Comparaison ' + cols[0].label + ' Vs ' + ((data.byPeriod || []).length ? c.periode : Y), ['Période', 'Niveau de satisfaction (%)', 'Évolution (points)'], cols.map(function (x) { return [x.label, f1(x.d.combined), '']; }).concat([[cur, f1(data.combined), B.delta(data.combined, cols[0].d.combined)]]), true);
      }
      if (ci.usagers.autres) {
        var A2 = ci.usagers.autres, i1 = A2.I1 || {}, i2 = A2.I2 || {}, t1 = sumV(i1), t2 = sumV(i2), cmN = ci.communaute ? ci.communaute.n : 0, cmR = ci.communaute && ci.communaute.raisons || {}, aut = cmR["J'ai déjà choisi un autre centre"] || 0;
        var rU = ci.usagers.raisons || {}, kU = Object.keys(rU).sort(function (x, z) { return rU[z] - rU[x]; }), kC = Object.keys(cmR).sort(function (x, z) { return cmR[z] - cmR[x]; });
        var as = frame('Résultats', 'Adoption / Fidélisation', 9);
        as.addText('Parmi les usagers enquêtés, ' + f1(B.pctOf(i1.Oui || 0, t1)) + ' % des patients' + (cmN ? ' et ' + f1(100 - B.pctOf(aut, cmN)) + ' % des communautés' : '') + ' ont déclaré qu’ils adopteraient l’hôpital pour les soins à cause de leur niveau de satisfaction et sa réputation et pensent à ' + f1(B.pctOf(i2.Oui || 0, t2)) + ' % le recommander à d’autres personnes.', { x: 0.9, y: 1.8, w: W - 1.8, h: 1.9, fontFace: AR, fontSize: 18, color: '1F2937', valign: 'top' });
        as.addText([{ text: 'Raison de consultation', options: { bold: true, breakLine: true, fontSize: 18 } }, { text: 'Raisons principales : ' + (kU.length ? kU[0] + ' (' + f1(B.pctOf(rU[kU[0]], ci.usagers.n)) + ' % des patients)' + (kU[1] ? ', ' + kU[1] + ' (' + f1(B.pctOf(rU[kU[1]], ci.usagers.n)) + ' %)' : '') : '—') + (kC.length && cmN ? ' ; communautés : ' + kC[0] + ' (' + f1(B.pctOf(cmR[kC[0]], cmN)) + ' %)' + (kC[1] ? ' et ' + kC[1] + ' (' + f1(B.pctOf(cmR[kC[1]], cmN)) + ' %)' : '') : '') + '.', options: { fontSize: 16 } }], { x: 0.9, y: 4.0, w: W - 1.8, h: 2.4, fontFace: AR, color: '1F2937', valign: 'top', paraSpaceAfter: 8, line: { color: ORG, width: 1 } });
      }
      (function () {
        var V = root.RapportVerb; if (!V) return;
        var NM = { usagers: ['Ce qui a marqué négativement les patients', 'Ce que suggèrent les patients'], personnel: ['Ce qui frustre le personnel', 'Ce que proposent les personnels pour améliorer la satisfaction'], communaute: ['Ce que les communautés ont critiqué', 'Ce que proposent les communautés pour améliorer la satisfaction'] };
        function verbSlide(titre, th) {
          var rows = th.length ? th : [{ domaine: 'Aucune réponse recueillie', motifs: [], verbatims: [], n: 0 }];
          for (var i = 0; i < rows.length; i += 2) {
            var s = frame('Résultats', titre + (rows.length > 2 ? ' (' + (i / 2 + 1) + '/' + Math.ceil(rows.length / 2) + ')' : ''), 11.5), d = [['Domaine d’insatisfaction', 'Motifs cités', 'Verbatims'].map(function (h) { return { text: h, options: { bold: true, fill: { color: '2E75B6' }, align: 'center', valign: 'middle' } }; })];
            rows.slice(i, i + 2).forEach(function (g) { d.push([{ text: g.domaine, options: { align: 'left', valign: 'middle', bold: true } }, { text: V.motifsTexte(g), options: { align: 'left', valign: 'middle' } }, { text: V.enumerer(g.verbatims), options: { align: 'left', valign: 'middle', italic: true } }]); });
            s.addTable(d, { x: 0.6, y: 1.9, w: W - 1.2, colW: [2.8, 3.2, W - 1.2 - 6], fontFace: AR, fontSize: 12, border: { type: 'solid', pt: 0.75, color: '000000' }, rowH: 0.7, autoPage: false });
          }
        }
        ['usagers', 'personnel', 'communaute'].forEach(function (k) {
          var t = ci[k]; if (!t || !t.n) return; var sp = V.split(t.texts);
          verbSlide(NM[k][0], V.parDomaine(sp.neg, 'neg', 4)); verbSlide(NM[k][1], V.parDomaine(sp.sug, 'sug', 4));
        });
      })();
      for (var rp = 0; rp < res.recos.length; rp += 2) {
        var rec = frame('Recommandations', c.fix('Administration de l’hôpital de zone de ' + c.nm), 9);
        rec.addText(res.recos.slice(rp, rp + 2).map(function (t) { return { text: t, options: { bullet: true, breakLine: true, fontSize: 15 } }; }), { x: 0.9, y: 1.9, w: W - 1.8, h: 4.8, fontFace: AR, color: '1F2937', valign: 'top', paraSpaceAfter: 10, fill: { color: 'F2F2F2' }, line: { color: ORG, width: 1 }, fit: 'shrink' });
      }
      var low = (function () { var best = null; cib.forEach(function (k) { ci[k].cats.forEach(function (n) { var s = ci[k].all.cats[n]; if (isNum(s) && (!best || s < best.s)) best = { n: n, s: s }; }); }); return best; })();
      var cc = frame('Conclusion', null); cc.addText([{ text: 'Niveau global de satisfaction des usagers en ' + Y + ' : ' + f1(data.combined) + ' % (' + B.qual(data.combined) + ')', options: { bold: true, breakLine: true, fontSize: 22 } }].concat(cib.map(function (k) { return { text: ({ usagers: 'Patients', personnel: 'Personnels', communaute: 'Communautés' })[k] + ' : ' + f1(ci[k].all.o) + ' %', options: { bullet: true, breakLine: true, fontSize: 18 } }; })).concat(low ? [{ text: 'Domaine le moins bien noté : ' + low.n + ' (' + f1(low.s) + ' %)', options: { bullet: true, breakLine: true, fontSize: 18 } }] : []), { x: 1.2, y: 1.5, w: W - 2.4, h: 5, fontFace: AR, color: '1F2937', valign: 'top', paraSpaceAfter: 12, line: { color: ORG, width: 1.5 }, fit: 'shrink' });
      divider('Merci pour votre attention');
    }
    /* ----- couverture ----- */
    var cv = P.addSlide(); cv.background = { color: 'FFFFFF' };
    if (cab) cv.addImage({ data: cab, x: 0.3, y: 0.25, w: 4.4, h: 0.59 });
    var lg = u8(m.logo); if (lg) cv.addImage({ data: lg, x: W - 1.7, y: 0.2, w: 1.2, h: 1.2, sizing: { type: 'contain', w: 1.2, h: 1.2 } });
    cv.addText(noAcc(m.scope === 'hopital' ? (res.ctx && res.ctx.fix || String)('Evaluation de la satisfaction des usagers de l’hôpital de zone de ' + (res.ctx && res.ctx.nm ? res.ctx.nm : m.structure)) : 'Evaluation de la satisfaction des usagers de la zone sanitaire ' + m.structure), { x: 1.4, y: 1.6, w: W - 2.8, h: 1.8, fontFace: AR, fontSize: 30, bold: true, color: NAVY, align: 'center', valign: 'middle', fill: { color: 'DEEAF6' }, line: { color: NAVY, width: 2 }, fit: 'shrink' });
    cv.addText('Edition ' + m.edition + (m.scope === 'hopital' ? '' : (m.sub && /—/.test(m.sub) ? '  —  ' + m.sub.split('—')[1].trim() : '')), { x: 2, y: 3.75, w: W - 4, h: 0.5, fontFace: AR, fontSize: 20, color: '1F2937', align: 'center' });
    cv.addText([{ text: 'Réalisée par : ', options: { bold: true, underline: true } }, { text: m.consultant }], { x: 2, y: 4.35, w: W - 4, h: 0.45, fontFace: AR, fontSize: 16, align: 'center' });
    cv.addText([{ text: 'Présentateur :', options: { bold: true, underline: true, breakLine: true } }, { text: m.presentateur }], { x: 1.6, y: 5.0, w: 4.5, h: 0.9, fontFace: AR, fontSize: 15, align: 'center' });
    cv.addText([{ text: 'Commanditée par :', options: { bold: true, underline: true, breakLine: true } }, { text: m.commanditaire }], { x: 7.2, y: 5.0, w: 4.8, h: 0.9, fontFace: AR, fontSize: 15, align: 'center' });
    cv.addText(((m.cover && m.cover.date) || '').replace(/^Réalisation : /, ''), { x: W - 3.2, y: 6.9, w: 2.8, h: 0.35, fontFace: AR, fontSize: 12, align: 'right', color: '404040' });
    if (m.draft) cv.addText('VERSION PROVISOIRE — données arrêtées au ' + new Date(m.generatedAt || Date.now()).toLocaleDateString('fr-FR'), { x: 3.4, y: 6.2, w: 6.5, h: 0.45, fontFace: AR, fontSize: 14, bold: true, color: RED, align: 'center', valign: 'middle', line: { color: RED, width: 1.5 } });
    if (m.scope === 'hopital') { hospDeck(); return P.write({ outputType: 'blob' }); }
    /* ----- plan ----- */
    var plan = M.blocks.filter(function (x) { return x.t === 'h1' && !/^(Annexes|Justification|Cadre conceptuel|Objectifs)$/.test(x.text); }).map(function (x) { return noAcc(x.text.replace(/^Résultats.*$/, 'Résultats').replace(/^Méthodologie$/, 'Méthodes')); });
    var pl = frame('Plan', null), cols6 = ['ED7D31', '70AD47', 'FFC000', '7030A0', '2E75B6', 'C00000', '00B0F0'];
    plan.forEach(function (t, i) { pl.addText(t, { x: 3.7, y: 1.2 + i * 0.78, w: 5.9, h: 0.55, fontFace: AR, fontSize: 16, bold: true, align: 'center', valign: 'middle', color: '000000', fill: { color: 'FFFFFF' }, line: { color: cols6[i % cols6.length], width: 2 }, rectRadius: 0.2 }); });
    /* ----- corps ----- */
    var blocks = M.blocks, i, TXT = { 'Introduction': 1, 'Justification': 1, 'Cadre conceptuel': 1, 'Objectifs': 1, 'Conclusion': 1, 'Recommandations': 1, "Cadre d'étude": 1 };
    for (i = 0; i < blocks.length; i++) {
      var x = blocks[i];
      if (x.t === 'h1') {
        section = noAcc(x.text.replace(/^Résultats.*$/, 'Résultats').replace(/^Méthodologie$/, 'Méthodes'));
        if (x.text === 'Recommandations') { bullets('Suggestions / recommandations', res.recos, 16); continue; }
        if (x.text === 'Annexes') break;
        if (/^(Cadre conceptuel|Cadre d['’]étude)$/.test(x.text)) { i = richSection(x.text, i, blocks) - 1; continue; }
        if (TXT[x.text]) {
          var items = [], j = i + 1;
          while (j < blocks.length && blocks[j].t !== 'h1') { var y = blocks[j]; if (y.t === 'ul') items = items.concat(y.items); else if (y.t === 'p' && items.length < 10) items.push(y.text.split('\n')[0]); j++; }
          if (/^(Introduction|Justification|Cadre conceptuel|Conclusion)$/.test(x.text)) textSlide(x.text, items.slice(0, 4)); else bullets(x.text, items.slice(0, 12), 16);
          i = j - 1; continue;
        }
        if (x.text === 'Méthodologie') {
          divider('Méthodes');
          var k = i + 1, its = [];
          while (k < blocks.length && blocks[k].t !== 'h1') { var yy = blocks[k]; if (yy.t === 'h2' && !/^(Variables|Calendrier|Considérations)/.test(yy.text)) { its.push({ h: yy.text, t: [] }); } else if (its.length && (yy.t === 'p' || yy.t === 'ul')) { (yy.t === 'ul' ? yy.items : [yy.text.split('\n')[0]]).forEach(function (z) { if (its[its.length - 1].t.length < 3) its[its.length - 1].t.push(z); }); } else if (yy.t === 'h2' && /^Variables/.test(yy.text)) { its.push({ h: 'Variables de l’évaluation', t: [] }); } k++; }
          for (var q = 0; q < its.length; q += 2) { var s2 = frame('Méthodes', null); var chunk = its.slice(q, q + 2); s2.addText(chunk.map(function (c) { return [{ text: c.h, options: { bold: true, color: RED, breakLine: true, fontSize: 17 } }].concat(c.t.map(function (t) { return { text: shortT(t, 330), options: { bullet: true, breakLine: true, fontSize: 14 } }; })); }).reduce(function (a, z) { return a.concat(z); }, []), { x: 0.9, y: 1.3, w: W - 1.8, h: 5.5, fontFace: AR, color: '1F2937', valign: 'top', paraSpaceAfter: 6, fit: 'shrink' }); }
          i = k - 1; continue;
        }
        divider((x.num ? x.num + ' ' : '') + x.text);
      } else if (x.t === 'h2' && /^(Présentation|Synthèse|Comparaison|Évolution|Description|Satisfaction|Niveau)/.test(x.text)) divider(x.text);
      else if (x.t === 'image') { var si = frame(section || 'Présentation', x.caption, 10.5); try { si.addImage({ data: x.src, x: 2.2, y: 1.85, w: W - 4.4, h: 4.9, sizing: { type: 'contain', w: W - 4.4, h: 4.9 } }); } catch (er) {} }
      else if (x.t === 'chart') chartSlide(section || 'Résultats', x.spec, x.caption.replace(/, (20\d\d)$/, ''));
      else if (x.t === 'table') {
        if (x.head[0] === 'Formation sanitaire' && x.head.length === 3) {
          var rows = x.rows.slice(0, -1), avg = parseFloat(String(x.rows[x.rows.length - 1][2]).replace(',', '.'));
          chartSlide(section || 'Résultats', { kind: 'bar', labels: rows.map(function (r) { return r[0]; }), values: rows.map(function (r) { var v = parseFloat(String(r[2]).replace(',', '.')); return isNum(v) ? v : null; }), mean: avg }, fsTitle(x.caption));
        } else if (x.head.length <= 8 && x.rows.length <= 40 && !/profession|commune de résidence/.test(x.caption) && x.head[0] !== 'Question') tableSlide(x.caption, x.head, x.rows, x.lastBold);
      }
    }
    divider('Merci pour votre attention');
    return P.write({ outputType: 'blob' });
  }
  root.RapportPpt = { toPptx: toPptx, loadCabinet: loadCabinet };
})(typeof window !== 'undefined' ? window : globalThis);
