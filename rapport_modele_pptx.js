/* rapport_modele_pptx.js (v98) — PowerPoint « hôpital » généré À PARTIR DU CANEVAS (modele/modele_hopital.pptx, rapport HZ-Kandi 2026).
 * On ne reconstruit pas les slides : on ouvre le fichier modèle (zip) et on remplace uniquement les données :
 * textes, cellules des tableaux, valeurs et couleurs des graphiques. Polices, images, positions, encadrés = ceux du canevas.
 * Les slides sans données (ex. pas de personnel, pas de comparaison, pas de verbatims) sont supprimées. */
(function (root) {
  'use strict';
  var NA = 'http://schemas.openxmlformats.org/drawingml/2006/main', NP = 'http://schemas.openxmlformats.org/presentationml/2006/main',
    NC = 'http://schemas.openxmlformats.org/drawingml/2006/chart', NR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    NREL = 'http://schemas.openxmlformats.org/package/2006/relationships', NCT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  var GREEN = '00B050', RED = 'FF0000';

  function parse(s) { return new root.DOMParser().parseFromString(s, 'application/xml'); }
  function ser(d) { return new root.XMLSerializer().serializeToString(d); }
  function kids(el, ns, name) { var o = []; for (var n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && n.localName === name && (!ns || n.namespaceURI === ns)) o.push(n); return o; }
  function all(el, ns, name) { return Array.prototype.slice.call(el.getElementsByTagNameNS(ns, name)); }
  function isNum(v) { return typeof v === 'number' && isFinite(v); }
  function f1(v) { return isNum(v) ? (Math.round(v * 10) / 10).toFixed(1).replace('.', ',') : 'NA'; }
  function pct(v) { return isNum(v) ? f1(v) + '%' : 'NA'; }
  function mk(doc, ns, q) { return doc.createElementNS(ns, q); }
  function esc(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

  /* ---------- texte (paragraphes / runs) ---------- */
  function runText(r) { var t = kids(r, NA, 't')[0]; return t ? t.textContent : ''; }
  function setRun(r, s) { var t = kids(r, NA, 't')[0]; if (!t) { t = mk(r.ownerDocument, NA, 'a:t'); r.appendChild(t); } t.textContent = s; }
  function setPText(p, text) {
    var doc = p.ownerDocument, runs = kids(p, NA, 'r');
    if (!runs.length) {
      var end = kids(p, NA, 'endParaRPr')[0], r = mk(doc, NA, 'a:r'), rp = mk(doc, NA, 'a:rPr');
      if (end) { for (var i = 0; i < end.attributes.length; i++) rp.setAttribute(end.attributes[i].name, end.attributes[i].value); for (var n = end.firstChild; n; n = n.nextSibling) rp.appendChild(n.cloneNode(true)); }
      r.appendChild(rp); r.appendChild(mk(doc, NA, 'a:t'));
      if (end) p.insertBefore(r, end); else p.appendChild(r);
      runs = [r];
    }
    setRun(runs[0], text);
    for (var j = 1; j < runs.length; j++) p.removeChild(runs[j]);
    kids(p, NA, 'br').forEach(function (b) { p.removeChild(b); });
  }
  /** Remplace un texte (chaîne ou regex) en conservant la mise en forme des runs. */
  function replaceAcross(p, search, to) {
    var re = search instanceof RegExp ? new RegExp(search.source, search.flags.replace('g', '')) : new RegExp(esc(search)), guard = 0, any = false;
    while (guard++ < 40) {
      var runs = kids(p, NA, 'r'), txt = runs.map(runText), joined = txt.join(''), m = re.exec(joined);
      if (!m) break; any = true;
      var s = m.index, e = s + m[0].length, off = 0, repl = typeof to === 'function' ? to(m[0]) : to, done = false;
      for (var i = 0; i < runs.length; i++) {
        var a = off, b = off + txt[i].length; off = b;
        if (b <= s || a >= e) continue;
        if (a <= s && b >= e) { setRun(runs[i], txt[i].slice(0, s - a) + repl + txt[i].slice(e - a)); done = true; break; }
        if (a <= s) { setRun(runs[i], txt[i].slice(0, s - a) + repl); } else if (b >= e) { setRun(runs[i], txt[i].slice(e - a)); } else setRun(runs[i], '');
      }
      if (!done && !runs.length) break;
      if (repl.indexOf(m[0]) >= 0 && m[0].length) break;
    }
    return any;
  }
  function replaceDoc(doc, search, to) { all(doc.documentElement, NA, 'p').forEach(function (p) { replaceAcross(p, search, to); }); }
  /* remplace l'ancien nom sans le dupliquer quand le nouveau le contient déjà (« Kandi » → « Kandi-Gogounou ») */
  function renommer(doc, ancien, nouveau) {
    all(doc.documentElement, NA, 'p').forEach(function (p) {
      var t = all(p, NA, 't').map(function (x) { return x.textContent; }).join('');
      if (ancien === nouveau || (nouveau.indexOf(ancien) >= 0 && t.indexOf(nouveau) >= 0)) return;
      replaceAcross(p, ancien, nouveau);
    });
  }
  function txBody(el) { for (var n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && n.localName === 'txBody') return n; return null; }
  function paras(sp) { var tb = txBody(sp); return tb ? kids(tb, NA, 'p') : []; }
  /** Remplace les paragraphes d'une forme : texts[i] -> paragraphe i (clone du dernier si besoin), l'excédent est supprimé. */
  function setParas(sp, texts) {
    var tb = txBody(sp), ps = paras(sp); if (!tb || !ps.length) return;
    texts.forEach(function (t, i) {
      var p = ps[i]; if (!p) { p = ps[ps.length - 1].cloneNode(true); tb.appendChild(p); ps.push(p); }
      setPText(p, t);
    });
    for (var j = ps.length - 1; j >= texts.length; j--) tb.removeChild(ps[j]);
  }
  function shape(doc, id) {
    var l = all(doc.documentElement, NP, 'cNvPr');
    for (var i = 0; i < l.length; i++) if (l[i].getAttribute('id') === String(id)) return l[i].parentNode.parentNode;
    return null;
  }

  /* ---------- tableaux ---------- */
  function setCell(tc, text) { var tb = txBody(tc); var p = kids(tb, NA, 'p')[0]; setPText(p, text); }
  /** Remplit un tableau : headRows = lignes d'en-tête conservées ; items = [[...]] ; dom = ligne finale (ou null) ; keepLabels = ne pas toucher la 1re colonne. */
  function fillTable(gf, headRows, items, dom, keepLabels) {
    var tbl = all(gf, NA, 'tbl')[0], rows = kids(tbl, NA, 'tr'), nT = rows.length - headRows - (dom ? 1 : 0), domRow = dom ? rows[rows.length - 1] : null;
    if (nT < 1) return;
    var nModele = nT; /* libellés du modèle gardés seulement si le nombre de lignes était déjà le bon */
    var tmpl = rows[headRows + nT - 1];
    while (nT < items.length) { var cl = tmpl.cloneNode(true); (domRow ? tbl.insertBefore(cl, domRow) : tbl.appendChild(cl)); nT++; rows = kids(tbl, NA, 'tr'); }
    while (nT > items.length && nT > 1) { tbl.removeChild(rows[headRows + nT - 1]); nT--; rows = kids(tbl, NA, 'tr'); }
    var same = keepLabels && nModele === items.length;
    items.forEach(function (d, i) {
      var tcs = kids(rows[headRows + i], NA, 'tc');
      d.forEach(function (v, j) { if (j === 0 && same) return; if (tcs[j]) setCell(tcs[j], v); });
    });
    if (dom) { var tcs = kids(domRow, NA, 'tc'); dom.forEach(function (v, j) { if (j === 0 && keepLabels) return; if (tcs[j]) setCell(tcs[j], v); }); }
  }

  /** Petit tableau placé sous le graphique de la slide 37. */
  function tableauXml(head, rows) {
    var X = function (t) { return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
    var W = 10972800, H = 320040, c1 = Math.round(W * 0.22), cr = Math.round(W * 0.08), mid = Math.floor((W - c1 - cr) / (head.length - 2));
    var larg = head.map(function (h, j) { return j === 0 ? c1 : j === head.length - 1 ? cr : mid; });
    var bord = ['L', 'R', 'T', 'B'].map(function (k) { return '<a:ln' + k + ' w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln' + k + '>'; }).join('');
    function ligne(cells, tete) {
      return '<a:tr h="' + H + '">' + cells.map(function (v, j) {
        return '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="' + (j ? 'ctr' : 'l') + '"/><a:r><a:rPr lang="fr-FR" sz="1400" b="' + (tete || !j ? 1 : 0) + '"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t>' + X(v) + '</a:t></a:r></a:p></a:txBody><a:tcPr anchor="ctr">' + bord + '<a:solidFill><a:srgbClr val="' + (tete ? 'DEEBF7' : 'FFFFFF') + '"/></a:solidFill></a:tcPr></a:tc>';
      }).join('') + '</a:tr>';
    }
    return '<p:graphicFrame xmlns:p="' + NP + '" xmlns:a="' + NA + '"><p:nvGraphicFramePr><p:cNvPr id="20" name="Tableau des pratiques par service"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="609600" y="4937760"/><a:ext cx="' + W + '" cy="' + H * (rows.length + 1) + '"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>' +
      larg.map(function (w) { return '<a:gridCol w="' + w + '"/>'; }).join('') + '</a:tblGrid>' + ligne(head, true) + rows.map(function (r) { return ligne(r, false); }).join('') + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
  }

  /** Ajuste le nombre de colonnes d'un tableau (clone la colonne 1) et répartit la largeur. */
  function setCols(gf, n, totOver) {
    var tbl = all(gf, NA, 'tbl')[0], grid = kids(tbl, NA, 'tblGrid')[0], gc = kids(grid, NA, 'gridCol'), tot = totOver || gc.reduce(function (a, g) { return a + Number(g.getAttribute('w')); }, 0);
    while (gc.length < n) {
      var cl = gc[1].cloneNode(true); kids(cl, NA, 'extLst').forEach(function (x) { cl.removeChild(x); }); grid.insertBefore(cl, gc[gc.length - 1]); gc = kids(grid, NA, 'gridCol');
      kids(tbl, NA, 'tr').forEach(function (tr) { var tcs = kids(tr, NA, 'tc'); tr.insertBefore(tcs[1].cloneNode(true), tcs[tcs.length - 1]); });
    }
    while (gc.length > n && gc.length > 2) {
      grid.removeChild(gc[gc.length - 2]); gc = kids(grid, NA, 'gridCol');
      kids(tbl, NA, 'tr').forEach(function (tr) { var tcs = kids(tr, NA, 'tc'); tr.removeChild(tcs[tcs.length - 2]); });
    }
    var first = Math.round(tot * 0.19), last = Math.round(tot * 0.08), mid = Math.floor((tot - first - last) / (n - 2));
    gc.forEach(function (g, i) { g.setAttribute('w', String(i === 0 ? first : i === n - 1 ? last : mid)); });
  }
  var TENUES = [['1', 'Tenue blanche manche courte'], ['2', 'Tenue blanche avec col vert'], ['3', 'Tenue blanche avec manche longue'], ['4', 'Tenue rose'], ['5', 'Tenue bleue'], ['6', 'Tenue verte'], ['couleur_cendre_kaki_chocolat', 'Couleur cendre/kaki/chocolat'], ['7', 'Tenue personnelle']];
  /* ---------- tableaux croisés (PowerPoint et Word) ---------- */
  var SERVICES = { '1': 'Urgences et Tri/Urgences', '2': 'Médecine', '3': 'Pédiatrie', '4': 'Maternité', '5': 'Ophtalmologie', '6': 'Nutrition', '7': 'Chirurgie', '8': 'Recouvrement', '9': 'Caisse/Pharmacie', '10': 'Contrôle et Poursuite', '11': 'Réanimation', '12': 'Stomatologie', '13': 'Kinésithérapie', '14': 'ORL', '15': 'Imagerie médicale', '16': 'Laboratoire', 'unit__de_tuberculose': 'Unité de Tuberculose', 'unit__de_dent': 'Unité de dent', 'unit__de_dents': 'Unité de dent', 'n_onatologie': 'Néonatologie', 'alafia': 'Alafia', 'gu_rite': 'Guérite', 'gu_rite_1': 'Guérite' };
  function total(o) { return Object.keys(o).reduce(function (a, k) { return a + o[k]; }, 0); }
  function plusGrand(o) { return function (a, b) { return total(o[b]) - total(o[a]) || a.localeCompare(b, 'fr'); }; }
  /** Tenues en lignes, services en colonnes. Seules les tenues et les services réellement cités apparaissent. */
  function croiseTenues(tv) {
    var parSvc = {}, parTenue = {}, norm = {}; TENUES.forEach(function (t) { norm[t[0]] = t[1]; });
    Object.keys(tv || {}).forEach(function (s0) {
      var s = SERVICES[s0] || s0;
      Object.keys(tv[s0]).forEach(function (t0) {
        var t = norm[t0] || t0, n = tv[s0][t0]; if (!n) return;
        (parSvc[s] = parSvc[s] || {})[t] = (parSvc[s][t] || 0) + n;
        (parTenue[t] = parTenue[t] || {})[s] = (parTenue[t][s] || 0) + n;
      });
    });
    var svs = Object.keys(parSvc).sort(plusGrand(parSvc)), tns = Object.keys(parTenue).sort(plusGrand(parTenue)); if (!svs.length) return null;
    var tot = svs.reduce(function (a, s) { return a + total(parSvc[s]); }, 0);
    return {
      services: svs, tenues: tns, n: tot, head: ['Tenue / Service'].concat(svs, ['Total']),
      rows: tns.map(function (t) { return [t].concat(svs.map(function (s) { return String(parTenue[t][s] || 0); }), [String(total(parTenue[t]))]); }),
      total: ['Total'].concat(svs.map(function (s) { return String(total(parSvc[s])); }), [String(tot)])
    };
  }
  /** Services en lignes, types de pratiques en colonnes (% en colonne). Lignes et colonnes entièrement nulles retirées.
   *  Rang 1 = service le plus cité (nombre total de cas, ex æquo au même rang), lignes en ordre croissant de rang. */
  function croisePratiques(PS) {
    var NOMS = [['AA1', 'Vente illicite de médicament'], ['AA2', 'Détournement des malades'], ['AA3', 'Sollicitation de cadeaux'], ['AA4', 'Prestation non justifiée']], cas = {}, col = {};
    NOMS.forEach(function (p) {
      var o = (PS || {})[p[0]] || {};
      Object.keys(o).forEach(function (s0) { var s = SERVICES[s0] || s0; if (!o[s0]) return; (cas[s] = cas[s] || {})[p[0]] = (cas[s][p[0]] || 0) + o[s0]; col[p[0]] = (col[p[0]] || 0) + o[s0]; });
    });
    var svs = Object.keys(cas).sort(plusGrand(cas)); if (!svs.length) return null;
    var cols = NOMS.filter(function (p) { return col[p[0]]; }), rang = 0, prec = null;
    return {
      head: ['Services/Unité'].concat(cols.map(function (p) { return p[1]; }), ['Rang']),
      rows: svs.map(function (s, i) {
        var n = total(cas[s]); if (n !== prec) { rang = i + 1; prec = n; }
        return [s].concat(cols.map(function (p) { return f1(100 * (cas[s][p[0]] || 0) / col[p[0]]); }), [String(rang)]);
      }),
      tetes: svs.filter(function (s) { return total(cas[s]) === total(cas[svs[0]]); })
    };
  }
  root.CroisesHop = { tenues: croiseTenues, pratiques: croisePratiques };

  /* ---------- graphiques ---------- */
  function setCache(parent, vals, isStr) {
    var doc = parent.ownerDocument, cache = all(parent, NC, isStr ? 'strCache' : 'numCache')[0];
    if (!cache) { var alt = all(parent, NC, isStr ? 'numCache' : 'strCache')[0]; if (!alt) return; cache = alt; isStr = !isStr; }
    kids(cache, NC, 'pt').forEach(function (n) { cache.removeChild(n); });
    var cnt = kids(cache, NC, 'ptCount')[0]; if (cnt) cnt.setAttribute('val', String(vals.length));
    vals.forEach(function (v, i) {
      if (v === null || v === undefined) return;
      var pt = mk(doc, NC, 'c:pt'); pt.setAttribute('idx', String(i)); var c = mk(doc, NC, 'c:v'); c.textContent = String(v); pt.appendChild(c); cache.appendChild(pt);
    });
  }
  function setChartDoc(doc, spec) {
    var sers = all(doc.documentElement, NC, 'ser');
    (spec.series || []).forEach(function (vals, i) {
      var s = sers[i]; if (!s || !vals) return;
      var v = kids(s, NC, 'val')[0]; if (v) setCache(v, vals.map(function (x) { return isNum(x) ? Math.round(x * 100) / 100 : x; }), false);
      if (spec.cats) { var cat = kids(s, NC, 'cat')[0]; if (cat) setCache(cat, spec.cats, true); }
    });
    if (spec.colors && sers[0]) {
      var s0 = sers[0]; kids(s0, NC, 'dPt').forEach(function (d) { s0.removeChild(d); });
      var ref = null; ['dLbls', 'trendline', 'errBars', 'cat', 'val'].some(function (n) { var k = kids(s0, NC, n)[0]; if (k) { ref = k; return true; } return false; });
      spec.colors.forEach(function (col, i) {
        var xml = '<c:dPt xmlns:c="' + NC + '" xmlns:a="' + NA + '"><c:idx val="' + i + '"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="' + col + '"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt>';
        var d = doc.importNode(parse(xml).documentElement, true); s0.insertBefore(d, ref);
      });
    }
    if (spec.fmt) all(doc.documentElement, NC, 'dLbls').forEach(function (l) {
      var n = kids(l, NC, 'numFmt')[0];
      if (!n) { n = mk(doc, NC, 'c:numFmt'); var ref = null; ['spPr', 'txPr', 'dLblPos', 'showLegendKey', 'showVal'].some(function (k) { ref = kids(l, NC, k)[0] || null; return !!ref; }); l.insertBefore(n, ref); }
      n.setAttribute('formatCode', spec.fmt); n.setAttribute('sourceLinked', '0');
    });
    all(doc.documentElement, NC, 'externalData').forEach(function (n) { n.parentNode.removeChild(n); });
  }

  /* ---------- paquet ---------- */
  function Pkg(zip) { this.zip = zip; this.docs = {}; this.dirty = {}; }
  Pkg.prototype.text = function (path) { var f = this.zip.file(path); return f ? f.async('string') : Promise.resolve(null); };
  Pkg.prototype.load = function (path) { var self = this; if (self.docs[path]) return Promise.resolve(self.docs[path]); return self.text(path).then(function (s) { if (s === null) return null; var d = parse(s); self.docs[path] = d; return d; }); };
  Pkg.prototype.touch = function (path) { this.dirty[path] = true; };
  Pkg.prototype.flush = function () { var self = this; Object.keys(self.docs).forEach(function (p) { if (self.dirty[p]) self.zip.file(p, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + ser(self.docs[p]).replace(/^<\?xml[^>]*\?>\s*/, '')); }); };
  function relsPath(part) { var i = part.lastIndexOf('/'); return part.slice(0, i) + '/_rels/' + part.slice(i + 1) + '.rels'; }
  function resolve(base, target) { var parts = base.split('/'); parts.pop(); target.split('/').forEach(function (t) { if (t === '..') parts.pop(); else if (t !== '.') parts.push(t); }); return parts.join('/'); }
  function slidePath(n) { return 'ppt/slides/slide' + n + '.xml'; }

  /** Renvoie [{id, path}] des graphiques d'une slide, dans l'ordre du document. */
  function slideCharts(pkg, n, sdoc) {
    return pkg.load(relsPath(slidePath(n))).then(function (rd) {
      var map = {}; all(rd.documentElement, NREL, 'Relationship').forEach(function (r) { map[r.getAttribute('Id')] = r.getAttribute('Target'); });
      return all(sdoc.documentElement, NC, 'chart').map(function (c) { return resolve(slidePath(n), map[c.getAttributeNS(NR, 'id')]); });
    });
  }

  /* ---------- fichier PowerPoint importé (ancien rapport) ---------- */
  /** Signature minimale du canevas : numéro de diapositive -> formes (id) qui doivent s'y trouver. */
  var SIGNATURE = { 1: [], 7: [], 9: [7], 14: [8], 23: [2, 9], 35: [6, 9, 12], 59: [], 68: [2], 69: [2] };
  function texteSlide(d) { return d ? all(d.documentElement, NA, 't').map(function (t) { return t.textContent; }).join('') : ''; }
  /** Retire les diapositives ajoutées par une génération précédente (n° > 70) et lit le nom de l'hôpital et l'année de l'ancien fichier. */
  function analyserAncien(pkg, zip) {
    var extras = []; zip.forEach(function (p) { var q = /^ppt\/slides\/slide(\d+)\.xml$/.exec(p); if (q && Number(q[1]) > 70) extras.push(Number(q[1])); });
    return removeSlides(pkg, zip, extras).then(function () { return Promise.all([pkg.load(slidePath(7)), pkg.load(slidePath(9))]); }).then(function (ds) {
      var m = /HZ-(.+?) en (20\d\d)/.exec(texteSlide(ds[0])), m2 = /HZ-([^0-9]+?)(?:Hôpital|$)/.exec(texteSlide(ds[1]));
      return { nm: m ? m[1].trim() : (m2 ? m2[1].trim() : ''), year: m ? m[2] : '' };
    });
  }
  /** Vérifie qu'un fichier PowerPoint suit le canevas hôpital : renvoie { ok, nm, year, nbSlides, manquantes, raison }. */
  function inspect(buf) {
    var JS = root.JSZip; if (!JS) return Promise.reject(new Error('JSZip indisponible'));
    return JS.loadAsync(buf).then(function (zip) {
      var pkg = new Pkg(zip), nums = []; zip.forEach(function (p) { var q = /^ppt\/slides\/slide(\d+)\.xml$/.exec(p); if (q) nums.push(Number(q[1])); });
      var base = nums.filter(function (n) { return n <= 70; }), res = { ok: false, nbSlides: nums.length, nm: '', year: '', manquantes: [], raison: '' };
      if (!base.length) { res.raison = 'aucune diapositive du canevas'; return res; }
      var cles = Object.keys(SIGNATURE).map(Number);
      return Promise.all(cles.map(function (n) { return pkg.load(slidePath(n)); })).then(function (docs) {
        var mauvais = [];
        cles.forEach(function (n, i) {
          var d = docs[i]; if (!d) { if (n <= 14 || n === 23 || n === 35) mauvais.push(n); return; }
          var ids = all(d.documentElement, NP, 'cNvPr').map(function (x) { return x.getAttribute('id'); });
          SIGNATURE[n].forEach(function (id) { if (ids.indexOf(String(id)) < 0 && mauvais.indexOf(n) < 0) mauvais.push(n); });
        });
        for (var n = 1; n <= 70; n++) if (base.indexOf(n) < 0) res.manquantes.push(n);
        return analyserAncien(pkg, zip).then(function (r) {
          res.nm = r.nm; res.year = r.year;
          if (mauvais.length) res.raison = 'les diapositives ' + mauvais.join(', ') + ' ne correspondent pas au canevas hôpital';
          else if (!r.nm) res.raison = 'nom de l’hôpital introuvable (diapositive 7)';
          else res.ok = true;
          return res;
        });
      });
    });
  }

  function build(res, opt) {
    opt = opt || {};
    var JS = root.JSZip; if (!JS) return Promise.reject(new Error('JSZip indisponible'));
    var getTpl = opt.template ? Promise.resolve(opt.template) : fetch((opt.base || 'modele/') + 'modele_hopital.pptx').then(function (r) { if (!r.ok) throw new Error('canevas introuvable'); return r.arrayBuffer(); });
    return getTpl.then(function (buf) { return JS.loadAsync(buf); }).then(function (zip) { return fill(zip, res, opt); });
  }

  function fill(zip, res, opt) {
    var pkg = new Pkg(zip), c = res.ctx, ci = c.ci, data = c.data, P = c.P || {}, m = res.meta || {}, Y = String(c.edition), nm = c.nm, NAME = nm.toUpperCase();
    var U = ci.usagers, PE = ci.personnel, CO = ci.communaute, sp = !!(U && U.hospitalise && U.hospitalise.n && U.ambulatoire && U.ambulatoire.n);
    var oldNM = 'Kandi', oldY = '2026', purgerImport = Promise.resolve(), manquantes = [], echecs = [];
    if (opt.imported) purgerImport = analyserAncien(pkg, zip).then(function (r) { oldNM = r.nm || oldNM; oldY = r.year || oldY; });
    var del = {}, edits = [];
    function E(n, fn) { edits.push({ n: n, fn: fn }); }
    function S(n) { return pkg.load(slidePath(n)); }
    function drop() { for (var i = 0; i < arguments.length; i++) del[arguments[i]] = true; }
    var NAv = function (v) { return isNum(v) ? f1(v) : 'NA'; };
    var colorsOf = function (vals, mean) { return vals.map(function (v) { return isNum(v) && isNum(mean) && v >= mean ? GREEN : RED; }); };

    var extra = [], plan = [], tabsSvc = [];
    /* --- cibles absentes --- */
    if (!CO) drop(38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49);
    if (!PE) drop(50, 51, 52, 53, 54, 55, 56, 57);
    if (!U) drop(17, 18, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37);
    if (!CO) drop(19); if (!PE) drop(20); if (!U) drop(18);
    if (!(CO && PE && U)) drop(58, 59);
    var sU = U ? U.all.o : null, sP = PE ? PE.all.o : null, sC = CO ? CO.all.o : null, glob = data.combined;

    /* --- couverture --- */
    var today = new Date(), dd = ('0' + today.getDate()).slice(-2) + '/' + ('0' + (today.getMonth() + 1)).slice(-2) + '/' + today.getFullYear();
    E(1, function (d) {
      replaceDoc(d, 'Ets MOUREDE & Associés', m.consultant || 'Ets MOUREDE & Associés');
      replaceDoc(d, 'Equipe de consultants', m.presentateur || 'Equipe de consultants');
      replaceDoc(d, /Administration de l’Hôpital de zone de \S+/, m.commanditaire || ('Administration de l’Hôpital de zone de ' + nm));
      replaceDoc(d, /Edition \d{4}/, 'Edition ' + Y);
      replaceDoc(d, /\d{2}\/\d{2}\/\d{4}/, dd);
    });
    /* --- méthodes --- */
    E(7, function (d) { replaceDoc(d, /en 20\d\d/, 'en ' + Y); });
    E(9, function (d, n) {
      var sp9 = shape(d, 7), t = [], dens = root.RapportBase && P.population && P.superficie ? root.RapportBase.density(P).dens : null;
      t.push(P.presHopitalCourt || ('Hôpital de zone de ' + nm + (P.departement ? ', département ' + (/^[AEIOUYÉ]/i.test(P.departement) ? 'de l’' : 'du ') + P.departement : '')));
      if (P.superficie || P.population) t.push((P.superficie ? 'Superficie de ' + P.superficie : '') + (P.population ? (P.superficie ? ' et une' : 'Une') + ' population estimée à ' + P.population + ' habitants' : '') + (dens ? ' soit une densité de ' + Math.round(dens) + ' habitants/km2' : ''));
      if (sp9) setParas(sp9, t);
      var pic = shape(d, 11);
      if (pic) {
        if (P.carte && /^data:image\/(png|jpe?g);base64,/.test(P.carte)) return replaceImage(pkg, 9, d, pic, P.carte);
        pic.parentNode.removeChild(pic);
      }
    });
    E(13, function (d) { var s = shape(d, 7); if (s) replaceDoc(d, /\([^)]*\d{4}\)/, '(' + String(c.periode).replace(/^du\s+/i, '') + ')'); });
    E(14, function (d) {
      var s = shape(d, 8), dj = (data.start && data.end) ? Math.round((new Date(data.end) - new Date(data.start)) / 86400000) + 1 : 0;
      var t = [U.n + ' patients ou accompagnants' + (sp ? ' (' + U.hospitalise.n + ' hospitalisés contre ' + U.ambulatoire.n + ' ambulatoires)' : '') + ' : Choix accidentel'];
      if (CO) t.push(CO.n + ' patients en communauté : Choix accidentel'); if (PE) t.push(PE.n + ' Personnels : Choix volontaire');
      t.push('Collecte digitalisée' + (dj > 0 && dj <= 31 ? ' pendant ' + dj + ' jours' : '')); if (s) setParas(s, t);
    });
    /* --- description --- */
    function cnt(o, k) { return (o && o[k]) || 0; }
    function demoPct(t) {
      var d = t.demo || {}, ag = d.age || {}, sx = d.sexe || {}, a = [cnt(ag, 'Moins de 25 ans'), cnt(ag, 'Entre 25 et 50 ans'), cnt(ag, 'Plus de 50 ans')], ta = a[0] + a[1] + a[2] || 1, f = cnt(sx, 'Féminin'), ma = cnt(sx, 'Masculin'), ts = f + ma || 1;
      return { age: a.map(function (x) { return 100 * x / ta; }), sexe: [100 * f / ts, 100 * ma / ts] };
    }
    var chartJobs = [];
    if (U) chartJobs.push({ n: 17, spec: [{ series: [[sp ? U.ambulatoire.n : 0, sp ? U.hospitalise.n : U.n, CO ? CO.n : 0, PE ? PE.n : 0]] }] });
    [[18, U], [19, CO], [20, PE]].forEach(function (x) { if (!x[1]) return; var dp = demoPct(x[1]); chartJobs.push({ n: x[0], spec: [{ series: [dp.age] }, { series: [dp.sexe] }] }); });
    /* --- tableaux patients --- */
    var PAT = [[23, 0, 0, 8, true], [25, 1, 0, 99, true], [26, 2, 0, 99, true], [27, 3, 0, 99, true], [28, 4, 0, 99, true], [29, 5, 0, 99, true], [30, 6, 0, 99, true], [31, 7, 0, 8, false], [32, 7, 8, 99, true], [33, 8, 0, 99, true]];
    /* v99 : analyse par service (case cochée) : les tableaux de domaine des usagers sont refaits service par service */
    var PSV = P.parService && U && U.parService && U.parService.services ? U.parService.services.filter(function (x) { return x.t && x.t.n; }) : [];
    if (!PSV.length) PSV = null;
    function patFill(x, Uo, spo, nom) {
      return function (d) {
        var cn = Uo.cats[x[1]]; if (!cn) return;
        var its = (Uo.all.items[cn] || []).slice(x[2], x[3]), ih = spo ? (Uo.hospitalise.items[cn] || []).slice(x[2], x[3]) : [], ia = spo ? (Uo.ambulatoire.items[cn] || []).slice(x[2], x[3]) : [];
        var rows = its.map(function (it, j) { return [it.t, NAv(ih[j] && ih[j].s), NAv(ia[j] && ia[j].s), NAv(it.s)]; });
        var dom = x[4] ? [cn, NAv(spo ? Uo.hospitalise.cats[cn] : null), NAv(spo ? Uo.ambulatoire.cats[cn] : null), NAv(Uo.all.cats[cn])] : null;
        fillTable(shape(d, 2), 2, rows, dom, x[1] !== 7); /* environnement : libellés des variables, comme dans le Word */
        if (x[1] === 7) tenirSurUnePage(shape(d, 2), 2); /* v121 : « Environnement de séjour » = 2 diapositives au plus */
        if (nom) tagService(d, nom);
      };
    }
    function tagService(d, nom) { replaceDoc(d, 'RESULTATS', 'RESULTATS — Service ' + nom.toUpperCase()); }
    if (U && !PSV) PAT.forEach(function (x) { E(x[0], patFill(x, U, sp, null)); });
    if (U && PSV) PAT.forEach(function (x) { drop(x[0]); });
    /* tableau plein écran (canevas de la slide 24) : titre, largeur, hauteur des lignes et police adaptées au nombre de colonnes et de lignes */
    function tableauLarge(d, titre, head, rows, dom) {
      var gf = shape(d, 2), FW = 11643360, FH = 4500000, xf = all(gf, NP, 'xfrm')[0];
      if (xf) { var of = kids(xf, NA, 'off')[0], ex = kids(xf, NA, 'ext')[0]; if (of) of.setAttribute('x', '274320'); if (ex) ex.setAttribute('cx', String(FW)); }
      setCols(gf, head.length, FW);
      var tbl = all(gf, NA, 'tbl')[0], trs = kids(tbl, NA, 'tr');
      if (!dom) tbl.removeChild(trs[trs.length - 1]);
      var tcs = kids(trs[0], NA, 'tc'); head.forEach(function (k, j) { setCell(tcs[j], k); });
      fillTable(gf, 1, rows, dom, false);
      var lignes = kids(tbl, NA, 'tr'), h = Math.min(457200, Math.floor(FH / lignes.length));
      var sz = head.length > 12 || lignes.length > 16 ? 1000 : head.length > 9 || lignes.length > 12 ? 1200 : head.length > 6 || lignes.length > 9 ? 1400 : 1800;
      var szTete = head.length > 12 ? 800 : head.length > 9 ? 1000 : head.length > 6 ? 1200 : 1600;
      lignes.forEach(function (tr, ri) { tr.setAttribute('h', String(h)); all(tr, NA, 'rPr').concat(all(tr, NA, 'endParaRPr')).forEach(function (x) { x.setAttribute('sz', String(ri === 0 ? szTete : sz)); }); });
      all(tbl, NA, 'tcPr').forEach(function (p) { p.setAttribute('anchor', 'ctr'); if (head.length > 9) { p.setAttribute('marL', '18000'); p.setAttribute('marR', '18000'); } });
      var el = shape(d, 5); if (el) el.parentNode.removeChild(el);
      all(d.documentElement, NP, 'timing').forEach(function (t) { t.parentNode.removeChild(t); });
      var titreForme = shape(d, 9); if (titreForme) setParas(titreForme, [titre]);
    }
    var TT = U && croiseTenues(U.tenues);
    if (!TT) del[24] = true;
    else E(24, function (d) { tableauLarge(d, 'Tenue des agents qui parlent mal des patients', TT.head, TT.rows, TT.total); });
    var TP = U && U.autres && croisePratiques(U.pratSvc);
    /* moins de 4 services : pas de slide séparée, le tableau remplace le commentaire de la slide 37 */
    var TP37 = TP && TP.rows.length < 4 ? TP : null; if (TP37) TP = null;
    if (TP) E(71, function (d) { tableauLarge(d, 'Pratiques parallèles par service', TP.head, TP.rows, null); });
    /* --- tableaux communautés / personnel --- */
    function simple(t, slides, id) {
      slides.forEach(function (x, i) {
        E(x[0], function (d) {
          var cn = t.cats[x[1]]; if (!cn) return; var its = t.all.items[cn] || [];
          fillTable(shape(d, id), 1, its.map(function (it) { return [it.t, NAv(it.s)]; }), [cn, NAv(t.all.cats[cn])], true);
        });
      });
    }
    if (CO) simple(CO, [[39, 0], [40, 1], [41, 2], [42, 3], [43, 4], [44, 5], [45, 6], [46, 7], [47, 8]], 2);
    if (PE) simple(PE, [[51, 0], [52, 1], [53, 2], [54, 3], [55, 4]], 5);
    /* --- graphiques globaux --- */
    function globalChart(t, n, titleId, bubleId, nomSvc) {
      var vals = t.cats.map(function (k) { return t.all.cats[k]; }), mean = t.all.o;
      chartJobs.push({ n: n, spec: [{ series: [vals, vals.map(function (v) { return v >= mean ? v : 0; }), vals.map(function (v) { return v < mean ? v : 0; }), vals.map(function () { return mean; })], colors: colorsOf(vals, mean) }] });
      E(n, function (d) {
        [titleId, bubleId].forEach(function (id) { var sh = id && shape(d, id); if (sh) all(sh, NA, 'p').forEach(function (p) { replaceAcross(p, /\d+,\d+%/, pct(mean)); }); });
        if (nomSvc) tagService(d, nomSvc);
      });
    }
    if (U) globalChart(U, 35, 6, 12);
    if (CO) globalChart(CO, 49, 0, 12);
    if (PE) globalChart(PE, 57, 6, 15);
    if (U && CO && PE) {
      var g3 = [sU, sC, sP];
      chartJobs.push({ n: 59, spec: [{ series: [g3, g3.map(function () { return glob; })], colors: colorsOf(g3, glob) }] });
      E(59, function (d) { replaceDoc(d, /\d+,\d+%/, pct(glob)); });
    }
    /* --- pratiques parallèles --- */
    if (U && U.autres) {
      var AA = U.autres, nU = U.n || 1, q = function (o, v) { var s = 0; Object.keys(o || {}).forEach(function (k) { if (k.toLowerCase() === v) s += o[k]; }); return s; };
      /* le graphique et le commentaire utilisent les mêmes effectifs */
      var yes = [q(AA.AA1, 'oui'), q(AA.AA2, 'oui'), q(AA.AA3, 'oui'), q(AA.AA4, 'non')];
      chartJobs.push({ n: 37, spec: [{ series: [null, yes.map(function (x) { return 100 * x / nU; })], fmt: '0.0"%"' }] });
      E(37, function (d) {
        /* le second graphique (« ne sait pas », sans titre) est retiré */
        var g1 = shape(d, 5), g2 = shape(d, 9), trait = shape(d, 3), retrait = Promise.resolve();
        if (trait) trait.parentNode.removeChild(trait);
        if (g2) { var rid = all(g2, NC, 'chart')[0].getAttributeNS(NR, 'id'); g2.parentNode.removeChild(g2); retrait = retirerGraphique(pkg, 37, rid); }
        if (g1) { var xf = all(g1, NP, 'xfrm')[0]; kids(xf, NA, 'off')[0].setAttribute('x', '1615440'); kids(xf, NA, 'ext')[0].setAttribute('cx', '9685834'); }
        var NMS = ['vente illicite de médicaments', 'détournement de malades', 'sollicitation de cadeaux', 'prestation non justifiée'];
        var detail = yes.map(function (x, i) { return NMS[i] + ' : ' + x + ' (' + pct(100 * x / nU) + ')'; }).join(' ; ') + '.';
        /* nombre de patients distincts : fourni par Code.gs ; on n'additionne jamais les pratiques entre elles */
        var nb = U.pratNb, intro;
        if (!yes.some(function (x) { return x; })) intro = 'Aucun des ' + U.n + ' patients enquêtés n’a déclaré avoir été victime de pratique parallèle.';
        else if (nb) intro = 'Sur ' + U.n + ' patients enquêtés, ' + nb.victimes + ' (' + pct(100 * nb.victimes / nU) + ') déclarent avoir été victimes d’au moins une pratique parallèle.';
        else intro = 'Répartition des pratiques parallèles déclarées par les ' + U.n + ' patients enquêtés :';
        var lignes = [intro, 'Par pratique, ' + detail];
        if (nb && nb.nsp) lignes.push('Réponse « ne sait pas » à au moins une question : ' + nb.nsp + ' (' + pct(100 * nb.nsp / nU) + ').');
        var s = shape(d, 10); if (s) { setParas(s, lignes); all(s, NA, 'rPr').concat(all(s, NA, 'endParaRPr')).forEach(function (x) { x.setAttribute('sz', '1800'); }); all(s, NA, 'lnSpc').forEach(function (x) { x.parentNode.removeChild(x); }); }
        if (TP37 && s) { s.parentNode.replaceChild(d.importNode(parse(tableauXml(TP37.head, TP37.rows)).documentElement, true), s); }
        return retrait;
      });
    } else drop(36, 37);
    /* --- comparaison --- */
    var prev = (function () { var l = (data.manual || []).slice(); if (data.compare && !data.compare._fromManual) l.push({ label: (data.compare.labels || []).join(' + '), combined: data.compare.combined }); var b = (data.byPeriod || []); if (b.length > 1) l.push({ label: b[0].label, combined: b[0].combined }); l = l.filter(function (x) { return isNum(x.combined); }); return l.length ? l[l.length - 1] : null; })();
    if (prev && isNum(glob)) E(60, function (d) {
      replaceDoc(d, /Comparaison \d{4} Vs \d{4}/, 'Comparaison ' + prev.label + ' Vs ' + Y);
      var gf = shape(d, 8); fillTable(gf, 1, [[Y, f1(glob)], [String(prev.label), f1(prev.combined)]], null, false);
      var s = shape(d, 5); if (s) setParas(s, ['Soit ' + (glob - prev.combined >= 0 ? '' : '-') + f1(Math.abs(glob - prev.combined)) + '%']);
    }); else drop(60);
    /* --- adoption --- */
    if (U && U.autres) E(62, function (d) {
      var A = U.autres, i1 = A.I1 || {}, i2 = A.I2 || {}, t1 = Object.keys(i1).reduce(function (a, k) { return a + i1[k]; }, 0) || 1, t2 = Object.keys(i2).reduce(function (a, k) { return a + i2[k]; }, 0) || 1;
      var cmR = CO && CO.raisons || {}, aut = cmR['J\'ai déjà choisi un autre centre'] || 0, cmN = CO ? CO.n : 0, rU = U.raisons || {}, kU = Object.keys(rU).sort(function (x, z) { return rU[z] - rU[x]; });
      var t = 'Parmi les usagers enquêtés, ' + pct(100 * (i1.Oui || 0) / t1) + ' des patients' + (cmN ? ' et ' + pct(100 - 100 * aut / cmN) + ' des communautés' : '') + ' ont déclaré qu’ils adopteraient l’hôpital pour les soins à cause de leur niveau de satisfaction et sa réputation et pensent à ' + pct(100 * (i2.Oui || 0) / t2) + ' le recommander à d’autres personnes.';
      var r = 'La principale raison du choix de l’hôpital était ' + (kU.length ? kU[0].toLowerCase() + ' (' + pct(100 * rU[kU[0]] / (U.n || 1)) + ' des patients' + (cmN && cmR[kU[0]] ? ', ' + pct(100 * cmR[kU[0]] / cmN) + ' des communautés' : '') + ')' + (kU[1] ? ', ' + kU[1].toLowerCase() + ' (' + pct(100 * rU[kU[1]] / (U.n || 1)) + ')' : '') + (kU[2] ? ' et ' + kU[2].toLowerCase() + ' (' + pct(100 * rU[kU[2]] / (U.n || 1)) + ')' : '') : 'non précisée') + '.';
      setParas(shape(d, 5), [t]); setParas(shape(d, 9), [r]);
    }); else drop(62);
    /* --- verbatims --- */
    var V = root.RapportVerb, ICO = [[/attente|file|caisse|circuit|orientation/i, '⏳'], [/co[uû]t|prix|tarif|paiement|rémun|prime/i, '💰'], [/accueil|comportement|cris|parol|respect|commun|écoute/i, '🗣️'], [/h[ée]bergement|hygi|moustiq|literie|toilet|infrastr|salle|confort|environn/i, '🛏️'], [/personnel|effectif|spécialiste|ressources|m[ée]decin/i, '👥'], [/médicament|produit|pharmacie/i, '💊'], [/intimit/i, '🔒'], [/formation/i, '🎓'], [/merci|remerci/i, '🙏']];
    function icon(s) { for (var i = 0; i < ICO.length; i++) if (ICO[i][0].test(s)) return ICO[i][1]; return '📌'; }
    var numVerb = 400;
    /* Une ligne par domaine d'insatisfaction, plusieurs verbatims énumérés ; diapositives de suite si le tableau dépasse la page. */
    function verb(n, t, kind, titre, colonne) {
      var sp = V ? V.split(t && t.texts) : { neg: [], sug: [] };
      var th = V ? V.parDomaine(sp[kind], kind, 3) : [], LARG = kind === 'sug' ? [3100000, 4300000, 3750000] : [2500000, 3000000, 5650000];
      var faire = function (vmax, mmax) { return th.length ? th.map(function (g) { return [icon(g.domaine) + ' ' + g.domaine + ' (' + g.n + ')', V.motifsTexte({ motifs: g.motifs.slice(0, mmax) }), V.enumerer(g.verbatims.slice(0, vmax))]; }) : [['Aucune réponse recueillie', '—', '—']]; };
      /* une diapositive si possible, deux au plus : on réduit la police, puis le nombre de motifs et de verbatims */
      var place = BAS - 1691640 - 420000, pages = null, taille = 1200;
      var haut = function (pg, sz) { return pg.reduce(function (a, r) { return a + hauteurTextes(r, LARG, sz); }, 0); };
      var repartir = function (l, nb, sz) {
        if (nb === 1) return haut(l, sz) <= place ? [l] : null;
        var best = null, score = Infinity;
        for (var i = 1; i < l.length; i++) { var m = Math.max(haut(l.slice(0, i), sz), haut(l.slice(i), sz)); if (m < score) { score = m; best = [l.slice(0, i), l.slice(i)]; } }
        return score <= place ? best : null;
      };
      [1, 2].some(function (nb) { return [[3, 3], [2, 3], [2, 2]].some(function (c) { return (nb === 1 ? [1800, 1600, 1400, 1200] : [1800, 1600, 1400]).some(function (sz) { var r = repartir(faire(c[0], c[1]), nb, sz); if (r) { pages = r; taille = sz; } return !!r; }); }); });
      if (!pages) { var l = faire(2, 2), moitie = Math.ceil(l.length / 2); pages = [l.slice(0, moitie), l.slice(moitie)].filter(function (x) { return x.length; }); }
      var apres = n;
      pages.forEach(function (lg, p) {
        var num = n;
        if (p) { num = numVerb++; plan.push({ src: n === 72 ? 67 : n, neuf: num, apres: apres }); extra.push(num); apres = num; }
        E(num, function (d) {
          if (titre) { replaceDoc(d, 'Ce que proposent les communautés pour améliorer la satisfaction', titre); replaceDoc(d, 'Proposition des communautés', colonne); }
          var gf = shape(d, 8); if (n === 65) all(gf, NA, 'off').concat(all(gf, NP, 'xfrm').reduce(function (r, x) { return r.concat(all(x, NA, 'off')); }, [])).slice(0, 1).forEach(function (o) { o.setAttribute('y', String(Number(o.getAttribute('y')) + 230000)); });
          var tete = kids(all(gf, NA, 'tbl')[0], NA, 'tr')[0];
          (kind === 'neg' ? ['Domaine d’insatisfaction', 'Motifs cités', 'Verbatims'] : ['Domaine concerné', 'Propositions', 'Verbatims']).forEach(function (v, j) { setCell(kids(tete, NA, 'tc')[j], v); });
          fillTable(gf, 1, lg, null, false);
          all(d.documentElement, NP, 'sp').forEach(function (sh) {
            var tx = all(sh, NA, 't').map(function (x) { return x.textContent; }).join(''); if (!/^(Ce qui|Ce que)/.test(tx)) return;
            var off = all(sh, NA, 'off')[0], ext = all(sh, NA, 'ext').filter(function (x) { return x.hasAttribute('cx'); })[0];
            if (off && ext) { off.setAttribute('x', '421000'); ext.setAttribute('cx', '11150000'); }
          });
          var tbl = all(gf, NA, 'tbl')[0];
          kids(kids(tbl, NA, 'tblGrid')[0], NA, 'gridCol').forEach(function (g, j) { g.setAttribute('w', String(LARG[j])); });
          var xf = all(gf, NP, 'xfrm')[0]; kids(xf, NA, 'off')[0].setAttribute('x', '421000'); kids(xf, NA, 'ext')[0].setAttribute('cx', '11150000');
          kids(tbl, NA, 'tr').forEach(function (tr, r) {
            if (r) kids(tr, NA, 'tc').forEach(function (tc) {
              var tb = txBody(tc), p0 = kids(tb, NA, 'p')[0], parts = all(p0, NA, 't').map(function (x) { return x.textContent; }).join('').split('\n');
              var pp = kids(p0, NA, 'pPr')[0]; if (pp) pp.setAttribute('algn', 'l');
              var modele = p0.cloneNode(true);
              parts.forEach(function (txt, i) { var q = i ? modele.cloneNode(true) : p0; setPText(q, txt); if (i) tb.appendChild(q); });
            });
            habiller(d, tr, r ? taille : 1600, r ? hauteurTextes(lg[r - 1], LARG, taille) : 500000);
            if (!r) all(tr, NA, 'p').forEach(function (p) { interligne(d, p, 100000); });
          });
          if (pages.length > 1) all(d.documentElement, NA, 'p').some(function (q) { var tx = all(q, NA, 't').map(function (x) { return x.textContent; }).join(''); if (/^(Ce qui|Ce que)/.test(tx)) { setPText(q, tx + ' (' + (p + 1) + '/' + pages.length + ')'); return true; } return false; });
        });
      });
    }
    verb(63, U, 'neg'); verb(64, U, 'sug'); verb(65, PE, 'neg'); verb(66, PE, 'sug'); verb(72, CO, 'neg', 'Ce que les communautés ont critiqué', 'Constat des communautés'); verb(67, CO, 'sug');
    if (!PE) drop(65, 66); if (!CO) drop(67, 72); if (!U) drop(63, 64);
    /* --- recommandations, conclusion --- */
    (function () {
      var rc = [];
      root.RapportHosp.groupes(res.recos || []).forEach(function (g) { g.items.forEach(function (t, i) { rc.push({ t: t.replace(/\s+/g, ' ').trim(), qui: g.qui, premier: i === 0 }); }); });
      if (!rc.length) return;
      var W = 11150000, H = 4650000, pages = null, taille = 1400;
      /* paragraphes d'une page : le destinataire est rappelé en tête de page */
      var paragraphes = function (lg) { var out = []; lg.forEach(function (r, i) { if (r.qui && (r.premier || i === 0)) out.push({ t: r.qui, titre: true }); out.push({ t: r.t }); }); return out; };
      var repartir = function (nb, sz) {
        var out = [], par = Math.ceil(rc.length / nb);
        for (var i = 0; i < rc.length; i += par) out.push(rc.slice(i, i + par));
        return out.every(function (pg) { return paragraphes(pg).reduce(function (a, q) { return a + hauteurTextes([q.t], [W - 350000], sz) - 63500; }, 500000) <= H; }) ? out : null;
      };
      for (var nb = 1; nb <= rc.length && !pages; nb++) [2200, 2000, 1800, 1600, 1400].some(function (sz) { pages = repartir(nb, sz); if (pages) taille = sz; return !!pages; });
      if (!pages) pages = rc.map(function (r) { return [r]; });
      var apres = 68;
      pages.forEach(function (lg, p) {
        var num = 68;
        if (p) { num = 450 + p; plan.push({ src: 68, neuf: num, apres: apres }); extra.push(num); apres = num; }
        E(num, function (d) {
          var sh = shape(d, 2); if (!sh) return;
          var qs = paragraphes(lg);
          setParas(sh, ['Recommandations' + (pages.length > 1 ? ' (' + (p + 1) + '/' + pages.length + ')' : '')].concat(qs.map(function (q) { return q.t; })));
          all(sh, NA, 'normAutofit').forEach(function (a) { a.removeAttribute('fontScale'); a.removeAttribute('lnSpcReduction'); });
          paras(sh).forEach(function (q, i) {
            interligne(d, q, i ? 150000 : 100000); if (!i) return;
            all(q, NA, 'rPr').concat(all(q, NA, 'endParaRPr')).forEach(function (r) { r.setAttribute('sz', String(taille)); if (qs[i - 1].titre) r.setAttribute('b', '1'); });
            if (!qs[i - 1].titre) return;
            var pp = kids(q, NA, 'pPr')[0]; ['buNone', 'buAutoNum', 'buChar', 'buBlip', 'buFont', 'buSzPct', 'buClr'].forEach(function (nom) { kids(pp, NA, nom).forEach(function (x) { pp.removeChild(x); }); });
            var bu = mk(d, NA, 'a:buNone'), apresBu = kids(pp, NA, 'tabLst')[0] || kids(pp, NA, 'defRPr')[0] || null; pp.insertBefore(bu, apresBu); pp.setAttribute('marL', '0'); pp.setAttribute('indent', '0');
          });
          var off = all(sh, NA, 'off')[0], ext = all(sh, NA, 'ext').filter(function (x) { return x.hasAttribute('cx'); })[0];
          if (off && ext) { off.setAttribute('x', '421000'); off.setAttribute('y', '1780000'); ext.setAttribute('cx', String(W)); ext.setAttribute('cy', '4850000'); }
        });
      });
    })();
    E(69, function (d) {
      var s = shape(d, 2), low = null; [U, PE, CO].forEach(function (t) { if (!t) return; t.cats.forEach(function (n, i) { var v = t.all.cats[n]; if (isNum(v) && (!low || v < low.v)) low = { v: v, n: n }; }); });
      var dn = U ? U.cats.filter(function (n) { return isNum(U.all.cats[n]) && U.all.cats[n] < U.all.o; }).sort(function (a, b) { return U.all.cats[a] - U.all.cats[b]; }).slice(0, 3) : [];
      var t = ['Niveau global de satisfaction des usagers en ' + Y + ' est ' + pct(glob) + ' '], lv = [];
      if (U) lv.push(pct(sU) + ' chez les patients,'); if (PE) lv.push(pct(sP) + ' chez le personnel '); if (CO) lv.push(pct(sC) + ' chez les communautés');
      var last = prev ? 'L’étude a montré que le niveau global de satisfaction est ' + (glob >= prev.combined ? 'en progression' : 'en baisse') + ' de ' + f1(Math.abs(glob - prev.combined)) + ' points par rapport à ' + prev.label + '.' : 'L’étude a montré que le niveau global de satisfaction est « ' + (root.RapportBase ? root.RapportBase.qual(glob) : '') + ' ».';
      if (dn.length) last += ' Les domaines à améliorer en priorité chez les patients sont : ' + dn.map(function (n) { return n.toLowerCase() + ' (' + pct(U.all.cats[n]) + ')'; }).join(', ') + '.';
      setParas(s, t.concat(lv, [last]));
    });

    /* --- v99 : diapositives par service (clonées des diapositives « Patients » du canevas) --- */
    
    if (PSV) {
      var cursor = 22, parts = [], k0;
      for (k0 = 0; k0 < PSV.length; k0 += 7) parts.push(PSV.slice(k0, k0 + 7));
      parts.forEach(function (ch, j) {
        var num = 200 + j; plan.push({ src: 24, neuf: num, apres: cursor }); cursor = num; extra.push(num);
        E(num, function (d) {
          var head = ['Domaine'].concat(ch.map(function (x) { return x.nom + ' (n=' + x.n + ')'; })), rows = U.cats.map(function (cn) { return [cn].concat(ch.map(function (x) { return NAv(x.t.all.cats[cn]); })); });
          tableauLarge(d, 'Satisfaction des patients par domaine et par service' + (parts.length > 1 ? ' (' + (j + 1) + '/' + parts.length + ')' : ''), head, rows, ['Taux global'].concat(ch.map(function (x) { return NAv(x.t.all.o); })));
        });
      });
      PSV.forEach(function (sv, si) {
        var base = 300 + si * 20, st = sv.t, spo = !!(st.hospitalise && st.hospitalise.n && st.ambulatoire && st.ambulatoire.n);
        plan.push({ src: 22, neuf: base, apres: cursor }); cursor = base; extra.push(base);
        E(base, function (d) { var s2 = shape(d, 2); if (s2) setParas(s2, ['Service : ' + sv.nom + ' (' + sv.n + ' patients)']); });
        PAT.forEach(function (x, k) {
          var num = base + 1 + k; plan.push({ src: x[0], neuf: num, apres: cursor }); cursor = num; extra.push(num); tabsSvc.push(num);
          E(num, patFill(x, st, spo, sv.nom));
        });
        var cn2 = base + 11; plan.push({ src: 35, neuf: cn2, apres: cursor, graph: true }); cursor = cn2; extra.push(cn2);
        globalChart(st, cn2, 6, 12, sv.nom);
      });
    }

    /* --- exécution --- */
    var keys = {}; edits.forEach(function (e) { keys[e.n] = 1; });
    var tasks = [], suites = [];
    return purgerImport.then(function () { return (TP && !del[71] ? dupliquerDiapo(pkg, 24, 71, 37) : Promise.resolve()); }).then(function () {
      return (!del[72] ? dupliquerDiapo(pkg, 67, 72, pkg.zip.file(slidePath(66)) ? 66 : 67) : Promise.resolve()).then(function () { return plan.reduce(function (p, j) { return p.then(function () { return j.graph ? dupliquerGraphique(pkg, j.src, j.neuf, j.apres) : dupliquerDiapo(pkg, j.src, j.neuf, j.apres); }); }, Promise.resolve()); });
    }).then(function () {
      edits.forEach(function (e) { if (del[e.n]) return; tasks.push(S(e.n).then(function (d) { if (!d) { manquantes.push(e.n); return null; } return Promise.resolve().then(function () { return e.fn(d, e.n); }).catch(function (err) { if (opt.imported) { echecs.push(e.n); if (root.console) console.warn('Diapositive ' + e.n + ' non mise à jour :', err); } else throw err; }).then(function () { pkg.touch(slidePath(e.n)); }); })); });
      return Promise.all(tasks);
    }).then(function () {
      /* tableaux de domaine trop hauts : suite sur une ou plusieurs slides, l'une après l'autre */
      var tables = PAT.map(function (x) { return [x[0], 2]; }).concat([39, 40, 41, 42, 43, 44, 45, 46, 47].map(function (n) { return [n, 1]; }), [51, 52, 53, 54, 55].map(function (n) { return [n, 1]; }), tabsSvc.filter(function (n) { var rang = (n - 300) % 20; return PAT[rang - 1][1] !== 7; }).map(function (n) { return [n, 2]; }));
      return tables.reduce(function (p, t) { return p.then(function () { return del[t[0]] ? null : decouper(pkg, t[0], t[1], suites, t[0] === 31 || t[0] === 32); }); }, Promise.resolve());
    }).then(function () {
      /* remplacements globaux (nom de l'hôpital, année) */
      var rest = [];
      function globaux(n, d) { if (c.type !== 'hz') rest.push(Promise.resolve().then(function () { all(d.documentElement, NA, 'p').forEach(function (p) { var t = all(p, NA, 't').map(function (x) { return x.textContent; }).join(''); var v = c.fix(t.split('HZ-Kandi').join('HZ-' + nm)); if (v !== t && /(HZ-|[Hh]ôpital de zone|HÔPITAL DE ZONE|CHD)/.test(t)) setPText(p, v); }); })); if (n === 59) all(d.documentElement, NP, 'sp').forEach(function (sh) { /* score global : à droite du titre, sans chevauchement en Arial */
          var tx = all(sh, NA, 't').map(function (x) { return x.textContent; }).join(''), off = all(sh, NA, 'off')[0];
          if (off && /^\s*Evaluation globale/.test(tx)) { all(sh, NA, 'p').forEach(function (q) { var t = all(q, NA, 't').map(function (x) { return x.textContent; }).join(''); setPText(q, t.trim()); var pp = kids(q, NA, 'pPr')[0]; if (pp) pp.setAttribute('algn', 'l'); }); }
          else if (off && /^\s*[\d,]+\s*%\s*$/.test(tx)) off.setAttribute('x', '10200000');
        }); renommer(d, oldNM.toUpperCase(), NAME); renommer(d, oldNM, nm); if (oldNM !== 'Kandi') { renommer(d, 'KANDI', NAME); renommer(d, 'Kandi', nm); } if (Y !== oldY && n !== 60 && n !== 1) replaceDoc(d, new RegExp(oldY), Y); pkg.touch(slidePath(n)); }
      for (var n = 1; n <= 72; n++) (function (n) { if (del[n]) return; rest.push(S(n).then(function (d) { if (!d) return; globaux(n, d); })); })(n);
      suites.concat(extra).forEach(function (n) { rest.push(S(n).then(function (d) { if (!d) return; globaux(n, d); })); });
      return Promise.all(rest);
    }).then(function () {
      var cj = chartJobs.filter(function (j) { return !del[j.n]; });
      return Promise.all(cj.map(function (j) { return S(j.n).then(function (sd) { return sd ? slideCharts(pkg, j.n, sd) : []; }).then(function (paths) { return Promise.all(paths.map(function (p, i) { if (!j.spec[i]) return null; return pkg.load(p).then(function (cd) { setChartDoc(cd, j.spec[i]); pkg.touch(p); }); })); }); }));
    }).then(function () {
      /* liens externes des graphiques (fichier Excel de l'auteur) : retirés */
      var ps = []; zip.forEach(function (p) { if (/^ppt\/charts\/_rels\/chart\d+\.xml\.rels$/.test(p)) ps.push(p); });
      return Promise.all(ps.map(function (p) { return pkg.load(p).then(function (rd) { all(rd.documentElement, NREL, 'Relationship').forEach(function (r) { if (r.getAttribute('TargetMode') === 'External') r.parentNode.removeChild(r); }); pkg.touch(p); }); }));
    }).then(function () { return removeSlides(pkg, zip, Object.keys(del).map(Number)); })
      .then(function () { return retirerImagesOrphelines(zip, pkg); })
      .then(function () { return renumber(pkg); })
      .then(function () { return toutArial(pkg, zip); })
      .then(function () { if (opt.notes && echecs.length) opt.notes.push('Diapositives dont la mise en forme ne correspond pas au canevas, laissées telles quelles (à vérifier) : ' + echecs.sort(function (x, z) { return x - z; }).join(', ') + '.'); if (opt.notes && manquantes.length) opt.notes.push('Diapositives du canevas absentes de l’ancien fichier, donc non générées : ' + manquantes.filter(function (n, i, a) { return a.indexOf(n) === i; }).sort(function (x, z) { return x - z; }).join(', ') + '.'); pkg.flush(); return zip.generateAsync({ type: opt.out || 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', compression: 'DEFLATE' }); });
  }

  function replaceImage(pkg, n, sdoc, pic, dataUrl) {
    var mm = /^data:image\/(png|jpe?g);base64,(.*)$/.exec(dataUrl), ext = mm[1] === 'png' ? 'png' : 'jpeg', name = 'ppt/media/hz_carte_' + n + '.' + (ext === 'jpeg' ? 'jpg' : 'png'), blip = all(pic, NA, 'blip')[0], rid = blip.getAttributeNS(NR, 'embed');
    pkg.zip.file(name, mm[2], { base64: true });
    return pkg.load(relsPath(slidePath(n))).then(function (rd) {
      all(rd.documentElement, NREL, 'Relationship').forEach(function (r) { if (r.getAttribute('Id') === rid) r.setAttribute('Target', '../media/' + name.split('/').pop()); });
      pkg.touch(relsPath(slidePath(n)));
      return pkg.load('[Content_Types].xml').then(function (ct) {
        var ex = ext === 'png' ? 'png' : 'jpg', has = all(ct.documentElement, NCT, 'Default').some(function (x) { return x.getAttribute('Extension') === ex; });
        if (!has) { var df = mk(ct, NCT, 'Default'); df.setAttribute('Extension', ex); df.setAttribute('ContentType', ex === 'png' ? 'image/png' : 'image/jpeg'); ct.documentElement.insertBefore(df, ct.documentElement.firstChild); }
        pkg.touch('[Content_Types].xml');
      });
    });
  }

  /** Crée la slide `neuf` à partir du canevas d'origine de la slide `src` et l'insère après la slide `apres`. */
  function dupliquerDiapo(pkg, src, neuf, apres) {
    return Promise.all([pkg.text(slidePath(src)), pkg.text(relsPath(slidePath(src))), pkg.load('ppt/presentation.xml'), pkg.load('ppt/_rels/presentation.xml.rels'), pkg.load('[Content_Types].xml')]).then(function (a) {
      if (a[0] === null) return;
      var pres = a[2], rels = a[3], ct = a[4], rid = 'rIdPP' + neuf;
      pkg.zip.file(slidePath(neuf), a[0]); pkg.zip.file(relsPath(slidePath(neuf)), a[1]);
      var rel = mk(rels, NREL, 'Relationship'); rel.setAttribute('Id', rid); rel.setAttribute('Type', NR + '/slide'); rel.setAttribute('Target', 'slides/slide' + neuf + '.xml'); rels.documentElement.appendChild(rel);
      var ov = mk(ct, NCT, 'Override'); ov.setAttribute('PartName', '/' + slidePath(neuf)); ov.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'); ct.documentElement.appendChild(ov);
      var ridApres = all(rels.documentElement, NREL, 'Relationship').filter(function (r) { return r.getAttribute('Target') === 'slides/slide' + apres + '.xml'; })[0].getAttribute('Id');
      var ids = all(pres.documentElement, NP, 'sldId'), ref = ids.filter(function (s) { return s.getAttributeNS(NR, 'id') === ridApres; })[0];
      var id = Math.max.apply(null, ids.map(function (s) { return Number(s.getAttribute('id')); })) + 1;
      var el = mk(pres, NP, 'p:sldId'); el.setAttribute('id', String(id)); el.setAttributeNS(NR, 'r:id', rid); ref.parentNode.insertBefore(el, ref.nextSibling);
      pkg.touch('ppt/presentation.xml'); pkg.touch('ppt/_rels/presentation.xml.rels'); pkg.touch('[Content_Types].xml');
    });
  }

  /** Comme dupliquerDiapo, pour une slide qui porte un graphique : le graphique est copié sous un nouveau nom (sans classeur lié). */
  function dupliquerGraphique(pkg, src, neuf, apres) {
    return dupliquerDiapo(pkg, src, neuf, apres).then(function () {
      var rp = relsPath(slidePath(neuf));
      return Promise.all([pkg.text(rp), pkg.load('[Content_Types].xml')]).then(function (a) {
        if (a[0] === null) return;
        var m = /Target="\.\.\/charts\/(chart\d+\.xml)"/.exec(a[0]); if (!m) return;
        var max = 0; pkg.zip.forEach(function (p) { var q = /^ppt\/charts\/chart(\d+)\.xml$/.exec(p); if (q && Number(q[1]) > max) max = Number(q[1]); });
        var nn = 'chart' + (max + 1) + '.xml';
        return pkg.text('ppt/charts/' + m[1]).then(function (cx) {
          if (cx === null) return;
          pkg.zip.file('ppt/charts/' + nn, cx);
          pkg.zip.file(rp, a[0].replace('../charts/' + m[1], '../charts/' + nn));
          var ov = mk(a[1], NCT, 'Override'); ov.setAttribute('PartName', '/ppt/charts/' + nn); ov.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'); a[1].documentElement.appendChild(ov);
          pkg.touch('[Content_Types].xml');
        });
      });
    });
  }

  /** Hauteur probable (EMU) d'une ligne de tableau : texte le plus long rapporté à la largeur de sa colonne. */
  function hauteurLigne(tr, cols) {
    var h = 0;
    kids(tr, NA, 'tc').forEach(function (tc, j) {
      if (tc.getAttribute('hMerge') || tc.getAttribute('vMerge')) return;
      var span = Number(tc.getAttribute('gridSpan') || 1), w = 0; for (var k = j; k < j + span; k++) w += cols[k] || 0;
      var haut = 0;
      all(tc, NA, 'p').forEach(function (p) {
        var rp = all(p, NA, 'rPr')[0], pt = rp && rp.getAttribute('sz') ? Number(rp.getAttribute('sz')) / 100 : 18, txt = all(p, NA, 't').map(function (t) { return t.textContent; }).join('');
        var parLigne = Math.max(1, Math.floor((w / 12700 - 8) / (pt * 0.45)));
        haut += Math.max(1, Math.ceil(txt.length / parLigne)) * pt * 1.2 * 12700;
      });
      if (haut + 64770 > h) h = haut + 64770;
    });
    return Math.round(h);
  }
  /** v121 : fait tenir un tableau sur sa diapositive (colonne des libellés élargie, police des lignes réduite juste ce qu'il faut). */
  function tenirSurUnePage(gf, tetes) {
    var tbl = all(gf, NA, 'tbl')[0], gc = kids(kids(tbl, NA, 'tblGrid')[0], NA, 'gridCol'), xf = all(gf, NP, 'xfrm')[0];
    if (gc.length !== 4) return;
    var FW = 11150000, larg = [0, 1112302, 1066800, 1300000]; larg[0] = FW - larg[1] - larg[2] - larg[3];
    gc.forEach(function (g, i) { g.setAttribute('w', String(larg[i])); });
    kids(xf, NA, 'off')[0].setAttribute('x', '421000'); kids(xf, NA, 'ext')[0].setAttribute('cx', String(FW));
    var trs = kids(tbl, NA, 'tr'), y = Number(kids(xf, NA, 'off')[0].getAttribute('y'));
    var place = 6320000 - y - trs.slice(0, tetes).reduce(function (a, tr) { return a + hauteurLigne(tr, larg); }, 0);
    [1800, 1600, 1400, 1200, 1100].some(function (sz) {
      var somme = 0;
      trs.slice(tetes).forEach(function (tr) {
        all(tr, NA, 'rPr').concat(all(tr, NA, 'endParaRPr')).forEach(function (r) { r.setAttribute('sz', String(sz)); });
        var h = hauteurLigne(tr, larg); tr.setAttribute('h', String(h)); somme += h;
      });
      return somme <= place;
    });
  }

  /* ---------- v123 : diapositives denses, Arial, interligne 1,5 ---------- */
  var BAS = 6650000, TAILLES = [2200, 2000, 1800, 1600, 1400];
  function lignesTexte(txt, wPt, pt) { var par = Math.max(1, Math.floor((wPt - 14) / (pt * 0.47))); return String(txt).split('\n').reduce(function (a, p) { return a + Math.max(1, Math.ceil(p.length / par)); }, 0); }
  /** Hauteur probable (EMU) d'une ligne de texte simple : cellules [textes], largeurs en EMU. */
  function hauteurTextes(cells, cols, sz) { var pt = sz / 100; /* marge de sûreté : gras et retours à la ligne */
    return Math.round((Math.max.apply(null, cells.map(function (t, j) { return lignesTexte(t, cols[j] / 12700, cols.length > 1 ? pt * (j ? 1.04 : 1.14) : pt); })) * pt * (cols.length > 1 ? 1.74 : 1.68) + 6) * 12700); }
  function hauteurAt(tr, cols, sz) {
    var pt = sz / 100, h = 0;
    kids(tr, NA, 'tc').forEach(function (tc, j) {
      if (tc.getAttribute('hMerge') || tc.getAttribute('vMerge')) return;
      var span = Number(tc.getAttribute('gridSpan') || 1), w = 0; for (var k = j; k < j + span; k++) w += cols[k] || 0;
      var n = all(tc, NA, 'p').reduce(function (a, p) { return a + lignesTexte(all(p, NA, 't').map(function (t) { return t.textContent; }).join(''), w / 12700, pt); }, 0);
      h = Math.max(h, n * pt * 1.68 + 4);
    });
    return Math.round(h * 12700);
  }
  function interligne(doc, p, val) {
    var pp = kids(p, NA, 'pPr')[0]; if (!pp) { pp = mk(doc, NA, 'a:pPr'); p.insertBefore(pp, p.firstChild); }
    kids(pp, NA, 'lnSpc').concat(kids(pp, NA, 'spcBef'), kids(pp, NA, 'spcAft')).forEach(function (x) { pp.removeChild(x); });
    var l = mk(doc, NA, 'a:lnSpc'), v = mk(doc, NA, 'a:spcPct'); v.setAttribute('val', String(val)); l.appendChild(v); pp.insertBefore(l, pp.firstChild);
  }
  function habiller(doc, tr, sz, h) {
    all(tr, NA, 'rPr').concat(all(tr, NA, 'endParaRPr')).forEach(function (r) { r.setAttribute('sz', String(sz)); });
    all(tr, NA, 'p').forEach(function (p) { interligne(doc, p, 150000); });
    all(tr, NA, 'tcPr').forEach(function (c) { c.setAttribute('marT', '22860'); c.setAttribute('marB', '22860'); });
    tr.setAttribute('h', String(h));
  }
  /* Le tableau reste sur UNE diapositive en réduisant la police (22 → 14 pt) ; il n'est coupé que s'il ne tient pas à 14 pt. */
  function decouper(pkg, n, tetes, suites, unePage) {
    return pkg.load(slidePath(n)).then(function (d) {
      if (!d) return;
      var gf = all(d.documentElement, NP, 'graphicFrame')[0]; if (!gf) return;
      var tbl = all(gf, NA, 'tbl')[0], cols = kids(kids(tbl, NA, 'tblGrid')[0], NA, 'gridCol').map(function (g) { return Number(g.getAttribute('w')); });
      var y = Number(kids(all(gf, NP, 'xfrm')[0], NA, 'off')[0].getAttribute('y'));
      var basTitre = 0; all(d.documentElement, NP, 'sp').forEach(function (sh) { /* le tableau ne doit pas passer sous le titre */
        var o = all(sh, NA, 'off')[0], e = all(sh, NA, 'ext').filter(function (x) { return x.hasAttribute('cy'); })[0]; if (!o || !e) return;
        var oy = Number(o.getAttribute('y')), fin = oy + Number(e.getAttribute('cy')); if (oy > 500000 && oy < 1800000 && fin < 2100000 && all(sh, NA, 't').length) basTitre = Math.max(basTitre, fin);
      });
      if (basTitre + 40000 > y) { y = basTitre + 40000; kids(all(gf, NP, 'xfrm')[0], NA, 'off')[0].setAttribute('y', String(y)); pkg.touch(slidePath(n)); }
      if (cols.length >= 2 && cols.length <= 4) { /* colonnes chiffrées assez larges pour « Hospitalisé » ; le reste va aux libellés */
        var FW = 11150000, num = cols.length === 4 ? 1750000 : 1900000, xf = all(gf, NP, 'xfrm')[0];
        cols = cols.map(function (w, j) { return j ? num : FW - num * (cols.length - 1); });
        kids(kids(tbl, NA, 'tblGrid')[0], NA, 'gridCol').forEach(function (g, j) { g.setAttribute('w', String(cols[j])); });
        kids(xf, NA, 'off')[0].setAttribute('x', '421000'); kids(xf, NA, 'ext')[0].setAttribute('cx', String(FW)); pkg.touch(slidePath(n));
      }
      var trs = kids(tbl, NA, 'tr'), tailles = unePage ? TAILLES.concat([1200, 1100]) : TAILLES;
      var hauts = function (sz) { return trs.map(function (tr, r) { return hauteurAt(tr, cols, sz) * (r < tetes ? 0.68 : 1); }).map(Math.round); };
      var somme = function (a) { return a.reduce(function (t, x) { return t + x; }, 0); };
      var sz = tailles.filter(function (z) { return y + somme(hauts(z)) <= BAS; })[0];
      var N = trs.length - tetes - 1;
      if (sz || unePage || N < 4) {
        sz = sz || tailles[tailles.length - 1];
        var hz = hauts(sz); trs.forEach(function (tr, r) { habiller(d, tr, sz, hz[r]); if (r < tetes) all(tr, NA, 'p').forEach(function (p) { interligne(d, p, 100000); }); }); pkg.touch(slidePath(n)); return;
      }
      /* coupure : le moins de pages possible à 14 pt, puis la plus grande police qui tient */
      var h14 = hauts(1400), place = BAS - y - somme(h14.slice(0, tetes)), dom = h14[h14.length - 1], fins = null;
      for (var k = 2; k <= Math.floor(N / 2) && !fins; k++) {
        var f = []; for (var q = 1; q <= k; q++) f.push(Math.round(N * q / k));
        if (f.every(function (fin, p) { var deb = p ? f[p - 1] : 0; return somme(h14.slice(tetes + deb, tetes + fin)) + (p === k - 1 ? dom : 0) <= place; })) fins = f;
      }
      if (!fins) fins = [Math.ceil(N / 2), N];
      var complet = ser(d), numeros = [n];
      for (var i = 1; i < fins.length; i++) numeros.push(100 + suites.length + i - 1);
      var chaine = Promise.resolve();
      numeros.slice(1).forEach(function (num, i) { chaine = chaine.then(function () { suites.push(num); return dupliquerDiapo(pkg, n, num, numeros[i]); }); });
      return chaine.then(function () {
        numeros.forEach(function (num, p) {
          var doc = parse(complet), t = all(doc.documentElement, NA, 'tbl')[0], lignes = kids(t, NA, 'tr');
          var debut = p ? fins[p - 1] : 0, fin = fins[p], derniere = p === numeros.length - 1;
          var gardees = lignes.filter(function (tr, r) {
            var i = r - tetes, garder = r < tetes || (r === lignes.length - 1 ? derniere : i >= debut && i < fin);
            if (!garder) t.removeChild(tr); return garder;
          });
          var taille = TAILLES.filter(function (z) { return y + somme(gardees.map(function (tr) { return hauteurAt(tr, cols, z); })) <= BAS; })[0] || 1400;
          gardees.forEach(function (tr, r) { habiller(doc, tr, taille, hauteurAt(tr, cols, taille)); if (r < tetes) all(tr, NA, 'p').forEach(function (p) { interligne(doc, p, 100000); }); });
          pkg.docs[slidePath(num)] = doc; pkg.touch(slidePath(num));
        });
      });
    });
  }

  /** Police du document : Arial partout (diapositives et graphiques). */
  function lignesMots(t, parLigne) { var n = 1, l = 0; String(t).split(/\s+/).filter(Boolean).forEach(function (m) { if (!l) l = m.length; else if (l + 1 + m.length <= parLigne) l += 1 + m.length; else { n++; l = m.length; } }); return n; }
  /** Aucun titre ne déborde de son cadre : bandeau élargi puis police réduite ; grands titres réduits ou cadre agrandi. */
  function ajusterTitres(xml) {
    var d = parse(xml), change = false;
    all(d.documentElement, NP, 'sp').forEach(function (sh) {
      var xf = all(sh, NA, 'xfrm')[0], tb = txBody(sh); if (!xf || !tb) return;
      var off = kids(xf, NA, 'off')[0], ext = kids(xf, NA, 'ext')[0]; if (!off || !ext) return;
      var textes = kids(tb, NA, 'p').map(function (p) { return all(p, NA, 't').map(function (x) { return x.textContent; }).join('').replace(/\s+/g, ' ').trim(); }).filter(Boolean);
      var tout = textes.join(' '), runs = all(tb, NA, 'rPr'), max = Math.max.apply(null, [0].concat(runs.map(function (r) { return Number(r.getAttribute('sz') || 0); })));
      if (!tout || max < 2400 || tout.length > 220 || textes.length > 2 || all(tb, NA, 'spcPct').some(function (x) { return Number(x.getAttribute('val')) >= 130000; })) return;
      var lettres = tout.replace(/[^A-Za-zÀ-ÿ]/g, ''), maj = lettres && lettres === lettres.toUpperCase(), k = maj ? 0.7 : 0.6;
      var cx = Number(ext.getAttribute('cx')), cy = Number(ext.getAttribute('cy')), x = Number(off.getAttribute('x'));
      var lignes = function (sz, w) { return textes.reduce(function (a, t) { return a + lignesMots(t, Math.max(8, Math.floor((w / 12700 - 16) / (sz / 100 * k)))); }, 0); };
      var haut = function (sz, w) { return Math.round((lignes(sz, w) * sz / 100 * 1.2 + 10) * 12700); };
      var sz = max, w = cx;
      if (max < 3200) { /* bandeau : une seule ligne */
        if (lignes(sz, w) > textes.length) { w = Math.max(cx, Math.min(11150000, Math.round((tout.length * sz / 100 * k + 30) * 12700))); while (sz > 1800 && lignes(sz, w) > textes.length) sz -= 100; }
      } else {
        var limite = Math.max(cy, max >= 4000 ? cy : 1900000);
        while (sz > 2400 && haut(sz, w) > limite) sz -= 200;
      }
      var h = Math.max(cy, haut(sz, w));
      if (sz === max && w === cx && h === cy) return;
      change = true;
      if (w !== cx) { off.setAttribute('x', String(Math.max(400000, Math.min(11560000 - w, Math.round(x + cx / 2 - w / 2))))); ext.setAttribute('cx', String(w)); }
      ext.setAttribute('cy', String(h));
      runs.concat(all(tb, NA, 'endParaRPr'), all(tb, NA, 'defRPr')).forEach(function (r) { if (Number(r.getAttribute('sz') || 0) > sz) r.setAttribute('sz', String(sz)); });
      if (max >= 3200) kids(tb, NA, 'p').forEach(function (p) { interligne(d, p, 100000); });
    });
    return change ? ser(d) : xml;
  }
  function toutArial(pkg, zip) {
    pkg.flush();
    var ps = []; zip.forEach(function (p) { if (/^ppt\/(slides\/slide|charts\/chart)\d+\.xml$/.test(p)) ps.push(p); });
    return Promise.all(ps.map(function (p) { return zip.file(p).async('string').then(function (t) { t = t.replace(/typeface="Arial Narrow"/g, 'typeface="Arial"'); zip.file(p, /slides/.test(p) ? ajusterTitres(t) : t); }); })).then(function () { pkg.docs = {}; pkg.dirty = {}; });
  }

  /** Retire un graphique d'une slide (relation, fichier, déclaration). */
  function retirerGraphique(pkg, n, rid) {
    return Promise.all([pkg.load(relsPath(slidePath(n))), pkg.load('[Content_Types].xml')]).then(function (a) {
      var rel = all(a[0].documentElement, NREL, 'Relationship').filter(function (r) { return r.getAttribute('Id') === rid; })[0]; if (!rel) return;
      var cp = resolve(slidePath(n), rel.getAttribute('Target')); rel.parentNode.removeChild(rel); pkg.touch(relsPath(slidePath(n)));
      return pkg.load(relsPath(cp)).then(function (cr) {
        var parts = [cp, relsPath(cp)];
        if (cr) all(cr.documentElement, NREL, 'Relationship').forEach(function (r) { if (r.getAttribute('TargetMode') !== 'External') parts.push(resolve(cp, r.getAttribute('Target'))); });
        parts.forEach(function (p) { pkg.zip.remove(p); delete pkg.docs[p]; delete pkg.dirty[p]; });
        all(a[1].documentElement, NCT, 'Override').forEach(function (o) { if (parts.indexOf(o.getAttribute('PartName').replace(/^\//, '')) >= 0) o.parentNode.removeChild(o); });
        pkg.touch('[Content_Types].xml');
      });
    });
  }

  function removeSlides(pkg, zip, nums) {
    if (!nums.length) return Promise.resolve();
    return Promise.all([pkg.load('ppt/presentation.xml'), pkg.load('ppt/_rels/presentation.xml.rels'), pkg.load('[Content_Types].xml')]).then(function (a) {
      var pres = a[0], rels = a[1], ct = a[2], byTarget = {};
      all(rels.documentElement, NREL, 'Relationship').forEach(function (r) { byTarget[r.getAttribute('Target')] = r; });
      var jobs = nums.map(function (n) {
        var rel = byTarget['slides/slide' + n + '.xml']; if (!rel) return Promise.resolve();
        var rid = rel.getAttribute('Id');
        all(pres.documentElement, NP, 'sldId').forEach(function (s) { if (s.getAttributeNS(NR, 'id') === rid) s.parentNode.removeChild(s); });
        rel.parentNode.removeChild(rel);
        var parts = [slidePath(n), relsPath(slidePath(n))];
        return pkg.load(relsPath(slidePath(n))).then(function (rd) {
          var sub = []; if (rd) all(rd.documentElement, NREL, 'Relationship').forEach(function (r) { if (/\/chart$/.test(r.getAttribute('Type'))) sub.push(resolve(slidePath(n), r.getAttribute('Target'))); });
          return Promise.all(sub.map(function (cp) { parts.push(cp, relsPath(cp)); return pkg.load(relsPath(cp)).then(function (cr) { if (cr) all(cr.documentElement, NREL, 'Relationship').forEach(function (r) { if (r.getAttribute('TargetMode') !== 'External') parts.push(resolve(cp, r.getAttribute('Target'))); }); }); }));
        }).then(function () {
          parts.forEach(function (p) { zip.remove(p); delete pkg.docs[p]; delete pkg.dirty[p]; });
          all(ct.documentElement, NCT, 'Override').forEach(function (o) { if (parts.indexOf(o.getAttribute('PartName').replace(/^\//, '')) >= 0) o.parentNode.removeChild(o); });
        });
      });
      return Promise.all(jobs).then(function () { pkg.touch('ppt/presentation.xml'); pkg.touch('ppt/_rels/presentation.xml.rels'); pkg.touch('[Content_Types].xml'); });
    });
  }
  /** Retire les images qui ne sont plus utilisées par aucune slide conservée. */
  function retirerImagesOrphelines(zip, pkg) {
    pkg.flush();
    var rels = [], utiles = {};
    zip.forEach(function (p) { if (/\.rels$/.test(p)) rels.push(p); });
    return Promise.all(rels.map(function (p) { return zip.file(p).async('string').then(function (t) { (t.match(/Target="[^"]*media\/[^"]+"/g) || []).forEach(function (m) { utiles[m.slice(0, -1).split('/').pop()] = true; }); }); })).then(function () {
      var orphelines = []; zip.forEach(function (p, f) { if (!f.dir && p.indexOf('ppt/media/') === 0 && !utiles[p.split('/').pop()]) orphelines.push(p); });
      orphelines.forEach(function (p) { zip.remove(p); });
    });
  }
  /** Met à jour les numéros de page (champs) selon l'ordre final. */
  function renumber(pkg) {
    return pkg.load('ppt/presentation.xml').then(function (pres) {
      return pkg.load('ppt/_rels/presentation.xml.rels').then(function (rels) {
        var map = {}; all(rels.documentElement, NREL, 'Relationship').forEach(function (r) { map[r.getAttribute('Id')] = r.getAttribute('Target'); });
        var order = all(pres.documentElement, NP, 'sldId').map(function (s) { return 'ppt/' + map[s.getAttributeNS(NR, 'id')]; });
        return Promise.all(order.map(function (p, i) { return pkg.load(p).then(function (d) { all(d.documentElement, NA, 'fld').forEach(function (f) { if (/slidenum/i.test(f.getAttribute('type') || '')) { var t = kids(f, NA, 't')[0]; if (t) t.textContent = String(i + 1); } }); pkg.touch(p); }); }));
      });
    });
  }

  root.RapportModelePpt = { build: build, inspect: inspect, _t: { replaceAcross: replaceAcross, setPText: setPText, fillTable: fillTable } };
})(typeof window !== 'undefined' ? window : globalThis);
