/* rapport_modele_pptx.js (v94) — PowerPoint « hôpital » généré À PARTIR DU CANEVAS (modele/modele_hopital.pptx, rapport HZ-Kandi 2026).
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
    var tmpl = rows[headRows + nT - 1];
    while (nT < items.length) { var cl = tmpl.cloneNode(true); (domRow ? tbl.insertBefore(cl, domRow) : tbl.appendChild(cl)); nT++; rows = kids(tbl, NA, 'tr'); }
    while (nT > items.length && nT > 1) { tbl.removeChild(rows[headRows + nT - 1]); nT--; rows = kids(tbl, NA, 'tr'); }
    var same = keepLabels && nT === items.length;
    items.forEach(function (d, i) {
      var tcs = kids(rows[headRows + i], NA, 'tc');
      d.forEach(function (v, j) { if (j === 0 && same) return; if (tcs[j]) setCell(tcs[j], v); });
    });
    if (dom) { var tcs = kids(domRow, NA, 'tc'); dom.forEach(function (v, j) { if (j === 0 && keepLabels) return; if (tcs[j]) setCell(tcs[j], v); }); }
  }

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

  function build(res, opt) {
    opt = opt || {};
    var JS = root.JSZip; if (!JS) return Promise.reject(new Error('JSZip indisponible'));
    var getTpl = opt.template ? Promise.resolve(opt.template) : fetch((opt.base || 'modele/') + 'modele_hopital.pptx').then(function (r) { if (!r.ok) throw new Error('canevas introuvable'); return r.arrayBuffer(); });
    return getTpl.then(function (buf) { return JS.loadAsync(buf); }).then(function (zip) { return fill(zip, res, opt); });
  }

  function fill(zip, res, opt) {
    var pkg = new Pkg(zip), c = res.ctx, ci = c.ci, data = c.data, P = c.P || {}, m = res.meta || {}, Y = String(c.edition), nm = c.nm, NAME = nm.toUpperCase();
    var U = ci.usagers, PE = ci.personnel, CO = ci.communaute, sp = !!(U && U.hospitalise && U.hospitalise.n && U.ambulatoire && U.ambulatoire.n);
    var del = {}, edits = [];
    function E(n, fn) { edits.push({ n: n, fn: fn }); }
    function S(n) { return pkg.load(slidePath(n)); }
    function drop() { for (var i = 0; i < arguments.length; i++) del[arguments[i]] = true; }
    var NAv = function (v) { return isNum(v) ? f1(v) : 'NA'; };
    var colorsOf = function (vals, mean) { return vals.map(function (v) { return isNum(v) && isNum(mean) && v >= mean ? GREEN : RED; }); };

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
    E(7, function (d) { replaceDoc(d, /en 2026/, 'en ' + Y); });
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
    if (U) PAT.forEach(function (x) {
      E(x[0], function (d) {
        var cn = U.cats[x[1]]; if (!cn) return;
        var its = (U.all.items[cn] || []).slice(x[2], x[3]), ih = sp ? (U.hospitalise.items[cn] || []).slice(x[2], x[3]) : [], ia = sp ? (U.ambulatoire.items[cn] || []).slice(x[2], x[3]) : [];
        var rows = its.map(function (it, j) { return [it.t, NAv(ih[j] && ih[j].s), NAv(ia[j] && ia[j].s), NAv(it.s)]; });
        var dom = x[4] ? [cn, NAv(sp ? U.hospitalise.cats[cn] : null), NAv(sp ? U.ambulatoire.cats[cn] : null), NAv(U.all.cats[cn])] : null;
        fillTable(shape(d, 2), 2, rows, dom, true);
      });
    });
    E(24, function (d) {
      var tv = U && U.tenues, svs = tv ? Object.keys(tv) : [];
      if (!svs.length) { del[24] = true; return; }
      function sv(o) { return Object.keys(o || {}).reduce(function (a, k) { return a + o[k]; }, 0); }
      svs.sort(function (a, b) { return sv(tv[b]) - sv(tv[a]); });
      var ts = {}; svs.forEach(function (s) { Object.keys(tv[s]).forEach(function (k) { ts[k] = (ts[k] || 0) + tv[s][k]; }); });
      var tn = Object.keys(ts).sort(function (a, b) { return ts[b] - ts[a]; }).slice(0, 2); while (tn.length < 2) tn.push(''); var tot = svs.reduce(function (a, s) { return a + sv(tv[s]); }, 0);
      var rows = svs.map(function (s) { return [s].concat(tn.map(function (k) { return k && tv[s][k] ? String(tv[s][k]) : '-'; }), [String(sv(tv[s]))]); });
      var gf = shape(d, 2), tbl = all(gf, NA, 'tbl')[0], hr = kids(tbl, NA, 'tr')[0], tcs = kids(hr, NA, 'tc');
      tn.forEach(function (k, j) { setCell(tcs[1 + j], k); });
      fillTable(gf, 1, rows, ['Total'].concat(tn.map(function (k) { return k ? String(ts[k]) : '-'; }), [String(tot)]), false);
      var el = shape(d, 5); if (el) el.parentNode.removeChild(el);
    });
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
    function globalChart(t, n, titleId, bubleId) {
      var vals = t.cats.map(function (k) { return t.all.cats[k]; }), mean = t.all.o;
      chartJobs.push({ n: n, spec: [{ series: [vals, vals.map(function (v) { return v >= mean ? v : 0; }), vals.map(function (v) { return v < mean ? v : 0; }), vals.map(function () { return mean; })], colors: colorsOf(vals, mean) }] });
      E(n, function (d) {
        [titleId, bubleId].forEach(function (id) { var sh = id && shape(d, id); if (sh) all(sh, NA, 'p').forEach(function (p) { replaceAcross(p, /\d+,\d+%/, pct(mean)); }); });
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
      var yes = [q(AA.AA1, 'oui'), q(AA.AA2, 'oui'), q(AA.AA3, 'oui'), q(AA.AA4, 'non')], dk = [q(AA.AA1, 'ne sait pas'), q(AA.AA2, 'ne sait pas'), q(AA.AA3, 'ne sait pas'), 0];
      chartJobs.push({ n: 37, spec: [{ series: [null, yes.map(function (x) { return 100 * x / nU; })] }, { series: [null, dk.map(function (x) { return 100 * x / nU; })] }] });
      E(37, function (d) {
        var NMS = ['vente illicite de médicaments', 'détournement de malades', 'sollicitation de cadeaux', 'prestation non justifiée'], pr = [];
        yes.forEach(function (x, i) { if (x) pr.push(x + ' ' + NMS[i]); });
        var tot = yes.reduce(function (a, b) { return a + b; }, 0), nsp = dk.reduce(function (a, b) { return a + b; }, 0), txt;
        if (!tot && !nsp) txt = 'Aucun patient n’a déclaré avoir été victime de pratique parallèle (vente illicite de médicaments, détournement de malades, sollicitation de cadeaux ou prestation non justifiée).';
        else txt = (tot ? 'Seuls ' + tot + ' patients (' + pct(100 * tot / nU) + ') ont déclaré avoir été victimes de pratiques parallèles : ' + pr.join(', ') + '.' : 'Aucun patient n’a déclaré avoir été victime de pratique parallèle.') + (nsp ? ' ' + nsp + ' autres ne savaient pas.' : '');
        var s = shape(d, 10); if (s) setParas(s, [txt]);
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
    function verb(n, t, kind) {
      var tx = (t && t.texts) || {}, a = [], b = [];
      Object.keys(tx).forEach(function (col) { var arr = (tx[col] || []).filter(function (v) { return V && V.keep(v); }); if (/^I5$|recommand|am_lior|suggest|propos/i.test(col)) b = b.concat(arr); else a = a.concat(arr); });
      var th = V ? V.analyse(kind === 'sug' ? b : a, kind === 'sug' ? 'sug' : 'neg').slice(0, 5) : [];
      if (!th.length) { drop(n); return; }
      E(n, function (d) {
        var gf = shape(d, 8); fillTable(gf, 1, th.map(function (x) { return [icon(x.motif) + '  ' + x.motif, x.n + ' réponse(s)' + (x.services && x.services !== '—' ? ' — ' + x.services : ''), x.verbatim ? '« ' + x.verbatim + ' »' : '—']; }), null, false);
      });
    }
    verb(63, U, 'neg'); verb(64, U, 'sug'); verb(65, PE, 'neg'); verb(66, PE, 'sug'); verb(67, CO, 'sug');
    if (!PE) { drop(65, 66); } if (!CO) drop(67); if (!U) drop(63, 64);
    /* --- recommandations, conclusion --- */
    E(68, function (d) {
      var rc = (res.recos || []).slice(0, 4).map(function (x) { x = String(x).replace(/\s+/g, ' ').trim().split(/, en traitant| ; |\. /)[0]; return (x.length > 105 ? x.slice(0, 102).replace(/\s+\S*$/, '') + '…' : x).replace(/\.$/, ''); }), s = shape(d, 2); if (!s || !rc.length) return;
      setParas(s, [rc.length + ' axes de recommandations pour améliorer la satisfaction des usagers'].concat(rc));
    });
    E(69, function (d) {
      var s = shape(d, 2), low = null; [U, PE, CO].forEach(function (t) { if (!t) return; t.cats.forEach(function (n, i) { var v = t.all.cats[n]; if (isNum(v) && (!low || v < low.v)) low = { v: v, n: n }; }); });
      var dn = U ? U.cats.filter(function (n) { return isNum(U.all.cats[n]) && U.all.cats[n] < U.all.o; }).sort(function (a, b) { return U.all.cats[a] - U.all.cats[b]; }).slice(0, 3) : [];
      var t = ['Niveau global de satisfaction des usagers en ' + Y + ' est ' + pct(glob) + ' '], lv = [];
      if (U) lv.push(pct(sU) + ' chez les patients,'); if (PE) lv.push(pct(sP) + ' chez le personnel '); if (CO) lv.push(pct(sC) + ' chez les communautés');
      var last = prev ? 'L’étude a montré que le niveau global de satisfaction est ' + (glob >= prev.combined ? 'en progression' : 'en baisse') + ' de ' + f1(Math.abs(glob - prev.combined)) + ' points par rapport à ' + prev.label + '.' : 'L’étude a montré que le niveau global de satisfaction est « ' + (root.RapportBase ? root.RapportBase.qual(glob) : '') + ' ».';
      if (dn.length) last += ' Les domaines à améliorer en priorité chez les patients sont : ' + dn.map(function (n) { return n.toLowerCase() + ' (' + pct(U.all.cats[n]) + ')'; }).join(', ') + '.';
      setParas(s, t.concat(lv, [last]));
    });

    /* --- exécution --- */
    var keys = {}; edits.forEach(function (e) { keys[e.n] = 1; });
    var tasks = [];
    edits.forEach(function (e) { if (del[e.n]) return; tasks.push(S(e.n).then(function (d) { return Promise.resolve(e.fn(d, e.n)).then(function () { pkg.touch(slidePath(e.n)); }); })); });
    return Promise.all(tasks).then(function () {
      /* remplacements globaux (nom de l'hôpital, année) */
      var rest = []; for (var n = 1; n <= 70; n++) (function (n) { if (del[n]) return; rest.push(S(n).then(function (d) { if (!d) return; replaceDoc(d, 'KANDI', NAME); replaceDoc(d, 'Kandi', nm); if (Y !== '2026') replaceDoc(d, /2026/, Y); pkg.touch(slidePath(n)); })); })(n);
      return Promise.all(rest);
    }).then(function () {
      var cj = chartJobs.filter(function (j) { return !del[j.n]; });
      return Promise.all(cj.map(function (j) { return S(j.n).then(function (sd) { return slideCharts(pkg, j.n, sd); }).then(function (paths) { return Promise.all(paths.map(function (p, i) { if (!j.spec[i]) return null; return pkg.load(p).then(function (cd) { setChartDoc(cd, j.spec[i]); pkg.touch(p); }); })); }); }));
    }).then(function () {
      /* liens externes des graphiques (fichier Excel de l'auteur) : retirés */
      var ps = []; zip.forEach(function (p) { if (/^ppt\/charts\/_rels\/chart\d+\.xml\.rels$/.test(p)) ps.push(p); });
      return Promise.all(ps.map(function (p) { return pkg.load(p).then(function (rd) { all(rd.documentElement, NREL, 'Relationship').forEach(function (r) { if (r.getAttribute('TargetMode') === 'External') r.parentNode.removeChild(r); }); pkg.touch(p); }); }));
    }).then(function () { return removeSlides(pkg, zip, Object.keys(del).map(Number)); })
      .then(function () { return renumber(pkg); })
      .then(function () { pkg.flush(); return zip.generateAsync({ type: opt.out || 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', compression: 'DEFLATE' }); });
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

  root.RapportModelePpt = { build: build, _t: { replaceAcross: replaceAcross, setPText: setPText, fillTable: fillTable } };
})(typeof window !== 'undefined' ? window : globalThis);
