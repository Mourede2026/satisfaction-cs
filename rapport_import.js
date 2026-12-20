/* rapport_import.js (v99) — Reprise d'un ANCIEN rapport (Word) ou d'une ANCIENNE présentation (PowerPoint).
 *
 * Principe : les chiffres viennent toujours de la collecte actuelle ; l'ancien fichier ne fournit que la forme.
 *  - Word : on lit les titres de l'ancien rapport (niveaux 1 à 3). Le nouveau rapport reprend les mêmes sections, dans le même ordre ;
 *    une section que l'ancien rapport n'avait pas est retirée, une section de l'ancien rapport que l'application ne sait pas produire est signalée.
 *    Si l'ancien fichier porte les styles du canevas (Titre1…, listes, pied de page), ils sont réutilisés tels quels.
 *  - PowerPoint : l'ancien fichier sert de canevas (voir rapport_modele_pptx.js, RapportModelePpt.inspect / build avec { template, imported }). */
(function (root) {
  'use strict';
  var NW = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  function noAcc(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase(); }
  /** Forme comparable d'un titre : sans numérotation, sans année ni chiffres, sans ponctuation. */
  function norm(s) { return noAcc(s).replace(/[^a-z]+/g, ' ').replace(/\s+/g, ' ').trim(); }
  function words(s) { return norm(s).split(' ').filter(function (w) { return w.length > 2; }); }
  function sim(a, b) {
    var na = norm(a), nb = norm(b); if (!na || !nb) return 0;
    if (na === nb) return 1;
    var wa = words(a), wb = words(b); if (!wa.length || !wb.length) return 0;
    var inter = wa.filter(function (w) { return wb.indexOf(w) >= 0; }).length, uni = wa.length + wb.length - inter, j = inter / uni;
    if (na.length >= 14 && (na.indexOf(nb) === 0 || nb.indexOf(na) === 0)) j = Math.max(j, 0.8);
    return j;
  }
  var IGNORE = /^(sommaire|table des matieres|liste des tableaux|liste des figures|liste des sigles|resume|abstract|mots cles|sigles et abreviations)\b/;

  function parse(xml) { return new root.DOMParser().parseFromString(xml, 'application/xml'); }
  function kids(el, name) { var o = []; for (var n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && n.localName === name) o.push(n); return o; }
  function attr(el, name) { return el ? (el.getAttributeNS(NW, name) || el.getAttribute('w:' + name) || '') : ''; }
  function textOf(p) { var t = ''; var ts = p.getElementsByTagNameNS(NW, 't'); for (var i = 0; i < ts.length; i++) t += ts[i].textContent; return t.replace(/\s+/g, ' ').trim(); }

  /** Niveaux de titre selon les styles : { styleId: niveau } (styles « Titre n » / « Heading n »). */
  function styleLevels(stylesXml) {
    var out = {}, ids = {};
    if (!stylesXml) return { levels: out, ids: ids };
    var d = parse(stylesXml), st = d.getElementsByTagNameNS(NW, 'style');
    for (var i = 0; i < st.length; i++) {
      var id = attr(st[i], 'styleId'), nm = kids(st[i], 'name')[0], nn = attr(nm, 'val'), m = /^(?:heading|titre)\s*([1-9])$/i.exec(nn);
      ids[id] = true; if (m) out[id] = Number(m[1]);
    }
    return { levels: out, ids: ids };
  }

  /** Lit un .docx : titres (niveau 1-3), nombre de tableaux et de figures, styles du canevas disponibles. */
  function readDocx(buf) {
    var JS = root.JSZip; if (!JS) return Promise.reject(new Error('JSZip indisponible'));
    return JS.loadAsync(buf).then(function (zip) {
      var fd = zip.file('word/document.xml'); if (!fd) throw new Error('Ce fichier n’est pas un document Word (.docx) valide.');
      return Promise.all([fd.async('string'), zip.file('word/styles.xml') ? zip.file('word/styles.xml').async('string') : Promise.resolve(''), zip.file('word/numbering.xml') ? zip.file('word/numbering.xml').async('string') : Promise.resolve('')]).then(function (a) {
        var SL = styleLevels(a[1]), doc = parse(a[0]), body = doc.getElementsByTagNameNS(NW, 'body')[0], titles = [], nT = 0, nF = 0, ps = body.getElementsByTagNameNS(NW, 'p'), i;
        for (i = 0; i < ps.length; i++) {
          var p = ps[i], ppr = kids(p, 'pPr')[0], sid = attr(ppr && kids(ppr, 'pStyle')[0], 'val'), ol = ppr && kids(ppr, 'outlineLvl')[0], lvl = 0;
          if (/^(TM\d|TOC|Tabledesillustrations|TableofFigures|Sommaire|En-t)/i.test(sid)) continue;
          if (SL.levels[sid]) lvl = SL.levels[sid]; else if (ol) lvl = Number(attr(ol, 'val')) + 1;
          if (!lvl || lvl > 3) continue;
          var tx = textOf(p); if (!tx || tx.length > 160 || IGNORE.test(noAcc(tx))) continue;
          titles.push({ lvl: lvl, text: tx.replace(/^\s*(\d+\.)+\s*/, '').replace(/^\s*\d+\s+(?=\D)/, '') });
        }
        var cap = a[0].match(/<w:instrText[^>]*>[^<]*SEQ\s+(Tableau|Figure)/gi) || [];
        cap.forEach(function (x) { if (/Tableau/i.test(x)) nT++; else nF++; });
        var need = ['Titre1', 'Titre2', 'Titre3', 'TM1', 'TM2', 'Tabledesillustrations'], miss = need.filter(function (n) { return !SL.ids[n]; });
        var templateOk = !miss.length && /<w:num [^>]*w:numId="3"/.test(a[2]) && !!zip.file('word/footer1.xml') && !zip.file('word/_rels/footer1.xml.rels');
        var lv1 = titles.filter(function (t) { return t.lvl === 1; }).length;
        return { kind: 'docx', titles: titles, nbH1: lv1, nbTables: nT, nbFigures: nF, templateOk: templateOk, manque: miss, ok: lv1 >= 3, raison: lv1 >= 3 ? '' : 'moins de 3 titres de niveau 1 reconnus (les titres doivent utiliser les styles « Titre 1 », « Titre 2 »…)' };
      });
    });
  }

  /* ---------- arbre de sections du modèle généré ---------- */
  function buildTree(blocks) {
    var root0 = { lvl: 0, head: null, own: [], kids: [] }, stack = [root0];
    blocks.forEach(function (x) {
      var m = /^h([123])$/.exec(x.t);
      if (!m) { stack[stack.length - 1].own.push(x); return; }
      var lvl = Number(m[1]), node = { lvl: lvl, head: x, own: [], kids: [] };
      while (stack.length > 1 && stack[stack.length - 1].lvl >= lvl) stack.pop();
      stack[stack.length - 1].kids.push(node); stack.push(node);
    });
    return root0;
  }
  function flatten(node, out) {
    if (node.head) out.push(node.head);
    node.own.forEach(function (b) { out.push(b); });
    node.kids.forEach(function (k) { flatten(k, out); });
    return out;
  }
  function oldTree(titles) {
    var root0 = { lvl: 0, kids: [] }, stack = [root0];
    titles.forEach(function (t) {
      var node = { lvl: t.lvl, text: t.text, kids: [] };
      while (stack.length > 1 && stack[stack.length - 1].lvl >= t.lvl) stack.pop();
      // un niveau sauté (1 -> 3) : rattaché au dernier parent disponible
      stack[stack.length - 1].kids.push(node); stack.push(node);
    });
    return root0;
  }
  /** Réordonne / filtre les enfants du modèle selon ceux de l'ancien document. */
  function align(mNode, oNode, rep, path) {
    if (!oNode.kids.length) { mNode.kids.forEach(function (k) { align(k, { kids: [] }, rep, path + ' > ' + k.head.text); }); return; }   // l'ancien fichier ne détaille pas ce niveau : on garde tout
    var used = {}, out = [];
    oNode.kids.forEach(function (o) {
      var best = null, bs = 0;
      mNode.kids.forEach(function (k, i) { if (used[i]) return; var s = sim(k.head.text, o.text); if (s > bs) { bs = s; best = i; } });
      if (best !== null && bs >= 0.5) { used[best] = true; out.push(mNode.kids[best]); align(mNode.kids[best], o, rep, path + ' > ' + o.text); rep.kept++; }
      else rep.inconnues.push(o.text);
    });
    mNode.kids.forEach(function (k, i) { if (!used[i]) rep.retirees.push(k.head.text); });
    mNode.kids = out;
  }
  function renumber(res) {
    var nt = 0, nf = 0;
    res.model.blocks.forEach(function (x) { if (x.t === 'table') x.no = ++nt; else if (x.t === 'chart' || x.t === 'image') x.no = ++nf; });
    res.model.nt = nt; res.model.nf = nf;
  }
  /** Applique la structure d'un ancien rapport au rapport généré. Renvoie un compte rendu { ok, kept, retirees, inconnues, message }. */
  function applyStructure(res, profile) {
    var rep = { ok: false, kept: 0, retirees: [], inconnues: [], message: '' };
    if (!profile || !profile.titles || !res || !res.model) return rep;
    var tree = buildTree(res.model.blocks), o = oldTree(profile.titles);
    // contrôle de cohérence : au moins la moitié des titres de niveau 1 de l'ancien rapport doivent exister dans le nouveau
    var h1 = o.kids.length, hit = o.kids.filter(function (k) { return tree.kids.some(function (m) { return sim(m.head.text, k.text) >= 0.5; }); }).length;
    if (h1 < 3 || hit < Math.ceil(h1 / 2)) { rep.message = 'Structure de l’ancien rapport non reconnue (' + hit + ' titre(s) de niveau 1 sur ' + h1 + ' correspondent au canevas) : le rapport est généré avec la structure standard.'; return rep; }
    align(tree, o, rep, '');
    res.model.blocks = flatten(tree, []);
    renumber(res);
    rep.ok = true;
    rep.message = rep.kept + ' section(s) reprise(s) dans l’ordre de l’ancien rapport' + (rep.retirees.length ? ' ; ' + rep.retirees.length + ' section(s) du canevas absente(s) de l’ancien rapport retirée(s)' : '') + (rep.inconnues.length ? ' ; ' + rep.inconnues.length + ' titre(s) de l’ancien rapport que l’application ne sait pas produire ignoré(s)' : '') + '.';
    return rep;
  }

  /** Pièces de style de l'ancien .docx à substituer à celles du canevas (renvoie { chemin: Uint8Array }) — vide si l'ancien fichier n'a pas les styles requis. */
  function templateParts(buf, profile) {
    if (!profile || !profile.templateOk) return Promise.resolve({});
    return root.JSZip.loadAsync(buf).then(function (zip) {
      var names = ['word/styles.xml', 'word/numbering.xml', 'word/theme/theme1.xml', 'word/fontTable.xml', 'word/footer1.xml'], out = {};
      return Promise.all(names.map(function (n) { var f = zip.file(n); return f ? f.async('uint8array').then(function (u) { out[n] = u; }) : null; })).then(function () { return out; });
    });
  }


  /* ---------- informations générales d'un ancien fichier (Word ou PowerPoint) ---------- */
  function cleanNum(x) { return String(x || '').replace(/[\u00A0\u202F]/g, ' ').replace(/\s+/g, ' ').trim().replace(/[ ,.]+$/, ''); }
  function sectionText(lines, re, stopLvl) {
    var out = [], on = false, lv = 0;
    lines.forEach(function (l) {
      if (l.lvl && re.test(l.text)) { on = true; lv = l.lvl; return; }
      if (on && l.lvl && l.lvl <= (stopLvl || lv)) on = false;
      if (on && !l.lvl && l.text.length > 40) out.push(l.text);
    });
    return out;
  }
  /** Lit un .docx ou .pptx et en tire les informations générales (population, superficie, consultant, présentation de la zone…). */
  function extractInfo(buf) {
    var JS = root.JSZip; if (!JS) return Promise.reject(new Error('JSZip indisponible'));
    return JS.loadAsync(buf).then(function (zip) {
      var lines = [];
      if (zip.file('word/document.xml')) {
        return Promise.all([zip.file('word/document.xml').async('string'), zip.file('word/styles.xml') ? zip.file('word/styles.xml').async('string') : Promise.resolve('')]).then(function (a) {
          var SL = styleLevels(a[1]), ps = parse(a[0]).getElementsByTagNameNS(NW, 'body')[0].getElementsByTagNameNS(NW, 'p');
          for (var i = 0; i < ps.length; i++) {
            var ppr = kids(ps[i], 'pPr')[0], sid = attr(ppr && kids(ppr, 'pStyle')[0], 'val'), ol = ppr && kids(ppr, 'outlineLvl')[0], lvl = SL.levels[sid] || (ol ? Number(attr(ol, 'val')) + 1 : 0), tx = textOf(ps[i]);
            if (/^(TM\d|TOC|Tabledesillustrations)/i.test(sid) || !tx) continue;
            lines.push({ lvl: lvl > 0 && lvl <= 4 && tx.length < 160 ? lvl : 0, text: tx });
          }
          return lines;
        });
      }
      var names = []; zip.forEach(function (p) { var q = /^ppt\/slides\/slide(\d+)\.xml$/.exec(p); if (q) names.push([Number(q[1]), p]); });
      names.sort(function (x, z) { return x[0] - z[0]; });
      return Promise.all(names.map(function (n) { return zip.file(n[1]).async('string'); })).then(function (xs) {
        xs.forEach(function (x) { var d = parse(x), ps = d.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'p'); for (var i = 0; i < ps.length; i++) { var t = ''; var ts = ps[i].getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 't'); for (var j = 0; j < ts.length; j++) t += ts[j].textContent; t = t.replace(/\s+/g, ' ').trim(); if (t) lines.push({ lvl: 0, text: t }); } });
        return lines;
      });
    }).then(function (lines) {
      var all = lines.map(function (l) { return l.text; }).join('\n'), f = {}, m;
      if ((m = /population(?: totale| estimée| de la zone)?[^.\n\d]{0,40}?((?:\d[\d\s\u00A0\u202F]{4,})\d)\s*(?:habitants|hab)/i.exec(all))) f.population = cleanNum(m[1]);
      if ((m = /superficie[^.\n\d]{0,25}?(\d[\d\s\u00A0\u202F]*\d)\s*(?:km|\.\s|\.$|,|\n)/i.exec(all))) f.superficie = cleanNum(m[1]);
      if ((m = /(\d+)\s+formations?\s+sanitaires?\s+publiques?/i.exec(all))) f.nbFsPub = m[1];
      if ((m = /(\d+)\s+formations?\s+sanitaires?\s+priv[ée]es?/i.exec(all))) f.nbFsPriv = m[1];
      if ((m = /d[ée]partement\s+(?:de\s+l['’]|du\s+|de\s+la\s+|des\s+|de\s+|d['’])?([A-ZÉ][A-Za-zÀ-ÿ'’-]+(?:-[A-ZÉ][A-Za-zÀ-ÿ'’-]+)?)/.exec(all))) f.departement = m[1];
      if ((m = /\b(Ets\s+[A-ZÉ][^\n|]{3,45}?(?:Associ[ée]s|&[^\n|]{2,25}))/.exec(all))) f.consultant = m[1].replace(/&amp;/g, '&').trim();
      if ((m = /(Administration (?:de la |de l['’]|du )[^\n|]{5,70})/.exec(all))) f.commanditaire = m[1].trim();
      if ((m = /(Equipe de [Cc]onsultants|Équipe de [Cc]onsultants)/.exec(all))) f.presentateur = m[1];
      var pz = sectionText(lines, /^pr[ée]sentation de la zone sanitaire/i), ph = sectionText(lines, /^pr[ée]sentation de l['’]h[ôo]pital/i), cd = sectionText(lines, /^cadre d['’]étude/i, 2);
      if (pz.length) f.presZone = pz.join('\n');
      if (ph.length) f.presHopital = ph.join('\n');
      if (cd.length && !pz.length) f.cadreTexte = cd.join('\n');
      return { fields: f, trouves: Object.keys(f) };
    });
  }

  root.RapportImport = { extractInfo: extractInfo, readDocx: readDocx, applyStructure: applyStructure, templateParts: templateParts, sim: sim, norm: norm };
})(typeof window !== 'undefined' ? window : globalThis);
