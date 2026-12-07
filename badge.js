/* Badge de l'enquêteur (v80) : affiché à l'écran dans une fenêtre, téléchargeable en image PNG.
   Badge.open({nom, prenom, numero, activite, cible, debut, fin, cibles:[libellés]}) */
var Badge = (function () {
  var SIGNATAIRE = { nom: 'KABA M. M. Sandra M.', fonction: 'La Directrice' };
  var W = 648, H = 1032, BRAND = '#0f4c81', DEEP = '#0b3a63', GOLD = '#c8a24a';
  function frDate(s) { return s ? String(s).split('-').reverse().join('/') : ''; }
  function wrap(ctx, text, maxW) {
    var words = String(text).split(/\s+/), lines = [], cur = '';
    words.forEach(function (w) { var t = cur ? cur + ' ' + w : w; if (ctx.measureText(t).width > maxW && cur) { lines.push(cur); cur = w; } else cur = t; });
    if (cur) lines.push(cur); return lines;
  }
  function fit(ctx, text, weight, start, min, maxW) {
    var s = start; do { ctx.font = weight + ' ' + s + 'px system-ui,-apple-system,Segoe UI,Roboto,sans-serif'; s -= 2; } while (ctx.measureText(text).width > maxW && s >= min); return s + 2;
  }
  function rr(ctx, x, y, w, h, r) { ctx.beginPath(); ctx.moveTo(x + r, y); ctx.arcTo(x + w, y, x + w, y + h, r); ctx.arcTo(x + w, y + h, x, y + h, r); ctx.arcTo(x, y + h, x, y, r); ctx.arcTo(x, y, x + w, y, r); ctx.closePath(); }
  function loadImg(src) {
    return new Promise(function (res) { var i = new Image(); i.onload = function () { res(i); }; i.onerror = function () { res(null); }; i.src = src; });
  }
  function loadFont() {
    if (typeof FontFace === 'undefined') return Promise.resolve();
    var f = new FontFace('AttNarrow', 'url(att/narrow-bold.woff)', { weight: '700' });
    return f.load().then(function () { document.fonts.add(f); }).catch(function () {});
  }
  var FONT = 'system-ui,-apple-system,Segoe UI,Roboto,sans-serif';
  function calendar(x, cx0, cy0, sz) {   // icône de calendrier
    var l = cx0, t = cy0, w = sz, h = sz * 0.95;
    x.save(); x.shadowColor = 'rgba(0,0,0,.18)'; x.shadowBlur = 8; x.shadowOffsetY = 2;
    x.fillStyle = '#ffffff'; rr(x, l, t, w, h, 10); x.fill(); x.restore();
    x.strokeStyle = BRAND; x.lineWidth = 3; rr(x, l, t, w, h, 10); x.stroke();
    x.fillStyle = '#d9392f'; x.save(); rr(x, l, t, w, h * 0.3, 10); x.clip(); x.fillRect(l, t, w, h * 0.3); x.restore();
    x.fillStyle = '#ffffff'; rr(x, l + w * 0.24 - 4, t - 6, 8, 16, 4); x.fill(); rr(x, l + w * 0.76 - 4, t - 6, 8, 16, 4); x.fill();
    x.strokeStyle = '#8a1f18'; x.lineWidth = 2; x.beginPath(); x.moveTo(l + w * 0.24, t - 6); x.lineTo(l + w * 0.24, t + 8); x.moveTo(l + w * 0.76, t - 6); x.lineTo(l + w * 0.76, t + 8); x.stroke();
    x.fillStyle = BRAND;
    for (var r = 0; r < 3; r++) for (var c = 0; c < 4; c++) x.fillRect(l + w * (0.14 + c * 0.2), t + h * (0.42 + r * 0.19), w * 0.12, h * 0.1);
  }
  function draw(d, logo, tampon) {
    var c = document.createElement('canvas'); c.width = W; c.height = H; var x = c.getContext('2d'), cx = W / 2;
    x.textAlign = 'center'; x.textBaseline = 'alphabetic';
    x.fillStyle = '#ffffff'; x.fillRect(0, 0, W, H);
    // bandeau supérieur : bleu clair, logo et nom de l'établissement bien en évidence
    var g = x.createLinearGradient(0, 0, W, 220); g.addColorStop(0, '#3f93d8'); g.addColorStop(1, '#73bbf0');
    x.fillStyle = g; x.fillRect(0, 0, W, 214);
    x.fillStyle = GOLD; x.fillRect(0, 214, W, 8);
    x.fillStyle = '#ffffff'; rr(x, cx - 46, 18, 92, 18, 9); x.fill();            // trou d'attache
    x.save(); x.shadowColor = 'rgba(0,0,0,.2)'; x.shadowBlur = 14; x.shadowOffsetY = 4;
    x.fillStyle = '#ffffff'; rr(x, 22, 56, W - 44, 132, 20); x.fill(); x.restore();
    if (logo) { var lw = W - 44 - 36, lh = logo.height * lw / logo.width; if (lh > 108) { lh = 108; lw = logo.width * lh / logo.height; } x.drawImage(logo, cx - lw / 2, 56 + (132 - lh) / 2, lw, lh); }
    // nom et prénom, puis numéro
    var nom = String(d.nom || '').toUpperCase(), pre = String(d.prenom || '');
    x.fillStyle = DEEP; fit(x, nom, '800', 62, 28, W - 60); x.fillText(nom, cx, 292);
    x.fillStyle = '#1f2937'; fit(x, pre, '600', 46, 26, W - 60); x.fillText(pre, cx, 346);
    x.fillStyle = '#eaf3fb'; rr(x, cx - 105, 366, 210, 54, 27); x.fill();
    x.fillStyle = BRAND; x.font = '700 30px ' + FONT; x.fillText('N° ' + (d.numero || ''), cx, 404);
    // qualification en gras
    var qg = x.createLinearGradient(0, 440, W, 440); qg.addColorStop(0, DEEP); qg.addColorStop(1, BRAND);
    x.fillStyle = qg; rr(x, 30, 442, W - 60, 96, 18); x.fill();
    x.fillStyle = '#ffffff'; x.font = '800 66px ' + FONT; x.fillText('ENQUÊTEUR', cx, 512);
    // titre de l'activité
    x.fillStyle = '#1f2937'; x.font = '800 33px ' + FONT;
    var al = wrap(x, d.activite || '', W - 80).slice(0, 3), ty = 590 + (al.length < 3 ? 12 : 0);
    al.forEach(function (t, i) { x.fillText(t, cx, ty + i * 42); });
    var ey = ty + (al.length - 1) * 42;
    // période avec icône de calendrier
    var per = d.debut && d.fin ? 'Du ' + frDate(d.debut) + ' au ' + frDate(d.fin) : (d.debut ? 'À partir du ' + frDate(d.debut) : (d.fin ? "Jusqu'au " + frDate(d.fin) : ''));
    if (per) {
      var sz = 62, fs = fit(x, per, '700', 31, 20, W - 60 - sz - 18), tw = x.measureText(per).width, tot = sz + 18 + tw, x0 = cx - tot / 2, cy = ey + 40;
      calendar(x, x0, cy, sz); x.fillStyle = BRAND; x.textAlign = 'left'; x.fillText(per, x0 + sz + 18, cy + sz * 0.62); x.textAlign = 'center';
      ey = cy + sz;
    }
    // signature comme sur les attestations : « La Directrice », cachet + signature, puis le nom de la directrice
    var f = 1.6, tw2 = 148.3 * f, th = 97.75 * f, top = H - 50 - th, fz = 25;
    x.fillStyle = '#000000'; x.font = '700 ' + fz + 'px AttNarrow, "Arial Narrow", "Liberation Sans Narrow", Arial, sans-serif';
    x.fillText(SIGNATAIRE.fonction, cx, top - 6);
    if (tampon) x.drawImage(tampon, cx - tw2 / 2, top, tw2, th);
    x.fillText(SIGNATAIRE.nom, cx, top + th + 26);
    x.fillStyle = '#73bbf0'; x.fillRect(0, H - 14, W, 14);
    return c;
  }
  function fileName(d) { return 'Badge_' + String(d.nom || '').replace(/[^A-Za-z0-9]+/g, '_') + '_' + String(d.prenom || '').replace(/[^A-Za-z0-9]+/g, '_') + '.png'; }
  function open(d) {
    var ov = document.createElement('div');
    ov.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,.72);z-index:1000;display:flex;align-items:center;justify-content:center;padding:14px;overflow:auto';
    ov.innerHTML = '<div style="background:#fff;border-radius:16px;padding:14px;max-width:360px;width:100%;box-shadow:0 8px 30px rgba(0,0,0,.35);text-align:center"><div id="bdgBox" style="min-height:120px;color:#6b7280;padding:30px 0">Préparation du badge…</div>' +
      '<button id="bdgDl" style="width:100%;margin-top:12px;padding:12px;border:0;border-radius:10px;background:#0f4c81;color:#fff;font-weight:600;font-size:1rem;cursor:pointer" disabled>⬇️ Télécharger le badge (image)</button>' +
      '<button id="bdgX" style="width:100%;margin-top:8px;padding:11px;border-radius:10px;background:#fff;color:#0f4c81;border:1px solid #0f4c81;font-weight:600;font-size:1rem;cursor:pointer">Fermer</button></div>';
    document.body.appendChild(ov);
    var close = function () { ov.remove(); }; ov.querySelector('#bdgX').onclick = close; ov.addEventListener('click', function (e) { if (e.target === ov) close(); });
    Promise.all([loadImg('att/logo.png'), loadImg('att/tampon.png'), loadFont()]).then(function (im) {
      var c = draw(d, im[0], im[1]), box = ov.querySelector('#bdgBox'); c.style.cssText = 'width:100%;height:auto;border-radius:12px;box-shadow:0 1px 8px rgba(0,0,0,.25);display:block'; box.style.cssText = ''; box.innerHTML = ''; box.appendChild(c);
      var b = ov.querySelector('#bdgDl'); b.disabled = false;
      b.onclick = function () {
        c.toBlob(function (blob) {
          if (!blob) return; var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = fileName(d); document.body.appendChild(a); a.click();
          setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
        }, 'image/png');
      };
    });
  }
  return { open: open, draw: draw, fileName: fileName };
})();
