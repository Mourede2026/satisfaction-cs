/* Badge de l'enquêteur (v80) : affiché à l'écran dans une fenêtre, téléchargeable en image PNG.
   Badge.open({nom, prenom, numero, activite, cible, debut, fin, cibles:[libellés]}) */
var Badge = (function () {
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
  function loadLogo() {
    return new Promise(function (res) { var i = new Image(); i.onload = function () { res(i); }; i.onerror = function () { res(null); }; i.src = 'att/logo.png'; });
  }
  function draw(d, logo) {
    var c = document.createElement('canvas'); c.width = W; c.height = H; var x = c.getContext('2d'), cx = W / 2;
    x.textAlign = 'center'; x.textBaseline = 'alphabetic';
    // fond et carte
    x.fillStyle = '#ffffff'; x.fillRect(0, 0, W, H);
    // bandeau supérieur
    var g = x.createLinearGradient(0, 0, W, 300); g.addColorStop(0, DEEP); g.addColorStop(1, BRAND);
    x.fillStyle = g; x.fillRect(0, 0, W, 300);
    x.fillStyle = GOLD; x.fillRect(0, 300, W, 8);
    // trou d'attache
    x.fillStyle = '#ffffff'; rr(x, cx - 50, 26, 100, 22, 11); x.fill();
    // logo
    if (logo) { var lh = 120, lw = logo.width * lh / logo.height; if (lw > 300) { lw = 300; lh = logo.height * lw / logo.width; } x.fillStyle = '#fff'; rr(x, cx - lw / 2 - 14, 70, lw + 28, lh + 28, 18); x.fill(); x.drawImage(logo, cx - lw / 2, 84, lw, lh); }
    x.fillStyle = '#ffffff'; x.font = '700 38px system-ui,-apple-system,Segoe UI,Roboto,sans-serif'; x.fillText('ENQUÊTEUR', cx, 262);
    x.fillStyle = '#e8eef5'; x.font = '500 22px system-ui,sans-serif'; x.fillText('Enquêtes de satisfaction', cx, 290);
    // nom / prénom
    var y = 390, nom = String(d.nom || '').toUpperCase(), pre = String(d.prenom || '');
    x.fillStyle = DEEP; var s1 = fit(x, nom, '800', 60, 28, W - 70); x.fillText(nom, cx, y);
    x.fillStyle = '#1f2937'; var s2 = fit(x, pre, '600', 48, 26, W - 70); x.fillText(pre, cx, y + 58);
    // numéro
    x.fillStyle = '#eef3f8'; rr(x, cx - 130, y + 90, 260, 60, 30); x.fill();
    x.fillStyle = BRAND; x.font = '700 32px system-ui,sans-serif'; x.fillText('N° ' + (d.numero || ''), cx, y + 132);
    // activité
    var ay = y + 205;
    x.strokeStyle = '#dfe4ea'; x.lineWidth = 2; x.beginPath(); x.moveTo(60, ay - 30); x.lineTo(W - 60, ay - 30); x.stroke();
    x.fillStyle = '#6b7280'; x.font = '600 20px system-ui,sans-serif'; x.fillText('ACTIVITÉ', cx, ay);
    x.fillStyle = '#1f2937'; x.font = '700 30px system-ui,sans-serif';
    var al = wrap(x, d.activite || '', W - 90).slice(0, 3); al.forEach(function (t, i) { x.fillText(t, cx, ay + 42 + i * 38); });
    var ny = ay + 42 + al.length * 38;
    if (d.cible) { x.fillStyle = '#4b5563'; x.font = '500 24px system-ui,sans-serif'; wrap(x, d.cible, W - 90).slice(0, 2).forEach(function (t, i) { x.fillText(t, cx, ny + 4 + i * 30); ny += 0; }); ny += 34; }
    var per = (d.debut ? 'du ' + frDate(d.debut) : '') + (d.fin ? ' au ' + frDate(d.fin) : '');
    if (per) { x.fillStyle = '#6b7280'; x.font = '500 22px system-ui,sans-serif'; x.fillText(per, cx, ny + 22); ny += 34; }
    // cibles autorisées
    if (d.cibles && d.cibles.length) {
      x.fillStyle = '#6b7280'; x.font = '600 18px system-ui,sans-serif'; x.fillText('CIBLES DE L\'ENQUÊTE', cx, ny + 36);
      x.fillStyle = '#1f2937'; x.font = '500 21px system-ui,sans-serif';
      var cl = wrap(x, d.cibles.join('  ·  '), W - 90).slice(0, 3); cl.forEach(function (t, i) { x.fillText(t, cx, ny + 66 + i * 28); });
    }
    // bandeau autorisation
    x.fillStyle = '#1a7f4b'; x.fillRect(0, H - 120, W, 120);
    x.fillStyle = '#ffffff'; x.font = '800 34px system-ui,sans-serif'; x.fillText('✔ AUTORISÉ À PARTICIPER', cx, H - 66);
    x.font = '500 20px system-ui,sans-serif'; x.fillText('à cette activité · validé par l\'administrateur', cx, H - 32);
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
    loadLogo().then(function (logo) {
      var c = draw(d, logo), box = ov.querySelector('#bdgBox'); c.style.cssText = 'width:100%;height:auto;border-radius:12px;box-shadow:0 1px 8px rgba(0,0,0,.25);display:block'; box.style.cssText = ''; box.innerHTML = ''; box.appendChild(c);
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
