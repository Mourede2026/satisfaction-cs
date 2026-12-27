/* verbatims.js (v56) — analyse thématique des réponses libres, comme dans les canevas des rapports HZ (Kandi, Malanville, Pobè, Djidja) :
 * tableau « Motif d'insatisfaction | Effectif | Verbatim représentatif | Services concernés ».
 * Ajouter un thème = ajouter une ligne dans NEG (ce qui n'a pas plu / frustre) ou SUG (propositions) : [motif, domaine, expression régulière]. */
(function (root) {
  'use strict';
  var NEG = [
    ['Cris et propos blessants des sages-femmes', 'accueil', /sages?[ -]?femmes?.*(cri|parl|stress|insult|irrespect)|(cri|stress).*sages?[ -]?femmes?/i],
    ['Paroles blessantes et manque de respect', 'accueil', /insult|impoli|mal parl|irrespect|manque de respect|injur|méprisant|mepris|crient|cris\b|hurl|agress/i],
    ['Négligence et indifférence du personnel', 'accueil', /néglig|neglig|indiff|ignor|abandonn|laiss[ée]s? (sans|sur)/i],
    ['Mauvais accueil', 'accueil', /mauvais accueil|accueil (est )?(pas bon|mauvais|à revoir|insuffisant)/i],
    ['Usage du téléphone portable pendant le service', 'accueil', /téléphone|telephone|portable/i],
    ['Traitement de faveur accordé à certains patients', 'accueil', /faveur|affinit|privil|favoris|pistonn|connaissance/i],
    ['File d’attente trop longue', 'rapidit|intensit', /files? d.attente|fil d.attente|\brang\b|queue|longue file/i],
    ['Attente excessive et lenteur', 'rapidit|intensit', /attent|lenteur|\blent|longtemps|\d ?h\b|heures|tarde|retard/i],
    ['Insuffisance de personnel', 'prise en charge', /manque (de |d.)?(personnel|effectif|agent)|insuffisance (de |en )?personnel|personnel insuffisant|pas assez (de )?(personnel|médecin|agent)|sous[- ]effectif/i],
    ['Absence ou retard des médecins et spécialistes', 'prise en charge', /absen|spécialiste|specialiste|gynéco|pédiatre|cardiolog|ophtalmo|médecin.*(retard|pas là|seul)/i],
    ['Retard des résultats d’analyses', 'prise en charge', /résultat|resultat|laboratoire.*(lent|retard)|labo.*(lent|retard)/i],
    ['Patient retenu malgré la guérison ou l’indigence', 'prise en charge', /retenu|retient|refuse de (me )?libér|libérer|sans moyens/i],
    ['Manque d’information et de communication', 'information', /inform|explique|communiqu|ne (nous )?dit|renseign|non scolaris/i],
    ['Manque d’intimité et de confidentialité', 'intimit', /intimit|confidentiel|paravent|rideau|devant (tout|la foule|les autres)|exhib/i],
    ['Médicaments et produits indisponibles', 'produits', /indisponib|rupture|pas de médicament|manque de médicament|produits? (manque|non disponible)/i],
    ['Ordonnances répétées et produits non utilisés', 'produits', /ordonnance|prescri.*(même|plusieurs|encore)|répét/i],
    ['Coût élevé des médicaments et des actes', 'co[uû]t', /cher|co[uû]t|prix|tarif|élev|eleve|excessif|inventent/i],
    ['Écart entre le montant payé et le reçu / problème de monnaie', 'co[uû]t', /monnaie|re[çc]u de |(pas|sans|aucun) (de )?re[çc]u|quittance|facture|écart|ecart/i],
    ['Manque d’eau et toilettes insuffisantes ou sales', 'environn', /\beau\b|toilette|\bwc\b|latrine|douche|sanitaire/i],
    ['Insuffisance de lits, matelas et places', 'environn', /\blits?\b|matelas|\bplaces?\b|couch/i],
    ['Absence de sièges ou de bancs d’attente', 'environn', /si[èe]ges?|bancs?|chaises?|s.asseoir|hangar|abri/i],
    ['Chaleur, ventilateurs en panne et moustiques', 'environn', /chaleur\b|\bchaud|ventilat|brasseur|climati|moustiq|éclairage|courant/i],
    ['Manque de propreté et d’hygiène', 'environn', /propre|saleté|salet|sale\b|hygi|ordure|poubelle|odeur/i],
    ['Gardiennage payant et sécurité perturbant le repos', 'environn', /gardien|engin|moto|parking|sécurité|securite/i],
    ['Surcharge de travail et stress', 'personnel', /charge de travail|surcharg|trop de travail|stress|pression|fatigu|épuis/i],
    ['Insuffisance des salaires, primes et retards de paiement', 'personnel', /salaire|prime|rémun|remun|paie|indemn|retard de paiement/i],
    ['Manque de reconnaissance et d’encouragement', 'personnel', /reconnaiss|encourag|valoris|motivation|considér/i],
    ['Menaces, sanctions et communication jugée violente', 'personnel', /menace|sanction|renvoi|violen|autoritaire|humili|brim/i],
    ['Insécurité et agressivité des gardes-malades', 'personnel', /garde[s]?[- ]malade|accompagnant.*(agress|insult)|insécurit|insecurit/i],
    ['Précarité et inégalités entre catégories d’agents', 'personnel', /contractuel|précarit|precarit|inégal|inegal|disparit|statut|discrimin|injust/i],
    ['Manque de matériel et d’équipements', 'personnel', /matériel|materiel|équipement|equipement|appareil|plateau technique|panne|consommable/i],
    ['Décisions prises sans associer le personnel', 'personnel', /associ[ée]|(nous|pas|jamais)( \S+)? consult[ée]|d[ée]cisions?\b|pas [ée]cout/i],
    ['Repos, congés et gardes non respectés', 'personnel', /repos|cong[ée]|astreinte|\bgardes?\b(?![- ]?malades?)|planning/i]
  ];
  var SUG = [
    ['Recruter du personnel qualifié', 'prise en charge', /recrut|embauch|renforc.*(personnel|effectif)|plus de (personnel|médecin|agent)|personnel (suffisant|qualifié)/i],
    ['Améliorer l’accueil et le comportement des agents', 'accueil', /accueil|comportement|respect|poli|sages?[ -]?femmes?|sourire|écoute/i],
    ['Réduire les files d’attente et augmenter caisses et points de pharmacie', 'rapidit|intensit', /attente|rapid|vite|caisse|pharmacie|\bfil\b|files?\b|lenteur/i],
    ['Réduire les coûts et aider les patients démunis', 'co[uû]t', /réduire|baisser|diminu|gratuit|prix|co[uû]t|cher|démuni|indigent|assur/i],
    ['Assurer la disponibilité des médicaments', 'produits', /(m[ée]dicament|produit).*(disponib|manqu|rupture|stock|toujours)|approvision|rupture/i],
    ['Améliorer l’eau, l’hygiène et l’entretien des toilettes', 'environn', /\beau\b|toilette|\bwc\b|propre|hygi|entretien|nettoy/i],
    ['Augmenter les lits, la literie et les places d’attente', 'environn', /\blits?\b|matelas|literie|siège|banc|chaise|hangar|dortoir|salle|construi|bâtiment|batiment|aménag|moustiq|ventilat|clim/i],
    ['Doter l’hôpital en équipements et matériel', 'efficac', /équipement|equipement|matériel|materiel|appareil|plateau technique|scanner|échograph|ambulance/i],
    ['Informer et orienter les usagers', 'information', /orient|inform|panneau|communic|affich|boîte|boite|suggestion|plainte/i],
    ['Augmenter les salaires, primes et motivations', 'personnel', /salaire|prime|rémun|remun|indemn|motiv|encourag|reconnaiss|valoris|avantage/i],
    ['Renforcer la formation et l’encadrement', 'personnel', /formation|recyclage|encadr|supervis|renforcement de capacit/i],
    ['Respecter les repos, gardes et conditions de travail', 'personnel', /repos|astreinte|cong[ée]|condition de travail|cantine|logement/i]
  ];
  var SERV = [['Consultation', /consultation/i], ['Pharmacie', /pharmacie|pharmacien/i], ['Caisse', /caisse|caissi/i], ['Laboratoire', /\blabo|laboratoire|analyse/i], ['Imagerie médicale', /imagerie|radio|échograph|echograph|scanner/i], ['Maternité', /mat[ée]rnit|sages?[ -]?femmes?|accouch|gynéco|gyneco/i], ['Urgences', /urgence/i], ['Pédiatrie / néonatologie', /pédiatr|pediatr|néonat|neonat|enfant|bébé|crèche/i], ['Hospitalisation', /hospitalis|salle|\blits?\b|matelas|garde-?malade/i], ['Chirurgie / bloc', /chirurg|bloc|opér/i]];
  function keep(v) { v = String(v || '').replace(/\s+/g, ' ').trim(); return v.length > 3 && !/^(rien|ras|néant|neant|non|aucun|aucune|r\.?a\.?s\.?|je ne sais pas)\.?$/i.test(v); }
  function norm(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase(); }
  function best(list) { // verbatim représentatif : ni trop court, ni trop long
    var ok = list.filter(function (t) { return t.length >= 20 && t.length <= 170; }), a = (ok.length ? ok : list).slice().sort(function (x, z) { return Math.abs(x.length - 80) - Math.abs(z.length - 80); });
    return a[0];
  }
  /** Classe une liste de réponses libres : renvoie [{ motif, domaine, n, pct, verbatim, services }] triés par effectif. */
  function analyse(texts, kind, o) {
    o = o || {}; var book = kind === 'sug' ? SUG : NEG, list = (texts || []).filter(keep).map(function (t) { return String(t).replace(/\s+/g, ' ').trim(); }), by = {}, other = [];
    list.forEach(function (t) {
      var hit = false;
      book.forEach(function (th) { if (texts.horsPersonnel && PROPRE_PERSONNEL.test(th[0])) return; if (th[2].test(t) || th[2].test(norm(t))) { (by[th[0]] = by[th[0]] || { motif: th[0], domaine: th[1], items: [] }).items.push(t); hit = true; } });
      if (!hit) other.push(t);
    });
    var out = Object.keys(by).map(function (k) { var x = by[k]; return { motif: x.motif, domaine: x.domaine, n: x.items.length, pct: list.length ? Math.round(x.items.length / list.length * 1000) / 10 : null, verbatim: best(x.items), services: services(x.items), items: x.items }; });
    if (other.length) out.push({ motif: kind === 'sug' ? 'Autres propositions' : 'Autres remarques', domaine: '', n: other.length, pct: list.length ? Math.round(other.length / list.length * 1000) / 10 : null, verbatim: best(other), services: services(other), items: other });
    var reste = function (x) { return /^Autres /.test(x.motif) ? 1 : 0; };
    out.sort(function (a, z) { return reste(a) - reste(z) || z.n - a.n; });
    var pris = {};
    out.forEach(function (x) { var src = by[x.motif] ? by[x.motif].items : other, libre = src.filter(function (t) { return !pris[t]; }); if (libre.length) x.verbatim = best(libre); pris[x.verbatim] = 1; });
    var res = out.slice(0, o.max || 15); res.total = list.length;
    return res;
  }
  function services(items) {
    var c = {}; items.forEach(function (t) { SERV.forEach(function (s) { if (s[1].test(t)) c[s[0]] = (c[s[0]] || 0) + 1; }); });
    return Object.keys(c).sort(function (a, z) { return c[z] - c[a]; }).slice(0, 4).join(', ') || '—';
  }
  /* ---------- plusieurs verbatims, regroupés par domaine d'insatisfaction (hôpitaux) ---------- */
  var DOMAINES = { 'accueil': 'Accueil et comportement du personnel', 'rapidit|intensit': 'Attente et rapidité des services', 'prise en charge': 'Prise en charge et effectif', 'information': 'Information et communication', 'intimit': 'Intimité et confidentialité', 'produits': 'Disponibilité des médicaments et produits', 'co[uû]t': 'Coût des soins et paiements', 'environn': 'Environnement de séjour et hygiène', 'efficac': 'Équipements et efficacité des services', 'personnel': 'Conditions de travail et motivation du personnel' };
  /** Choisit jusqu'à `max` verbatims différents, en alternant les motifs ; `pris` évite de répéter une réponse d'un tableau à l'autre. */
  function choisir(listes, max, pris) {
    var out = [], vus = {};
    var files = listes.map(function (l) { return l.slice().sort(function (x, z) { var bx = x.length >= 20 && x.length <= 170 ? 0 : 1, bz = z.length >= 20 && z.length <= 170 ? 0 : 1; return bx - bz || Math.abs(x.length - 80) - Math.abs(z.length - 80); }); });
    [true, false].forEach(function (neufs) {
      var avance = true;
      while (out.length < max && avance) {
        avance = false;
        files.forEach(function (f) {
          if (out.length >= max) return;
          for (var i = 0; i < f.length; i++) { var k = norm(f[i]).replace(/[^a-z0-9]+/g, ''); if (vus[k] || (neufs && pris[k])) continue; vus[k] = 1; pris[k] = 1; out.push(f[i]); avance = true; break; }
        });
        if (neufs && out.length) break;
      }
      if (neufs) { var suite = true; while (out.length < max && suite) { suite = false; files.forEach(function (f) { if (out.length >= max) return; for (var i = 0; i < f.length; i++) { var k = norm(f[i]).replace(/[^a-z0-9]+/g, ''); if (vus[k] || pris[k]) continue; vus[k] = 1; pris[k] = 1; out.push(f[i]); suite = true; break; } }); } }
    });
    return out;
  }
  function enumerer(l) { return l.length ? l.map(function (t, i) { return (i + 1) + '. « ' + (t.length > 170 ? t.slice(0, 167).replace(/\s+\S*$/, '') + '…' : t) + ' »'; }).join('\n') : '—'; }
  /** [{ domaine, n, motifs: [{motif, n}], verbatims: [...] }] triés par nombre de réponses ; les réponses non classées en dernier. */
  function parDomaine(texts, kind, max) {
    var th = analyse(texts, kind, { max: 99 }), by = {}, ordre = [], pris = {};
    th.forEach(function (x) {
      var d = DOMAINES[x.domaine] || (kind === 'sug' ? 'Autres propositions' : 'Autres remarques');
      if (!by[d]) { by[d] = { domaine: d, motifs: [], listes: [], vus: {}, n: 0, reste: !x.domaine }; ordre.push(by[d]); }
      var g = by[d]; if (x.domaine) g.motifs.push({ motif: x.motif, n: x.n }); g.listes.push(x.items);
      x.items.forEach(function (t) { if (!g.vus[t]) { g.vus[t] = 1; g.n++; } });
    });
    ordre.sort(function (a, z) { return (a.reste ? 1 : 0) - (z.reste ? 1 : 0) || z.n - a.n; });
    ordre.forEach(function (g) { g.verbatims = choisir(g.listes, max || 4, pris); delete g.listes; delete g.vus; });
    return ordre;
  }
  function motifsTexte(g) { return g.motifs.length ? g.motifs.map(function (m) { return '• ' + m.motif + ' (' + m.n + ')'; }).join('\n') : 'Divers'; }
  /** Lignes [motif, effectif, verbatims énumérés, services]. */
  function rowsM(th) { var pris = {}; return th.map(function (x) { return [x.motif, String(x.n), enumerer(choisir([x.items || []], 3, pris)), x.services]; }); }
  /** Lignes de tableau [motif, effectif, verbatim, services]. */
  function rows(th) { return th.map(function (x) { return [x.motif, String(x.n), x.verbatim ? '« ' + x.verbatim + ' »' : '—', x.services]; }); }
  function inDomain(th, domName) { var d = norm(domName); return th.filter(function (x) { return x.domaine && new RegExp(norm(x.domaine)).test(d); }); }
  /** Répartit les réponses libres d'une cible (colonne -> textes) en « ce qui a frustré » (neg) et « propositions » (sug), selon la question posée.
   *  « Avez-vous autre chose à dire ? » mélange les deux : chaque réponse est classée d'après son contenu. */
  var COL_SUG = /^(I5|Q23|Si_oui_lesquelles)$|recommand|am_lior|suggest/i,
      COL_NEG = /^(I4|Q24|Si_non_pourquoi(_001)?|Quelles_sont_les_pri_cice_de_vos_devoirs_)$|pas_aim|plainte|frustr/i,
      COL_MIXTE = /^Avez_vous_autre_chose_dire$/,
      EST_PROPOSITION = /\bil (faut|faudrait)|\bfaut\b|devrai|souhait|propos|sugg[eè]r|\b(am[ée]lior|augment|recrut|revoir|constru|ajout|doter|dotez|cr[ée]er|mettre|mettez|r[ée]duire|renforc|sensibilis|former|installer|[ée]quiper|motiver|encourager|entretenir|nettoy|baisser|diminuer)|qu.(ils|elles|on) |[ée]vite(nt|r)\b|veuill/i;
  var PROPRE_PERSONNEL = /^(Surcharge de travail|Insuffisance des salaires|Manque de reconnaissance|Précarité|Décisions prises|Repos, congés)/;
  function split(texts) {
    var out = { neg: [], sug: [] };
    out.neg.horsPersonnel = !(texts && (texts.Q24 || texts.Q23));
    Object.keys(texts || {}).forEach(function (col) {
      var arr = (texts[col] || []).filter(keep);
      if (col === 'Avez_vous_des_suggestions_part') return; /* question oui / non : le détail est dans Si_oui_lesquelles */
      if (COL_SUG.test(col)) out.sug = out.sug.concat(arr);
      else if (COL_NEG.test(col)) out.neg = out.neg.concat(arr);
      else if (COL_MIXTE.test(col)) arr.forEach(function (t) {
        if (EST_PROPOSITION.test(t)) out.sug.push(t);
        else if (NEG.some(function (th) { return th[2].test(t) || th[2].test(norm(t)); })) out.neg.push(t);
      });
    });
    return out;
  }
  root.RapportVerb = { parDomaine: parDomaine, motifsTexte: motifsTexte, enumerer: enumerer, rowsM: rowsM, split: split, analyse: analyse, rows: rows, inDomain: inDomain, keep: keep, HEAD: ['Motif d’insatisfaction', 'Effectif', 'Verbatim représentatif', 'Services concernés'] };
})(typeof window !== 'undefined' ? window : globalThis);
