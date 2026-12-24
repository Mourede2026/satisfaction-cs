// URL du déploiement Apps Script (nouveau déploiement) : https://script.google.com/macros/s/AKfycbxY-sGm3CvMKZd8tt5vMWdVJ8TUROwU9Wctk0swuHOZUccfKz3wgt_c9o0Gpk2YzY3o/exec
// Elle doit être identique à API_URL_DEFAULT dans config.js.
/**
 * ENQUÊTES DE SATISFACTION - ZONES SANITAIRES DU BÉNIN — Backend Apps Script (API JSON)
 * Version complète et corrigée : accès enquêteurs par QR (code changeable), comptes par niveau,
 * filtrage serveur des données, anti-doublons, limite d'essais de connexion.
 * Sécurité : AUCUN mot de passe n'est écrit dans ce code ni dans la feuille.
 */
var SHEET_USAGERS = "👩‍👦 USAGERS", SHEET_PERSONNELS = "👩‍⚕️ PERSONNELS", SHEET_COGECS = "👨‍👩‍👧‍👦 COGECS";
var T_USAGERS = "👩‍👦 T_USAGERS", T_PERSONNELS = "👩‍⚕️ T_PERSONNELS", T_COGECS = "👨‍👩‍👧‍👦 T_COGECS";
var KEY_COLUMN = "Commune";
var ACCOUNTS_SHEET_NAME = 'Comptes', SESSIONS_SHEET_NAME = 'Sessions', QRTOKENS_SHEET_NAME = 'QRTokens', ENVOIS_SHEET_NAME = 'Envois';
// v86 : pas de déconnexion automatique tant que l'utilisateur utilise l'application ; la session prend fin à la déconnexion
// (action « logout »), à la désactivation/suppression du compte, au changement de son mot de passe, ou après
// SESSION_IDLE_PURGE_MS (7 jours) sans ouvrir l'application.
var SESSION_IDLE_PURGE_MS = 7 * 24 * 60 * 60 * 1000;
var SESSION_TOUCH_MS = 6 * 60 * 60 * 1000;   // « Dernière activité » réécrite au plus toutes les 6 h par session
var QR_ROLES = ['enqueteur', 'personnel', 'enqueteur_hopital', 'personnel_hopital'];
var QR_GUARD = {
  submitUsagers: ['enqueteur'], submitCogecs: ['enqueteur'], // submitPersonnels : libre d'accès (pas de code)
  submitUsagersHopital: ['enqueteur_hopital'], // submitPersonnelHopital : libre d'accès (pas de code)
  submitCommunauteHopital: ['enqueteur_hopital']
};

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(e) { return json_({ ok: true, message: "API Satisfaction Zones Sanitaires en ligne. Utilisez POST." }); }

function doPost(e) {
  var out;
  try {
    var body = JSON.parse(e.postData.contents), action = body.action, d = body.data || {};
    var need = QR_GUARD[action], cid = d._cid, isSubmit = /^submit/.test(action);
    if (need && !qrTokenValid_(body.qr, need)) return json_({ ok: false, error: 'QR_INVALID' });
    if (isSubmit) {
      // Colonnes d'activité : posées uniquement par le serveur à partir du code scanné (jamais par le client)
      delete d[ACT_COL]; delete d[ACT_ID_COL]; delete d[ENQ_ID_COL]; delete d[ENQ_NUM_COL]; delete d[SEC_COL]; delete d._maxChk;
      var enqId = d._enq; delete d._enq;
      var act = need ? activityByCode_(body.qr) : null;
      // v84 : formulaires du PERSONNEL (libres d'accès) remplis par l'enquêteur lui-même : rattachés à son activité et à son compte pour son total et son montant.
      // Jamais bloquant : si l'enquêteur n'est pas reconnu / admis, si le questionnaire est rempli par le personnel lui-même ou si le téléphone n'est pas autorisé, la réponse est simplement enregistrée sans rattachement.
      if (!need && /^submitPersonnel/.test(action) && enqId && body.qr) {
        var actP = activityByCode_(body.qr), renseigne = String(d['Formulaire_renseign_par'] || '');
        if (actP && !/lui[\s-]*m[eê]me/i.test(renseigne) && renseigne !== '2' && actP.level === (action === 'submitPersonnelHopital' ? 'hopital' : 'zone') && !(actP.debut && day_(new Date()) < actP.debut)) {
          var enP = enqById_(actP.id, enqId);
          if (enP && enP.admis && (!d._dev || devCheck_(actP.id, enP.id, d._dev) === 'OK')) {
            d[ACT_COL] = actP.name; d[ACT_ID_COL] = actP.id;
            d[ENQ_ID_COL] = enP.id; d[ENQ_NUM_COL] = enP.numero; d["Identification de l'enquêteur"] = enP.prenom; d['Enqueteur'] = enP.prenom;
            d._maxChk = { actId: actP.id, form: 'personnel' };
            if (actP.level === 'hopital') { var scP = sectionOfEnq_(actP.id, enP.id, 'personnel'); if (scP) d[SEC_COL] = scP; }   // v103 : section fixée par l'administrateur
          }
        }
      }
      if (act) {
        // Avant le début officiel de l'activité : aucune réponse n'est prise en compte
        if (act.debut && day_(new Date()) < act.debut) return json_({ ok: false, error: 'ACT_PAS_COMMENCEE', debut: act.debut });
        var fk = FORM_KEY_[action];
        if (act.forms.length && fk && act.forms.indexOf(fk) === -1) return json_({ ok: false, error: 'FORM_NOT_ALLOWED' });
        d[ACT_COL] = act.name; d[ACT_ID_COL] = act.id;
        if (fk) d._maxChk = { actId: act.id, form: fk };   // v110 : maximum total par cible
        else if (/Personnel/.test(action) && enqId) d._maxChk = { actId: act.id, form: 'personnel' };
        // Enquêteur inscrit : identité posée par le serveur (prénom + numéro), jamais par le client
        var en = enqId ? enqById_(act.id, enqId) : null;
        // v71 : formulaires d'enquête (hors personnel) réservés aux enquêteurs inscrits ET admis par l'administrateur
        if (!/Personnel/.test(action)) {
          if (!en) return json_({ ok: false, error: 'ENQ_NON_INSCRIT' });
          if (!en.admis) return json_({ ok: false, error: 'ENQ_NON_ADMIS' });
        }
        if (en && d._dev) { var dst = devCheck_(act.id, en.id, d._dev); if (dst !== 'OK') return json_({ ok: false, error: 'APPAREIL_' + dst }); }
        // v73 : en zone sanitaire, un centre ne peut être collecté que par UN seul enquêteur (à l'hôpital, tous les enquêteurs collectent le même hôpital)
        if (en && act.level !== 'hopital' && /^submit(Usagers|Cogecs)$/.test(action)) {
          var cl_ = String(d['Structure'] || '').trim();
          if (cl_ && centresAutres_(act.id, en.id)[strip_(cl_)]) return json_({ ok: false, error: 'CENTRE_PRIS' });
        }
        if (en) { d[ENQ_ID_COL] = en.id; d[ENQ_NUM_COL] = en.numero; d["Identification de l'enquêteur"] = en.prenom; d['Enqueteur'] = en.prenom; if (act.level === 'hopital') { if (fk === 'usagers' || fk === 'communaute') d._secChk = fk; else { var sc_ = sectionOfEnq_(act.id, en.id, fk); if (sc_) d[SEC_COL] = sc_; } } }   // v103 : section fixée par l'administrateur (jamais choisie par l'enquêteur)
      }
    }
    // L'enregistrement audio a été retiré : un ancien formulaire encore en cache peut envoyer un audio, qui est ignoré (jamais stocké).
    delete d._audio_b64; delete d._audio_mime; delete d._audio_dur;
    if (isSubmit && dejaRecu_(cid)) return json_({ ok: true, duplicate: true });
    if (action === "submitUsagers") out = appendRecord_(SHEET_USAGERS, d);
    else if (action === "submitPersonnels") out = appendRecord_(SHEET_PERSONNELS, d);
    else if (action === "submitCogecs") out = appendRecord_(SHEET_COGECS, d);
    else if (action === "submitUsagersHopital") out = appendRecord_(SHEET_USAGERS_H, d, 'dept');
    else if (action === "submitPersonnelHopital") out = appendRecord_(SHEET_PERSONNELS_H, d, 'dept');
    else if (action === "submitCommunauteHopital") out = appendRecord_(SHEET_COMMUNAUTE_H, d, 'dept');
    else if (action === "logout") out = handleLogout(d.token);
    else if (action === "checkQr") out = { ok: true, valid: qrTokenValid_(d.token, d.level === 'hopital' ? ['enqueteur_hopital'] : d.level === 'zone' ? ['enqueteur'] : QR_ROLES) };
    else if (action === "registerEnqueteur") out = handleRegisterEnqueteur(d);
    else if (action === "enqNumeros") out = handleEnqNumeros(d);
    else if (action === "centresPris") out = handleCentresPris(d);
    else if (action === "enqStatus") out = handleEnqStatus(d);
    else if (action === "enqLinkList") out = handleEnqLinkList(d);
    else if (action === "enqLink") out = handleEnqLink(d);
    else if (action === "setEnqAdmis") out = handleSetEnqAdmis(d.token, d.ids, d.admis);
    else if (action === "pendingAlerts") out = handlePendingAlerts(d.token);
    else if (action === "myCounts") out = handleMyCounts(d);
    else if (action === "adminVoirAct") out = handleAdminVoirAct(d.token, d.actId);
    else if (action === "setMomo") out = handleSetMomo(d);
    else if (action === "comptaGet") out = handleComptaGet(d.token, d.actId);
    else if (action === "comptaPay") out = handleComptaPay(d.token, d.actId, d.enqId, d.paid, d.montant, d.date, d.manuel);
    else if (action === "comptaPayCentres") out = handleComptaPayCentres(d.token, d.actId, d.items, d.paid);
    else if (action === "payStats") out = handlePayStats(d.token);
    else if (action === "submitFacture") out = handleSubmitFacture(d);
    else if (action === "supFactureActs") out = handleSupFactureActs(d.token);
    else if (action === "submitFactureSup") out = handleSubmitFactureSup(d.token, d.actId, d.nom, d.prenom, d.files);
    else if (action === "matchFactureCode") out = handleMatchFactureCode(d.text);
    else if (action === "getAttestation") out = handleGetAttestation(d);
    else if (action === "suiviList") out = handleSuiviList(d.token);
    else if (action === "suiviGet") out = handleSuiviGet(d.token, d.actId);
    else if (action === "suiviSatisfaction") out = handleSuiviSatisfaction(d.token, d.actId);
    else if (action === "suiviDevices") out = handleSuiviDevices(d.token, d.actId);
    else if (action === "suiviDeviceDecision") out = handleSuiviDeviceDecision(d.token, d.actId, d.enqId, d.dev, d.decision);
    else if (action === "suiviSections") out = handleSuiviSections(d.token, d.actId);
    else if (action === "suiviSectionsSave") out = handleSuiviSectionsSave(d.token, d.actId, d.sections, d.assign);
    else if (action === "suiviConfig") out = handleSuiviConfig(d.token, d.actId);
    else if (action === "suiviSave") out = handleSuiviSave(d.token, d.actId, d.cfg);
    else if (action === "suiviEffGet") out = handleSuiviEffGet(d.token, d.actId);
    else if (action === "suiviEffSave") out = handleSuiviEffSave(d.token, d.actId, d.effectifs);
    else if (action === "listEnqueteurs") out = handleListEnqueteurs(d.token);
    else if (action === "getFacture") out = handleGetFacture(d.token, d.id);
    else if (action === "setAttestationValide") out = handleSetAttestationValide(d.token, d.ids, d.valide);
    else if (action === "updateEnqueteur") out = handleUpdateEnqueteur(d.token, d.id, d.nom, d.prenom);
    else if (action === "deleteEnqueteur") out = handleDeleteEnqueteur(d.token, d.id);
    else if (action === "deleteFacture") out = handleDeleteFacture(d.token, d.id);
    else if (action === "saveAttestParams") out = handleSaveAttestParams(d.token, d.params);
    else if (action === "setAttestFonction") out = handleSetAttestFonction(d.token, d.ids, d.fonction);
    else if (action === "saveAttestParamsF") out = handleSaveAttestParamsF(d.token, d.params);
    else if (action === "listAccessCodes") out = handleListAccessCodes(d.token);
    else if (action === "saveAccessCode") out = handleSaveAccessCode(d.token, d.level, d.name, d.code);
    else if (action === "setAccessCodeActive") out = handleSetAccessCodeActive(d.token, d.level, d.name, d.active);
    else if (action === "deleteAccessCode") out = handleDeleteAccessCode(d.token, d.level, d.name);
    else if (action === "listActivities") out = handleListActivities(d.token);
    else if (action === "accueilGet") out = handleAccueilGet();
    else if (action === "accueilMedia") out = handleAccueilMedia(d.id);
    else if (action === "accueilSave") out = handleAccueilSave(d.token, d.config);
    else if (action === "accueilUpload") out = handleAccueilUpload(d.token, d);
    else if (action === "accueilDelete") out = handleAccueilDelete(d.token, d.id);
    else if (action === "saveActivity") out = handleSaveActivity(d.token, d.activity);
    else if (action === "setActivityActive") out = handleSetActivityActive(d.token, d.id, d.active);
    else if (action === "deleteActivity") out = handleDeleteActivity(d.token, d.id);
    else if (action === "getDashboardData") out = getDashboardData(d.token, d.filter);
    else if (action === "getGeoPoints") out = getGeoPoints_(d.token);
    else if (action === "reportOptions") out = repOptions_(d.token);
    else if (action === "reportData") out = repData_(d.token, d.params);
    else if (action === "reportList") out = repList_(d.token);
    else if (action === "reportSave") out = repSave_(d.token, d.report);
    else if (action === "reportDelete") out = repDelete_(d.token, d.id);
    else if (action === "exportInfo") out = handleExportInfo(d.token);
    else if (action === "exportData") out = handleExportData(d.token, d.actId, d.cible);
    else if (action === "listPeriods") out = handleListPeriods(d.token);
    else if (action === "savePeriod") out = handleSavePeriod(d.token, d.period);
    else if (action === "deletePeriod") out = handleDeletePeriod(d.token, d.id);
    else if (action === "accountLogin") out = handleAccountLogin(d.username, body.password);
    else if (action === "accountQrLogin") out = handleAccountQrLogin(d.key);
    else if (action === "getAccountQr") out = handleGetAccountQr(d.token, d.username, d.renew);
    else if (action === "changePassword") out = handleChangePassword(d.token, body.password, d.newPassword);
    else if (action === "changeUsername") out = handleChangeUsername(d.token, body.password, d.newUsername);
    else if (action === "getQrToken") out = handleGetQrToken(d.token, d.role);
    else if (action === "refreshQrToken") out = handleRefreshQrToken(d.token, d.role);
    else if (action === "setQrCode") out = handleSetQrCode(d.token, d.role, d.code);
    else if (action === "matchQrCode") out = handleMatchQrCode(d.text);
    else if (action === "listAccounts") out = handleListAccounts(d.token);
    else if (action === "createAccount") out = handleCreateAccount(d.token, d.fields, body.password);
    else if (action === "setAccountPassword") out = handleSetAccountPassword(d.token, d.username, body.password);
    else if (action === "setAccountActive") out = handleSetAccountActive(d.token, d.username, d.active);
    else if (action === "updateAccount") out = handleUpdateAccount(d.token, d.username, d.fields);
    else if (action === "deleteAccount") out = handleDeleteAccount(d.token, d.username);
    else out = { ok: false, error: "Action inconnue : " + action };
    if (isSubmit && out && out.ok) noterRecu_(cid);
  } catch (err) { out = { ok: false, error: err.message }; }
  return json_(out);
}

/* ---------- Enregistrement des réponses ---------- */
function buildHeaderMap_(sheet) {
  var lastCol = sheet.getLastColumn(), headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0], map = {};
  for (var i = 0; i < headers.length; i++) { var h = (headers[i] || "").toString().trim(); if (h) map[h] = i + 1; }
  return { map: map, lastCol: lastCol };
}
function getNextRow_(sheet, keyCol) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;
  var lastVal = sheet.getRange(lastRow, keyCol, 1, 1).getValue();
  if (lastVal !== "" && lastVal !== null) return lastRow + 1;
  var values = sheet.getRange(2, keyCol, lastRow - 1, 1).getValues();
  for (var i = values.length - 1; i >= 0; i--) if (values[i][0] !== "" && values[i][0] !== null) return i + 3;
  return 2;
}
function appendRecord_(sheetName, data, keyColumnName) {
  keyColumnName = keyColumnName || KEY_COLUMN;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!sheet) throw new Error("Feuille introuvable: " + sheetName);
    // v104 : section et plafond, décidés SOUS VERROU (deux envois simultanés ne peuvent pas dépasser le quota d'une section)
    if (data._secChk) { var rt_ = sectionRoute_(data[ACT_ID_COL], data[ENQ_ID_COL], data._secChk); delete data._secChk; if (rt_.full) return { ok: false, error: 'SECTION_COMPLETE', section: rt_.sec }; if (rt_.sec) data[SEC_COL] = rt_.sec; }
    // v110 : maximum total d'une cible, contrôlé SOUS VERROU (deux envois simultanés ne peuvent pas le dépasser)
    if (data._maxChk) { var mx_ = data._maxChk; delete data._maxChk; if (maxAtteint_(mx_.actId, mx_.form)) return { ok: false, error: 'QUOTA_ATTEINT', cible: mx_.form }; }
    var hm = buildHeaderMap_(sheet), keyCol = hm.map[keyColumnName];
    var cols_ = [DATE_COLUMN]; if (data[ACT_COL]) cols_.push(ACT_COL, ACT_ID_COL); if (data[ENQ_ID_COL]) cols_.push(ENQ_ID_COL, ENQ_NUM_COL); if (data[SEC_COL]) cols_.push(SEC_COL);
    if (data._t_start || data.start || data.end) cols_.push(START_COL, END_COL);
    if (data._dev) cols_.push(DEV_COL);
    if (data['_start-geopoint_latitude'] !== undefined && data['_start-geopoint_latitude'] !== '') cols_.push('_start-geopoint_latitude', '_start-geopoint_longitude', '_start-geopoint_precision'); // la position est toujours conservée, même si la feuille n'avait pas ces colonnes
    cols_.forEach(function (nm) {
      if (hm.map[nm]) return;
      sheet.getRange(1, hm.lastCol + 1).setValue(nm);
      try { sheet.getRange(2, hm.lastCol + 1, Math.max(1, sheet.getMaxRows() - 1), 1).setNumberFormat('@'); } catch (e) {}
      hm = buildHeaderMap_(sheet);
    });
    data[DATE_COLUMN] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (data._t_start || data.start) data[START_COL] = String(data._t_start || data.start); if (data._t_end || data.end) data[END_COL] = String(data._t_end || data.end);
    if (data._dev) data[DEV_COL] = String(data._dev).slice(0, 60);
    if (!keyCol) throw new Error("Colonne clé '" + keyColumnName + "' introuvable dans " + sheetName);
    var row = getNextRow_(sheet, keyCol), rowValues = new Array(hm.lastCol).fill("");
    for (var key in data) { if (data.hasOwnProperty(key) && hm.map[key]) rowValues[hm.map[key] - 1] = data[key]; }
    sheet.getRange(row, 1, 1, hm.lastCol).setValues([rowValues]);
    SpreadsheetApp.flush();
    return { ok: true, row: row, sheet: sheetName };
  } finally { lock.releaseLock(); }
}
function dejaRecu_(cid) {
  if (!cid) return false;
  var sh = getOrCreateSheet_(ENVOIS_SHEET_NAME, ['cid', 'date']);
  if (sh.getLastRow() < 2) return false;
  return !!sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(String(cid)).matchEntireCell(true).findNext();
}
function noterRecu_(cid) { if (cid) getOrCreateSheet_(ENVOIS_SHEET_NAME, ['cid', 'date']).appendRow([String(cid), new Date().toISOString()]); }

/* ---------- Enquêtes hôpitaux (collecte uniquement) ---------- */
var SHEET_USAGERS_H = "🏥 USAGERS_HOPITAL", SHEET_PERSONNELS_H = "🏥 PERSONNEL_HOPITAL", SHEET_COMMUNAUTE_H = "🏥 COMMUNAUTE_HOPITAL";
var HEADERS_USAGERS_H = ["dept", "zone", "fs", "Veuillez_enregistrer_sition_au_moins_90", "Enqueteur", "Sujet_enqu_t", "Hospitalisation", "A1a", "Comment_avez_vous_tr_acc_der_l_h_pital_", "Avez_vous_rencontr_re_v_hicule_ou_moto_", "L_acc_s_aux_b_timent_mobilit_r_duite_", "Une_fois_l_int_rie_neaux_d_orientation_", "La_propret_et_le_co_ils_au_rendez_vous_", "Avez_vous_des_suggestions_part", "Si_oui_lesquelles", "Avez_vous_des_diffic_au_sein_de_l_h_pital", "A1", "_3_Qu_est_ce_que_vous_n_avez_pas_aim", "A2", "A3", "_6_Qu_est_ce_que_vous_n_avez_pas_aim", "A3a", "A4", "_9_Qu_est_ce_que_vous_n_avez_pas_aim", "A4a", "A5", "_12_Qu_est_ce_que_vous_n_avez_pas_aim", "A5a", "A6", "_15_Qu_est_ce_que_vous_n_avez_pas_aim", "A6a", "C1", "_2_Dites_nous_un_peu_comment_a_a_t", "C2", "D1", "_5_Dites_nous_un_peu_comment_a_a_t", "D2", "E1", "B1", "B2", "B3", "G1", "G", "G2", "F1", "F2", "F3", "C3", "E2", "E3", "E4", "A7", "A8", "D2_Precise_001", "couleur_tenue", "C4", "C5", "H1", "H2", "Avant_qu_une_d_cisio_vous_t_consult_e_", "Avez_vous_pu_exprime_les_soins_propos_s_", "Vous_est_il_d_j_arriv_de_ref", "Si_oui_votre_d_cisi_ression_ni_jugement_", "Lors_de_votre_prise_en_charge_", "Avez_vous_effectivement_d_sign", "Si_oui_cette_person_essionnels_de_sant_", "Lors_de_votre_prise_en_charge", "Lors_de_votre_prise_en_charge_001", "Lors_de_votre_prise_en_charge__001", "H3", "H4", "H5", "H6", "H7", "C6", "H8", "AA1", "D1_Precise", "AA2", "D2_Precise", "AA3", "D3_Precise", "AA4", "D4_Precise", "I1", "Si_non_pourquoi", "Si_oui_pourquoi", "I2", "Si_non_pourquoi_001", "Si_oui_pourquoi_001", "I3", "I4", "I5", "Age", "Sexe", "departement", "commune", "Profession", "Instruction", "Raison_Choix", "Avez_vous_autre_chose_dire", "today", "_start-geopoint_latitude", "_start-geopoint_longitude", "_start-geopoint_altitude", "_start-geopoint_precision"];
var HEADERS_PERSONNELS_H = ["dept", "zs", "fs", "Formulaire_renseign_par", "Choisir_l_identifiant", "age", "Sexe", "Q1", "Q2", "Q3", "Avez_vous_re_u_une_f_evoirs_des_patients_", "Vous_sentez_vous_sou_evoirs_des_patients_", "Avez_vous_connaissance_des_dro", "Ces_droits_et_devoir_votre_tablissement_", "Pensez_vous_que_vos_onnement_de_travail_", "Avez_vous_des_difficult_s_dans", "Quelles_sont_les_pri_cice_de_vos_devoirs_", "Q4", "Q5", "Q6", "Q7", "Q8", "Recevez_vous_les_inf_d_lais_raisonnables_", "Quels_sont_les_canau_ut_ce_qui_s_applique", "Q9", "Les_coll_gues_de_vot_protocoles_de_soins_", "Les_coll_gues_assure_esoins_des_patients_", "Les_coll_gues_collab_ontinuit_des_soins_", "Q10", "Q11", "Q12", "Q13", "Q14", "Q15", "Q16", "Q17", "Q18", "Q19", "Si_oui_de_quelle_mani_re", "Quelle_autre_mani_re", "Quelles_sont_les_dif_cc_s_l_information", "Q20", "Q21", "Q22", "Vous_pensez_que_l_av_chnique_de_mes_soins", "Vous_pensez_que_l_im_d_erreurs_m_dicales", "Je_re_ois_r_guli_rem_ction_de_mon_service", "Les_plaintes_des_pat_difier_nos_pratiques", "Le_manque_de_temps_e_des_retours_patients", "Les_retours_des_pati_utiles_cliniquement", "Pouvez_vous_citer_un_exemple_r", "Si_oui_pr_ciser", "Selon_vous_quels_so_l_h_pital_de_Pob_", "_9_Quels_sont_les_pri_antage_les_patients_", "Q23", "Q24"];
var HEADERS_COMMUNAUTE_H = ["dept", "zone", "Formation_Sanitaire", "Enqueteur", "Comment_avez_vous_tr_acc_der_l_h_pital_", "Avez_vous_rencontr_re_v_hicule_ou_moto_", "L_acc_s_aux_b_timent_mobilit_r_duite_", "Une_fois_l_int_rie_neaux_d_orientation_", "La_propret_et_le_co_ils_au_rendez_vous_", "Avez_vous_des_suggestions_part", "Si_oui_lesquelles", "Comment_jugez_vous_e_accueil_au_portail_", "Comment_jugez_vous_e_l_dans_les_services_", "Comment_jugez_vous_e_au_service_de_sortie", "Comment_trouvez_vous_les_dirigeants_", "Comment_appr_ciez_vo_es_agents_examiner", "Comment_appr_ciez_vo_diguer_de_bons_soins", "Comment_appr_ciez_vo_e_bonne_prescription", "Comment_appr_ciez_vo_niquer_sur_les_actes", "Pensez_vous_que_les_la_prise_en_charge_", "Comment_trouvez_vous_rapport_avec_le_mal", "Pensez_vous_que_les_ous_servir_au_besoin", "Les_m_dicaments_pres_ibles_dans_le_centre", "Les_m_dicaments_non_pharmacies_proches_", "Comment_trouvez_vous_ifs_des_m_dicaments_", "Comment_trouvez_vous_ents_hospitalisation", "Comment_trouvez_vous_la_cour_de_l_h_pital", "Comment_trouvez_vous_alle_de_consultation", "Comment_trouvez_vous_les_toilettes", "Comment_trouvez_vous_la_buanderie", "Pensez_vous_que_les_onn_es_sur_les_soins", "Pensez_vous_qu_on_a_est_pas_souvent_seul", "Avez_vous_acc_s_l_eau", "Vous_a_t_on_une_fois_des_soins_domicile", "Vous_est_il_jamais_a_r_des_agents_de_sant", "Des_agents_vous_ont_eux_directement_vers", "Pensez_vous_que_les_h_pital_g_rent_bien", "Pensez_vous_que_dans_u_sein_de_l_h_pital_", "Si_vous_devrez_reven_s_motivants_ce_choix", "Age", "Sexe", "Profession", "Instruction", "Avez_vous_autre_chose_dire"];
function setupFeuillesHopitaux() {
  [[SHEET_USAGERS_H, HEADERS_USAGERS_H], [SHEET_PERSONNELS_H, HEADERS_PERSONNELS_H], [SHEET_COMMUNAUTE_H, HEADERS_COMMUNAUTE_H]]
    .forEach(function (p) { getOrCreateSheet_(p[0], p[1]); });
}


/* ---------- Carte des positions (tableau de bord) ---------- */
// [clé, libellé, feuille, colonne centre, colonne commune/zone, colonne enquêteur, enquête de zone ?]
var GEO_SRC_ = [
  ['usagers', 'Usagers (centres de santé)', SHEET_USAGERS, 'Structure', 'Commune', "Identification de l'enquêteur", true],
  ['h_usagers', 'Hôpital : usagers', SHEET_USAGERS_H, 'fs', 'zone', 'Enqueteur', false],
  ['h_communaute', 'Hôpital : communauté', SHEET_COMMUNAUTE_H, 'Formation_Sanitaire', 'zone', 'Enqueteur', false]
];
/** Position de chaque questionnaire enregistré, par cible : [lat, lon, précision(m), 4 derniers caractères du téléphone, enquêteur, centre, commune, jour, activité]. Réservé aux comptes connectés ; les hôpitaux ne sont visibles que des comptes sans restriction géographique. */
function getGeoPoints_(sessionToken) {
  var session = sessionToken ? findSession_(sessionToken) : null, acc = session ? findAccountRow_(session.username) : null;
  var account = acc ? accountPublicView_(acc.data) : null;
  if (!account || !account.active) return { ok: false, error: "Authentification requise (connectez-vous avec votre compte)." };
  if (account.level === 'responsable' && !hasDroit_(account.droits, 'dash_carte')) return { ok: false, error: "Ce droit ne vous a pas été accordé par l'administrateur." };
  account = scopeAccount_(account);
  var wide = account.level === 'admin' || account.level === 'national' || account.level === 'superviseur';
  var amG = assignedActs_(acc.data), amNames = {}; if (amG) actsObjs_(amG).forEach(function (a) { amNames[String(a.name)] = 1; });
  var ss = SpreadsheetApp.getActiveSpreadsheet(), cibles = [], memo = {};
  function g_(a, i) { return a[i] === undefined || a[i] === null ? '' : a[i]; }
  function num_(v) { if (v === '' || v === null || v === undefined) return NaN; return Number(String(v).replace(',', '.')); }
  GEO_SRC_.forEach(function (s) {
    if (!s[6] && !wide) return;
    var o = { k: s[0], label: s[1], total: 0, sansGps: 0, pts: [] }, sh = ss.getSheetByName(s[2]);
    cibles.push(o);
    if (!sh || sh.getLastRow() < 2) return;
    var hm = buildHeaderMap_(sh).map, rc = function (h) { return readColumn_(sh, hm, h); };
    var lat = rc('_start-geopoint_latitude'), lon = rc('_start-geopoint_longitude'), pre = rc('_start-geopoint_precision'), dev = rc(DEV_COL),
      cen = rc(s[3]), com = rc(s[4]), enq = rc(s[5]), day = rowDays_(sh, hm), act = rc(ACT_COL), n = sh.getLastRow() - 1;
    for (var i = 0; i < n; i++) {
      var cm = String(g_(com, i));
      if (!wide) { if (!(cm in memo)) memo[cm] = communeInScope_(cm, account); if (!memo[cm]) continue; }
      if (amG && !amNames[String(g_(act, i))]) continue;
      o.total++;
      var a = num_(lat[i]), b = num_(lon[i]);
      if (isNaN(a) || isNaN(b) || (a === 0 && b === 0) || Math.abs(a) > 90 || Math.abs(b) > 180) { o.sansGps++; continue; }
      var p = num_(pre[i]);
      o.pts.push([a, b, isNaN(p) ? null : Math.round(p), String(g_(dev, i)).slice(-4), String(g_(enq, i)), String(g_(cen, i)), cm, String(g_(day, i)), String(g_(act, i))]);
    }
  });
  return { ok: true, cibles: cibles, generatedAt: new Date().toISOString() };
}

/* ---------- Calculs du tableau de bord ---------- */
function readColumn_(sheet, hm, name) {
  var col = hm[name], lastRow = sheet.getLastRow();
  if (!col || lastRow < 2) return [];
  return sheet.getRange(2, col, lastRow - 1, 1).getValues().map(function (r) { return r[0]; });
}
function clampPct_(ratio) { return Math.min(100, Math.round(ratio * 1000) / 10); }
function columnLetterToIndex_(l) { var c = 0; for (var i = 0; i < l.length; i++) c = c * 26 + (l.charCodeAt(i) - 64); return c; }
function computeRowScoresForCategories_(tSheet, categories, nRaw) {
  if (!nRaw || nRaw <= 0 || tSheet.getLastRow() < 3) return [];
  var idxs = [];
  categories.forEach(function (cat) { cat.cols.forEach(function (l) { idxs.push(columnLetterToIndex_(l) - 1); }); });
  var nRows = Math.min(nRaw, tSheet.getLastRow() - 2);
  if (nRows <= 0) return [];
  return tSheet.getRange(3, 1, nRows, Math.max.apply(null, idxs) + 1).getValues().map(function (row) {
    var sum = 0, n = 0;
    idxs.forEach(function (ci) { var v = row[ci]; if (typeof v === "number") { sum += Math.max(0, Math.min(1, v)); n++; } });
    return n > 0 ? sum / n : null;
  });
}
function groupWithScore_(keys, scores) {
  var out = {}, result = [];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (k === "" || k === null || k === undefined) continue;
    k = k.toString();
    if (!out[k]) out[k] = { count: 0, sum: 0, n: 0 };
    out[k].count++;
    if (typeof scores[i] === "number") { out[k].sum += scores[i]; out[k].n++; }
  }
  for (var key in out) result.push({ label: key, count: out[key].count, avgScore: out[key].n > 0 ? clampPct_(out[key].sum / out[key].n) : null });
  result.sort(function (a, b) { return b.count - a.count; });
  return result;
}
function avgOf_(scores) {
  var s = 0, n = 0;
  scores.forEach(function (v) { if (typeof v === "number") { s += v; n++; } });
  return n > 0 ? clampPct_(s / n) : null;
}
var CATEGORY_MAP = {
  usagers: [
    { name: '1. Accueil et orientation', cols: ["G","H","I","J"] },
    { name: '2. Information et communication', cols: ["K","L","M","N","O","P","Q"] },
    { name: '3. Qualité de l’examen et de l’écoute', cols: ["U","V","W","X"] },
    { name: '4. Soins et continuité', cols: ["Y","Z","AA","AB","AC","AD","AE"] },
    { name: '5. Respect, intimité et confidentialité', cols: ["AF","AG","AH","AI"] },
    { name: '6. Accessibilité financière et médicaments', cols: ["AJ","AK","AL","AM","AN","AO"] },
    { name: '7. Environnement et hygiène', cols: ["AQ","AR","AS","AT","AU","AV","AW"] },
    { name: '8. Équité, respect et compétence du personnel', cols: ["AX","AY","AZ","BA","BB","BC","BD","BE"] },
    { name: '9. Transparence et pratiques abusives', cols: ["BF","BG","BH","BI","BJ"] },
    { name: '10. Rapidité et réactivité de la prise en charge', cols: ["BK","BL","BM"] },
    { name: '11. Vaccination', cols: ["R","S","T","AP","BN"] }
  ],
  personnels: [
    { name: 'Ressources matérielles et infrastructures', cols: ["I","J","K"] },
    { name: 'Organisation du travail et charge professionnelle', cols: ["L","M","N"] },
    { name: 'Valorisation, reconnaissance et perspectives professionnelles', cols: ["O","P","Q"] },
    { name: 'Relations interpersonnelles et climat social', cols: ["R","S","T"] },
    { name: 'Protocoles, directives et communication institutionnelle', cols: ["U","V","W"] },
    { name: 'Compétences techniques et fiabilité de l’équipe', cols: ["X","Y","Z"] },
    { name: 'Supervision, encadrement et formation', cols: ["AA","AB","AC","AD","AE","AF"] },
    { name: 'Information et charte des droits des patients', cols: ["AG","AH","AI","AJ","AK","AL","AM","AN"] },
    { name: 'Pratiques éthiques et relation patient', cols: ["AO","AP","AQ","AR","AS"] },
    { name: 'Gouvernance et collaboration avec le COGECS', cols: ["AT","AU","AV","AW","AX"] }
  ],
  cogecs: [
    { name: '1. Gouvernance et gestion du centre de santé', cols: ["E","F","G","H","I","J"] },
    { name: '2. Collaboration interne avec le personnel soignant', cols: ["K","L","M","N"] },
    { name: '3. Relation avec la coordination de zone sanitaire', cols: ["O","P","Q"] },
    { name: '4. Capacités et moyens des membres du COGECS', cols: ["R","S","T"] }
  ]
};
function computeCategoryScores_(tSheet, categories, nRaw) {
  var out = {}, empty = function () { categories.forEach(function (c) { out[c.name] = []; }); return out; };
  if (!nRaw || nRaw <= 0 || tSheet.getLastRow() < 3) return empty();
  var nRows = Math.min(nRaw, tSheet.getLastRow() - 2);
  if (nRows <= 0) return empty();
  var range = tSheet.getRange(3, 1, nRows, tSheet.getLastColumn()).getValues();
  categories.forEach(function (cat) {
    var idxs = cat.cols.map(function (l) { return columnLetterToIndex_(l) - 1; });
    out[cat.name] = range.map(function (row) {
      var s = 0, n = 0;
      idxs.forEach(function (ci) { var v = row[ci]; if (typeof v === "number") { s += Math.max(0, Math.min(1, v)); n++; } });
      return n > 0 ? s / n : null;
    });
  });
  return out;
}
/** Rapport générique par clé (commune / structure / enquêteur). */
function aggReport_(sheetName, tName, cats, keyHeader, withDemo, withCommune, mask) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sheet = ss.getSheetByName(sheetName), tSheet = ss.getSheetByName(tName);
  var hm = buildHeaderMap_(sheet).map, keys = readColumn_(sheet, hm, keyHeader), n = keys.length;
  var cs = computeCategoryScores_(tSheet, cats, n), names = cats.map(function (c) { return c.name; });
  var ages = withDemo ? readColumn_(sheet, hm, "Âge") : [], sexes = withDemo ? readColumn_(sheet, hm, "Sexe") : [];
  var coms = withCommune ? readColumn_(sheet, hm, "Commune") : [], by = {};
  for (var i = 0; i < n; i++) {
    if (mask && !mask[i]) continue;
    var k = keys[i];
    if (k === "" || k === null || k === undefined) continue;
    k = k.toString();
    if (!by[k]) { by[k] = { count: 0, ageSum: 0, ageN: 0, g: {}, sum: {}, n: {}, commune: (coms[i] || "").toString() }; names.forEach(function (c) { by[k].sum[c] = 0; by[k].n[c] = 0; }); }
    var r = by[k]; r.count++;
    if (typeof ages[i] === "number") { r.ageSum += ages[i]; r.ageN++; }
    if (sexes[i] !== "" && sexes[i] !== null && sexes[i] !== undefined) { var sk = sexes[i].toString(); r.g[sk] = (r.g[sk] || 0) + 1; }
    names.forEach(function (c) { var s = cs[c][i]; if (typeof s === "number") { r.sum[c] += s; r.n[c]++; } });
  }
  var res = {};
  for (var key in by) {
    var rec = by[key], pct = {}, o;
    names.forEach(function (c) { pct[c] = rec.n[c] > 0 ? clampPct_(rec.sum[c] / rec.n[c]) : null; });
    o = { count: rec.count, categoryScores: pct };
    if (withDemo) {
      var gp = {}; for (var g in rec.g) gp[g] = Math.round((rec.g[g] / rec.count) * 1000) / 10;
      o.avgAge = rec.ageN > 0 ? Math.round((rec.ageSum / rec.ageN) * 10) / 10 : null; o.genderPct = gp;
    }
    if (withCommune) o.commune = rec.commune;
    res[key] = o;
  }
  return { categories: names, res: res };
}
function buildCommuneReport_(s, t, c, mk) { var r = aggReport_(s, t, c, "Commune", true, false, mk); return { categories: r.categories, byCommune: r.res }; }
function buildStructureReport_(s, t, c, mk) { var r = aggReport_(s, t, c, "Structure", false, true, mk); return { categories: r.categories, byStructure: r.res }; }
function buildEnqueteurReport_(s, t, c, mk) { var r = aggReport_(s, t, c, "Identification de l'enquêteur", false, false, mk); return { categories: r.categories, byEnqueteur: r.res }; }

function getEnqueteurPositions_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USAGERS);
  if (!sheet || sheet.getLastRow() < 2) return {};
  var hm = buildHeaderMap_(sheet).map, rc = function (h) { return readColumn_(sheet, hm, h); };
  var dates = rc("today"), enq = rc("Identification de l'enquêteur"), com = rc("Commune"), str = rc("Structure");
  var lats = rc("_start-geopoint_latitude"), lons = rc("_start-geopoint_longitude"), accs = rc("_start-geopoint_precision"), starts = rc("start"), ends = rc("end"), byDay = {};
  for (var i = 0; i < dates.length; i++) {
    var lat = lats[i], lon = lons[i];
    if (lat === "" || lon === "" || lat == null || lon == null || isNaN(Number(lat)) || isNaN(Number(lon))) continue;
    var day = (dates[i] || "Date inconnue").toString(), dur = null;
    if (!byDay[day]) byDay[day] = [];
    if (starts[i] && ends[i]) { var a = new Date(starts[i]).getTime(), b = new Date(ends[i]).getTime(); if (!isNaN(a) && !isNaN(b) && b > a) dur = Math.round((b - a) / 6000) / 10; }
    byDay[day].push({ enqueteur: (enq[i] || "Non renseigné").toString(), commune: (com[i] || "").toString(), structure: (str[i] || "").toString(),
      lat: Number(lat), lon: Number(lon), accuracy: (accs[i] !== "" && accs[i] != null) ? Math.round(Number(accs[i])) : null, durationMin: dur });
  }
  return byDay;
}

/** Données du tableau de bord : réservé aux comptes connectés. filter.periode = id de période (ou « toutes »). */
function getDashboardData(sessionToken, filter) {
  filter = filter || {};
  var session = sessionToken ? findSession_(sessionToken) : null, acc = session ? findAccountRow_(session.username) : null;
  var account = acc ? accountPublicView_(acc.data) : null;
  if (!account || !account.active) return { ok: false, error: "Authentification requise (connectez-vous avec votre compte)." };
  if (account.level === 'responsable' && !hasDash_(account.droits)) return { ok: false, error: "Ce compte n'a pas accès au tableau de bord." };
  var sacc = scopeAccount_(account), errors = [];
  function safe_(label, fn, fb) { try { return fn(); } catch (e) { errors.push(label + " : " + e.message); return fb; } }
  var periods = safe_("periodes", periodsList_, []), sel = null;
  if (filter.periode === 'auto') {
    var today_ = day_(new Date()), started = periods.filter(function (p) { return p.start <= today_; });
    sel = periods.filter(function (p) { return p.start <= today_ && p.end >= today_; })[0] || started[0] || null;
  } else if (filter.periode && filter.periode !== 'toutes') periods.forEach(function (p) { if (p.id === filter.periode) sel = p; });
  var ss = SpreadsheetApp.getActiveSpreadsheet(), U = ss.getSheetByName(SHEET_USAGERS), C = ss.getSheetByName(SHEET_COGECS), P = ss.getSheetByName(SHEET_PERSONNELS);
  var tU = ss.getSheetByName(T_USAGERS), tC = ss.getSheetByName(T_COGECS), tP = ss.getSheetByName(T_PERSONNELS);
  var uH = U ? buildHeaderMap_(U).map : {}, cH = C ? buildHeaderMap_(C).map : {}, pH = P ? buildHeaderMap_(P).map : {};
  var uCom = safe_("uCom", function () { return readColumn_(U, uH, "Commune"); }, []);
  var uStr = safe_("uStr", function () { return readColumn_(U, uH, "Structure"); }, []);
  var uEnq = safe_("uEnq", function () { return readColumn_(U, uH, "Identification de l'enquêteur"); }, []);
  var uSc = safe_("uSc", function () { return computeRowScoresForCategories_(tU, CATEGORY_MAP.usagers, uCom.length); }, []);
  var uDay = safe_("uDay", function () { return rowDays_(U, uH); }, []);
  var cCom = safe_("cCom", function () { return readColumn_(C, cH, "Commune"); }, []);
  var cStr = safe_("cStr", function () { return readColumn_(C, cH, "Structure"); }, []);
  var cSc = safe_("cSc", function () { return computeRowScoresForCategories_(tC, CATEGORY_MAP.cogecs, cCom.length); }, []);
  var cDay = safe_("cDay", function () { return rowDays_(C, cH); }, []);
  var pCom = safe_("pCom", function () { return readColumn_(P, pH, "Commune"); }, []);
  var pStr = safe_("pStr", function () { return readColumn_(P, pH, "Structure"); }, []);
  var pSc = safe_("pSc", function () { return computeRowScoresForCategories_(tP, CATEGORY_MAP.personnels, pCom.length); }, []);
  var pDay = safe_("pDay", function () { return rowDays_(P, pH); }, []);
  // activités assignées (tout compte sauf l'administrateur)
  var am = assignedActs_(acc.data), aObj = am ? actsObjs_(am) : [];
  var uAid = am ? safe_("uAid", function () { return readColumn_(U, uH, ACT_ID_COL); }, []) : [], cAid = am ? safe_("cAid", function () { return readColumn_(C, cH, ACT_ID_COL); }, []) : [], pAid = am ? safe_("pAid", function () { return readColumn_(P, pH, ACT_ID_COL); }, []) : [];
  // portée du compte (par ligne) puis période choisie
  var memo = {};
  function inScope_(c) { var k = String(c === undefined || c === null ? '' : c); if (k === '') return false; if (!(k in memo)) memo[k] = communeInScope_(k, sacc); return memo[k]; }
  function scopeMask_(com) { return com.map(inScope_); }
  function periodMask_(sm, days) { return sm.map(function (ok, i) { return ok && inPeriod_(days[i], sel); }); }
  function pick_(a, m) { var o = []; for (var i = 0; i < m.length; i++) if (m[i]) o.push(a[i]); return o; }
  var sU = scopeMask_(uCom), sC = scopeMask_(cCom), sP = scopeMask_(pCom);
  if (am) {
    sU = sU.map(function (ok, i) { return ok && actRowOk_(am, aObj, 'zone', uAid[i], uDay[i], false, ''); });
    sC = sC.map(function (ok, i) { return ok && actRowOk_(am, aObj, 'zone', cAid[i], cDay[i], false, ''); });
    sP = sP.map(function (ok, i) { return ok && actRowOk_(am, aObj, 'zone', pAid[i], pDay[i], true, zoneOfCommune_(pCom[i])); });
  }
  var mU = periodMask_(sU, uDay), mC = periodMask_(sC, cDay), mP = periodMask_(sP, pDay);
  // évolution par période (toutes les périodes, dans la portée du compte)
  function trendOf_(sm, days, sc, p, undated) {
    var n = 0, s = 0, sn = 0;
    for (var i = 0; i < sm.length; i++) {
      if (!sm[i]) continue;
      if (undated) { if (days[i]) continue; } else if (!inPeriod_(days[i], p)) continue;
      n++; if (typeof sc[i] === 'number') { s += sc[i]; sn++; }
    }
    return { count: n, avgScore: sn > 0 ? clampPct_(s / sn) : null };
  }
  var hosp = safe_("hopitaux", function () { return hospitalData_(sacc, sel, periods, am, aObj); }, { data: {}, trend: {}, trendUndated: {}, errors: [] });
  hosp.errors.forEach(function (e) { errors.push(e); });
  var trend = periods.slice().sort(function (a, b) { return a.start < b.start ? -1 : a.start > b.start ? 1 : 0; }).map(function (p) {
    var h = hosp.trend[p.id] || {};
    return { id: p.id, label: p.label, start: p.start, end: p.end,
      usagers: trendOf_(sU, uDay, uSc, p), personnels: trendOf_(sP, pDay, pSc, p), cogecs: trendOf_(sC, cDay, cSc, p),
      hUsagers: h.usagers || { count: 0, avgScore: null }, hPersonnel: h.personnel || { count: 0, avgScore: null }, hCommunaute: h.communaute || { count: 0, avgScore: null } };
  });
  var und = { id: 'sans', label: 'Sans date', usagers: trendOf_(sU, uDay, uSc, null, true), personnels: trendOf_(sP, pDay, pSc, null, true), cogecs: trendOf_(sC, cDay, cSc, null, true),
    hUsagers: hosp.trendUndated.usagers || { count: 0, avgScore: null }, hPersonnel: hosp.trendUndated.personnel || { count: 0, avgScore: null }, hCommunaute: hosp.trendUndated.communaute || { count: 0, avgScore: null } };
  if (und.usagers.count + und.personnels.count + und.cogecs.count + und.hUsagers.count + und.hPersonnel.count + und.hCommunaute.count > 0) trend.push(und);
  // données de la période choisie
  uCom = pick_(uCom, mU); uStr = pick_(uStr, mU); uEnq = pick_(uEnq, mU); uSc = pick_(uSc, mU);
  cCom = pick_(cCom, mC); cStr = pick_(cStr, mC); cSc = pick_(cSc, mC);
  pCom = pick_(pCom, mP); pStr = pick_(pStr, mP); pSc = pick_(pSc, mP);
  var nz = function (a) { return a.filter(function (v) { return v !== ""; }).length; };
  var uN = nz(uCom), cN = nz(cCom), pN = nz(pCom), emptyC = { categories: [], byCommune: {} };
  var result = {
    ok: true, counts: { usagers: uN, cogecs: cN, personnels: pN, total: uN + cN + pN },
    periods: periods, selectedPeriod: sel ? sel.id : 'toutes', trend: trend,
    hopital: hosp.data,
    usagers: { byCommune: safe_("u.com", function () { return groupWithScore_(uCom, uSc); }, []), byStructure: safe_("u.str", function () { return groupWithScore_(uStr, uSc); }, []), byEnqueteur: safe_("u.enq", function () { return groupWithScore_(uEnq, uSc); }, []) },
    cogecs: { byCommune: safe_("c.com", function () { return groupWithScore_(cCom, cSc); }, []), byStructure: safe_("c.str", function () { return groupWithScore_(cStr, cSc); }, []) },
    personnels: { byCommune: safe_("p.com", function () { return groupWithScore_(pCom, pSc); }, []), byStructure: safe_("p.str", function () { return groupWithScore_(pStr, pSc); }, []) },
    global: {
      byCible: [{ label: "Usagers", count: uN, avgScore: safe_("avgU", function () { return avgOf_(uSc); }, null) }, { label: "Personnel soignant", count: pN, avgScore: safe_("avgP", function () { return avgOf_(pSc); }, null) }, { label: "COGECS", count: cN, avgScore: safe_("avgC", function () { return avgOf_(cSc); }, null) }],
      byCommune: safe_("g.com", function () { return groupWithScore_(uCom.concat(cCom, pCom), uSc.concat(cSc, pSc)); }, [])
    },
    communeReport: {
      usagers: safe_("cr.u", function () { return buildCommuneReport_(SHEET_USAGERS, T_USAGERS, CATEGORY_MAP.usagers, mU); }, emptyC),
      personnels: safe_("cr.p", function () { return buildCommuneReport_(SHEET_PERSONNELS, T_PERSONNELS, CATEGORY_MAP.personnels, mP); }, emptyC),
      cogecs: safe_("cr.c", function () { return buildCommuneReport_(SHEET_COGECS, T_COGECS, CATEGORY_MAP.cogecs, mC); }, emptyC)
    },
    structureReport: {
      usagers: safe_("sr.u", function () { return buildStructureReport_(SHEET_USAGERS, T_USAGERS, CATEGORY_MAP.usagers, mU); }, { categories: [], byStructure: {} }),
      personnels: safe_("sr.p", function () { return buildStructureReport_(SHEET_PERSONNELS, T_PERSONNELS, CATEGORY_MAP.personnels, mP); }, { categories: [], byStructure: {} }),
      cogecs: safe_("sr.c", function () { return buildStructureReport_(SHEET_COGECS, T_COGECS, CATEGORY_MAP.cogecs, mC); }, { categories: [], byStructure: {} })
    },
    enqueteurReport: {
      usagers: safe_("er.u", function () { return buildEnqueteurReport_(SHEET_USAGERS, T_USAGERS, CATEGORY_MAP.usagers, mU); }, { categories: [], byEnqueteur: {} }),
      cogecs: safe_("er.c", function () { return buildEnqueteurReport_(SHEET_COGECS, T_COGECS, CATEGORY_MAP.cogecs, mC); }, { categories: [], byEnqueteur: {} })
    },
    gpsByDay: am ? {} : safe_("gps", function () { return getEnqueteurPositions_(); }, {}),
    errors: errors, generatedAt: new Date().toISOString(), account: account
  };
  var out = applyScopeToResult_(result, sacc);
  if (account.level === 'responsable') out = maskDash_(out, account.droits);
  var hc = out.hopital || {};
  out.counts.hopitalUsagers = (hc.usagers || {}).count || 0; out.counts.hopitalPersonnel = (hc.personnel || {}).count || 0; out.counts.hopitalCommunaute = (hc.communaute || {}).count || 0;
  out.counts.hopital = out.counts.hopitalUsagers + out.counts.hopitalPersonnel + out.counts.hopitalCommunaute;
  out.counts.total = out.counts.usagers + out.counts.personnels + out.counts.cogecs + out.counts.hopital;
  return out;
}

/* ---------- Comptes, sessions ---------- */
function sha256Hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(function (b) { return ((b < 0 ? b + 256 : b).toString(16)).padStart(2, '0'); }).join('');
}
function getOrCreateSheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); }
  return sh;
}
/** À exécuter UNE FOIS. Crée les feuilles manquantes, les 4 codes QR, et un compte « admin » si aucun compte n'existe
 *  (son mot de passe s'affiche une seule fois dans Affichage > Journaux). Les comptes existants ne sont pas touchés. */
function setupComptesEtQrTokens() {
  var comptes = getOrCreateSheet_(ACCOUNTS_SHEET_NAME, ['Identifiant', 'Hash', 'Niveau', 'Département', 'Zone Sanitaire', 'Commune', 'Libellé', 'DernièreModification', 'Actif']);
  if (comptes.getLastRow() < 2) {
    var pwd = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    comptes.appendRow(['admin', sha256Hex_('admin:' + pwd), 'admin', '', '', '', 'Administrateur', '', 'OUI']);
    Logger.log('Compte admin créé. Mot de passe (à noter, affiché une seule fois) : ' + pwd);
  }
  getOrCreateSheet_(SESSIONS_SHEET_NAME, ['Token', 'Identifiant', 'Créée le', 'Dernière activité']);
  getOrCreateSheet_(ENVOIS_SHEET_NAME, ['cid', 'date']);
  codesSheet_();
  ensureQrRoles();
  Logger.log('Comptes, Sessions, QRTokens et Envois prêts.');
}
function ensureQrRoles() {
  var sh = getOrCreateSheet_(QRTOKENS_SHEET_NAME, ['Rôle', 'Token', 'GénéréLe']);
  QR_ROLES.forEach(function (r) { if (!findQrRow_(r)) sh.appendRow([r, Utilities.getUuid(), new Date().toISOString()]); });
}
/** À exécuter UNE FOIS : efface les anciens mots de passe en clair (colonne J de la feuille Comptes). */
function effacerMotsDePasse() {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACCOUNTS_SHEET_NAME);
  if (s && s.getLastRow() > 1 && s.getLastColumn() >= 10) s.getRange(2, 10, s.getLastRow() - 1, 1).clearContent();
}
/** Colonne dont le titre (ligne 1) est exactement « MotDePasseInitial » : index base 0, ou -1 si absente.
 *  Repérée par son titre pour ne jamais prendre une autre colonne (ex. nom d'hôpital) pour un mot de passe. */
function pwdColIndex_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACCOUNTS_SHEET_NAME);
  if (!sh || sh.getLastColumn() < 1) return -1;
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  for (var i = 0; i < h.length; i++) if (String(h[i]).trim() === 'MotDePasseInitial') return i;
  return -1;
}
/** Écrit le mot de passe en clair dans la colonne « MotDePasseInitial » (créée si absente), en format texte,
 *  pour qu'il reste visible et modifiable dans la feuille Comptes. */
function setPlainPwd_(row, pwd) {
  var sh = accountsSheet_(), pc = pwdColIndex_();
  if (pc < 0) { pc = Math.max(sh.getLastColumn(), 10); sh.getRange(1, pc + 1).setValue('MotDePasseInitial'); }
  sh.getRange(row, pc + 1).setNumberFormat('@').setValue(String(pwd));
}
var ACCOUNTS_HEADERS = ['Identifiant', 'Hash', 'Niveau', 'Département', 'Zone Sanitaire', 'Commune', 'Libellé', 'DernièreModification', 'Actif', '', 'MotDePasseInitial'];

/* ---------- Responsabilités : droits personnalisés par compte (v57) ----------
 * Niveau « responsable » : l'administrateur coche ce que la personne peut voir / faire et les activités qui lui sont confiées.
 * Stockage : colonne « Droits » de la feuille Comptes (JSON {"mods":[...],"acts":["A1B2C3"] ou ["*"]}), créée automatiquement.
 * Chaque droit est vérifié côté serveur à chaque appel (jamais seulement masqué dans la page). */
var DROITS_HEADER = 'Droits';
/* v61 : droits du tableau de bord détaillés par type de structure.
 *   Zone sanitaire : dash_usagers (usagers), dash_personnels (personnel), dash_cogecs (communauté = COGECS), dash_global (vue globale / par commune).
 *   Hôpital : dash_h_usagers, dash_h_personnel, dash_h_comm (communauté), dash_h_compare (comparer les hôpitaux).
 *   eff : saisir l'effectif du personnel attendu (le suivi du personnel se recalcule aussitôt).
 *   L'ancien droit unique « dash_hopital » est converti à la lecture en ses quatre droits hôpital (aucun compte existant n'est perdu). */
var DROITS_MODS = ['suivi', 'rej', 'sat', 'conf', 'eff', 'compta_view', 'compta_pay', 'dash_global', 'dash_usagers', 'dash_personnels', 'dash_cogecs', 'dash_h_usagers', 'dash_h_personnel', 'dash_h_comm', 'dash_h_compare', 'dash_carte', 'dash_trend', 'accueil', 'rapports', 'attest', 'codes'];
var DROITS_HOP_ = ['dash_h_usagers', 'dash_h_personnel', 'dash_h_comm', 'dash_h_compare'];
function droitsIdx_(create) {
  var sh = accountsSheet_(), n = Math.max(sh.getLastColumn(), 1), h = sh.getRange(1, 1, 1, n).getValues()[0];
  for (var i = 0; i < h.length; i++) if (String(h[i]).trim() === DROITS_HEADER) return i;
  if (!create) return -1;
  sh.getRange(1, n + 1).setValue(DROITS_HEADER);
  return n;
}
function parseDroits_(raw) {
  var o = {}; try { o = JSON.parse(String(raw || '{}')) || {}; } catch (e) { o = {}; }
  var m0 = (o.mods || []).slice();
  if (m0.indexOf('dash_hopital') > -1) DROITS_HOP_.forEach(function (x) { if (m0.indexOf(x) < 0) m0.push(x); }); // ancien droit unique « hôpitaux »
  return { mods: m0.filter(function (x, i) { return DROITS_MODS.indexOf(x) > -1 && m0.indexOf(x) === i; }), acts: (o.acts || []).map(String) };
}
function droitsOfRow_(d) { var ix = droitsIdx_(false); return parseDroits_(ix < 0 ? '' : d[ix]); }
function hasDroit_(dr, m) { return !!dr && dr.mods.indexOf(m) > -1; }
function hasDash_(dr) { return !!dr && dr.mods.some(function (m) { return m.indexOf('dash_') === 0; }); }
function actOk_(dr, actId) { return !!dr && (dr.acts.indexOf('*') > -1 || dr.acts.indexOf(String(actId)) > -1); }
function actMap_(dr) { if (dr.acts.indexOf('*') > -1) return null; var o = {}; dr.acts.forEach(function (a) { o[a] = 1; }); return o; }
/** Un droit « enfant » suppose son droit « parent » (la page ne fonctionne pas sans). */
function normDroits_(dr) {
  var m = dr.mods.slice();
  if (['rej', 'sat', 'conf'].some(function (x) { return m.indexOf(x) > -1; }) && m.indexOf('suivi') < 0) m.push('suivi');
  if (m.indexOf('eff') > -1 && m.indexOf('suivi') < 0) m.push('suivi');
  if (m.indexOf('compta_pay') > -1 && m.indexOf('compta_view') < 0) m.push('compta_view');
  return { mods: m, acts: dr.acts };
}
function needDroits_(dr) {
  if (!dr || !dr.mods.length) return 'Cochez au moins un droit pour ce responsable.';
  var needAct = dr.mods.some(function (m) { return ['suivi', 'rej', 'sat', 'conf', 'eff', 'compta_view', 'compta_pay'].indexOf(m) > -1; });
  if (needAct && !dr.acts.length) return 'Choisissez au moins une activité confiée (ou « Toutes les activités »).';
  return '';
}
/** Compte utilisé pour la portée géographique du tableau de bord d'un responsable : le plus précis des champs renseignés ; aucun = national. */
function scopeAccount_(a) {
  if (!a || a.level !== 'responsable') return a;
  var o = {}; Object.keys(a).forEach(function (k) { o[k] = a[k]; });
  o.level = strip_(a.commune) ? 'commune' : strip_(a.zone) ? 'zone' : strip_(a.departement) ? 'departement' : 'national';
  return o;
}
/** Masque, pour un responsable, les blocs du tableau de bord qui ne lui ont pas été accordés (côté serveur). */
function maskDash_(out, dr) {
  var cib = { usagers: 'dash_usagers', personnels: 'dash_personnels', cogecs: 'dash_cogecs' };
  Object.keys(cib).forEach(function (c) {
    if (hasDroit_(dr, cib[c])) return;
    ['byCommune', 'byStructure', 'byEnqueteur'].forEach(function (k) { if (out[c] && out[c][k]) out[c][k] = []; });
    out.communeReport[c] = { categories: [], byCommune: {} };
    out.structureReport[c] = { categories: [], byStructure: {} };
    if (out.enqueteurReport[c]) out.enqueteurReport[c] = { categories: [], byEnqueteur: {} };
    out.counts[c] = 0;
  });
  out.counts.total = out.counts.usagers + out.counts.personnels + out.counts.cogecs;
  if (!hasDroit_(dr, 'dash_global')) { out.global.byCible = []; out.global.byCommune = []; }
  if (!hasDroit_(dr, 'dash_trend')) out.trend = [];
  if (!hasDroit_(dr, 'dash_carte')) out.gpsByDay = {};
  // Hôpital : un droit par type (usagers, personnel, communauté) ; la comparaison entre hôpitaux est un droit à part.
  var hmap = { usagers: 'dash_h_usagers', personnel: 'dash_h_personnel', communaute: 'dash_h_comm' };
  Object.keys(out.hopital || {}).forEach(function (k) {
    var v = out.hopital[k] || {};
    if (hmap[k] && hasDroit_(dr, hmap[k])) { if (!hasDroit_(dr, 'dash_h_compare')) v.byHopital = []; return; }
    out.hopital[k] = { count: 0, avgScore: null, categories: v.categories || [], all: { count: 0, categoryScores: {} }, byHopital: [] };
  });
  // Évolution : on retire de chaque période les types de structure non accordés.
  var tmap = { usagers: 'dash_usagers', personnels: 'dash_personnels', cogecs: 'dash_cogecs', hUsagers: 'dash_h_usagers', hPersonnel: 'dash_h_personnel', hCommunaute: 'dash_h_comm' };
  (out.trend || []).forEach(function (t) { Object.keys(tmap).forEach(function (k) { if (t[k] && !hasDroit_(dr, tmap[k])) t[k] = { count: 0, avgScore: null }; }); });
  return out;
}

/* ---------- Périmètre d'activités d'un compte (v60) ----------
 * Tout compte autre que l'administrateur ne voit que les données des activités qui lui sont assignées (colonne « Droits » : acts ;
 * pour un superviseur d'activité, aussi la feuille Affectations). Retour : null = toutes les activités (administrateur, ou « Toutes »),
 * sinon { idActivité: 1 } (vide = aucune donnée). */
function assignedActs_(d) {
  var lv = normLevel_(d[2]);
  if (lv === 'admin') return null;
  var dr = droitsOfRow_(d);
  if (dr.acts.indexOf('*') > -1) return null;
  var m = {};
  dr.acts.forEach(function (a) { m[String(a)] = 1; });
  if (lv === 'superviseur_act') { var as = assignedTo_(String(d[0]).trim()); Object.keys(as).forEach(function (k) { m[k] = 1; }); }
  return m;
}
var ZONE_OF_COM_ = null;
function zoneOfCommune_(c) {
  if (!ZONE_OF_COM_) { ZONE_OF_COM_ = {}; var ref = referentiel_(); Object.keys(ref).forEach(function (k) { ZONE_OF_COM_[strip_(k)] = strip_(ref[k].zone); }); }
  return ZONE_OF_COM_[strip_(c)] || '';
}
/** Une ligne de réponse appartient-elle aux activités assignées ?
 *  actId présent (QR) : doit être assigné. Formulaire libre (personnel, sans QR) : rattaché par sa date et par la zone ou l'hôpital de l'activité. */
function actRowOk_(am, acts, level, actId, day, free, place) {
  actId = String(actId == null ? '' : actId).trim();
  if (actId) return !!am[actId];
  if (!free || !day) return false;
  var k = strip_(place);
  return acts.some(function (a) {
    if (a.level !== level) return false;
    if ((a.debut && day < a.debut) || (a.fin && day > a.fin)) return false;
    var ck = strip_(a.cible);
    return !ck || (!!k && (k.indexOf(ck) > -1 || ck.indexOf(k) > -1));
  });
}
function actsObjs_(am) { return activitiesRows_().filter(function (a) { return am && am[a.id]; }); }
function findAccountRow_(username) {
  var sh = getOrCreateSheet_(ACCOUNTS_SHEET_NAME, ACCOUNTS_HEADERS);
  var v = sh.getDataRange().getValues();
  username = String(username || '').trim();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]).trim() === username) return { row: i + 1, data: v[i] };
  // Repli : majuscules/minuscules ignorées (le clavier d'un téléphone met souvent une majuscule au début de l'identifiant)
  var lu = username.toLowerCase();
  if (lu) for (var j = 1; j < v.length; j++) if (String(v[j][0]).trim().toLowerCase() === lu) return { row: j + 1, data: v[j] };
  return null;
}
/** Niveau d'un compte, écrit librement dans la feuille Comptes : accents, majuscules et variantes courantes ignorés. */
function normLevel_(l) {
  var k = strip_(l).replace(/ /g, '_'), alias = { administrateur: 'admin', departemental: 'departement', dept: 'departement', zone_sanitaire: 'zone', zs: 'zone', hopital_de_zone: 'hopital', gestionnaire_departement: 'departement', gestionnaire_zone: 'zone', gestionnaire_commune: 'commune', gestionnaire_hopital: 'hopital' };
  return alias[k] || k;
}
function accountPublicView_(d) {
  var v = { username: d[0], level: normLevel_(d[2]), departement: d[3], zone: d[4], commune: d[5], label: d[6], active: (d[8] === undefined || d[8] === '' || d[8] === 'OUI') };
  v.titre = accCell_(d, 'Titre');
  if (v.level !== 'admin') v.droits = droitsOfRow_(d);
  return v;
}
function sessionLastMs_(row) { var t = new Date(row[3] || row[2]).getTime(); return isNaN(t) ? 0 : t; }
function createSession_(username) {
  var sh = getOrCreateSheet_(SESSIONS_SHEET_NAME, ['Token', 'Identifiant', 'Créée le', 'Dernière activité']), v = sh.getDataRange().getValues(), now = Date.now();
  for (var i = v.length - 1; i >= 1; i--) if (now - sessionLastMs_(v[i]) > SESSION_IDLE_PURGE_MS) sh.deleteRow(i + 1);
  var token = Utilities.getUuid(), iso = new Date().toISOString();
  sh.appendRow([token, username, iso, iso]);
  return token;
}
function findSession_(token) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SESSIONS_SHEET_NAME);
  if (!sh || !token) return null;
  var v = sh.getDataRange().getValues(), now = Date.now();
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === token) {
      var last = sessionLastMs_(v[i]);
      if (now - last > SESSION_IDLE_PURGE_MS) return null;
      if (now - last > SESSION_TOUCH_MS) { try { sh.getRange(i + 1, 4).setValue(new Date(now).toISOString()); } catch (e) {} }
      return { row: i + 1, username: v[i][1] };
    }
  }
  return null;
}
/** Déconnexion explicite : supprime la session du serveur (le jeton ne vaut plus rien, même s'il a été copié). */
function handleLogout(token) {
  token = String(token || '');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SESSIONS_SHEET_NAME);
  if (!token || !sh) return { ok: true };
  var v = sh.getDataRange().getValues();
  for (var i = v.length - 1; i >= 1; i--) if (v[i][0] === token) sh.deleteRow(i + 1);
  return { ok: true };
}
function loginBloque_(u) { return Number(CacheService.getScriptCache().get('f:' + String(u).slice(0, 100)) || 0) >= 5; }
function loginEchec_(u) { var c = CacheService.getScriptCache(), k = 'f:' + String(u).slice(0, 100); c.put(k, String(Number(c.get(k) || 0) + 1), 900); }
function handleAccountLogin(username, password) {
  if (!username || !password) return { ok: false, error: 'Identifiant et mot de passe requis.' };
  if (loginBloque_(username)) return { ok: false, error: "Trop d'essais. Réessayez dans 15 minutes." };
  var f = findAccountRow_(username);
  if (!f) { loginEchec_(username); return { ok: false, error: 'Identifiant ou mot de passe incorrect.' }; }
  if (f.data[8] === 'NON') return { ok: false, error: 'Ce compte a été désactivé par un administrateur.' };
  // Mot de passe saisi directement dans la feuille « Comptes » (colonne K « MotDePasseInitial ») :
  // vérifié à chaque connexion ; la cellule RESTE visible dans la feuille (modifier la cellule = changer le mot de passe).
  // L'empreinte (hash) est tenue à jour en parallèle.
  var pc = pwdColIndex_(), plain = pc < 0 || f.data[pc] === undefined || f.data[pc] === null ? '' : String(f.data[pc]).trim();
  if (plain) {
    if (String(password).trim() !== plain) { loginEchec_(username); return { ok: false, error: 'Identifiant ou mot de passe incorrect.' }; }
    var sh = accountsSheet_();
    sh.getRange(f.row, 2).setValue(sha256Hex_(String(f.data[0]).trim() + ':' + String(password).trim()));
    f.data[0] = String(f.data[0]).trim();
  } else if (sha256Hex_(String(f.data[0]).trim() + ':' + password) !== f.data[1] && sha256Hex_(String(f.data[0]).trim() + ':' + String(password).trim()) !== f.data[1]) { loginEchec_(username); return { ok: false, error: 'Identifiant ou mot de passe incorrect.' }; }
  return { ok: true, token: createSession_(String(f.data[0]).trim()), account: accountPublicView_(f.data) };
}

/** Colonne nommée de la feuille Comptes (créée à droite si absente et create = true). */
function accColIdx_(header, create) {
  var sh = accountsSheet_(), n = Math.max(sh.getLastColumn(), 1), h = sh.getRange(1, 1, 1, n).getValues()[0];
  for (var i = 0; i < h.length; i++) if (String(h[i]).trim() === header) return i;
  if (!create) return -1;
  sh.getRange(1, n + 1).setValue(header);
  return n;
}
function accCell_(d, header) { var ix = accColIdx_(header, false); return ix < 0 || d[ix] === undefined || d[ix] === null ? '' : String(d[ix]).trim(); }
/** Accès à une tâche : administrateur, ou compte « responsable » à qui l'administrateur a coché cette tâche. Vérifié à chaque appel. */
function requireRight_(token, mod) {
  var s = token ? findSession_(token) : null;
  if (!s) return { ok: false, error: 'Session invalide ou expirée, reconnectez-vous.' };
  var a = findAccountRow_(s.username);
  if (!a || a.data[8] === 'NON') return { ok: false, error: "Ce compte n'est pas actif." };
  var lv = normLevel_(a.data[2]);
  if (lv === 'admin') return { ok: true, acc: a };
  if (lv === 'responsable' && hasDroit_(droitsOfRow_(a.data), mod)) return { ok: true, acc: a };
  return { ok: false, error: "Ce droit ne vous a pas été accordé par l'administrateur." };
}
/* ---------- Code QR personnel d'un compte (v59) ----------
 * Chaque compte non administrateur a une clé secrète (colonne « CleQR », créée automatiquement). Le QR contient un lien
 * de la forme Page.html?k=CLE : le scanner ouvre directement la session du compte, sans saisie. Le mot de passe reste valable.
 * Régénérer la clé (page Comptes) invalide l'ancien QR et ferme les sessions ouvertes. Les administrateurs n'ont pas de QR. */
function newQrKey_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }
function ensureQrKey_(row, data) {
  var ix = accColIdx_('CleQR', true), sh = accountsSheet_(), cur = sh.getRange(row, ix + 1).getValue();
  if (String(cur || '').trim()) return String(cur).trim();
  var k = newQrKey_(); sh.getRange(row, ix + 1).setNumberFormat('@').setValue(k); return k;
}
function handleGetAccountQr(token, username, renew) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  var f = findAccountRow_(username); if (!f) return { ok: false, error: 'Compte introuvable.' };
  if (normLevel_(f.data[2]) === 'admin') return { ok: false, error: "Un compte administrateur se connecte avec son mot de passe (pas de QR)." };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var key;
    if (renew) { var ix = accColIdx_('CleQR', true); key = newQrKey_(); accountsSheet_().getRange(f.row, ix + 1).setNumberFormat('@').setValue(key); invalidateSessionsForUser_(String(f.data[0]).trim()); }
    else key = ensureQrKey_(f.row, f.data);
    return { ok: true, key: key };
  } finally { lock.releaseLock(); }
}
function handleAccountQrLogin(key) {
  key = String(key || '').trim();
  if (!/^[0-9a-f]{64}$/i.test(key)) return { ok: false, error: 'Code QR invalide.' };
  if (loginBloque_('qr')) return { ok: false, error: "Trop d'essais. Réessayez dans 15 minutes." };
  var ix = accColIdx_('CleQR', false), v = accountsSheet_().getDataRange().getValues();
  if (ix > -1) for (var i = 1; i < v.length; i++) {
    if (String(v[i][ix] || '').trim().toLowerCase() !== key.toLowerCase()) continue;
    if (v[i][8] === 'NON') return { ok: false, error: 'Ce compte a été désactivé par un administrateur.' };
    if (normLevel_(v[i][2]) === 'admin') return { ok: false, error: "Un compte administrateur se connecte avec son mot de passe." };
    var u = String(v[i][0]).trim();
    return { ok: true, token: createSession_(u), account: accountPublicView_(v[i]) };
  }
  loginEchec_('qr');
  return { ok: false, error: 'Code QR invalide ou renouvelé : demandez le nouveau QR à l\'administrateur.' };
}
function requireAdminSession_(token) {
  var s = token ? findSession_(token) : null;
  if (!s) return { ok: false, error: 'Session invalide ou expirée, reconnectez-vous.' };
  var a = findAccountRow_(s.username);
  if (!a || normLevel_(a.data[2]) !== 'admin' || a.data[8] === 'NON') return { ok: false, error: 'Réservé au compte administrateur.' };
  return { ok: true, acc: a };
}
/* ---------- Page d'accueil de l'établissement (v58) ----------
 * Contenu éditable par l'administrateur : textes, logo (PNG sans fond), images de la bande défilante, documents à télécharger.
 * Lecture publique (page d'ouverture) ; écriture réservée au compte administrateur.
 * Fichiers découpés en segments (cellules < 50 000 caractères) dans la feuille « Accueil_Medias ». */
var ACC_CFG_SHEET = 'Accueil_Contenu', ACC_MED_SHEET = 'Accueil_Medias';
var ACC_MED_HEADERS = ['Id', 'Type', 'Nom', 'Mime', 'Ordre', 'Taille', 'Segment', 'Total', 'Donnees'];
var ACC_MAX = { logo: 450000, image: 700000, doc: 1300000 };
var ACC_DOC_EXT = ['pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'txt', 'csv', 'png', 'jpg', 'jpeg'];
function accCfgSheet_() { return getOrCreateSheet_(ACC_CFG_SHEET, ['Cle', 'Valeur']); }
function accMedSheet_() { return getOrCreateSheet_(ACC_MED_SHEET, ACC_MED_HEADERS); }
function accText_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, n); }
function accSafeCell_(v) { return String(v).replace(/^[=+\-@\s]+/, ''); }
function handleAccueilGet() {
  var cfg = {}, sh = accCfgSheet_(), n = sh.getLastRow();
  if (n > 1) { sh.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) { if (r[0] === 'config') { try { cfg = JSON.parse(String(r[1])) || {}; } catch (e) { cfg = {}; } } }); }
  var ms = accMedSheet_(), m = ms.getLastRow(), meta = {}, order = [];
  if (m > 1) {
    ms.getRange(2, 1, m - 1, 8).getValues().forEach(function (r) {
      var id = String(r[0]); if (!id) return;
      if (!meta[id]) { meta[id] = { id: id, type: String(r[1]), name: String(r[2]), mime: String(r[3]), order: Number(r[4]) || 0, size: Number(r[5]) || 0, total: Number(r[7]) || 1, got: 0 }; order.push(id); }
      meta[id].got++;
    });
  }
  var meds = order.map(function (id) { return meta[id]; }).filter(function (x) { return x.got === x.total; })
    .map(function (x) { return { id: x.id, type: x.type, name: x.name, mime: x.mime, order: x.order, size: x.size }; })
    .sort(function (a, b) { return a.order - b.order; });
  return { ok: true, config: cfg, medias: meds };
}
function handleAccueilMedia(id) {
  id = String(id || '').replace(/[^a-z0-9]/gi, '');
  if (id.length < 6) return { ok: false, error: 'Fichier introuvable.' };
  var sh = accMedSheet_(), n = sh.getLastRow(); if (n < 2) return { ok: false, error: 'Fichier introuvable.' };
  var ids = sh.getRange(2, 1, n - 1, 1).getValues(), first = -1, last = -1;
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) { if (first < 0) first = i; last = i; }
  if (first < 0) return { ok: false, error: 'Fichier introuvable.' };
  var rows = sh.getRange(first + 2, 1, last - first + 1, 9).getValues().filter(function (r) { return String(r[0]) === id; });
  rows.sort(function (a, b) { return Number(a[6]) - Number(b[6]); });
  var b64 = rows.map(function (r) { return String(r[8]).slice(1); }).join('');
  return { ok: true, name: String(rows[0][2]), mime: String(rows[0][3]), b64: b64 };
}
function handleAccueilSave(token, cfg) {
  var c = requireRight_(token, 'accueil'); if (!c.ok) return c;
  cfg = cfg || {};
  var o = { titre: accText_(cfg.titre, 80), slogan: accText_(cfg.slogan, 160), presentation: accText_(cfg.presentation, 3000), sections: [], legal: [] };
  (cfg.sections || []).slice(0, 12).forEach(function (x) { var a = accText_(x && x.t, 80), b = accText_(x && x.x, 1500); if (a || b) o.sections.push({ t: a, x: b }); });
  (cfg.legal || []).slice(0, 20).forEach(function (x) { var a = accText_(x && x.k, 40), b = accText_(x && x.v, 160); if (a && b) o.legal.push({ k: a, v: b }); });
  var json = JSON.stringify(o); if (json.length > 45000) return { ok: false, error: 'Contenu trop long.' };
  var sh = accCfgSheet_(), n = sh.getLastRow(), row = 0;
  if (n > 1) { var v = sh.getRange(2, 1, n - 1, 1).getValues(); for (var i = 0; i < v.length; i++) if (v[i][0] === 'config') { row = i + 2; break; } }
  if (!row) row = n + 1;
  sh.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([['config', json]]);
  return { ok: true, config: o };
}
function accRemove_(sh, id, type) {
  var n = sh.getLastRow(); if (n < 2) return;
  var v = sh.getRange(2, 1, n - 1, 2).getValues(), rows = [];
  for (var i = 0; i < v.length; i++) if ((id && String(v[i][0]) === id) || (type && String(v[i][1]) === type)) rows.push(i + 2);
  for (var k = rows.length - 1; k >= 0; ) { var end = rows[k], start = end; k--; while (k >= 0 && rows[k] === start - 1) { start = rows[k]; k--; } sh.deleteRows(start, end - start + 1); }
}
function handleAccueilUpload(token, f) {
  var c = requireRight_(token, 'accueil'); if (!c.ok) return c;
  f = f || {};
  var type = ({ logo: 1, image: 1, doc: 1 })[f.type] ? f.type : '';
  if (!type) return { ok: false, error: 'Type de fichier inconnu.' };
  var id = String(f.id || '').replace(/[^a-z0-9]/gi, '').slice(0, 12);
  if (id.length < 6) return { ok: false, error: 'Identifiant invalide.' };
  var idx = Number(f.idx), tot = Number(f.total), size = Number(f.size) || 0, data = String(f.data || '');
  if (!(tot >= 1 && tot <= 60) || !(idx >= 0 && idx < tot)) return { ok: false, error: 'Segment invalide.' };
  if (data.length > 45000 || !/^[A-Za-z0-9+\/=]*$/.test(data)) return { ok: false, error: 'Données invalides.' };
  if (size > ACC_MAX[type]) return { ok: false, error: 'Fichier trop volumineux (maximum ' + Math.round(ACC_MAX[type] / 1000) + ' Ko).' };
  var name = accSafeCell_(accText_(f.name, 120)) || 'fichier', mime = String(f.mime || '');
  if (!/^[\w.+-]+\/[\w.+-]+$/.test(mime)) return { ok: false, error: 'Format non reconnu.' };
  if (type !== 'doc' && !/^image\/(png|jpeg|webp)$/.test(mime)) return { ok: false, error: 'Image PNG, JPEG ou WebP attendue.' };
  if (type === 'doc' && ACC_DOC_EXT.indexOf(String(name.split('.').pop()).toLowerCase()) < 0) return { ok: false, error: 'Type de document non autorisé.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = accMedSheet_();
    if (idx === 0) { if (type === 'logo') accRemove_(sh, null, 'logo'); accRemove_(sh, id, null); }
    var r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, 9).setNumberFormat('@').setValues([[id, type, name, mime, String(Number(f.order) || Date.now()), String(size), String(idx), String(tot), 'D' + data]]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function handleAccueilDelete(token, id) {
  var c = requireRight_(token, 'accueil'); if (!c.ok) return c;
  id = String(id || '').replace(/[^a-z0-9]/gi, ''); if (id.length < 6) return { ok: false, error: 'Identifiant invalide.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { accRemove_(accMedSheet_(), id, null); } finally { lock.releaseLock(); }
  return { ok: true };
}

function accountsSheet_() { return getOrCreateSheet_(ACCOUNTS_SHEET_NAME, ACCOUNTS_HEADERS); }
/** Niveaux de comptes que l'administrateur peut créer ou attribuer depuis la page « Comptes ». */
var ACCOUNT_LEVELS = ['admin', 'national', 'superviseur', 'superviseur_act', 'comptable', 'responsable', 'departement', 'zone', 'commune', 'hopital'];
function isActiveCell_(v) { return v === undefined || v === null || v === '' || String(v).trim().toUpperCase() === 'OUI'; }
function countActiveAdmins_(exceptUsername) {
  var v = accountsSheet_().getDataRange().getValues(), n = 0, ex = String(exceptUsername || '').trim().toLowerCase();
  for (var i = 1; i < v.length; i++) {
    if (!String(v[i][0]).trim() || normLevel_(v[i][2]) !== 'admin' || !isActiveCell_(v[i][8])) continue;
    if (ex && String(v[i][0]).trim().toLowerCase() === ex) continue;
    n++;
  }
  return n;
}
/** Liste COMPLÈTE des comptes (tous niveaux : administrateur, superviseurs, comptables, gestionnaires), actifs ou non.
 *  Le mot de passe n'est jamais renvoyé ; « hasPassword » indique seulement s'il en existe un. */
function handleListAccounts(token) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  var v = accountsSheet_().getDataRange().getValues(), pc = pwdColIndex_(), dix = droitsIdx_(false), out = [], dep = {}, zon = {}, com = {}, hop = {};
  for (var i = 1; i < v.length; i++) {
    var r = v[i]; if (!String(r[0]).trim()) continue;
    var lvl = normLevel_(r[2]);
    out.push({ droits: lvl !== 'admin' ? parseDroits_(dix < 0 ? '' : r[dix]) : null, username: String(r[0]).trim(), level: lvl, levelRaw: String(r[2] || ''), departement: r[3], zone: r[4], commune: r[5], label: r[6], titre: accCell_(r, 'Titre'), hasQr: !!accCell_(r, 'CleQR'), lastModified: r[7] || '', active: isActiveCell_(r[8]), hasPassword: !!(String(r[1] || '').trim() || (pc >= 0 && String(r[pc] || '').trim())) });
    if (r[3]) dep[String(r[3]).trim()] = 1; if (r[4]) zon[String(r[4]).trim()] = 1;
    if (r[5]) { if (lvl === 'hopital') hop[String(r[5]).trim()] = 1; else com[String(r[5]).trim()] = 1; }
  }
  return { ok: true, accounts: out, me: String(c.acc.data[0]).trim(), levels: ACCOUNT_LEVELS, departements: Object.keys(dep).sort(), zones: Object.keys(zon).sort(), communes: Object.keys(com).sort(), hopitaux: Object.keys(hop).sort() };
}
/** Contrôle et normalise les champs d'un compte (niveau, nom affiché, portée géographique). */
function cleanAccountFields_(f, requireLevel) {
  f = f || {}; var o = {}, lvl;
  if (f.level !== undefined || requireLevel) {
    lvl = normLevel_(f.level);
    if (ACCOUNT_LEVELS.indexOf(lvl) < 0) return { error: 'Niveau de compte inconnu.' };
    o.level = lvl;
  }
  if (f.label !== undefined) o.label = cleanName_(f.label);
  if (f.titre !== undefined) o.titre = cleanName_(f.titre);
  ['departement', 'zone', 'commune'].forEach(function (k) { if (f[k] !== undefined) o[k] = cleanName_(f[k]); });
  if (f.droits !== undefined && f.droits !== null) {
    var okAct = {}; activitiesRows_().forEach(function (a) { okAct[a.id] = 1; });
    var mods = (f.droits.mods || []).map(String).filter(function (x, i, a) { return DROITS_MODS.indexOf(x) > -1 && a.indexOf(x) === i; });
    var acts = (f.droits.acts || []).map(String).filter(function (x, i, a) { return (x === '*' || okAct[x]) && a.indexOf(x) === i; });
    if (acts.indexOf('*') > -1) acts = ['*'];
    o.droits = normDroits_({ mods: mods, acts: acts });
  }
  return { fields: o };
}
function needScope_(lvl, o) {
  if (lvl === 'departement' && !strip_(o.departement)) return 'Indiquez le département du gestionnaire.';
  if (lvl === 'zone' && !strip_(o.zone)) return 'Indiquez la zone sanitaire du gestionnaire.';
  if (lvl === 'commune' && !strip_(o.commune)) return 'Indiquez la commune du gestionnaire.';
  if (lvl === 'hopital' && !strip_(o.commune)) return "Indiquez le nom de l'hôpital (tel qu'il apparaît dans le formulaire hôpital).";
  return '';
}
/** Création d'un compte de n'importe quel niveau par l'administrateur. L'hôpital se saisit dans « commune » (comme dans la feuille Comptes). */
function handleCreateAccount(token, fields, password) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  fields = fields || {};
  var username = String(fields.username || '').trim();
  if (!/^[A-Za-z0-9._-]{3,30}$/.test(username)) return { ok: false, error: 'Identifiant : 3 à 30 caractères (lettres, chiffres, point, tiret, souligné), sans espace.' };
  password = String(password || '');
  if (password.trim().length < 8) return { ok: false, error: 'Le mot de passe doit contenir au moins 8 caractères.' };
  var cl = cleanAccountFields_(fields, true); if (cl.error) return { ok: false, error: cl.error };
  var o = cl.fields, lvl = o.level, label = o.label || username;
  var ns = needScope_(lvl, o); if (ns) return { ok: false, error: ns };
  if (lvl === 'responsable') { var nd = needDroits_(o.droits); if (nd) return { ok: false, error: nd }; }
  var isResp = lvl === 'responsable';
  var dep = (isResp || lvl === 'departement' || lvl === 'zone' || lvl === 'commune') ? (o.departement || '') : '';
  var zon = (isResp || lvl === 'zone' || lvl === 'commune') ? (o.zone || '') : '';
  var com = (isResp || lvl === 'commune' || lvl === 'hopital') ? (o.commune || '') : '';
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (findAccountRow_(username)) return { ok: false, error: 'Cet identifiant existe déjà.' };
    var sh = accountsSheet_(), row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 9).setNumberFormat('@').setValues([[username, sha256Hex_(username + ':' + password), lvl, dep, zon, com, label, new Date().toISOString(), 'OUI']]);
    setPlainPwd_(row, password);
    if (o.droits && lvl !== 'admin') sh.getRange(row, droitsIdx_(true) + 1).setNumberFormat('@').setValue(JSON.stringify(o.droits));
    if (o.titre) sh.getRange(row, accColIdx_('Titre', true) + 1).setNumberFormat('@').setValue(o.titre);
    if (lvl !== 'admin') ensureQrKey_(row, null);
    CacheService.getScriptCache().remove('ref');
    return { ok: true, account: { username: username, level: lvl, departement: dep, zone: zon, commune: com, label: label, titre: o.titre || '', hasQr: lvl !== 'admin', active: true, hasPassword: true, droits: lvl !== 'admin' ? (o.droits || null) : null } };
  } finally { lock.releaseLock(); }
}
function handleSetAccountActive(token, username, active) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  var f = findAccountRow_(username); if (!f) return { ok: false, error: 'Compte introuvable.' };
  if (!active) {
    if (String(f.data[0]).trim().toLowerCase() === String(c.acc.data[0]).trim().toLowerCase()) return { ok: false, error: 'Vous ne pouvez pas désactiver votre propre compte connecté.' };
    if (normLevel_(f.data[2]) === 'admin' && countActiveAdmins_(f.data[0]) < 1) return { ok: false, error: "Il doit rester au moins un compte administrateur actif." };
  }
  accountsSheet_().getRange(f.row, 9).setValue(active ? 'OUI' : 'NON');
  if (!active) invalidateSessionsForUser_(String(f.data[0]).trim());
  return { ok: true };
}
function handleUpdateAccount(token, username, fields) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  var f = findAccountRow_(username); if (!f) return { ok: false, error: 'Compte introuvable.' };
  var cl = cleanAccountFields_(fields, false); if (cl.error) return { ok: false, error: cl.error };
  var o = cl.fields, cur = normLevel_(f.data[2]), lvl = o.level || cur, self = String(f.data[0]).trim().toLowerCase() === String(c.acc.data[0]).trim().toLowerCase();
  if (cur === 'admin' && lvl !== 'admin') {
    if (self) return { ok: false, error: 'Vous ne pouvez pas retirer le niveau administrateur à votre propre compte connecté.' };
    if (countActiveAdmins_(f.data[0]) < 1) return { ok: false, error: 'Il doit rester au moins un compte administrateur actif.' };
  }
  var sc = { departement: o.departement !== undefined ? o.departement : f.data[3], zone: o.zone !== undefined ? o.zone : f.data[4], commune: o.commune !== undefined ? o.commune : f.data[5] };
  var ns = needScope_(lvl, sc); if (ns) return { ok: false, error: ns };
  var drNew = null;
  if (lvl === 'responsable') {
    drNew = o.droits || (cur === 'responsable' ? droitsOfRow_(f.data) : null);
    var nd = needDroits_(drNew); if (nd) return { ok: false, error: nd };
  }
  var sh = accountsSheet_();
  if (lvl === 'responsable') sh.getRange(f.row, droitsIdx_(true) + 1).setNumberFormat('@').setValue(JSON.stringify(drNew));
  else if (lvl !== 'admin' && o.droits) sh.getRange(f.row, droitsIdx_(true) + 1).setNumberFormat('@').setValue(JSON.stringify(o.droits));
  else if (cur === 'responsable' || lvl === 'admin') { var dxc = droitsIdx_(false); if (dxc > -1) sh.getRange(f.row, dxc + 1).clearContent(); }
  [['level', 3], ['departement', 4], ['zone', 5], ['commune', 6], ['label', 7]].forEach(function (p) { if (o[p[0]] !== undefined) sh.getRange(f.row, p[1]).setNumberFormat('@').setValue(o[p[0]]); });
  if (o.titre !== undefined) sh.getRange(f.row, accColIdx_('Titre', true) + 1).setNumberFormat('@').setValue(o.titre);
  if (lvl !== 'admin') ensureQrKey_(f.row, null);
  sh.getRange(f.row, 8).setValue(new Date().toISOString());
  if (o.level && o.level !== cur) invalidateSessionsForUser_(String(f.data[0]).trim());
  CacheService.getScriptCache().remove('ref');
  return { ok: true };
}
function handleDeleteAccount(token, username) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  if (String(username || '').trim().toLowerCase() === String(c.acc.data[0]).trim().toLowerCase()) return { ok: false, error: 'Vous ne pouvez pas supprimer votre propre compte connecté.' };
  var f = findAccountRow_(username); if (!f) return { ok: false, error: 'Compte introuvable.' };
  if (normLevel_(f.data[2]) === 'admin' && isActiveCell_(f.data[8]) && countActiveAdmins_(f.data[0]) < 1) return { ok: false, error: "Il doit rester au moins un compte administrateur actif." };
  invalidateSessionsForUser_(String(f.data[0]).trim());
  accountsSheet_().deleteRow(f.row);
  CacheService.getScriptCache().remove('ref');
  return { ok: true };
}
/** Nouveau mot de passe pour un compte de n'importe quel niveau (sauf le sien : utiliser « changer mon mot de passe »). */
function handleSetAccountPassword(token, username, password) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  if (String(password || '').trim().length < 8) return { ok: false, error: 'Le mot de passe doit contenir au moins 8 caractères.' };
  var f = findAccountRow_(username); if (!f) return { ok: false, error: 'Compte introuvable.' };
  var u = String(f.data[0]).trim();
  if (u.toLowerCase() === String(c.acc.data[0]).trim().toLowerCase()) return { ok: false, error: 'Pour votre propre compte, utilisez « Mon mot de passe » en bas de la page Comptes.' };
  var sh = accountsSheet_(); sh.getRange(f.row, 2).setValue(sha256Hex_(u + ':' + password)); setPlainPwd_(f.row, password); sh.getRange(f.row, 8).setValue(new Date().toISOString());
  invalidateSessionsForUser_(u);
  return { ok: true };
}
function handleChangePassword(token, oldPassword, newPassword) {
  var s = token ? findSession_(token) : null;
  if (!s) return { ok: false, error: 'Session invalide ou expirée, reconnectez-vous.' };
  if (!newPassword || String(newPassword).length < 8) return { ok: false, error: 'Le nouveau mot de passe doit contenir au moins 8 caractères.' };
  var f = findAccountRow_(s.username); if (!f) return { ok: false, error: 'Compte introuvable.' };
  var _pc = pwdColIndex_(), _pl = _pc < 0 || f.data[_pc] == null ? '' : String(f.data[_pc]).trim();
  if (_pl ? String(oldPassword).trim() !== _pl : sha256Hex_(s.username + ':' + oldPassword) !== f.data[1]) return { ok: false, error: 'Ancien mot de passe incorrect.' };
  var sh = accountsSheet_();
  sh.getRange(f.row, 2).setValue(sha256Hex_(s.username + ':' + newPassword));
  setPlainPwd_(f.row, newPassword);
  sh.getRange(f.row, 8).setValue(new Date().toISOString());
  return { ok: true };
}
function invalidateSessionsForUser_(username) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SESSIONS_SHEET_NAME), v = sh.getDataRange().getValues();
  for (var i = v.length - 1; i >= 1; i--) if (v[i][1] === username) sh.deleteRow(i + 1);
}
function handleChangeUsername(token, currentPassword, newUsername) {
  var s = token ? findSession_(token) : null;
  if (!s) return { ok: false, error: 'Session invalide ou expirée, reconnectez-vous.' };
  var f = findAccountRow_(s.username); if (!f) return { ok: false, error: 'Compte introuvable.' };
  var _pc2 = pwdColIndex_(), _pl2 = _pc2 < 0 || f.data[_pc2] == null ? '' : String(f.data[_pc2]).trim();
  if (_pl2 ? String(currentPassword).trim() !== _pl2 : sha256Hex_(s.username + ':' + currentPassword) !== f.data[1]) return { ok: false, error: 'Mot de passe incorrect.' };
  newUsername = (newUsername || '').toString().trim();
  if (!newUsername) return { ok: false, error: 'Identifiant vide.' };
  if (newUsername === s.username) return { ok: false, error: "C'est déjà votre identifiant actuel." };
  if (findAccountRow_(newUsername)) return { ok: false, error: 'Cet identifiant est déjà utilisé par un autre compte.' };
  var sh = accountsSheet_();
  sh.getRange(f.row, 1).setValue(newUsername);
  sh.getRange(f.row, 2).setValue(sha256Hex_(newUsername + ':' + currentPassword));
  setPlainPwd_(f.row, currentPassword);
  sh.getRange(f.row, 8).setValue(new Date().toISOString());
  invalidateSessionsForUser_(s.username);
  var d = f.data.slice(); d[0] = newUsername;
  return { ok: true, token: createSession_(newUsername), account: accountPublicView_(d) };
}

/* ---------- Codes QR enquêteurs ---------- */
function findQrRow_(role) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(QRTOKENS_SHEET_NAME);
  if (!sh) return null;
  var v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === role) return { row: i + 1, token: v[i][1] };
  return null;
}
function qrTokenValid_(token, roles) {
  token = (token || '').toString().trim();
  if (!token) return false;
  var levels = {};
  for (var i = 0; i < roles.length; i++) {
    var r = findQrRow_(roles[i]); if (r && String(r.token).trim() === token) return true;
    if (roles[i] === 'enqueteur') levels.zone = 1; else if (roles[i] === 'enqueteur_hopital') levels.hopital = 1;
  }
  if (accessCodesRows_().some(function (c) { return levels[c.level] && c.active && c.code === token; })) return true;
  var a = activityByCode_(token);
  return !!(a && levels[a.level]);
}
function handleGetQrToken(sessionToken, role) {
  var c = requireRight_(sessionToken, 'codes'); if (!c.ok) return c;
  if (QR_ROLES.indexOf(role) === -1) return { ok: false, error: 'Rôle inconnu.' };
  var r = findQrRow_(role);
  if (r) return { ok: true, token: r.token };
  var t = Utilities.getUuid();
  getOrCreateSheet_(QRTOKENS_SHEET_NAME, ['Rôle', 'Token', 'GénéréLe']).appendRow([role, t, new Date().toISOString()]);
  return { ok: true, token: t };
}
function setQr_(role, code) {
  var sh = getOrCreateSheet_(QRTOKENS_SHEET_NAME, ['Rôle', 'Token', 'GénéréLe']), r = findQrRow_(role);
  if (r) { sh.getRange(r.row, 2).setNumberFormat('@').setValue(code); sh.getRange(r.row, 3).setValue(new Date().toISOString()); }
  else { sh.appendRow([role, code, new Date().toISOString()]); sh.getRange(sh.getLastRow(), 2).setNumberFormat('@').setValue(code); }
}
function handleRefreshQrToken(sessionToken, role) {
  var c = requireRight_(sessionToken, 'codes'); if (!c.ok) return c;
  if (QR_ROLES.indexOf(role) === -1) return { ok: false, error: 'Rôle inconnu.' };
  var t = Utilities.getUuid(); setQr_(role, t);
  return { ok: true, token: t };
}
function handleSetQrCode(sessionToken, role, code) {
  var c = requireRight_(sessionToken, 'codes'); if (!c.ok) return c;
  if (QR_ROLES.indexOf(role) === -1) return { ok: false, error: 'Rôle inconnu.' };
  code = (code || '').toString().trim();
  if (!code) return { ok: false, error: 'Code vide ou non reconnu.' };
  setQr_(role, code);
  return { ok: true, token: code };
}
function handleMatchQrCode(rawText) {
  rawText = (rawText || '').toString().trim();
  if (!rawText) return { ok: false, error: 'QR code vide.' };
  var cand = rawText, q = rawText.indexOf('?');
  if (rawText.indexOf('http') === 0 && q !== -1) {
    rawText.substring(q + 1).split('#')[0].split('&').forEach(function (p) {
      var kv = p.split('=');
      if (kv[0] === 'code' || kv[0] === 't') cand = decodeURIComponent(kv.slice(1).join('='));
    });
  }
  cand = String(cand).trim();
  for (var i = 0; i < QR_ROLES.length; i++) {
    var r = findQrRow_(QR_ROLES[i]);
    if (r && String(r.token).trim() === cand) {
      var lv = QR_ROLES[i] === 'enqueteur_hopital' ? 'hopital' : QR_ROLES[i] === 'enqueteur' ? 'zone' : '';
      return { ok: true, role: QR_ROLES[i], level: lv, label: lv === 'hopital' ? 'Tous les hôpitaux' : lv === 'zone' ? 'Toutes les zones sanitaires' : '' };
    }
  }
  var rows = accessCodesRows_();
  for (var j = 0; j < rows.length; j++) {
    if (rows[j].code === cand && rows[j].active) return { ok: true, role: rows[j].level === 'hopital' ? 'enqueteur_hopital' : 'enqueteur', level: rows[j].level, label: rows[j].name };
  }
  var acts = activitiesRows_(), up = cand.toUpperCase(), today = day_(new Date());
  for (var k = 0; k < acts.length; k++) {
    var a = acts[k]; if (a.code.toUpperCase() !== up) continue;
    if (!a.active) return { ok: false, error: "Cette activité est désactivée. Demandez à l'administrateur." };
    if (a.fin && today > a.fin) return { ok: false, error: "Cette activité est terminée (fin le " + a.fin + ")." };
    return { ok: true, role: a.level === 'hopital' ? 'enqueteur_hopital' : 'enqueteur', level: a.level, label: a.name + (a.cible ? ' — ' + a.cible : ''), activity: activityPublic_(a) };
  }
  return { ok: false, error: "Ce code ne correspond à aucune cible active." };
}

/* ---------- Codes d'accès par zone sanitaire / par hôpital ---------- */
var CODES_SHEET_NAME = 'CodesAcces', CODES_HEADERS = ['Niveau', 'Nom', 'Code', 'GénéréLe', 'Actif'];
function codesSheet_() { return getOrCreateSheet_(CODES_SHEET_NAME, CODES_HEADERS); }
function accessCodesRows_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CODES_SHEET_NAME);
  if (!sh) return [];
  var v = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) if (v[i][0] && v[i][2] !== '') out.push({ row: i + 1, level: String(v[i][0]), name: String(v[i][1]), code: String(v[i][2]).trim(), active: v[i][4] !== 'NON' });
  return out;
}
function levelRole_(level) { return level === 'hopital' ? 'enqueteur_hopital' : 'enqueteur'; }
function codeEnUsage_(code, exceptRow, exceptRole, exceptActRow) {
  code = String(code).trim();
  if (activitiesRows_().some(function (a) { return a.code.toUpperCase() === code.toUpperCase() && a.row !== exceptActRow; })) return true;
  var general = QR_ROLES.some(function (r) { var q = findQrRow_(r); return r !== exceptRole && q && String(q.token).trim() === code; });
  return general || accessCodesRows_().some(function (r) { return r.code === code && r.row !== exceptRow; });
}
function handleListAccessCodes(token) {
  var c = requireRight_(token, 'codes'); if (!c.ok) return c;
  ensureQrRoles(); codesSheet_();
  var items = [];
  [['zone', 'enqueteur'], ['hopital', 'enqueteur_hopital']].forEach(function (p) {
    var r = findQrRow_(p[1]); items.push({ level: p[0], name: '', general: true, code: String(r.token), active: true });
  });
  accessCodesRows_().forEach(function (r) { items.push({ level: r.level, name: r.name, general: false, code: r.code, active: r.active }); });
  var zones = {}, sh = accountsSheet_();
  if (sh) { var v = sh.getDataRange().getValues(); for (var i = 1; i < v.length; i++) if (v[i][4]) zones[String(v[i][4])] = 1; }
  return { ok: true, codes: items, zones: Object.keys(zones).sort() };
}
/** Crée ou modifie un code. name vide = code général du niveau. code vide = code généré automatiquement. */
function handleSaveAccessCode(token, level, name, code) {
  var c = requireRight_(token, 'codes'); if (!c.ok) return c;
  if (level !== 'zone' && level !== 'hopital') return { ok: false, error: 'Niveau inconnu.' };
  name = String(name || '').trim().slice(0, 80); code = String(code || '').trim();
  if (code && code.length < 4) return { ok: false, error: 'Code trop court (4 caractères minimum).' };
  if (!name) {
    var role = levelRole_(level);
    if (!code) code = Utilities.getUuid();
    if (codeEnUsage_(code, 0, role)) return { ok: false, error: 'Ce code est déjà utilisé ailleurs.' };
    setQr_(role, code); return { ok: true, code: code };
  }
  var ex = null;
  accessCodesRows_().forEach(function (r) { if (r.level === level && r.name.toLowerCase() === name.toLowerCase()) ex = r; });
  if (!code) { do { code = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase(); } while (codeEnUsage_(code, ex ? ex.row : 0, '')); }
  else if (codeEnUsage_(code, ex ? ex.row : 0, '')) return { ok: false, error: 'Ce code est déjà utilisé ailleurs.' };
  var sh = codesSheet_(), row = ex ? ex.row : sh.getLastRow() + 1, now = new Date().toISOString();
  sh.getRange(row, 1, 1, 5).setNumberFormat('@').setValues([[level, ex ? ex.name : name, code, now, ex ? (ex.active ? 'OUI' : 'NON') : 'OUI']]);
  return { ok: true, code: code };
}
function findSpecificCode_(level, name) {
  var f = null; name = String(name || '').trim().toLowerCase();
  accessCodesRows_().forEach(function (r) { if (r.level === level && r.name.toLowerCase() === name) f = r; });
  return f;
}
function handleSetAccessCodeActive(token, level, name, active) {
  var c = requireRight_(token, 'codes'); if (!c.ok) return c;
  var f = findSpecificCode_(level, name); if (!f) return { ok: false, error: 'Code introuvable.' };
  codesSheet_().getRange(f.row, 5).setNumberFormat('@').setValue(active ? 'OUI' : 'NON');
  return { ok: true };
}
function handleDeleteAccessCode(token, level, name) {
  var c = requireRight_(token, 'codes'); if (!c.ok) return c;
  var f = findSpecificCode_(level, name); if (!f) return { ok: false, error: 'Code introuvable.' };
  codesSheet_().deleteRow(f.row);
  return { ok: true };
}

/* ---------- Activités : un code QR par activité ---------- */
var ACT_SHEET_NAME = 'Activites', ACT_COL = 'Activité', ACT_ID_COL = 'IdActivité';
var ACT_HEADERS = ['ID', 'Activité', 'Niveau', 'Cible', 'Formulaires', 'Communes', 'Début', 'Fin', 'Code', 'Actif', 'Créée le', 'NumMin', 'NumMax'];
var ACT_FORMS = { zone: ['usagers', 'cogecs'], hopital: ['usagers', 'communaute'] };
var FORM_KEY_ = { submitUsagers: 'usagers', submitCogecs: 'cogecs', submitUsagersHopital: 'usagers', submitCommunauteHopital: 'communaute' };
var ACT_GRACE_DAYS = 1; // les réponses d'un enquêteur hors connexion restent acceptées 1 jour après la fin
function actSheet_() {
  var sh = getOrCreateSheet_(ACT_SHEET_NAME, ACT_HEADERS), n = ACT_HEADERS.length;   // v71 : colonnes NumMin / NumMax ajoutées aux anciennes feuilles
  if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
  if (String(sh.getRange(1, n).getValue()).trim() !== ACT_HEADERS[n - 1]) sh.getRange(1, n - 1, 1, 2).setValues([[ACT_HEADERS[n - 2], ACT_HEADERS[n - 1]]]);
  return sh;
}
function csvList_(v) { return String(v || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean); }
function activitiesRows_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACT_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0] || v[i][8] === '') continue;
    out.push({ row: i + 1, id: String(v[i][0]), name: String(v[i][1]), level: String(v[i][2]), cible: String(v[i][3] || ''), forms: csvList_(v[i][4]), communes: [], debut: day_(v[i][6]), fin: day_(v[i][7]), code: String(v[i][8]).trim(), active: v[i][9] !== 'NON', numMin: parseInt(v[i][11], 10) || 0, numMax: parseInt(v[i][12], 10) || 0 });
  }
  return out;
}
function dayPlus_(s, n) {
  var m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})$/); if (!m) return s;
  return Utilities.formatDate(new Date(+m[1], +m[2] - 1, +m[3] + n, 12, 0, 0), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
/** Activité active correspondant au code, dans sa période (la fin est prolongée de ACT_GRACE_DAYS jour pour l'envoi). */
function activityByCode_(code) {
  code = String(code || '').trim().toUpperCase(); if (!code) return null;
  var today = day_(new Date()), f = null;
  activitiesRows_().forEach(function (a) {
    if (a.code.toUpperCase() !== code || !a.active) return;
    // Avant la date de début, le code fonctionne (connexion, inscription, ouverture des formulaires) ; seul l'envoi des réponses est refusé (voir doPost).
    if (a.fin && today > dayPlus_(a.fin, ACT_GRACE_DAYS)) return;
    f = a;
  });
  return f;
}
function activityPublic_(a) { return { id: a.id, name: a.name, level: a.level, cible: a.cible, forms: a.forms, communes: a.communes, debut: a.debut, fin: a.fin, numMin: a.numMin || 0, numMax: a.numMax || 0, avant: !!(a.debut && day_(new Date()) < a.debut) }; }
function handleListActivities(token) {
  var c = requireRight_(token, 'codes'); if (!c.ok) return c;
  actSheet_();
  var zones = {}, sh = accountsSheet_();
  if (sh) { var v = sh.getDataRange().getValues(); for (var i = 1; i < v.length; i++) if (v[i][4]) zones[String(v[i][4])] = 1; }
  return { ok: true, activities: activitiesRows_().map(function (a) { var p = activityPublic_(a); p.code = a.code; p.active = a.active; return p; }), zones: Object.keys(zones).sort() };
}
/** Crée (sans id) ou modifie (avec id) une activité. renew = true : nouveau code. */
function handleSaveActivity(token, p) {
  var c = requireRight_(token, 'codes'); if (!c.ok) return c;
  p = p || {};
  var name = String(p.name || '').trim().slice(0, 80), level = p.level, cible = String(p.cible || '').trim().slice(0, 80);
  if (!name) return { ok: false, error: "Indiquez le nom de l'activité." };
  if (level !== 'zone' && level !== 'hopital') return { ok: false, error: 'Niveau inconnu.' };
  var okForms = ACT_FORMS[level], forms = (p.forms || []).filter(function (f) { return okForms.indexOf(f) > -1; });
  var communes = []; // les activités ne sont plus restreintes à des communes
  var rx = /^\d{4}-\d{2}-\d{2}$/, debut = String(p.debut || ''), fin = String(p.fin || '');
  if ((debut && !rx.test(debut)) || (fin && !rx.test(fin))) return { ok: false, error: 'Date invalide.' };
  if (debut && fin && fin < debut) return { ok: false, error: 'La date de fin précède la date de début.' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ex = null; activitiesRows_().forEach(function (a) { if (p.id && a.id === p.id) ex = a; });
    if (p.id && !ex) return { ok: false, error: 'Activité introuvable.' };
    // v71 : plage des numéros d'enquêteurs attendus (ex. 1 à 20) ; non transmise = inchangée, vide = pas de plage
    var nMin = (p.numMin === undefined || p.numMin === null) ? (ex ? ex.numMin : 0) : (parseInt(p.numMin, 10) || 0);
    var nMax = (p.numMax === undefined || p.numMax === null) ? (ex ? ex.numMax : 0) : (parseInt(p.numMax, 10) || 0);
    if (nMax && !nMin) nMin = 1;   // v77 : « nombre d'enquêteurs » = numéros 1 à N
    if (nMin || nMax) { if (!(nMin >= 1 && nMax >= nMin && nMax <= 500)) return { ok: false, error: 'Plage de numéros invalide : début à partir de 1, fin supérieure ou égale au début (500 au maximum).' }; }
    var code = ex ? ex.code : '';
    if (!code || p.renew) { do { code = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase(); } while (codeEnUsage_(code, 0, '', ex ? ex.row : 0)); }
    var sh = actSheet_(), row = ex ? ex.row : sh.getLastRow() + 1;
    var active = ex ? (ex.active ? 'OUI' : 'NON') : 'OUI';
    sh.getRange(row, 1, 1, ACT_HEADERS.length).setNumberFormat('@').setValues([[ex ? ex.id : 'A' + Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase(), name, level, cible, forms.join(','), communes.join(','), debut, fin, code, active, new Date().toISOString(), nMin || '', nMax || '']]);
    return { ok: true, code: code };
  } finally { lock.releaseLock(); }
}
function handleSetActivityActive(token, id, active) {
  var c = requireRight_(token, 'codes'); if (!c.ok) return c;
  var f = null; activitiesRows_().forEach(function (a) { if (a.id === id) f = a; });
  if (!f) return { ok: false, error: 'Activité introuvable.' };
  actSheet_().getRange(f.row, 10).setNumberFormat('@').setValue(active ? 'OUI' : 'NON');
  return { ok: true };
}
function handleDeleteActivity(token, id) {
  var c = requireRight_(token, 'codes'); if (!c.ok) return c;
  var f = null; activitiesRows_().forEach(function (a) { if (a.id === id) f = a; });
  if (!f) return { ok: false, error: 'Activité introuvable.' };
  actSheet_().deleteRow(f.row);
  return { ok: true };
}

/* ---------- Filtrage serveur selon la portée du compte ---------- */
function referentiel_() {
  var cache = CacheService.getScriptCache(), k = cache.get('ref');
  if (k) return JSON.parse(k);
  var v = accountsSheet_().getDataRange().getValues(), r = {};
  for (var i = 1; i < v.length; i++) if (normLevel_(v[i][2]) === 'commune' && v[i][5]) r[String(v[i][5]).trim()] = { departement: v[i][3], zone: v[i][4] };
  cache.put('ref', JSON.stringify(r), 60);
  return r;
}
var STRUCTURE_COMMUNE = {"CS Agbokpa": "Abomey", "CS Detohou": "Abomey", "CS Tangandji": "Abomey", "CS Djegbe (Abomey)": "Abomey", "CS Hounli": "Abomey", "CS Sehoun": "Abomey", "CS Adandokpodji": "Abomey", "CS Vidole": "Abomey", "CS Zounzonme": "Abomey", "CS Adanhondjigon": "Agbangnizoun", "CS Adingnigon": "Agbangnizoun", "CS Agbangnizoun": "Agbangnizoun", "CS Kinta": "Agbangnizoun", "CS Akodébakou": "Agbangnizoun", "MI Sinwe-Kpota": "Agbangnizoun", "CS Lissazounme": "Agbangnizoun", "CS Dovota": "Agbangnizoun", "CS Sahè": "Agbangnizoun", "CS Sinwe": "Agbangnizoun", "CS Tanve": "Agbangnizoun", "CS Kpoto": "Agbangnizoun", "CS Agondji": "Djidja", "CS Agouna": "Djidja", "CS Dan": "Djidja", "CS Djidja": "Djidja", "CS Dohouime": "Djidja", "CS Gobaix": "Djidja", "CS Outo": "Djidja", "CS Lobeta": "Djidja", "CS Monsourou": "Djidja", "CS Mougnon": "Djidja", "CS Oumgbega": "Djidja", "CS Saloudji": "Djidja", "CS Setto": "Djidja", "CS Ayogbé": "Djidja", "CS Sodohomè": "Bohicon", "CS Saclo": "Bohicon", "CS Gnidjazoun": "Bohicon", "CS Bohicon 2": "Bohicon", "Cs Lissèzoun": "Bohicon", "CS Ouassaho": "Bohicon", "CS Bohicon 1": "Bohicon", "CS Passagon": "Bohicon", "CS Avogbanna": "Bohicon", "CS Agongointo": "Bohicon", "CS Adjinagon": "Za-Kpota", "CS Za-kpota": "Za-Kpota", "CS Allahé": "Za-Kpota", "MI Za-Hla": "Za-Kpota", "CS Za-Tanta": "Za-Kpota", "CS Kpakpamè": "Za-Kpota", "CS Kpozoun": "Za-Kpota", "CS Houngomè": "Za-Kpota", "CS Assanlin": "Za-Kpota", "CS kpolokoué": "Za-Kpota", "CS zounzounmè": "Za-Kpota", "CS Tindji": "Za-Kpota", "CS Deme": "Zogbodomey", "CS Koussoukpa": "Zogbodomey", "CS Kpokissa": "Zogbodomey", "CS Massi": "Zogbodomey", "CS Cana 2": "Zogbodomey", "CS Zogbodome": "Zogbodomey", "MI Zoungbo-Bogon": "Zogbodomey", "CS Tanwé hessou": "Zogbodomey", "CS Akiza": "Zogbodomey", "CS Avlamè": "Zogbodomey", "CS Domè": "Zogbodomey", "CS Zoukou": "Zogbodomey", "CS Houin-Hounso": "Covè", "CS Covè": "Covè", "CS Lainta Cogbé": "Covè", "CS Naogon": "Covè", "CS Agonlin-Houegbo": "Zagnanado", "CS Baname": "Zagnanado", "CS Zakoumado": "Zagnanado", "MI Gossoé": "Zagnanado", "CS Don-Tan": "Zagnanado", "CS Dovi-Dove": "Zagnanado", "MI Dovi Zounnou": "Zagnanado", "CS Kpedekpo": "Zagnanado", "CS Zagnannado": "Zagnanado", "CS Dasso": "Ouinhi", "CS Ouinhi": "Ouinhi", "CS Aïzè": "Ouinhi", "CS Sagon": "Ouinhi", "MI Houédja": "Ouinhi", "MI Tévêdji": "Ouinhi", "CS Tohoues": "Ouinhi", "MI Akassa": "Ouinhi"};
/** Communes des 3 zones sanitaires connues (repli quand la feuille Comptes ne contient pas de compte « commune » pour la commune). Département : Zou. */
var COMMUNE_ZS_DEFAUT = { 'abomey': 'daa', 'agbangnizoun': 'daa', 'djidja': 'daa', 'bohicon': 'zoboza', 'za kpota': 'zoboza', 'zogbodomey': 'zoboza', 'cove': 'cozo', 'zagnanado': 'cozo', 'ouinhi': 'cozo' };
function zsIdOfZone_(z) {
  var k = strip_(z).replace(/ /g, '');
  if (/djidja|agbangnizoun|^daa$/.test(k)) return 'daa';
  if (/zoboza|zogbodomey|bohicon|zakpota/.test(k)) return 'zoboza';
  if (/cozo|zagnanado|ouinhi|cove/.test(k)) return 'cozo';
  return '';
}
function communeInScope_(label, account) {
  var lvl = account.level;
  if (lvl === 'admin' || lvl === 'national' || lvl === 'superviseur') return true;
  var lk = strip_(label);
  if (lk === '') return false;
  if (lvl === 'commune') return lk === strip_(account.commune);
  if (lvl !== 'departement' && lvl !== 'zone') return false;
  var ref = referentiel_(), info = ref[label];
  if (!info) { var ks = Object.keys(ref); for (var i = 0; i < ks.length; i++) if (strip_(ks[i]) === lk) { info = ref[ks[i]]; break; } }
  if (lvl === 'departement') {
    var dk = strip_(account.departement);
    if (dk === '') return false;
    if (info && strip_(info.departement) === dk) return true;
    return !!COMMUNE_ZS_DEFAUT[lk] && dk === 'zou';
  }
  var zk = zoneKey_(account.zone);
  if (zk === '') return false;
  if (info && zoneKey_(info.zone) === zk) return true;
  var zid = zsIdOfZone_(account.zone);
  return !!zid && COMMUNE_ZS_DEFAUT[lk] === zid;
}
function structureInScope_(label, account) { var c = STRUCTURE_COMMUNE[label]; return c ? communeInScope_(c, account) : false; }
function recomputeTotal_(rows) {
  var count = 0, w = 0, wn = 0;
  rows.forEach(function (r) { count += r.count; if (typeof r.avgScore === 'number') { w += r.avgScore * r.count; wn += r.count; } });
  return { count: count, avgScore: wn > 0 ? Math.min(100, Math.round((w / wn) * 10) / 10) : null };
}
function applyScopeToResult_(result, account) {
  var lvl = account.level;
  if (lvl === 'admin' || lvl === 'national' || lvl === 'superviseur') return result;
  var cibles = ['usagers', 'personnels', 'cogecs'];
  cibles.forEach(function (c) {
    if (result[c].byCommune) result[c].byCommune = result[c].byCommune.filter(function (r) { return communeInScope_(r.label, account); });
    if (result[c].byStructure) result[c].byStructure = result[c].byStructure.filter(function (r) { return structureInScope_(r.label, account); });
    if (result[c].byEnqueteur) result[c].byEnqueteur = [];
    var cr = result.communeReport[c]; Object.keys(cr.byCommune || {}).forEach(function (k) { if (!communeInScope_(k, account)) delete cr.byCommune[k]; });
    var sr = result.structureReport[c]; Object.keys(sr.byStructure || {}).forEach(function (k) { if (!structureInScope_(k, account)) delete sr.byStructure[k]; });
  });
  result.global.byCommune = result.global.byCommune.filter(function (r) { return communeInScope_(r.label, account); });
  var tU = recomputeTotal_(result.usagers.byCommune), tP = recomputeTotal_(result.personnels.byCommune), tC = recomputeTotal_(result.cogecs.byCommune);
  result.global.byCible = [{ label: "Usagers", count: tU.count, avgScore: tU.avgScore }, { label: "Personnel soignant", count: tP.count, avgScore: tP.avgScore }, { label: "COGECS", count: tC.count, avgScore: tC.avgScore }];
  result.counts = { usagers: tU.count, personnels: tP.count, cogecs: tC.count, total: tU.count + tP.count + tC.count };
  result.enqueteurReport = { usagers: { categories: [], byEnqueteur: {} }, cogecs: { categories: [], byEnqueteur: {} } };
  Object.keys(result.gpsByDay).forEach(function (day) { result.gpsByDay[day] = result.gpsByDay[day].filter(function (p) { return p.commune && communeInScope_(p.commune, account); }); });
  return result;
}

/** À exécuter si vous ne connaissez pas (ou plus) le mot de passe du compte « admin » :
 *  crée un nouveau mot de passe, affiché UNE SEULE FOIS dans Affichage > Journaux. */
function reinitialiserMotDePasseAdmin() {
  var pwd = Utilities.getUuid().replace(/-/g, '').slice(0, 10), f = findAccountRow_('admin');
  var sh = getOrCreateSheet_(ACCOUNTS_SHEET_NAME, ['Identifiant', 'Hash', 'Niveau', 'Département', 'Zone Sanitaire', 'Commune', 'Libellé', 'DernièreModification', 'Actif']);
  if (!f) { sh.appendRow(['admin', sha256Hex_('admin:' + pwd), 'admin', '', '', '', 'Administrateur', '', 'OUI']); setPlainPwd_(sh.getLastRow(), pwd); }
  else { sh.getRange(f.row, 2).setValue(sha256Hex_('admin:' + pwd)); sh.getRange(f.row, 3).setValue('admin'); sh.getRange(f.row, 9).setValue('OUI'); setPlainPwd_(f.row, pwd); }
  Logger.log('Identifiant : admin — Nouveau mot de passe : ' + pwd);
}

/* ====================================================================
 * PÉRIODES DE COLLECTE, DONNÉES HÔPITAUX, ÉVOLUTION
 * ==================================================================== */
var PERIODS_SHEET_NAME = 'Periodes', PERIODS_HEADERS = ['Id', 'Libellé', 'Début', 'Fin', 'Actif'];
var DATE_COLUMN = 'DateEnvoi', START_COL = 'Début saisie', END_COL = 'Fin saisie', DEV_COL = 'Appareil'; // heures de début et de fin du questionnaire (ISO), utilisées pour valider
var HOSP_CFG = {"usagers":{"sheet":SHEET_USAGERS_H,"hosp":"fs","zone":"zone","dept":"dept","cats":[{"n":"Accessibilité et orientation","items":[{"c":"Comment_avez_vous_tr_acc_der_l_h_pital_","l":"yh7ka41"},{"c":"Avez_vous_rencontr_re_v_hicule_ou_moto_","l":"vv2mg93"},{"c":"L_acc_s_aux_b_timent_mobilit_r_duite_","l":"do9ex82"},{"c":"Une_fois_l_int_rie_neaux_d_orientation_","l":"fx3yw25"},{"c":"La_propret_et_le_co_ils_au_rendez_vous_","l":"lr9zr25"},{"c":"Avez_vous_des_diffic_au_sein_de_l_h_pital","l":"tt7uf73","i":1}]},{"n":"Accueil et temps d'attente","items":[{"c":"A1","l":"tt3jk83"},{"c":"A2","l":"xc4ty77"},{"c":"A3","l":"qg8km11"},{"c":"A3a","l":"xc4ty77"},{"c":"A4","l":"qg8km11"},{"c":"A4a","l":"xc4ty77"},{"c":"A5","l":"or5hc40"},{"c":"A5a","l":"xc4ty77"},{"c":"A6","l":"qg8km11"},{"c":"A6a","l":"xc4ty77"}]},{"n":"Consultation, écoute et soins","items":[{"c":"C1","l":"lr1fn01"},{"c":"C2","l":"aq4ny65"},{"c":"D1","l":"et8pq06"},{"c":"D2","l":"xe8kz81","i":1},{"c":"E1","l":"xe8kz81"},{"c":"B1","l":"ft6fb55"},{"c":"B2","l":"xa3sf70"},{"c":"B3","l":"hj0ae68"},{"c":"E2","l":"nb71g36"},{"c":"E3","l":"lr1fn01"},{"c":"E4","l":"zj4kh59"},{"c":"A7","l":"hn23q50"},{"c":"A8","l":"el7ir34","i":1},{"c":"C4","l":"qm6xj64"},{"c":"C5","l":"to23d11"}]},{"n":"Médicaments et coûts","items":[{"c":"G1","l":"fr7fs28"},{"c":"G2","l":"fr7fs28"},{"c":"F1","l":"vj2kq12"},{"c":"F2","l":"vj2kq12"},{"c":"F3","l":"vj2kq12"},{"c":"C3","l":"yg8fo88"}]},{"n":"Droits du patient et plaintes","items":[{"c":"Avant_qu_une_d_cisio_vous_t_consult_e_","l":"dm08z48"},{"c":"Avez_vous_pu_exprime_les_soins_propos_s_","l":"oi06h09"},{"c":"Si_oui_votre_d_cisi_ression_ni_jugement_","l":"ac7oc61"},{"c":"Lors_de_votre_prise_en_charge_","l":"ft8yj05"},{"c":"Si_oui_cette_person_essionnels_de_sant_","l":"oe7lp13"},{"c":"Lors_de_votre_prise_en_charge","l":"oy6qx24"},{"c":"Lors_de_votre_prise_en_charge__001","l":"vn2fi03"}]},{"n":"Hygiène et conditions de séjour","items":[{"c":"H1","l":"ky86z20"},{"c":"H2","l":"wc9ng48"},{"c":"H3","l":"bm4ts82"},{"c":"H4","l":"zo1if20"},{"c":"H5","l":"my43j02"},{"c":"H6","l":"to4qf61"},{"c":"H7","l":"tg9gh34"},{"c":"C6","l":"bm2eu92"},{"c":"H8","l":"kx3na73"}]},{"n":"Pratiques parallèles et rançonnement","items":[{"c":"AA1","l":"si4fc54","i":1},{"c":"AA2","l":"st7nh97","i":1},{"c":"AA3","l":"uf3af06","i":1},{"c":"AA4","l":"nd9id61"}]},{"n":"Fidélité et recommandation","items":[{"c":"I1","l":"di0gd12"},{"c":"I2","l":"co65e31"}]}]},"personnel":{"sheet":SHEET_PERSONNELS_H,"hosp":"fs","zone":"zs","dept":"dept","cats":[{"n":"Conditions et organisation du travail","items":[{"c":"Q1","l":"dt1jh61"},{"c":"Q2","l":"au1wl40"},{"c":"Q4","l":"lc4jc27"},{"c":"Q5","l":"lz1xh46"},{"c":"Q6","l":"my0pl21"},{"c":"Q7","l":"ht7xl14"},{"c":"Q8","l":"cn08k85"},{"c":"Recevez_vous_les_inf_d_lais_raisonnables_","l":"ye6ms95"},{"c":"Q15","l":"sx8na20"},{"c":"Q17","l":"zo7fe17"},{"c":"Q18","l":"ui7si32"},{"c":"Q19","l":"fg4lo40"}]},{"n":"Droits et devoirs des patients","items":[{"c":"Avez_vous_re_u_une_f_evoirs_des_patients_","l":"pb2zc32"},{"c":"Vous_sentez_vous_sou_evoirs_des_patients_","l":"ep8ob11"},{"c":"Avez_vous_connaissance_des_dro","l":"fs59c72"},{"c":"Ces_droits_et_devoir_votre_tablissement_","l":"kf85b90"},{"c":"Pensez_vous_que_vos_onnement_de_travail_","l":"vt7ev88"},{"c":"Avez_vous_des_difficult_s_dans","l":"ps1pl37","i":1}]},{"n":"Collègues et collaboration","items":[{"c":"Q9","l":"ll2ik06"},{"c":"Les_coll_gues_de_vot_protocoles_de_soins_","l":"yh4vk06"},{"c":"Les_coll_gues_assure_esoins_des_patients_","l":"wu8sg46"},{"c":"Les_coll_gues_collab_ontinuit_des_soins_","l":"ye5ft78"},{"c":"Q10","l":"dn1qa13","i":1}]},{"n":"Direction, gestion et perspectives","items":[{"c":"Q11","l":"ke4iv96"},{"c":"Q12","l":"dq1ei30"},{"c":"Q13","l":"km19b24"},{"c":"Q14","l":"aq3kk41"},{"c":"Q20","l":"ie4cp00"},{"c":"Q22","l":"ak5xg12"}]},{"n":"Climat et motivation","items":[{"c":"Q3","l":"fj5iq62"},{"c":"Q16","l":"eg9su19"},{"c":"Q21","l":"nv6jq01"}]}]},"communaute":{"sheet":SHEET_COMMUNAUTE_H,"hosp":"Formation_Sanitaire","zone":"zone","dept":"dept","cats":[{"n":"Accessibilité de l'hôpital","items":[{"c":"Comment_avez_vous_tr_acc_der_l_h_pital_","l":"yh7ka41"},{"c":"Avez_vous_rencontr_re_v_hicule_ou_moto_","l":"vv2mg93"},{"c":"L_acc_s_aux_b_timent_mobilit_r_duite_","l":"do9ex82"},{"c":"Une_fois_l_int_rie_neaux_d_orientation_","l":"fx3yw25"},{"c":"La_propret_et_le_co_ils_au_rendez_vous_","l":"lr9zr25"},{"c":"Avez_vous_des_suggestions_part","l":"my17e38"}]},{"n":"Accueil","items":[{"c":"Comment_jugez_vous_e_accueil_au_portail_","l":"gc9bj55"},{"c":"Comment_jugez_vous_e_l_dans_les_services_","l":"rr4vi05"},{"c":"Comment_jugez_vous_e_au_service_de_sortie","l":"kr3pn80"},{"c":"Comment_trouvez_vous_les_dirigeants_","l":"yl4bj31"}]},{"n":"Prise en charge","items":[{"c":"Comment_appr_ciez_vo_es_agents_examiner","l":"kp2xf35"},{"c":"Comment_appr_ciez_vo_diguer_de_bons_soins","l":"he7qz74"},{"c":"Comment_appr_ciez_vo_e_bonne_prescription","l":"ll4vy48"},{"c":"Comment_appr_ciez_vo_niquer_sur_les_actes","l":"yw8ak40"},{"c":"Pensez_vous_que_les_la_prise_en_charge_","l":"hz7sr16"},{"c":"Comment_trouvez_vous_rapport_avec_le_mal","l":"dg0fr95"},{"c":"Pensez_vous_que_les_ous_servir_au_besoin","l":"go5va85"},{"c":"Les_m_dicaments_pres_ibles_dans_le_centre","l":"lu3ug49"},{"c":"Les_m_dicaments_non_pharmacies_proches_","l":"pc5hv66"},{"c":"Comment_trouvez_vous_ifs_des_m_dicaments_","l":"pr5ud52"},{"c":"Comment_trouvez_vous_ents_hospitalisation","l":"ga1tt79"}]},{"n":"Aisance de séjour","items":[{"c":"Comment_trouvez_vous_la_cour_de_l_h_pital","l":"qv3pt77"},{"c":"Comment_trouvez_vous_alle_de_consultation","l":"uw5ur14"},{"c":"Comment_trouvez_vous_les_toilettes","l":"qf8kr56"},{"c":"Comment_trouvez_vous_la_buanderie","l":"sn14p46"},{"c":"Pensez_vous_que_les_onn_es_sur_les_soins","l":"pw6gg98"},{"c":"Pensez_vous_qu_on_a_est_pas_souvent_seul","l":"wx0vw58"},{"c":"Avez_vous_acc_s_l_eau","l":"ca3ve40"}]},{"n":"Pratiques parallèles","items":[{"c":"Vous_a_t_on_une_fois_des_soins_domicile","l":"tw9po34"},{"c":"Vous_est_il_jamais_a_r_des_agents_de_sant","l":"em0ev27"},{"c":"Des_agents_vous_ont_eux_directement_vers","l":"hg9ab90"}]},{"n":"Gestion administrative de l’hôpital","items":[{"c":"Pensez_vous_que_les_h_pital_g_rent_bien","l":"rg7fs81"},{"c":"Pensez_vous_que_dans_u_sein_de_l_h_pital_","l":"ny6xw05"}]}]}};
var HOSP_SCALES = {"yh7ka41":{"Très claire":1,"Passable":0.33,"Insuffisante":0.33,"Inexistante":0},"vv2mg93":{"Aucune difficulté":1,"Quelques difficultés (recherche longue)":0.5,"Majeures (manque de places ou parking inadapté)":0},"do9ex82":{"Tout à fait adapté":1,"Plutôt adapté":0.67,"Peu adapté":0.33,"Pas du tout adapté":0},"fx3yw25":{"Très facilement":1,"Assez facilement":0.67,"Difficilement":0.33,"Je me suis perdu(e)":0},"lr9zr25":{"Très satisfaisant":1,"Satisfaisant":0.67,"Peu satisfaisant":0.33,"Pas du tout satisfaisant":0},"tt7uf73":{"Oui":1,"Non":0},"tt3jk83":{"Excellent":1,"Bon":0.67,"Passable":0.33,"Mauvais":0},"xc4ty77":{"Long":0.4,"Très long":0,"Acceptable":1},"qg8km11":{"Excellent":1,"Bon":0.67,"Passable":0.33,"Mauvais":0},"or5hc40":{"Excellent":1,"Bon":0.67,"Passable":0.33,"Mauvais":0},"lr1fn01":{"Très bien":1,"Bien":0.67,"Acceptable":0.5,"Mauvais":0},"aq4ny65":{"Oui, très bien":1,"Oui, bien":0.75,"Oui, passablement":0.4,"Non":0},"et8pq06":{"Correctement":1,"Passablement":0.5,"Non":0},"xe8kz81":{"Oui":1,"Non":0},"ft6fb55":{"Oui, tout ce qu'il faut":1,"Oui, un peu":0.5,"Non, rien du tout":0},"xa3sf70":{"Toujours":1,"Très souvent":0.75,"Quelques fois":0.5,"Rarement":0.25,"Jamais":0},"hj0ae68":{"Toujours":1,"Très souvent":0.75,"Quelques fois":0.5,"Rarement":0.25,"Jamais":0},"nb71g36":{"Très compétent":1,"Compétent":0.75,"Pas du tout compétent":0},"zj4kh59":{"Très satisfaisant":1,"Satisfaisant":0.67,"Peu satisfaisant":0.33,"Pas du tout satisfaisant":0},"hn23q50":{"Nous dépasse comme au marché":0,"Amicaux et serviables":1,"Ne nous considère pas":0,"Cherchent à nous encourager":1},"el7ir34":{"Très souvent":0.75,"Assez souvent":0.5,"Parfois":0.5,"Très rarement":0.1,"Jamais":0},"qm6xj64":{"Oui, promptement":1,"Oui, mais négligemment":0.4,"Non, pas du tout":0},"to23d11":{"Oui, toujours":1,"Oui, parfois":0.5,"Non, presque jamais":0},"fr7fs28":{"Oui":1,"Non":0,"Pas toujours":0.5},"vj2kq12":{"Très chers":0,"Chers":0.33,"Abordables":1},"yg8fo88":{"Oui, tout à faire":1,"En partie":0.5,"Non, pas du tout":0},"dm08z48":{"Oui":1,"Non":0},"oi06h09":{"Oui":1,"Non":0},"ac7oc61":{"Oui":1,"Non":0},"ft8yj05":{"Oui":1,"Non":0},"oe7lp13":{"Oui":1,"Non":0},"oy6qx24":{"Oui":1,"Non":0},"vn2fi03":{"Oui":1,"Non":0},"ky86z20":{"Convenable":1,"Acceptable":0.5,"Pas du tout convenable":0},"wc9ng48":{"Oui":1,"Non":0},"bm4ts82":{"Très convenable":1,"Acceptable":0.5,"Pas du tout convenable":0},"zo1if20":{"Très convenable":1,"Acceptable":0.5,"Pas du tout convenable":0},"my43j02":{"Très propres":1,"Acceptables":0.5,"Sales":0},"to4qf61":{"Très facilement":1,"Difficilement":0.33,"Pas du tout":0},"tg9gh34":{"Très convenable":1,"Acceptable":0.5,"Pas du tout convenable":0},"bm2eu92":{"Trop longue":0,"Acceptable selon le mal":1,"Trop courte":0},"kx3na73":{"Très satisfait":1,"Satisfait":0.67,"Peu satisfait":0.33,"Pas du tout satisfait":0},"si4fc54":{"Oui":1,"Non":0},"st7nh97":{"Oui":1,"Non":0},"uf3af06":{"Oui":1,"Non":0},"nd9id61":{"Oui":1,"Non":0},"di0gd12":{"Oui":1,"Non":0},"co65e31":{"Oui":1,"Non":0},"dt1jh61":{"Bonnes":1,"Acceptables":0.5,"Mauvaise":0},"au1wl40":{"Oui":1,"Non":0},"lc4jc27":{"Oui":1,"Pas tellement":0.5,"Non":0},"lz1xh46":{"Oui":1,"Pas tellement":0.5,"Non":0},"my0pl21":{"Oui":1,"Pas tellement":0.5,"Non":0},"ht7xl14":{"Oui":1,"Pas tellement":0.5,"Non":0},"cn08k85":{"Oui, toujours claires":1,"Parfois ambiguës":0.5,"Non, Souvent confuses ou contradictoires":0},"ye6ms95":{"Oui, en temps utile":1,"Parfois en retard":0.5,"Non, souvent trop tard ou pas du tout":0},"sx8na20":{"Oui":1,"Pas tellement":0.5,"Non":0},"zo7fe17":{"Oui":1,"Pas tellement":0.5,"Non":0},"ui7si32":{"Oui":1,"Pas tellement":0.5,"Non":0},"fg4lo40":{"Oui":1,"Pas tellement":0.5,"Non":0},"pb2zc32":{"Oui, de manière complète":1,"Partiellement ou de façon informelle":0.5,"Non, aucune formation ou sensibilisation reçue":0},"ep8ob11":{"Oui, pleinement soutenu":1,"Moyennement soutenu":0.5,"Non, peu ou pas soutenu":0},"fs59c72":{"Oui, clairement identifiés":1,"Partiellement connus":0.5,"Non, pas du tout connus":0},"kf85b90":{"Oui, ils sont bien expliqués":1,"Moyennement ou de façon peu claire":0.5,"Non, ils ne sont pas expliqués":0},"vt7ev88":{"Oui, dans l’ensemble":1,"Partiellement ou selon les situations":0.5,"Non, rarement ou jamais":0},"ps1pl37":{"Oui":1,"Non":0},"ll2ik06":{"Oui":1,"Pas tellement":0.5,"Non":0},"yh4vk06":{"Oui, la maîtrise est globalement très bonne":1,"Moyennement maîtrisée selon les personnes":0.5,"Non, des lacunes importantes sont observées":0},"wu8sg46":{"Oui, de manière constante":1,"Parfois, selon les situations":0.5,"Non, souvent inadaptée ou peu respectueuse":0},"ye5ft78":{"Oui, la collaboration est fluide et efficace":1,"Moyennement efficace selon les équipes":0.5,"Non, la coordination est souvent difficile":0},"dn1qa13":{"Oui":1,"Pas tellement":0.5,"Non":0},"ke4iv96":{"Oui":1,"Pas tellement":0.5,"Non":0},"dq1ei30":{"Oui":1,"Pas tellement":0.5,"Non":0},"km19b24":{"Oui":1,"Pas tellement":0.5,"Non":0},"aq3kk41":{"Oui":1,"Pas tellement":0.5,"Non":0},"ie4cp00":{"Oui":1,"Pas toujours":0.5,"Non":0},"ak5xg12":{"Oui":1,"Pas tellement":0.5,"Non":0},"fj5iq62":{"Oui":1,"Non":0},"eg9su19":{"Oui":1,"Pas tellement":0.5,"Non":0},"nv6jq01":{"Oui":1,"Pas tellement":0.5,"Non":0},"my17e38":{"Oui":1,"Non":0},"gc9bj55":{"Excellent/Bon":1,"Mauvais":0,"Passable":0.33},"rr4vi05":{"Excellent/Bon":1,"Mauvais":0,"Passable":0.33},"kr3pn80":{"Excellent/Bon":1,"Mauvais":0,"Passable":0.33},"yl4bj31":{"Accueillants":1,"Pas du tout accueillants":0},"kp2xf35":{"Très compétents/Compétents":1,"Pas du tout compétents":0},"he7qz74":{"Très compétents/Compétents":1,"Pas du tout compétents":0},"ll4vy48":{"Très compétents/Compétents":1,"Pas du tout compétents":0},"yw8ak40":{"Très compétents/Compétents":1,"Pas du tout compétents":0},"hz7sr16":{"Oui":1,"Non":0},"dg0fr95":{"Trop long/Long":0,"Raisonnable selon le mal":1,"Trop court":0},"go5va85":{"Oui":1,"Non":0},"lu3ug49":{"Tous les médicaments":1,"Quelques médicaments":0.5,"Aucun médicament":0},"pc5hv66":{"Oui":1,"Pas toujours":0.5,"Non":0},"pr5ud52":{"Très chers/Chers":0,"Abordables":1,"Pas du tout chers":1},"ga1tt79":{"Très chers/Chers":0,"Abordables":1,"Pas du tout chers":1},"qv3pt77":{"Propre":1,"Acceptable":0.5,"Salle":0},"uw5ur14":{"Propre":1,"Acceptable":0.5,"Salle":0},"qf8kr56":{"Propre":1,"Acceptable":0.5,"Salle":0},"sn14p46":{"Propre":1,"Acceptable":0.5,"Salle":0},"pw6gg98":{"Oui, tout à faire":1,"Oui, un peu":0.5,"Pas du tout":0},"wx0vw58":{"Oui":1,"Non":0},"ca3ve40":{"Facilement":1,"Difficilement":0.33,"Pas du tout":0},"tw9po34":{"Oui":1,"Non":0,"Pas directement":0.5},"em0ev27":{"Oui":1,"Non":0,"Pas directement":0.5},"hg9ab90":{"Oui":1,"Non":0,"Pas directement":0.5},"rg7fs81":{"Très bien/Bien":1,"Passable/Pas du tout":0.2},"ny6xw05":{"Oui":1,"Non":0}};
var HOSP_KEYS = ['usagers', 'personnel', 'communaute'];
/* v85 — Rapport hôpital : domaines et questions du modèle Word « Djidja 2026 » (usagers 9 domaines, personnel 5, communauté = usagers exéatés 9).
 * Le tableau de bord continue d'utiliser HOSP_CFG ; seul le rapport (repLoadHosp_ / repSummarizeHosp_) utilise HOSP_RCFG.
 * Item : c = colonne, l = échelle de cotation (0 à 1), i = 1 si la réponse est inversée, t = libellé du rapport, num = nombre (seuil thr). */
var HOSP_RCFG = {"usagers":{"cats":[{"n":"Accueil","items":[{"c":"A1","l":"tt3jk83","t":"Accueil à la consultation"},{"c":"A3","l":"qg8km11","t":"Accueil à la Pharmacie"},{"c":"A4","l":"qg8km11","t":"Accueil à la Caisse"},{"c":"A5","l":"or5hc40","t":"Accueil au Laboratoire"},{"c":"A6","l":"qg8km11","t":"Accueil à l'Imagerie médicale"},{"c":"A7","l":"hn23q50","t":"Comportement général des agents de santé"},{"c":"A8","l":"el7ir34","t":"Pas de propos déplacés des soignants","i":1},{"c":"Lors_de_votre_prise_en_charge__001","l":"vn2fi03","t":"Plainte bien traitée et réponse donnée"}]},{"n":"Information","items":[{"c":"B1","l":"ft6fb55","t":"Explication reçue sur le traitement ou diagnostic"},{"c":"B2","l":"xa3sf70","t":"Possibilité de poser des questions"},{"c":"B3","l":"hj0ae68","t":"Réponses claires aux questions posées"},{"c":"Lors_de_votre_prise_en_charge","l":"oy6qx24","t":"Info reçue pour faire une réclamation"}]},{"n":"Prise en charge","items":[{"c":"C2","l":"aq4ny65","t":"Satisfaction de l'examen médical"},{"c":"C3","l":"yg8fo88","t":"Explication claire sur les médicaments à prendre"},{"c":"C4","l":"qm6xj64","t":"Agent disponible en cas de besoin"},{"c":"C5","l":"to23d11","t":"Agent disponible la nuit et le week-end"},{"c":"C6","l":"bm2eu92","t":"Satisfaction sur la durée d'hospitalisation"},{"c":"Avant_qu_une_d_cisio_vous_t_consult_e_","l":"dm08z48","t":"Consultation avant décision importante"},{"c":"Avez_vous_pu_exprime_les_soins_propos_s_","l":"oi06h09","t":"Possibilité d'exprimer ses préférences de soins"},{"c":"Lors_de_votre_prise_en_charge_","l":"ft8yj05","t":"Proposition d'une personne de confiance"},{"c":"Si_oui_cette_person_essionnels_de_sant_","l":"oe7lp13","t":"Personne de confiance reconnue et respectée"}]},{"n":"Respect de l'intimité","items":[{"c":"D1","l":"et8pq06","t":"Intimité respectée pendant la consultation"},{"c":"D2","l":"xe8kz81","t":"Aucune gêne causée par une autre présence","i":1},{"c":"Si_oui_votre_d_cisi_ression_ni_jugement_","l":"ac7oc61","t":"Possibilité de refuser un traitement"}]},{"n":"Efficacité des services","items":[{"c":"E1","l":"xe8kz81","t":"Soulagement après les soins reçus"},{"c":"E2","l":"nb71g36","t":"Agent jugé compétent"},{"c":"E3","l":"lr1fn01","t":"Soins reçus jugés satisfaisants"},{"c":"E4","l":"zj4kh59","t":"État de santé en amélioration continue"}]},{"n":"Disponibilité des produits","items":[{"c":"G1","l":"fr7fs28","t":"Tous les produits disponibles à l'hôpital"},{"c":"G","t":"50 % des produits trouvés à l'hôpital","num":1,"thr":5},{"c":"G2","l":"fr7fs28","t":"Produits restants trouvés hors hôpital"}]},{"n":"Coût des soins","items":[{"c":"F1","l":"vj2kq12","t":"Satisfaction des tarifs des produits"},{"c":"F2","l":"vj2kq12","t":"Satisfaction des tarifs des actes"},{"c":"F3","l":"vj2kq12","t":"Satisfaction des tarifs des hospitalisations"}]},{"n":"Environnement de séjour","items":[{"c":"H1","l":"ky86z20","t":"Propreté de l'hôpital"},{"c":"H2","l":"wc9ng48","t":"Hygiène des locaux"},{"c":"H3","l":"bm4ts82","t":"Hygiène dans la salle d'hospitalisation"},{"c":"H4","l":"zo1if20","t":"Literie (Châssis, matelas, couvert, etc.)"},{"c":"H5","l":"my43j02","t":"Toilettes de l'hôpital"},{"c":"H6","l":"to4qf61","t":"Facilité à se procurer en eau"},{"c":"H7","l":"tg9gh34","t":"Commodités (cuisine, buanderie, etc.)"},{"c":"H8","l":"kx3na73","t":"Température dans la salle d'hospitalisation"},{"c":"Une_fois_l_int_rie_neaux_d_orientation_","l":"fx3yw25","t":"Service recherché trouvé facilement grâce aux panneaux d'orientation"},{"c":"Comment_avez_vous_tr_acc_der_l_h_pital_","l":"yh7ka41","t":"Signalisation claire pour accéder à l'hôpital"},{"c":"Avez_vous_rencontr_re_v_hicule_ou_moto_","l":"vv2mg93","t":"Stationnement du véhicule ou de la moto sans difficulté"},{"c":"L_acc_s_aux_b_timent_mobilit_r_duite_","l":"do9ex82","t":"Accès aux bâtiments bien adapté (rampes, portes, mobilité réduite)"},{"c":"La_propret_et_le_co_ils_au_rendez_vous_","l":"lr9zr25","t":"Zones de circulation et d'attente propres et confortables"}]},{"n":"Intensité des services","items":[{"c":"A2","l":"xc4ty77","t":"Satisfaction du temps d'attente dans le service de consultation"},{"c":"A3a","l":"xc4ty77","t":"Satisfaction du temps d'attente à la Pharmacie"},{"c":"A4a","l":"xc4ty77","t":"Satisfaction du temps d'attente à la Caisse"},{"c":"A5a","l":"xc4ty77","t":"Satisfaction du temps d'attente au Laboratoire"},{"c":"A6a","l":"xc4ty77","t":"Satisfaction du temps d'attente à l'Imagerie médicale"},{"c":"C1","l":"lr1fn01","t":"Satisfaction du temps accordé pour l'examen"}]}]},"personnel":{"cats":[{"n":"Conditions de travail","items":[{"c":"Q1","l":"dt1jh61","t":"Satisfaction générale des conditions de travail"},{"c":"Q4","l":"lc4jc27","t":"Satisfaction de l'adaptation du local pour le service à rendre"},{"c":"Q5","l":"lz1xh46","t":"Satisfaction de l'adaptation du matériel pour le service à rendre"},{"c":"Q7","l":"ht7xl14","t":"Respect des règles de sécurité au travail"},{"c":"Q15","l":"sx8na20","t":"Travaillez en effectif suffisant"},{"c":"Q16","l":"eg9su19","t":"Bien-être au sein de l'équipe de travail"},{"c":"Q17","l":"zo7fe17","t":"Compatibilité des horaires de travail avec la vie privée"},{"c":"Q18","l":"ui7si32","t":"Respect du planning prévisionnel"},{"c":"Pensez_vous_que_vos_onnement_de_travail_","l":"vt7ev88","t":"Respect des droits dans l'environnement de travail"},{"c":"Avez_vous_des_difficult_s_dans","l":"ps1pl37","t":"Absence de difficultés dans l'application des devoirs professionnels","i":1}]},{"n":"Motivations au travail","items":[{"c":"Q2","l":"au1wl40","t":"Existence d'une description claire des tâches"},{"c":"Q3","l":"fj5iq62","t":"Perception de la satisfaction des usagers vis-à-vis des prestations"},{"c":"Q6","l":"my0pl21","t":"Adéquation du travail avec les compétences professionnelles"},{"c":"Q21","l":"nv6jq01","t":"Motivation à travailler dans la structure"}]},{"n":"Information","items":[{"c":"Avez_vous_re_u_une_f_evoirs_des_patients_","l":"pb2zc32","t":"Formation ou sensibilisation sur les droits et devoirs des patients"},{"c":"Avez_vous_connaissance_des_dro","l":"fs59c72","t":"Connaissance des droits et devoirs en tant que professionnel de santé"},{"c":"Ces_droits_et_devoir_votre_tablissement_","l":"kf85b90","t":"Clarté des explications sur les droits et devoirs dans l'établissement"},{"c":"Q8","l":"cn08k85","t":"Clarté et précision des instructions reçues des supérieurs"},{"c":"Recevez_vous_les_inf_d_lais_raisonnables_","l":"ye6ms95","t":"Réception des informations institutionnelles dans des délais raisonnables"},{"c":"Q19","l":"fg4lo40","t":"Qualité de la circulation de l'information au sein de l'hôpital"}]},{"n":"Compétence des collègues","items":[{"c":"Q9","l":"ll2ik06","t":"Niveau professionnel satisfaisant des collègues"},{"c":"Les_coll_gues_de_vot_protocoles_de_soins_","l":"yh4vk06","t":"Maîtrise des gestes techniques et des protocoles de soins"},{"c":"Les_coll_gues_assure_esoins_des_patients_","l":"wu8sg46","t":"Prise en charge respectueuse et adaptée des patients"},{"c":"Les_coll_gues_collab_ontinuit_des_soins_","l":"ye5ft78","t":"Collaboration efficace pour la qualité et la continuité des soins"},{"c":"Q10","l":"dn1qa13","t":"Absence de compensation liée au manque de compétence des collègues","i":1}]},{"n":"Gestion de l'hôpital","items":[{"c":"Q11","l":"ke4iv96","t":"Bonne dynamique de l'hôpital"},{"c":"Q12","l":"dq1ei30","t":"Gestion efficace des ressources de l'hôpital"},{"c":"Q13","l":"km19b24","t":"Confiance envers la Direction"},{"c":"Q14","l":"aq3kk41","t":"Confiance envers les délégués de personnel"},{"c":"Q20","l":"ie4cp00","t":"Égalité d'accès aux formations ou autres opportunités"},{"c":"Q22","l":"ak5xg12","t":"Satisfaction de la volonté de la Direction d'améliorer les conditions de travail"}]}]},"communaute":{"cats":[{"n":"Accueil","items":[{"c":"Comment_jugez_vous_e_accueil_au_portail_","l":"gc9bj55","t":"Perception générale de l'accueil au portail"},{"c":"Comment_jugez_vous_e_l_dans_les_services_","l":"rr4vi05","t":"Perception générale de l'accueil dans les services"},{"c":"Comment_jugez_vous_e_au_service_de_sortie","l":"kr3pn80","t":"Perception générale de l'accueil au Recouvrement"},{"c":"Comment_trouvez_vous_les_dirigeants_","l":"yl4bj31","t":"Comportement général des dirigeants"}]},{"n":"Information","items":[{"c":"Comment_appr_ciez_vo_niquer_sur_les_actes","l":"yw8ak40","t":"Appréciation de la compétence des agents à communiquer sur les actes"},{"c":"Pensez_vous_que_les_onn_es_sur_les_soins","l":"pw6gg98","t":"Perception de l'utilité des informations reçues"}]},{"n":"Prise en charge","items":[{"c":"Pensez_vous_que_les_la_prise_en_charge_","l":"hz7sr16","t":"Les agents ne priorisent pas leurs connaissances quant à la prise en charge","i":1},{"c":"Pensez_vous_que_les_ous_servir_au_besoin","l":"go5va85","t":"Disponibilité des prestataires à servir au besoin"}]},{"n":"Respect de l'intimité","items":[{"c":"Pensez_vous_qu_on_a_est_pas_souvent_seul","l":"wx0vw58","t":"Prestataire seul dans la salle de consultation","i":1}]},{"n":"Efficacité des services","items":[{"c":"Comment_appr_ciez_vo_es_agents_examiner","l":"kp2xf35","t":"Perception de la compétence des agents à examiner"},{"c":"Comment_appr_ciez_vo_diguer_de_bons_soins","l":"he7qz74","t":"Perception de la compétence des agents à prodiguer de bons soins"},{"c":"Comment_appr_ciez_vo_e_bonne_prescription","l":"ll4vy48","t":"Perception de la compétence des agents à faire de bonne prescription"}]},{"n":"Coût des prestations","items":[{"c":"Comment_trouvez_vous_ifs_des_m_dicaments_","l":"pr5ud52","t":"Perception des tarifs des médicaments"},{"c":"Comment_trouvez_vous_ents_hospitalisation","l":"ga1tt79","t":"Perception des tarifs des traitements/hospitalisation"}]},{"n":"Disponibilité des produits","items":[{"c":"Les_m_dicaments_pres_ibles_dans_le_centre","l":"lu3ug49","t":"Disponibilité des médicaments prescrits dans le centre"},{"c":"Les_m_dicaments_non_pharmacies_proches_","l":"pc5hv66","t":"Disponibilité des médicaments non trouvés dans les pharmacies proches"}]},{"n":"Environnement de séjour","items":[{"c":"Comment_trouvez_vous_la_cour_de_l_h_pital","l":"qv3pt77","t":"Satisfaction de la propreté de la cour de l'hôpital"},{"c":"Comment_trouvez_vous_alle_de_consultation","l":"uw5ur14","t":"Satisfaction de la propreté des salles de soins/salle de consultation"},{"c":"Comment_trouvez_vous_les_toilettes","l":"qf8kr56","t":"Satisfaction de la propreté des toilettes"},{"c":"Comment_trouvez_vous_la_buanderie","l":"sn14p46","t":"Satisfaction de la propreté de la buanderie"},{"c":"Avez_vous_acc_s_l_eau","l":"ca3ve40","t":"Accessibilité de l'eau"},{"c":"Une_fois_l_int_rie_neaux_d_orientation_","l":"fx3yw25","t":"Service recherché trouvé facilement grâce aux panneaux d'orientation"},{"c":"Comment_avez_vous_tr_acc_der_l_h_pital_","l":"yh7ka41","t":"Signalisation claire pour accéder à l'hôpital"},{"c":"Avez_vous_rencontr_re_v_hicule_ou_moto_","l":"vv2mg93","t":"Stationnement du véhicule ou de la moto sans difficulté"},{"c":"L_acc_s_aux_b_timent_mobilit_r_duite_","l":"do9ex82","t":"Accès aux bâtiments bien adapté (rampes, portes, mobilité réduite)"},{"c":"La_propret_et_le_co_ils_au_rendez_vous_","l":"lr9zr25","t":"Zones de circulation et d'attente propres et confortables"}]},{"n":"Intensité des services","items":[{"c":"Comment_trouvez_vous_rapport_avec_le_mal","l":"dg0fr95","t":"Durée de séjour jugée normale en fonction du mal"}]}]}};

/** Date « yyyy-MM-dd » d'une cellule (Date, texte ISO ou jj/mm/aaaa) ; '' si illisible. */
var JOURS_ = {};
function jourDe_(ms) { var k = Math.floor(ms / 900000); return JOURS_[k] || (JOURS_[k] = Utilities.formatDate(new Date(ms), Session.getScriptTimeZone(), 'yyyy-MM-dd')); }
function day_(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v.getTime()) ? '' : jourDe_(v.getTime());
  var s = String(v).trim(), m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}
/** Date de chaque ligne : DateEnvoi (posée par le serveur), sinon « today », sinon « start ». */
function rowDays_(sheet, hm) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  var a = readColumn_(sheet, hm, DATE_COLUMN), b = readColumn_(sheet, hm, 'today'), c = readColumn_(sheet, hm, 'start'), n = Math.max(a.length, b.length, c.length), out = [];
  for (var i = 0; i < n; i++) out.push(day_(a[i]) || day_(b[i]) || day_(c[i]));
  return out;
}

function periodsSheet_() {
  var sh = getOrCreateSheet_(PERIODS_SHEET_NAME, PERIODS_HEADERS);
  try { sh.getRange(2, 3, Math.max(1, sh.getMaxRows() - 1), 2).setNumberFormat('@'); } catch (e) {}
  return sh;
}
function periodsList_() {
  var v = periodsSheet_().getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0] || !v[i][1]) continue;
    var st = day_(v[i][2]), en = day_(v[i][3]);
    if (!st || !en) continue;
    out.push({ id: String(v[i][0]), label: String(v[i][1]), start: st, end: en, active: v[i][4] !== 'NON' });
  }
  out.sort(function (a, b) { return a.start < b.start ? 1 : a.start > b.start ? -1 : 0; });
  return out;
}
function sessionAccountView_(token) {
  var s = token ? findSession_(token) : null, a = s ? findAccountRow_(s.username) : null, acc = a ? accountPublicView_(a.data) : null;
  return acc && acc.active ? acc : null;
}
function handleListPeriods(token) {
  if (!sessionAccountView_(token)) return { ok: false, error: 'Session invalide ou expirée, reconnectez-vous.' };
  return { ok: true, periods: periodsList_() };
}
function handleSavePeriod(token, p) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  p = p || {};
  var label = String(p.label || '').trim(), st = day_(p.start), en = day_(p.end);
  if (!label) return { ok: false, error: 'Le nom de la période est obligatoire.' };
  if (!st || !en) return { ok: false, error: 'Dates de début et de fin obligatoires.' };
  if (st > en) return { ok: false, error: 'La date de début doit précéder la date de fin.' };
  var sh = periodsSheet_(), v = sh.getDataRange().getValues(), row = -1;
  for (var i = 1; i < v.length; i++) {
    if (p.id && String(v[i][0]) === String(p.id)) row = i + 1;
    if (String(v[i][1]).trim().toLowerCase() === label.toLowerCase() && String(v[i][0]) !== String(p.id || '')) return { ok: false, error: 'Une période porte déjà ce nom.' };
  }
  if (row > 0) sh.getRange(row, 2, 1, 4).setValues([[label, st, en, 'OUI']]);
  else sh.appendRow([Utilities.getUuid().slice(0, 8), label, st, en, 'OUI']);
  return { ok: true, periods: periodsList_() };
}
function handleDeletePeriod(token, id) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  var sh = periodsSheet_(), v = sh.getDataRange().getValues();
  for (var i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(id)) sh.deleteRow(i + 1);
  return { ok: true, periods: periodsList_() };
}

/** Texte sans accents ni ponctuation, pour comparer noms d'hôpitaux et de zones. */
function strip_(s) {
  var m = { 'à': 'a', 'â': 'a', 'ä': 'a', 'é': 'e', 'è': 'e', 'ê': 'e', 'ë': 'e', 'î': 'i', 'ï': 'i', 'ô': 'o', 'ö': 'o', 'ù': 'u', 'û': 'u', 'ü': 'u', 'ç': 'c', 'œ': 'oe' };
  return String(s || '').toLowerCase().replace(/[àâäéèêëîïôöùûüçœ]/g, function (c) { return m[c]; }).replace(/[^a-z0-9]+/g, ' ').trim();
}
function zoneKey_(s) { return strip_(s).replace(/\bzone sanitaire\b|\bzs\b/g, ' ').replace(/\s+/g, ' ').trim(); }
/** Portée d'un compte sur une ligne d'enquête hôpital. Compte « hopital » : nom de l'hôpital dans la colonne Commune de la feuille Comptes. */
function hospInScope_(hosp, zone, dept, account) {
  var lvl = account.level;
  if (lvl === 'admin' || lvl === 'national' || lvl === 'superviseur') return true;
  if (lvl === 'hopital') return strip_(hosp) === strip_(account.commune);
  if (lvl === 'zone') return zoneKey_(zone) !== '' && zoneKey_(zone) === zoneKey_(account.zone);
  if (lvl === 'departement') return strip_(dept) !== '' && strip_(dept) === strip_(account.departement);
  return false;
}
function inPeriod_(day, p) { return !p || (!!day && day >= p.start && day <= p.end); }
function aggRows_(rows, p) {
  var n = 0, s = 0, sn = 0;
  rows.forEach(function (r) { if (!inPeriod_(r.d, p)) return; n++; if (typeof r.o === 'number') { s += r.o; sn++; } });
  return { count: n, avgScore: sn > 0 ? clampPct_(s / sn) : null };
}

/** Enquêtes hôpitaux : score par rubrique (moyenne des réponses notées, 0 à 100 %). */
function hospitalData_(account, sel, periods, am, aObj) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), out = {}, trendRows = {}, errors = [];
  HOSP_KEYS.forEach(function (key) {
    var cfg = HOSP_CFG[key], names = cfg.cats.map(function (c) { return c.n; });
    var res = { count: 0, avgScore: null, categories: names, all: { count: 0, categoryScores: {} }, byHopital: [] }, rows = [];
    try {
      var sh = ss.getSheetByName(cfg.sheet);
      if (sh && sh.getLastRow() >= 2) {
        var v = sh.getDataRange().getValues(), ci = {};
        v[0].forEach(function (h, i) { var t = String(h || '').trim(); if (t && ci[t] === undefined) ci[t] = i; });
        var iH = ci[cfg.hosp], iZ = ci[cfg.zone], iD = ci[cfg.dept], i1 = ci[DATE_COLUMN], i2 = ci['today'], i3 = ci['start'];
        if (iH !== undefined) for (var r = 1; r < v.length; r++) {
          var row = v[r], hosp = String(row[iH] || '').trim();
          if (!hosp) continue;
          var zone = iZ === undefined ? '' : String(row[iZ] || '').trim(), dept = iD === undefined ? '' : String(row[iD] || '').trim();
          if (!hospInScope_(hosp, zone, dept, account)) continue;
          if (am) {
            var dd_ = (i1 !== undefined ? day_(row[i1]) : '') || (i2 !== undefined ? day_(row[i2]) : '') || (i3 !== undefined ? day_(row[i3]) : '');
            if (!actRowOk_(am, aObj, 'hopital', ci[ACT_ID_COL] === undefined ? '' : row[ci[ACT_ID_COL]], dd_, key === 'personnel', hosp)) continue;
          }
          var cs = {}, tot = 0, tn = 0;
          cfg.cats.forEach(function (cat) {
            var s = 0, n = 0;
            cat.items.forEach(function (it) {
              var k = ci[it.c]; if (k === undefined) return;
              var lab = String(row[k] === undefined || row[k] === null ? '' : row[k]).trim(), m = HOSP_SCALES[it.l];
              if (!lab || !m || m[lab] === undefined) return;
              var sc = m[lab]; if (it.i) sc = 1 - sc;
              s += sc; n++;
            });
            cs[cat.n] = n > 0 ? s / n : null;
            tot += s; tn += n;
          });
          rows.push({ h: hosp, z: zone, d: (i1 !== undefined ? day_(row[i1]) : '') || (i2 !== undefined ? day_(row[i2]) : '') || (i3 !== undefined ? day_(row[i3]) : ''), cs: cs, o: tn > 0 ? tot / tn : null });
        }
      }
    } catch (e) { errors.push(key + ' : ' + e.message); }
    trendRows[key] = rows;
    var sel_ = rows.filter(function (r) { return inPeriod_(r.d, sel); }), by = {};
    function add(o, r) {
      o.count++;
      names.forEach(function (n) { if (typeof r.cs[n] === 'number') { o.sum[n] = (o.sum[n] || 0) + r.cs[n]; o.n[n] = (o.n[n] || 0) + 1; } });
      if (typeof r.o === 'number') { o.os += r.o; o.on++; }
    }
    function fin(o) {
      var pct = {}; names.forEach(function (n) { pct[n] = o.n[n] > 0 ? clampPct_(o.sum[n] / o.n[n]) : null; });
      return { count: o.count, avgScore: o.on > 0 ? clampPct_(o.os / o.on) : null, categoryScores: pct };
    }
    var all = { count: 0, sum: {}, n: {}, os: 0, on: 0 };
    sel_.forEach(function (r) {
      add(all, r);
      if (!by[r.h]) by[r.h] = { o: { count: 0, sum: {}, n: {}, os: 0, on: 0 }, z: r.z };
      add(by[r.h].o, r);
    });
    var fa = fin(all);
    res.count = fa.count; res.avgScore = fa.avgScore; res.all = { count: fa.count, categoryScores: fa.categoryScores };
    Object.keys(by).forEach(function (h) { var f = fin(by[h].o); res.byHopital.push({ label: h, zone: by[h].z, count: f.count, avgScore: f.avgScore, categoryScores: f.categoryScores }); });
    res.byHopital.sort(function (a, b) { return b.count - a.count; });
    out[key] = res;
  });
  var trend = {};
  periods.forEach(function (p) { trend[p.id] = {}; HOSP_KEYS.forEach(function (k) { trend[p.id][k] = aggRows_(trendRows[k], p); }); });
  var und = {}; HOSP_KEYS.forEach(function (k) { und[k] = aggRows_(trendRows[k].filter(function (r) { return !r.d; }), null); });
  return { data: out, trend: trend, trendUndated: und, errors: errors };
}

/* ---------- Enquêteurs : factures normalisées (PDF) et attestations de bonne fin d'exécution ---------- */
// Les factures PDF sont enregistrées directement dans Google Sheets (feuille « FacturesFichiers », découpées en morceaux : aucune autorisation Google Drive n'est nécessaire). Les données (nom, prénom, validation) sont dans
// les feuilles Enqueteurs, Factures et AttestParams. Seul le compte « admin » peut les lire, les valider et les modifier.
var ENQ_SHEET_NAME = 'Enqueteurs', FACT_SHEET_NAME = 'Factures', ATT_SHEET_NAME = 'AttestParams';
var ENQ_HEADERS = ['ID', 'IdActivité', 'Activité', 'Niveau', 'Cible', 'Début', 'Fin', 'Nom', 'Prénom', 'Clé', 'CrééLe', 'Validée', 'ValidéeLe', 'Numéro', 'MoMo', 'Admis'];
var ENQ_ID_COL = 'IdEnquêteur', ENQ_NUM_COL = 'N° enquêteur'; // colonnes ajoutées par le serveur aux feuilles de réponses
var FACT_HEADERS = ['ID', 'IdEnqueteur', 'Fichier', 'FileId', 'Taille', 'AjoutéLe'];
var ATT_HEADERS = ['IdActivité', 'Libellé', 'Début', 'Fin', 'Année', 'Lieu', 'DateSignature', 'Qualité', 'ModifiéLe', 'Cadre', 'CadreAutre'];
/* v63 : fonction exercée (enquêteur, superviseur de proximité, coordonnateur) -> texte d'attestation propre à chacune, même présentation.
 * AttestFonctions : une ligne par personne (à défaut : « superviseur » si son numéro commence par S-, sinon « enquêteur »).
 * AttestParamsF : dates et intitulé propres aux superviseurs / coordonnateurs d'une activité (vides = dates de collecte de l'activité). */
var ATF_SHEET = 'AttestFonctions', ATF_HEADERS = ['IdEnquêteur', 'Fonction', 'ModifiéLe'];
var APF_SHEET = 'AttestParamsF', APF_HEADERS = ['IdActivité', 'Fonction', 'Début', 'Fin', 'Qualité', 'ModifiéLe'];
var ATT_FONCTIONS = ['enqueteur', 'superviseur', 'coordonnateur'];
function attFonctionDefault_(numero) { return /^S-/i.test(String(numero || '')) ? 'superviseur' : 'enqueteur'; }
function attFonctionMap_() {
  var m = {}; rowsOf_(tsheet_(ATF_SHEET, ATF_HEADERS), ATF_HEADERS.length).forEach(function (r) { var f = String(r.v[1]); if (ATT_FONCTIONS.indexOf(f) > -1) m[String(r.v[0])] = f; });
  return m;
}
function attParamsFMap_() {
  var m = {};
  rowsOf_(tsheet_(APF_SHEET, APF_HEADERS), APF_HEADERS.length).forEach(function (r) {
    var a = String(r.v[0]), f = String(r.v[1]); if (ATT_FONCTIONS.indexOf(f) < 1) return;
    (m[a] = m[a] || {})[f] = { debut: day_(r.v[2]), fin: day_(r.v[3]), qualite: String(r.v[4] || '') };
  });
  return m;
}
/** Paramètres d'attestation d'une fonction : ceux de l'activité, dont dates et intitulé sont remplacés par ceux de la fonction (superviseur / coordonnateur). */
function attParamsForFonction_(base, pf, fonction) {
  if (!base) return null;
  var o = {}; Object.keys(base).forEach(function (k) { o[k] = base[k]; });
  if (fonction === 'enqueteur') return o;
  var x = (pf || {})[fonction] || {};
  o.qualite = '';                       // intitulé imposé par la fonction (superviseur / coordonnateur), non modifiable
  if (x.debut) o.debut = x.debut; if (x.fin) o.fin = x.fin;
  return o;
}
var FACT_MAX_FILES = 5;                 // factures par envoi
var FACT_MAX_BYTES = 6 * 1024 * 1024;   // 6 Mo par facture
var FACT_MAX_PER_ENQ = 40;              // factures au total par enquêteur et par activité
var FACT_GRACE_DAYS = 60;               // le dépôt reste ouvert 60 jours après la fin de l'activité
var FICH_SHEET_NAME = 'FacturesFichiers', FICH_HEADERS = ['IdFacture', 'Partie', 'Données'];
var FICH_CHUNK = 40000;                 // caractères par cellule (limite Google Sheets : 50 000)

/** À exécuter UNE FOIS dans l'éditeur Apps Script : crée les feuilles (Enqueteurs, Factures, FacturesFichiers, AttestParams). */
function setupEnqueteursEtFactures() {
  enqSheet_(); tsheet_(FACT_SHEET_NAME, FACT_HEADERS); tsheet_(ATT_SHEET_NAME, ATT_HEADERS); tsheet_(ATF_SHEET, ATF_HEADERS); tsheet_(APF_SHEET, APF_HEADERS); tsheet_(FICH_SHEET_NAME, FICH_HEADERS);
  Logger.log('Feuilles prêtes. Les factures sont stockées dans la feuille ' + FICH_SHEET_NAME + '.');
}
/** Feuille Enqueteurs (registre des enquêteurs inscrits) ; ajoute la colonne « Numéro » aux anciennes feuilles. */
function enqSheet_() {
  var sh = tsheet_(ENQ_SHEET_NAME, ENQ_HEADERS), n = ENQ_HEADERS.length;
  if (sh.getLastColumn() < n || String(sh.getRange(1, n).getValue()).trim() !== ENQ_HEADERS[n - 1]) {
    if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
    sh.getRange(1, n).setValue(ENQ_HEADERS[n - 1]);
    try { sh.getRange(2, n, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('@'); } catch (e) {}
  }
  return sh;
}
function tsheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name); sh.appendRow(headers);
    try { sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@'); sh.setFrozenRows(1); } catch (e) {}
  }
  return sh;
}
/** Enregistre un PDF (base64) dans la feuille FacturesFichiers, en morceaux de FICH_CHUNK caractères. */
function storeFichier_(id, b64) {
  var sh = tsheet_(FICH_SHEET_NAME, FICH_HEADERS), rows = [];
  for (var i = 0, p = 1; i < b64.length; i += FICH_CHUNK, p++) rows.push([id, String(p), b64.substr(i, FICH_CHUNK)]);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
}
/** Lit le PDF (base64) d'une facture depuis la feuille FacturesFichiers. */
function readFichier_(id) {
  var sh = tsheet_(FICH_SHEET_NAME, FICH_HEADERS), last = sh.getLastRow(); if (last < 2) return null;
  var ids = sh.getRange(2, 1, last - 1, 2).getValues(), parts = [];
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) parts.push({ row: i + 2, n: Number(ids[i][1]) || 0 });
  if (!parts.length) return null;
  parts.sort(function (a, b) { return a.n - b.n; });
  var out = [], k = 0;
  while (k < parts.length) { // lecture par blocs de lignes contiguës
    var j = k; while (j + 1 < parts.length && parts[j + 1].row === parts[j].row + 1) j++;
    sh.getRange(parts[k].row, 3, j - k + 1, 1).getValues().forEach(function (r) { out.push(String(r[0])); });
    k = j + 1;
  }
  return out.join('');
}
/** Supprime les morceaux d'une facture (ou, pour d'anciennes factures, met le fichier Drive à la corbeille). */
function trashFactureFile_(fileId, factId) {
  if (String(fileId) !== 'SHEET') { try { DriveApp.getFileById(String(fileId)).setTrashed(true); } catch (e) {} return; }
  var sh = tsheet_(FICH_SHEET_NAME, FICH_HEADERS), last = sh.getLastRow(); if (last < 2) return;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) !== String(factId)) continue;
    var end = i; while (i - 1 >= 0 && String(ids[i - 1][0]) === String(factId)) i--;
    sh.deleteRows(i + 2, end - i + 1);
  }
}
var LECTURES_ = null;   // mémoire de lecture, active seulement pendant une consultation sans écriture
function rowsOf_(sh, ncol) {
  if (!LECTURES_) return lireRows_(sh, ncol);
  var k = sh.getName() + '|' + ncol; return LECTURES_[k] || (LECTURES_[k] = lireRows_(sh, ncol));
}
function lireRows_(sh, ncol) {
  if (sh.getLastRow() < 2) return [];
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, ncol).getValues(), out = [];
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() !== '') out.push({ row: i + 2, v: v[i] });
  return out;
}
function cleanName_(s) { return String(s || '').replace(/[\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').replace(/^[=+\-@\s]+/, '').trim().slice(0, 60); }
function fmtNom_(s) { return cleanName_(s).toUpperCase(); }
function fmtPrenom_(s) {
  s = cleanName_(s);
  if (s !== s.toLowerCase() && s !== s.toUpperCase()) return s; // déjà saisi avec majuscules et minuscules : on ne touche pas
  return s.toLowerCase().replace(/(^|[\s\-'’])([^\s\-'’])/g, function (m, a, b) { return a + b.toUpperCase(); });
}
function nameKey_(nom, prenom) { return strip_(nom) + '|' + strip_(prenom); }
function newId_(prefix) { return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase(); }
function codeFromText_(raw) {
  raw = String(raw || '').trim(); var cand = raw, q = raw.indexOf('?');
  if (raw.indexOf('http') === 0 && q !== -1) {
    raw.substring(q + 1).split('#')[0].split('&').forEach(function (p) { var kv = p.split('='); if (kv[0] === 'code' || kv[0] === 't') cand = decodeURIComponent(kv.slice(1).join('=')); });
  }
  return String(cand).trim();
}
/** Activité (non désactivée) correspondant au code, jusqu'à FACT_GRACE_DAYS jours après sa fin. */
function activityForInvoice_(code) {
  code = String(code || '').trim().toUpperCase(); if (!code) return null;
  var today = day_(new Date()), f = null;
  activitiesRows_().forEach(function (a) {
    if (a.code.toUpperCase() !== code || !a.active) return;
    if (a.fin && today > dayPlus_(a.fin, FACT_GRACE_DAYS)) return;
    f = a;
  });
  return f;
}
function cleanNum_(s) { return String(s || '').replace(/[^A-Za-z0-9\-\/]/g, '').slice(0, 15); }
function numKey_(s) { var k = String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); return /^\d+$/.test(k) ? k.replace(/^0+(?=\d)/, '') : k; } // « 07 » et « 7 » = même numéro
function enqView_(r) { var v = r.v; return { id: String(v[0]), actId: String(v[1]), nom: String(v[7]), prenom: String(v[8]), numero: String(v[13] || ''), valide: String(v[11]) === 'OUI', momo: String(v[14] || ''), admis: String(v[15] || '') !== 'NON' }; }   // admis : accès aux formulaires accordé par l'administrateur (vide = ancien enquêteur, admis)
/** Enquêteur inscrit d'une activité, par son identifiant. */
function enqById_(actId, id) {
  var f = null;
  rowsOf_(enqSheet_(), ENQ_HEADERS.length).forEach(function (r) { if (String(r.v[0]) === String(id) && String(r.v[1]) === String(actId)) f = enqView_(r); });
  return f;
}
/** Liste des enquêteurs inscrits à une activité (ordre d'inscription). */
function enqList_(actId) {
  return rowsOf_(enqSheet_(), ENQ_HEADERS.length).filter(function (r) { return String(r.v[1]) === String(actId); }).map(enqView_);
}
/* ---------- Alertes à l'administrateur (v78) ----------
 * ALERT_EMAILS : adresses (séparées par des virgules) qui reçoivent un courriel à chaque nouvelle inscription d'enquêteur.
 * Vide = l'adresse du compte Google qui a déployé le script. Mettre 'NON' pour désactiver les courriels (le badge de l'application reste). */
var ALERT_EMAILS = 'mourede.associes@outlook.fr';
function alertAdmin_(subject, body) {
  try {
    if (String(ALERT_EMAILS).toUpperCase() === 'NON') return;
    var to = String(ALERT_EMAILS || '').trim() || Session.getEffectiveUser().getEmail();
    if (!to) return;
    MailApp.sendEmail({ to: to, subject: subject, body: body, name: 'Satisfaction – alertes' });
  } catch (e) { /* l'alerte ne doit jamais bloquer l'inscription */ }
}
function alertNewEnq_(a, nom, prenom, numero, retour) {
  alertAdmin_((retour ? '🔁 Enquêteur de retour' : '🆕 Nouvel enquêteur') + ' : ' + nom + ' ' + prenom + ' — ' + a.name,
    (retour ? 'Un enquêteur précédemment refusé s\'est réinscrit avec un nouveau numéro.' : 'Un nouvel enquêteur vient de s\'inscrire et attend votre validation.') + '\n\n' +
    'Activité : ' + a.name + (a.cible ? ' — ' + a.cible : '') + '\n' +
    'Nom et prénom : ' + nom + ' ' + prenom + '\n' +
    'Numéro d\'enquêteur : ' + numero + '\n' +
    'Date : ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') + '\n\n' +
    'Ouvrez la page « Attestations » de l\'application pour l\'admettre (ou le refuser).');
}
/** Compteurs pour le badge de l'application : enquêteurs en attente d'admission (activités ouvertes) et téléphones en attente d'autorisation. */
function handlePendingAlerts(token) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  var live = {}; activitiesRows_().forEach(function (a) { if (a.active) live[a.id] = 1; });
  var enq = 0, tel = 0;
  rowsOf_(enqSheet_(), ENQ_HEADERS.length).forEach(function (r) {
    if (live[String(r.v[1])] && String(r.v[15] || '') === 'NON' && String(r.v[13] || '').trim()) enq++;
  });
  suiviRows_(AP_SHEET, AP_HEADERS).forEach(function (r) { if (live[String(r.v[0])] && String(r.v[3]) === 'ATTENTE') tel++; });
  return { ok: true, enq: enq, tel: tel };
}
/** Inscrit l'enquêteur (ou le retrouve) : le numéro d'enquêteur est unique dans l'activité. À appeler sous verrou. */
function enqUpsert_(a, nom, prenom, numero) {
  var sh = enqSheet_(), rows = rowsOf_(sh, ENQ_HEADERS.length), key = nameKey_(nom, prenom), nk = numKey_(numero), byNum = null, byName = null;
  rows.forEach(function (r) {
    if (String(r.v[1]) !== a.id) return;
    if (nk && numKey_(r.v[13]) === nk) byNum = r;
    if (String(r.v[9]) === key) byName = r;
  });
  if (byNum) {
    if (String(byNum.v[9]) !== key) return { ok: false, error: 'Ce numéro d\'enquêteur (' + numero + ') est déjà attribué à une autre personne. Choisissez un autre numéro.' };
    return { ok: true, created: false, row: byNum.row, id: String(byNum.v[0]), nom: String(byNum.v[7]), prenom: String(byNum.v[8]), numero: String(byNum.v[13]) };
  }
  if (byName) {
    var old = numKey_(byName.v[13]);
    if (old && old !== nk) return { ok: false, error: 'Ce nom et ce prénom sont déjà enregistrés avec le numéro d\'enquêteur ' + String(byName.v[13]) + '.' };
    if (!old && a.numMin && a.numMax && String(byName.v[15] || '') === 'NON') {   // enquêteur refusé (numéro libéré) : nouveau numéro dans la plage uniquement
      var nn_ = /^\d+$/.test(numero) ? parseInt(numero, 10) : 0;
      if (!(nn_ >= a.numMin && nn_ <= a.numMax)) return { ok: false, error: 'Choisissez un numéro d\'enquêteur compris entre ' + a.numMin + ' et ' + a.numMax + '.' };
    }
    if (!old) { sh.getRange(byName.row, 14).setNumberFormat('@').setValue(numero); if (String(byName.v[15] || '') === 'NON') alertNewEnq_(a, nom, prenom, numero, true); } // ancien enquêteur sans numéro : on le complète
    return { ok: true, created: false, row: byName.row, id: String(byName.v[0]), nom: String(byName.v[7]), prenom: String(byName.v[8]), numero: numero };
  }
  var id = newId_('E');
  sh.getRange(sh.getLastRow() + 1, 1, 1, ENQ_HEADERS.length).setNumberFormat('@').setValues([[id, a.id, a.name, a.level, a.cible, a.debut, a.fin, nom, prenom, key, new Date().toISOString(), 'NON', '', numero, '', 'NON']]);
  alertNewEnq_(a, nom, prenom, numero, false);
  return { ok: true, created: true, id: id, nom: nom, prenom: prenom, numero: numero };
}
/** Enquêteur déjà inscrit (lecture seule) : numéro + nom + prénom ; pour les anciens enquêteurs sans numéro, nom + prénom. */
function enqFind_(a, nom, prenom, numero) {
  var key = nameKey_(nom, prenom), nk = numKey_(numero), f = null;
  rowsOf_(enqSheet_(), ENQ_HEADERS.length).forEach(function (r) {
    if (String(r.v[1]) !== a.id || String(r.v[9]) !== key) return;
    var rn = numKey_(r.v[13]); if (rn && nk && rn !== nk) return;
    f = r;
  });
  return f;
}
/** Première connexion de l'enquêteur : nom, prénom et numéro d'enquêteur (accès par le code de son activité). */
/** Tableau de bord de l'enquêteur inscrit : par cible, questionnaires validés, rejetés, objectif et reste à atteindre sur la période. */
/** Numéro MTN MoMo : exactement 8 chiffres (sans 01 ni indicatif). */
function cleanMomo_(x) { var t = String(x == null ? '' : x).replace(/[\s.\-]/g, ''); return /^\d{8}$/.test(t) ? t : ''; }
function enqSetMomo_(actId, enqId, momo) {
  var sh = enqSheet_(), ok = false;
  rowsOf_(sh, ENQ_HEADERS.length).forEach(function (r) { if (String(r.v[0]) === String(enqId) && String(r.v[1]) === String(actId)) { sh.getRange(r.row, 15).setNumberFormat('@').setValue(momo); ok = true; } });
  return ok;
}
var PAY_SHEET = 'Paiements', PAY_HEADERS = ['IdActivité', 'IdEnquêteur', 'Montant', 'Statut', 'Date', 'Par', 'NumeroMoMo'];
/** Paiement enregistré (statut PAYE) d'un enquêteur pour une activité, ou null. */
function paymentOf_(actId, enqId) {
  var f = null; suiviRows_(PAY_SHEET, PAY_HEADERS).forEach(function (r) { if (String(r.v[0]) === String(actId) && String(r.v[1]) === String(enqId) && String(r.v[3]) === 'PAYE') f = { montant: Number(r.v[2]) || 0, date: String(r.v[4]), par: String(r.v[5]), momo: String(r.v[6]), row: r.row }; });
  return f;
}

/* ---------- v54 : paiement coché CENTRE PAR CENTRE ---------- */
var PAYC_SHEET = 'PaiementsCentres', PAYC_HEADERS = ['IdActivité', 'IdEnquêteur', 'Centre', 'Montant', 'Statut', 'Date', 'Par'];
/** Paiements par centre (statut PAYE) d'une activité : { idEnquêteur : { clé du centre : { centre, montant, date, par, row } } }. */
function payCentresMap_(actId) {
  var m = {};
  suiviRows_(PAYC_SHEET, PAYC_HEADERS).forEach(function (r) {
    if (String(r.v[0]) !== String(actId) || String(r.v[4]) !== 'PAYE') return;
    var k = String(r.v[1]); (m[k] = m[k] || {})[strip_(r.v[2])] = { centre: String(r.v[2]), montant: Number(r.v[3]) || 0, date: String(r.v[5]), par: String(r.v[6]), row: r.row };
  });
  return m;
}
/** Situation de paiement d'un enquêteur calculé (e) : paiement global éventuel (glob) + centres cochés (pc). */
function payStatusOf_(e, glob, pc) {
  pc = pc || {};
  var cs = [], nbPay = 0, sum = 0, last = '', nbDu = 0;
  (e.centresDetail || []).forEach(function (c) {
    var mt = Math.round(Number(c.montant) || 0), p = glob ? { montant: mt, date: glob.date } : (pc[strip_(c.centre)] || null);
    if (mt > 0) nbDu++;
    if (p) { nbPay++; sum += glob ? mt : p.montant; if (String(p.date) > last) last = String(p.date); }
    cs.push({ centre: c.centre, montant: mt, complet: !!c.complet, paye: !!p, date: p ? String(p.date) : '' });
  });
  if (glob) return { paye: true, partiel: false, montantPaye: glob.montant, datePaye: glob.date, centres: cs, nbCentresPayes: nbPay, nbCentres: cs.length, payeGlobal: true };
  var all = cs.length > 0 && nbDu > 0 && cs.every(function (c) { return c.montant <= 0 || c.paye; });
  return { paye: all, partiel: !all && sum > 0, montantPaye: sum, datePaye: last, centres: cs, nbCentresPayes: nbPay, nbCentres: cs.length, payeGlobal: false };
}
/** Le comptable coche (ou décoche) le paiement de centres : items = [{ enqId, centre }]. Le montant est recalculé par le serveur. */
function handleComptaPayCentres(token, actId, items, paid) {
  var c = comptaAccess_(token); if (!c.ok) return c; if (!c.canPay) return { ok: false, error: 'Seul le comptable peut enregistrer un paiement.' };
  if (!comptaActOk_(c, actId)) return { ok: false, error: 'Cette activité ne vous est pas confiée.' };
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  if (!(items instanceof Array) || !items.length) return { ok: false, error: 'Aucun centre sélectionné.' };
  paid = (paid === true || paid === 'true' || paid === 1 || paid === '1');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var comp = suiviCompute_(act), byId = {}; comp.enqueteurs.forEach(function (e) { if (e.id) byId[String(e.id)] = e; });
    var sh = tsheet_(PAYC_SHEET, PAYC_HEADERS), pcm = payCentresMap_(actId), done = 0, skipped = 0, now = new Date().toISOString(), rows = [];
    items.slice(0, 500).forEach(function (it) {
      var eid = String(it && it.enqId || ''), key = strip_(it && it.centre), me = byId[eid];
      if (!me || !key) { skipped++; return; }
      if (paymentOf_(actId, eid)) { skipped++; return; } // déjà payé en totalité (paiement global) : à annuler d'abord
      var det = null; (me.centresDetail || []).forEach(function (cd) { if (strip_(cd.centre) === key) det = cd; });
      if (!det) { skipped++; return; }
      var ex = (pcm[eid] || {})[key];
      if (!paid) { if (ex) { sh.getRange(ex.row, 5, 1, 3).setNumberFormat('@').setValues([['ANNULE', now, c.label]]); delete pcm[eid][key]; done++; } return; }
      if (ex) return;
      var mt = Math.round(Number(det.montant) || 0); if (mt <= 0) { skipped++; return; }
      rows.push([String(actId), eid, String(det.centre), String(mt), 'PAYE', now, c.label]); (pcm[eid] = pcm[eid] || {})[key] = { row: 0 }; done++;
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, PAYC_HEADERS.length).setNumberFormat('@').setValues(rows);
    SpreadsheetApp.flush(); return { ok: true, done: done, skipped: skipped };
  } finally { lock.releaseLock(); }
}
/** L'enquêteur ajoute ou modifie son numéro MTN MoMo (8 chiffres). */
function handleSetMomo(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var en = enqById_(a.id, d.id); if (!en) return { ok: false, error: 'ENQ_INVALID' };
  var m = cleanMomo_(d.momo); if (!m) return { ok: false, error: 'Le numéro MTN MoMo doit comporter exactement 8 chiffres (sans le 01).' };
  if (!isPrincipal_(a.id, en.id, d.dev)) return { ok: false, error: MSG_PRINCIPAL };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { enqSetMomo_(a.id, en.id, m); SpreadsheetApp.flush(); return { ok: true, momo: m }; } finally { lock.releaseLock(); }
}
/** L'administrateur voit le tableau de bord d'un enquêteur tel que son téléphone principal l'affiche (lecture seule : aucun téléphone enregistré). */
// Vue administrateur : TOUS les tableaux de bord d'une activité en un seul appel (un seul calcul, chaque feuille lue une seule fois)
function handleAdminVoirAct(token, actId) {
  var c = suiviAccess_(token, actId, 'conf'); if (!c.ok) return c;
  if (!c.admin) return { ok: false, error: "Réservé à l'administrateur." };
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  LECTURES_ = {};   // lecture seule : les feuilles lues sont gardées en mémoire le temps de cet appel
  try {
    var calc = suiviCompute_(act), vues = {}, liste = enqList_(act.id);
    liste.forEach(function (x) { vues[x.id] = handleMyCounts({ id: x.id }, act, calc); });
    return { ok: true, enqueteurs: liste.map(function (x) { return { id: x.id, nom: x.nom, prenom: x.prenom, numero: x.numero }; }), vues: vues };
  } finally { LECTURES_ = null; }
}
function handleMyCounts(d, vue, calc) {   // vue : activité consultée par l'administrateur (jamais fournie par le client)
  var a = vue || activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var en = enqById_(a.id, d.id); if (!en) return { ok: false, error: 'ENQ_INVALID' };
  var act = actById_(a.id); if (!act) return { ok: false, error: 'ACT_INVALID' };
  var appareil = vue ? 'OK' : devCheck_(a.id, en.id, d.dev), c = calc || suiviCompute_(act), me = null, pay = paymentOf_(a.id, en.id);
  c.enqueteurs.forEach(function (e) { if (String(e.id) === String(en.id)) me = e; });
  var pst = me ? payStatusOf_(me, pay, payCentresMap_(a.id)[String(en.id)] || {}) : null, centresOut = [];
  if (me && me.centresDetail) me.centresDetail.forEach(function (cd, i) { var o = {}; Object.keys(cd).forEach(function (k) { o[k] = cd[k]; }); o.paye = !!(pst && pst.centres[i] && pst.centres[i].paye); o.datePaye = pst && pst.centres[i] ? pst.centres[i].date : ''; centresOut.push(o); });
  var cibles = {};
  c.forms.forEach(function (f) {
    var v = me ? (me.valid[f] || 0) : 0, r = me ? (me.rej[f] || 0) : 0, o = me && me.objByForm[f] !== undefined ? me.objByForm[f] : null;
    cibles[f] = { valides: v, rejetes: r, objectif: o, reste: o === null ? null : Math.max(0, o - v), montant: me && me.montantByForm ? (me.montantByForm[f] || 0) : 0 };
  });
  // Chiffres de CE téléphone uniquement (l'identifiant envoyé par l'appareil est comparé à ses 4 derniers caractères, parmi les seuls téléphones de ce compte)
  var tel = null, dv4 = String(d.dev || '').slice(-4);
  if (me && dv4) {
    (me.appareils || []).forEach(function (ap) { if (ap.code && ap.code === dv4) tel = { n: ap.n, code: ap.code, total: ap.total, valid: ap.valid, rej: ap.rej, first: ap.first, last: ap.last, byForm: ap.byForm || {}, today: ap.today || { total: 0, valid: 0, rej: 0 }, centres: [] }; });
    if (tel) (me.appareilsCentres || []).forEach(function (ac) { if (ac.code === tel.code) tel.centres.push({ centre: ac.centre, cibles: ac.cibles }); });
  }
  // v82 : un téléphone ASSOCIÉ ne voit que son propre travail ; le téléphone PRINCIPAL voit le travail de tous les téléphones du compte (objectifs, centres, paiement, MoMo)
  var isP = vue ? true : isPrincipal_(a.id, en.id, d.dev);
  var secOut = null;   // v104 : sections de l'enquêteur, avec quota, reçus et reste (pour l'informer)
  try {
    if (c.sections && c.sections.actif) {
      var mineS = sectionAssign_(a.id)[String(en.id)] || [], byN = {}; c.sections.sections.forEach(function (o) { byN[o.name] = o; });
      secOut = mineS.map(function (nm) { var o = byN[nm]; if (!o) return null; var ci = {}; c.sections.forms.forEach(function (f) { var q = o.quotas[f] || 0; if (q > 0) ci[f] = { quota: q, recus: o.recus[f] || 0, reste: Math.max(0, q - (o.recus[f] || 0)) }; }); return { name: nm, cibles: ci, complet: !!o.complet }; }).filter(Boolean);
    }
  } catch (e0) { secOut = null; }
  if (!isP) {
    cibles = {}; c.forms.forEach(function (f) { var x = (tel && tel.byForm && tel.byForm[f]) || {}; cibles[f] = { valides: x.valid || 0, rejetes: x.rej || 0, objectif: null, reste: null }; });
    centresOut = []; pay = null; pst = null;
  }
  return { ok: true, section: secOut, principal: isP, appareil: appareil, tel: tel, momo: isP ? en.momo : '', paiement: pay ? { montant: pay.montant, date: pay.date, momo: pay.momo } : (pst && pst.paye ? { montant: pst.montantPaye, date: pst.datePaye, momo: en.momo || '' } : null), paiementPartiel: pst && pst.partiel ? pst.montantPaye : 0, cibles: cibles, mins: c.mins, debut: act.debut || '', fin: act.fin || '', joursRestants: c.totalDays ? Math.max(0, c.totalDays - c.elapsed) : null,
    rejDuree: me ? me.rejDuree : 0, rejInterv: me ? me.rejInterv : 0, rejPlafond: me ? me.rejPlafond : 0,
    maxima: maxOf_(a.id), quotaGlobal: c.quotaGlobal, plafonds: plafondsOf_(a.id), niveau: act.level || '',
    quotas: isP ? c.quotas : {}, montantCentre: c.mins.montantCentre, modeCentre: isP && !(c.paiement && c.paiement.mode === 'global') && !!(c.mins.montantCentre > 0 && Object.keys(c.quotas).length), centres: centresOut, gain: isP && me && me.inscrit ? (Number(me.aPayer) || 0) : null, montantDefini: !!(c.paiement && c.paiement.defini), montantMax: isP && c.paiement && c.paiement.defini && c.paiement.mode !== 'centre' ? c.paiement.partParEnq : null };
}
/** v73 : centres (zones sanitaires) déjà collectés par un AUTRE enquêteur de l'activité : { clé normalisée : libellé }. */
function centresAutres_(actId, enqId) {
  var out = {}, ss = SpreadsheetApp.getActiveSpreadsheet();
  [SHEET_USAGERS, SHEET_COGECS].forEach(function (nm) {
    var sh = ss.getSheetByName(nm); if (!sh || sh.getLastRow() < 2) return;
    var hm = buildHeaderMap_(sh).map; if (!hm[ACT_ID_COL] || !hm[ENQ_ID_COL]) return;
    var cenC = hm['Structure'] ? 'Structure' : (hm['fs'] ? 'fs' : ''); if (!cenC) return;
    var ids = readColumn_(sh, hm, ACT_ID_COL), eids = readColumn_(sh, hm, ENQ_ID_COL), cv = readColumn_(sh, hm, cenC);
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i]) !== String(actId) || !eids[i] || String(eids[i]) === String(enqId)) continue;
      var k = strip_(cv[i]); if (k && !out[k]) out[k] = String(cv[i]).trim();
    }
  });
  return out;
}
/** v73 : liste des centres déjà pris par d'autres enquêteurs (le formulaire les retire de la liste). Vide pour un hôpital. */
function handleCentresPris(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  if (a.level === 'hopital') return { ok: true, pris: [] };
  var en = enqById_(a.id, d.id); if (!en) return { ok: false, error: 'ENQ_INVALID' };
  var m = centresAutres_(a.id, en.id);
  return { ok: true, pris: Object.keys(m).map(function (k) { return m[k]; }) };
}
/** v71 : numéros d'enquêteur de l'activité (plage fixée par l'administrateur) et numéros déjà pris. */
function handleEnqNumeros(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var taken = [];
  rowsOf_(enqSheet_(), ENQ_HEADERS.length).forEach(function (r) {
    if (String(r.v[1]) !== a.id) return;
    var k = numKey_(r.v[13]); if (/^\d+$/.test(k)) taken.push(parseInt(k, 10));
  });
  return { ok: true, min: a.numMin || 0, max: a.numMax || 0, taken: taken };
}
/** v71 : l'enquêteur inscrit est-il admis par l'administrateur à voir les formulaires ? */
function handleEnqStatus(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var e = d.id ? enqById_(a.id, d.id) : null;
  var ap = (e && d.dev) ? devCheck_(a.id, e.id, d.dev) : 'OK';   // téléphone : OK, ATTENTE (décision de l'administrateur) ou REFUSE
  return { ok: true, known: !!e, admis: !!(e && e.admis), appareil: ap, numero: e ? e.numero : '', principal: !e || isPrincipal_(a.id, e.id, d.dev) };
}
/** v79 : comptes enquêteurs existants de l'activité (nom, prénom, numéro) proposés à un téléphone qui veut s'y associer. */
function handleEnqLinkList(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var list = enqList_(a.id).filter(function (e) { return e.numero && e.admis; }).map(function (e) { return { id: e.id, nom: e.nom, prenom: e.prenom, numero: e.numero }; });
  list.sort(function (x, y) { var nx = parseInt(numKey_(x.numero), 10), ny = parseInt(numKey_(y.numero), 10); return (isNaN(nx) ? 1e9 : nx) - (isNaN(ny) ? 1e9 : ny) || String(x.nom).localeCompare(String(y.nom), 'fr'); });
  return { ok: true, list: list };
}
/** v79 : ce téléphone demande à rejoindre un compte enquêteur existant ; il reste « ATTENTE » jusqu'à la décision de l'administrateur (onglet Téléphones + badge + courriel). */
function handleEnqLink(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var dev = String(d.dev || '').trim(); if (!dev) return { ok: false, error: 'Téléphone non identifié : rechargez la page et réessayez.' };
  var e = d.id ? enqById_(a.id, d.id) : null;
  if (!e || !e.numero || !e.admis) return { ok: false, error: "Ce compte n'est plus disponible. Actualisez la liste." };
  var rows = suiviRows_(AP_SHEET, AP_HEADERS).filter(function (r) { return String(r.v[0]) === String(a.id); }), mine = false, nAut = 0, autre = false;
  rows.forEach(function (r) {
    var same = String(r.v[1]) === String(e.id);
    if (String(r.v[2]) === dev) { if (same) mine = true; else if (String(r.v[3]) === 'AUTORISE') autre = true; }
    if (same && String(r.v[3]) === 'AUTORISE') nAut++;
  });
  if (autre) return { ok: false, error: 'Ce téléphone est déjà autorisé sur un autre compte enquêteur de cette activité. Contactez l\'administrateur.' };
  if (!mine && nAut >= MAX_APPAREILS) return { ok: false, error: 'Ce compte a déjà ' + MAX_APPAREILS + ' téléphones autorisés. Contactez l\'administrateur.' };
  var ap = devCheck_(a.id, e.id, dev);
  if (!mine && ap === 'ATTENTE') alertAdmin_('📱 Un téléphone veut se connecter au compte de ' + e.nom + ' ' + e.prenom + ' — ' + a.name,
    'Un téléphone demande à se connecter à un compte enquêteur existant.\n\nActivité : ' + a.name + (a.cible ? ' — ' + a.cible : '') + '\nCompte : ' + e.nom + ' ' + e.prenom + ' (N° ' + e.numero + ')\nTéléphone (4 derniers caractères) : ' + dev.slice(-4) + '\nDate : ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') + '\n\nOuvrez Suivi > Téléphones pour l\'autoriser ou le refuser.');
  return { ok: true, id: e.id, nom: e.nom, prenom: e.prenom, numero: e.numero, appareil: ap, admis: e.admis, activite: a.name, principal: isPrincipal_(a.id, e.id, dev) };
}
/** v71 : l'administrateur admet (ou retire l'accès) un ou plusieurs enquêteurs aux formulaires. */
function handleSetEnqAdmis(token, ids, admis) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  ids = (ids || []).map(String); if (!ids.length) return { ok: false, error: 'Aucun enquêteur sélectionné.' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = enqSheet_(), n = 0, liberes = [];
    rowsOf_(sh, ENQ_HEADERS.length).forEach(function (r) {
      if (ids.indexOf(String(r.v[0])) < 0) return;
      if (admis) {
        // Un enquêteur refusé a perdu son numéro : il doit se réinscrire en choisissant un numéro encore disponible avant d'être admis.
        if (!String(r.v[13] || '').trim() && String(r.v[15] || '') === 'NON') return;
        sh.getRange(r.row, 16).setNumberFormat('@').setValue('OUI'); n++;
      } else {
        // Refus : l'enquêteur est désactivé (plus d'accès aux formulaires) ET son numéro est libéré pour un autre enquêteur.
        var num = String(r.v[13] || '').trim();
        sh.getRange(r.row, 16).setNumberFormat('@').setValue('NON');
        if (num) { sh.getRange(r.row, 14).setNumberFormat('@').setValue(''); liberes.push(num); }
        n++;
      }
    });
    SpreadsheetApp.flush();
    if (admis && !n) return { ok: false, error: "Cet enquêteur n'a plus de numéro (il a été refusé). Il doit d'abord se réinscrire en choisissant un numéro disponible." };
    return { ok: true, n: n, liberes: liberes };
  } finally { lock.releaseLock(); }
}
function handleRegisterEnqueteur(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var nom = fmtNom_(d.nom), prenom = fmtPrenom_(d.prenom), numero = cleanNum_(d.numero);
  if (!nom || !prenom) return { ok: false, error: 'Indiquez votre nom et votre prénom.' };
  if (!numero) return { ok: false, error: 'Indiquez votre numéro d\'enquêteur (lettres, chiffres et tirets).' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (linkedAs_(a.id, d.dev)) return { ok: false, error: MSG_PRINCIPAL };   // téléphone associé : aucune création ni modification de compte
    var exist_ = enqFind_(a, nom, prenom, numero);
    if (exist_ && exist_.v[0] && !isPrincipal_(a.id, exist_.v[0], d.dev)) return { ok: false, error: 'Ce compte existe déjà sur un autre téléphone. Choisissez « Se connecter à un compte existant » : l\'administrateur autorisera ce téléphone.' };
    if (a.numMin && a.numMax && (!exist_ || !numKey_(exist_.v[13]))) {   // nouveau (ou enquêteur refusé, sans numéro) : le numéro doit être dans la plage fixée par l'administrateur
      var nn = /^\d+$/.test(numero) ? parseInt(numero, 10) : 0;
      if (!(nn >= a.numMin && nn <= a.numMax)) return { ok: false, error: 'Choisissez un numéro d\'enquêteur compris entre ' + a.numMin + ' et ' + a.numMax + '.' };
    }
    var u = enqUpsert_(a, nom, prenom, numero); if (!u.ok) return u;
    var mo = String(d.momo == null ? '' : d.momo).trim();
    if (mo) { var m8 = cleanMomo_(mo); if (!m8) return { ok: false, error: 'Le numéro MTN MoMo doit comporter exactement 8 chiffres (sans le 01).' }; enqSetMomo_(a.id, u.id, m8); }
    SpreadsheetApp.flush();
    var ap = devCheck_(a.id, u.id, d.dev);
    return { ok: true, id: u.id, nom: u.nom, prenom: u.prenom, numero: u.numero, created: u.created, activite: a.name, appareil: ap, momo: (enqById_(a.id, u.id) || {}).momo || '' };
  } finally { lock.releaseLock(); }
}

/* ---------- Facture d'un superviseur (v60) : dépôt depuis son compte, avec son nom et prénom ---------- */
function supFactureAccess_(token, actId) {
  var s = token ? findSession_(token) : null; if (!s) return { ok: false, error: 'Session invalide ou expirée, reconnectez-vous.' };
  var a = findAccountRow_(s.username); if (!a || a.data[8] === 'NON') return { ok: false, error: 'Compte désactivé ou introuvable.' };
  if (normLevel_(a.data[2]) === 'admin') return { ok: false, error: "Le compte administrateur ne dépose pas de facture." };
  var am = assignedActs_(a.data), list = activitiesRows_().filter(function (x) { return !am || am[x.id]; });
  if (actId) { var act = list.filter(function (x) { return x.id === String(actId); })[0]; if (!act) return { ok: false, error: "Cette activité ne vous est pas assignée." }; return { ok: true, user: String(a.data[0]).trim(), act: act, list: list, label: String(a.data[6] || '') }; }
  return { ok: true, user: String(a.data[0]).trim(), list: list, label: String(a.data[6] || '') };
}
function handleSupFactureActs(token) {
  var c = supFactureAccess_(token, ''); if (!c.ok) return c;
  var today = day_(new Date());
  return { ok: true, activities: c.list.filter(function (x) { return x.active && (!x.fin || today <= dayPlus_(x.fin, FACT_GRACE_DAYS)); }).map(actSummary_) };
}
function handleSubmitFactureSup(token, actId, nom, prenom, files) {
  var c = supFactureAccess_(token, actId); if (!c.ok) return c;
  return handleSubmitFacture({ code: c.act.code, nom: nom, prenom: prenom, numero: 'S-' + sha256Hex_('sup:' + c.user).slice(0, 8), files: files });
}
function handleMatchFactureCode(rawText) {
  var cand = codeFromText_(rawText); if (!cand) return { ok: false, error: 'QR code vide.' };
  var a = activityForInvoice_(cand);
  if (!a) return { ok: false, error: "Ce code ne correspond à aucune activité ouverte au dépôt de factures (activité inconnue, désactivée ou terminée depuis trop longtemps)." };
  return { ok: true, activity: activityPublic_(a), label: a.name + (a.cible ? ' — ' + a.cible : '') };
}
/** Dépôt d'une ou plusieurs factures PDF par un enquêteur (accès par le code de son activité). */
function handleSubmitFacture(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var nom = fmtNom_(d.nom), prenom = fmtPrenom_(d.prenom);
  var numero = cleanNum_(d.numero);
  if (!nom || !prenom) return { ok: false, error: 'Indiquez votre nom et votre prénom.' };
  if (!numero) return { ok: false, error: 'Indiquez votre numéro d\'enquêteur.' };
  var files = d.files || [];
  if (!files.length) return { ok: false, error: 'Ajoutez au moins une facture au format PDF.' };
  if (files.length > FACT_MAX_FILES) return { ok: false, error: 'Maximum ' + FACT_MAX_FILES + ' factures par envoi.' };
  var blobs = [];
  for (var i = 0; i < files.length; i++) {
    var bytes;
    try { bytes = Utilities.base64Decode(String(files[i].b64 || '')); } catch (e) { return { ok: false, error: 'Fichier illisible : ' + cleanName_(files[i].name) }; }
    if (!bytes.length || bytes.length > FACT_MAX_BYTES) return { ok: false, error: 'La facture « ' + cleanName_(files[i].name) + ' » dépasse ' + Math.round(FACT_MAX_BYTES / 1048576) + ' Mo ou est vide.' };
    if (!(bytes[0] === 37 && bytes[1] === 80 && bytes[2] === 68 && bytes[3] === 70)) return { ok: false, error: 'La facture « ' + cleanName_(files[i].name) + ' » n\'est pas un fichier PDF.' };
    var orig = cleanName_(files[i].name).replace(/[\\\/:*?"<>|]+/g, '-').replace(/\.pdf$/i, '').slice(0, 60) || 'facture';
    blobs.push({ bytes: bytes, name: orig, b64: String(files[i].b64 || '').replace(/\s+/g, '') });
  }
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var fsh = tsheet_(FACT_SHEET_NAME, FACT_HEADERS), u = enqUpsert_(a, nom, prenom, numero);
    if (!u.ok) return u;
    var eid = u.id; nom = u.nom; prenom = u.prenom;
    var have = rowsOf_(fsh, FACT_HEADERS.length).filter(function (r) { return String(r.v[1]) === eid; }).length;
    if (have + blobs.length > FACT_MAX_PER_ENQ) return { ok: false, error: 'Limite de ' + FACT_MAX_PER_ENQ + ' factures atteinte pour cet enquêteur.' };
    var now = new Date().toISOString();
    blobs.forEach(function (b) {
      var fid = newId_('F');
      storeFichier_(fid, b.b64);
      fsh.getRange(fsh.getLastRow() + 1, 1, 1, FACT_HEADERS.length).setNumberFormat('@').setValues([[fid, eid, b.name + '.pdf', 'SHEET', String(b.bytes.length), now]]);
    });
    SpreadsheetApp.flush();
    return { ok: true, nom: nom, prenom: prenom, ajoutees: blobs.length, total: have + blobs.length, activite: a.name };
  } finally { lock.releaseLock(); }
}
/** Pour l'enquêteur : renvoie les données de SON attestation, uniquement si l'administrateur l'a validée.
 *  Accès : code de l'activité + nom + prénom (les mêmes que pour le dépôt). */
function handleGetAttestation(d) {
  var a = activityForInvoice_(d.code); if (!a) return { ok: false, error: 'ACT_INVALID' };
  var nom = fmtNom_(d.nom), prenom = fmtPrenom_(d.prenom);
  if (!nom || !prenom) return { ok: false, error: 'Indiquez votre nom et votre prénom.' };
  var ex = enqFind_(a, nom, prenom, cleanNum_(d.numero));
  if (!ex) return { ok: true, status: 'inconnu' };
  var nf = rowsOf_(tsheet_(FACT_SHEET_NAME, FACT_HEADERS), FACT_HEADERS.length).filter(function (r) { return String(r.v[1]) === String(ex.v[0]); }).length;
  if (String(ex.v[11]) !== 'OUI') return { ok: true, status: 'attente', factures: nf, nom: String(ex.v[7]), prenom: String(ex.v[8]) };
  var p = attestParamsMap_()[a.id];
  if (!p || !p.dateSignature) return { ok: true, status: 'attente', factures: nf, nom: String(ex.v[7]), prenom: String(ex.v[8]) };
  var fn = attFonctionMap_()[String(ex.v[0])] || attFonctionDefault_(ex.v[13]);
  return { ok: true, status: 'valide', nom: String(ex.v[7]), prenom: String(ex.v[8]), level: a.level, cible: a.cible, debut: a.debut, fin: a.fin, fonction: fn, params: attParamsForFonction_(p, attParamsFMap_()[a.id], fn) };
}
function attestParamsMap_() {
  var m = {};
  rowsOf_(tsheet_(ATT_SHEET_NAME, ATT_HEADERS), ATT_HEADERS.length).forEach(function (r) {
    var v = r.v; m[String(v[0])] = { libelle: String(v[1] || ''), debut: day_(v[2]), fin: day_(v[3]), annee: String(v[4] || ''), lieu: String(v[5] || ''), dateSignature: day_(v[6]), qualite: String(v[7] || ''), cadre: String(v[9] || ''), cadreAutre: String(v[10] || '') };
  });
  return m;
}
/** Liste complète pour l'administrateur : activités (avec paramètres d'attestation), enquêteurs et leurs factures. */
function handleListEnqueteurs(token) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  var live = {}; activitiesRows_().forEach(function (a) { live[a.id] = a; });
  var params = attestParamsMap_(), paramsF = attParamsFMap_(), fonc = attFonctionMap_(), fm = {}, acts = {}, enq = [];
  rowsOf_(tsheet_(FACT_SHEET_NAME, FACT_HEADERS), FACT_HEADERS.length).forEach(function (r) {
    var k = String(r.v[1]); (fm[k] = fm[k] || []).push({ id: String(r.v[0]), name: String(r.v[2]), size: Number(r.v[4]) || 0, date: String(r.v[5]) });
  });
  rowsOf_(enqSheet_(), ENQ_HEADERS.length).forEach(function (r) {
    var v = r.v, aid = String(v[1]);
    if (!acts[aid]) {
      var l = live[aid];
      acts[aid] = l ? { id: aid, name: l.name, level: l.level, cible: l.cible, debut: l.debut, fin: l.fin, active: l.active, supprimee: false }
                    : { id: aid, name: String(v[2]), level: String(v[3]), cible: String(v[4]), debut: day_(v[5]), fin: day_(v[6]), active: false, supprimee: true };
      acts[aid].params = params[aid] || null; acts[aid].paramsF = paramsF[aid] || {};
    }
    enq.push({ id: String(v[0]), actId: aid, nom: String(v[7]), prenom: String(v[8]), numero: String(v[13] || ''), created: String(v[10]), valide: String(v[11]) === 'OUI', valideLe: String(v[12] || ''), fonction: fonc[String(v[0])] || attFonctionDefault_(v[13]), admis: String(v[15] || '') !== 'NON', factures: (fm[String(v[0])] || []) });
  });
  var list = Object.keys(acts).map(function (k) { return acts[k]; });
  // les activités encore ouvertes sans enquêteur sont aussi proposées (pour régler leurs paramètres à l'avance)
  Object.keys(live).forEach(function (k) { if (!acts[k]) { var l = live[k]; list.push({ id: k, name: l.name, level: l.level, cible: l.cible, debut: l.debut, fin: l.fin, active: l.active, supprimee: false, params: params[k] || null, paramsF: paramsF[k] || {} }); } });
  list.sort(function (x, y) { return (x.debut || '') < (y.debut || '') ? 1 : (x.debut || '') > (y.debut || '') ? -1 : 0; });
  return { ok: true, activities: list, enqueteurs: enq };
}
function handleGetFacture(token, id) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  var f = rowsOf_(tsheet_(FACT_SHEET_NAME, FACT_HEADERS), FACT_HEADERS.length).filter(function (r) { return String(r.v[0]) === String(id); })[0];
  if (!f) return { ok: false, error: 'Facture introuvable.' };
  if (String(f.v[3]) === 'SHEET') {
    var b64 = readFichier_(id);
    return b64 ? { ok: true, name: String(f.v[2]), b64: b64 } : { ok: false, error: 'Contenu de la facture introuvable dans la feuille ' + FICH_SHEET_NAME + '.' };
  }
  try { var b = DriveApp.getFileById(String(f.v[3])).getBlob(); return { ok: true, name: String(f.v[2]), b64: Utilities.base64Encode(b.getBytes()) }; } // anciennes factures stockées sur Drive
  catch (e) { return { ok: false, error: "Fichier introuvable (supprimé ?)." }; }
}
/** Valide ou retire la validation de l'attestation d'une liste d'enquêteurs. */
function handleSetAttestationValide(token, ids, valide) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  if (!ids || !ids.length) return { ok: false, error: 'Aucun enquêteur.' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = enqSheet_(), set = {}; ids.forEach(function (i) { set[String(i)] = 1; });
    var n = 0, now = new Date().toISOString();
    rowsOf_(sh, ENQ_HEADERS.length).forEach(function (r) {
      if (!set[String(r.v[0])]) return;
      sh.getRange(r.row, 12, 1, 2).setNumberFormat('@').setValues([[valide ? 'OUI' : 'NON', valide ? now : '']]); n++;
    });
    return { ok: true, modifies: n, date: valide ? now : '' };
  } finally { lock.releaseLock(); }
}
function handleUpdateEnqueteur(token, id, nom, prenom) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  nom = fmtNom_(nom); prenom = fmtPrenom_(prenom);
  if (!nom || !prenom) return { ok: false, error: 'Nom et prénom obligatoires.' };
  var sh = enqSheet_(), rows = rowsOf_(sh, ENQ_HEADERS.length), me = null, key = nameKey_(nom, prenom);
  rows.forEach(function (r) { if (String(r.v[0]) === String(id)) me = r; });
  if (!me) return { ok: false, error: 'Enquêteur introuvable.' };
  if (rows.some(function (r) { return String(r.v[0]) !== String(id) && String(r.v[1]) === String(me.v[1]) && String(r.v[9]) === key; })) return { ok: false, error: 'Un autre enquêteur de cette activité porte déjà ce nom et ce prénom.' };
  sh.getRange(me.row, 8, 1, 3).setNumberFormat('@').setValues([[nom, prenom, key]]);
  return { ok: true, nom: nom, prenom: prenom };
}
function handleDeleteFacture(token, id) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  var sh = tsheet_(FACT_SHEET_NAME, FACT_HEADERS), f = rowsOf_(sh, FACT_HEADERS.length).filter(function (r) { return String(r.v[0]) === String(id); })[0];
  if (!f) return { ok: false, error: 'Facture introuvable.' };
  trashFactureFile_(f.v[3], f.v[0]); sh.deleteRow(f.row);
  return { ok: true };
}
function handleDeleteEnqueteur(token, id) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var fsh = tsheet_(FACT_SHEET_NAME, FACT_HEADERS), rows = rowsOf_(fsh, FACT_HEADERS.length);
    for (var i = rows.length - 1; i >= 0; i--) if (String(rows[i].v[1]) === String(id)) { trashFactureFile_(rows[i].v[3], rows[i].v[0]); fsh.deleteRow(rows[i].row); }
    var esh = enqSheet_(), e = rowsOf_(esh, ENQ_HEADERS.length).filter(function (r) { return String(r.v[0]) === String(id); })[0];
    if (!e) return { ok: false, error: 'Enquêteur introuvable.' };
    esh.deleteRow(e.row);
    return { ok: true };
  } finally { lock.releaseLock(); }
}
/** Paramètres modifiables de l'attestation d'une activité (zone / hôpital affiché, dates, année, lieu et date de signature). */
function handleSaveAttestParams(token, p) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  p = p || {}; var id = String(p.actId || '').trim(); if (!id) return { ok: false, error: 'Activité inconnue.' };
  var rx = /^\d{4}-\d{2}-\d{2}$/, debut = String(p.debut || ''), fin = String(p.fin || ''), ds = String(p.dateSignature || ''), annee = String(p.annee || '').trim();
  if ((debut && !rx.test(debut)) || (fin && !rx.test(fin)) || (ds && !rx.test(ds))) return { ok: false, error: 'Date invalide.' };
  if (debut && fin && fin < debut) return { ok: false, error: 'La date de fin précède la date de début.' };
  if (annee && !/^\d{4}$/.test(annee)) return { ok: false, error: 'Année invalide.' };
  var cadre = String(p.cadre || ''), cadreAutre = cleanName_(p.cadreAutre).slice(0, 60);
  if (['zone', 'hz', 'chd', 'cs', 'autre'].indexOf(cadre) < 0) cadre = '';
  if (cadre === 'autre' && !/^(du|des|de la|de l['’]|d['’])/i.test(cadreAutre)) return { ok: false, error: 'Le type de structure doit commencer par « du », « de la », « de l’ » ou « des ».' };
  if (cadre !== 'autre') cadreAutre = '';
  var row = [id, cleanName_(p.libelle).slice(0, 80), debut, fin, annee, cleanName_(p.lieu).slice(0, 60), ds, '', new Date().toISOString(), cadre, cadreAutre];
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = tsheet_(ATT_SHEET_NAME, ATT_HEADERS), ex = rowsOf_(sh, ATT_HEADERS.length).filter(function (r) { return String(r.v[0]) === id; })[0];
    if (sh.getRange(1, 10).getValue() === '') sh.getRange(1, 10, 1, 2).setValues([['Cadre', 'CadreAutre']]); // anciennes feuilles : ajoute les deux colonnes
    sh.getRange(ex ? ex.row : sh.getLastRow() + 1, 1, 1, ATT_HEADERS.length).setNumberFormat('@').setValues([row]);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/** v63 : fonction exercée par une ou plusieurs personnes (enquêteur / superviseur / coordonnateur) : détermine le texte de l'attestation. */
function handleSetAttestFonction(token, ids, fonction) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  fonction = String(fonction || ''); if (ATT_FONCTIONS.indexOf(fonction) < 0) return { ok: false, error: 'Fonction inconnue.' };
  if (!ids || !ids.length) return { ok: false, error: 'Aucune personne.' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = tsheet_(ATF_SHEET, ATF_HEADERS), rows = rowsOf_(sh, ATF_HEADERS.length), at = {}, now = new Date().toISOString();
    rows.forEach(function (r) { at[String(r.v[0])] = r.row; });
    ids.forEach(function (id) {
      id = String(id); var vals = [[id, fonction, now]];
      sh.getRange(at[id] || (sh.getLastRow() + 1), 1, 1, ATF_HEADERS.length).setNumberFormat('@').setValues(vals);
      if (!at[id]) at[id] = sh.getLastRow();
    });
    return { ok: true, modifies: ids.length };
  } finally { lock.releaseLock(); }
}
/** v63 : dates et intitulé propres aux superviseurs et aux coordonnateurs d'une activité. p = { actId, items: { superviseur: {debut, fin, qualite}, coordonnateur: {...} } } */
function handleSaveAttestParamsF(token, p) {
  var c = requireRight_(token, 'attest'); if (!c.ok) return c;
  p = p || {}; var id = String(p.actId || '').trim(); if (!id) return { ok: false, error: 'Activité inconnue.' };
  var rx = /^\d{4}-\d{2}-\d{2}$/, items = p.items || {}, rows = [];
  for (var i = 1; i < ATT_FONCTIONS.length; i++) {
    var f = ATT_FONCTIONS[i], x = items[f] || {}, d = String(x.debut || ''), e = String(x.fin || '');
    if ((d && !rx.test(d)) || (e && !rx.test(e))) return { ok: false, error: 'Date invalide.' };
    if (d && e && e < d) return { ok: false, error: 'La date de fin précède la date de début (' + f + ').' };
    rows.push([id, f, d, e, '', new Date().toISOString()]);   // intitulé non modifiable : rien n'est stocké
  }
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = tsheet_(APF_SHEET, APF_HEADERS), ex = rowsOf_(sh, APF_HEADERS.length), at = {};
    ex.forEach(function (r) { at[String(r.v[0]) + '|' + String(r.v[1])] = r.row; });
    rows.forEach(function (r) {
      var k = r[0] + '|' + r[1], row = at[k] || (sh.getLastRow() + 1);
      sh.getRange(row, 1, 1, APF_HEADERS.length).setNumberFormat('@').setValues([r]); at[k] = row;
    });
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* ---------- Suivi de la collecte : superviseurs d'activité, objectifs par enquêteur, effectif du personnel ---------- */
// Feuilles : Affectations (superviseur ↔ activité), Objectifs (par activité, enquêteur et formulaire), Effectifs (personnel par structure).
// Compte « superviseur d'activité » (niveau superviseur_act) : ne voit QUE le suivi des activités qui lui sont affectées.
var SUP_LEVEL = 'superviseur_act';
var AFF_SHEET = 'Affectations', AFF_HEADERS = ['IdActivité', 'Superviseur'];
var OBJ_SHEET = 'Objectifs', OBJ_HEADERS = ['IdActivité', 'Enquêteur', 'Cible', 'Objectif'];
var EFF_SHEET = 'Effectifs', EFF_HEADERS = ['IdActivité', 'Structure', 'Effectif'];
var PAR_SHEET = 'SuiviParams', PAR_HEADERS = ['IdActivité', 'MontantTotal', 'ModifiéLe', 'ModifiéPar', 'DuréeMinMin', 'IntervalleMinMin', 'TailleCentre', 'PlafondPct', 'MontantCentre', 'NbCentres', 'PersonnelCouvre'];
var QC_SHEET = 'QuotasCentre', QC_HEADERS = ['IdActivité', 'Cible', 'Quota'];
var AP_SHEET = 'AppareilsEnq', AP_HEADERS = ['IdActivité', 'IdEnquêteur', 'Appareil', 'Statut', 'Demandé le', 'Décidé le', 'Décidé par'], MAX_APPAREILS = 2;
var PJ_SHEET = 'PlafondsJour', PJ_HEADERS = ['IdActivité', 'Formulaire', 'PlafondParJour'];
var OBJ_ALL = '*'; // ligne d'objectif commune à tous les enquêteurs inscrits de l'activité
var SUIVI_FORMS = { usagers: 'Usagers', cogecs: 'COGECS', communaute: 'Communauté' };
var SUIVI_MAXDAYS = 400;

function setupSuivi() { tsheet_(MAXC_SHEET, MAXC_HEADERS); tsheet_(SEC_SHEET, SEC_HEADERS); tsheet_(SEE_SHEET, SEE_HEADERS); tsheet_(AFF_SHEET, AFF_HEADERS); tsheet_(OBJ_SHEET, OBJ_HEADERS); tsheet_(EFF_SHEET, EFF_HEADERS); tsheet_(PAR_SHEET, PAR_HEADERS); enqSheet_(); Logger.log('Feuilles Affectations, Objectifs, Effectifs, SuiviParams et Enqueteurs prêtes.'); }

function suiviRows_(name, headers) { var sh = tsheet_(name, headers); return rowsOf_(sh, headers.length); }
function suiviReplace_(name, headers, actId, newRows) {
  var sh = tsheet_(name, headers), keep = suiviRows_(name, headers).filter(function (r) { return String(r.v[0]) !== String(actId); }).map(function (r) { return r.v; });
  var all = keep.concat(newRows), last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, headers.length).clearContent();
  if (all.length) sh.getRange(2, 1, all.length, headers.length).setNumberFormat('@').setValues(all);
}
function actById_(id) { var f = null; activitiesRows_().forEach(function (a) { if (a.id === String(id)) f = a; }); return f; }
function assignedTo_(user) { var o = {}; suiviRows_(AFF_SHEET, AFF_HEADERS).forEach(function (r) { if (String(r.v[1]) === String(user)) o[String(r.v[0])] = 1; }); return o; }

/** Accès au suivi : administrateur (tout) ou superviseur d'activité (activités affectées seulement). */
function suiviAccess_(token, actId, need) {
  var s = token ? findSession_(token) : null;
  if (!s) return { ok: false, error: 'Session invalide ou expirée, reconnectez-vous.' };
  var a = findAccountRow_(s.username);
  if (!a || a.data[8] === 'NON') return { ok: false, error: 'Compte désactivé ou introuvable.' };
  var lvl = String(a.data[2]);
  if (normLevel_(lvl) === 'responsable') {
    var dr = droitsOfRow_(a.data);
    var okNeed = need ? hasDroit_(dr, need) : ['suivi', 'rej', 'sat', 'conf'].some(function (m) { return hasDroit_(dr, m); });
    if (!okNeed) return { ok: false, error: "Ce droit ne vous a pas été accordé par l'administrateur." };
    if (actId && !actOk_(dr, actId)) return { ok: false, error: "Cette activité ne vous est pas confiée." };
    return { ok: true, admin: false, user: s.username, label: String(a.data[6] || s.username), droits: dr, mine: actMap_(dr) };
  }
  if (lvl === 'admin') return { ok: true, admin: true, user: s.username, label: String(a.data[6] || s.username) };
  if (lvl === SUP_LEVEL) {
    if (actId && !assignedTo_(s.username)[String(actId)]) return { ok: false, error: "Cette activité ne vous est pas affectée." };
    if (need === 'eff' && !hasDroit_(droitsOfRow_(a.data), 'eff')) return { ok: false, error: "Ce droit ne vous a pas été accordé par l'administrateur." };
    return { ok: true, admin: false, user: s.username, label: String(a.data[6] || s.username) };
  }
  return { ok: false, error: "Accès réservé à l'administrateur et aux superviseurs d'activité." };
}
function actSummary_(a) { return { id: a.id, name: a.name, level: a.level, cible: a.cible, debut: a.debut, fin: a.fin, forms: a.forms, active: a.active }; }
function handleSuiviList(token) {
  var c = suiviAccess_(token, '', 'suivi'); if (!c.ok) return c;
  var mine = c.admin ? null : (c.droits ? c.mine : assignedTo_(c.user));
  var list = activitiesRows_().filter(function (a) { return !mine || mine[a.id]; }).map(actSummary_);
  list.sort(function (x, y) { return (x.debut || '') < (y.debut || '') ? 1 : (x.debut || '') > (y.debut || '') ? -1 : 0; });
  return { ok: true, admin: c.admin, user: c.user, label: c.label, activities: list };
}
function daysBetween_(a, b) { // nombre de jours entre deux dates yyyy-MM-dd (b - a)
  var x = String(a).match(/^(\d{4})-(\d{2})-(\d{2})$/), y = String(b).match(/^(\d{4})-(\d{2})-(\d{2})$/); if (!x || !y) return 0;
  return Math.round((Date.UTC(+y[1], +y[2] - 1, +y[3]) - Date.UTC(+x[1], +x[2] - 1, +x[3])) / 86400000);
}
/** Numéro extrait d'un libellé « Enquêteur 3 » (ancien champ « Choisir l'identifiant » du formulaire du personnel) ; 0 si aucun. */
function numOf_(v) { var m = String(v == null ? '' : v).match(/(\d+)/); return m ? parseInt(m[1], 10) : 0; }
function actForms_(act) {
  // v84 : le personnel (formulaire libre d'accès, jamais restreint par l'activité) compte toujours parmi les cibles suivies et payées
  return (act.level === 'hopital' ? ['usagers', 'communaute'] : ['usagers', 'cogecs']).filter(function (x) { return !act.forms.length || act.forms.indexOf(x) > -1; }).concat(['personnel']);
}
/** Objectif commun (par cible) appliqué à TOUS les enquêteurs inscrits. À défaut de ligne commune, reprend la valeur la plus fréquente des anciens objectifs individuels. */
function objGlobal_(actId) {
  var g = {}, has = false, legacy = {};
  suiviRows_(OBJ_SHEET, OBJ_HEADERS).forEach(function (r) {
    if (String(r.v[0]) !== String(actId)) return;
    var n = Number(r.v[3]); if (!(n >= 0)) return; var f = String(r.v[2]);
    if (String(r.v[1]).trim() === OBJ_ALL) { g[f] = n; has = true; } else { (legacy[f] = legacy[f] || {})[n] = (legacy[f][n] || 0) + 1; }
  });
  if (has) return g;
  Object.keys(legacy).forEach(function (f) { var best = null; Object.keys(legacy[f]).forEach(function (n) { if (best === null || legacy[f][n] > legacy[f][best]) best = n; }); g[f] = Number(best); });
  return g;
}
/** Durées minimales (en minutes) fixées par l'administrateur pour valider un questionnaire : durée de saisie et intervalle depuis le précédent. */
function minsOf_(actId) {
  try { var psh = tsheet_(PAR_SHEET, PAR_HEADERS); if (!String(psh.getRange(1, 11).getValue())) psh.getRange(1, 1, 1, PAR_HEADERS.length).setValues([PAR_HEADERS]); } catch (e) {}
  var o = { duree: 0, intervalle: 0, centre: 0, plafondJour: 0, plafond: 0, montantCentre: 0, nbCentres: 0, persCouvre: false }; suiviRows_(PAR_SHEET, PAR_HEADERS).forEach(function (r) { if (String(r.v[0]) === String(actId)) { o.duree = Math.max(0, Number(r.v[4]) || 0); o.intervalle = Math.max(0, Number(r.v[5]) || 0); o.centre = Math.max(0, Number(r.v[6]) || 0); o.plafondJour = Math.max(0, Math.round(Number(r.v[7]) || 0)); o.montantCentre = Math.max(0, Number(r.v[8]) || 0); o.nbCentres = Math.max(0, Number(r.v[9]) || 0); o.persCouvre = String(r.v[10]) === '1'; } });
  o.plafond = o.plafondJour; // nombre maximal de questionnaires par téléphone, par centre et par jour (valeur fixée par l'administrateur)
  return o;
}
/** Quota attendu par centre et par cible (ex. 60 usagers, 3 COGECS) : fixé par l'administrateur pour chaque activité (zone sanitaire ou hôpital). */
/** Plafond maximal de questionnaires par jour, fixé par l'administrateur pour chaque type de questionnaire (par téléphone et par centre). */
function plafondsOf_(actId) {
  var q = {}; suiviRows_(PJ_SHEET, PJ_HEADERS).forEach(function (r) { if (String(r.v[0]) === String(actId)) { var n = Math.round(Number(r.v[2])); if (n > 0) q[String(r.v[1])] = n; } });
  return q;
}
/** Téléphones d'un enquêteur : chaque nouveau téléphone reste « ATTENTE » jusqu'à la décision de l'administrateur (v71) ; 2 téléphones autorisés au maximum par enquêteur. */
function devCheck_(actId, enqId, dev) {
  dev = String(dev || '').trim(); if (!dev || !enqId) return 'OK';
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var rows = suiviRows_(AP_SHEET, AP_HEADERS), mine = rows.filter(function (r) { return String(r.v[0]) === String(actId) && String(r.v[1]) === String(enqId); }), found = null, nOk = 0;
    mine.forEach(function (r) { if (String(r.v[2]) === dev) found = r; if (String(r.v[3]) === 'AUTORISE') nOk++; });
    if (found) { var st = String(found.v[3]); return st === 'AUTORISE' ? 'OK' : st; }
    var status = 'ATTENTE', now = new Date().toISOString(), sh = tsheet_(AP_SHEET, AP_HEADERS);
    sh.getRange(sh.getLastRow() + 1, 1, 1, AP_HEADERS.length).setNumberFormat('@').setValues([[String(actId), String(enqId), dev, status, now, status === 'AUTORISE' ? now : '', status === 'AUTORISE' ? 'automatique' : '']]);
    return status === 'AUTORISE' ? 'OK' : 'ATTENTE';
  } finally { lock.releaseLock(); }
}
/** v82 : téléphone PRINCIPAL d'un compte enquêteur = le premier téléphone qui s'est connecté (ligne la plus ancienne non refusée). Les autres sont des téléphones associés. */
function principalDev_(actId, enqId) {
  var best = null;
  suiviRows_(AP_SHEET, AP_HEADERS).forEach(function (r) {
    if (String(r.v[0]) !== String(actId) || String(r.v[1]) !== String(enqId) || String(r.v[3]) === 'REFUSE') return;
    if (!best || String(r.v[4]) < String(best.v[4])) best = r;
  });
  return best ? String(best.v[2]) : '';
}
/** Vrai si ce téléphone est le principal du compte (ou si le compte n'a pas encore de téléphone enregistré, ou si le téléphone n'est pas identifié : anciennes versions). */
function isPrincipal_(actId, enqId, dev) { dev = String(dev || '').trim(); var p = principalDev_(actId, enqId); return !dev || !p || p === dev; }
/** Compte (id) auquel ce téléphone est ASSOCIÉ sans en être le principal, ou ''. */
function linkedAs_(actId, dev) {
  dev = String(dev || '').trim(); if (!dev) return '';
  var out = '';
  suiviRows_(AP_SHEET, AP_HEADERS).forEach(function (r) {
    if (out || String(r.v[0]) !== String(actId) || String(r.v[2]) !== dev || String(r.v[3]) === 'REFUSE') return;
    if (!isPrincipal_(actId, r.v[1], dev)) out = String(r.v[1]);
  });
  return out;
}
var MSG_PRINCIPAL = 'Ce téléphone est associé à un compte : seul le téléphone principal (le premier connecté) peut modifier le compte.';
function quotasOf_(actId) {
  var q = {}; suiviRows_(QC_SHEET, QC_HEADERS).forEach(function (r) { if (String(r.v[0]) === String(actId)) { var n = Number(r.v[2]); if (n > 0) q[String(r.v[1])] = n; } });
  return q;
}
function montantOf_(actId) {
  var m = null; suiviRows_(PAR_SHEET, PAR_HEADERS).forEach(function (r) { if (String(r.v[0]) === String(actId)) { var n = Number(r.v[1]); if (n >= 0 && String(r.v[1]) !== '') m = n; } });
  return m;
}
function enqColumn_(hm) { var names = ["Identification de l'enquêteur", 'Enqueteur', 'Enquêteur', 'enqueteur']; for (var i = 0; i < names.length; i++) if (hm[names[i]]) return names[i]; return ''; }

/* ---------- v110 : nombre global, maximum par cible et prix unitaire ----------
 * L'administrateur fixe le montant total, le maximum des usagers / communauté / COGECS et le personnel ATTENDU (collecté par les enquêteurs).
 * Nombre global = somme de ces nombres. Le personnel rempli par l'intéressé lui-même ne compte pas.
 * Prix d'un cas = montant ÷ nombre global. Le personnel n'a aucune limite propre : ses cas remplissent le nombre global.
 * Nombre global atteint : plus aucun envoi, quelle que soit la cible. */
var MAXC_SHEET = 'MaxCibles', MAXC_HEADERS = ['IdActivité', 'Cible', 'Maximum'];
function maxOf_(actId) {
  var o = {}; suiviRows_(MAXC_SHEET, MAXC_HEADERS).forEach(function (r) { var n = Number(r.v[2]) || 0; if (String(r.v[0]) === String(actId) && n > 0) o[String(r.v[1])] = n; });
  return o;
}
/** Vrai quand les cas RETENUS atteignent le nombre global, ou le maximum de la cible (rejetés et surplus individuel ne prennent pas de place). */
function maxAtteint_(actId, form) {
  var maxima = maxOf_(actId); if (!Object.keys(maxima).length) return false;
  var act = actById_(actId); if (!act) return false;
  var h = act.level === 'hopital', sheets = { usagers: h ? SHEET_USAGERS_H : SHEET_USAGERS, communaute: SHEET_COMMUNAUTE_H, cogecs: SHEET_COGECS, personnel: h ? SHEET_PERSONNELS_H : SHEET_PERSONNELS };
  var forms = actForms_(act).filter(function (f) { return f !== 'personnel'; });
  if (!forms.length || !forms.every(function (f) { return maxima[f] > 0; })) return false;
  var global = maxima.personnel || 0, recus = {}, tous = 0; forms.forEach(function (f) { global += maxima[f]; });
  forms.concat(['personnel']).forEach(function (f) {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheets[f]); recus[f] = 0; if (!sh || sh.getLastRow() < 2) return;
    var hm = buildHeaderMap_(sh).map; if (!hm[ACT_ID_COL]) return;
    readColumn_(sh, hm, ACT_ID_COL).forEach(function (v) { if (String(v) === String(actId)) recus[f]++; }); tous += recus[f];
  });
  if (tous < global && !(maxima[form] > 0 && recus[form] >= maxima[form])) return false;   // loin des limites : inutile de tout recalculer
  var q = suiviCompute_(act).quotaGlobal; if (!q) return false;
  return q.retenus >= q.total || (maxima[form] > 0 && (q.pris[form] || 0) >= maxima[form]);
}
/** Paie « nombre global » : les cas validés des inscrits sont retenus dans l'ordre de collecte jusqu'au nombre global, sans dépasser le maximum
 *  de chaque cible (personnel attendu compris). Usagers, communauté, COGECS : limités à l'objectif de chaque enquêteur tant que le personnel
 *  attendu n'est pas atteint ; ensuite chacun peut aider à terminer. Prix fixe = montant ÷ nombre global. */
function payeMax_(list, items, limites, maxima, forms, montant) {
  var total = 0; forms.forEach(function (f) { total += maxima[f] || 0; });   // personnel attendu compris : il fixe le prix, pas une limite du personnel
  var pris = {}, parEnq = {}, retenus = 0;
  items.slice().sort(function (a, b) { return a.t - b.t; }).forEach(function (it) {
    var f = it.f, q = parEnq[it.k] = parEnq[it.k] || {};
    if (retenus >= total) return;
    if (maxima[f] > 0 ? (pris[f] || 0) >= maxima[f] : f !== 'personnel') return;   // cible complète
    // limite de l'enquêteur : levée dès que le personnel attendu est atteint, pour que chacun puisse aider à terminer
    var ouvert = maxima.personnel > 0 && (pris.personnel || 0) >= maxima.personnel;
    if (f !== 'personnel' && !ouvert && limites[f] > 0 && (q[f] || 0) >= limites[f]) return;
    q[f] = (q[f] || 0) + 1; pris[f] = (pris[f] || 0) + 1; retenus++;
  });
  var tarif = total > 0 ? montant / total : 0, dus = 0;
  list.forEach(function (e) {
    if (!e.inscrit) return;
    var q = parEnq[e.id] || {}, n = 0; e.retenuByForm = {}; e.montantByForm = {};
    forms.forEach(function (f) { var c = q[f] || 0; e.retenuByForm[f] = c; e.montantByForm[f] = Math.floor(tarif * c + 1e-6); n += c; });
    e.retenu = n; e.aPayer = Math.floor(tarif * n + 1e-6); e.centresDetail = []; delete e.persCouvre; dus += e.aPayer;
  });
  return { total: total, retenus: retenus, tarif: Math.round(tarif * 100) / 100, totalDu: dus, pris: pris };
}
/** Calcule tout le suivi d'une activité : réalisé par enquêteur et par jour, objectifs, attendu, personnel. */
function suiviCompute_(act) {
  var today = day_(new Date()), ss = SpreadsheetApp.getActiveSpreadsheet();
  var srcs = (act.level === 'hopital' ? [['usagers', SHEET_USAGERS_H], ['communaute', SHEET_COMMUNAUTE_H]] : [['usagers', SHEET_USAGERS], ['cogecs', SHEET_COGECS]])
    .filter(function (x) { return !act.forms.length || act.forms.indexOf(x[0]) > -1; })
    .concat([['personnel', act.level === 'hopital' ? SHEET_PERSONNELS_H : SHEET_PERSONNELS]]);   // v84 : personnel renseigné par l'enquêteur (jamais rejeté : seuls usagers / communauté le sont)
  var enq = {}, order = [], allDays = {}, glob = objGlobal_(act.id), mins = minsOf_(act.id), quotas = act.level === 'hopital' ? {} : quotasOf_(act.id), plafonds = plafondsOf_(act.id);   // hôpital : un seul centre, donc ni quota ni montant par centre
  // Enquêteurs INSCRITS (nom, prénom, numéro saisis à leur première connexion) : ils forment la liste de suivi, même sans réponse
  var numMap = {};
  enqList_(act.id).forEach(function (x) {
    var k = 'id:' + x.id; if (numOf_(x.numero) && !numMap[numOf_(x.numero)]) numMap[numOf_(x.numero)] = k; enq[k] = { key: k, id: x.id, name: x.prenom, nom: x.nom, numero: x.numero, inscrit: true, byForm: {}, daily: {}, objByForm: {} };
    Object.keys(glob).forEach(function (f) { enq[k].objByForm[f] = glob[f]; }); order.push(k);
  });
  function getE_(name) { // réponses sans enquêteur inscrit (anciennes réponses, code sans activité) : regroupées par nom
    name = String(name || '').replace(/\s+/g, ' ').trim() || 'Non renseigné'; var k = 'n:' + (strip_(name) || 'non renseigne');
    if (!enq[k]) { enq[k] = { key: k, id: '', name: name, nom: '', numero: '', inscrit: false, byForm: {}, daily: {}, objByForm: {} }; order.push(k); }
    return enq[k];
  }
  srcs.forEach(function (sr) {
    var sh = ss.getSheetByName(sr[1]); if (!sh || sh.getLastRow() < 2) return;
    var hm = buildHeaderMap_(sh).map, isPers = sr[0] === 'personnel'; if (!hm[ACT_ID_COL] && !isPers) return;
    var tsC = hm[START_COL] ? START_COL : (hm['start'] ? 'start' : ''), teC = hm[END_COL] ? END_COL : (hm['end'] ? 'end' : '');
    var cenC = hm['Structure'] ? 'Structure' : (hm['fs'] ? 'fs' : ''), cenv = cenC ? readColumn_(sh, hm, cenC) : [], dvv = hm[DEV_COL] ? readColumn_(sh, hm, DEV_COL) : [], tsv = tsC ? readColumn_(sh, hm, tsC) : [], tev = teC ? readColumn_(sh, hm, teC) : [];
    var ids = hm[ACT_ID_COL] ? readColumn_(sh, hm, ACT_ID_COL) : [], ec = enqColumn_(hm), names = ec ? readColumn_(sh, hm, ec) : [], days = rowDays_(sh, hm), eids = hm[ENQ_ID_COL] ? readColumn_(sh, hm, ENQ_ID_COL) : [], secv = hm[SEC_COL] ? readColumn_(sh, hm, SEC_COL) : [];
    // v85 : anciens questionnaires du PERSONNEL (avant le rattachement automatique) : sans activité ni identifiant d'enquêteur, mais avec « Formulaire renseigné par »
    // et « Choisir l'identifiant » (Enquêteur 1, 2…). Ils sont rattachés à l'activité par la date et l'hôpital, et à l'enquêteur par son numéro, sauf s'ils ont été remplis par le personnel lui-même.
    var rpv = (isPers && hm['Formulaire_renseign_par']) ? readColumn_(sh, hm, 'Formulaire_renseign_par') : [], chv = (isPers && hm['Choisir_l_identifiant']) ? readColumn_(sh, hm, 'Choisir_l_identifiant') : [];
    var ckAct = act.level === 'hopital' ? strip_(act.cible) : '', nRows = Math.max(ids.length, days.length, chv.length);
    var hasCkL = !!ckAct && cenv.some(function (v) { var kx = strip_(v); return kx && (kx.indexOf(ckAct) > -1 || ckAct.indexOf(kx) > -1); });   // comme le point du personnel : si aucun nom ne correspond, on ne filtre pas par hôpital
    for (var i = 0; i < nRows; i++) {
      var legacyN = 0;
      if (String(ids[i] || '') !== act.id) {
        if (!isPers || String(ids[i] || '').trim() || String(eids[i] || '').trim()) continue;
        legacyN = numOf_(chv[i]); var dL = days[i] || '', plc = strip_(cenv[i]);
        if (!legacyN || /lui[\s-]*m[eê]me/i.test(String(rpv[i] || '')) || !dL || (act.debut && dL < act.debut) || (act.fin && dL > act.fin)) continue;
        if (hasCkL && !(plc && (plc.indexOf(ckAct) > -1 || ckAct.indexOf(plc) > -1))) continue;
      }
      var e = legacyN ? (enq[numMap[legacyN]] || getE_('Enquêteur ' + legacyN)) : ((eids[i] && enq['id:' + String(eids[i])]) || getE_(names[i])), d = days[i] || '';
      e.byForm[sr[0]] = (e.byForm[sr[0]] || 0) + 1;
      (e.items = e.items || []).push({ f: sr[0], s: Date.parse(tsv[i]), e: Date.parse(tev[i]), dev: String(dvv[i] || ''), c: strip_(cenv[i]), cl: String(cenv[i] || '').trim(), sec: String(secv[i] || '').trim() });
      if (d) { e.daily[d] = (e.daily[d] || 0) + 1; allDays[d] = 1; }
    }
  });
  // Validation : durée de saisie ≥ minimum, et intervalle depuis la fin du questionnaire précédent du même enquêteur ≥ minimum.
  // Un questionnaire sans horodatage (anciennes réponses) ne peut pas être évalué : il reste valide.
  var todayTel_ = jourDe_(Date.now());
  order.forEach(function (k) {
    var e = enq[k], its = (e.items || []).slice().sort(function (a, b) { return (isNaN(a.s) ? 0 : a.s) - (isNaN(b.s) ? 0 : b.s); }), prevEnd;
    e.valid = {}; e.secV = {}; e.secR = {}; e.rej = {}; e.rejDuree = 0; e.rejInterv = 0; e.rejPlafond = 0; e.centres = {}; e.centresAll = {}; var perDay = {}, devs = {}; prevEnd = {};
    var devInfo = {}, devOrder = []; e.rejets = []; var telCen = {};
    its.forEach(function (it) {
      var bad = false, rj = null, dkey = it.dev || '?'; if (it.dev) devs[it.dev] = 1;
      if (it.f === 'usagers' || it.f === 'communaute') { var sr_ = it.sec || ''; e.secR[sr_] = e.secR[sr_] || {}; e.secR[sr_][it.f] = (e.secR[sr_][it.f] || 0) + 1; }   // v104 : reçus par section (base du plafond)
      if (!devInfo[dkey]) { devInfo[dkey] = { code: it.dev, total: 0, valid: 0, rej: 0, first: it.s, last: it.e, n: 0 }; devOrder.push(dkey); }
      if (it.c) { var ca = e.centresAll[it.c] = e.centresAll[it.c] || { label: it.cl, tot: {} }; ca.tot[it.f] = (ca.tot[it.f] || 0) + 1; }
      if (!isNaN(it.s) && !isNaN(it.e)) {
        // L'analyse se fait téléphone par téléphone (un même compte peut être utilisé sur plusieurs téléphones, qui collectent en même temps) ;
        // le résultat est ensuite regroupé sur le compte (tableau de bord général). Sans identifiant de téléphone (anciennes réponses), on ne peut pas
        // savoir de quel téléphone il s'agit : l'intervalle n'est pas évalué (on ne mélange jamais deux téléphones inconnus).
        // Seuls les questionnaires USAGERS (zones sanitaires) et USAGERS / COMMUNAUTÉ (hôpitaux) peuvent être rejetés.
        // Tous les autres (COGECS…) ne sont jamais rejetés, quels que soient leur durée ou leur horaire, et ne comptent pas dans l'intervalle d'un téléphone.
        var rejectable = (it.f === 'usagers' || it.f === 'communaute');
        if (rejectable) {
          if (mins.duree > 0 && (it.e - it.s) / 60000 < mins.duree) { bad = true; e.rejDuree++; rj = { m: 'duree', dur: Math.round((it.e - it.s) / 1000), min: mins.duree }; }
          else if (mins.intervalle > 0 && it.dev && prevEnd[it.dev] !== undefined && (it.s - prevEnd[it.dev]) / 60000 < mins.intervalle) { bad = true; e.rejInterv++; rj = { m: 'intervalle', gap: Math.round((it.s - prevEnd[it.dev]) / 1000), prevEnd: new Date(prevEnd[it.dev]).toISOString(), min: mins.intervalle }; }
          if (it.dev) prevEnd[it.dev] = (prevEnd[it.dev] === undefined) ? it.e : Math.max(prevEnd[it.dev], it.e);
          // plafond : un même téléphone ne peut pas valider plus que le maximum par jour fixé par l'administrateur pour ce type de questionnaire, pour toute la journée (tous centres confondus)
          var capF = plafonds[it.f] || 0;
          if (!bad && capF > 0 && it.dev) {
            var pk = it.dev + '|' + jourDe_(it.s) + '|' + it.f; // tous centres confondus : un téléphone qui a atteint son maximum du jour ne peut plus compter pour un autre centre
            if ((perDay[pk] || 0) >= capF) { bad = true; e.rejPlafond++; rj = { m: 'plafond', cap: capF }; } else perDay[pk] = (perDay[pk] || 0) + 1;
          }
        }
      }
      var di = devInfo[dkey]; di.total++; if (bad) di.rej++; else di.valid++; if (!isNaN(it.s) && (isNaN(di.first) || it.s < di.first)) di.first = it.s; if (!isNaN(it.e) && (isNaN(di.last) || it.e > di.last)) di.last = it.e;
      var dbf = di.byForm = di.byForm || {}, dbx = dbf[it.f] = dbf[it.f] || { total: 0, valid: 0, rej: 0 }; dbx.total++; if (bad) dbx.rej++; else dbx.valid++;
      if (!isNaN(it.s) && jourDe_(it.s) === todayTel_) { var dtd = di.today = di.today || { total: 0, valid: 0, rej: 0 }; dtd.total++; if (bad) dtd.rej++; else dtd.valid++; }
      // Détail par téléphone, centre et cible (reçus / validés / rejetés)
      var tcKey = it.c || '?', tcLab = it.cl || '(centre non renseigné)';
      if (!telCen[dkey]) telCen[dkey] = {};
      if (!telCen[dkey][tcKey]) telCen[dkey][tcKey] = { label: tcLab, f: {} };
      var tf = telCen[dkey][tcKey].f[it.f] = telCen[dkey][tcKey].f[it.f] || { total: 0, valid: 0, rej: 0 };
      tf.total++; if (bad) tf.rej++; else tf.valid++;
      if (bad) {
        e.rej[it.f] = (e.rej[it.f] || 0) + 1;
        if (e.rejets.length < 500) { rj.f = it.f; rj.dkey = dkey; rj.c = it.cl; rj.s = new Date(it.s).toISOString(); rj.e = new Date(it.e).toISOString(); e.rejets.push(rj); }
      } else {
        e.valid[it.f] = (e.valid[it.f] || 0) + 1;
        (e.ordre = e.ordre || []).push({ f: it.f, t: isNaN(it.s) ? 0 : it.s });
        if (it.f === 'usagers' || it.f === 'communaute') { var sk_ = it.sec || ''; e.secV[sk_] = e.secV[sk_] || {}; e.secV[sk_][it.f] = (e.secV[sk_][it.f] || 0) + 1; }   // v103 : validés par section
        if (it.c) { var ce = e.centres[it.c] = e.centres[it.c] || { label: it.cl, valid: {} }; ce.valid[it.f] = (ce.valid[it.f] || 0) + 1; }
      }
    });
    // Numérotation des téléphones de ce compte (Téléphone 1, 2…) dans l'ordre de première utilisation ; 0 = identifiant inconnu (anciennes réponses)
    var known = devOrder.filter(function (k) { return k !== '?'; }).sort(function (x, y) { return (devInfo[x].first || 0) - (devInfo[y].first || 0); }), nn = 0;
    known.forEach(function (k) { devInfo[k].n = ++nn; });
    e.appareils = known.concat(devInfo['?'] ? ['?'] : []).map(function (k) {
      var d = devInfo[k]; return { n: d.n, code: d.code ? String(d.code).slice(-4) : '', total: d.total, valid: d.valid, rej: d.rej, byForm: d.byForm || {}, today: d.today || { total: 0, valid: 0, rej: 0 }, first: isNaN(d.first) ? '' : new Date(d.first).toISOString(), last: isNaN(d.last) ? '' : new Date(d.last).toISOString() };
    });
    e.appareilsCentres = [];
    Object.keys(telCen).forEach(function (dk) {
      Object.keys(telCen[dk]).forEach(function (ck) {
        e.appareilsCentres.push({ n: devInfo[dk].n, code: devInfo[dk].code ? String(devInfo[dk].code).slice(-4) : '', centre: telCen[dk][ck].label, cibles: telCen[dk][ck].f });
      });
    });
    e.appareilsCentres.sort(function (a, b) { return (a.n || 99) - (b.n || 99) || String(a.centre).localeCompare(String(b.centre), 'fr'); });
    e.rejets.forEach(function (r) { r.tel = devInfo[r.dkey].n; r.code = devInfo[r.dkey].code ? String(devInfo[r.dkey].code).slice(-4) : ''; delete r.dkey; });
    e.nbAppareils = Object.keys(devs).length;
  });
  // période
  var dk = Object.keys(allDays).sort(), start = act.debut || dk[0] || today, endAct = act.fin || '';
  var end = endAct && endAct < today ? endAct : today; if (end < start) end = start;
  var nDays = Math.min(daysBetween_(start, end) + 1, SUIVI_MAXDAYS), days = [], i2;
  for (i2 = 0; i2 < nDays; i2++) days.push(i2 === 0 ? start : dayPlus_(start, i2));
  var totalDays = (act.debut && act.fin) ? Math.max(1, daysBetween_(act.debut, act.fin) + 1) : 0;
  var elapsed = act.debut ? Math.max(0, Math.min(daysBetween_(act.debut, today) + 1, totalDays || 99999)) : 0;
  var formsKeys = srcs.map(function (x) { return x[0]; });
  // Total des questionnaires validés par centre et par cible, tous enquêteurs confondus (plusieurs enquêteurs peuvent collecter dans un même centre)
  var centreTot = {};
  Object.keys(enq).forEach(function (k) { var cs = enq[k].centres || {}; Object.keys(cs).forEach(function (ck) { var t = centreTot[ck] = centreTot[ck] || {}; Object.keys(cs[ck].valid || {}).forEach(function (fk) { t[fk] = (t[fk] || 0) + cs[ck].valid[fk]; }); }); });
  var list = order.map(function (k) {
    var e = enq[k], total = 0, obj = 0, hasObj = false, f;
    // Objectif = quota d'un centre × nombre de centres réellement enquêtés par cet enquêteur (au moins 1 : le centre en cours)
    var qS = 0; formsKeys.forEach(function (fk) { qS += quotas[fk] || 0; });
    var cKeys = Object.keys(e.centresAll || {}), nc = cKeys.length, cd = [];
    if (qS > 0) {
      e.objByForm = {}; formsKeys.forEach(function (fk) { if (quotas[fk]) e.objByForm[fk] = quotas[fk] * Math.max(1, nc); });
      cKeys.forEach(function (ck) {
        var ca = e.centresAll[ck], cv = (e.centres[ck] && e.centres[ck].valid) || {}, all = centreTot[ck] || {}, got = 0, cgot = 0, det = {};
        // Part de l'enquêteur = son propre travail ; si le total du centre dépasse le quota, chacun est payé au prorata (le surplus n'est jamais payé).
        formsKeys.forEach(function (fk) { var q = quotas[fk] || 0, v = cv[fk] || 0, t = all[fk] || 0; if (q > 0) { var gf = t > q ? v * q / t : v; got += gf; cgot += Math.min(t, q); det[fk] = { valides: v, total: ca.tot[fk] || 0, quota: q, centre: t, montant: mins.montantCentre > 0 ? Math.round(mins.montantCentre * gf / qS) : 0 }; } });
        var cfull = true; formsKeys.forEach(function (fk) { if ((quotas[fk] || 0) > 0 && (all[fk] || 0) < quotas[fk]) cfull = false; });
        cd.push({ centre: ca.label, cibles: det, complet: cfull, centrePct: Math.round(cgot / qS * 1000) / 10, pct: Math.round(got / qS * 1000) / 10, parts: got, montant: mins.montantCentre > 0 ? Math.round(mins.montantCentre * got / qS) : 0 });
      });
      cd.sort(function (a, b) { return String(a.centre).localeCompare(String(b.centre), 'fr'); });
    }
    formsKeys.forEach(function (fk) { total += e.byForm[fk] || 0; if (e.objByForm[fk] !== undefined) { obj += e.objByForm[fk]; hasObj = true; } });
    var run = 0, cumul = days.map(function (d) { run += e.daily[d] || 0; return run; });
    var before = 0; Object.keys(e.daily).forEach(function (d) { if (d < start) before += e.daily[d]; }); // réponses datées avant le début (comptées au 1er jour)
    if (before && cumul.length) cumul = cumul.map(function (v) { return v + before; });
    var attendu = (hasObj && totalDays) ? Math.round(obj * Math.min(elapsed, totalDays) / totalDays * 10) / 10 : null;
    var restant = hasObj ? Math.max(0, obj - total) : null, joursRest = totalDays ? Math.max(0, totalDays - elapsed) : null;
    var retenu = 0, nbValid = 0, nbRej = 0, retenuByForm = {}; var manque = 0; formsKeys.forEach(function (fk) { retenuByForm[fk] = Math.min(e.valid[fk] || 0, e.objByForm[fk] || 0); retenu += retenuByForm[fk]; if (e.objByForm[fk]) manque += Math.max(0, e.objByForm[fk] - retenuByForm[fk]); nbValid += e.valid[fk] || 0; nbRej += e.rej[fk] || 0; });
    // v92 : personnel SANS objectif mais AUTORISÉ par l'administrateur : les questionnaires du personnel faits par l'enquêteur couvrent le manque des autres cibles (jamais au-delà du manque)
    if (mins.persCouvre && formsKeys.indexOf('personnel') > -1 && !e.objByForm['personnel'] && qS === 0) { var cov = Math.min(e.valid['personnel'] || 0, manque); retenuByForm['personnel'] = cov; retenu += cov; }
    return { nbCentres: nc, centresDetail: cd, retenuByForm: retenuByForm, montantByForm: {}, valid: e.valid, rej: e.rej, nbValid: nbValid, nbRej: nbRej, rejDuree: e.rejDuree, rejInterv: e.rejInterv, rejPlafond: e.rejPlafond, nbAppareils: e.nbAppareils, appareils: e.appareils, appareilsCentres: e.appareilsCentres, rejets: e.rejets, id: e.id, numero: e.numero, nom: e.nom, inscrit: e.inscrit, retenu: retenu, name: e.name, byForm: e.byForm, objByForm: e.objByForm, total: total, objectif: hasObj ? obj : null, attendu: attendu,
      pct: hasObj && obj > 0 ? Math.round(total / obj * 1000) / 10 : null, ecart: attendu !== null ? Math.round((total - attendu) * 10) / 10 : null,
      rythmeReel: elapsed > 0 ? Math.round(total / elapsed * 10) / 10 : null, rythmeRequis: (restant !== null && joursRest) ? Math.round(restant / joursRest * 10) / 10 : null,
      last: Object.keys(e.daily).sort().pop() || '', cumul: cumul };
  });
  list.sort(function (a, b) { return b.total - a.total || a.name.localeCompare(b.name, 'fr'); });
  var withObj = list.filter(function (e) { return e.objectif !== null; }), avgObj = withObj.length ? withObj.reduce(function (s, e) { return s + e.objectif; }, 0) / withObj.length : null;
  var totals = { realise: 0, objectif: 0, attendu: 0, byForm: {}, nbEnq: list.length, nbInscrits: list.filter(function (e) { return e.inscrit; }).length, nbActifs: list.filter(function (e) { return e.total > 0; }).length };
  formsKeys.forEach(function (fk) { totals.byForm[fk] = { realise: 0, objectif: 0 }; });
  list.forEach(function (e) {
    totals.realise += e.total; if (e.objectif !== null) totals.objectif += e.objectif; if (e.attendu !== null) totals.attendu += e.attendu;
    formsKeys.forEach(function (fk) { totals.byForm[fk].realise += e.byForm[fk] || 0; if (e.objByForm[fk] !== undefined) totals.byForm[fk].objectif += e.objByForm[fk]; });
  });
  totals.attendu = Math.round(totals.attendu * 10) / 10; totals.valides = 0; totals.rejetes = 0; list.forEach(function (e) { totals.valides += e.nbValid; totals.rejetes += e.nbRej; });
  // Paiement (per diem) : montant total ÷ (enquêteurs inscrits × objectif) = tarif par questionnaire ; chacun reçoit son tarif × questionnaires réalisés (plafonnés à l'objectif de chaque cible)
  var montant = montantOf_(act.id), objEach = 0; formsKeys.forEach(function (fk) { objEach += glob[fk] || 0; });
  var nIns = totals.nbInscrits, paiement = { defini: false, montant: montant, nbInscrits: nIns, objectifParEnq: objEach };
  if (montant !== null && nIns > 0 && objEach > 0) {
    var tarif = montant / (nIns * objEach), dus = 0;
    list.forEach(function (e) { if (e.inscrit) { e.aPayer = Math.round(tarif * e.retenu); e.pctPaye = Math.min(100, Math.round(e.retenu / objEach * 1000) / 10); dus += e.aPayer; formsKeys.forEach(function (fk) { e.montantByForm[fk] = Math.round(tarif * (e.retenuByForm[fk] || 0)); }); } });   // v84 : montant par cible (personnel compris)
    paiement = { defini: true, montant: montant, nbInscrits: nIns, objectifParEnq: objEach, partParEnq: Math.round(montant / nIns), tarif: Math.round(tarif * 100) / 100, totalDu: dus, reste: Math.round(montant) - dus };
  }
  // Paiement par centre : chaque centre enquêté rapporte le montant du centre s'il atteint le quota de chaque cible, au prorata sinon ;
  // au-delà du quota d'une cible, le surplus n'est pas payé. L'enquêteur est payé pour tous les centres qu'il a faits.
  var qSum = 0; formsKeys.forEach(function (fk) { qSum += quotas[fk] || 0; });
  if (mins.montantCentre > 0 && qSum > 0) {
    var dus2 = 0;
    list.forEach(function (e) {
      var src = enq[e.id ? 'id:' + e.id : 'n:' + (strip_(e.name) || 'non renseigne')]; e.aPayer = 0; var tot = 0;
      (e.centresDetail || []).forEach(function (c) { tot += c.montant; Object.keys(c.cibles || {}).forEach(function (fk) { e.montantByForm[fk] = (e.montantByForm[fk] || 0) + (c.cibles[fk].montant || 0); }); });
      if (e.inscrit && mins.persCouvre && !quotas['personnel'] && formsKeys.indexOf('personnel') > -1) {   // v92 : le personnel autorisé couvre le manque de parts des centres faits
        var manqueP = 0; (e.centresDetail || []).forEach(function (c) { manqueP += Math.max(0, qSum - (c.parts || 0)); });
        var covP = Math.min((e.valid && e.valid.personnel) || 0, manqueP), addP = Math.round(mins.montantCentre * covP / qSum);
        tot += addP; e.montantByForm.personnel = addP; e.persCouvre = covP;
      }
      if (e.inscrit) { e.aPayer = tot; dus2 += tot; } e.retenu = 0; (e.centresDetail || []).forEach(function (c) { e.retenu += Math.round(c.parts || 0); }); e.retenu += Math.round(e.persCouvre || 0);
    });
    var touches = {}, complets = {};
    list.forEach(function (e) { (e.centresDetail || []).forEach(function (c) { var k = strip_(c.centre); touches[k] = 1; if (c.complet) complets[k] = 1; }); });
    paiement = { defini: true, mode: 'centre', montantCentre: mins.montantCentre, quotas: quotas, nbInscrits: nIns, totalDu: dus2, montant: montant,
      nbCentresPrevus: mins.nbCentres, centresTouches: Object.keys(touches).length, centresComplets: Object.keys(complets).length, budgetPrevu: mins.nbCentres * mins.montantCentre };
  }
  // v110 : maximum total par cible (prioritaire sur les deux modes précédents dès que chaque cible hors personnel a son maximum)
  var maxima = maxOf_(act.id), autres = formsKeys.filter(function (f) { return f !== 'personnel'; });
  var avecMax = autres.length > 0 && autres.every(function (f) { return maxima[f] > 0; });
  var quotaGlobal = null;
  if (avecMax) {
    var items = []; list.forEach(function (e) { if (!e.inscrit) return; var src = enq['id:' + e.id]; (src && src.ordre || []).forEach(function (o) { items.push({ k: e.id, f: o.f, t: o.t }); }); });
    // sans montant saisi, on compte quand même les cas (pour le blocage) sur une copie : les montants affichés ne changent pas
    var defini = montant !== null && nIns > 0, pm = payeMax_(defini ? list : [], items, glob, maxima, formsKeys, defini ? montant : 0);
    quotaGlobal = { total: pm.total, retenus: pm.retenus, pris: pm.pris };
    if (defini) {
      list.forEach(function (e) { if (e.inscrit) e.pctPaye = objEach > 0 ? Math.min(100, Math.round(e.retenu / objEach * 1000) / 10) : null; });
      paiement = { defini: true, mode: 'global', montant: montant, maxima: maxima, pris: pm.pris, totalCas: pm.total, retenus: pm.retenus, tarif: pm.tarif, totalDu: pm.totalDu, reste: Math.round(montant) - pm.totalDu, nbInscrits: nIns, objectifParEnq: objEach };
    }
  }
  // v92 : indicateur pour l'administrateur — personnel sans objectif ni autorisation : compté mais non payé
  if (paiement.defini && paiement.mode !== 'global') { paiement.personnelCouvre = !!mins.persCouvre; paiement.personnelSansObjectif = formsKeys.indexOf('personnel') > -1 && !(paiement.mode === 'centre' ? quotas['personnel'] : glob['personnel']) && !mins.persCouvre; }
  // Centres : terminé = chaque cible dont un quota est fixé a atteint ce quota (validés, tous enquêteurs confondus) ; sinon en cours
  var cmap = {};
  Object.keys(enq).forEach(function (k) {
    var ca = enq[k].centresAll || {};
    Object.keys(ca).forEach(function (ck) {
      var g = cmap[ck] = cmap[ck] || { centre: ca[ck].label, recus: {}, enqs: {} };
      g.enqs[k] = 1;
      formsKeys.forEach(function (fk) { g.recus[fk] = (g.recus[fk] || 0) + ((ca[ck].tot || {})[fk] || 0); });
    });
  });
  var csList = Object.keys(cmap).map(function (ck) {
    var g = cmap[ck], v = centreTot[ck] || {}, valides = {}, recus = {}, done = qSum > 0, got = 0, rec = 0, rcv = 0;
    formsKeys.forEach(function (fk) {
      var q = quotas[fk] || 0, n = v[fk] || 0; valides[fk] = n; recus[fk] = g.recus[fk] || 0; rec += n; rcv += recus[fk];
      if (q > 0) { got += Math.min(n, q); if (n < q) done = false; }
    });
    return { centre: g.centre, statut: done ? 'termine' : 'encours', valides: valides, recus: recus, recenses: rec, recusTotal: rcv, pct: qSum > 0 ? Math.round(got / qSum * 1000) / 10 : 0, enqs: Object.keys(g.enqs).length };
  });
  csList.sort(function (a, b) { return (a.statut === b.statut ? 0 : (a.statut === 'termine' ? -1 : 1)) || String(a.centre).localeCompare(String(b.centre), 'fr'); });
  var csTerm = csList.filter(function (c) { return c.statut === 'termine'; }).length, csPrev = mins.nbCentres || 0;
  var centresStats = { liste: csList, termines: csTerm, enCours: csList.length - csTerm, prevus: csPrev, nonDemarres: csPrev > 0 ? Math.max(0, csPrev - csList.length) : null, quotaDefini: qSum > 0, quotas: quotas };
  var attenduMoyen = (avgObj !== null && totalDays) ? days.map(function (d, i) { var t = Math.min(daysBetween_(act.debut || start, d) + 1, totalDays); return Math.round(avgObj * Math.max(0, t) / totalDays * 10) / 10; }) : null;
  var cumulTotal = days.map(function (d, i) { var s = 0; list.forEach(function (e) { s += e.cumul[i]; }); return s; });
  return { start: start, end: end, today: today, days: days, totalDays: totalDays, elapsed: elapsed, forms: formsKeys, enqueteurs: list, totals: totals,
    avgObjectif: avgObj !== null ? Math.round(avgObj * 10) / 10 : null, mins: mins, quotas: quotas, centresStats: centresStats, paiement: paiement, quotaGlobal: quotaGlobal, attenduMoyen: attenduMoyen, cumulTotal: cumulTotal, nbObjectifs: withObj.length, sections: act.level === 'hopital' ? sectionsStats_(act, enq, order) : null };
}
/* ---------- v103 : sections d'un hôpital (maternité, urgences…) ----------
 * L'administrateur crée les sections, fixe un quota par section et par cible (usagers, communauté) et AFFECTE chaque enquêteur à une section.
 * L'enquêteur ne choisit rien : le serveur inscrit la section dans la colonne « Section » de chaque questionnaire au moment de l'envoi.
 * Si l'administrateur change l'affectation, les anciens questionnaires restent dans l'ancienne section (historique conservé). */
var SEC_COL = 'Section';
var SEC_SHEET = 'Sections', SEC_HEADERS = ['IdActivité', 'Section', 'QuotaUsagers', 'QuotaCommunauté', 'Ordre'];
var SEE_SHEET = 'SectionsEnq', SEE_HEADERS = ['IdActivité', 'IdEnquêteur', 'Section', 'ModifiéLe', 'ModifiéPar'];
function sectionsOf_(actId) {
  var out = []; suiviRows_(SEC_SHEET, SEC_HEADERS).forEach(function (r) {
    if (String(r.v[0]) !== String(actId) || !String(r.v[1]).trim()) return;
    out.push({ name: String(r.v[1]), quotas: { usagers: Number(r.v[2]) || 0, communaute: Number(r.v[3]) || 0 }, ord: Number(r.v[4]) || 0 });
  });
  out.sort(function (a, b) { return a.ord - b.ord; }); return out;
}
/** Affectations : identifiant enquêteur -> liste des sections (dans l'ordre de priorité des sections ; un enquêteur peut en avoir plusieurs). */
function sectionAssign_(actId) {
  var defs = sectionsOf_(actId), pos = {}, name = {}; defs.forEach(function (d, i) { pos[strip_(d.name)] = i; name[strip_(d.name)] = d.name; });
  var m = {}; suiviRows_(SEE_SHEET, SEE_HEADERS).forEach(function (r) {
    var k = strip_(r.v[2]); if (String(r.v[0]) !== String(actId) || pos[k] === undefined) return;
    var e = String(r.v[1]); m[e] = m[e] || []; if (m[e].indexOf(name[k]) < 0) m[e].push(name[k]);
  });
  Object.keys(m).forEach(function (e) { m[e].sort(function (a, b) { return pos[strip_(a)] - pos[strip_(b)]; }); });
  return m;
}
/** Nombre de questionnaires REÇUS par section (clé strip_) pour une cible, toutes personnes confondues. */
function sectionCounts_(actId, form) {
  var cnt = {}, sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(form === 'usagers' ? SHEET_USAGERS_H : SHEET_COMMUNAUTE_H);
  if (!sh || sh.getLastRow() < 2) return cnt;
  var hm = buildHeaderMap_(sh).map; if (!hm[ACT_ID_COL] || !hm[SEC_COL]) return cnt;
  var ids = readColumn_(sh, hm, ACT_ID_COL), sv = readColumn_(sh, hm, SEC_COL);
  for (var i = 0; i < ids.length; i++) if (String(ids[i]) === String(actId)) { var k = strip_(sv[i]); if (k) cnt[k] = (cnt[k] || 0) + 1; }
  return cnt;
}
/** Section d'un nouveau questionnaire et plafond. Une seule section affectée : celle-là. Plusieurs : la première (dans l'ordre) dont le quota de la cible n'est pas atteint.
 *  Quand toutes les sections de l'enquêteur ont atteint leur quota : full = true et le questionnaire est REFUSÉ (jamais de dépassement). Pas de quota pour la cible = pas de plafond. */
function sectionRoute_(actId, enqId, form) {
  var mine = sectionAssign_(actId)[String(enqId)] || []; if (!mine.length) return { sec: '', full: false };
  if (form !== 'usagers' && form !== 'communaute') return { sec: mine[0], full: false };
  var defs = {}; sectionsOf_(actId).forEach(function (d) { defs[d.name] = d; });
  var cnt = sectionCounts_(actId, form);
  for (var j = 0; j < mine.length; j++) { var q = (defs[mine[j]] && defs[mine[j]].quotas[form]) || 0; if (!(q > 0) || (cnt[strip_(mine[j])] || 0) < q) return { sec: mine[j], full: false }; }
  return { sec: mine[mine.length - 1], full: true };
}
function sectionOfEnq_(actId, enqId, form) { try { return sectionRoute_(actId, enqId, form).sec; } catch (e) { return ''; } }

/** Résultats par section : quota, reçus (base du plafond), validés, reste, atteinte de chaque enquêteur. Un enquêteur n'apparaît dans une section que s'il y a des questionnaires
 *  ou s'il y est actuellement affecté. */
function sectionsStats_(act, enq, order) {
  var defs = sectionsOf_(act.id); if (!defs.length) return { actif: false, sections: [] };
  var assign = sectionAssign_(act.id), forms = ['usagers', 'communaute'].filter(function (f) { return !act.forms.length || act.forms.indexOf(f) > -1; });
  var keyMap = {}, by = {}, list = [], hors = { name: 'Hors section', valid: {}, recus: {}, enqueteurs: [], horsSection: true }, sans = [];
  defs.forEach(function (d) { var q = {}; forms.forEach(function (f) { q[f] = d.quotas[f] || 0; }); var o = { name: d.name, quotas: q, valid: {}, recus: {}, enqueteurs: [] }; keyMap[strip_(d.name)] = d.name; by[d.name] = o; list.push(o); });
  function add(map, src) { Object.keys(src || {}).forEach(function (sk) { var nm = sk ? (keyMap[strip_(sk)] || '') : ''; map[nm] = map[nm] || {}; Object.keys(src[sk]).forEach(function (f) { map[nm][f] = (map[nm][f] || 0) + src[sk][f]; }); }); }
  order.forEach(function (k) {
    var e = enq[k], curL = e.id ? (assign[String(e.id)] || []) : [], per = {}, perR = {};
    add(per, e.secV); add(perR, e.secR);
    curL.forEach(function (c0) { per[c0] = per[c0] || {}; perR[c0] = perR[c0] || {}; });
    if (e.inscrit && !curL.length) sans.push({ id: e.id, name: e.name, nom: e.nom, numero: e.numero });
    var names = Object.keys(per); Object.keys(perR).forEach(function (n) { if (names.indexOf(n) < 0) names.push(n); });
    names.forEach(function (nm) {
      var tgt = nm ? by[nm] : hors, row = { id: e.id || '', name: e.name, nom: e.nom || '', numero: e.numero || '', valid: {}, recus: {}, total: 0, totalRecus: 0, courante: !!nm && curL.indexOf(nm) > -1 };
      forms.forEach(function (f) { var n = (per[nm] || {})[f] || 0, r = (perR[nm] || {})[f] || 0; row.valid[f] = n; row.recus[f] = r; row.total += n; row.totalRecus += r; tgt.valid[f] = (tgt.valid[f] || 0) + n; tgt.recus[f] = (tgt.recus[f] || 0) + r; });
      if (nm === '' && !row.totalRecus) return;
      tgt.enqueteurs.push(row);
    });
  });
  var totQ = {}, totV = {}, totR = {}, totReste = {}, sumQ = 0, sumV = 0;
  list.forEach(function (o) {
    var cap = 0, got = 0, hasQ = false, all = true; o.reste = {}; o.completF = {};
    forms.forEach(function (f) {
      var q = o.quotas[f] || 0, v = o.valid[f] || 0, r = o.recus[f] || 0;
      totQ[f] = (totQ[f] || 0) + q; totV[f] = (totV[f] || 0) + (q > 0 ? Math.min(v, q) : 0); totR[f] = (totR[f] || 0) + (q > 0 ? Math.min(r, q) : 0);
      if (q > 0) { hasQ = true; cap += q; got += Math.min(v, q); o.reste[f] = Math.max(0, q - r); o.completF[f] = r >= q; totReste[f] = (totReste[f] || 0) + o.reste[f]; if (r < q) all = false; }
    });
    o.pct = cap > 0 ? Math.round(got / cap * 1000) / 10 : null; o.complet = hasQ && all; o.atteint = o.complet; sumQ += cap; sumV += got;
    o.enqueteurs.sort(function (a, b) { return (b.courante ? 1 : 0) - (a.courante ? 1 : 0) || b.totalRecus - a.totalRecus; });
  });
  list.forEach(function (o) { o.enqueteurs.forEach(function (r) { var mine = r.id ? (assign[String(r.id)] || []) : []; r.aReaffecter = !!(r.courante && mine.length && mine.every(function (nm) { return by[nm] && by[nm].complet; })); r.nbSections = mine.length; }); });
  return { actif: true, forms: forms, sections: list, hors: (hors.enqueteurs.length ? hors : null), totalQuota: totQ, totalValides: totV, totalRecus: totR, totalReste: totReste, quotaTotal: sumQ, pct: sumQ > 0 ? Math.round(sumV / sumQ * 1000) / 10 : null, sansSection: sans };
}
function handleSuiviSections(token, actId) {
  var c = suiviAccess_(token, actId, 'suivi'); if (!c.ok) return c;
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  if (act.level !== 'hopital') return { ok: false, error: 'Les sections ne concernent que les activités d\'hôpital.' };
  return { ok: true, admin: c.admin, forms: ['usagers', 'communaute'].filter(function (f) { return !act.forms.length || act.forms.indexOf(f) > -1; }),
    sections: sectionsOf_(act.id).map(function (d) { return { name: d.name, quotas: d.quotas }; }), assign: sectionAssign_(act.id),
    enqueteurs: enqList_(act.id).map(function (x) { return { id: x.id, nom: x.nom, prenom: x.prenom, numero: x.numero, admis: !!x.admis }; }) };
}
/** Enregistre les sections, leurs quotas et l'affectation des enquêteurs. Administrateur uniquement. */
function handleSuiviSectionsSave(token, actId, sections, assign) {
  var c = suiviAccess_(token, actId, 'conf'); if (!c.ok) return c;
  if (!c.admin) return { ok: false, error: "Seul l'administrateur peut définir les sections et affecter les enquêteurs." };
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  if (act.level !== 'hopital') return { ok: false, error: 'Les sections ne concernent que les activités d\'hôpital.' };
  var q = function (x) { var n = Math.round(Number(String(x == null ? '' : x).replace(/\s/g, '').replace(',', '.'))); return (n > 0 && n <= 100000) ? n : 0; };
  var rows = [], seen = {}, names = {};
  (sections || []).forEach(function (s, i) {
    var nm = cleanName_(s && s.name); if (!nm) return; var k = strip_(nm); if (seen[k]) return; seen[k] = 1; names[k] = nm;
    rows.push([act.id, nm, String(q((s.quotas || {}).usagers)), String(q((s.quotas || {}).communaute)), String(i + 1)]);
  });
  if ((sections || []).length && !rows.length) return { ok: false, error: 'Donnez un nom à chaque section.' };
  var ids = {}; enqList_(act.id).forEach(function (x) { ids[String(x.id)] = 1; });
  var arows = [], now = new Date().toISOString();
  Object.keys(assign || {}).forEach(function (eid) { var lst = [].concat(assign[eid] == null ? [] : assign[eid]), got = {}; lst.forEach(function (nm) { var sk = strip_(nm); if (ids[String(eid)] && names[sk] && !got[sk]) { got[sk] = 1; arows.push([act.id, String(eid), names[sk], now, c.user]); } }); });
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { suiviReplace_(SEC_SHEET, SEC_HEADERS, act.id, rows); suiviReplace_(SEE_SHEET, SEE_HEADERS, act.id, arows); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  return { ok: true, sections: rows.length, affectes: arows.length };
}

/** Point du personnel : effectif attendu (saisi par l'administrateur) et réponses du formulaire personnel pendant la période. */
function suiviPersonnel_(act, c) {
  var eff = suiviRows_(EFF_SHEET, EFF_HEADERS).filter(function (r) { return String(r.v[0]) === act.id; });
  var structs = [], globalEff = 0;
  eff.forEach(function (r) { var n = Number(r.v[2]) || 0, st = String(r.v[1] || '').trim(); if (!st) globalEff = n; else structs.push({ structure: st, effectif: n, repondu: 0, key: strip_(st) }); });
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(act.level === 'hopital' ? SHEET_PERSONNELS_H : SHEET_PERSONNELS), repondu = 0, autres = 0, parStr = {}, parE = {}, sansEnq = 0;
  if (sh && sh.getLastRow() > 1) {
    var hm = buildHeaderMap_(sh).map, scol = act.level === 'hopital' ? 'fs' : 'Structure', st = readColumn_(sh, hm, scol), days = rowDays_(sh, hm);
    var ck = act.level === 'hopital' ? strip_(act.cible) : '', hasCk = ck && st.some(function (v) { var k = strip_(v); return k && (k.indexOf(ck) > -1 || ck.indexOf(k) > -1); });
    var from = act.debut || '', to = act.fin || '9999-12-31', eids = hm[ENQ_ID_COL] ? readColumn_(sh, hm, ENQ_ID_COL) : [], rpv = hm['Formulaire_renseign_par'] ? readColumn_(sh, hm, 'Formulaire_renseign_par') : [], chv = hm['Choisir_l_identifiant'] ? readColumn_(sh, hm, 'Choisir_l_identifiant') : [];
    for (var i = 0; i < st.length; i++) {
      var k = strip_(st[i]); if (!k && !days[i]) continue;
      var d = days[i] || ''; if (from && (!d || d < from)) continue; if (d > to) continue;
      if (hasCk && !(k.indexOf(ck) > -1 || ck.indexOf(k) > -1)) continue;
      repondu++; var ei = String(eids[i] || ''), nL = numOf_(chv[i]);
      if (ei) parE[ei] = (parE[ei] || 0) + 1;
      else if (nL && !/lui[\s-]*m[eê]me/i.test(String(rpv[i] || ''))) { var kk = 'n' + nL; parE[kk] = (parE[kk] || 0) + 1; }   // ancien questionnaire : identifié par « Enquêteur N »
      else sansEnq++;
      var pk = k || '(non renseigné)', pe = parStr[pk] = parStr[pk] || { structure: String(st[i] || '').trim() || '(non renseigné)', soumis: 0 }; pe.soumis++;
      var hit = false; structs.forEach(function (x) { if (!hit && k && x.key === k) { x.repondu++; hit = true; } });
      if (!hit) autres++;
    }
  }
  var sumEff = structs.reduce(function (s, x) { return s + x.effectif; }, 0), effTotal = globalEff || sumEff;
  structs.forEach(function (x) { x.taux = x.effectif > 0 ? Math.round(x.repondu / x.effectif * 1000) / 10 : null; delete x.key; });
  // Détail : toutes les structures (centres) qui ont soumis, avec le nombre de questionnaires du personnel soumis par structure
  var effByKey = {}; structs.forEach(function (x) { effByKey[strip_(x.structure)] = x.effectif; });
  var soumis = Object.keys(parStr).map(function (pk) { var e = parStr[pk], ef = effByKey[pk]; return { structure: e.structure, soumis: e.soumis, effectif: ef === undefined ? null : ef, listee: ef !== undefined }; });
  soumis.sort(function (a, b) { return b.soumis - a.soumis || String(a.structure).localeCompare(String(b.structure), 'fr'); });
  return { effectif: effTotal, repondu: repondu, taux: effTotal > 0 ? Math.round(repondu / effTotal * 1000) / 10 : null, structures: structs, autres: autres, defini: effTotal > 0, soumis: soumis, nbStructuresSoumis: soumis.length,
    parEnq: (function () {
      var out = [], used = {};
      enqList_(act.id).forEach(function (x) { var n = numOf_(x.numero), f = (parE[String(x.id)] || 0); if (n && parE['n' + n]) { f += parE['n' + n]; used['n' + n] = 1; } out.push({ id: x.id, nom: x.nom, prenom: x.prenom, numero: x.numero, faits: f }); });
      Object.keys(parE).forEach(function (k) { if (/^n\d+$/.test(k) && !used[k]) out.push({ id: '', nom: '(non inscrit)', prenom: 'Enquêteur ' + k.slice(1), numero: k.slice(1), faits: parE[k] }); });
      return out;
    })(), sansEnq: sansEnq };   // v85 : personnel enquêté par chaque enquêteur
}
function handleSuiviGet(token, actId) {
  var c = suiviAccess_(token, actId, 'suivi'); if (!c.ok) return c;
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  var r = suiviCompute_(act); r.ok = true; r.activity = actSummary_(act); r.personnel = suiviPersonnel_(act, r); r.generatedAt = new Date().toISOString();
  var sup = []; suiviRows_(AFF_SHEET, AFF_HEADERS).forEach(function (x) { if (String(x.v[0]) === act.id) { var f = findAccountRow_(x.v[1]); if (f) sup.push(String(f.data[6] || f.data[0])); } });
  r.supervisors = sup; r.viewer = c.label;
  if (c.droits && !hasDroit_(c.droits, 'rej')) (r.enqueteurs || []).forEach(function (e) { e.rejets = []; e.appareils = []; e.appareilsCentres = []; });
  if (c.admin) { // v47 : niveau de paiement (montants versés par le comptable)
    var pm_ = payMap_(act.id), pcm_ = payCentresMap_(act.id), tp = 0, np = 0, nnp = 0, rest = 0;
    (r.enqueteurs || []).forEach(function (e) {
      var p = e.id ? pm_[String(e.id)] : null, st = payStatusOf_(e, p, e.id ? (pcm_[String(e.id)] || {}) : {});
      e.paye = st.paye; e.partiel = st.partiel; e.montantPaye = st.montantPaye; e.datePaye = st.datePaye || ''; e.nbCentresPayes = st.nbCentresPayes; e.nbCentresTotal = st.nbCentres;
      var du = Math.round(Number(e.aPayer) || 0); tp += st.montantPaye; if (st.paye) np++; else if (e.inscrit && du > 0) { nnp++; rest += Math.max(0, du - st.montantPaye); }
    });
    r.paiement = r.paiement || {}; r.paiement.totalPaye = tp; r.paiement.nbPayes = np; r.paiement.nbNonPayes = nnp; r.paiement.resteAPayer = rest;
  }
  return r;
}
/** Satisfaction et description de la population d'UNE activité, en temps réel : même moteur que le rapport (repZone_ / repHospital_), limité à cette activité.
 *  Administrateur et superviseurs affectés. */
function handleSuiviSatisfaction(token, actId) {
  var c = suiviAccess_(token, actId, 'sat'); if (!c.ok) return c;
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  try {
    var p = { acts: [act.id], periods: [], compare: [] }, out;
    if (act.level === 'hopital') { p.structure = act.cible || ''; out = repHospital_(p); }
    else { p.zone = act.cible || ''; out = repZone_(p); }
    out.ok = true; out.activity = actSummary_(act); out.generatedAt = new Date().toISOString();
    return out;
  } catch (e) { return { ok: false, error: 'Calcul de la satisfaction impossible : ' + e.message }; }
}
/** Configuration d'une activité : enquêteurs inscrits, objectif commun, montant total à payer (administrateur et superviseurs affectés) ;
 *  superviseurs, affectations et effectif du personnel : administrateur seulement. */
/** Téléphones des enquêteurs d'une activité : demandes en attente et téléphones autorisés (administrateur seulement). */
function handleSuiviDevices(token, actId) {
  var c = suiviAccess_(token, actId); if (!c.ok) return c; if (!c.admin) return { ok: false, error: "Réservé à l'administrateur." };
  var names = {}; enqList_(actId).forEach(function (e) { names[e.id] = e; });
  var list = suiviRows_(AP_SHEET, AP_HEADERS).filter(function (r) { return String(r.v[0]) === String(actId); }).map(function (r) {
    var e = names[String(r.v[1])] || {}, dv = String(r.v[2]);
    return { enqId: String(r.v[1]), nom: e.nom || '', prenom: e.prenom || '', numero: e.numero || '', dev: dv, code: dv.slice(-4), statut: String(r.v[3]), demande: String(r.v[4]), decide: String(r.v[5]), par: String(r.v[6]) };
  });
  return { ok: true, max: MAX_APPAREILS, appareils: list };
}
/** L'administrateur autorise, refuse ou retire un téléphone d'un enquêteur. */
function handleSuiviDeviceDecision(token, actId, enqId, dev, decision) {
  var c = suiviAccess_(token, actId); if (!c.ok) return c; if (!c.admin) return { ok: false, error: "Réservé à l'administrateur." };
  var st = decision === 'SUPPRIME' ? 'SUPPRIME' : decision === 'AUTORISE' ? 'AUTORISE' : decision === 'REFUSE' ? 'REFUSE' : ''; if (!st) return { ok: false, error: 'Décision invalide.' };
  if (st === 'AUTORISE') {   // 2 téléphones autorisés au maximum par enquêteur
    var nAut = suiviRows_(AP_SHEET, AP_HEADERS).filter(function (r) { return String(r.v[0]) === String(actId) && String(r.v[1]) === String(enqId) && String(r.v[2]) !== String(dev) && String(r.v[3]) === 'AUTORISE'; }).length;
    if (nAut >= MAX_APPAREILS) return { ok: false, error: 'Cet enquêteur a déjà ' + MAX_APPAREILS + ' téléphones autorisés : retirez-en un avant d\'en autoriser un autre.' };
  }
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = tsheet_(AP_SHEET, AP_HEADERS), done = false;
    if (st === 'SUPPRIME') {   // v99 : le téléphone (même autorisé et déjà connecté) disparaît totalement de la liste ; ses anciennes réponses restent enregistrées
      var del = suiviRows_(AP_SHEET, AP_HEADERS).filter(function (r) { return String(r.v[0]) === String(actId) && String(r.v[1]) === String(enqId) && String(r.v[2]) === String(dev); }).map(function (r) { return r.row; }).sort(function (x, z) { return z - x; });
      if (!del.length) return { ok: false, error: 'Téléphone introuvable (déjà supprimé ?).' };
      del.forEach(function (n) { sh.deleteRow(n); });
      SpreadsheetApp.flush(); return { ok: true, supprime: true };
    }
    suiviRows_(AP_SHEET, AP_HEADERS).forEach(function (r) {
      if (String(r.v[0]) === String(actId) && String(r.v[1]) === String(enqId) && String(r.v[2]) === String(dev)) {
        sh.getRange(r.row, 4, 1, 4).setNumberFormat('@').setValues([[st, String(r.v[4]), new Date().toISOString(), c.label || c.user]]); done = true;
      }
    });
    if (!done) return { ok: false, error: 'Téléphone introuvable.' };
    SpreadsheetApp.flush(); return { ok: true };
  } finally { lock.releaseLock(); }
}
function handleSuiviConfig(token, actId) {
  var c = suiviAccess_(token, actId, 'conf'); if (!c.ok) return c;
  var out = { ok: true, admin: c.admin, activities: [], supervisors: [], accountants: [] };
  if (c.admin) {
    var v = accountsSheet_().getDataRange().getValues();
    for (var i = 1; i < v.length; i++) if (String(v[i][2]) === SUP_LEVEL) out.supervisors.push({ username: String(v[i][0]), label: String(v[i][6] || v[i][0]), active: v[i][8] === undefined || v[i][8] === '' || v[i][8] === 'OUI' });
    out.accountants = []; for (var k = 1; k < v.length; k++) if (String(v[k][2]) === COMPTA_LEVEL) out.accountants.push({ username: String(v[k][0]), label: String(v[k][6] || v[k][0]) });
    out.activities = activitiesRows_().map(actSummary_);
  }
  if (actId) {
    var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
    out.forms = actForms_(act);
    out.enqueteurs = enqList_(act.id).map(function (x) { return { id: x.id, nom: x.nom, prenom: x.prenom, numero: x.numero }; });
    out.objGlobal = objGlobal_(act.id); out.montant = montantOf_(act.id); var mn_ = minsOf_(act.id); out.dureeMin = mn_.duree; out.intervalleMin = mn_.intervalle; out.tailleCentre = mn_.centre; out.plafonds = plafondsOf_(act.id); out.montantCentre = mn_.montantCentre; out.nbCentres = mn_.nbCentres; out.personnelCouvre = mn_.persCouvre; out.quotas = quotasOf_(act.id); out.maxima = maxOf_(act.id);
    if (c.admin) {
      out.assigned = suiviRows_(AFF_SHEET, AFF_HEADERS).filter(function (r) { return String(r.v[0]) === act.id; }).map(function (r) { return String(r.v[1]); });
      out.effectifs = suiviRows_(EFF_SHEET, EFF_HEADERS).filter(function (r) { return String(r.v[0]) === act.id; }).map(function (r) { return { structure: String(r.v[1]), effectif: Number(r.v[2]) || 0 }; });
    }
  }
  return out;
}
function handleSuiviSave(token, actId, cfg) {
  var c = suiviAccess_(token, actId, 'conf'); if (!c.ok) return c;
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  cfg = cfg || {};
  var num = function (x) { var n = Math.round(Number(String(x).replace(/\s/g, '').replace(',', '.'))); return (n >= 0 && n <= 1000000) ? n : null; };
  var forms = actForms_(act), obj = [], g = cfg.objGlobal || {};
  forms.forEach(function (f) { if (g[f] === undefined || g[f] === null || String(g[f]).trim() === '') return; var n = num(g[f]); if (n !== null) obj.push([act.id, OBJ_ALL, f, String(n)]); });
  var par = [], mt = cfg.montant === undefined || cfg.montant === null ? '' : String(cfg.montant).trim(), m = '';
  if (mt !== '') {
    m = Math.round(Number(mt.replace(/\s/g, '').replace(',', '.')));
    if (!(m >= 0 && m <= 10000000000)) return { ok: false, error: 'Montant total à payer invalide.' };
  }
  var mnum = function (x) { var t = String(x === undefined || x === null ? '' : x).trim().replace(',', '.'); if (t === '') return 0; var n = Number(t); return (n >= 0 && n <= 600) ? Math.round(n * 10) / 10 : null; };
  var dMin = mnum(cfg.dureeMin), iMin = mnum(cfg.intervalleMin);
  if (dMin === null || iMin === null) return { ok: false, error: 'Les durées minimales doivent être comprises entre 0 et 600 minutes.' };
  var tC = Math.round(Number(String(cfg.tailleCentre === undefined || cfg.tailleCentre === null ? '' : cfg.tailleCentre).trim().replace(',', '.')) || 0), pP = 0;
  if (!(tC >= 0 && tC <= 100000) ) return { ok: false, error: 'Taille du centre (0 à 100000) invalide.' };
  var mc = Math.round(Number(String(cfg.montantCentre === undefined || cfg.montantCentre === null ? '' : cfg.montantCentre).trim().replace(/\s/g, '').replace(',', '.')) || 0);
  if (!(mc >= 0 && mc <= 1000000000)) return { ok: false, error: 'Montant par centre invalide.' };
  var qrows = []; forms.forEach(function (f) { var qn = Math.round(Number(String((cfg.quotas || {})[f] === undefined || (cfg.quotas || {})[f] === null ? '' : cfg.quotas[f]).trim().replace(',', '.')) || 0); if (qn > 0 && qn <= 100000) qrows.push([act.id, f, String(qn)]); });
  var xrows = []; forms.forEach(function (f) { var xn = Math.round(Number(String((cfg.maxima || {})[f] === undefined || (cfg.maxima || {})[f] === null ? '' : cfg.maxima[f]).trim().replace(/\s/g, '').replace(',', '.')) || 0); if (xn > 0 && xn <= 1000000) xrows.push([act.id, f, String(xn)]); });
  var prows = []; forms.forEach(function (f) { if (f !== 'usagers' && f !== 'communaute') return; var pn = Math.round(Number(String((cfg.plafonds || {})[f] === undefined || (cfg.plafonds || {})[f] === null ? '' : cfg.plafonds[f]).trim().replace(',', '.')) || 0); if (pn > 100000) pn = 0; if (pn > 0) prows.push([act.id, f, String(pn)]); });
  var pCouvre = (cfg.personnelCouvre === true || cfg.personnelCouvre === 1 || /^(1|true|oui)$/i.test(String(cfg.personnelCouvre || ''))) ? '1' : '';
  var nc = Math.round(Number(String(cfg.nbCentres === undefined || cfg.nbCentres === null ? '' : cfg.nbCentres).trim().replace(',', '.')) || 0);
  if (!(nc >= 0 && nc <= 100000)) return { ok: false, error: 'Nombre de centres invalide.' };
  if (m !== '' || dMin > 0 || iMin > 0 || tC > 0 || mc > 0 || nc > 0 || pCouvre) par.push([act.id, m === '' ? '' : String(m), new Date().toISOString(), c.user, String(dMin), String(iMin), String(tC), String(pP), String(mc), String(nc), pCouvre]);
  var aff = null, eff = null;
  if (c.admin) {
    var okSup = {}; var v = accountsSheet_().getDataRange().getValues(); for (var i = 1; i < v.length; i++) if (String(v[i][2]) === SUP_LEVEL) okSup[String(v[i][0])] = 1;
    aff = []; var seen = {}; (cfg.supervisors || []).forEach(function (u) { u = String(u); if (okSup[u] && !seen[u]) { seen[u] = 1; aff.push([act.id, u]); } });
    eff = []; var seenE = {};
    (cfg.effectifs || []).forEach(function (e) {
      var st = cleanName_(e.structure), n = num(e.effectif); if (n === null) return; var k = strip_(st); if (seenE[k]) return; seenE[k] = 1; eff.push([act.id, st, String(n)]);
    });
  }
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (aff) suiviReplace_(AFF_SHEET, AFF_HEADERS, act.id, aff);
    suiviReplace_(OBJ_SHEET, OBJ_HEADERS, act.id, obj); suiviReplace_(PAR_SHEET, PAR_HEADERS, act.id, par); suiviReplace_(QC_SHEET, QC_HEADERS, act.id, qrows); suiviReplace_(PJ_SHEET, PJ_HEADERS, act.id, prows);
    if (cfg.maxima) suiviReplace_(MAXC_SHEET, MAXC_HEADERS, act.id, xrows);   // une ancienne page en cache n'efface pas les maxima
    if (eff) suiviReplace_(EFF_SHEET, EFF_HEADERS, act.id, eff);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return { ok: true, superviseurs: aff ? aff.length : null, objectifs: obj.length, effectifs: eff ? eff.length : null, montant: (par.length && par[0][1] !== '') ? Number(par[0][1]) : null, dureeMin: dMin, intervalleMin: iMin, tailleCentre: tC, plafonds: cfg.plafonds || {}, montantCentre: mc, nbCentres: nc };
}
/** v61 : effectif du personnel attendu, saisi par un superviseur auquel l'administrateur a accordé le droit « eff ».
 *  Remplace les lignes de la feuille Effectifs pour l'activité ; le suivi du personnel est recalculé et renvoyé aussitôt. */
function handleSuiviEffGet(token, actId) {
  var c = suiviAccess_(token, actId, 'eff'); if (!c.ok) return c;
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  var eff = suiviRows_(EFF_SHEET, EFF_HEADERS).filter(function (r) { return String(r.v[0]) === act.id; }).map(function (r) { return { structure: String(r.v[1] || ''), effectif: Number(r.v[2]) || 0 }; });
  return { ok: true, activity: actSummary_(act), effectifs: eff };
}
function handleSuiviEffSave(token, actId, list) {
  var c = suiviAccess_(token, actId, 'eff'); if (!c.ok) return c;
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  var rows = [], seen = {}, bad = '';
  (list || []).forEach(function (e) {
    e = e || {};
    var st = cleanName_(e.structure), raw = String(e.effectif === undefined || e.effectif === null ? '' : e.effectif).replace(/\s/g, '').replace(',', '.');
    if (raw === '') return;
    var n = Math.round(Number(raw)); if (!(n >= 0 && n <= 1000000)) { bad = 'Effectif invalide' + (st ? ' pour « ' + st + ' »' : '') + ' (0 à 1 000 000).'; return; }
    var k = strip_(st); if (seen[k]) return; seen[k] = 1; rows.push([act.id, st, String(n)]);
  });
  if (bad) return { ok: false, error: bad };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { suiviReplace_(EFF_SHEET, EFF_HEADERS, act.id, rows); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  return { ok: true, lignes: rows.length, personnel: suiviPersonnel_(act, {}) };
}
function handleCreateSupervisor(token, username, label, password) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  username = String(username || '').trim(); label = cleanName_(label) || username;
  if (!/^[A-Za-z0-9._-]{3,30}$/.test(username)) return { ok: false, error: "Identifiant : 3 à 30 caractères (lettres, chiffres, point, tiret, souligné), sans espace." };
  if (String(password || '').length < 8) return { ok: false, error: 'Le mot de passe doit contenir au moins 8 caractères.' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (findAccountRow_(username)) return { ok: false, error: 'Cet identifiant existe déjà.' };
    var sh = accountsSheet_(), row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 9).setNumberFormat('@').setValues([[username, sha256Hex_(username + ':' + password), SUP_LEVEL, '', '', '', label, new Date().toISOString(), 'OUI']]);
    setPlainPwd_(row, password);
    return { ok: true, username: username, label: label };
  } finally { lock.releaseLock(); }
}
var COMPTA_LEVEL = 'comptable';
function handleCreateAccountant(token, username, label, password) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  username = String(username || '').trim(); label = cleanName_(label) || username;
  if (!/^[A-Za-z0-9._-]{3,30}$/.test(username)) return { ok: false, error: "Identifiant : 3 à 30 caractères (lettres, chiffres, point, tiret, souligné), sans espace." };
  if (String(password || '').length < 8) return { ok: false, error: 'Le mot de passe doit contenir au moins 8 caractères.' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (findAccountRow_(username)) return { ok: false, error: 'Cet identifiant existe déjà.' };
    var sh = accountsSheet_(), row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 9).setNumberFormat('@').setValues([[username, sha256Hex_(username + ':' + password), COMPTA_LEVEL, '', '', '', label, new Date().toISOString(), 'OUI']]);
    setPlainPwd_(row, password);
    return { ok: true, username: username, label: label };
  } finally { lock.releaseLock(); }
}
/** Accès comptabilité : le comptable (lecture et paiement) ; l'administrateur peut consulter. */
function comptaAccess_(token) {
  var s = token ? findSession_(token) : null; if (!s) return { ok: false, error: 'Session invalide ou expirée, reconnectez-vous.' };
  var a = findAccountRow_(s.username); if (!a || a.data[8] === 'NON') return { ok: false, error: 'Compte désactivé ou introuvable.' };
  var lvl = String(a.data[2]);
  if (normLevel_(lvl) === 'responsable') {
    var dr = droitsOfRow_(a.data);
    if (!hasDroit_(dr, 'compta_view')) return { ok: false, error: "Ce droit ne vous a pas été accordé par l'administrateur." };
    return { ok: true, canPay: hasDroit_(dr, 'compta_pay'), user: s.username, label: String(a.data[6] || s.username), droits: dr };
  }
  if (lvl === COMPTA_LEVEL) return { ok: true, canPay: true, user: s.username, label: String(a.data[6] || s.username), actMap: assignedActs_(a.data) };
  if (lvl === 'admin') return { ok: true, canPay: false, user: s.username, label: String(a.data[6] || s.username) };
  return { ok: false, error: 'Accès réservé au comptable.' };
}
/** Liste des activités et, pour l'activité choisie, des enquêteurs avec le montant qui leur revient, l'état de la facture et du paiement. */
function comptaActOk_(c, actId) { if (c.actMap && !c.actMap[String(actId)]) return false; return !c.droits || actOk_(c.droits, actId); }
function handleComptaGet(token, actId) {
  var c = comptaAccess_(token); if (!c.ok) return c;
  if (actId && !comptaActOk_(c, actId)) return { ok: false, error: 'Cette activité ne vous est pas confiée.' };
  var acts = activitiesRows_().filter(function (a) { return comptaActOk_(c, a.id); }).map(function (a) { return { id: a.id, name: a.name, level: a.level, cible: a.cible, debut: a.debut, fin: a.fin }; });
  acts.sort(function (x, y) { return (x.debut || '') < (y.debut || '') ? 1 : (x.debut || '') > (y.debut || '') ? -1 : 0; });
  var out = { ok: true, canPay: c.canPay, label: c.label, activities: acts, enqueteurs: [] };
  if (!actId) return out;
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  var enqById = {}; enqList_(actId).forEach(function (e) { enqById[e.id] = e; });
  var comp = suiviCompute_(act), pays = {}, pcm = payCentresMap_(actId);
  suiviRows_(PAY_SHEET, PAY_HEADERS).forEach(function (r) { if (String(r.v[0]) === String(actId) && String(r.v[3]) === 'PAYE') pays[String(r.v[1])] = { montant: Number(r.v[2]) || 0, date: String(r.v[4]), par: String(r.v[5]), momo: String(r.v[6]) }; });
  comp.enqueteurs.forEach(function (e) {
    if (!e.id || !enqById[e.id]) return;
    var en = enqById[e.id], p = pays[e.id] || null, st = payStatusOf_(e, p, pcm[String(e.id)] || {});
    out.enqueteurs.push({ id: en.id, nom: en.nom, prenom: en.prenom, numero: en.numero, momo: en.momo, montant: Math.round(Number(e.aPayer) || 0), valide: en.valide, paye: st.paye, payeGlobal: !!p, partiel: st.partiel, montantPaye: st.montantPaye,
      paiement: p || (st.paye ? { montant: st.montantPaye, date: st.datePaye } : null), centres: st.centres, nbCentresPayes: st.nbCentresPayes });
  });
  out.enqueteurs.sort(function (x, y) { return (x.nom + ' ' + x.prenom).localeCompare(y.nom + ' ' + y.prenom); });
  return out;
}
/** Le comptable coche « paiement effectué » (ou annule) après le transfert MTN MoMo. Le montant est recalculé par le serveur.
 *  v47 : « manuel » = paiement déjà effectué en dehors de l'application (facture non validée, MoMo absent, montant ajusté…) : aucune condition préalable ;
 *  le comptable peut préciser le montant réellement versé et la date du versement. */
function handleComptaPay(token, actId, enqId, paid, montant, date, manuel) {
  var c = comptaAccess_(token); if (!c.ok) return c; if (!c.canPay) return { ok: false, error: 'Seul le comptable peut enregistrer un paiement.' };
  if (!comptaActOk_(c, actId)) return { ok: false, error: 'Cette activité ne vous est pas confiée.' };
  var en = enqById_(actId, enqId); if (!en) return { ok: false, error: 'Enquêteur introuvable.' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ex = paymentOf_(actId, enqId), sh = tsheet_(PAY_SHEET, PAY_HEADERS);
    if (!paid) { if (ex) sh.getRange(ex.row, 4, 1, 3).setNumberFormat('@').setValues([['ANNULE', new Date().toISOString(), c.label]]); SpreadsheetApp.flush(); return { ok: true }; }
    if (ex) return { ok: true, already: true };
    manuel = (manuel === true || manuel === 'true' || manuel === 1 || manuel === '1');
    if (!manuel) {
      if (!en.valide) return { ok: false, error: "La facture de cet enquêteur n'a pas encore été validée par l'administrateur." };
      if (!cleanMomo_(en.momo)) return { ok: false, error: "Cet enquêteur n'a pas renseigné de numéro MTN MoMo valide (8 chiffres)." };
    }
    var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
    var me = null; suiviCompute_(act).enqueteurs.forEach(function (e) { if (String(e.id) === String(enqId)) me = e; });
    var calc = Math.round(Number(me && me.aPayer) || 0), mt = calc;
    if (manuel) { var m2 = Math.round(Number(String(montant == null ? '' : montant).replace(/\s/g, '').replace(',', '.'))); if (m2 > 0) mt = m2; }
    if (mt <= 0) return { ok: false, error: manuel ? 'Indiquez le montant déjà versé à cet enquêteur.' : 'Aucun montant à payer pour cet enquêteur.' };
    var when = new Date().toISOString(); if (manuel && /^\d{4}-\d{2}-\d{2}$/.test(String(date || ''))) when = String(date) + 'T12:00:00.000Z';
    sh.getRange(sh.getLastRow() + 1, 1, 1, PAY_HEADERS.length).setNumberFormat('@').setValues([[String(actId), String(enqId), String(mt), 'PAYE', when, c.label + (manuel ? ' (déjà payé hors application)' : ''), en.momo || '']]);
    SpreadsheetApp.flush(); return { ok: true, montant: mt };
  } finally { lock.releaseLock(); }
}
/** Paiements enregistrés (statut PAYE) d'une activité, indexés par id d'enquêteur. */
function payMap_(actId) {
  var m = {}; suiviRows_(PAY_SHEET, PAY_HEADERS).forEach(function (r) { if (String(r.v[0]) === String(actId) && String(r.v[3]) === 'PAYE') m[String(r.v[1])] = { montant: Number(r.v[2]) || 0, date: String(r.v[4]), par: String(r.v[5]), momo: String(r.v[6]) }; });
  return m;
}
/** Tableau de bord des paiements : pour CHAQUE activité (toute activité ajoutée apparaît d'elle-même), montants dus / payés et liste de ceux qui n'ont pas encore reçu. Comptable et administrateur. */
function handlePayStats(token) {
  var c = comptaAccess_(token); if (!c.ok) return c;
  var out = { ok: true, activities: [], generatedAt: new Date().toISOString() };
  activitiesRows_().forEach(function (a) {
    if (!comptaActOk_(c, a.id)) return;
    var comp; try { comp = suiviCompute_(a); } catch (e) { return; }
    var pays = payMap_(a.id), pcm = payCentresMap_(a.id), enqById = {}; enqList_(a.id).forEach(function (e) { enqById[e.id] = e; });
    var row = { id: a.id, name: a.name, cible: a.cible, level: a.level, debut: a.debut, fin: a.fin, nbADu: 0, nbPayes: 0, totalPaye: 0, reste: 0, totalDu: 0, nonPayes: [], payes: [] };
    (comp.enqueteurs || []).forEach(function (e) {
      var en = e.id ? enqById[e.id] : null; if (!en) return;
      var du = Math.round(Number(e.aPayer) || 0), p = pays[String(e.id)] || null, st = payStatusOf_(e, p, pcm[String(e.id)] || {});
      row.totalPaye += st.montantPaye;
      if (st.paye) { row.nbPayes++; row.payes.push({ nom: en.nom, prenom: en.prenom, numero: en.numero, montant: st.montantPaye, date: st.datePaye }); }
      else if (du > 0) row.nonPayes.push({ nom: en.nom, prenom: en.prenom, numero: en.numero, momo: en.momo, montant: Math.max(0, du - st.montantPaye), valide: !!en.valide, partiel: st.partiel });
    });
    row.nonPayes.forEach(function (x) { row.reste += x.montant; });
    row.nbADu = row.nbPayes + row.nonPayes.length; row.totalDu = row.totalPaye + row.reste;
    var srt = function (x, y) { return (x.nom + ' ' + x.prenom).localeCompare(y.nom + ' ' + y.prenom); };
    row.nonPayes.sort(srt); row.payes.sort(srt);
    out.activities.push(row);
  });
  out.activities.sort(function (x, y) { return (x.debut || '') < (y.debut || '') ? 1 : (x.debut || '') > (y.debut || '') ? -1 : 0; });
  return out;
}
function handleSetSupervisorPassword(token, username, password) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  if (String(password || '').length < 8) return { ok: false, error: 'Le mot de passe doit contenir au moins 8 caractères.' };
  var f = findAccountRow_(username); if (!f || (String(f.data[2]) !== SUP_LEVEL && String(f.data[2]) !== COMPTA_LEVEL)) return { ok: false, error: 'Compte introuvable.' };
  var sh = accountsSheet_(); sh.getRange(f.row, 2).setValue(sha256Hex_(String(f.data[0]).trim() + ':' + password)); setPlainPwd_(f.row, password); sh.getRange(f.row, 8).setValue(new Date().toISOString());
  invalidateSessionsForUser_(String(f.data[0]).trim());
  return { ok: true };
}

/* ---------- Rapports et présentations (v28) : réservé au compte administrateur ---------- */
// Les rapports Word et PowerPoint se construisent dans le navigateur de l'administrateur à partir de ces données.
// Rien n'est publié : seul le niveau « admin » peut lire les données de rapport, les brouillons et les paramètres saisis.
var RAP_SHEET = 'Rapports', RAP_HEADERS = ['Id', 'Titre', 'Niveau', 'Structure', 'Périodes', 'Activités', 'Comparaison', 'Paramètres', 'Statut', 'ModifiéLe', 'Logo', 'Carte', 'Photo'];
var RAPF_SHEET = 'RapportFigures', RAPF_HEADERS = ['RapportId', 'Rang', 'Legende', 'Section', 'Data'];
function repFigLoad_() {
  var v = getOrCreateSheet_(RAPF_SHEET, RAPF_HEADERS).getDataRange().getValues(), o = {};
  for (var i = 1; i < v.length; i++) { var id = String(v[i][0]); if (!id) continue; (o[id] = o[id] || []).push({ rang: Number(v[i][1]) || 0, legende: String(v[i][2] || ''), section: String(v[i][3] || 'cadre'), src: String(v[i][4] || '') }); }
  Object.keys(o).forEach(function (k) { o[k].sort(function (a, b) { return a.rang - b.rang; }); });
  return o;
}
function repFigSave_(id, figs) {
  var sh = getOrCreateSheet_(RAPF_SHEET, RAPF_HEADERS), v = sh.getDataRange().getValues();
  for (var i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(id)) sh.deleteRow(i + 1);
  (figs || []).slice(0, 4).forEach(function (f, k) { sh.appendRow([id, k + 1, String(f.legende || '').slice(0, 200), ['cadre', 'methodes', 'resultats', 'annexes'].indexOf(f.section) >= 0 ? f.section : 'cadre', String(f.src || '')]); });
}
var REP_CIBLES = [
  { key: 'usagers', sheet: SHEET_USAGERS, t: T_USAGERS, cats: CATEGORY_MAP.usagers },
  { key: 'personnels', sheet: SHEET_PERSONNELS, t: T_PERSONNELS, cats: CATEGORY_MAP.personnels },
  { key: 'cogecs', sheet: SHEET_COGECS, t: T_COGECS, cats: CATEGORY_MAP.cogecs }
];
function repRound1_(x) { return typeof x === 'number' && isFinite(x) ? Math.round(x * 10) / 10 : null; }
function repPc_(x) { return typeof x === 'number' && isFinite(x) ? Math.round(x * 1000) / 10 : null; }
function repMean_(a) { var s = 0, n = 0; a.forEach(function (v) { if (typeof v === 'number') { s += v; n++; } }); return n ? s / n : null; }
function repCount_(arr) { var o = {}; arr.forEach(function (v) { v = String(v === undefined || v === null ? '' : v).trim(); if (v) o[v] = (o[v] || 0) + 1; }); return o; }
function repAgeBucket_(a) { a = Number(a); if (!isFinite(a) || a <= 0) return ''; return a < 25 ? 'Moins de 25 ans' : a <= 50 ? 'Entre 25 et 50 ans' : 'Plus de 50 ans'; }
/** Filtre : périodes (union de plages de dates) ET activités (colonne IdActivité). Aucun des deux = toutes les réponses. */
function repFilter_(ids, acts) {
  var all = periodsList_(), rg = [];
  (ids || []).forEach(function (id) { all.forEach(function (q) { if (q.id === String(id)) rg.push(q); }); });
  var al = (acts || []).map(String), win = [];
  if (al.length) activitiesRows_().forEach(function (a) { if (al.indexOf(String(a.id)) >= 0) win.push({ debut: a.debut || '', fin: a.fin || '9999-12-31' }); });
  return { ranges: rg, acts: al, actWin: win };
}
/** free = formulaire en accès libre (personnel) : sans code QR, la réponse n'a pas d'identifiant d'activité ; elle est rattachée à l'activité par sa date (début – fin). */
function repKeep_(f, day, actId, free) {
  if (f.acts.length) {
    if (actId) { if (f.acts.indexOf(String(actId)) < 0) return false; }
    else if (free) { var inWin = false; (f.actWin || []).forEach(function (w) { if (day && (!w.debut || day >= w.debut) && day <= w.fin) inWin = true; }); if (!inWin) return false; }
    else return false;
  }
  if (f.ranges.length) { var ok = false; f.ranges.forEach(function (r) { if (day && day >= r.start && day <= r.end) ok = true; }); if (!ok) return false; }
  return true;
}
function repOptions_(token) {
  var c = requireRight_(token, 'rapports'); if (!c.ok) return c;
  var ref = referentiel_(), zones = {}, communes = {};
  Object.keys(ref).forEach(function (k) { var z = ref[k].zone || ''; if (z) { (zones[z] = zones[z] || []).push(k); } communes[k] = z; });
  var hosp = {};
  /* v101 : un hôpital est proposé dès qu'il a au moins UN questionnaire, quelle que soit la cible (usagers, personnel ou communauté) */
  HOSP_KEYS.forEach(function (k) {
    try {
      var cfg = HOSP_CFG[k], sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(cfg.sheet);
      if (sh && sh.getLastRow() >= 2) { var hm = buildHeaderMap_(sh).map; readColumn_(sh, hm, cfg.hosp).forEach(function (h) { h = String(h || '').trim(); if (h) hosp[h] = (hosp[h] || 0) + 1; }); }
    } catch (e) {}
  });
  return { ok: true, periods: periodsList_(), activities: activitiesRows_().map(function (a) { return { id: a.id, name: a.name, level: a.level, debut: a.debut, fin: a.fin }; }),
    zones: Object.keys(zones).sort().map(function (z) { return { name: z, communes: zones[z].sort() }; }), hospitals: Object.keys(hosp).sort() };
}
/** Chargement des lignes des 3 cibles « zone sanitaire » : une ligne = un questionnaire avec ses scores par domaine (0 à 1). */
function repLoadZone_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), out = {};
  REP_CIBLES.forEach(function (d) {
    var o = { names: d.cats.map(function (c) { return c.name; }), rows: [] }; out[d.key] = o;
    var sh = ss.getSheetByName(d.sheet), t = ss.getSheetByName(d.t);
    if (!sh || !t || sh.getLastRow() < 2) return;
    var hm = buildHeaderMap_(sh).map, rc = function (h) { return readColumn_(sh, hm, h); };
    var com = rc('Commune'), str = rc('Structure'), days = rowDays_(sh, hm), act = rc(ACT_ID_COL), age = rc('Âge'), sex = rc('Sexe'), sco = rc('Niveau de scolarité'), pro = rc('Profession'), ver = rc('Verbatims');
    var cgD = rc('Quels sont, selon vous, les principaux défis rencontrés par le COGECS dans l’exercice de sa mission ?'), cgF = rc("Qu'est-ce qui vous frustre au sein de ce centre ?"), cgP = rc('Que proposez vous pour améliorer les prestations au sein de ce centre ?');
    var cs = computeCategoryScores_(t, d.cats, com.length);
    for (var i = 0; i < com.length; i++) {
      var c = String(com[i] || '').trim(); if (!c) continue;
      var dd = {}; o.names.forEach(function (n) { dd[n] = cs[n] ? cs[n][i] : null; });
      o.rows.push({ com: c, str: String(str[i] || '').trim(), day: days[i] || '', act: String(act[i] || ''), age: age[i], sex: String(sex[i] || '').trim(), sco: String(sco[i] || '').trim(), pro: String(pro[i] || '').trim(), ver: String(ver[i] || '').trim(), tx: { defis: String(cgD[i] || '').trim(), frustre: String(cgF[i] || '').trim(), propose: String(cgP[i] || '').trim() }, d: dd });
    }
  });
  return out;
}
/** Agrégats par formation sanitaire, commune et zone (domaine = moyenne des questionnaires ; commune = moyenne des formations ; zone = moyenne des communes). */
function repSummarizeZone_(data, f, communes) {
  var res = { n: {}, communes: [], byCommune: {}, byStructure: {}, zone: {} };
  var sel = {};
  REP_CIBLES.forEach(function (d) {
    var names = data[d.key].names;
    sel[d.key] = data[d.key].rows.filter(function (r) { return (!communes || !communes.length || communes.indexOf(r.com) >= 0) && repKeep_(f, r.day, r.act, d.key === 'personnels'); });
    res.n[d.key] = sel[d.key].length;
  });
  var comSet = {};
  REP_CIBLES.forEach(function (d) { sel[d.key].forEach(function (r) { comSet[r.com] = 1; }); });
  res.communes = Object.keys(comSet).sort();
  function groupScores(rows, names) {
    var d = {}; names.forEach(function (n) { d[n] = repMean_(rows.map(function (r) { return r.d[n]; })); });
    var o = repMean_(names.map(function (n) { return d[n]; }));
    return { n: rows.length, d: d, o: o };
  }
  REP_CIBLES.forEach(function (d) {
    var names = data[d.key].names, byFs = {};
    sel[d.key].forEach(function (r) { var k = r.com + '||' + (r.str || '(non renseignée)'); (byFs[k] = byFs[k] || []).push(r); });
    Object.keys(byFs).forEach(function (k) {
      var p = k.split('||'), g = groupScores(byFs[k], names);
      var s = res.byStructure[p[1]] = res.byStructure[p[1]] || { commune: p[0] };
      s[d.key] = g;
    });
    res.communes.forEach(function (c) {
      var fsList = Object.keys(res.byStructure).filter(function (s) { return res.byStructure[s].commune === c && res.byStructure[s][d.key]; });
      var dd = {}; names.forEach(function (n) { dd[n] = repMean_(fsList.map(function (s) { return res.byStructure[s][d.key].d[n]; })); });
      var cm = res.byCommune[c] = res.byCommune[c] || {};
      cm[d.key] = { n: sel[d.key].filter(function (r) { return r.com === c; }).length, nFs: fsList.length, d: dd, o: repMean_(names.map(function (n) { return dd[n]; })) };
    });
    var zd = {}; names.forEach(function (n) { zd[n] = repMean_(res.communes.map(function (c) { return res.byCommune[c][d.key] ? res.byCommune[c][d.key].d[n] : null; })); });
    res.zone[d.key] = { n: sel[d.key].length, d: zd, o: repMean_(names.map(function (n) { return zd[n]; })) };
  });
  var keys = REP_CIBLES.map(function (d) { return d.key; });
  res.communes.forEach(function (c) { res.byCommune[c].combined = repMean_(keys.map(function (k) { return res.byCommune[c][k] ? res.byCommune[c][k].o : null; })); });
  res.zone.combined = repMean_(keys.map(function (k) { return res.zone[k] ? res.zone[k].o : null; }));
  Object.keys(res.byStructure).forEach(function (s) { res.byStructure[s].combined = repMean_(keys.map(function (k) { return res.byStructure[s][k] ? res.byStructure[s][k].o : null; })); });
  res._sel = sel;
  return res;
}
function repRound_(o) {   // arrondit tous les scores (0..1) en pourcentages à une décimale
  if (o === null || o === undefined) return o;
  if (typeof o === 'number') return o;
  if (Array.isArray(o)) return o.map(repRound_);
  if (typeof o === 'object') { var r = {}; Object.keys(o).forEach(function (k) { r[k] = repRound_(o[k]); }); return r; }
  return o;
}
function repPct_(o) {     // convertit les champs d (domaines), o et combined de 0..1 vers 0..100
  if (!o || typeof o !== 'object') return o;
  Object.keys(o).forEach(function (k) {
    var v = o[k];
    if ((k === 'o' || k === 'combined') && typeof v === 'number') o[k] = repRound1_(v * 100);
    else if (k === 'd' && v) Object.keys(v).forEach(function (n) { v[n] = typeof v[n] === 'number' ? repRound1_(v[n] * 100) : null; });
    else if (v && typeof v === 'object' && k !== '_sel') repPct_(v);
  });
  return o;
}
function repDemoZone_(sel, communes) {
  var out = { usagers: {}, personnels: {}, cogecs: {} };
  communes.forEach(function (c) {
    var u = sel.usagers.filter(function (r) { return r.com === c; }), p = sel.personnels.filter(function (r) { return r.com === c; }), g = sel.cogecs.filter(function (r) { return r.com === c; });
    out.usagers[c] = { n: u.length, ageMoy: repRound1_(repMean_(u.map(function (r) { return Number(r.age) > 0 ? Number(r.age) : null; }))), age: repCount_(u.map(function (r) { return repAgeBucket_(r.age); })), sexe: repCount_(u.map(function (r) { return r.sex; })), scolarite: repCount_(u.map(function (r) { return r.sco; })), profession: repCount_(u.map(function (r) { return r.pro; })) };
    out.personnels[c] = { n: p.length, ageMoy: repRound1_(repMean_(p.map(function (r) { return Number(r.age) > 0 ? Number(r.age) : null; }))), age: repCount_(p.map(function (r) { return repAgeBucket_(r.age); })), sexe: repCount_(p.map(function (r) { return r.sex; })), scolarite: repCount_(p.map(function (r) { return r.sco; })) };
    out.cogecs[c] = { n: g.length, ageMoy: repRound1_(repMean_(g.map(function (r) { return Number(r.age) > 0 ? Number(r.age) : null; }))) };
  });
  return out;
}
function repVerbatims_(sel) {
  /* Verbatims par cible : usagers (champ « Verbatims »), membres des COGECS (défis, frustrations, propositions). Le formulaire du personnel soignant n'a pas de champ libre. */
  var out = { usagers: [], cogecs: [], personnels: [] }, seen = {};
  function ok(v) { return v && v.length > 3 && !/^(rien|ras|néant|neant|non|aucun|aucune|r\.?a\.?s\.?)\.?$/i.test(v.trim()); }
  (sel.usagers || []).forEach(function (r) { var v = r.ver; if (ok(v) && !seen['u' + v.toLowerCase()]) { seen['u' + v.toLowerCase()] = 1; out.usagers.push({ commune: r.com, structure: r.str, texte: v.slice(0, 300) }); } });
  (sel.cogecs || []).forEach(function (r) {
    var t = r.tx || {}, o = { commune: r.com, structure: r.str, defis: ok(t.defis) ? t.defis.slice(0, 300) : '', frustre: ok(t.frustre) ? t.frustre.slice(0, 300) : '', propose: ok(t.propose) ? t.propose.slice(0, 300) : '' };
    if (o.defis || o.frustre || o.propose) out.cogecs.push(o);
  });
  out.usagers = out.usagers.slice(0, 400); out.cogecs = out.cogecs.slice(0, 200);
  return out;
}
function repZone_(p) {
  var data = repLoadZone_(), ref = referentiel_(), communes = [];
  if (p.zone) Object.keys(ref).forEach(function (k) { if (ref[k].zone === p.zone) communes.push(k); });
  if (p.communes && p.communes.length) communes = p.communes;
  var f = repFilter_(p.periods, p.acts), main = repSummarizeZone_(data, f, communes), sel = main._sel;
  var demo = repDemoZone_(sel, main.communes), verb = repVerbatims_(sel);
  var byPeriod = [];
  if (f.ranges.length > 1) f.ranges.forEach(function (r) {
    var s = repSummarizeZone_(data, { ranges: [r], acts: f.acts, actWin: f.actWin }, communes); delete s._sel;
    byPeriod.push({ id: r.id, label: r.label, start: r.start, end: r.end, sum: repPct_(s) });
  });
  var cmp = null;
  if (p.compare && p.compare.length) {
    var f2 = repFilter_(p.compare, []), s2 = repSummarizeZone_(data, f2, communes); delete s2._sel;
    cmp = { labels: f2.ranges.map(function (r) { return r.label; }), sum: repPct_(s2) };
  }
  delete main._sel; repPct_(main);
  // Registre complet des centres par commune (y compris ceux sans aucune réponse) pour le tableau d'avancement
  var regCom = communes.length ? communes.slice() : Object.keys(STRUCTURE_COMMUNE).map(function (s) { return STRUCTURE_COMMUNE[s]; }).filter(function (c, i, a) { return a.indexOf(c) === i; });
  var registre = {}; regCom.forEach(function (cn) { registre[cn] = []; });
  Object.keys(STRUCTURE_COMMUNE).forEach(function (s) { var cn = STRUCTURE_COMMUNE[s]; if (registre[cn]) registre[cn].push(s); });
  Object.keys(registre).forEach(function (cn) { registre[cn].sort(function (a, b) { return String(a).localeCompare(String(b), 'fr'); }); });
  var domains = {}; REP_CIBLES.forEach(function (d) { domains[d.key] = data[d.key].names; });
  return { level: 'zone', zone: p.zone || '', registre: registre, communes: main.communes, domains: domains, main: main, demo: demo, verbatims: verb, byPeriod: byPeriod, compare: cmp,
    periodLabels: f.ranges.map(function (r) { return r.label; }), start: f.ranges.length ? f.ranges.map(function (r) { return r.start; }).sort()[0] : '', end: f.ranges.length ? f.ranges.map(function (r) { return r.end; }).sort().pop() : '' };
}
/** Hôpital : score par rubrique et par question, usagers (hospitalisés / ambulatoires), personnel, communauté. */
function repLoadHosp_(key, hospName) {
  var cfg = HOSP_CFG[key], RC = HOSP_RCFG[key].cats, ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(cfg.sheet), rows = [], texts = {};
  if (!sh || sh.getLastRow() < 2) return { rows: rows, texts: texts };
  var v = sh.getDataRange().getValues(), ci = {};
  v[0].forEach(function (h, i) { var t = String(h || '').trim(); if (t && ci[t] === undefined) ci[t] = i; });
  var iH = ci[cfg.hosp]; if (iH === undefined) return { rows: rows, texts: texts };
  var i1 = ci[DATE_COLUMN], i2 = ci['today'], i3 = ci['start'], iA = ci[ACT_ID_COL], want = strip_(hospName);
  var textCols = ['I4', 'I5', 'Q23', 'Q24', 'Si_oui_lesquelles', 'Avez_vous_autre_chose_dire', 'Si_non_pourquoi', 'Si_non_pourquoi_001', 'Quelles_sont_les_pri_cice_de_vos_devoirs_'].filter(function (h) { return ci[h] !== undefined; });
  textCols = textCols.concat(Object.keys(ci).filter(function (h) { return /pas_aim|recommand|am_lior|suggest|Qu_est_ce|plainte|Ce_que/i.test(h) && h !== 'Avez_vous_des_suggestions_part' && textCols.indexOf(h) < 0; }));
  function g(row, name) { var k = ci[name]; return k === undefined || row[k] === null || row[k] === undefined ? '' : String(row[k]).trim(); }
  for (var r = 1; r < v.length; r++) {
    var row = v[r]; if (strip_(row[iH]) !== want) continue;
    var cs = {}, it = {};
    RC.forEach(function (cat) {
      var s = 0, n = 0;
      cat.items.forEach(function (x) {
        var k = ci[x.c]; if (k === undefined) return;
        var raw = row[k] === undefined || row[k] === null ? '' : String(row[k]).trim(), sc = null;
        if (!raw) return;
        if (x.num) { var nv = parseFloat(raw.replace(',', '.')); if (isFinite(nv)) sc = nv >= (x.thr || 5) ? 1 : 0; }
        else { var m = HOSP_SCALES[x.l]; if (!m || m[raw] === undefined) return; sc = m[raw]; if (x.i) sc = 1 - sc; }
        if (sc === null) return;
        it[x.c] = sc; s += sc; n++;
      });
      cs[cat.n] = n > 0 ? s / n : null;
    });
    var day = (i1 !== undefined ? day_(row[i1]) : '') || (i2 !== undefined ? day_(row[i2]) : '') || (i3 !== undefined ? day_(row[i3]) : '');
    var oth = {}; ['AA1', 'AA2', 'AA3', 'AA4', 'I1', 'I2', 'D1_Precise', 'D2_Precise', 'D3_Precise', 'D4_Precise', 'D2_Precise_001', 'couleur_tenue', 'A1a'].forEach(function (n) { oth[n] = g(row, n); });
    oth.raison = g(row, 'Raison_Choix') || g(row, 'Si_vous_devrez_reven_s_motivants_ce_choix');
    rows.push({ day: day, act: iA !== undefined ? String(row[iA] || '') : '', cs: cs, it: it, oth: oth, hosp: g(row, 'Hospitalisation'), age: g(row, 'Age') || g(row, 'age'), sex: g(row, 'Sexe'), pro: g(row, 'Profession'), ins: g(row, 'Instruction'), com: g(row, 'commune'), suj: g(row, 'Sujet_enqu_t'),
      tx: textCols.map(function (h) { return [h, g(row, h)]; }).filter(function (x) { return x[1].length > 3; }) });
  }
  return { rows: rows, texts: texts };
}
/** Méthode du rapport Word hôpital : le score d'une question = moyenne des réponses cotées de 0 à 1 ; le score d'un domaine = moyenne des scores de ses questions
 *  (poids égal par question) ; chez les usagers, « Moyenne » = moyenne des hospitalisés et des ambulatoires (une colonne vide, « NA », est ignorée) ;
 *  le taux d'une cible = moyenne de ses domaines. */
function repSummarizeHosp_(key, rows, f) {
  var cfg = HOSP_CFG[key], RC = HOSP_RCFG[key].cats, sel = rows.filter(function (r) { return repKeep_(f, r.day, r.act, key === 'personnel'); });
  function agg(list) {
    var cr = {}, ir = {}, dom = {};
    RC.forEach(function (cat) {
      ir[cat.n] = cat.items.map(function (x) { var a = list.map(function (r) { return typeof r.it[x.c] === 'number' ? r.it[x.c] : null; }).filter(function (z) { return z !== null; }); return { c: x.c, t: x.t, n: a.length, v: a.length ? repMean_(a) : null }; });
      cr[cat.n] = repMean_(ir[cat.n].map(function (x) { return x.v; }));
      var d = list.map(function (r) { return r.cs[cat.n]; }).filter(function (z) { return typeof z === 'number'; }), m = repMean_(d), vv = null;
      if (d.length > 1) { vv = 0; d.forEach(function (z) { vv += (z - m) * (z - m); }); vv = vv / (d.length - 1); }
      dom[cat.n] = { n: d.length, m: m === null ? null : Math.round(m * 10000) / 100, v: vv === null ? null : Math.round(vv * 1000000) / 100 };
    });
    return { n: list.length, cr: cr, ir: ir, dom: dom };
  }
  function pub(a) {
    var cats = {}, items = {}, o = repMean_(RC.map(function (c) { return a.cr[c.n]; }));
    RC.forEach(function (cat) { cats[cat.n] = repPc_(a.cr[cat.n]); items[cat.n] = a.ir[cat.n].map(function (x) { return { c: x.c, t: x.t, n: x.n, s: repPc_(x.v) }; }); });
    return { n: a.n, cats: cats, items: items, o: repRound1_(o === null ? null : o * 100), dom: a.dom };
  }
  function mix(h, a) {
    if (!h.n) return a; if (!a.n) return h;
    var cr = {}, ir = {};
    RC.forEach(function (cat) {
      cr[cat.n] = repMean_([h.cr[cat.n], a.cr[cat.n]]);
      ir[cat.n] = h.ir[cat.n].map(function (x, j) { var y = a.ir[cat.n][j]; return { c: x.c, t: x.t, n: x.n + y.n, v: repMean_([x.v, y.v]) }; });
    });
    return { n: h.n + a.n, cr: cr, ir: ir, dom: null };
  }
  var out = {}, A = agg(sel), hA = null, aA = null;
  if (key === 'usagers') {
    hA = agg(sel.filter(function (r) { return strip_(r.hosp) === 'oui'; })); aA = agg(sel.filter(function (r) { return strip_(r.hosp) === 'non'; }));
    out.hospitalise = pub(hA); out.ambulatoire = pub(aA);
  }
  var base = (key === 'usagers' && hA.n && aA.n) ? mix(hA, aA) : A;
  out.n = sel.length; out.all = pub(base); out.all.n = sel.length; out.all.dom = A.dom;
  function demoOf(list) {
    return { n: list.length, ageMoy: repRound1_(repMean_(list.map(function (r) { return Number(r.age) > 0 ? Number(r.age) : null; }))), age: repCount_(list.map(function (r) { return repAgeBucket_(r.age); })), sexe: repCount_(list.map(function (r) { return r.sex; })),
      profession: repCount_(list.map(function (r) { return r.pro; })), instruction: repCount_(list.map(function (r) { return r.ins; })), provenance: repCount_(list.map(function (r) { return r.com; })), sujet: repCount_(list.map(function (r) { return r.suj; })), hospitalisation: repCount_(list.map(function (r) { return r.hosp; })) };
  }
  out.demo = demoOf(sel);
  if (key === 'usagers') {
    out.demoHosp = demoOf(sel.filter(function (r) { return strip_(r.hosp) === 'oui'; })); out.demoAmb = demoOf(sel.filter(function (r) { return strip_(r.hosp) === 'non'; }));
    out.autres = {}; ['AA1', 'AA2', 'AA3', 'AA4', 'I1', 'I2'].forEach(function (n) { out.autres[n] = repCount_(sel.map(function (r) { return r.oth[n]; })); });
  }
  var RL = key === 'communaute' ? [['Qualité des prestations', 'Qualité des prestations'], ['Proximité', 'Proximité'], ['Coût / Tarifs pratiqués', 'Tarifs pratiqués'], ['Cas référé', 'Référence'], ["J'ai déjà choisi un autre centre", 'déjà choisi un autre centre']] : [['Réputation', 'Réputation'], ['Proximité', 'Proximité'], ['Coût / Tarifs pratiqués', 'Coût / Tarifs pratiqués'], ['Recommandation/Relation', 'Recommandation'], ['Cas référé', 'Cas référé']], rs = {};
  RL.forEach(function (l) { rs[l[0]] = sel.filter(function (r) { return strip_(r.oth.raison).indexOf(strip_(l[1])) >= 0; }).length; });
  out.raisons = rs;
  if (key === 'usagers') {
    var SV = ['Maternité', 'Pédiatrie', 'Urgences et Tri/Urgences', 'Médecine', 'Chirurgie', 'Nutrition', 'Ophtalmologie', 'Réanimation', 'Néonatologie'];
    function svc(list, col) { var o = {}; list.forEach(function (r) { var t = String(r.oth[col] || '').trim(); if (t) o[t] = (o[t] || 0) + 1; }); return o; }
    out.pratSvc = { AA1: svc(sel.filter(function (r) { return strip_(r.oth.AA1) === 'oui'; }), 'D1_Precise'), AA2: svc(sel.filter(function (r) { return strip_(r.oth.AA2) === 'oui'; }), 'D2_Precise'), AA3: svc(sel.filter(function (r) { return strip_(r.oth.AA3) === 'oui'; }), 'D3_Precise'), AA4: svc(sel.filter(function (r) { return strip_(r.oth.AA4) === 'non'; }), 'D4_Precise') };
    var tn = {}; sel.forEach(function (r) { var sv = String(r.oth.D2_Precise_001 || '').trim(), tt = String(r.oth.couleur_tenue || '').trim(); if (!sv || !tt) return; tt.split(/\s*,\s*/).forEach(function (t) { if (!t) return; tn[sv] = tn[sv] || {}; tn[sv][t] = (tn[sv][t] || 0) + 1; }); });
    out.tenues = tn;
    // patients comptés une seule fois, même victimes de plusieurs pratiques
    var vict = function (r) { return ['AA1', 'AA2', 'AA3'].some(function (n) { return strip_(r.oth[n]) === 'oui'; }) || strip_(r.oth.AA4) === 'non'; };
    out.pratNb = { victimes: sel.filter(vict).length, nsp: sel.filter(function (r) { return ['AA1', 'AA2', 'AA3'].some(function (n) { return strip_(r.oth[n]) === 'ne sait pas'; }); }).length };
  }
  var tx = {}; sel.forEach(function (r) { r.tx.forEach(function (x) { (tx[x[0]] = tx[x[0]] || []).push(x[1].slice(0, 200)); }); });
  Object.keys(tx).forEach(function (k) { tx[k] = tx[k].slice(0, 400); });
  out.texts = tx;
  return out;
}
/* ---------- Analyse par service (usagers de l'hôpital, v99) ----------
 * Question A1a « Quel service de l'hôpital consultez-vous ». Le formulaire enregistre le code de la liste (URGENCES, MATERNITE…) ;
 * on accepte aussi le libellé. Un service reçoit sa propre synthèse (mêmes domaines, mêmes questions, hospitalisés / ambulatoires)
 * seulement s'il a au moins `minN` usagers enquêtés : en dessous, ses réponses restent dans l'analyse globale et le service est listé à part. */
var SVC_A1A_ = { 'URGENCES': 'Urgences et Tri/Urgences', 'MEDECINE': 'Médecine', 'PEDIATRIE': 'Pédiatrie', 'CHIRURGIE': 'Chirurgie', 'MATERNITE': 'Maternité', 'OPHTALMOLOGIE': 'Ophtalmologie', 'NUTRITION': 'Nutrition', 'EANIMATIONR': 'Réanimation', 'REANIMATION': 'Réanimation', 'ORL': 'ORL', 'STOMATOLOGIE': 'Stomatologie', 'REEDUCATION': 'Rééducation fonctionnelle', 'UNITE_DE_TUBERCULOSE': 'Unité de Tuberculose', 'UNITE_DE_DENT': 'Unité de dent', 'NEONATOLOGIE': 'Néonatologie', 'ALAFIA': 'Alafia', 'DIALYSE': 'Dialyse', 'ENDOCRINOLOGIE': 'Endocrinologie' };
function svcLabel_(raw) {
  var t = String(raw == null ? '' : raw).trim(); if (!t) return '';
  var k = t.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_|_$/g, '');
  if (SVC_A1A_[k]) return SVC_A1A_[k];
  var byLabel = Object.keys(SVC_A1A_).filter(function (c) { return SVC_A1A_[c].normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_|_$/g, '') === k; })[0];
  return byLabel ? SVC_A1A_[byLabel] : t;
}
function repParService_(rows, f, minN) {
  var sel = rows.filter(function (r) { return repKeep_(f, r.day, r.act, false); }), by = {}, noSvc = 0;
  sel.forEach(function (r) { var s = svcLabel_(r.oth.A1a); if (!s) { noSvc++; return; } (by[s] = by[s] || []).push(r); });
  var services = [], exclus = [];
  Object.keys(by).sort(function (a, b) { return by[b].length - by[a].length || (a < b ? -1 : a > b ? 1 : 0); }).forEach(function (s) {
    if (by[s].length < minN) { exclus.push({ nom: s, n: by[s].length }); return; }
    var t = repSummarizeHosp_('usagers', by[s], f);
    t.cats = HOSP_RCFG.usagers.cats.map(function (c) { return c.n; });
    ['autres', 'pratSvc', 'tenues', 'pratNb', 'raisons', 'demoHosp', 'demoAmb'].forEach(function (k) { delete t[k]; });
    services.push({ nom: s, n: by[s].length, t: t });
  });
  return { min: minN, total: sel.length, sansService: noSvc, services: services, exclus: exclus };
}
function repHospital_(p) {
  var f = repFilter_(p.periods, p.acts), res = { level: 'hopital', hopital: p.structure || '', cibles: {}, byPeriod: [], compare: null }, all = {};
  HOSP_KEYS.forEach(function (k) { all[k] = repLoadHosp_(k, p.structure || ''); res.cibles[k] = repSummarizeHosp_(k, all[k].rows, f); res.cibles[k].cats = HOSP_RCFG[k].cats.map(function (c) { return c.n; }); });
  if (p.parService) res.cibles.usagers.parService = repParService_(all.usagers.rows, f, Math.max(1, Number(p.minService) || 10));
  var kk = HOSP_KEYS;
  function combined(s) { return repRound1_(repMean_(kk.map(function (k) { return s[k] && s[k].all ? s[k].all.o : null; }))); }
  res.combined = combined(res.cibles);
  if (f.ranges.length > 1) f.ranges.forEach(function (r) {
    var fr = { ranges: [r], acts: f.acts, actWin: f.actWin }, s = {}; kk.forEach(function (k) { var x = repSummarizeHosp_(k, all[k].rows, fr); s[k] = { n: x.n, o: x.all.o, cats: x.all.cats, hospitalise: x.hospitalise ? x.hospitalise.o : null, ambulatoire: x.ambulatoire ? x.ambulatoire.o : null }; });
    res.byPeriod.push({ id: r.id, label: r.label, start: r.start, end: r.end, cibles: s, combined: repRound1_(repMean_(kk.map(function (k) { return s[k].o; }))) });
  });
  if (p.compare && p.compare.length) {
    var f2 = repFilter_(p.compare, []), s2 = {}; kk.forEach(function (k) { var x = repSummarizeHosp_(k, all[k].rows, f2); s2[k] = { n: x.n, o: x.all.o, cats: x.all.cats, hospitalise: x.hospitalise ? x.hospitalise.o : null, ambulatoire: x.ambulatoire ? x.ambulatoire.o : null }; });
    res.compare = { labels: f2.ranges.map(function (r) { return r.label; }), cibles: s2, combined: repRound1_(repMean_(kk.map(function (k) { return s2[k].o; }))) };
  }
  res.periodLabels = f.ranges.map(function (r) { return r.label; });
  res.start = f.ranges.length ? f.ranges.map(function (r) { return r.start; }).sort()[0] : ''; res.end = f.ranges.length ? f.ranges.map(function (r) { return r.end; }).sort().pop() : '';
  return res;
}
function repData_(token, p) {
  var c = requireRight_(token, 'rapports'); if (!c.ok) return c;
  p = p || {};
  try {
    var out = p.level === 'hopital' ? repHospital_(p) : repZone_(p);
    out.ok = true; out.generatedAt = new Date().toISOString(); return out;
  } catch (e) { return { ok: false, error: 'Calcul du rapport impossible : ' + e.message }; }
}
function repSheet_() { return getOrCreateSheet_(RAP_SHEET, RAP_HEADERS); }
function repRowView_(v) { var o = {}; try { o = JSON.parse(String(v[7] || '{}')); } catch (e) {} return { id: String(v[0]), titre: String(v[1]), niveau: String(v[2]), structure: String(v[3]), periodes: csvList_(v[4]), activites: csvList_(v[5]), comparaison: csvList_(v[6]), params: o, statut: String(v[8] || 'brouillon'), modifie: String(v[9] || ''), logo: String(v[10] || ''), carte: String(v[11] || ''), photo: String(v[12] || '') }; }
function repList_(token) {
  var c = requireRight_(token, 'rapports'); if (!c.ok) return c;
  var sh = repSheet_(), v = sh.getDataRange().getValues(), out = [];
  var fg = repFigLoad_();
  for (var i = 1; i < v.length; i++) if (v[i][0]) { var rv = repRowView_(v[i]); rv.figures = fg[rv.id] || []; out.push(rv); }
  out.sort(function (a, b) { return a.modifie < b.modifie ? 1 : -1; });
  return { ok: true, rapports: out };
}
function repSave_(token, r) {
  var c = requireRight_(token, 'rapports'); if (!c.ok) return c;
  r = r || {};
  var titre = String(r.titre || '').trim().slice(0, 200); if (!titre) return { ok: false, error: 'Le titre du rapport est obligatoire.' };
  var params = JSON.stringify(r.params || {}); if (params.length > 45000) return { ok: false, error: 'Paramètres trop volumineux (45 000 caractères maximum).' };
  var logo = String(r.logo || ''); if (logo && (!/^data:image\/(png|jpe?g|gif);base64,/i.test(logo) || logo.length > 45000)) return { ok: false, error: 'Logo trop volumineux ou format non pris en charge (PNG ou JPEG, 45 000 caractères maximum après réduction).' };
  var carte = String(r.carte || ''), photo = String(r.photo || '');
  if ((carte && (!/^data:image\/(png|jpe?g|gif);base64,/i.test(carte) || carte.length > 45000)) || (photo && (!/^data:image\/(png|jpe?g|gif);base64,/i.test(photo) || photo.length > 45000))) return { ok: false, error: 'Carte ou photo trop volumineuse (45 000 caractères maximum après réduction).' };
  var figs = (r.figures || []).slice(0, 4), badFig = figs.some(function (f) { return !f || !/^data:image\/(png|jpe?g|gif);base64,/i.test(String(f.src || '')) || String(f.src).length > 45000; });
  if (badFig) return { ok: false, error: 'Une figure est trop volumineuse ou n’est pas une image PNG/JPEG (45 000 caractères maximum après réduction).' };
  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
  var row = [r.id || newId_('R'), titre, r.niveau === 'hopital' ? 'hopital' : 'zone', String(r.structure || '').slice(0, 120), (r.periodes || []).join(','), (r.activites || []).join(','), (r.comparaison || []).join(','), params, r.statut === 'final' ? 'final' : 'brouillon', now, logo, carte, photo];
  var sh = repSheet_(), v = sh.getDataRange().getValues(), at = -1;
  for (var i = 1; i < v.length; i++) if (r.id && String(v[i][0]) === String(r.id)) at = i + 1;
  if (at > 0) sh.getRange(at, 1, 1, RAP_HEADERS.length).setValues([row]); else sh.appendRow(row);
  repFigSave_(row[0], figs);
  return { ok: true, id: row[0], modifie: now };
}
function repDelete_(token, id) {
  var c = requireRight_(token, 'rapports'); if (!c.ok) return c;
  var sh = repSheet_(), v = sh.getDataRange().getValues();
  for (var i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(id)) sh.deleteRow(i + 1);
  repFigSave_(id, []);
  return { ok: true };
}

/** À exécuter dans Apps Script (Affichage > Journaux) : vérifie chaque compte gestionnaire de la feuille « Comptes » et signale ce qui l'empêche de se connecter ou de voir ses données. */
function diagnostiquerComptes() {
  var v = accountsSheet_().getDataRange().getValues(), pc = pwdColIndex_(), niveaux = ['admin', 'national', 'superviseur', 'superviseur_act', 'comptable', 'departement', 'zone', 'commune', 'hopital'], n = 0;
  for (var i = 1; i < v.length; i++) {
    var r = v[i]; if (!String(r[0]).trim()) continue; n++;
    var lvl = normLevel_(r[2]), pb = [];
    if (niveaux.indexOf(lvl) < 0) pb.push('niveau « ' + r[2] + ' » inconnu (attendu : ' + niveaux.join(', ') + ')');
    if (String(r[8]).trim().toUpperCase() === 'NON') pb.push('compte désactivé (colonne Actif = NON)');
    var plain = pc >= 0 && r[pc] != null ? String(r[pc]).trim() : '';
    if (!plain && !String(r[1]).trim()) pb.push('aucun mot de passe (colonne MotDePasseInitial vide et pas d\'empreinte)');
    if (lvl === 'departement' && !strip_(r[3])) pb.push('colonne Département vide');
    if (lvl === 'zone') { if (!strip_(r[4])) pb.push('colonne Zone Sanitaire vide'); else if (!zsIdOfZone_(r[4]) && !Object.keys(referentiel_()).some(function (c) { return zoneKey_(referentiel_()[c].zone) === zoneKey_(r[4]); })) pb.push('zone « ' + r[4] + ' » ne correspond à aucune commune connue'); }
    if (lvl === 'commune' && !strip_(r[5])) pb.push('colonne Commune vide');
    if (lvl === 'hopital' && !strip_(r[5])) pb.push('colonne Commune vide (y écrire le nom de l\'hôpital)');
    Logger.log((pb.length ? '⚠️ ' : '✅ ') + r[0] + ' [' + lvl + '] ' + (pb.length ? pb.join(' ; ') : 'OK'));
  }
  Logger.log(n + ' compte(s) vérifié(s).');
}

/* ---------- Export Excel des enregistrements, par activité et par cible (v84) ----------
 * Réservé au compte administrateur. Le fichier Excel est fabriqué dans le navigateur (AdminExport.html) ;
 * le serveur renvoie seulement les lignes de la feuille de réponses qui appartiennent à l'activité :
 * - Usagers, COGECS, Communauté : lignes dont la colonne IdActivité est celle de l'activité (posée par le serveur au scan du QR) ;
 * - Personnel (formulaire libre, sans code) : même règle que le suivi, c'est-à-dire les réponses reçues pendant la période
 *   de l'activité et, pour un hôpital, celles de la formation sanitaire correspondant à la cible de l'activité. */
var EXP_LBL_ = { usagers: 'Usagers', cogecs: 'COGECS', communaute: 'Communauté', personnel: 'Personnel' };
var EXP_MAX_CELL_ = 32000;   // une cellule Excel accepte au plus 32 767 caractères
function expSheetName_(act, key) {
  var h = act.level === 'hopital';
  if (key === 'usagers') return h ? SHEET_USAGERS_H : SHEET_USAGERS;
  if (key === 'cogecs') return h ? '' : SHEET_COGECS;
  if (key === 'communaute') return h ? SHEET_COMMUNAUTE_H : '';
  if (key === 'personnel') return h ? SHEET_PERSONNELS_H : SHEET_PERSONNELS;
  return '';
}
function expCibles_(act) { return actForms_(act).concat(['personnel']); }
/** Numéros de lignes (0 = première ligne de données) de la feuille qui appartiennent à l'activité pour cette cible. */
function expRowIdx_(act, key, sh, hm) {
  var out = [];
  if (!sh || sh.getLastRow() < 2) return out;
  if (key !== 'personnel') {
    if (!hm[ACT_ID_COL]) return out;
    readColumn_(sh, hm, ACT_ID_COL).forEach(function (v, i) { if (String(v) === act.id) out.push(i); });
    return out;
  }
  var scol = act.level === 'hopital' ? 'fs' : 'Structure', st = readColumn_(sh, hm, scol), days = rowDays_(sh, hm), n = Math.max(st.length, days.length);
  var ck = act.level === 'hopital' ? strip_(act.cible) : '', hasCk = ck && st.some(function (v) { var k = strip_(v); return k && (k.indexOf(ck) > -1 || ck.indexOf(k) > -1); });
  var from = act.debut || '', to = act.fin || '9999-12-31';
  for (var i = 0; i < n; i++) {
    var k = strip_(st[i]), d = days[i] || ''; if (!k && !d) continue;
    if (from && (!d || d < from)) continue; if (d > to) continue;
    if (hasCk && !(k.indexOf(ck) > -1 || ck.indexOf(k) > -1)) continue;
    out.push(i);
  }
  return out;
}
/** Liste des activités avec, pour chaque cible, le nombre d'enregistrements disponibles. */
function handleExportInfo(token) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  var ss = SpreadsheetApp.getActiveSpreadsheet(), cache = {};
  function src_(name) {
    if (cache[name] !== undefined) return cache[name];
    var sh = name ? ss.getSheetByName(name) : null;
    return (cache[name] = sh ? { sh: sh, hm: buildHeaderMap_(sh).map } : null);
  }
  var list = activitiesRows_().map(function (a) {
    var s = actSummary_(a);
    s.cibles = expCibles_(a).map(function (k) {
      var x = src_(expSheetName_(a, k));
      return { key: k, label: EXP_LBL_[k] || k, n: x ? expRowIdx_(a, k, x.sh, x.hm).length : 0 };
    });
    return s;
  });
  list.sort(function (x, y) { return (x.debut || '') < (y.debut || '') ? 1 : (x.debut || '') > (y.debut || '') ? -1 : 0; });
  return { ok: true, activities: list, generatedAt: new Date().toISOString() };
}
/** Enregistrements d'une cible pour une activité : en-têtes de la feuille + lignes filtrées. */
function handleExportData(token, actId, cible) {
  var c = requireAdminSession_(token); if (!c.ok) return c;
  var act = actById_(actId); if (!act) return { ok: false, error: 'Activité introuvable.' };
  cible = String(cible || '');
  if (expCibles_(act).indexOf(cible) < 0) return { ok: false, error: "Cette cible ne fait pas partie de l'activité." };
  var name = expSheetName_(act, cible), sh = name ? SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name) : null;
  var base = { ok: true, activity: actSummary_(act), cible: cible, label: EXP_LBL_[cible] || cible, sheet: name, headers: [], rows: [], generatedAt: new Date().toISOString() };
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 1) return base;
  var hmx = buildHeaderMap_(sh), idx = expRowIdx_(act, cible, sh, hmx.map);
  var head = sh.getRange(1, 1, 1, hmx.lastCol).getValues()[0], cols = [];
  head.forEach(function (h, j) { h = String(h == null ? '' : h).trim(); if (h) cols.push(j); });
  base.headers = cols.map(function (j) { return String(head[j]).trim(); });
  if (!idx.length) return base;
  var tz = Session.getScriptTimeZone(), vals = sh.getRange(2, 1, sh.getLastRow() - 1, hmx.lastCol).getValues();
  base.rows = idx.map(function (i) {
    var r = vals[i];
    return cols.map(function (j) {
      var v = r[j];
      if (v === null || v === undefined) return '';
      if (Object.prototype.toString.call(v) === '[object Date]') {
        if (isNaN(v.getTime())) return '';
        return Utilities.formatDate(v, tz, (v.getHours() || v.getMinutes() || v.getSeconds()) ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
      }
      if (typeof v === 'string' && v.length > EXP_MAX_CELL_) return v.slice(0, EXP_MAX_CELL_) + '…';
      return v;
    });
  });
  return base;
}
