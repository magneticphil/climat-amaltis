/**
 * Climat — Amaltis · serveur (Google Apps Script)
 * Application personnelle de Phil : cibles du jour, consignes réellement entrées
 * dans l'automate, rappels de changement, relevés manuels, comparaison
 * cible / réglé / mesuré et registre GACP exportable.
 *
 * Lecture seule : registres de culture, Plan_VPD (dernière version), calendrier.
 * Écriture : la feuille « Climat — Amaltis » (créée par setup) et, sur demande,
 * le statut « fait » d'une tâche Climat du calendrier (+ son journal).
 */

// ───────────────────────────── Configuration ─────────────────────────────
var CFG = {
  TZ: 'America/Toronto',
  CAL_ID: '1Ur9Kd_wEPs-ERF8cXhqZFm292eFSiot5wp7wrU7zQGk',          // Calendrier de culture
  CLIMAT_FOLDER: '1fmk8svBfc1J_DjwGVBXxbn6gsqxJa9J6',               // 💧 Climat Inkbird — Capteurs & rapports
  RAPPORTS_FOLDER: '1VDR6A3ndEP8M353nmagXyV8qveWiZfbC',             // Rapports climat
  EXPORT_SUBFOLDER: 'Registres des réglages climat',
  SALLES: ['Salle 2', 'Salle 3', 'Salle 4', 'Salle 5', 'Salle 6', 'Salle 7'],
  SALLE_MERES: 'Salle 2',
  // Repli si l'onglet « Registres » du calendrier est illisible
  REGISTRES: {
    'Salle 2': '1_KovE1URLcMQJ7xtHcZFzO9uFSJxFHsCZVi_ngiE-mw',
    'Salle 3': '1gJSXFbsYUUlaxYru9Y-NZ6SdiFvl8vQxOpkBYAvaMZs',
    'Salle 4': '10gpz6q22djraQ1c6gHh2KZ4OGBhjrvU66-tsvvviXaA',
    'Salle 5': '1E9hZBPTxr33lgVSiWQdVXEI_5CcIpn9wGvgAz2z9x5k',
    'Salle 6': '1eF-ob8GoWeETfXG-ABhzNrqAhyEy1lzIlx9zxhXLbYA',
    'Salle 7': '1sxptVloSWaW33zs6mTyKHfT806EW8DiDrcaZgVncCeg'
  },
  // Tolérances (identiques à la tâche « Analyse climat Inkbird »)
  TOL: { T: 1, HR: 5, DIF: 1.5, MARGE: 3 },
  // Tolérances de saisie : écart entre la consigne réglée et la consigne attendue
  TOL_REGLAGE: { T: 0.3, HR: 1.5, CO2: 60, RAMPE: 0.25 },
  CACHE_S: 7200
};

var SEMAINES = ['Veg 1', 'Veg 2', 'Flo 1', 'Flo 2', 'Flo 3', 'Flo 4', 'Flo 5', 'Flo 6', 'Flo 7', 'Flo 8', 'Flo 9', 'Flo 10'];

var TABS = {
  'Réglages': ['ID', 'Horodatage', 'Date effective', 'Heure', 'Salle', 'Round', 'Phase', 'Semaine',
    'T jour réglée (°C)', 'HR jour réglée (%)', 'T nuit réglée (°C)', 'HR nuit réglée (%)', 'CO₂ réglé (ppm)', 'Rampe réglée (h)',
    'Cible T jour', 'Cible HR jour', 'Cible T nuit', 'Cible HR nuit', 'Cible CO₂', 'Cible rampe',
    'Attendu thermostat T jour', 'Attendu thermostat T nuit', 'Source de la cible',
    'Conformité du réglage', 'Écarts', 'Note', 'Saisi par', 'Statut', 'Motif annulation', 'Annulé le', 'Tâche calendrier'],
  'Relevés IR': ['ID', 'Horodatage', 'Date', 'Heure', 'Salle', 'Round', 'Semaine', 'Minutes après OFF',
    'T air (°C)', 'HR (%)', 'IR 1 (°C)', 'IR 2 (°C)', 'IR 3 (°C)', 'T feuille moy. (°C)', 'Delta air − feuille (°C)',
    'Pt rosée (°C)', 'Marge feuille − pt rosée (°C)', 'Verdict', 'Note', 'Saisi par', 'Statut', 'Motif annulation', 'Annulé le'],
  'Transition OFF': ['ID', 'Horodatage', 'Date', 'Salle', 'Round', 'Semaine',
    'T pré-OFF', 'HR pré-OFF', 'T +30', 'HR +30', 'T +90', 'HR +90', 'HR max 0–90', 'Minutes > plafond', 'Surface min (°C)',
    'DP pré-OFF', 'DP +30', 'DP +90', 'Chute DP +30', 'Chute DP +90', 'Plafond HR', 'Chute DP cible',
    'Départ DP', 'DP à 90 min', 'Exposition HR', 'Condensation', 'Note', 'Saisi par', 'Statut', 'Motif annulation', 'Annulé le'],
  'Observations': ['ID', 'Horodatage', 'Date', 'Salle', 'Round', 'Semaine', 'Catégorie', 'Observation',
    'Saisi par', 'Statut', 'Motif annulation', 'Annulé le'],
  'Rappels': ['ID', 'Horodatage', 'Salle', 'Round', 'Semaine', 'Date du changement', 'Action', 'Note'],
  'Plan': ['Clé', 'Valeur', 'Mis à jour'],
  'Journal': ['Horodatage', 'Action', 'Objet', 'ID', 'Détails']
};

// ───────────────────────────── Installation ─────────────────────────────
/** À exécuter une fois depuis l'éditeur : crée la feuille et le code d'accès. */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  var ss;
  if (id) { ss = SpreadsheetApp.openById(id); }
  else {
    ss = SpreadsheetApp.create('Climat — Amaltis (registre des réglages)');
    try { DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(CFG.CLIMAT_FOLDER)); } catch (e) {}
    props.setProperty('SHEET_ID', ss.getId());
  }
  ss.setSpreadsheetTimeZone(CFG.TZ);
  ensureTabs_(ss);
  if (!props.getProperty('CODE')) {
    var code = String(Math.floor(100000 + Math.random() * 900000));
    props.setProperty('CODE', code);
  }
  Logger.log('Feuille : ' + ss.getUrl());
  Logger.log('Code d\'accès : ' + props.getProperty('CODE'));
  majPlan_(true);
}

/** Pour changer le code : modifier la valeur ci-dessous, exécuter, puis remettre ''. */
function changerCode() {
  var nouveau = '';
  if (!nouveau) throw new Error('Inscrivez le nouveau code dans la fonction changerCode().');
  PropertiesService.getScriptProperties().setProperty('CODE', nouveau);
}

function ensureTabs_(ss) {
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    var h = TABS[name];
    var cur = sh.getRange(1, 1, 1, h.length).getValues()[0];
    if (cur.join('|') !== h.join('|')) {
      sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#e6ebf0');
      sh.setFrozenRows(1);
    }
  });
  var s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Feuille 1') || ss.getSheetByName('Feuille1');
  if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
}

function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Installation incomplète : exécutez setup() dans l\'éditeur Apps Script.');
  return SpreadsheetApp.openById(id);
}

// ───────────────────────────── API ─────────────────────────────
function doGet() {
  return json_({ ok: true, app: 'Climat — Amaltis', info: 'API active. Utilisez l\'application.' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, erreur: 'Requête illisible.' }); }
  try {
    var props = PropertiesService.getScriptProperties();
    if (!verifierCode_(req.code, props)) return json_({ ok: false, auth: false, erreur: 'Code invalide.' });
    var a = req.action, p = req.p || {};
    var actions = {
      ping: function () { return { ok: true }; },
      accueil: function () { return enCache_('acc:' + aujourdhui_(), 90, !!p.force, function () { return accueil_(p.force); }); },
      salle: function () { return enCache_('sal:' + p.salle + ':' + (p.round || '') + ':' + aujourdhui_(), 600, !!p.force, function () { return salle_(p.salle, p.round, p.force); }); },
      reglage: function () { return enregistrerReglage_(p); },
      ir: function () { return enregistrerIR_(p); },
      transition: function () { return enregistrerTransition_(p); },
      observation: function () { return enregistrerObservation_(p); },
      annuler: function () { return annuler_(p); },
      rappel: function () { return actionRappel_(p); },
      exporter: function () { return exporter_(p); },
      plan: function () { return { plan: majPlan_(!!p.force) }; },
      sommaireIR: function () { return sommaireIR_(); },
      cible: function () { return modifierCible_(p); },
      descenteApercu: function () { return descente_(p, false); },
      descente: function () { return descente_(p, true); },
      historique: function () { return historique_(p.salle); },
      reporterPlan: function () {
        if (p.ancien) { var o = reporterPlan_(p.ancien, majPlan_(false), !!p.simuler); if (!p.simuler) syncCalendrier_(null, true); return { reports: o }; }
        var o2 = reporterPlanEnAttente_(); if (o2.length) syncCalendrier_(null, true); return { reports: o2 };
      },
      sync: function () { try { if (!p.simuler && !CacheService.getScriptCache().get('syncCal')) reporterPlanEnAttente_(); } catch (e) {} return { calendrier: syncCalendrier_(p.salle ? [p.salle] : null, !!p.force, !!p.simuler) }; }
    };
    if (!actions[a]) return json_({ ok: false, erreur: 'Action inconnue : ' + a });
    var ecrit = ['reglage', 'ir', 'transition', 'observation', 'annuler', 'rappel', 'cible', 'descente', 'reporterPlan'].indexOf(a) >= 0;
    var out = actions[a]();
    if (ecrit) invaliderVues_(p.salle);
    out.ok = true;
    return json_(out);
  } catch (err) {
    journal_('erreur', req && req.action, '', String(err && err.stack || err).slice(0, 500));
    return json_({ ok: false, erreur: String(err && err.message || err) });
  }
}

/** Réponse mise en cache (accueil, écran d'une salle) : l'app s'ouvre en ~1 s ; effacée à chaque écriture. */
function enCache_(k, sec, force, f) {
  var c = CacheService.getScriptCache();
  if (!force) { var h = c.get(k); if (h) return JSON.parse(h); }
  var out = f();
  try { var j = JSON.stringify(out); if (j.length < 95000) c.put(k, j, sec); } catch (e) {}
  return out;
}
function invaliderVues_(salle) {
  var d = aujourdhui_(), ks = ['acc:' + d];
  CFG.SALLES.forEach(function (s) { ks.push('sal:' + s + '::' + d); });
  CacheService.getScriptCache().removeAll(ks);
}

function verifierCode_(code, props) {
  var cache = CacheService.getScriptCache();
  var echecs = Number(cache.get('echecs_v2') || 0);
  if (echecs >= 10) return false; // 10 essais ratés → pause de 10 minutes
  var ok = code && String(code).trim() === String(props.getProperty('CODE'));
  if (!ok) cache.put('echecs_v2', String(echecs + 1), 600);
  else if (echecs) cache.remove('echecs_v2');
  return !!ok;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ───────────────────────────── Dates ─────────────────────────────
function aujourdhui_() { return Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd'); }
function maintenant_() { return Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm'); }
function heure_() { return Utilities.formatDate(new Date(), CFG.TZ, 'HH:mm'); }
function dIso_(iso) { var p = iso.split('-'); return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2], 12)); }
function isoD_(d) { return d.toISOString().slice(0, 10); }
function plusJours_(iso, n) { var d = dIso_(iso); d.setUTCDate(d.getUTCDate() + n); return isoD_(d); }
function ecartJours_(a, b) { return Math.round((dIso_(b) - dIso_(a)) / 86400000); }
function jourSemaine_(iso) { return dIso_(iso).getUTCDay(); } // 0 = dimanche

/** Date d'une cellule de registre (objet Date ou « JJ/MM/AAAA ») → AAAA-MM-JJ. */
function dateCellule_(v, tz) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, tz || CFG.TZ, 'yyyy-MM-dd');
  var s = String(v || '').trim();
  var m = s.match(/^(\d{1,2})[\/\.-](\d{1,2})[\/\.-](\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  return null;
}

/** Jour ouvrable conseillé : samedi → vendredi, dimanche → lundi (règle du calendrier). */
/** Règle commune (calendrier v70) : samedi, dimanche ou férié → jour ouvrable PRÉCÉDENT (on avance, on ne recule jamais). */
function dateConseillee_(iso) {
  var fer = feries_(), d = iso;
  for (var n = 0; n < 10 && (fer.indexOf(d) >= 0 || jourSemaine_(d) === 0 || jourSemaine_(d) === 6); n++) d = plusJours_(d, -1);
  return d;
}
/** Jours de FLO comptés jusqu'à la récolte du calendrier (dernier jour FLO du registre ramené au jour ouvrable précédent). */
function floC_(r) { return r.floC || r.flo; }
function fixerRecolte_(r) {
  r.recolteRegistre = plusJours_(r.start, r.veg + r.flo - 1);
  r.recolte = dateConseillee_(r.recolteRegistre);
  r.floC = r.flo - ecartJours_(r.recolte, r.recolteRegistre);
  r.fin = r.recolte;
  return r;
}
var FERIES_ = null;
function feries_() {
  if (FERIES_) return FERIES_;
  try { FERIES_ = paramsCalendrier_().feries || []; } catch (e) { FERIES_ = []; }
  return FERIES_;
}

function num_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var s = String(v).replace(/\s/g, '').replace(',', '.');
  var n = parseFloat(s);
  return isFinite(n) ? n : null;
}
function arr1_(n) { return n === null || n === undefined ? null : Math.round(n * 10) / 10; }
function arr2_(n) { return n === null || n === undefined ? null : Math.round(n * 100) / 100; }

// ───────────────────────────── Psychrométrie ─────────────────────────────
function svp_(t) { return 0.6108 * Math.exp(17.27 * t / (t + 237.3)); }
function ptRosee_(t, hr) {
  if (t === null || hr === null || hr <= 0) return null;
  var a = Math.log(hr / 100) + 17.27 * t / (t + 237.3);
  return 237.3 * a / (17.27 - a);
}
function vpdFeuille_(tAir, hr, tFeuille) {
  if (tAir === null || hr === null) return null;
  return svp_(tFeuille) - svp_(tAir) * hr / 100;
}

// ───────────────────────────── Arrimage des semaines ─────────────────────────────
/**
 * Semaine du plan pour un jour donné d'un round (identique à l'analyse Inkbird) :
 *  VEG : Veg 1, sauf les 7 derniers jours avant FLO (Veg 2).
 *  FLO : Flo 1–3 depuis FLO J1 ; Flo 7–10 à rebours depuis le dernier jour de FLO ;
 *        le milieu prend Flo 4, 5, 6 dans l'ordre ; une semaine partielle est
 *        rattachée à la semaine voisine (la dernière semaine du milieu).
 */
function semaineDuJour_(veg, flo, jour) {
  if (jour < 1) return null;
  if (jour <= veg) return { label: jour > veg - 7 ? 'Veg 2' : 'Veg 1', phase: 'VEG', jourPhase: jour };
  var f = jour - veg;
  if (f > flo) return null;
  var res = { phase: 'FLO', jourPhase: f };
  if (f <= 21) { res.label = 'Flo ' + Math.ceil(f / 7); return res; }
  if (f > flo - 28) { res.label = 'Flo ' + (10 - Math.floor((flo - f) / 7)); return res; }
  // Milieu comprimé : les jours entre Flo 3 et la descente sont répartis entre Flo 4, 5 et 6
  // (70 j → 7/7/7 ; 65 j → 5/5/6 ; 63 j → 4/5/5 ; 56 j → 2/2/3). Aucune semaine n'est sautée.
  var m = flo - 49, k = f - 22;
  var s4 = Math.floor(m / 3), s5 = Math.floor((m + 1) / 3);
  res.label = k < s4 ? 'Flo 4' : k < s4 + s5 ? 'Flo 5' : 'Flo 6';
  return res;
}

/** Début (réel et conseillé) de chaque semaine d'un round. */
function debutsSemaines_(round) {
  var out = [], prev = null, total = round.veg + floC_(round);
  for (var j = 1; j <= total; j++) {
    var s = semaineDuJour_(round.veg, floC_(round), j).label;
    if (s === prev) continue;
    var iso = plusJours_(round.start, j - 1);
    out.push({ semaine: s, date: iso, conseillee: dateConseillee_(iso), jour: j });
    prev = s;
  }
  return out;
}

/**
 * Semaine de CONSIGNE d'un jour : la consigne change le jour conseillé (samedi → vendredi,
 * dimanche → lundi). Le vendredi d'un changement du samedi, la cible affichée est donc déjà la nouvelle.
 */
function semaineConsigne_(round, iso) {
  var j = ecartJours_(round.start, iso) + 1;
  var s = semaineDuJour_(round.veg, floC_(round), j);
  if (!s) return null;
  var lab = null;
  debutsSemaines_(round).forEach(function (e) { if (e.conseillee <= iso) lab = e.semaine; });
  return { label: lab || s.label, phase: s.phase, jourPhase: s.jourPhase, reelle: s.label };
}

// ───────────────────────────── Paramètres du calendrier ─────────────────────────────
function paramsCalendrier_() {
  var c = CacheService.getScriptCache(), k = 'calp3';
  var hit = c.get(k); if (hit) return JSON.parse(hit);
  var out = { offJour: 0, offNuit: 0, registres: {} }; // décalage thermostat abandonné : la valeur au panneau = la cible
  try {
    var cal = SpreadsheetApp.openById(CFG.CAL_ID);
    var v = cal.getSheetByName('Paramètres').getDataRange().getValues();
    v.forEach(function (r) {
      var nom = String(r[0] || '');
    });
    out.feries = [];
    try { cal.getSheetByName('Fériés').getDataRange().getValues().slice(1).forEach(function (r) { var d = dateCellule_(r[0]); if (d) out.feries.push(d); }); } catch (e) {}
    var reg = cal.getSheetByName('Registres').getDataRange().getValues();
    reg.slice(1).forEach(function (r) { if (r[0] && r[1] && String(r[2]).toLowerCase() !== 'non') out.registres[String(r[0]).trim()] = String(r[1]).trim(); });
  } catch (e) { out.erreur = String(e.message || e); }
  CFG.SALLES.forEach(function (s) { if (!out.registres[s]) out.registres[s] = CFG.REGISTRES[s]; });
  c.put(k, JSON.stringify(out), 3600);
  return out;
}

// ───────────────────────────── Plan VPD (dernière version) ─────────────────────────────
function majPlan_(force) {
  var c = CacheService.getScriptCache();
  if (!force) { var hit = c.get('plan'); if (hit) return JSON.parse(hit); }
  var sh = ss_().getSheetByName('Plan');
  var stocke = null;
  var v = sh.getRange('B2').getValue();
  if (v) { try { stocke = JSON.parse(v); } catch (e) {} }

  // Recherche de la version la plus récente « Plan_VPD_vNN »
  // Candidats : « Plan_VPD_vNN.xlsx » ou Google Sheet du même nom ; on écarte les
  // fichiers de verrouillage d'Excel (« ~$Plan_VPD_v55.xlsx ») et les fichiers minuscules.
  var cands = [];
  var it = DriveApp.searchFiles("title contains 'Plan_VPD_v' and trashed = false");
  while (it.hasNext()) {
    var f = it.next();
    var m = f.getName().match(/^Plan_VPD_v(\d+)(\.xlsx)?$/i);
    if (!m) continue;
    var gs = f.getMimeType() === MimeType.GOOGLE_SHEETS;
    if (!gs && (!/\.xlsx$/i.test(f.getName()) || f.getSize() < 5000)) continue;
    cands.push({ n: +m[1], f: f, t: f.getLastUpdated().getTime() });
  }
  cands.sort(function (a, b) { return b.n - a.n || b.t - a.t; });
  if (!cands.length) { if (stocke) { c.put('plan', JSON.stringify(stocke), 7200); return stocke; } throw new Error('Aucun fichier Plan_VPD_vNN trouvé dans Drive.'); }
  var meilleur = cands[0];
  var modif = meilleur.f.getLastUpdated().toISOString();
  if (stocke && stocke.fileId === meilleur.f.getId() && stocke.modifie === modif && !force) {
    c.put('plan', JSON.stringify(stocke), 7200); return stocke;
  }
  var plan = null, erreurs = [];
  for (var ci = 0; ci < cands.length && !plan; ci++) {
    try { plan = lirePlanFichier_(cands[ci].f); meilleur = cands[ci]; modif = meilleur.f.getLastUpdated().toISOString(); }
    catch (e) { erreurs.push(cands[ci].f.getName() + ' : ' + e.message); }
    if (!plan && stocke && stocke.fileId === cands[ci].f.getId()) break;
  }
  if (!plan) {
    if (stocke) { stocke.avertissement = 'Lecture du plan impossible (' + erreurs.join(' ; ') + ') ; version en cache utilisée.'; return stocke; }
    throw new Error('Lecture du plan impossible : ' + erreurs.join(' ; '));
  }
  if (meilleur !== cands[0]) plan.avertissement = 'Version la plus récente illisible (' + erreurs.join(' ; ') + ') ; ' + meilleur.f.getName() + ' utilisée.';
  // Plan modifié : l'ancienne version est gardée « à reporter » dans les tableaux des registres GACP
  try {
    if (stocke && stocke.semaines && !sh.getRange('B3').getValue()) {
      var champsP = ['tj', 'hrj', 'tn', 'hrn', 'co2', 'rampe'], diffP = Object.keys(plan.semaines).some(function (w) {
        var o = stocke.semaines[w] || {}, n = plan.semaines[w] || {};
        return champsP.some(function (k) { return n[k] !== null && n[k] !== undefined && n[k] !== '' && o[k] !== n[k]; });
      });
      if (diffP) sh.getRange('A3:C3').setValues([['à reporter', JSON.stringify({ version: stocke.version, semaines: stocke.semaines }), maintenant_()]]);
    }
  } catch (e) {}
  // Colonne absente de la nouvelle version (ex. CO₂ jour retiré) : on garde les valeurs de la lecture précédente
  if (true) {
    stocke = stocke && stocke.semaines ? stocke : { semaines: {} };
    ['co2', 'rampe', 'tj', 'hrj', 'tn', 'hrn'].forEach(function (k) {
      var vide = Object.keys(plan.semaines).every(function (w) { var x = plan.semaines[w][k]; return x === null || x === undefined || x === ''; });
      if (!vide) return;
      var repris = false;
      var prendre = function (src) { Object.keys(plan.semaines).forEach(function (w) { var o = src.semaines[w]; if (o && o[k] !== null && o[k] !== undefined && o[k] !== '') { plan.semaines[w][k] = o[k]; repris = true; } }); };
      prendre(stocke);
      // Sinon : version précédente du fichier (autre Plan_VPD lisible)
      for (var q = 0; q < cands.length && !repris; q++) {
        if (cands[q] === meilleur) continue;
        try { prendre(lirePlanFichier_(cands[q].f)); } catch (e) {}
      }
      if (repris) plan.avertissement = (plan.avertissement ? plan.avertissement + ' ' : '') + 'Colonne « ' + k + ' » absente du plan : valeurs de la version précédente conservées.';
    });
  }
  plan.version = 'v' + meilleur.n;
  plan.nom = meilleur.f.getName();
  plan.fileId = meilleur.f.getId();
  plan.modifie = modif;
  plan.lu = maintenant_();
  sh.getRange('A2:C2').setValues([['plan', JSON.stringify(plan), plan.lu]]);
  c.put('plan', JSON.stringify(plan), 7200);
  journal_('plan', 'Plan VPD', plan.fileId, 'Lecture de ' + plan.nom);
  return plan;
}

function lirePlanFichier_(file) {
  var tmpId = null, book;
  if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
    book = SpreadsheetApp.openById(file.getId());
  } else {
    // Conversion xlsx → Google Sheets temporaire (API Drive v3), lecture, puis corbeille.
    var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + file.getId() + '/copy?fields=id', {
      method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ name: 'tmp_climat_' + file.getName(), mimeType: 'application/vnd.google-apps.spreadsheet' }),
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true
    });
    if (r.getResponseCode() !== 200) throw new Error('conversion refusée (' + r.getResponseCode() + ') ' + r.getContentText().slice(0, 160));
    tmpId = JSON.parse(r.getContentText()).id;
    book = SpreadsheetApp.openById(tmpId);
  }
  try {
    var plan = { semaines: {}, transition: {}, params: { deltaJour: 1.5, margeRosee: 3, baisseDp30: 0.3, toleranceDp90: 0.2 } };
    // Onglet « Plan VPD »
    var pv = book.getSheetByName('Plan VPD').getDataRange().getValues();
    var hr = -1;
    for (var i = 0; i < pv.length; i++) if (String(pv[i][0]).trim() === 'Semaine') { hr = i; break; }
    if (hr < 0) throw new Error('en-tête « Semaine » introuvable dans Plan VPD');
    var H = pv[hr].map(function (h) { return String(h).replace(/\s+/g, ' ').trim(); });
    var col = function (re) { for (var j = 0; j < H.length; j++) if (re.test(H[j])) return j; return -1; };
    var C = {
      phase: col(/^Phase$/), tj: col(/^T air jour/), hrj: col(/^HR jour/), tn: col(/^T air nuit/), hrn: col(/^HR nuit/),
      dif: col(/^DIF/), rampe: col(/^Rampe/), co2: col(/^CO₂ jour/), vmin: col(/^Cible min j/), vmax: col(/^Cible max j/), hrnmax: col(/^HR max n/)
    };
    for (var k = hr + 1; k < pv.length; k++) {
      var s = String(pv[k][0]).trim();
      if (SEMAINES.indexOf(s) < 0) continue;
      var g = function (j) { return j < 0 ? null : num_(pv[k][j]); };
      plan.semaines[s] = {
        phase: C.phase >= 0 ? String(pv[k][C.phase]) : '', tj: g(C.tj), hrj: g(C.hrj), tn: g(C.tn), hrn: g(C.hrn),
        dif: g(C.dif), rampe: g(C.rampe), co2: g(C.co2), vpdMin: g(C.vmin), vpdMax: g(C.vmax), hrnMax: g(C.hrnmax)
      };
    }
    // Onglet « Transition OFF » : plafonds HR et chute DP cible
    var to = book.getSheetByName('Transition OFF');
    if (to) {
      var tv = to.getDataRange().getValues(), th = -1;
      for (var a = 0; a < tv.length; a++) if (String(tv[a][0]).trim() === 'Semaine') { th = a; break; }
      if (th >= 0) {
        var TH = tv[th].map(function (h) { return String(h).replace(/\s+/g, ' ').trim(); });
        var cp = TH.findIndex(function (h) { return /^Plafond RH/.test(h); });
        var cc = TH.findIndex(function (h) { return /^Chute DP cible/.test(h); });
        for (var b = th + 1; b < tv.length; b++) {
          var sw = String(tv[b][0]).trim();
          if (SEMAINES.indexOf(sw) < 0) { if (sw === 'Date') break; continue; }
          plan.transition[sw] = { plafond: num_(tv[b][cp]), chuteCible: num_(tv[b][cc]) };
        }
      }
    }
    // Onglet « PARAMS »
    var pa = book.getSheetByName('PARAMS');
    if (pa) pa.getDataRange().getValues().forEach(function (r) {
      var n = String(r[0]);
      if (/Delta feuille \/ air — JOUR/i.test(n) && num_(r[1]) !== null) plan.params.deltaJour = num_(r[1]);
      if (/Marge minimale point de rosée/i.test(n) && num_(r[1]) !== null) plan.params.margeRosee = num_(r[1]);
      if (/Baisse DP minimale après 30/i.test(n) && num_(r[1]) !== null) plan.params.baisseDp30 = num_(r[1]);
      if (/Tolérance cible DP à 90/i.test(String(r[3])) && num_(r[4]) !== null) plan.params.toleranceDp90 = num_(r[4]);
      if (/Preset de bandes/i.test(n)) plan.params.preset = String(r[1]);
    });
    if (Object.keys(plan.semaines).length < 12) throw new Error('semaines incomplètes dans Plan VPD');
    return plan;
  } finally {
    if (tmpId) try { DriveApp.getFileById(tmpId).setTrashed(true); } catch (e) {}
  }
}

// ───────────────────────────── Registres de culture ─────────────────────────────
/** Lit les rounds d'un registre (les deux plus récents, avec leurs jours). */
function lireRegistre_(salle, force) {
  var c = CacheService.getScriptCache(), k = 'reg:' + salle;
  if (!force) { var hit = c.get(k); if (hit) return JSON.parse(hit); }
  var id = paramsCalendrier_().registres[salle];
  var out = { salle: salle, fichierId: id, rounds: [], erreur: null };
  if (salle === CFG.SALLE_MERES) { out.continu = true; try { out.mesuresContinu = lireMesuresInkbird_(salle); } catch (e) {} c.put(k, JSON.stringify(out), CFG.CACHE_S); return out; }
  try {
    var book = SpreadsheetApp.openById(id);
    var tz = book.getSpreadsheetTimeZone();
    var tabs = book.getSheets().filter(function (sh) { return /round/i.test(sh.getName()); }).map(function (sh) {
      var b = sh.getRange('B1:B3').getDisplayValues(); // texte affiché : évite les décalages de fuseau (registre en Etc/GMT)
      return { sh: sh, start: dateCellule_(b[0][0], tz), veg: num_(b[1][0]), flo: num_(b[2][0]) };
    }).filter(function (t) { return t.start && t.veg !== null && t.flo !== null; });
    tabs.sort(function (a, b) { return a.start < b.start ? -1 : 1; });
    tabs.slice(-2).forEach(function (t) { out.rounds.push(lireRound_(t, tz)); });
    // Registre sans colonnes Inkbird (salles 2, 5, 7) : moyennes jour/nuit tenues par l'analyse dans l'onglet « Mesures Inkbird »
    var sansMes = out.rounds.filter(function (r) { return !Object.keys(r.mesures || {}).length; });
    if (sansMes.length) {
      var mi = lireMesuresInkbird_(salle);
      sansMes.forEach(function (r) { Object.keys(mi).forEach(function (d) { if (d >= r.start && d <= r.fin) r.mesures[d] = mi[d]; }); });
      if (!out.rounds.length && Object.keys(mi).length) out.mesuresContinu = mi;
    }
    if (out.rounds.some(function (r) { return !r.table; })) {
      var sur = lireSurcharges_(salle);
      out.rounds.forEach(function (r) { if (!r.table) r.surcharge = sur[r.onglet] || null; });
    }
  } catch (e) { out.erreur = String(e.message || e); }
  c.put(k, JSON.stringify(out), CFG.CACHE_S);
  return out;
}

function lireRound_(t, tz) {
  var sh = t.sh, nom = sh.getName().trim();
  var r = { onglet: nom, round: (nom.match(/(\d+)/) || [, nom])[1], start: t.start, veg: t.veg, flo: t.flo,
    fin: plusJours_(t.start, t.veg + t.flo - 1), recolte: plusJours_(t.start, t.veg + t.flo - 1), table: null, mesures: {}, gacp: false };
  fixerRecolte_(r);
  var lastRow = Math.max(7, sh.getLastRow()), lastCol = Math.max(10, sh.getLastColumn());
  var v = sh.getRange(1, 1, Math.min(lastRow, 200), lastCol).getValues();
  // Tableau de consignes par semaine (format GACP) : en-tête « Semaine » ligne 5, colonnes ≥ U
  for (var j = 20; j < lastCol; j++) {
    if (String(v[4][j]).trim() === 'Semaine' && String(v[4][j + 1]).trim() === 'Phase') {
      r.table = {}; r.gacp = true;
      for (var i = 5; i < Math.min(v.length, 30); i++) {
        var s = String(v[i][j]).trim();
        if (SEMAINES.indexOf(s) < 0) continue;
        var g = function (o) { return num_(v[i][j + o]); };
        r.table[s] = { phase: String(v[i][j + 1]), tj: g(2), hrj: g(3), tn: g(4), hrn: g(5), vpdMin: g(6), vpdMax: g(7), hrnMax: g(8), dif: g(9), rampe: g(10), co2: g(11) };
      }
      break;
    }
  }
  // Mesures Inkbird reportées au registre (moyennes jour/nuit), par en-tête de la ligne 6
  var H = v[5].map(function (h) { return String(h).replace(/\s+/g, ' ').trim(); });
  var ci = function (re) { for (var q = 0; q < H.length; q++) if (re.test(H[q])) return q; return -1; };
  var cDay = H.indexOf('Day'), cTj = ci(/^T air jour.*Inkbird/i), cHj = ci(/^HR jour.*Inkbird/i),
    cTn = ci(/^T air nuit.*Inkbird/i), cHn = ci(/^HR nuit.*Inkbird/i), cCo = ci(/^CO₂ \(ppm\) mesuré/i);
  if (cDay >= 0 && (cTj >= 0 || cTn >= 0)) {
    for (var row = 6; row < v.length; row++) {
      var d = num_(v[row][cDay]);
      if (!d) continue;
      var m = { tj: cTj >= 0 ? num_(v[row][cTj]) : null, hrj: cHj >= 0 ? num_(v[row][cHj]) : null,
        tn: cTn >= 0 ? num_(v[row][cTn]) : null, hrn: cHn >= 0 ? num_(v[row][cHn]) : null, co2: cCo >= 0 ? num_(v[row][cCo]) : null };
      if (m.tj !== null || m.tn !== null || m.hrj !== null || m.hrn !== null) r.mesures[plusJours_(t.start, d - 1)] = m;
    }
  }
  // Foliaires inscrits au registre (colonne « Foliaire – produit ») : lecture seule, pour le marqueur 💧
  r.foliaires = {};
  var cFol = ci(/^Foliaire.*produit/i);
  if (cDay >= 0 && cFol >= 0) {
    for (var rf = 6; rf < v.length; rf++) {
      var df = num_(v[rf][cDay]), tf = String(v[rf][cFol] || '').trim();
      if (df && tf) r.foliaires[plusJours_(t.start, df - 1)] = etiquetteFoliaire_(tf);
    }
  }
  return r;
}

/** « Bioceres 48 g » → « Bioceres » (produit sans les doses). */
function etiquetteFoliaire_(txt) {
  var t = String(txt || '').replace(/^(Climat|Foliaire)\s*[—–:-]\s*/i, '').replace(/\s*\d+(?:[.,]\d+)?\s*(?:ml|g|l|kg|oz|grammes?|litres?)\b\.?/gi, '').replace(/\s{2,}/g, ' ').replace(/[\s,;·—–-]+$/, '').trim();
  return (t || 'foliaire').slice(0, 40);
}
/** Tâches « Foliaire » cochées « fait » au calendrier : [{ salle, date, etiquette }] (lecture seule, cache 30 min). */
function foliairesCalendrier_() {
  var c = CacheService.getScriptCache(), hit = c.get('folCal');
  if (hit) return JSON.parse(hit);
  var out = [];
  try {
    var v = SpreadsheetApp.openById(CFG.CAL_ID).getSheetByName('Tâches').getDataRange().getValues(), h = v[0];
    var I = function (n) { return h.indexOf(n); };
    var iT = I('Type'), iS = I('Salle'), iD = I('Date'), iTi = I('Titre'), iSt = I('Statut'), iDe = I('Détails'), iF = I('Fait le');
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][iT]).trim() !== 'Foliaire' || String(v[i][iSt]).trim() !== 'fait') continue;
      var d = (iF >= 0 && v[i][iF] ? dateCellule_(v[i][iF]) : null) || dateCellule_(v[i][iD]);
      if (!d) continue;
      var tt = String(v[i][iTi] || '').trim();
      if (/^foliaire$/i.test(tt.replace(/[^\wÀ-ÿ]/g, '')) && iDe >= 0) tt = String(v[i][iDe] || '').split('\n')[0];
      out.push({ salle: String(v[i][iS]).trim(), date: d, etiquette: etiquetteFoliaire_(tt) });
    }
  } catch (e) {}
  c.put('folCal', JSON.stringify(out), 1800);
  return out;
}
/** Foliaires d'une salle { 'AAAA-MM-JJ': 'Bioceres' } : calendrier, puis registre (prioritaire). */
function foliaires_(salle, r) {
  var out = {};
  foliairesCalendrier_().forEach(function (f) { if (f.salle === salle) out[f.date] = f.etiquette; });
  if (r && r.foliaires) Object.keys(r.foliaires).forEach(function (d) { out[d] = r.foliaires[d]; });
  return out;
}

var MESINK_HEAD = ['Date', 'Salle', 'T jour (°C)', 'HR jour (%)', 'T nuit (°C)', 'HR nuit (%)', 'Écrit le'];
/** Moyennes Inkbird par jour pour une salle (onglet « Mesures Inkbird », écrit par l'analyse) : { 'AAAA-MM-JJ': {tj, hrj, tn, hrn} }. */
function lireMesuresInkbird_(salle) {
  var out = {}, sh = ss_().getSheetByName('Mesures Inkbird');
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(function (r) {
    if (String(r[1]).trim() !== salle) return;
    var d = dateCellule_(r[0]) || String(r[0]).slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return;
    var m = { tj: num_(r[2]), hrj: num_(r[3]), tn: num_(r[4]), hrn: num_(r[5]) };
    var o = out[d] || (out[d] = { tj: null, hrj: null, tn: null, hrn: null });
    Object.keys(m).forEach(function (k) { if (m[k] !== null) o[k] = m[k]; });
  });
  return out;
}

var SURCH_HEAD = ['ID', 'Horodatage', 'Salle', 'Round', 'Onglet', 'Semaine', 'Champ', 'Valeur', 'Ancienne valeur', 'Motif', 'Par'];
/** Cibles ajustées dans l'app pour les registres sans tableau : { onglet: { semaine: { tj: 27, … } } } (dernière valeur). */
function lireSurcharges_(salle) {
  var out = {}, sh = ss_().getSheetByName('Cibles ajustées');
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, SURCH_HEAD.length).getValues().forEach(function (r) {
    if (r[2] !== salle || num_(r[7]) === null) return;
    var o = out[String(r[4])] = out[String(r[4])] || {};
    (o[String(r[5])] = o[String(r[5])] || {})[String(r[6])] = num_(r[7]);
  });
  return out;
}

// ───────────────────────────── Cibles ─────────────────────────────
function cible_(round, semaine, plan) {
  var p = plan.semaines[semaine] || null;
  var t = round && round.table && round.table[semaine];
  // Registre sans tableau de consignes : cibles du Plan VPD, ajustées dans l'app (onglet « Cibles ajustées »)
  var sur = !t && round && round.surcharge && round.surcharge[semaine];
  var src = t ? 'Registre (' + round.onglet + ')' : sur ? 'Plan VPD ' + plan.version + ' ajusté (app Climat)' : 'Plan VPD ' + plan.version;
  var base = t || p;
  if (sur && p) { base = JSON.parse(JSON.stringify(p)); Object.keys(sur).forEach(function (k) { base[k] = sur[k]; }); t = base; }
  if (!base) return null;
  var c = { semaine: semaine, phase: base.phase, tj: base.tj, hrj: base.hrj, tn: base.tn, hrn: base.hrn, co2: base.co2, rampe: base.rampe,
    vpdMin: base.vpdMin, vpdMax: base.vpdMax, hrnMax: base.hrnMax, source: src, divergences: [] };
  c.dif = c.tj !== null && c.tn !== null ? arr1_(c.tj - c.tn) : null;
  var delta = plan.params.deltaJour;
  c.vpd = c.tj !== null && c.hrj !== null ? arr2_(vpdFeuille_(c.tj, c.hrj, c.tj - delta)) : null;
  c.ptRoseeNuit = arr1_(ptRosee_(c.tn, c.hrn));
  var tr = plan.transition[semaine] || {};
  c.plafondOff = tr.plafond; c.chuteDpCible = arr1_(tr.chuteCible);
  if (t && p) {
    [['tj', 'T jour'], ['hrj', 'HR jour'], ['tn', 'T nuit'], ['hrn', 'HR nuit'], ['co2', 'CO₂'], ['rampe', 'Rampe']].forEach(function (f) {
      if (t[f[0]] !== null && p[f[0]] !== null && Math.abs(t[f[0]] - p[f[0]]) > 0.01) c.divergences.push(f[1] + ' : registre ' + t[f[0]] + ' / plan ' + p[f[0]]);
    });
  }
  return c;
}

function attendu_(c, cal) {
  if (!c) return null;
  return { tj: c.tj === null ? null : arr1_(c.tj + cal.offJour), tn: c.tn === null ? null : arr1_(c.tn + cal.offNuit), hrj: c.hrj, hrn: c.hrn, co2: c.co2, rampe: c.rampe };
}

/** Situation d'une salle à une date : round, semaine, cible. */
function situation_(reg, iso, plan) {
  if (reg.continu) {
    return { round: null, onglet: 'Continu', phase: 'VEG', semaine: 'Veg 1', jour: null, jourPhase: null, vide: false, continu: true };
  }
  var r = null;
  for (var i = reg.rounds.length - 1; i >= 0; i--) if (reg.rounds[i].start <= iso) { r = reg.rounds[i]; break; }
  if (!r) return { vide: true, motif: 'Aucun round en cours' };
  var jour = ecartJours_(r.start, iso) + 1;
  var s = semaineConsigne_(r, iso);
  if (!s) return { vide: true, motif: 'Salle vide depuis la récolte du ' + r.recolte, roundObj: r, onglet: r.onglet, round: r.round };
  return { roundObj: r, round: r.round, onglet: r.onglet, phase: s.phase, semaine: s.label, jour: jour, jourPhase: s.jourPhase, vide: false };
}

/** Changements de consigne d'un round (jours où la semaine du plan change). */
function changements_(round, plan) {
  var out = [], prev = null, prevC = null;
  var total = round.veg + floC_(round);
  for (var j = 1; j <= total; j++) {
    var s = semaineDuJour_(round.veg, floC_(round), j).label;
    if (s === prev) continue;
    var iso = plusJours_(round.start, j - 1);
    var c = cible_(round, s, plan);
    var diff = [];
    if (prevC && c) [['tj', 'T jour'], ['hrj', 'HR jour'], ['tn', 'T nuit'], ['hrn', 'HR nuit'], ['co2', 'CO₂'], ['rampe', 'Rampe']].forEach(function (f) {
      if (c[f[0]] !== prevC[f[0]]) diff.push({ champ: f[1], k: f[0], de: prevC[f[0]], a: c[f[0]] });
    });
    out.push({ semaine: s, de: prev, date: iso, conseillee: dateConseillee_(iso), jour: j, debut: !prev, modifs: diff, sansChangement: !!prev && diff.length === 0 });
    prev = s; prevC = c;
  }
  return out;
}

// ───────────────────────────── Feuilles de l'app ─────────────────────────────
function lireOnglet_(nom) {
  var sh = ss_().getSheetByName(nom);
  var v = sh.getDataRange().getValues();
  var h = v[0];
  return v.slice(1).filter(function (r) { return r[0]; }).map(function (r) {
    var o = {};
    h.forEach(function (k, i) { var x = r[i]; o[k] = x instanceof Date ? Utilities.formatDate(x, CFG.TZ, 'yyyy-MM-dd HH:mm') : x; });
    return o;
  });
}

function reglagesActifs_(salle) {
  return lireOnglet_('Réglages').filter(function (r) { return r['Statut'] !== 'annulé' && (!salle || r['Salle'] === salle); })
    .map(function (r) { r['Date effective'] = String(r['Date effective']).slice(0, 10); r['Heure'] = heureTxt_(r['Heure']); return r; })
    .sort(function (a, b) { var x = a['Date effective'] + ' ' + a['Heure'], y = b['Date effective'] + ' ' + b['Heure']; return x < y ? -1 : x > y ? 1 : (a['Horodatage'] < b['Horodatage'] ? -1 : 1); });
}

/** Réglage en vigueur à une date (dernier réglage actif à cette date ou avant). */
function reglageA_(liste, iso) {
  var r = null;
  for (var i = 0; i < liste.length; i++) if (liste[i]['Date effective'] <= iso) r = liste[i];
  return r;
}

function regVal_(r) {
  if (!r) return null;
  return { tj: num_(r['T jour réglée (°C)']), hrj: num_(r['HR jour réglée (%)']), tn: num_(r['T nuit réglée (°C)']), hrn: num_(r['HR nuit réglée (%)']),
    co2: num_(r['CO₂ réglé (ppm)']), rampe: num_(r['Rampe réglée (h)']) };
}

/** Conformité d'un réglage par rapport à la consigne attendue au thermostat. */
function verifierReglage_(val, att) {
  if (!val || !att) return { ok: null, ecarts: [] };
  var T = CFG.TOL_REGLAGE, e = [];
  var chk = function (k, nom, tol, unite) {
    if (val[k] === null || val[k] === undefined || att[k] === null || att[k] === undefined) return;
    var d = val[k] - att[k];
    if (Math.abs(d) > tol) e.push(nom + ' ' + val[k] + unite + ' au lieu de ' + att[k] + unite + ' (' + (d > 0 ? '+' : '') + arr1_(d) + ')');
  };
  chk('tj', 'T jour', T.T, ' °C'); chk('tn', 'T nuit', T.T, ' °C'); chk('hrj', 'HR jour', T.HR, ' %'); chk('hrn', 'HR nuit', T.HR, ' %');
  chk('co2', 'CO₂', T.CO2, ' ppm'); chk('rampe', 'Rampe', T.RAMPE, ' h');
  if (val.tj !== null && val.tn !== null && val.tn > val.tj) e.unshift('Nuit plus chaude que le jour (DIF inversé)');
  return { ok: e.length === 0, ecarts: e };
}

/** Diagnostic d'un jour : cible / réglé / mesuré. */
function diagnostic_(c, att, reg, mes, fol) {
  var d = { code: '', texte: '', details: [] };
  if (fol) d.foliaire = fol;
  var hr = []; // écarts d'HR : en fenêtre foliaire, « hausse attendue » plutôt qu'alerte
  if (!reg) { d.code = 'non-inscrit'; d.texte = 'Réglage non inscrit'; }
  else {
    var v = verifierReglage_(regVal_(reg), att);
    if (v.ok === false) { d.code = 'mauvais-reglage'; d.texte = 'Mauvais réglage'; d.details = v.ecarts; }
  }
  if (mes && c) {
    var T = CFG.TOL, e = [];
    if (mes.tj !== null && c.tj !== null && Math.abs(mes.tj - c.tj) > T.T) e.push('T jour ' + mes.tj + ' vs ' + c.tj);
    if (mes.tn !== null && c.tn !== null && Math.abs(mes.tn - c.tn) > T.T) e.push('T nuit ' + mes.tn + ' vs ' + c.tn);
    if (mes.hrj !== null && c.hrj !== null && Math.abs(mes.hrj - c.hrj) > T.HR) hr.push({ t: 'HR jour ' + mes.hrj + ' vs ' + c.hrj, haut: mes.hrj > c.hrj });
    if (mes.hrn !== null && c.hrnMax !== null && mes.hrn > c.hrnMax) hr.push({ t: 'HR nuit ' + mes.hrn + ' > max ' + c.hrnMax, haut: true });
    else if (mes.hrn !== null && c.hrn !== null && Math.abs(mes.hrn - c.hrn) > T.HR) hr.push({ t: 'HR nuit ' + mes.hrn + ' vs ' + c.hrn, haut: mes.hrn > c.hrn });
    hr.forEach(function (x) {
      if (fol && x.haut) (d.attendu = d.attendu || []).push(x.t + ' · hausse attendue (foliaire)');
      else e.push(x.t);
    });
    if (mes.tj !== null && mes.tn !== null && c.dif !== null && Math.abs((mes.tj - mes.tn) - c.dif) > T.DIF) e.push('DIF ' + arr1_(mes.tj - mes.tn) + ' vs ' + c.dif);
    if (!d.code) {
      if (e.length) { d.code = 'ne-suit-pas'; d.texte = 'La salle ne suit pas le réglage'; d.details = e; }
      else { d.code = 'conforme'; d.texte = d.attendu ? 'Conforme · hausse d’HR attendue (foliaire)' : 'Conforme'; }
    } else if (e.length) d.mesure = e;
  } else if (!d.code) { d.code = 'sans-mesure'; d.texte = 'Réglage conforme · pas de mesure'; }
  return d;
}

// ───────────────────────────── Écran d'accueil ─────────────────────────────
function accueil_(force) {
  var plan = majPlan_(false), cal = paramsCalendrier_(), today = aujourdhui_();
  if (force) { CacheService.getScriptCache().removeAll(CFG.SALLES.map(function (s) { return 'reg:' + s; }).concat(['calp3', 'tachesClimat', 'syncCal', 'folCal'], CFG.SALLES.map(function (s) { return 'rap:' + s; }))); cal = paramsCalendrier_(); }
  var reglages = reglagesActifs_(null), rappels = lireOnglet_('Rappels'), taches = tachesClimat_();
  var salles = CFG.SALLES.map(function (s) { return resumeSalle_(s, lireRegistre_(s, force), plan, cal, today, reglages, rappels, taches); });
  return { aujourdhui: today, plan: { version: plan.version, nom: plan.nom, lu: plan.lu, avertissement: plan.avertissement || null },
    offsets: { jour: cal.offJour, nuit: cal.offNuit }, salles: salles };
}

function resumeSalle_(salle, reg, plan, cal, today, reglagesTous, rappels, taches) {
  var o = { salle: salle, erreur: reg.erreur };
  var sit = situation_(reg, today, plan);
  o.situation = { round: sit.round, onglet: sit.onglet, phase: sit.phase, semaine: sit.semaine, jour: sit.jour, jourPhase: sit.jourPhase, vide: sit.vide, motif: sit.motif || null, continu: !!sit.continu };
  var r = sit.roundObj || null;
  if (r) o.round = { onglet: r.onglet, start: r.start, veg: r.veg, flo: r.flo, recolteRegistre: r.recolteRegistre, recolte: r.recolte, floJ1: plusJours_(r.start, r.veg), gacp: r.gacp };
  var regs = reglagesTous.filter(function (x) { return x['Salle'] === salle; });
  var dernier = regs.length ? regs[regs.length - 1] : null;
  o.dernierReglage = dernier ? resumeReglage_(dernier) : null;
  if (!sit.vide) {
    var c = cible_(r, sit.semaine, plan);
    o.cible = c; o.attendu = attendu_(c, cal);
    var verif = verifierReglage_(regVal_(dernier), o.attendu);
    o.etatReglage = dernier ? (verif.ok ? 'conforme' : 'ecart') : 'aucun';
    o.ecartsReglage = verif.ecarts;
  }
  // Rappels
  if (r && !sit.continu) {
    var ch = suivi_(salle, r, plan, cal, regs, rappels, taches, today);
    if (ch.du) {
      o.rappel = { semaine: ch.du.semaine, date: ch.du.date, conseillee: ch.du.conseillee, modifs: ch.du.modifs, retard: ecartJours_(ch.du.conseillee, today), round: r.round };
    }
    o.aujourdhuiChangement = ch.some(function (e) { return e.conseillee === today; });
    o.prochain = ch.filter(function (e) { return !e.passe; })[0] || null;
    // Plan de rattrapage (récolte avancée) : il prime sur la consigne de la semaine tant qu'il dure
    var pa = planActif_(salle, r.round);
    if (pa) {
      o.plan = pa;
      var step = pa.etapes.filter(function (e) { return e.date <= today; }).pop() || null;
      o.planProchaine = pa.etapes.filter(function (e) { return e.date > today; })[0] || null;
      if (step && !step.rejoint) { // une étape « rejoint » = consigne normale : rien à imposer
        o.propose = step.val;
        var vd = regVal_(dernier), vr = verifierReglage_(vd, step.val);
        o.etatReglage = dernier ? (vr.ok ? 'conforme' : 'ecart') : 'aucun';
        o.ecartsReglage = vr.ecarts;
        if (!dernier || !vr.ok) {
          var mods = [];
          ['tj', 'hrj', 'tn', 'hrn', 'co2', 'rampe'].forEach(function (k) { if (!vd || vd[k] !== step.val[k]) mods.push({ champ: CHAMPS[k], de: vd ? vd[k] : null, a: step.val[k] }); });
          o.rappel = { semaine: step.semaine, date: step.date, conseillee: step.date, retard: ecartJours_(step.date, today), rattrapage: true, modifs: mods };
        } else if (o.rappel && o.rappel.conseillee <= step.date) o.rappel = null;
      }
    }
  }
  o.propose = o.propose || o.attendu || null;
  // Dernière mesure Inkbird au registre
  var srcMes = r ? r.mesures : (reg.mesuresContinu || null);
  if (srcMes) {
    // Dernière valeur connue de CHAQUE grandeur : la nuit d'hier compte même si celle d'aujourd'hui manque
    var jours = Object.keys(srcMes).sort(), m = {}, dates = {};
    ['tj', 'hrj', 'tn', 'hrn', 'co2'].forEach(function (k) {
      for (var q = jours.length - 1; q >= 0; q--) { var v = srcMes[jours[q]][k]; if (v !== null && v !== undefined) { m[k] = v; dates[k] = jours[q]; break; } }
    });
    if (Object.keys(m).length) o.derniereMesure = { date: dates.tj || dates.tn || jours[jours.length - 1], m: m, dates: dates };
  }
  // Foliaires récents (jour + nuit qui suit, même date au registre) : marqueur 💧 sur les relevés
  var fo = foliaires_(salle, r), lim = plusJours_(today, -60);
  o.foliaires = {};
  Object.keys(fo).forEach(function (d) { if (d >= lim && d <= today) o.foliaires[d] = fo[d]; });
  return o;
}

/**
 * Suivi des changements de consigne d'un round (seulement ceux qui modifient une valeur, plus le départ).
 * Un changement est « fait » dès qu'un réglage est inscrit dans l'app à sa date conseillée ou après
 * (ou « déjà réglé » confirmé, ou tâche cochée au calendrier une fois la date passée).
 * Il devient « dû » le jour conseillé à 7 h (jamais la nuit). Les changements passés non faits
 * et dépassés par un plus récent sont « remplacés ».
 */
function suivi_(salle, r, plan, cal, regs, rappels, taches, today) {
  var ch = changements_(r, plan).filter(function (e) { return !e.sansChangement; });
  var regsR = regs.filter(function (x) { return x['Salle'] === salle && String(x['Round']) === String(r.round); });
  var heureOk = heure_() >= '07:00';
  ch.forEach(function (e) {
    var c = cible_(r, e.semaine, plan);
    e.cible = c; e.attendu = attendu_(c, cal);
    // Un réglage ne confirme le changement que s'il bouge au moins une valeur concernée (ou s'il atteint la nouvelle consigne)
    var avant = regs.filter(function (x) { return x['Salle'] === salle && x['Date effective'] < e.conseillee; }).pop();
    var vAvant = regVal_(avant);
    var rg = regsR.filter(function (x) {
      if (x['Date effective'] < e.conseillee) return false;
      var v = regVal_(x);
      if (verifierReglage_(v, e.attendu).ok) return true;
      var mods = (e.modifs || []).filter(function (m) { return m.k && v[m.k] !== null && v[m.k] !== undefined; });
      // Confirmé si une valeur concernée a bougé, ou si toutes les valeurs concernées sont déjà à la nouvelle consigne
      var bouge = mods.some(function (m) { return !vAvant || v[m.k] !== vAvant[m.k]; });
      var deja = mods.length && mods.every(function (m) { var c = e.attendu ? e.attendu[m.k] : m.a; return c !== null && c !== undefined && Math.abs(v[m.k] - c) < 0.01; });
      return !vAvant || bouge || deja;
    })[0];
    var rp = (rappels || []).filter(function (x) { return x['Salle'] === salle && String(x['Round']) === String(r.round) && x['Semaine'] === e.semaine; })[0];
    var tc = e.conseillee <= today && (taches || []).filter(function (t) {
      var d = t.prevue || t.date;
      return t.salle === salle && t.statut === 'fait' && semaineDeTache_(t.titre) === e.semaine && d >= plusJours_(r.start, -3) && d <= plusJours_(r.recolte, 3);
    })[0];
    e.fait = !!(rg || rp || tc);
    e.ackPar = rg ? 'réglage' : rp ? 'confirmé' : tc ? 'calendrier' : null;
    e.reglage = rg ? resumeReglage_(rg) : null;
    e.passe = e.conseillee < today || (e.conseillee === today && heureOk);
  });
  var passes = ch.filter(function (e) { return e.passe; }), dernier = passes[passes.length - 1] || null;
  passes.forEach(function (e) { if (!e.fait && e !== dernier) e.remplace = dernier.semaine; });
  ch.du = dernier && !dernier.fait ? dernier : null;
  return ch;
}

/** Heure d'une cellule (« 15:12 », ou date-heure 1899-12-30 15:12 quand la feuille l'a convertie) → « HH:mm ». */
function heureTxt_(v) { var m = String(v == null ? '' : v).match(/(\d{1,2}):(\d{2})(?::\d{2})?\s*$/); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : String(v || ''); }

function resumeReglage_(x) {
  return { id: x['ID'], date: x['Date effective'], heure: x['Heure'], semaine: x['Semaine'], round: x['Round'], val: regVal_(x),
    conformite: x['Conformité du réglage'], ecarts: x['Écarts'], note: x['Note'], horodatage: x['Horodatage'] };
}

// ───────────────────────────── Calendrier ─────────────────────────────
function tachesClimat_() {
  var c = CacheService.getScriptCache(), hit = c.get('tachesClimat');
  if (hit) return JSON.parse(hit);
  var out = [];
  try {
    var sh = SpreadsheetApp.openById(CFG.CAL_ID).getSheetByName('Tâches');
    var v = sh.getDataRange().getValues(), h = v[0];
    var I = function (n) { return h.indexOf(n); };
    var iT = I('Type'), iS = I('Salle'), iD = I('Date'), iTi = I('Titre'), iSt = I('Statut'), iId = I('ID'), iDe = I('Détails'), iP = I('Date prévue');
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][iT]) !== 'Climat') continue;
      out.push({ ligne: i + 1, id: String(v[i][iId]), salle: String(v[i][iS]), date: dateCellule_(v[i][iD]) || String(v[i][iD]).slice(0, 10),
        prevue: iP >= 0 && v[i][iP] ? (dateCellule_(v[i][iP]) || String(v[i][iP]).slice(0, 10)) : null,
        titre: String(v[i][iTi]), statut: String(v[i][iSt]), details: String(v[i][iDe] || '') });
    }
  } catch (e) {}
  c.put('tachesClimat', JSON.stringify(out), 1800);
  return out;
}

/** « Climat — Flo S7 » → « Flo 7 » ; « Climat — Veg S2 » → « Veg 2 ». */
function semaineDeTache_(titre) {
  var m = String(titre).match(/(Veg|Flo)\s*S?\s*(\d+)/i);
  return m ? (m[1].charAt(0).toUpperCase() + m[1].slice(1).toLowerCase() + ' ' + m[2]) : null;
}

// ───────────── Mise à jour quotidienne (déclencheur horaire) ─────────────
/** À exécuter une fois depuis l'éditeur : installe la mise à jour automatique chaque matin vers 6 h. */
function installerMiseAJourQuotidienne() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'miseAJourQuotidienne') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('miseAJourQuotidienne').timeBased().everyDays(1).atHour(6).inTimezone(CFG.TZ).create();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'rechauffer') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('rechauffer').timeBased().everyHours(1).create();
  Logger.log('Mise à jour quotidienne installée (vers 6 h).');
}
/**
 * Toutes les heures (7 h – 21 h) : relit registres, plan et tâches pour que l'app s'ouvre vite
 * (données en cache) et que les modifications faites directement dans un registre soient vues dans l'heure.
 */
function rechauffer() {
  var h = heure_();
  if (h < '06:30' || h > '21:30') return;
  try { majPlan_(false); } catch (e) {}
  try { reporterPlanEnAttente_(); } catch (e) {}
  CFG.SALLES.forEach(function (s) { try { lireRegistre_(s, true); } catch (e) {} });
  var c = CacheService.getScriptCache(); c.remove('tachesClimat'); c.remove('folCal');
  try { tachesClimat_(); } catch (e) {}
  invaliderVues_();
  // Pré-calcul des écrans (accueil et salles) : l'app s'ouvre en ~1 s
  var d = aujourdhui_();
  try { enCache_('acc:' + d, 1200, true, function () { return accueil_(false); }); } catch (e) {}
  CFG.SALLES.forEach(function (s) { try { enCache_('sal:' + s + '::' + d, 3600, true, function () { return salle_(s, '', false); }); } catch (e) {} });
}
/** Relit les registres (FLO days, tableaux) puis met à jour la colonne idx des registres GACP et le calendrier. */
function miseAJourQuotidienne() {
  CacheService.getScriptCache().removeAll(CFG.SALLES.map(function (s) { return 'reg:' + s; }).concat(['calp3', 'tachesClimat', 'syncCal', 'plan', 'folCal']));
  try { var rp = reporterPlanEnAttente_(); if (rp.length) journal_('report plan', 'registres', '', rp.join(' ; ')); } catch (e) { journal_('erreur', 'report plan', '', String(e.message || e)); }
  var r = syncCalendrier_(null, true);
  journal_('mise à jour quotidienne', 'calendrier', '', JSON.stringify(r).slice(0, 2000));
}

/**
 * Plan VPD modifié → tableaux de consignes des registres GACP (rounds en cours ou à venir).
 * Semaine en cours et suivantes seulement ; une valeur n'est changée que si le registre avait encore
 * la valeur de l'ancien plan (les valeurs personnalisées par salle sont conservées). Trace au registre.
 */
function reporterPlan_(ancien, nouveau, simuler) {
  var today = aujourdhui_(), out = [], now = maintenant_();
  CFG.SALLES.forEach(function (salle) {
    if (salle === CFG.SALLE_MERES) return;
    var reg = lireRegistre_(salle, true);
    reg.rounds.filter(function (r) { return r.table && r.recolte >= today; }).forEach(function (r) {
      var sc = semaineConsigne_(r, today), i0 = sc ? SEMAINES.indexOf(sc.label) : (r.start > today ? 0 : 99);
      var modifs = [];
      SEMAINES.forEach(function (s, i) {
        if (i < i0) return;
        var t = r.table[s], a = ancien.semaines[s], n = nouveau.semaines[s];
        if (!t || !a || !n) return;
        ['tj', 'hrj', 'tn', 'hrn', 'co2', 'rampe'].forEach(function (k) {
          var vn = num_(n[k]), va = num_(a[k]), vt = num_(t[k]);
          if (vn === null || va === null || vn === va || vt !== va) return;
          modifs.push({ semaine: s, champ: k, de: vt, a: vn });
        });
      });
      if (!modifs.length) return;
      out.push(salle + ' · ' + r.onglet + ' : ' + resumeModifs_(modifs));
      if (simuler) return;
      var lock = LockService.getScriptLock(); lock.waitLock(30000);
      try {
        var ctx = ctxRound_(salle, r.onglet);
        if (ctx.tableCol < 0) return;
        figerPasses_(ctx);
        modifs.forEach(function (m) {
          for (var q = 4; q < Math.min(ctx.v.length, 30); q++) if (String(ctx.v[q][ctx.tableCol]).trim() === m.semaine) { ctx.sh.getRange(q + 1, ctx.tableCol + TABLE_OFF[m.champ] + 1).setValue(m.a); break; }
        });
        var txt = 'Plan VPD ' + (nouveau.version || '') + ' modifié, reporté (app Climat) : ' + resumeModifs_(modifs);
        ajouterObservation_(ctx, today, txt);
        var shm = tab_('Modifs cibles', ['ID', 'Horodatage', 'Salle', 'Round', 'Semaine', 'Champ', 'Ancienne valeur', 'Nouvelle valeur', 'Motif', 'Par']), id = id_();
        shm.getRange(shm.getLastRow() + 1, 1, modifs.length, 10).setValues(modifs.map(function (m) { return [id, now, salle, r.round, m.semaine, CHAMPS[m.champ], m.de, m.a, 'Plan VPD modifié', 'app Climat']; }));
        journal_('report plan', salle, id, txt);
        CacheService.getScriptCache().remove('reg:' + salle);
      } finally { lock.releaseLock(); }
    });
  });
  return out;
}
/** Report en attente (ancienne version du plan gardée par majPlan_) puis effacé. */
function reporterPlanEnAttente_() {
  var sh = ss_().getSheetByName('Plan'), v = sh.getRange('B3').getValue();
  if (!v) return [];
  var ancien = JSON.parse(v), nouveau = majPlan_(false);
  var out = reporterPlan_(ancien, nouveau, false);
  sh.getRange('A3:C3').clearContent();
  return out;
}

/**
 * Colonne idx du registre GACP alignée sur l'app : la semaine de consigne change le jour conseillé
 * (samedi → vendredi, dimanche → lundi, férié → jour ouvrable). Les jours passés ne sont jamais réécrits.
 * Remplace la formule ARRAYFORMULA par des valeurs (recalculées à chaque mise à jour, donc après tout changement de FLO days).
 */
function ecrireIdx_(salle, r) {
  if (!r.gacp) return 0;
  var ctx = ctxRound_(salle, r.onglet);
  var cIdx = -1; ctx.H.forEach(function (h, i) { if (/^idx$/i.test(h)) cIdx = i; });
  if (cIdx < 0 || ctx.cDay < 0) return 0;
  var today = aujourdhui_(), n0 = 6, n1 = ctx.v.length;
  var rg = ctx.sh.getRange(n0 + 1, cIdx + 1, n1 - n0, 1);
  var aForm = !!ctx.sh.getRange(n0 + 1, cIdx + 1).getFormula();
  var cur = rg.getValues(), out = [], chg = 0;
  for (var i = n0; i < n1; i++) {
    var d = num_(ctx.v[i][ctx.cDay]), old = cur[i - n0][0], val = old;
    if (d) {
      var iso = plusJours_(r.start, d - 1);
      if (iso >= today || old === '' || old === null) {
        var sc = semaineConsigne_(r, iso);
        val = sc ? SEMAINES.indexOf(sc.label) + 1 : '';
      }
    }
    if (String(val) !== String(old)) chg++;
    out.push([val]);
  }
  if (chg || aForm) rg.setValues(out);
  return chg;
}

var fr_ = function (n) { return n === null || n === undefined ? '?' : String(n).replace('.', ','); };
function titreTache_(semaine) { return 'Climat — ' + semaine.replace(' ', ' S'); }
function detailsTache_(e, cal) {
  var a = e.attendu || {}, c = e.cible || {};
  var t = function (x, y) { return x === null || x === undefined ? '?' : fr_(x) + ' °C' + (y !== x && y !== null && y !== undefined ? ' (cible ' + fr_(y) + ' °C)' : ''); };
  var s = 'Au panneau : jour ' + t(a.tj, c.tj) + ' · HR ' + fr_(a.hrj) + ' % | nuit ' + t(a.tn, c.tn) + ' · HR ' + fr_(a.hrn) + ' %' +
    (a.rampe !== null && a.rampe !== undefined ? ' | rampe ' + fr_(a.rampe) + ' h' : '') + (a.co2 !== null && a.co2 !== undefined ? ' | CO₂ ' + fr_(a.co2) + ' ppm' : '');
  if (e.modifs && e.modifs.length) s += '\nChangements : ' + e.modifs.map(function (m) { return m.champ + ' ' + fr_(m.de) + ' → ' + fr_(m.a); }).join(' ; ');
  if (e.etape) s += '\nPlan de descente (récolte avancée) : étape ' + e.etape;
  if (e.reglage && e.reglage.val) { var v = e.reglage.val; s += '\nRéglé le ' + e.reglage.date + ' ' + (e.reglage.heure || '') + ' : T ' + fr_(v.tj) + '/' + fr_(v.tn) + ' °C · HR ' + fr_(v.hrj) + '/' + fr_(v.hrn) + ' % · CO₂ ' + fr_(v.co2); }
  s += '\nDate fixée par l\'app Climat (semaine de consigne, récolte ' + e.recolte + ').';
  return s;
}

/**
 * L'app Climat dicte les tâches « Climat » du calendrier : une tâche par changement de consigne,
 * à la date conseillée, recalculée selon la date de récolte (FLO days du registre) et le plan de descente.
 * Fait = réglage inscrit dans l'app. Semaine retirée ou remplacée = tâche annulée. Rien d'autre n'est touché.
 */
function syncCalendrier_(salles, force, simuler) {
  var cache = CacheService.getScriptCache();
  if (!force && !simuler && cache.get('syncCal')) return { saute: true };
  // Verrou léger (cache) : ne bloque pas les enregistrements, qui utilisent le verrou du script
  if (!simuler && cache.get('syncEnCours')) return { occupe: true };
  if (!simuler) cache.put('syncEnCours', '1', 120);
  try {
    if (!simuler) cache.put('syncCal', '1', 900);
    var plan = majPlan_(false), cal = paramsCalendrier_(), today = aujourdhui_(), now = maintenant_();
    var book = SpreadsheetApp.openById(CFG.CAL_ID), sh = book.getSheetByName('Tâches');
    var v = sh.getDataRange().getValues(), h = v[0].map(String), I = {};
    h.forEach(function (n, i) { I[n] = i; });
    var dCel = function (x) { return x ? (dateCellule_(x) || String(x).slice(0, 10)) : ''; };
    var lignes = [];
    for (var i = 1; i < v.length; i++) if (String(v[i][I['Type']]) === 'Climat') lignes.push({ i: i, row: v[i] });
    var taches = lignes.map(function (l) { return { salle: String(l.row[I['Salle']]), titre: String(l.row[I['Titre']]), statut: String(l.row[I['Statut']]), date: dCel(l.row[I['Date']]), prevue: I['Date prévue'] >= 0 ? dCel(l.row[I['Date prévue']]) : '' }; });
    var cyc = book.getSheetByName('Cycles').getDataRange().getValues(), hc = cyc[0].map(String);
    var reglages = reglagesActifs_(null), rappels = lireOnglet_('Rappels');
    var modifiees = {}, nouvelles = [], jr = [], bilan = [];
    var set = function (l, champs) {
      var chg = false;
      Object.keys(champs).forEach(function (k) {
        if (I[k] === undefined) return;
        var cur = l.row[I[k]], cs = cur instanceof Date ? dCel(cur) : String(cur === null || cur === undefined ? '' : cur);
        if (cs !== String(champs[k])) { l.row[I[k]] = champs[k]; chg = true; }
      });
      if (chg) { l.row[I['Modifié par']] = 'app Climat'; l.row[I['Modifié le']] = now; modifiees[l.i] = l; }
      return chg;
    };
    // Cycle annulé au calendrier (onglet renommé ou retiré du registre) : ses tâches Climat « à faire » sont annulées
    var annules = cyc.slice(1).filter(function (c) { return c[hc.indexOf('Statut')] === 'annulé'; }).map(function (c) { return String(c[hc.indexOf('ID')]); });
    lignes.forEach(function (l) {
      var cy = String(l.row[I['Cycle']] || ''), salle = String(l.row[I['Salle']]);
      if (!cy || annules.indexOf(cy) < 0 || String(l.row[I['Règle']]) !== 'CLIM' || String(l.row[I['Statut']]) !== 'à faire') return;
      if ((salles || CFG.SALLES).indexOf(salle) < 0) return;
      set(l, { 'Statut': 'annulée', 'Motif': 'round annulé ou retiré du registre (app Climat)' });
      jr.push([salle, String(l.row[I['Titre']]), 'annulée (cycle annulé)']);
    });
    (salles || CFG.SALLES).forEach(function (salle) {
      if (salle === CFG.SALLE_MERES) return;
      var reg = lireRegistre_(salle, false);
      reg.rounds.filter(function (r) { return r.recolte >= plusJours_(today, -3); }).forEach(function (r) {
        var cy = cyc.slice(1).filter(function (c) { return c[hc.indexOf('Salle')] === salle && String(c[hc.indexOf('Onglet')]).trim() === r.onglet && c[hc.indexOf('Statut')] !== 'annulé'; })[0];
        var cycleId = cy ? String(cy[hc.indexOf('ID')]) : '';
        var regs = reglages.filter(function (x) { return x['Salle'] === salle; });
        var ch = suivi_(salle, r, plan, cal, regs, rappels, taches, today);
        // Plan de descente actif : ses étapes remplacent les semaines qu'il couvre
        var pa = planActif_(salle, r.round), att = [];
        ch.forEach(function (e) { att.push({ titre: titreTache_(e.semaine), e: e }); });
        if (pa && pa.etapes.length) {
          var d0 = pa.etapes[0].date, d1 = pa.etapes[pa.etapes.length - 1].date;
          att.forEach(function (a) { if (a.e.conseillee >= d0 && a.e.conseillee <= d1 && !a.e.fait) a.e.remplace = 'plan de descente'; });
          var regsR = regs.filter(function (x) { return String(x['Round']) === String(r.round); });
          pa.etapes.forEach(function (st, k) {
            var rg = regsR.filter(function (x) { return x['Date effective'] >= st.date; })[0];
            var e = { semaine: st.semaine, date: st.date, conseillee: st.date, attendu: st.val, cible: st.attendu, modifs: [], fait: !!rg, reglage: rg ? resumeReglage_(rg) : null,
              passe: st.date <= today, etape: (k + 1) + '/' + pa.etapes.length };
            att.push({ titre: 'Climat — Descente ' + st.semaine.replace(' ', ' S') + ' · étape ' + (k + 1) + '/' + pa.etapes.length, e: e });
          });
        }
        var mien = lignes.filter(function (l) {
          if (String(l.row[I['Salle']]) !== salle) return false;
          var d = dCel(l.row[I['Date prévue']]) || dCel(l.row[I['Date']]);
          return (cycleId && String(l.row[I['Cycle']]) === cycleId) || (d >= plusJours_(r.start, -3) && d <= plusJours_(r.recolte, 3));
        });
        var principaux = [];
        att.forEach(function (a) {
          var e = a.e; e.recolte = r.recolte;
          var cands = mien.filter(function (l) { var cy = String(l.row[I['Cycle']] || ''); return String(l.row[I['Titre']]) === a.titre && (!cycleId || !cy || cy === cycleId); });
          var l = cands.filter(function (x) { return String(x.row[I['Statut']]) !== 'annulée' && (!cycleId || String(x.row[I['Cycle']]) === cycleId); })[0] ||
            cands.filter(function (x) { return String(x.row[I['Statut']]) !== 'annulée'; })[0] || cands[0];
          if (l) principaux.push(l); // les autres candidats sont des doublons, annulés plus bas
          var det = detailsTache_(e, cal), st = l ? String(l.row[I['Statut']]) : '';
          var dateDue = e.conseillee >= today ? e.conseillee : today;
          if (e.remplace) {
            if (l && st === 'à faire') { set(l, { 'Statut': 'annulée', 'Motif': 'remplacée par ' + (e.remplace === 'plan de descente' ? 'le plan de descente' : 'la consigne ' + e.remplace) + ' (app Climat)' }); jr.push([salle, a.titre, 'annulée']); }
            return;
          }
          if (!l) {
            if (e.fait || (e.passe && e !== ch.du && !e.etape)) return; // pas de création dans le passé
            var o = {}; h.forEach(function (k) { o[k] = ''; });
            Object.assign(o, { 'ID': id_(), 'Salle': salle, 'Date': dateDue, 'Date prévue': e.conseillee, 'Type': 'Climat', 'Titre': a.titre, 'Détails': det,
              'Statut': 'à faire', 'Créé par': 'app Climat', 'Créé le': now, 'Règle': 'CLIM', 'Cycle': cycleId, 'Auto': 'oui' });
            nouvelles.push(h.map(function (k) { return o[k]; })); jr.push([salle, a.titre + ' ' + dateDue, 'création']);
            return;
          }
          var champs = { 'Détails': det, 'Règle': 'CLIM', 'Auto': 'oui', 'Cycle': cycleId || String(l.row[I['Cycle']] || '') };
          if (e.fait) {
            if (st !== 'fait') { Object.assign(champs, { 'Statut': 'fait', 'Fait par': 'Phil', 'Fait le': e.reglage ? (e.reglage.date + ' ' + (e.reglage.heure || '')).trim() : now, 'Motif': '' }); jr.push([salle, a.titre, 'fait']); }
            champs['Date prévue'] = e.conseillee;
          } else if (st === 'fait' && e.conseillee > today) {
            Object.assign(champs, { 'Statut': 'à faire', 'Fait par': '', 'Fait le': '', 'Date': dateDue, 'Date prévue': e.conseillee, 'Motif': '' }); jr.push([salle, a.titre, 'remise à faire (cochée à tort)']);
          } else if (st === 'fait') {
            // passée et cochée au calendrier : on la laisse faite
          } else {
            if (st !== 'à faire') jr.push([salle, a.titre, 'remise à faire']);
            Object.assign(champs, { 'Statut': 'à faire', 'Motif': '', 'Date prévue': e.conseillee, 'Date': e.conseillee >= today ? e.conseillee : (dCel(l.row[I['Date']]) >= e.conseillee && dCel(l.row[I['Date']]) <= today ? dCel(l.row[I['Date']]) : today) });
          }
          if (set(l, champs) && champs['Date'] && champs['Date'] !== dCel(l.row[I['Date']])) jr.push([salle, a.titre + ' → ' + champs['Date'], 'date']);
        });
        // Tâches Climat du round que l'app ne prévoit plus (semaine retirée par la compression ou la récolte avancée, doublons)
        mien.forEach(function (l) {
          if (principaux.indexOf(l) >= 0 || String(l.row[I['Statut']]) !== 'à faire') return;
          var t = String(l.row[I['Titre']]), prevu = att.some(function (a) { return a.titre === t; });
          set(l, { 'Statut': 'annulée', 'Motif': prevu ? 'doublon (app Climat)' : 'semaine retirée du round par l\'app Climat (récolte ' + r.recolte + ')' });
          jr.push([salle, t, 'annulée']);
        });
        if (!simuler && r.gacp) { try { var ni = ecrireIdx_(salle, r); if (ni) jr.push([salle, r.onglet, 'idx : ' + ni + ' jour(s) réalignés']); } catch (e) { jr.push([salle, r.onglet, 'idx : ' + e.message]); } }
        bilan.push(salle + ' · ' + r.onglet + ' : ' + att.filter(function (a) { return !a.e.remplace; }).length + ' changement(s)');
      });
    });
    if (simuler) return { simulation: true, modifiees: Object.keys(modifiees).map(function (k) { var l = modifiees[k]; return l.row[I['Salle']] + ' · ' + l.row[I['Titre']] + ' · ' + l.row[I['Statut']] + ' · ' + dCel(l.row[I['Date']]); }),
      creees: nouvelles.map(function (x) { return x[I['Salle']] + ' · ' + x[I['Titre']] + ' · ' + x[I['Date']]; }), actions: jr, bilan: bilan };
    Object.keys(modifiees).forEach(function (k) { var l = modifiees[k]; sh.getRange(l.i + 1, 1, 1, h.length).setValues([l.row]); });
    if (nouvelles.length) sh.getRange(sh.getLastRow() + 1, 1, nouvelles.length, h.length).setValues(nouvelles);
    if (jr.length) {
      try {
        var sj = book.getSheetByName('Journal');
        sj.getRange(sj.getLastRow() + 1, 1, 1, 6).setValues([[now, 'app Climat', 'synchro', 'tâche', '', 'Tâches climat : ' + jr.map(function (x) { return x[0].replace('Salle ', 'S') + ' ' + x[1] + ' (' + x[2] + ')'; }).join(' ; ')]]);
      } catch (e) {}
      journal_('calendrier', 'Tâches', '', jr.map(function (x) { return x.join(' · '); }).join(' ; ').slice(0, 4000));
    }
    cache.remove('tachesClimat');
    if (Object.keys(modifiees).length || nouvelles.length) invaliderVues_();
    return { modifiees: Object.keys(modifiees).length, creees: nouvelles.length, actions: jr, bilan: bilan };
  } finally { if (!simuler) cache.remove('syncEnCours'); }
}

// ───────────────────────────── Écran d'une salle ─────────────────────────────
function salle_(salle, ongletVoulu, force) {
  if (CFG.SALLES.indexOf(salle) < 0) throw new Error('Salle inconnue.');
  var plan = majPlan_(false), cal = paramsCalendrier_(), today = aujourdhui_();
  var reg = lireRegistre_(salle, force);
  var regs = reglagesActifs_(salle);
  var res = resumeSalle_(salle, reg, plan, cal, today, regs, lireOnglet_('Rappels'), tachesClimat_());
  res.plan = { version: plan.version, nom: plan.nom };
  res.offsets = { jour: cal.offJour, nuit: cal.offNuit };
  res.rounds = reg.rounds.map(function (r) { return { onglet: r.onglet, start: r.start, recolte: r.recolte }; });
  // Round affiché (par défaut : en cours, sinon le plus récent)
  var r = null;
  if (ongletVoulu) r = reg.rounds.filter(function (x) { return x.onglet === ongletVoulu; })[0] || null;
  if (!r && reg.rounds.length) {
    r = reg.rounds.filter(function (x) { return x.start <= today; }).pop() || reg.rounds[reg.rounds.length - 1];
  }
  res.ongletAffiche = r ? r.onglet : null;
  // Nouveau round GACP : cibles ajustées dans l'app au round précédent (registre sans tableau), à reporter au besoin
  if (r && r.gacp) {
    var prec = reg.rounds.filter(function (x) { return x !== r && !x.table && x.surcharge && x.start < r.start; }).pop();
    if (prec) {
      var rep = {};
      Object.keys(prec.surcharge).forEach(function (s) {
        var t = r.table && r.table[s]; if (!t) return;
        Object.keys(prec.surcharge[s]).forEach(function (k) { if (t[k] !== prec.surcharge[s][k]) (rep[s] = rep[s] || {})[k] = prec.surcharge[s][k]; });
      });
      if (Object.keys(rep).length) res.reprise = { onglet: prec.onglet, semaines: rep };
    }
  }
  res.editable = !!r;
  res.gacp = !!(r && r.gacp);
  if (r) {
    res.semaines = semainesRound_(r, plan, cal, today);
    res.roundAffiche = { onglet: r.onglet, start: r.start, veg: r.veg, flo: r.flo, recolte: r.recolte, floJ1: plusJours_(r.start, r.veg), fin: r.fin };
  } else if (reg.continu) {
    var cv = cible_(null, 'Veg 1', plan);
    res.semaines = [{ semaine: 'Veg 1', courante: true, cible: cv, attendu: attendu_(cv, cal), source: cv.source }];
  }
  if (r) {
    res.changements = suivi_(salle, r, plan, cal, regs, lireOnglet_('Rappels'), tachesClimat_(), today).map(function (e) {
      return { semaine: e.semaine, date: e.date, conseillee: e.conseillee, modifs: e.modifs, confirme: e.fait, passe: e.passe, remplace: e.remplace || null };
    });
    // Comparaison jour par jour jusqu'à aujourd'hui
    var fol = foliaires_(salle, r);
    var fin = r.fin < today ? r.fin : today, jours = [];
    for (var iso = r.start; iso <= fin; iso = plusJours_(iso, 1)) {
      var j = ecartJours_(r.start, iso) + 1, s = semaineConsigne_(r, iso);
      if (!s) break;
      var c = cible_(r, s.label, plan), att = attendu_(c, cal), rg = reglageA_(regs, iso), mes = r.mesures[iso] || null;
      jours.push({ date: iso, jour: j, semaine: s.label, cible: { tj: c.tj, hrj: c.hrj, tn: c.tn, hrn: c.hrn, co2: c.co2, hrnMax: c.hrnMax },
        attendu: att, regle: regVal_(rg), mesure: mes, foliaire: fol[iso] || null, diag: diagnostic_(c, att, rg, mes, fol[iso] || null) });
    }
    res.comparaison = jours.reverse();
    var cpt = {}; jours.forEach(function (x) { cpt[x.diag.code] = (cpt[x.diag.code] || 0) + 1; });
    res.bilan = cpt;
  } else if (reg.continu) {
    var cc = cible_(null, 'Veg 1', plan), at = attendu_(cc, cal);
    var jr = [];
    for (var k = 0; k < 28; k++) {
      var d = plusJours_(today, -k), rg2 = reglageA_(regs, d);
      jr.push({ date: d, semaine: 'Veg 1', cible: cc, attendu: at, regle: regVal_(rg2), mesure: null, diag: diagnostic_(cc, at, rg2, null) });
    }
    res.comparaison = jr;
  }
  res.historique = regs.slice(-60).reverse().map(resumeReglage_);
  var filtre = function (n) { return lireOnglet_(n).filter(function (x) { return x['Salle'] === salle; }).slice(-30).reverse(); };
  res.ir = filtre('Relevés IR');
  res.transitions = filtre('Transition OFF');
  res.observations = filtre('Observations');
  res.annules = lireOnglet_('Réglages').filter(function (x) { return x['Salle'] === salle && x['Statut'] === 'annulé'; }).slice(-20).reverse()
    .map(function (x) { return { id: x['ID'], date: String(x['Date effective']).slice(0, 10), semaine: x['Semaine'], motif: x['Motif annulation'], le: x['Annulé le'] }; });
  res.rapports = rapports_(salle);
  return res;
}

function rapports_(salle) {
  var c = CacheService.getScriptCache(), k = 'rap:' + salle, hit = c.get(k);
  if (hit) return JSON.parse(hit);
  var out = [];
  try {
    var n = salle.replace('Salle ', '');
    var it = DriveApp.getFolderById(CFG.RAPPORTS_FOLDER).searchFiles("title contains 'Salle " + n + "' and trashed = false");
    while (it.hasNext() && out.length < 10) { var f = it.next(); out.push({ nom: f.getName(), url: f.getUrl(), date: f.getLastUpdated().toISOString().slice(0, 10) }); }
    var it2 = DriveApp.getFolderById(CFG.CLIMAT_FOLDER).searchFiles("title contains 'Résumé analyse climat' and trashed = false");
    var res = [];
    while (it2.hasNext()) { var g = it2.next(); res.push({ nom: g.getName(), url: g.getUrl(), date: g.getLastUpdated().toISOString().slice(0, 10) }); }
    res.sort(function (a, b) { return a.nom < b.nom ? 1 : -1; });
    if (res[0]) out.unshift(res[0]);
  } catch (e) {}
  out.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  c.put(k, JSON.stringify(out), 1800);
  return out;
}

// ───────────────────────────── Saisies ─────────────────────────────
function contexte_(salle, iso) {
  if (CFG.SALLES.indexOf(salle) < 0) throw new Error('Salle inconnue.');
  var plan = majPlan_(false), cal = paramsCalendrier_();
  var reg = lireRegistre_(salle, false);
  var sit = situation_(reg, iso, plan);
  var c = sit.vide ? null : cible_(sit.roundObj || null, sit.semaine, plan);
  return { plan: plan, cal: cal, sit: sit, cible: c, attendu: attendu_(c, cal) };
}

function id_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }

function enregistrerReglage_(p) {
  var iso = p.date || aujourdhui_();
  var x = contexte_(p.salle, iso);
  var val = { tj: num_(p.tj), hrj: num_(p.hrj), tn: num_(p.tn), hrn: num_(p.hrn), co2: num_(p.co2), rampe: num_(p.rampe) };
  if ([val.tj, val.hrj, val.tn, val.hrn, val.co2, val.rampe].every(function (n) { return n === null; })) throw new Error('Aucune valeur saisie.');
  if (x.sit.round) { // un plan de rattrapage actif remplace la consigne attendue
    var pa = planActif_(p.salle, x.sit.round), st = pa && pa.etapes.filter(function (e) { return e.date <= iso; }).pop();
    if (st && !st.rejoint) x.attendu = st.val;
  }
  var verif = verifierReglage_(val, x.attendu);
  var semaine = p.semaine || (x.sit.vide ? '' : x.sit.semaine);
  var c = x.cible || {};
  var id = id_(), now = maintenant_();
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    ss_().getSheetByName('Réglages').appendRow([id, now, iso, p.heure || heure_(), p.salle, x.sit.round || (x.sit.continu ? 'continu' : ''), x.sit.phase || '', semaine,
      val.tj, val.hrj, val.tn, val.hrn, val.co2, val.rampe,
      c.tj, c.hrj, c.tn, c.hrn, c.co2, c.rampe,
      x.attendu ? x.attendu.tj : '', x.attendu ? x.attendu.tn : '', c.source || (x.sit.vide ? 'Salle vide' : ''),
      verif.ok === null ? 'sans cible' : verif.ok ? 'conforme' : 'écart', verif.ecarts.join(' ; '), p.note || '', 'Phil', 'actif', '', '',
      '']);
  } finally { lock.releaseLock(); }
  journal_('réglage', p.salle, id, semaine + ' · ' + JSON.stringify(val) + (verif.ecarts.length ? ' · écarts : ' + verif.ecarts.join(' ; ') : ''));
  var registre = null;
  try { registre = ecrireRegleRegistre_(p.salle, iso, val, p.heure || heure_()); } catch (e) { registre = { ok: false, motif: String(e.message || e) }; }
  CacheService.getScriptCache().remove('reg:' + p.salle);
  CacheService.getScriptCache().remove('syncCal'); // le calendrier est mis à jour juste après, en arrière-plan (action sync)
  return { id: id, conformite: verif, registre: registre, calendrier: { differe: true }, semaine: semaine,
    reglage: { id: id, date: iso, heure: p.heure || heure_(), semaine: semaine, round: x.sit.round, val: val } };
}

function enregistrerIR_(p) {
  var iso = p.date || aujourdhui_();
  var x = contexte_(p.salle, iso);
  var t = num_(p.tAir), hr = num_(p.hr);
  var lect = [num_(p.ir1), num_(p.ir2), num_(p.ir3)].filter(function (n) { return n !== null; });
  if (!lect.length) throw new Error('Inscrivez au moins une lecture IR.');
  var moy = lect.reduce(function (a, b) { return a + b; }, 0) / lect.length;
  var dp = ptRosee_(t, hr);
  var marge = dp === null ? null : moy - dp;
  var seuil = x.plan.params.margeRosee || CFG.TOL.MARGE;
  var verdict = marge === null ? 'T air / HR manquantes' : marge >= seuil ? 'OK' : 'RISQUE condensation';
  var id = id_();
  ss_().getSheetByName('Relevés IR').appendRow([id, maintenant_(), iso, p.heure || heure_(), p.salle, x.sit.round || '', x.sit.semaine || '', num_(p.minutes),
    t, hr, num_(p.ir1), num_(p.ir2), num_(p.ir3), arr1_(moy), t === null ? '' : arr1_(t - moy), arr1_(dp), arr1_(marge), verdict, p.note || '', 'Phil', 'actif', '', '']);
  journal_('relevé IR', p.salle, id, 'T feuille ' + arr1_(moy) + ' °C · ' + verdict);
  return { id: id, tFeuille: arr1_(moy), delta: t === null ? null : arr1_(t - moy), ptRosee: arr1_(dp), marge: arr1_(marge), verdict: verdict };
}

function enregistrerTransition_(p) {
  var iso = p.date || aujourdhui_();
  var x = contexte_(p.salle, iso);
  var g = function (k) { return num_(p[k]); };
  var dp0 = ptRosee_(g('t0'), g('hr0')), dp30 = ptRosee_(g('t30'), g('hr30')), dp90 = ptRosee_(g('t90'), g('hr90'));
  var c30 = dp0 !== null && dp30 !== null ? dp0 - dp30 : null, c90 = dp0 !== null && dp90 !== null ? dp0 - dp90 : null;
  var tr = x.plan.transition[x.sit.semaine] || {}, P = x.plan.params;
  var plafond = tr.plafond, cible = tr.chuteCible;
  var vDep = c30 === null ? '—' : c30 >= (P.baisseDp30 || 0.3) ? 'OK' : 'Lent';
  var v90 = c90 === null || cible === null || cible === undefined ? '—' : c90 >= cible - (P.toleranceDp90 || 0.2) ? 'OK' : 'Insuffisant';
  var rhMax = g('hrMax'), mins = g('minutes');
  var vExp = rhMax === null || plafond === null || plafond === undefined ? '—' : rhMax <= plafond ? 'OK' : 'Dépassé' + (mins !== null ? ' (' + mins + ' min)' : '');
  var dpMax = Math.max.apply(null, [dp0, dp30, dp90].filter(function (n) { return n !== null; }).concat([-99]));
  var surf = g('surface');
  var vCond = surf === null || dpMax === -99 ? '—' : surf - dpMax >= (P.margeRosee || 3) ? 'OK' : 'RISQUE';
  var id = id_();
  ss_().getSheetByName('Transition OFF').appendRow([id, maintenant_(), iso, p.salle, x.sit.round || '', x.sit.semaine || '',
    g('t0'), g('hr0'), g('t30'), g('hr30'), g('t90'), g('hr90'), rhMax, mins, surf,
    arr1_(dp0), arr1_(dp30), arr1_(dp90), arr2_(c30), arr2_(c90), plafond === undefined ? '' : plafond, cible === undefined ? '' : cible,
    vDep, v90, vExp, vCond, p.note || '', 'Phil', 'actif', '', '']);
  journal_('transition OFF', p.salle, id, [vDep, v90, vExp, vCond].join(' / '));
  return { id: id, dp: [arr1_(dp0), arr1_(dp30), arr1_(dp90)], chute30: arr2_(c30), chute90: arr2_(c90), plafond: plafond, chuteCible: cible,
    verdicts: { depart: vDep, a90: v90, exposition: vExp, condensation: vCond } };
}

function enregistrerObservation_(p) {
  if (!p.texte) throw new Error('Observation vide.');
  var iso = p.date || aujourdhui_();
  var x = contexte_(p.salle, iso);
  var id = id_();
  ss_().getSheetByName('Observations').appendRow([id, maintenant_(), iso, p.salle, x.sit.round || '', x.sit.semaine || '', p.categorie || 'Général', p.texte, 'Phil', 'actif', '', '']);
  journal_('observation', p.salle, id, String(p.texte).slice(0, 200));
  return { id: id };
}

/** Annulation (jamais d'effacement : traçabilité GACP). */
function annuler_(p) {
  var onglets = { reglage: 'Réglages', ir: 'Relevés IR', transition: 'Transition OFF', observation: 'Observations' };
  var nom = onglets[p.type];
  if (!nom) throw new Error('Type inconnu.');
  if (!p.motif) throw new Error('Le motif d\'annulation est obligatoire.');
  var sh = ss_().getSheetByName(nom), v = sh.getDataRange().getValues(), h = v[0];
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(p.id)) {
      if (v[i][h.indexOf('Statut')] === 'annulé') throw new Error('Déjà annulé.');
      sh.getRange(i + 1, h.indexOf('Statut') + 1).setValue('annulé');
      sh.getRange(i + 1, h.indexOf('Motif annulation') + 1).setValue(p.motif);
      sh.getRange(i + 1, h.indexOf('Annulé le') + 1).setValue(maintenant_());
      journal_('annulation', nom, p.id, p.motif);
      return { id: p.id };
    }
  }
  throw new Error('Entrée introuvable.');
}

function actionRappel_(p) {
  var id = id_();
  ss_().getSheetByName('Rappels').appendRow([id, maintenant_(), p.salle, p.round, p.semaine, p.date, p.action || 'ignoré', p.note || '']);
  journal_('rappel ' + (p.action || 'ignoré'), p.salle, id, p.semaine + ' · ' + (p.note || ''));
  CacheService.getScriptCache().remove('syncCal');
  return { id: id, calendrier: { differe: true } };
}

/** Moyenne des deltas IR par semaine (à reporter dans l'onglet « T feuille nuit » du plan). */
function sommaireIR_() {
  var rows = lireOnglet_('Relevés IR').filter(function (x) { return x['Statut'] !== 'annulé'; });
  var par = {};
  rows.forEach(function (x) {
    var s = x['Semaine'] || '—';
    (par[s] = par[s] || { n: 0, d: 0, f: 0, lectures: [] });
    var d = num_(x['Delta air − feuille (°C)']), f = num_(x['T feuille moy. (°C)']);
    if (d !== null) { par[s].n++; par[s].d += d; }
    if (f !== null) par[s].lectures.push(f);
  });
  return { semaines: SEMAINES.filter(function (s) { return par[s]; }).map(function (s) {
    var o = par[s]; return { semaine: s, n: o.n, deltaMoyen: o.n ? arr1_(o.d / o.n) : null, lectures: o.lectures.slice(-3) };
  }) };
}

// ───────────────────────────── Export GACP ─────────────────────────────
function exporter_(p) {
  var salle = p.salle, onglet = p.onglet || null;
  var regs = lireOnglet_('Réglages').filter(function (x) { return x['Salle'] === salle; });
  var reg = lireRegistre_(salle, false), r = null;
  if (onglet) r = reg.rounds.filter(function (x) { return x.onglet === onglet; })[0] || null;
  if (r) regs = regs.filter(function (x) { return String(x['Round']) === String(r.round); });
  if (!regs.length) throw new Error('Aucun réglage à exporter pour cette sélection.');
  var titre = 'Registre des réglages climat – ' + salle + (r ? ' – Round ' + r.round : ' – ' + aujourdhui_());
  var out = SpreadsheetApp.create(titre);
  var dossier = sousDossierExport_();
  DriveApp.getFileById(out.getId()).moveTo(dossier);
  var sh = out.getSheets()[0];
  sh.setName('Registre');
  var tete = [
    [titre, '', '', '', ''],
    ['Établissement', 'Amaltis Inc.', '', 'Préparé par', 'Philippe Brunelle (chef cultivateur)'],
    ['Salle', salle, '', 'Round', r ? r.round + ' (' + r.onglet + ')' : 'tous'],
    ['Période du round', r ? r.start + ' au ' + r.fin : '—', '', 'Produit le', maintenant_()],
    ['Source des consignes', 'Tableau du registre de culture, sinon Plan_VPD (dernière version)', '', 'Décalage thermostat', 'jour ' + paramsCalendrier_().offJour + ' °C · nuit ' + paramsCalendrier_().offNuit + ' °C'],
    ['Note', 'Les entrées ne sont jamais effacées : une correction est une nouvelle entrée, l\'ancienne est marquée « annulé » avec son motif.', '', '', ''],
    ['', '', '', '', '']
  ];
  sh.getRange(1, 1, tete.length, 5).setValues(tete);
  sh.getRange(1, 1).setFontWeight('bold').setFontSize(13);
  sh.getRange(2, 1, 5, 1).setFontWeight('bold'); sh.getRange(2, 4, 4, 1).setFontWeight('bold');
  var cols = ['Date effective', 'Heure', 'Semaine', 'Phase', 'T jour réglée (°C)', 'HR jour réglée (%)', 'T nuit réglée (°C)', 'HR nuit réglée (%)', 'CO₂ réglé (ppm)', 'Rampe réglée (h)',
    'Cible T jour', 'Cible HR jour', 'Cible T nuit', 'Cible HR nuit', 'Cible CO₂', 'Attendu thermostat T jour', 'Attendu thermostat T nuit', 'Source de la cible',
    'Conformité du réglage', 'Écarts', 'Note', 'Saisi par', 'Horodatage', 'Statut', 'Motif annulation', 'Annulé le', 'Tâche calendrier', 'ID'];
  var data = [cols].concat(regs.map(function (x) { return cols.map(function (k) { var v = x[k]; return v === undefined || v === null ? '' : v; }); }));
  var r0 = tete.length + 1;
  sh.getRange(r0, 1, data.length, cols.length).setValues(data);
  sh.getRange(r0, 1, 1, cols.length).setFontWeight('bold').setBackground('#e6ebf0').setWrap(true);
  sh.getRange(r0, 1, data.length, cols.length).setBorder(true, true, true, true, true, true, '#9aa5b1', SpreadsheetApp.BorderStyle.SOLID);
  sh.setFrozenRows(r0);
  var sig = r0 + data.length + 2;
  sh.getRange(sig, 1, 3, 3).setValues([['Signature', 'Nom', 'Date'], ['Chef cultivateur', 'Philippe Brunelle', ''], ['Responsable qualité', '', '']]);
  sh.getRange(sig, 1, 1, 3).setFontWeight('bold');
  journal_('export', salle, out.getId(), titre + ' · ' + regs.length + ' ligne(s)');
  return { url: out.getUrl(), titre: titre, lignes: regs.length };
}

function sousDossierExport_() {
  var parent = DriveApp.getFolderById(CFG.CLIMAT_FOLDER);
  var it = parent.getFoldersByName(CFG.EXPORT_SUBFOLDER);
  return it.hasNext() ? it.next() : parent.createFolder(CFG.EXPORT_SUBFOLDER);
}

// ───────────────────────────── Journal ─────────────────────────────
function journal_(action, objet, id, details) {
  try { ss_().getSheetByName('Journal').appendRow([maintenant_(), action, objet || '', id || '', details || '']); } catch (e) {}
}

// ═════════════════════════════ Écriture dans le registre de culture ═════════════════════════════
var REG_HEAD = ['Réglé T jour (°C)', 'Réglé HR jour (%)', 'Réglé T nuit (°C)', 'Réglé HR nuit (%)', 'Réglé CO₂ (ppm)', 'Réglé rampe (h)', 'Réglé – heure / par'];
var CONSIGNE_HEAD = ['T jour consigne', 'HR jour consigne', 'VPD min consigne', 'VPD max consigne', 'T nuit consigne', 'HR nuit consigne', 'HR nuit max consigne', 'CO₂ consigne (appliquée)'];
var TABLE_OFF = { tj: 2, hrj: 3, tn: 4, hrn: 5, rampe: 10, co2: 11 };
var CHAMPS = { tj: 'T jour', hrj: 'HR jour', tn: 'T nuit', hrn: 'HR nuit', co2: 'CO₂', rampe: 'Rampe' };

function tab_(nom, entetes) {
  var s = ss_(), sh = s.getSheetByName(nom);
  if (!sh) { sh = s.insertSheet(nom); sh.getRange(1, 1, 1, entetes.length).setValues([entetes]).setFontWeight('bold').setBackground('#e6ebf0'); sh.setFrozenRows(1); }
  return sh;
}

/** Ouvre l'onglet du round en cours (ou nommé) d'un registre, avec repères de colonnes. */
function ctxRound_(salle, onglet) {
  if (salle === CFG.SALLE_MERES) return null;
  var book = SpreadsheetApp.openById(paramsCalendrier_().registres[salle]);
  var tz = book.getSpreadsheetTimeZone();
  var tabs = book.getSheets().filter(function (sh) { return /round/i.test(sh.getName()); }).map(function (sh) {
    var b = sh.getRange('B1:B3').getDisplayValues();
    return { sh: sh, start: dateCellule_(b[0][0], tz), veg: num_(b[1][0]), flo: num_(b[2][0]) };
  }).filter(function (t) { return t.start && t.veg !== null && t.flo !== null; }).sort(function (a, b) { return a.start < b.start ? -1 : 1; });
  var today = aujourdhui_(), t = null;
  if (onglet) t = tabs.filter(function (x) { return x.sh.getName() === onglet; })[0];
  if (!t) t = tabs.filter(function (x) { return x.start <= today; }).pop() || tabs[tabs.length - 1];
  if (!t) throw new Error('Aucun round trouvé dans le registre de ' + salle + '.');
  var sh = t.sh, lastCol = sh.getLastColumn(), lastRow = Math.max(7, sh.getLastRow());
  var v = sh.getRange(1, 1, Math.min(lastRow, 220), lastCol).getValues();
  var H = v[5].map(function (h) { return String(h).replace(/\s+/g, ' ').trim(); });
  var ctx = { book: book, sh: sh, onglet: sh.getName(), round: (sh.getName().match(/(\d+)/) || [, sh.getName()])[1], start: t.start, veg: t.veg, flo: t.flo, v: v, H: H, lastCol: lastCol };
  ctx.cDay = H.indexOf('Day');
  ctx.cObs = H.indexOf('Observations / écarts');
  ctx.cCons = CONSIGNE_HEAD.map(function (n) { return H.indexOf(n); });
  ctx.tableCol = -1;
  for (var j = 20; j < lastCol; j++) if (String(v[4][j]).trim() === 'Semaine' && String(v[4][j + 1]).trim() === 'Phase') { ctx.tableCol = j; break; }
  ctx.cReg = H.indexOf(REG_HEAD[0]);
  return ctx;
}

/** Ligne (1-based) du registre pour une date, ou -1 si hors du round. */
function ligneDuJour_(ctx, iso) {
  var j = ecartJours_(ctx.start, iso) + 1;
  if (j < 1 || ctx.cDay < 0) return -1;
  for (var r = 6; r < ctx.v.length; r++) if (num_(ctx.v[r][ctx.cDay]) === j) return r + 1;
  return -1;
}

/** Fige les consignes des jours passés (formules → valeurs) pour que l'historique ne soit pas réécrit. */
function figerPasses_(ctx) {
  var cols = ctx.cCons.filter(function (c) { return c >= 0; });
  if (!cols.length) return 0;
  var hier = plusJours_(aujourdhui_(), -1), fin = ligneDuJour_(ctx, hier);
  if (fin < 0) { // le round a peut-être commencé aujourd'hui, ou il est terminé
    var j = ecartJours_(ctx.start, hier) + 1;
    if (j < 1) return 0;
    fin = 0; for (var r = 6; r < ctx.v.length; r++) if (num_(ctx.v[r][ctx.cDay]) !== null) fin = r + 1;
  }
  if (fin < 7) return 0;
  var c0 = Math.min.apply(null, cols), c1 = Math.max.apply(null, cols);
  var rg = ctx.sh.getRange(7, c0 + 1, fin - 6, c1 - c0 + 1);
  var f = rg.getFormulas(), vals = rg.getValues(), n = 0;
  f.forEach(function (row) { row.forEach(function (x) { if (x) n++; }); });
  if (n) rg.setValues(vals);
  return n;
}

/** Crée au besoin le bloc « Réglé automate » à droite du registre ; renvoie sa 1re colonne (1-based). */
function blocRegle_(ctx) {
  if (ctx.cReg >= 0) return ctx.cReg + 1;
  var last = 0;
  ctx.v[5].forEach(function (x, i) { if (String(x).trim() !== '') last = i; });
  if (ctx.tableCol >= 0) last = Math.max(last, ctx.tableCol + 12);
  var col = last + 3; // une colonne vide de séparation
  var need = col + REG_HEAD.length - 1;
  if (ctx.sh.getMaxColumns() < need) ctx.sh.insertColumnsAfter(ctx.sh.getMaxColumns(), need - ctx.sh.getMaxColumns());
  ctx.sh.getRange(5, col).setValue('Réglé automate — saisi dans l\'app Climat (valeurs entrées au panneau)').setFontWeight('bold');
  ctx.sh.getRange(6, col, 1, REG_HEAD.length).setValues([REG_HEAD]).setFontWeight('bold').setBackground('#dcecf2').setWrap(true);
  ctx.cReg = col - 1;
  return col;
}

function ajouterObservation_(ctx, iso, texte) {
  if (ctx.cObs < 0) return false;
  var row = ligneDuJour_(ctx, iso);
  if (row < 0) return false;
  var cell = ctx.sh.getRange(row, ctx.cObs + 1), cur = String(cell.getValue() || '').trim();
  cell.setValue(cur ? cur + ' · ' + texte : texte);
  return true;
}

function ecrireRegleRegistre_(salle, iso, val, heure) {
  var ctx = ctxRound_(salle);
  if (!ctx) return { ok: false, motif: 'Salle 2 : pas de registre par round' };
  var row = ligneDuJour_(ctx, iso);
  if (row < 0) return { ok: false, motif: 'date hors du round ' + ctx.onglet };
  var col = blocRegle_(ctx);
  var ex = String(ctx.sh.getRange(row, col + 6).getValue() || '');
  var trace = heure + ' · Phil' + (ex ? ' (remplace ' + ex + ')' : '');
  ctx.sh.getRange(row, col, 1, 7).setValues([[val.tj, val.hrj, val.tn, val.hrn, val.co2, val.rampe, trace]]
    .map(function (r) { return r.map(function (x) { return x === null || x === undefined ? '' : x; }); }));
  return { ok: true, onglet: ctx.onglet, ligne: row };
}

// ───────────── Modifier les cibles (tableau de consignes du registre) ─────────────
function modifierCible_(p) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ctx = ctxRound_(p.salle, p.onglet);
    if (!ctx) throw new Error('Salle des mères : cibles non modifiables.');
    if (ctx.tableCol < 0) return modifierSurcharge_(p, ctx);
    var semaines = (p.semaines || []).filter(function (s) { return SEMAINES.indexOf(s) >= 0; });
    if (!semaines.length) throw new Error('Aucune semaine choisie.');
    var champs = Object.keys(p.valeurs || {}).filter(function (k) { return TABLE_OFF[k] !== undefined && num_(p.valeurs[k]) !== null; });
    if (!champs.length) throw new Error('Aucune valeur à modifier.');
    var figes = figerPasses_(ctx);
    var modifs = [], j = ctx.tableCol;
    semaines.forEach(function (s) {
      for (var r = 4; r < Math.min(ctx.v.length, 30); r++) {
        if (String(ctx.v[r][j]).trim() !== s) continue;
        champs.forEach(function (k) {
          var anc = num_(ctx.v[r][j + TABLE_OFF[k]]), nouv = num_(p.valeurs[k]);
          if (p.mode === 'decaler') nouv = anc === null ? null : arr1_(anc + num_(p.valeurs[k]));
          if (nouv === null || anc === nouv) return;
          ctx.sh.getRange(r + 1, j + TABLE_OFF[k] + 1).setValue(nouv);
          modifs.push({ semaine: s, champ: k, de: anc, a: nouv });
        });
      }
    });
    if (!modifs.length) return { modifs: [], figes: figes };
    var today = aujourdhui_(), now = maintenant_();
    var txt = 'Cible modifiée (app Climat) : ' + resumeModifs_(modifs) + (p.motif ? ' — ' + p.motif : '');
    ajouterObservation_(ctx, today, txt);
    var sh = tab_('Modifs cibles', ['ID', 'Horodatage', 'Salle', 'Round', 'Semaine', 'Champ', 'Ancienne valeur', 'Nouvelle valeur', 'Motif', 'Par']);
    var id = id_();
    sh.getRange(sh.getLastRow() + 1, 1, modifs.length, 10).setValues(modifs.map(function (m) { return [id, now, p.salle, ctx.round, m.semaine, CHAMPS[m.champ], m.de, m.a, p.motif || '', 'Phil']; }));
    journal_('cible', p.salle, id, txt + (figes ? ' · ' + figes + ' consigne(s) passée(s) figée(s)' : ''));
    CacheService.getScriptCache().remove('reg:' + p.salle);
    return { modifs: modifs, figes: figes, id: id };
  } finally { lock.releaseLock(); apresCible_(p.salle); }
}

function apresCible_(salle) { CacheService.getScriptCache().remove('syncCal'); } // calendrier mis à jour en arrière-plan (action sync)

/** Registre sans tableau (ancien format) : la cible ajustée est gardée dans l'app, onglet « Cibles ajustées ». */
function modifierSurcharge_(p, ctx) {
  var plan = majPlan_(false), reg = lireRegistre_(p.salle, true);
  var r = reg.rounds.filter(function (x) { return x.onglet === ctx.onglet; })[0];
  if (!r) throw new Error('Round introuvable : ' + ctx.onglet);
  var semaines = (p.semaines || []).filter(function (s) { return SEMAINES.indexOf(s) >= 0; });
  var champs = Object.keys(p.valeurs || {}).filter(function (k) { return TABLE_OFF[k] !== undefined && num_(p.valeurs[k]) !== null; });
  if (!semaines.length || !champs.length) throw new Error('Aucune valeur à modifier.');
  var modifs = [];
  semaines.forEach(function (s) {
    var c = cible_(r, s, plan); if (!c) return;
    champs.forEach(function (k) {
      var anc = c[k], nouv = num_(p.valeurs[k]);
      if (p.mode === 'decaler') nouv = anc === null || anc === undefined ? null : arr1_(anc + nouv);
      if (nouv === null || anc === nouv) return;
      modifs.push({ semaine: s, champ: k, de: anc, a: nouv });
    });
  });
  if (!modifs.length) return { modifs: [], figes: 0 };
  var sh = tab_('Cibles ajustées', SURCH_HEAD), id = id_(), now = maintenant_();
  sh.getRange(sh.getLastRow() + 1, 1, modifs.length, SURCH_HEAD.length).setValues(modifs.map(function (m) {
    return [id, now, p.salle, r.round, r.onglet, m.semaine, m.champ, m.a, m.de, p.motif || '', 'Phil']; }));
  var sh2 = tab_('Modifs cibles', ['ID', 'Horodatage', 'Salle', 'Round', 'Semaine', 'Champ', 'Ancienne valeur', 'Nouvelle valeur', 'Motif', 'Par']);
  sh2.getRange(sh2.getLastRow() + 1, 1, modifs.length, 10).setValues(modifs.map(function (m) { return [id, now, p.salle, r.round, m.semaine, CHAMPS[m.champ], m.de, m.a, p.motif || '', 'Phil']; }));
  journal_('cible', p.salle, id, 'Cible ajustée (registre sans tableau) : ' + resumeModifs_(modifs) + (p.motif ? ' — ' + p.motif : ''));
  CacheService.getScriptCache().remove('reg:' + p.salle);
  return { modifs: modifs, figes: 0, id: id, dansApp: true };
}

function resumeModifs_(modifs) {
  var par = {};
  modifs.forEach(function (m) { var k = CHAMPS[m.champ] + ' ' + m.de + '→' + m.a; (par[k] = par[k] || []).push(m.semaine); });
  return Object.keys(par).map(function (k) { return k + ' (' + par[k].join(', ') + ')'; }).join(' ; ');
}

// ───────────── Assistant de descente (récolte avancée ou reportée) ─────────────
function cloneRound_(r, flo) {
  var o = JSON.parse(JSON.stringify(r));
  o.flo = flo; o.floC = null; fixerRecolte_(o);
  return o;
}

/** Plan de rattrapage, jours ouvrables seulement : chaque jour, on se rapproche de la consigne
 *  attendue d'au plus maxT °C et maxHR points d'HR ; CO₂ et rampe suivent directement. */
function rattrapage_(r2, plan, cal, depuis, depart, maxT, maxHR) {
  var etapes = [], cur = JSON.parse(JSON.stringify(depart));
  var vers = function (a, b, m) { if (a === null || a === undefined) return b; if (b === null || b === undefined) return a; var d = b - a; return Math.abs(d) <= m ? b : arr1_(a + (d > 0 ? m : -m)); };
  for (var iso = depuis; iso <= r2.fin; iso = plusJours_(iso, 1)) {
    var dw = jourSemaine_(iso);
    if (dw === 0 || dw === 6) continue;
    var s = semaineConsigne_(r2, iso);
    if (!s) break;
    var att = attendu_(cible_(r2, s.label, plan), cal);
    var nxt = { tj: vers(cur.tj, att.tj, maxT), tn: vers(cur.tn, att.tn, maxT), hrj: vers(cur.hrj, att.hrj, maxHR), hrn: vers(cur.hrn, att.hrn, maxHR), co2: att.co2, rampe: att.rampe };
    var change = ['tj', 'tn', 'hrj', 'hrn', 'co2', 'rampe'].some(function (k) { return nxt[k] !== cur[k]; });
    var rejoint = ['tj', 'tn', 'hrj', 'hrn'].every(function (k) { return nxt[k] === att[k]; });
    if (change) etapes.push({ date: iso, semaine: s.label, val: nxt, attendu: att, rejoint: rejoint });
    cur = nxt;
    if (rejoint) break; // consigne rattrapée : la suite du calendrier normal prend le relais
  }
  return etapes;
}

function descente_(p, appliquer) {
  var plan = majPlan_(false), cal = paramsCalendrier_(), today = aujourdhui_();
  var reg = lireRegistre_(p.salle, true);
  var r = reg.rounds.filter(function (x) { return x.start <= today; }).pop();
  if (!r) throw new Error('Aucun round en cours pour ' + p.salle + '.');
  var flo = num_(p.flo);
  if (flo === null || flo < 42 || flo > 77) throw new Error('Nombre de jours de FLO invalide (42 à 77).');
  var r2 = cloneRound_(r, flo);
  var jour = ecartJours_(r.start, today) + 1;
  if (jour > r.veg + flo) throw new Error('Avec ' + flo + ' j de FLO, la récolte serait déjà passée.');
  var s1 = semaineConsigne_(r, today), s2 = semaineConsigne_(r2, today);
  var regs = reglagesActifs_(p.salle), last = regs.length ? regVal_(regs[regs.length - 1]) : null;
  var depart = last || attendu_(cible_(r, s1 ? s1.label : 'Veg 1', plan), cal);
  var maxT = num_(p.maxT) || 1, maxHR = num_(p.maxHR) || 3;
  var ancien = changements_(r, plan).filter(function (e) { return !e.sansChangement; });
  var nouveau = changements_(r2, plan).filter(function (e) { return !e.sansChangement; });
  var etapes = rattrapage_(r2, plan, cal, today, depart, maxT, maxHR);
  var out = { salle: p.salle, onglet: r.onglet, ancienFlo: r.flo, flo: flo, ancienneRecolte: r.recolte, recolte: r2.recolte,
    semaineAvant: s1 && s1.label, semaineApres: s2 && s2.label, depart: depart, departSource: last ? 'dernier réglage inscrit' : 'consigne attendue avant le changement',
    ancien: ancien, nouveau: nouveau, etapes: etapes, maxT: maxT, maxHR: maxHR };
  if (!appliquer) return out;
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ctx = ctxRound_(p.salle, r.onglet);
    var figes = figerPasses_(ctx);
    ctx.sh.getRange('B3').setValue(flo);
    var txt = 'FLO ' + r.flo + '→' + flo + ' j (récolte ' + r.recolte + ' → ' + r2.recolte + ') ; descente ajustée, ' + etapes.length + ' étape(s) de réglage (app Climat)' + (p.motif ? ' — ' + p.motif : '');
    ajouterObservation_(ctx, today, txt);
    var id = id_();
    if (etapes.some(function (e) { return !e.rejoint; })) { // plan seulement s'il y a vraiment un rattrapage progressif
      var sh = tab_('Plans', ['ID', 'Horodatage', 'Salle', 'Round', 'Ancien FLO', 'Nouveau FLO', 'Récolte', 'Étapes (JSON)', 'Statut', 'Motif']);
      sh.appendRow([id, maintenant_(), p.salle, r.round, r.flo, flo, r2.recolte, JSON.stringify(etapes), 'actif', p.motif || '']);
    } else out.sansPlan = true;
    journal_('descente', p.salle, id, txt + (figes ? ' · ' + figes + ' consigne(s) passée(s) figée(s)' : ''));
    var c = CacheService.getScriptCache(); c.remove('reg:' + p.salle); c.remove('tachesClimat');
    out.applique = true; out.id = id;
    return out;
  } finally { lock.releaseLock(); if (appliquer) apresCible_(p.salle); }
}

/** Plan de rattrapage actif d'une salle (dernier plan « actif » du round en cours). */
function planActif_(salle, round) {
  var s = ss_().getSheetByName('Plans');
  if (!s || s.getLastRow() < 2) return null;
  var v = s.getRange(2, 1, s.getLastRow() - 1, 10).getValues();
  for (var i = v.length - 1; i >= 0; i--) {
    if (v[i][2] === salle && String(v[i][3]) === String(round) && v[i][8] === 'actif') {
      var et = []; try { et = JSON.parse(v[i][7]); } catch (e) {}
      if (!et.length || et[et.length - 1].date < plusJours_(aujourdhui_(), -3)) return null;
      if (et.every(function (e) { return e.rejoint; })) return null; // aucun vrai rattrapage : la consigne normale suffit
      return { id: v[i][0], le: v[i][1] instanceof Date ? Utilities.formatDate(v[i][1], CFG.TZ, 'yyyy-MM-dd HH:mm') : String(v[i][1]), ancienFlo: v[i][4], flo: v[i][5], etapes: et };
    }
  }
  return null;
}

/** Historique d'une salle : réglages, modifications de cibles, descentes. */
function historique_(salle) {
  var out = [];
  reglagesActifs_(salle).slice(-80).forEach(function (x) { out.push({ type: 'réglage', quand: x['Date effective'] + ' ' + (x['Heure'] || ''), semaine: x['Semaine'], val: regVal_(x), conf: x['Conformité du réglage'], ecarts: x['Écarts'], note: x['Note'], id: x['ID'] }); });
  var mc = ss_().getSheetByName('Modifs cibles');
  if (mc && mc.getLastRow() > 1) mc.getRange(2, 1, mc.getLastRow() - 1, 9).getValues().forEach(function (r) {
    if (r[2] !== salle) return;
    out.push({ type: 'cible', quand: r[1] instanceof Date ? Utilities.formatDate(r[1], CFG.TZ, 'yyyy-MM-dd HH:mm') : String(r[1]), semaine: r[4], champ: r[5], de: r[6], a: r[7], motif: r[8] });
  });
  var pl = ss_().getSheetByName('Plans');
  if (pl && pl.getLastRow() > 1) pl.getRange(2, 1, pl.getLastRow() - 1, 10).getValues().forEach(function (r) {
    if (r[2] !== salle) return;
    out.push({ type: 'descente', quand: r[1] instanceof Date ? Utilities.formatDate(r[1], CFG.TZ, 'yyyy-MM-dd HH:mm') : String(r[1]), de: r[4], a: r[5], recolte: r[6] instanceof Date ? Utilities.formatDate(r[6], CFG.TZ, 'yyyy-MM-dd') : String(r[6]), motif: r[9] });
  });
  out.sort(function (a, b) { return a.quand < b.quand ? 1 : -1; });
  return { items: out.slice(0, 120) };
}

/** Tableau des 12 semaines d'un round avec dates et source. */
function semainesRound_(r, plan, cal, today) {
  var ch = changements_(r, plan), out = [];
  SEMAINES.forEach(function (s) {
    var e = ch.filter(function (x) { return x.semaine === s; })[0];
    var c = cible_(r, s, plan);
    var idx = ch.indexOf(e), nx = e ? ch[idx + 1] : null, fin = e ? (nx ? plusJours_(nx.conseillee, -1) : r.fin) : null;
    out.push({ semaine: s, debut: e ? e.date : null, conseillee: e ? e.conseillee : null, fin: fin, absente: !e,
      courante: !!(e && e.conseillee <= today && fin >= today), cible: { tj: c.tj, hrj: c.hrj, tn: c.tn, hrn: c.hrn, co2: c.co2, rampe: c.rampe, vpd: c.vpd, vpdMin: c.vpdMin, vpdMax: c.vpdMax, hrnMax: c.hrnMax, dif: c.dif },
      attendu: attendu_(c, cal), divergences: c.divergences, source: c.source });
  });
  return out;
}
