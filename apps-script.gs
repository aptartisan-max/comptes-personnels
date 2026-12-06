/**
 * Comptes personnels — synchronisation Google Sheets (version sécurisée)
 *
 * À coller dans : ton Google Sheets « Comptes personnels » → Extensions → Apps Script
 * (remplace tout l'ancien code).
 *
 * 1. Code secret : ⚙ Paramètres du projet → Propriétés du script → Ajouter
 *      Propriété : SYNC_KEY     Valeur : un long code aléatoire (30 caractères ou plus)
 *    Sans cette propriété, le script refuse TOUTES les requêtes.
 * 2. Déployer → Gérer les déploiements → ARCHIVER l'ancien déploiement
 *    (son lien a été publié par erreur dans l'historique GitHub),
 *    puis Déployer → Nouveau déploiement → Application Web
 *      Exécuter en tant que : Moi · Qui a accès : Tout le monde
 * 3. Dans l'appli, coller le NOUVEAU lien sous la forme :  https://script.google.com/macros/s/…/exec?k=TON_CODE
 *    Fais-le d'abord sur l'appareil qui a les données les plus à jour.
 *
 * Ne jamais publier ce lien complet (avec ?k=…) dans GitHub ni ailleurs.
 *
 * L'onglet « Données » contient la sauvegarde complète de l'appli (ne pas modifier à la main).
 */

const DATA_SHEET = 'Données';
const CHUNK = 40000; // une cellule Google Sheets accepte au maximum 50 000 caractères

function checkKey_(e) {
  const expected = PropertiesService.getScriptProperties().getProperty('SYNC_KEY');
  const given = e && e.parameter ? e.parameter.k : '';
  if (!expected || expected.length < 20 || given !== expected) throw new Error('accès refusé');
}

// L'appli attend directement ses données (ou null si le tableau est vide).
function doGet(e) {
  try {
    checkKey_(e);
  } catch (err) {
    return json_({ ok: false, error: 'accès refusé' });
  }
  return json_(readData_());
}

function doPost(e) {
  try {
    checkKey_(e);
  } catch (err) {
    return json_({ ok: false, error: 'accès refusé' });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = e.postData.contents;
    const data = JSON.parse(body); // vérifie que c'est bien du JSON valide
    if (!data || !Array.isArray(data.cats) || typeof data.items !== 'object') throw new Error('données invalides');
    writeData_(body);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function readData_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DATA_SHEET);
  if (!sh || sh.getLastRow() === 0) return null;
  const text = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]).join('');
  return text ? JSON.parse(text) : null;
}

function writeData_(text) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(DATA_SHEET) || ss.insertSheet(DATA_SHEET);
  sh.clear();
  const rows = [];
  for (let i = 0; i < text.length; i += CHUNK) rows.push([text.slice(i, i + CHUNK)]);
  // format « texte brut » : Sheets n'interprète pas le contenu comme une formule ou un nombre
  sh.getRange(1, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
