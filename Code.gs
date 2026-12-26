/** Visages Réels / IA — récepteur Google Apps Script
 * Crée automatiquement deux onglets : Participants et Detail.
 * Déployer comme application Web, exécuter en tant que propriétaire.
 */
const SPREADSHEET_ID = ''; // Laisser vide si le script est lié au Google Sheet.

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (payload.secret !== getSecret_()) throw new Error('Accès refusé');
    const participants = Array.isArray(payload.participants) ? payload.participants : [payload.participant].filter(Boolean);
    if (!participants.length) throw new Error('Aucun participant reçu');
    const ss = SPREADSHEET_ID
      ? SpreadsheetApp.openById(SPREADSHEET_ID)
      : SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) throw new Error('Associez ce script à un Google Sheet ou renseignez SPREADSHEET_ID.');
    const pSheet = getSheet_(ss, 'Participants');
    const dSheet = getSheet_(ss, 'Detail');
    participants.forEach(p => saveParticipant_(pSheet, dSheet, p));
    return json_({ ok: true, received: participants.length });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function getSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('FORM_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('FORM_SECRET', secret);
    console.log('FORM_SECRET (à copier dans experience.html) : ' + secret);
  }
  return secret;
}

function getSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function saveParticipant_(pSheet, dSheet, p) {
  if (!p || !p.id || !Array.isArray(p.essais)) throw new Error('Données participant invalides');
  const summary = flatten_(p);
  upsert_(pSheet, summary);
  // Remplace les anciennes lignes de détail de ce code pour éviter les doublons en cas de renvoi.
  if (dSheet.getLastRow() > 1) {
    const ids = dSheet.getRange(2, 1, dSheet.getLastRow() - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]) === String(p.id)) dSheet.deleteRow(i + 2);
    }
  }
  const detail = p.essais.map(x => ({ id: p.id, ...x }));
  appendObjects_(dSheet, detail);
}

function flatten_(p) {
  const out = { id: p.id, date: p.date || '', age: p.age || '', genre: p.genre || '', soupcon_IA: p.soupcon || '', remarque: p.remarque || '' };
  const emotions = ['joie', 'tristesse', 'colere'];
  const types = ['R', 'IA'];
  const mean = a => a.length ? a.reduce((s, v) => s + Number(v), 0) / a.length : '';
  const cells = (t, e) => p.essais.filter(x => x.type === t && x.emotion === e);
  [['INT','intensite'],['REA','realisme'],['REC','correct']].forEach(([prefix, field]) => {
    types.forEach(t => emotions.forEach(e => out[`${prefix}_${t}_${e}`] = mean(cells(t,e).map(x => x[field]).filter(v => v !== undefined && v !== null && v !== ''))));
  });
  types.forEach(t => {
    out['INT_' + t] = mean(emotions.map(e => out[`INT_${t}_${e}`]).filter(v => v !== ''));
    out['REA_' + t] = mean(emotions.map(e => out[`REA_${t}_${e}`]).filter(v => v !== ''));
  });
  let xy=0, xx=0, yy=0;
  p.essais.forEach(x => {
    const r = Number(x.realisme), intensity = Number(x.intensite);
    const mr = Number(out[`REA_${x.type}_${x.emotion}`]), mi = Number(out[`INT_${x.type}_${x.emotion}`]);
    if ([r,intensity,mr,mi].every(Number.isFinite)) { const a=r-mr,b=intensity-mi; xy+=a*b;xx+=a*a;yy+=b*b; }
  });
  const corr = xx && yy ? xy / Math.sqrt(xx*yy) : '';
  out.r_realisme_intensite = corr;
  out.z_fisher = corr === '' ? '' : Math.atanh(Math.max(-.999, Math.min(.999, corr)));
  return out;
}

function upsert_(sheet, obj) {
  const headers = Object.keys(obj);
  ensureHeaders_(sheet, headers);
  const allHeaders = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const row = allHeaders.map(h => obj[h] === undefined ? '' : obj[h]);
  const last = sheet.getLastRow();
  if (last > 1) {
    const ids = sheet.getRange(2,1,last-1,1).getValues();
    const index = ids.findIndex(r => String(r[0]) === String(obj.id));
    if (index >= 0) { sheet.getRange(index+2,1,1,row.length).setValues([row]); return; }
  }
  sheet.appendRow(row);
}

function appendObjects_(sheet, objects) {
  if (!objects.length) return;
  const headers = [...new Set(objects.flatMap(o => Object.keys(o)))];
  ensureHeaders_(sheet, headers);
  const allHeaders = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const rows = objects.map(o => allHeaders.map(h => o[h] === undefined ? '' : o[h]));
  sheet.getRange(sheet.getLastRow()+1,1,rows.length,allHeaders.length).setValues(rows);
}

function ensureHeaders_(sheet, headers) {
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    const existing = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    const missing = headers.filter(h => !existing.includes(h));
    if (missing.length) sheet.getRange(1,existing.length+1,1,missing.length).setValues([missing]);
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
