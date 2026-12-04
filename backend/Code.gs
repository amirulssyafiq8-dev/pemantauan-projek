/**
 * Pantau Petaling — backend borang kemas kini PJ.
 * Pasang: Google Sheet > Extensions > Apps Script > tampal fail ini > jalankan setup() sekali
 * > Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */

const TAB_KEMASKINI = 'Kemaskini';
const TAB_PJ = 'PJ';
const FOLDER_NAME = 'Gambar Pantau Petaling';
const SENARAI_PJ = ['Lin', 'Aifaa', 'Hafiz', 'Elyana', 'Azim', 'Yana'];
const STATUS_SAH = ['BM', 'DP', 'SS', 'BATAL'];
const MAX_GAMBAR = 3;
const MAX_SAIZ_GAMBAR = 3 * 1024 * 1024; // 3 MB selepas mampatan

/** Jalankan sekali: cipta tab, tajuk lajur, PIN rawak untuk setiap PJ, dan folder gambar. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let k = ss.getSheetByName(TAB_KEMASKINI) || ss.insertSheet(TAB_KEMASKINI);
  if (k.getLastRow() === 0) {
    k.appendRow(['Masa', 'PJ', 'ID Projek', 'Status', 'Kemajuan (%)', 'Jangka Siap', 'Catatan', 'ID Gambar']);
    k.setFrozenRows(1);
  }
  let p = ss.getSheetByName(TAB_PJ) || ss.insertSheet(TAB_PJ);
  if (p.getLastRow() === 0) {
    p.appendRow(['PJ', 'PIN']);
    SENARAI_PJ.forEach((nama) => p.appendRow([nama, String(Math.floor(1000 + Math.random() * 9000))]));
    p.getRange('B:B').setNumberFormat('@');
    p.setFrozenRows(1);
  }
  folder_();
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Helaian1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(def);
  Logger.log('Siap. PIN PJ ada dalam tab "%s".', TAB_PJ);
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* dicipta semula di bawah */ } }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function semakPin_(pj, pin) {
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB_PJ).getDataRange().getValues();
  return rows.slice(1).some((r) => String(r[0]).trim() === pj && String(r[1]).trim() === String(pin).trim());
}

/** GET ?action=list → semua kemas kini (tanpa PIN). */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'list';
  if (action !== 'list') return json_({ ok: false, ralat: 'Tindakan tidak dikenali' });
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB_KEMASKINI);
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues() : [];
  const out = rows.map((r) => ({
    t: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    pj: r[1], id: r[2], st: r[3], pct: r[4] === '' ? null : Number(r[4]),
    siap: r[5] instanceof Date ? Utilities.formatDate(r[5], 'Asia/Kuala_Lumpur', 'yyyy-MM-dd') : String(r[5] || ''),
    nota: r[6], img: String(r[7] || '').split(',').filter(String),
  }));
  return json_({ ok: true, kemaskini: out });
}

/** POST (text/plain JSON): {action:'login'|'hantar', pj, pin, ...} */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, ralat: 'Data tidak sah' }); }
  const pj = String(d.pj || '').trim();
  if (!semakPin_(pj, d.pin)) return json_({ ok: false, ralat: 'Nama PJ atau PIN salah' });
  if (d.action === 'login') return json_({ ok: true });
  if (d.action !== 'hantar') return json_({ ok: false, ralat: 'Tindakan tidak dikenali' });

  const id = String(d.id || '').slice(0, 300);
  const st = String(d.st || '').toUpperCase();
  if (!id) return json_({ ok: false, ralat: 'Pilih projek dahulu' });
  if (STATUS_SAH.indexOf(st) < 0) return json_({ ok: false, ralat: 'Status tidak sah' });
  let pct = d.pct === '' || d.pct == null ? '' : Math.round(Number(d.pct));
  if (pct !== '' && (isNaN(pct) || pct < 0 || pct > 100)) return json_({ ok: false, ralat: 'Kemajuan mesti 0–100' });
  const siap = /^\d{4}-\d{2}-\d{2}$/.test(d.siap || '') ? d.siap : '';
  const nota = String(d.nota || '').slice(0, 500);
  const gambar = Array.isArray(d.gambar) ? d.gambar.slice(0, MAX_GAMBAR) : [];

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const folder = folder_();
    const ids = [];
    gambar.forEach((g, i) => {
      const bytes = Utilities.base64Decode(String(g.data || '').replace(/^data:image\/\w+;base64,/, ''));
      if (!bytes.length || bytes.length > MAX_SAIZ_GAMBAR) return;
      const nama = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyyMMdd-HHmmss') + '_' + pj + '_' + (i + 1) + '.jpg';
      const f = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', nama));
      f.setDescription(id);
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      ids.push(f.getId());
    });
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB_KEMASKINI)
      .appendRow([new Date(), pj, id, st, pct, siap, nota, ids.join(',')]);
    return json_({ ok: true, gambar: ids.length });
  } finally {
    lock.releaseLock();
  }
}
