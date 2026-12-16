/**
 * MEZA APPAREL — Sistem Operasional
 * Backend Google Apps Script (Code.gs)
 *
 * Data disimpan di Google Sheets (spreadsheet tempat script ini dipasang).
 * Satu sheet per koleksi (order, hpp, masuk, keluar, kas, rab, dst.).
 * JANGAN mengubah isi sheet secara manual kecuali Anda paham strukturnya:
 * kolom A = koleksi, B = id, C = data (JSON), D = waktu ubah.
 *
 * Cara pasang: lihat langkah-langkah di pesan pengantar file ini.
 */

// Opsional: isi email Owner (pemilik sistem). Jika dikosongkan, Owner = pemilik file spreadsheet.
const OWNER_EMAIL = '';

// Batas aman jumlah baris Activity Log sebelum baris terlama dipangkas.
const LOG_MAX_ROWS = 4000;
const LOG_TRIM_ROWS = 1500;

// Batas karakter per sel Google Sheets adalah 50.000.
const MAX_JSON = 49000;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('MEZA APPAREL — Sistem Operasional')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ===================== Identitas ===================== */

function ownerEmail_() {
  if (OWNER_EMAIL) return String(OWNER_EMAIL).toLowerCase();
  const o = SpreadsheetApp.getActive().getOwner();
  return o ? String(o.getEmail()).toLowerCase() : '';
}

function who_() {
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!email) {
    throw new Error(
      'Akun Google Anda tidak terdeteksi. Pastikan web app di-deploy dengan ' +
      '"Execute as: User accessing the web app" dan akses "Anyone with Google account".'
    );
  }
  return { email: email, owner: email === ownerEmail_() };
}

function api_whoami() {
  return who_();
}

/* ===================== Penyimpanan ===================== */

function sheetFor_(coll) {
  const isUser = String(coll).indexOf('data/users/') === 0;
  const name = isUser ? '_users' : String(coll).replace(/[\[\]\*\/\\\?:]/g, '_').slice(0, 90);
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange('A:D').setNumberFormat('@'); // paksa teks agar id/JSON tidak diubah jadi tanggal/angka
    sh.appendRow(['coll', 'id', 'json', 'updated']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Koleksi pribadi (data/users/<email>) hanya boleh diakses oleh pemiliknya.
function guard_(coll, email) {
  if (String(coll).indexOf('data/users/') === 0 && coll !== 'data/users/' + email) {
    throw new Error('Akses ditolak.');
  }
}

function version_() {
  return Number(PropertiesService.getScriptProperties().getProperty('ver') || 0);
}

function bump_() {
  const p = PropertiesService.getScriptProperties();
  const v = Number(p.getProperty('ver') || 0) + 1;
  p.setProperty('ver', String(v));
  return v;
}

function api_version() {
  who_();
  return version_();
}

// names: daftar nama koleksi. Hasil: { nama: [[id, json], ...] }
function api_load(names) {
  const w = who_();
  const out = {};
  (names || []).forEach(function (coll) {
    guard_(coll, w.email);
    const sh = sheetFor_(coll);
    const n = sh.getLastRow();
    const rows = n > 1 ? sh.getRange(2, 1, n - 1, 3).getValues() : [];
    out[coll] = rows
      .filter(function (r) { return r[0] === coll && r[1] !== ''; })
      .map(function (r) { return [String(r[1]), String(r[2])]; });
  });
  return out;
}

function findRow_(sh, coll, id) {
  const n = sh.getLastRow();
  if (n < 2) return -1;
  const keys = sh.getRange(2, 1, n - 1, 2).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (keys[i][0] === coll && keys[i][1] === id) return i + 2;
  }
  return -1;
}

function api_set(coll, id, json) {
  const w = who_();
  guard_(coll, w.email);
  coll = String(coll);
  id = String(id);
  json = String(json);
  if (json.length > MAX_JSON) throw new Error('Data terlalu besar untuk disimpan (maks. ' + MAX_JSON + ' karakter).');
  JSON.parse(json); // pastikan JSON valid
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = sheetFor_(coll);
    const now = new Date().toISOString();
    const row = findRow_(sh, coll, id);
    if (row > 0) {
      sh.getRange(row, 3, 1, 2).setValues([[json, now]]);
    } else {
      sh.appendRow([coll, id, json, now]);
      if (coll === 'log' && sh.getLastRow() > LOG_MAX_ROWS) sh.deleteRows(2, LOG_TRIM_ROWS);
    }
    return bump_();
  } finally {
    lock.releaseLock();
  }
}

function api_delete(coll, id) {
  const w = who_();
  guard_(coll, w.email);
  coll = String(coll);
  id = String(id);
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = sheetFor_(coll);
    const row = findRow_(sh, coll, id);
    if (row > 0) sh.deleteRow(row);
    return bump_();
  } finally {
    lock.releaseLock();
  }
}
