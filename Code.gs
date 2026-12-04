/**
 * ABSENSI & LAPORAN HARIAN — RSI At-Tin Husada Ngawi
 * Backend Google Apps Script (database = Google Sheets, foto = Google Drive)
 *
 * LANGKAH: tempel seluruh isi file ini di Apps Script, jalankan fungsi `setup`
 * satu kali (lihat password admin di Log eksekusi), lalu Deploy > Web app
 * (Execute as: Me, Who has access: Anyone).
 */

var TZ = 'Asia/Jakarta';
var SH_KARYAWAN = 'Karyawan';
var SH_CONFIG = 'Config';
var PFX_ABSEN = 'Absensi_';
var PFX_LAPOR = 'Laporan_';
var KARYAWAN_HDR = ['id', 'nip', 'nama', 'unit', 'username', 'salt', 'hash', 'role', 'aktif', 'wajibGanti', 'createdAt',
  'email', 'hp', 'tempHash', 'tempExp', 'regId'];
var SH_FOTO = 'FotoProfil';
var FOTO_HDR = ['userId', 'foto', 'updatedAt'];
var SH_RESET = 'ResetReq';
var RESET_HDR = ['id', 'userId', 'username', 'nama', 'unit', 'createdAt', 'status'];
var MAX_FOTO_PROFIL = 45000;     // karakter base64 (foto profil 160px ~ 8-12 KB)
var API_VERSION = 20;             // dinaikkan tiap ada aksi baru; dipakai aplikasi untuk mendeteksi backend lama
var TEMP_PW_MENIT_EMAIL = 60;
var TEMP_PW_MENIT_ADMIN = 24 * 60;
var ABSEN_HDR = ['id', 'tanggal', 'userId', 'nama', 'unit', 'shift', 'jamMasuk', 'jamPulang', 'tglPulang',
  'fotoMasuk', 'fotoPulang', 'latMasuk', 'lngMasuk', 'latPulang', 'lngPulang', 'jarakMasuk', 'jarakPulang',
  'flag', 'serverMasuk', 'serverPulang', 'catatan', 'pulangId', 'noteMasuk', 'notePulang'];
var ABSEN_COLS_OK = {};          // sheet absen yang kolomnya sudah dipastikan lengkap (per eksekusi)
var LAPOR_HDR = ['id', 'tanggal', 'userId', 'nama', 'isi', 'updatedAt', 'shift'];   // laporan per tanggal + shift (shift kosong = laporan lama)
var LAPOR_HARI = 7;              // laporan boleh diisi/diubah sampai 7 hari ke belakang
var SHIFTS = ['P', 'S', 'D', 'M', 'R', 'L'];   // P=Pagi, S=Siang, D=Middle, M=Malam, R=Lembur, L=Libur (lama, hanya koreksi)
var SHIFTS_PICK = ['P', 'S', 'D', 'M', 'R'];
var SH_UNIT = 'Unit';
var PFX_JADWAL = 'Jadwal_';
var JADWAL_HDR = ['userId', 'tanggal', 'shift', 'area'];   // rencana shift per orang per tanggal (P/S/D/M/R/L)
var UNIT_HDR = ['nama'];
var SH_AREA = 'Area';
var AREA_HDR = ['nama'];
var FLAG_CEK = ['LOKASI_JAUH', 'GPS_GAGAL', 'JAM_BEDA', 'JADWAL_L', 'GPS_CURIGA'];
var SESSION_HOURS = 12;
var SESSION_HOURS_REMEMBER = 24 * 30;
var MAX_FOTO_B64 = 450000;       // ~330 KB, foto dari aplikasi sudah dikompres (~40 KB)
var DEFAULT_RADIUS = 500;        // meter, longgar
var JAM_BEDA_MENIT = 120;
var TAIL_ROWS = 1800;            // baris terakhir yang dipindai untuk absen terbuka

/* ====================== SETUP ====================== */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SH_KARYAWAN, KARYAWAN_HDR);
  ensureColumns_(ss.getSheetByName(SH_KARYAWAN), KARYAWAN_HDR);
  ensureSheet_(ss, SH_FOTO, FOTO_HDR);
  ensureSheet_(ss, SH_RESET, RESET_HDR);
  ensureSheet_(ss, SH_UNIT, UNIT_HDR);
  ensureSheet_(ss, SH_AREA, AREA_HDR);
  var cfg = ensureSheet_(ss, SH_CONFIG, ['key', 'value']);
  if (cfg.getLastRow() < 2) {
    cfg.getRange(2, 1, 2, 2).setValues([['lokasi', '[]'], ['retensiFotoHari', '90']]);
  }
  ensureSecret_();
  ensureFolder_();
  var sh = karSheet_();
  var created = '';
  if (sh.getLastRow() < 2) {
    var pw = randomPw_();
    saveKaryawanRow_(sh, { nip: 'ADMIN', nama: 'Administrator', unit: 'IT', username: 'admin', role: 'admin', aktif: 'Y' }, pw, false);
    created = 'Akun admin dibuat. username: admin   password: ' + pw;
  } else {
    created = 'Akun sudah ada (tidak diubah).';
  }
  seedUnits_();
  setupTrigger();
  Logger.log('=== SETUP SELESAI ===');
  Logger.log(created);
  Logger.log('Sekarang: Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).');
  Logger.log('Buka juga menu Pengaturan di aplikasi untuk mengisi titik lokasi RS.');
  Logger.log('CATATAN: versi ini bisa mengirim email (password sementara). Izinkan akses Gmail/Mail bila diminta.');
}

function resetPasswordAdmin() {
  var sh = karSheet_();
  var rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].username === 'admin') {
      var pw = randomPw_();
      var salt = randomSalt_();
      sh.getRange(i + 2, 6, 1, 2).setValues([[salt, hash_(salt, pw)]]);
      sh.getRange(i + 2, 10).setValue('Y');
      sh.getRange(i + 2, 9).setValue('Y');
      CacheService.getScriptCache().remove('U:' + rows[i].id);
      Logger.log('Password baru untuk admin: ' + pw);
      return;
    }
  }
  Logger.log('Akun admin tidak ditemukan. Jalankan setup().');
}

function setupTrigger() {
  var ts = ScriptApp.getProjectTriggers(), ada = false;
  for (var i = 0; i < ts.length; i++) {
    if (ts[i].getHandlerFunction() === 'hapusFotoLama') ada = true;
  }
  if (!ada) ScriptApp.newTrigger('hapusFotoLama').timeBased().everyDays(1).atHour(2).create();
  ensureRekapTrigger_();
}
function ensureRekapTrigger_() {
  // Pemicu harian pukul 08.00 (agar absen pulang shift malam terakhir periode sudah masuk). Pemicu lama (06.00) diganti.
  var props = PropertiesService.getScriptProperties();
  var ts = ScriptApp.getProjectTriggers(), ada = false;
  for (var i = 0; i < ts.length; i++) {
    if (ts[i].getHandlerFunction() !== 'rekapOtomatis') continue;
    if (props.getProperty('rekapTrigJam') === '8' && !ada) { ada = true; continue; }
    ScriptApp.deleteTrigger(ts[i]);
  }
  if (ada) return;
  ScriptApp.newTrigger('rekapOtomatis').timeBased().everyDays(1).atHour(8).create();
  props.setProperty('rekapTrigJam', '8');
}

/* ====================== UTIL ====================== */
function ensureSheet_(ss, name, hdr) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#DCE8FA');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), hdr.length).setNumberFormat('@');
  }
  return sh;
}
function ensureSecret_() {
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty('SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    p.setProperty('SECRET', s);
  }
  return s;
}
function ensureFolder_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* dibuat ulang */ }
  }
  var f = DriveApp.createFolder('Absensi RSI - Foto');
  p.setProperty('FOLDER_ID', f.getId());
  return f;
}
function subFolder_(key) {
  var root = ensureFolder_();
  var it = root.getFoldersByName(key);
  return it.hasNext() ? it.next() : root.createFolder(key);
}
var KAR_CHECKED_ = false;
function ensureColumns_(sh, hdr) {
  var last = sh.getLastColumn();
  var cur = last > 0 ? sh.getRange(1, 1, 1, last).getValues()[0] : [];
  var have = {};
  for (var i = 0; i < cur.length; i++) have[str_(cur[i])] = true;
  for (var j = 0; j < hdr.length; j++) {
    if (!have[hdr[j]]) {
      last++;
      sh.getRange(1, last).setNumberFormat('@').setValue(hdr[j]).setFontWeight('bold').setBackground('#DCE8FA');
    }
  }
}
function karSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_KARYAWAN);
  if (!sh) throw fail_('Backend belum disiapkan. Jalankan fungsi setup() di Apps Script.');
  if (!KAR_CHECKED_) { ensureColumns_(sh, KARYAWAN_HDR); KAR_CHECKED_ = true; }
  return sh;
}
function fotoSheet_() { return ensureSheet_(SpreadsheetApp.getActiveSpreadsheet(), SH_FOTO, FOTO_HDR); }
function resetSheet_() { return ensureSheet_(SpreadsheetApp.getActiveSpreadsheet(), SH_RESET, RESET_HDR); }
function fotoOf_(userId) {
  var cache = CacheService.getScriptCache();
  var c = cache.get('P:' + userId);
  if (c !== null && c !== undefined) return c;
  var f = findRowById_(fotoSheet_(), FOTO_HDR, userId);
  var v = f ? f.o.foto : '';
  if (v && v.length < 90000) cache.put('P:' + userId, v, 3600);
  return v;
}
function setFoto_(userId, dataUrl) {
  var sh = fotoSheet_();
  var f = findRowById_(sh, FOTO_HDR, userId);
  var o = { userId: userId, foto: dataUrl, updatedAt: nowJ_() };
  if (f) writeRow_(sh, FOTO_HDR, f.row, o); else appendObj_(sh, FOTO_HDR, o);
  CacheService.getScriptCache().remove('P:' + userId);
}
function validFotoProfil_(v) {
  v = String(v || '');
  return /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(v) && v.length <= MAX_FOTO_PROFIL;
}
function validEmail_(e) { return !e || /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e); }
function normWa_(v) {
  var d = String(v || '').replace(/[^0-9]/g, '');
  if (!d) return '';
  if (d.charAt(0) === '0') d = '62' + d.substring(1);
  return d;
}
function sendMail_(to, subject, body) {
  try { MailApp.sendEmail({ to: to, subject: subject, body: body, name: 'Absensi RSI At-Tin Husada' }); return true; }
  catch (e) { return false; }
}
function plusMinutesTs_(min) { return Utilities.formatDate(new Date(Date.now() + min * 60000), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function randomTempPw_() {
  var chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  var s = '';
  for (var i = 0; i < 8; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}
function randomSalt_() { return Utilities.getUuid().replace(/-/g, '').substring(0, 16); }
function randomPw_() {
  var chars = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var s = '';
  for (var i = 0; i < 10; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}
function hex_(bytes) {
  var s = '';
  for (var i = 0; i < bytes.length; i++) {
    var b = bytes[i]; if (b < 0) b += 256;
    s += (b < 16 ? '0' : '') + b.toString(16);
  }
  return s;
}
function hash_(salt, pw) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8));
}
function nowJ_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function str_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v);
}
function addDays_(dateStr, n) {
  var p = dateStr.split('-');
  var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n));
  return d.getUTCFullYear() + '-' + pad_(d.getUTCMonth() + 1) + '-' + pad_(d.getUTCDate());
}
function pad_(n) { return (n < 10 ? '0' : '') + n; }
function tsMs_(s) { return new Date(String(s).replace(' ', 'T') + '+07:00').getTime(); }
function minutesOf_(hhmm) { var p = hhmm.split(':'); return (+p[0]) * 60 + (+p[1]); }
function utcMin_(dateStr, hhmm) {
  var p = dateStr.split('-'); var h = hhmm.split(':');
  return Date.UTC(+p[0], +p[1] - 1, +p[2], +h[0], +h[1]) / 60000;
}
/** Kunci periode (27 -> 26) bernama bulan awal: 2026-10 = 27 Okt s/d 26 Nov 2026 */
function periodKey_(dateStr) {
  var p = dateStr.split('-'); var y = +p[0], m = +p[1], d = +p[2];
  if (d < 27) { m -= 1; if (m < 1) { m = 12; y -= 1; } }
  return y + '-' + pad_(m);
}
function periodRange_(key) {
  var p = key.split('-'); var y = +p[0], m = +p[1];
  var ny = y, nm = m + 1; if (nm > 12) { nm = 1; ny += 1; }
  return { key: key, start: y + '-' + pad_(m) + '-27', end: ny + '-' + pad_(nm) + '-26' };
}
function prevKey_(key) {
  var p = key.split('-'); var y = +p[0], m = +p[1] - 1; if (m < 1) { m = 12; y -= 1; }
  return y + '-' + pad_(m);
}
function validKey_(k) { return /^\d{4}-(0[1-9]|1[0-2])$/.test(k || ''); }
function haversine_(lat1, lng1, lat2, lng2) {
  var R = 6371000, rad = Math.PI / 180;
  var dLat = (lat2 - lat1) * rad, dLng = (lng2 - lng1) * rad;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(lat1 * rad) * Math.cos(lat2 * rad) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(msg) { var e = new Error(msg); return e; }

/* ====================== SHEET HELPERS ====================== */
function readAll_(sh) {
  var n = sh.getLastRow();
  if (n < 2) return [];
  var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var vals = sh.getRange(2, 1, n - 1, hdr.length).getValues();
  var res = [];
  for (var i = 0; i < vals.length; i++) res.push(rowObj_(hdr, vals[i]));
  return res;
}
function rowObj_(hdr, row) {
  var o = {};
  for (var j = 0; j < hdr.length; j++) o[hdr[j]] = str_(row[j]);
  return o;
}
/** Baca N baris terakhir. Mengembalikan [{row: nomorBaris, o: objek}] */
function readTail_(sh, hdr, n) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var start = Math.max(2, last - n + 1);
  var vals = sh.getRange(start, 1, last - start + 1, hdr.length).getValues();
  var res = [];
  for (var i = 0; i < vals.length; i++) res.push({ row: start + i, o: rowObj_(hdr, vals[i]) });
  return res;
}
function absenSheet_(key, create) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var name = PFX_ABSEN + key;
  var sh = ss.getSheetByName(name);
  if (!sh && create) sh = ensureSheet_(ss, name, ABSEN_HDR);
  if (sh && !ABSEN_COLS_OK[name]) { ensureColumns_(sh, ABSEN_HDR); ABSEN_COLS_OK[name] = true; }
  return sh;
}
function laporSheet_(key, create) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var name = PFX_LAPOR + key;
  var sh = ss.getSheetByName(name);
  if (!sh && create) sh = ensureSheet_(ss, name, LAPOR_HDR);
  if (sh) ensureColumns_(sh, LAPOR_HDR);
  return sh;
}
function objToRow_(hdr, o) {
  var r = [];
  for (var j = 0; j < hdr.length; j++) r.push(o[hdr[j]] === undefined || o[hdr[j]] === null ? '' : o[hdr[j]]);
  return r;
}
function appendObj_(sh, hdr, o) {
  var row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, hdr.length).setNumberFormat('@').setValues([objToRow_(hdr, o)]);
}
function writeRow_(sh, hdr, rowNum, o) {
  sh.getRange(rowNum, 1, 1, hdr.length).setNumberFormat('@').setValues([objToRow_(hdr, o)]);
}
function findRowById_(sh, hdr, id) {
  var last = sh.getLastRow();
  if (last < 2) return null;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) {
    if (str_(ids[i][0]) === id) {
      var row = i + 2;
      var vals = sh.getRange(row, 1, 1, hdr.length).getValues()[0];
      return { row: row, o: rowObj_(hdr, vals) };
    }
  }
  return null;
}

/* ====================== KARYAWAN & AUTH ====================== */
function saveKaryawanRow_(sh, d, pw, wajibGanti) {
  var salt = randomSalt_();
  var o = {
    id: Utilities.getUuid().replace(/-/g, '').substring(0, 12),
    nip: d.nip || '', nama: d.nama, unit: d.unit || '', username: String(d.username).toLowerCase(),
    salt: salt, hash: hash_(salt, pw), role: d.role || 'karyawan', aktif: d.aktif || 'Y',
    wajibGanti: wajibGanti ? 'Y' : 'N', createdAt: nowJ_(),
    email: d.email || '', hp: d.hp || '', tempHash: '', tempExp: '', regId: d.regId || ''
  };
  appendObj_(sh, KARYAWAN_HDR, o);
  return o;
}
function pubUser_(u) {
  return { id: u.id, nip: u.nip, nama: u.nama, unit: u.unit, username: u.username, role: u.role, wajibGanti: u.wajibGanti === 'Y', email: u.email || '', hp: u.hp || '' };
}
function pubUserFull_(u) { var x = pubUser_(u); x.foto = fotoOf_(u.id); return x; }
function adminCounts_() {
  var pend = 0;
  var rows = readAll_(karSheet_());
  for (var i = 0; i < rows.length; i++) if (rows[i].aktif === 'P') pend++;
  var rs = resetSheet_(), rst = 0;
  var rr = readAll_(rs);
  for (var j = 0; j < rr.length; j++) if (rr[j].status === 'baru') rst++;
  return { pending: pend, reset: rst };
}
function getUserById_(id) {
  var cache = CacheService.getScriptCache();
  var c = cache.get('U:' + id);
  if (c) return JSON.parse(c);
  var rows = readAll_(karSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].id === id) {
      cache.put('U:' + id, JSON.stringify(rows[i]), 300);
      return rows[i];
    }
  }
  return null;
}
function makeToken_(userId, hours) {
  var exp = Math.floor(Date.now() / 1000) + hours * 3600;
  var payload = userId + '.' + exp;
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, ensureSecret_()));
  return payload + '.' + sig;
}
function auth_(token) {
  var err = fail_('UNAUTHORIZED');
  if (!token) throw err;
  var p = String(token).split('.');
  if (p.length !== 3) throw err;
  var payload = p[0] + '.' + p[1];
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, ensureSecret_()));
  if (sig !== p[2]) throw err;
  if (+p[1] < Math.floor(Date.now() / 1000)) throw err;
  var u = getUserById_(p[0]);
  if (!u || u.aktif !== 'Y') throw err;
  return u;
}
function isManager_(u) { return u.role === 'admin' || u.role === 'atasan'; }
/** Atasan boleh MELIHAT semua karyawan; mengoreksi tetap dibatasi unitnya (canSee_). */
function canView_(viewer) { return isManager_(viewer); }
function canSee_(viewer, unit) { return viewer.role === 'admin' || (viewer.role === 'atasan' && viewer.unit === unit); }

function tempOk_(u, pw) {
  return !!(u.tempHash && u.tempExp && hash_(u.salt, pw) === u.tempHash && tsMs_(u.tempExp) > Date.now());
}
function actLogin_(p) {
  var username = String(p.username || '').trim().toLowerCase();
  var pw = String(p.password || '');
  if (!username || !pw) throw fail_('Isi username dan password.');
  var cache = CacheService.getScriptCache();
  var fk = 'F:' + username;
  var fails = +(cache.get(fk) || 0);
  if (fails >= 5) throw fail_('Terlalu banyak percobaan gagal. Coba lagi dalam 10 menit.');
  var sh = karSheet_();
  var rows = readAll_(sh);
  var u = null;
  for (var i = 0; i < rows.length; i++) if (rows[i].username === username) { u = rows[i]; break; }
  var pwOk = !!u && hash_(u.salt, pw) === u.hash;
  var tmpOk = !!u && !pwOk && tempOk_(u, pw);
  if (!u || (u.aktif !== 'Y' && u.aktif !== 'P') || !(pwOk || tmpOk)) {
    cache.put(fk, String(fails + 1), 600);
    throw fail_('Username atau password salah.');
  }
  cache.remove(fk);
  if (u.aktif === 'P') throw fail_('Pendaftaran Anda masih menunggu persetujuan admin. Silakan coba lagi nanti.');
  if (tmpOk) {
    var f = findRowById_(sh, KARYAWAN_HDR, u.id);
    if (f) { f.o.wajibGanti = 'Y'; writeRow_(sh, KARYAWAN_HDR, f.row, f.o); u.wajibGanti = 'Y'; }
    cache.remove('U:' + u.id);
  }
  var hours = String(p.remember) === '1' ? SESSION_HOURS_REMEMBER : SESSION_HOURS;
  return { token: makeToken_(u.id, hours), user: pubUserFull_(u) };
}
function actChangePassword_(u, p) {
  var oldPw = String(p.oldPassword || ''), nw = String(p.newPassword || '');
  if (nw.length < 6) throw fail_('Password baru minimal 6 karakter.');
  if (hash_(u.salt, oldPw) !== u.hash && !tempOk_(u, oldPw)) throw fail_('Password lama salah.');
  var sh = karSheet_();
  var f = findRowById_(sh, KARYAWAN_HDR, u.id);
  var salt = randomSalt_();
  f.o.salt = salt; f.o.hash = hash_(salt, nw); f.o.wajibGanti = 'N'; f.o.tempHash = ''; f.o.tempExp = '';
  writeRow_(sh, KARYAWAN_HDR, f.row, f.o);
  CacheService.getScriptCache().remove('U:' + u.id);
  return { ok: true };
}

/* ---------- pendaftaran mandiri (publik) ---------- */
function actCekUsername_(p) {
  var un = String(p.username || '').trim().toLowerCase();
  var nip = String(p.nip || '').trim().toLowerCase();
  var rows = readAll_(karSheet_());
  var userTaken = false, nipTaken = false;
  for (var i = 0; i < rows.length; i++) {
    if (un && rows[i].username === un) userTaken = true;
    if (nip && rows[i].nip && rows[i].nip.toLowerCase() === nip) nipTaken = true;
  }
  return { userTaken: userTaken, nipTaken: nipTaken };
}
function actCekDaftar_(p) {
  var id = String(p.regId || '');
  if (!/^[A-Za-z0-9_-]{8,64}$/.test(id)) return { status: null };
  var rows = readAll_(karSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].regId === id) return { status: rows[i].aktif === 'P' ? 'menunggu' : (rows[i].aktif === 'Y' ? 'aktif' : 'nonaktif') };
  }
  return { status: null };
}
/* ---------- master unit ---------- */
function unitSheet_() { return ensureSheet_(SpreadsheetApp.getActiveSpreadsheet(), SH_UNIT, UNIT_HDR); }
function seedUnits_() {
  var sh = unitSheet_();
  if (sh.getLastRow() >= 2) return;
  var seen = {}, list = [];
  var rows = readAll_(karSheet_());
  for (var i = 0; i < rows.length; i++) { var n = String(rows[i].unit || '').trim(); if (n && !seen[n.toLowerCase()]) { seen[n.toLowerCase()] = 1; list.push(n); } }
  if (!list.length) list.push('IT');
  list.sort();
  for (var j = 0; j < list.length; j++) sh.appendRow([list[j]]);
  CacheService.getScriptCache().remove('UNITS');
}
function getUnits_() {
  var cache = CacheService.getScriptCache();
  var c = cache.get('UNITS');
  if (c) return JSON.parse(c);
  var sh = unitSheet_();
  if (sh.getLastRow() < 2) seedUnits_();
  var rows = readAll_(sh), out = [];
  for (var i = 0; i < rows.length; i++) { var n = String(rows[i].nama || '').trim(); if (n) out.push(n); }
  out.sort(function (a, b) { return a.toLowerCase() < b.toLowerCase() ? -1 : 1; });
  cache.put('UNITS', JSON.stringify(out), 600);
  return out;
}
/** Nama unit baku (huruf besar/kecil mengikuti master) atau '' jika tidak ada di master. */
function unitCanon_(name) {
  var n = String(name || '').trim().toLowerCase(), list = getUnits_();
  for (var i = 0; i < list.length; i++) if (list[i].toLowerCase() === n) return list[i];
  return '';
}
function addUnit_(name) {
  name = String(name || '').trim().substring(0, 60);
  if (!name) return '';
  var c = unitCanon_(name);
  if (c) return c;
  unitSheet_().appendRow([name]);
  CacheService.getScriptCache().remove('UNITS');
  return name;
}
function actUnitSave_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var nama = String(p.nama || '').trim().substring(0, 60), lama = String(p.lama || '').trim();
  if (!nama) throw fail_('Nama unit wajib diisi.');
  var sh = unitSheet_(), rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i].nama).toLowerCase() === nama.toLowerCase() && String(rows[i].nama) !== lama) throw fail_('Unit sudah ada.');
  }
  if (!lama) { sh.appendRow([nama]); }
  else {
    var f = null;
    for (var r = 0; r < rows.length; r++) if (rows[r].nama === lama) f = r + 2;
    if (!f) throw fail_('Unit tidak ditemukan.');
    sh.getRange(f, 1).setValue(nama);
    if (nama !== lama) {
      var ks = karSheet_(), kr = readAll_(ks), cache = CacheService.getScriptCache();
      var col = KARYAWAN_HDR.indexOf('unit') + 1;
      for (var k = 0; k < kr.length; k++) if (kr[k].unit === lama) { ks.getRange(k + 2, col).setValue(nama); cache.remove('U:' + kr[k].id); }
    }
  }
  CacheService.getScriptCache().remove('UNITS');
  return { ok: true, units: getUnits_() };
}
function actUnitHapus_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var nama = String(p.nama || '').trim();
  var kr = readAll_(karSheet_()), n = 0;
  for (var k = 0; k < kr.length; k++) if (kr[k].unit === nama) n++;
  if (n) throw fail_('Unit masih dipakai ' + n + ' karyawan. Pindahkan dulu karyawannya.');
  var sh = unitSheet_(), rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) if (rows[i].nama === nama) { sh.deleteRow(i + 2); break; }
  CacheService.getScriptCache().remove('UNITS');
  return { ok: true, units: getUnits_() };
}

/* ---- Area jaga per shift (v50) ---- */
function areaSheet_() { return ensureSheet_(SpreadsheetApp.getActiveSpreadsheet(), SH_AREA, AREA_HDR); }
function getAreas_() {
  var cache = CacheService.getScriptCache(), c = cache.get('AREAS');
  if (c) return JSON.parse(c);
  var rows = readAll_(areaSheet_()), out = [];
  for (var i = 0; i < rows.length; i++) { var n = String(rows[i].nama || '').trim(); if (n) out.push(n); }
  cache.put('AREAS', JSON.stringify(out), 600);
  return out;
}
function areaClean_(v) { return String(v || '').replace(/[;=|]/g, ' ').replace(/\s+/g, ' ').trim().substring(0, 40); }
function actAreaSave_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var nama = areaClean_(p.nama);
  if (!nama) throw fail_('Nama area wajib diisi.');
  var sh = areaSheet_(), rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) if (String(rows[i].nama).toLowerCase() === nama.toLowerCase()) throw fail_('Area sudah ada.');
  sh.appendRow([nama]);
  CacheService.getScriptCache().remove('AREAS');
  return { ok: true, areas: getAreas_() };
}
function actAreaHapus_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var nama = String(p.nama || '').trim(), sh = areaSheet_(), rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) if (rows[i].nama === nama) { sh.deleteRow(i + 2); break; }
  CacheService.getScriptCache().remove('AREAS');
  return { ok: true, areas: getAreas_() };
}
/** "P=Rcp IGD;S=Rcp Rajal" <-> {P:'Rcp IGD', S:'Rcp Rajal'} */
function areaParse_(s) {
  var o = {}, a = String(s || '').split(';');
  for (var i = 0; i < a.length; i++) { var k = a[i].indexOf('='); if (k > 0) { var v = a[i].substring(k + 1).trim(); if (v) o[a[i].substring(0, k)] = v; } }
  return o;
}
function areaStr_(o, shift) {
  var ks = shift === 'L' ? [] : String(shift || '').split('+'), r = [];
  for (var i = 0; i < ks.length; i++) { var v = areaClean_(o && o[ks[i]]); if (v) r.push(ks[i] + '=' + v); }
  return r.join(';');
}
/** {tanggal:{P:'..'}} milik satu karyawan pada periode key */
function areaMapUser_(userId, key) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PFX_JADWAL + key), map = {};
  if (!sh) return map;
  var rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) if (rows[i].userId === userId && rows[i].area) map[rows[i].tanggal] = areaParse_(rows[i].area);
  return map;
}
/** Siapa yang sedang jaga (absen masuk belum pulang), dikelompokkan per unit. Boleh dilihat semua karyawan. */
function actJaga_(u) {
  var cache = CacheService.getScriptCache();
  var c = cache.get('JAGA');
  if (c) return JSON.parse(c);
  var now = nowJ_(), k = periodKey_(now.substring(0, 10)), keys = [k, prevKey_(k)];
  var latest = {}, done = {};
  for (var ki = 0; ki < keys.length; ki++) {
    var sh = absenSheet_(keys[ki], false);
    if (!sh) continue;
    var tail = readTail_(sh, ABSEN_HDR, TAIL_ROWS);
    for (var i = 0; i < tail.length; i++) {
      var o = tail[i].o;
      if (o.shift === 'L') continue;
      if (!isOpen_(o)) {
        // sudah absen pulang: tetap ditampilkan (kategori sendiri) selama 12 jam sejak pulang
        if (!o.serverPulang || hasFlag_(o.flag, 'TIDAK_SAH') || hasFlag_(o.flag, 'LUPA_PULANG')) continue;
        if ((tsMs_(now) - tsMs_(o.serverPulang)) / 3600000 > 12) continue;
        if (!done[o.userId] || done[o.userId].serverPulang < o.serverPulang) done[o.userId] = o;
        continue;
      }
      if ((tsMs_(now) - tsMs_(o.serverMasuk)) / 3600000 > 20) continue;
      if (!latest[o.userId] || latest[o.userId].serverMasuk < o.serverMasuk) latest[o.userId] = o;
    }
  }
  var hpMap = {}, users = readAll_(karSheet_());
  for (var j = 0; j < users.length; j++) hpMap[users[j].id] = { hp: users[j].hp || '', unit: users[j].unit, aktif: users[j].aktif };
  var byUnit = {};
  var units = getUnits_();
  for (var q = 0; q < units.length; q++) byUnit[units[q]] = [];
  for (var id2 in done) if (!latest[id2]) { latest[id2] = done[id2]; latest[id2]._selesai = true; }
  for (var id in latest) {
    var r = latest[id], inf = hpMap[id] || {};
    if (inf.aktif && inf.aktif !== 'Y') continue;
    var un = r.unit || inf.unit || '-';
    if (!byUnit[un]) byUnit[un] = [];
    byUnit[un].push({ userId: id, nama: r.nama, shift: r.shift, jamMasuk: r.jamMasuk, tanggal: r.tanggal, hp: inf.hp || '', selesai: r._selesai ? true : false, jamPulang: r._selesai ? (r.jamPulang || '') : '' });
  }
  var out = [];
  for (var name in byUnit) {
    byUnit[name].sort(function (a, b) { return a.nama < b.nama ? -1 : 1; });
    out.push({ unit: name, orang: byUnit[name] });
  }
  out.sort(function (a, b) { return a.unit.toLowerCase() < b.unit.toLowerCase() ? -1 : 1; });
  var amc = {};
  for (var oi = 0; oi < out.length; oi++) for (var oj = 0; oj < out[oi].orang.length; oj++) {
    var po = out[oi].orang[oj], pk = periodKey_(po.tanggal);
    if (!amc[pk]) {
      amc[pk] = {};
      var jsh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PFX_JADWAL + pk);
      if (jsh) { var jr = readAll_(jsh); for (var ji = 0; ji < jr.length; ji++) if (jr[ji].area) amc[pk][jr[ji].userId + '|' + jr[ji].tanggal] = jr[ji].area; }
    }
    var pa = areaParse_(amc[pk][po.userId + '|' + po.tanggal]);
    po.area = pa[po.shift] || '';
  }
  var res = { now: now, units: out };
  cache.put('JAGA', JSON.stringify(res), 20);
  return res;
}
function actInfoPublik_() { var c = getConfig_(); return { waAdmin: c.waAdmin || '', ver: API_VERSION, units: getUnits_(), areas: getAreas_() }; }
function actSignup_(p) {
  var cache = CacheService.getScriptCache();
  var cnt = +(cache.get('SUN') || 0);
  if (cnt >= 60) throw fail_('Terlalu banyak pendaftaran. Coba lagi nanti.');
  cache.put('SUN', String(cnt + 1), 3600);
  var regId = String(p.regId || '');
  if (!/^[A-Za-z0-9_-]{8,64}$/.test(regId)) throw fail_('ID pendaftaran tidak valid.');
  var nama = String(p.nama || '').trim().substring(0, 80);
  var nip = String(p.nip || '').trim().substring(0, 30);
  var unit = String(p.unit || '').trim().substring(0, 60);
  var username = String(p.username || '').trim().toLowerCase();
  var pw = String(p.password || '');
  var email = String(p.email || '').trim().toLowerCase().substring(0, 100);
  var hp = normWa_(p.hp).substring(0, 20);
  if (hp.length < 9) throw fail_('No. WhatsApp wajib diisi (dipakai untuk mengirim password baru).');
  if (nama.length < 3) throw fail_('Nama minimal 3 huruf.');
  if (!nip) throw fail_('NIP wajib diisi.');
  if (!unit) throw fail_('Unit wajib dipilih.');
  var canon = unitCanon_(unit);
  if (!canon) throw fail_('Unit tidak ada di daftar. Pilih unit dari daftar.');
  unit = canon;
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) throw fail_('Username 3-30 karakter (huruf kecil/angka).');
  if (pw.length < 6) throw fail_('Password minimal 6 karakter.');
  if (!validEmail_(email)) throw fail_('Format email tidak valid.');
  if (!validFotoProfil_(p.foto)) throw fail_('Foto profil wajib (JPEG kecil).');
  var sh = karSheet_();
  var rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].regId === regId) return { ok: true, duplicate: true };
    if (rows[i].username === username) throw fail_('Username sudah dipakai.');
    if (rows[i].nip && rows[i].nip.toLowerCase() === nip.toLowerCase()) throw fail_('NIP sudah terdaftar.');
  }
  var o = saveKaryawanRow_(sh, { nip: nip, nama: nama, unit: unit, username: username, role: 'karyawan', aktif: 'P', email: email, hp: hp, regId: regId }, pw, false);
  setFoto_(o.id, String(p.foto));
  return { ok: true };
}

/* ---------- lupa password ---------- */
function waToken_() { return PropertiesService.getScriptProperties().getProperty('WA_GATEWAY_TOKEN') || ''; }
/** Kirim WhatsApp lewat gateway (Fonnte). Mengembalikan true bila gateway menjawab status sukses. */
function sendWa_(hp, text) {
  try {
    var res = UrlFetchApp.fetch('https://api.fonnte.com/send', { method: 'post', headers: { Authorization: waToken_() }, payload: { target: hp, message: text, countryCode: '62' }, muteHttpExceptions: true });
    var j = JSON.parse(res.getContentText() || '{}');
    return j.status === true || j.status === 'true';
  } catch (e) { return false; }
}
function actLupa_(p) {
  var username = String(p.username || '').trim().toLowerCase();
  var nip = String(p.nip || '').trim().toLowerCase();
  var hpIn = normWa_(p.hp || '');
  if (!username || (!hpIn && !nip)) throw fail_('Isi username dan no. WhatsApp.');
  var cache = CacheService.getScriptCache();
  var rk = 'RS:' + username;
  var n = +(cache.get(rk) || 0);
  if (n >= 3) throw fail_('Terlalu sering meminta reset. Coba lagi dalam beberapa jam atau hubungi admin.');
  cache.put(rk, String(n + 1), 21600);
  var sh = karSheet_();
  var rows = readAll_(sh), u = null;
  for (var i = 0; i < rows.length; i++) if (rows[i].username === username) { u = rows[i]; break; }
  // jawaban selalu sama agar tidak membocorkan akun mana yang ada
  // verifikasi: no. WhatsApp yang terdaftar di akun; bila akun belum punya no. WA, memakai NIP (cadangan)
  var cocok = u && u.aktif === 'Y' && (u.hp ? (hpIn && u.hp === hpIn) : (nip && u.nip && u.nip.toLowerCase() === nip));
  if (!cocok) return { ok: true };
  var tmp = randomTempPw_();
  var f = findRowById_(sh, KARYAWAN_HDR, u.id);
  var viaEmail = false, viaWa = false;
  // Bila gateway WhatsApp aktif (token diisi admin), password sementara langsung dikirim ke WhatsApp karyawan.
  if (u.hp && waToken_()) {
    f.o.tempHash = hash_(u.salt, tmp); f.o.tempExp = plusMinutesTs_(TEMP_PW_MENIT_EMAIL);
    writeRow_(sh, KARYAWAN_HDR, f.row, f.o); cache.remove('U:' + u.id);
    viaWa = sendWa_(u.hp, 'Assalamualaikum ' + u.nama + ',\n\nPASSWORD SEMENTARA AKUN ABSENSI\n- Username: ' + u.username + '\n- Password sementara: ' + tmp + '\n- Berlaku: ' + TEMP_PW_MENIT_EMAIL + ' menit\n\nCARA MASUK\n1. Buka aplikasi Absensi, login dengan username dan password sementara di atas.\n2. Buat password baru saat diminta.\n\nPassword lama Anda tetap berlaku sampai Anda login dengan password sementara. Jika bukan Anda yang meminta, abaikan pesan ini dan jangan bagikan ke siapa pun.\n\nTerima kasih.\nRSI At-Tin Husada Ngawi');
    if (!viaWa) { f.o.tempHash = ''; f.o.tempExp = ''; writeRow_(sh, KARYAWAN_HDR, f.row, f.o); cache.remove('U:' + u.id); }
  }
  if (viaWa) return { ok: true };
  // WhatsApp diprioritaskan: bila ada no. WA, permintaan masuk antrean admin yang mengirim password sementara via WA.
  // Email hanya dipakai bila karyawan tidak punya no. WA.
  if (u.email && !u.hp) {
    f.o.tempHash = hash_(u.salt, tmp); f.o.tempExp = plusMinutesTs_(TEMP_PW_MENIT_EMAIL);
    writeRow_(sh, KARYAWAN_HDR, f.row, f.o); cache.remove('U:' + u.id);
    viaEmail = sendMail_(u.email, 'Password sementara - Absensi RSI At-Tin Husada',
      'Halo ' + u.nama + ',\n\nPermintaan reset password diterima.\n\nUsername: ' + u.username + '\nPassword sementara: ' + tmp +
      '\nBerlaku ' + TEMP_PW_MENIT_EMAIL + ' menit.\n\nLogin dengan password sementara ini, lalu Anda akan diminta membuat password baru.\n' +
      'Password lama Anda tetap berlaku sampai Anda login dengan password sementara. Jika bukan Anda yang meminta, abaikan email ini.\n\nAbsensi RSI At-Tin Husada Ngawi');
    if (!viaEmail) { f.o.tempHash = ''; f.o.tempExp = ''; writeRow_(sh, KARYAWAN_HDR, f.row, f.o); cache.remove('U:' + u.id); }
  }
  if (!viaEmail) {
    var rs = resetSheet_();
    var all = readAll_(rs);
    for (var k = 0; k < all.length; k++) if (all[k].userId === u.id && all[k].status === 'baru') return { ok: true };
    appendObj_(rs, RESET_HDR, { id: Utilities.getUuid().replace(/-/g, '').substring(0, 12), userId: u.id, username: u.username, nama: u.nama, unit: u.unit, createdAt: nowJ_(), status: 'baru' });
  }
  return { ok: true };
}

/* ---------- admin: persetujuan & reset ---------- */
function actPendingList_(u) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var rows = readAll_(karSheet_()), out = [];
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].aktif !== 'P') continue;
    var r = rows[i];
    out.push({ id: r.id, nama: r.nama, nip: r.nip, unit: r.unit, username: r.username, email: r.email, hp: r.hp, createdAt: r.createdAt, foto: fotoOf_(r.id) });
  }
  return { rows: out };
}
function actApprove_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var sh = karSheet_();
  var f = findRowById_(sh, KARYAWAN_HDR, String(p.id || ''));
  if (!f || f.o.aktif !== 'P') throw fail_('Pendaftaran tidak ditemukan.');
  if (p.approve) {
    var role = ['admin', 'atasan', 'karyawan'].indexOf(p.role) >= 0 ? p.role : 'karyawan';
    f.o.aktif = 'Y'; f.o.role = role;
    if (p.unit) f.o.unit = addUnit_(p.unit) || f.o.unit;
    writeRow_(sh, KARYAWAN_HDR, f.row, f.o);
    CacheService.getScriptCache().remove('U:' + f.o.id);
    if (f.o.email) sendMail_(f.o.email, 'Akun disetujui - Absensi RSI At-Tin Husada', 'Halo ' + f.o.nama + ',\n\nPendaftaran Anda disetujui. Silakan login dengan username "' + f.o.username + '" dan password yang Anda buat saat mendaftar.\n\nAbsensi RSI At-Tin Husada Ngawi');
  } else {
    sh.deleteRow(f.row);
    CacheService.getScriptCache().remove('U:' + f.o.id);
    if (f.o.email) sendMail_(f.o.email, 'Pendaftaran belum dapat disetujui - Absensi RSI At-Tin Husada', 'Halo ' + f.o.nama + ',\n\nMaaf, pendaftaran Anda belum dapat disetujui. Silakan hubungi admin IT.\n\nAbsensi RSI At-Tin Husada Ngawi');
  }
  return { ok: true };
}
function actResetList_(u) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var rr = readAll_(resetSheet_()), users = readAll_(karSheet_()), byId = {}, out = [];
  for (var i = 0; i < users.length; i++) byId[users[i].id] = users[i];
  for (var j = 0; j < rr.length; j++) {
    if (rr[j].status !== 'baru') continue;
    var us = byId[rr[j].userId] || {};
    out.push({ id: rr[j].id, userId: rr[j].userId, username: rr[j].username, nama: rr[j].nama, unit: rr[j].unit, createdAt: rr[j].createdAt, hp: us.hp || '', email: us.email || '' });
  }
  return { rows: out };
}
/** Admin membuat password sementara (berlaku 24 jam) lalu menyampaikannya lewat WhatsApp/langsung. */
function actResetBuat_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var sh = karSheet_();
  var f = findRowById_(sh, KARYAWAN_HDR, String(p.userId || ''));
  if (!f || f.o.aktif !== 'Y') throw fail_('Akun tidak ditemukan.');
  var tmp = randomTempPw_();
  f.o.tempHash = hash_(f.o.salt, tmp); f.o.tempExp = plusMinutesTs_(TEMP_PW_MENIT_ADMIN);
  writeRow_(sh, KARYAWAN_HDR, f.row, f.o);
  CacheService.getScriptCache().remove('U:' + f.o.id);
  var rs = resetSheet_(), rr = readAll_(rs);
  for (var i = 0; i < rr.length; i++) {
    if (rr[i].userId === f.o.id && rr[i].status === 'baru') { rs.getRange(i + 2, RESET_HDR.indexOf('status') + 1).setNumberFormat('@').setValue('selesai'); }
  }
  return { password: tmp, nama: f.o.nama, username: f.o.username, hp: f.o.hp || '', berlakuMenit: TEMP_PW_MENIT_ADMIN };
}

/* ---------- foto profil ---------- */
function actSaveFotoProfil_(u, p) {
  if (!validFotoProfil_(p.foto)) throw fail_('Foto profil tidak valid.');
  setFoto_(u.id, String(p.foto));
  return { ok: true };
}
/** Karyawan mengubah data pribadinya sendiri (NIP, unit, username, peran hanya bisa diubah admin). */
function actSaveProfil_(u, p) {
  var nama = String(p.nama || '').trim().substring(0, 80);
  var email = String(p.email || '').trim().toLowerCase().substring(0, 100);
  if (nama.length < 3) throw fail_('Nama minimal 3 huruf.');
  if (!validEmail_(email)) throw fail_('Format email tidak valid.');
  var sh = karSheet_();
  var f = findRowById_(sh, KARYAWAN_HDR, u.id);
  if (!f) throw fail_('Akun tidak ditemukan.');
  f.o.nama = nama; f.o.email = email; f.o.hp = normWa_(p.hp).substring(0, 20);
  writeRow_(sh, KARYAWAN_HDR, f.row, f.o);
  CacheService.getScriptCache().remove('U:' + u.id);
  return { ok: true };
}
/** Foto profil beberapa karyawan sekaligus (untuk halaman Jaga). Foto profil boleh dilihat semua karyawan yang login. */
function actFotoBanyak_(u, p) {
  var ids = String(p.ids || '').split(',').slice(0, 30), map = {};
  for (var i = 0; i < ids.length; i++) {
    var id = String(ids[i] || '').trim();
    if (/^[A-Za-z0-9_-]{6,40}$/.test(id)) map[id] = fotoOf_(id);
  }
  return { map: map };
}
function actProfilFoto_(u, p) {
  var id = String(p.id || '');
  var t = getUserById_(id);
  if (!t) throw fail_('Pengguna tidak ditemukan.');
  if (t.id !== u.id && !canView_(u)) throw fail_('Tidak punya akses.');
  return { foto: fotoOf_(id) };
}

/* ====================== CONFIG ====================== */
function getConfig_() {
  var rows = readAll_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_CONFIG));
  var c = { lokasi: [], retensiFotoHari: 90, waAdmin: '', semangat: '', semangatTgl: '', emailRekap: '', emailRekapTerakhir: '', emailRekapTengah: '' };
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].key === 'lokasi') { try { c.lokasi = JSON.parse(rows[i].value) || []; } catch (e) { c.lokasi = []; } }
    if (rows[i].key === 'retensiFotoHari') c.retensiFotoHari = parseInt(rows[i].value, 10) || 90;
    if (rows[i].key === 'waAdmin') c.waAdmin = rows[i].value;
    if (rows[i].key === 'semangat') c.semangat = String(rows[i].value || '');
    if (rows[i].key === 'semangatTgl') c.semangatTgl = String(rows[i].value || '');
    if (rows[i].key === 'emailRekap') c.emailRekap = String(rows[i].value || '');
    if (rows[i].key === 'emailRekapTerakhir') c.emailRekapTerakhir = String(rows[i].value || '');
    if (rows[i].key === 'emailRekapTengah') c.emailRekapTengah = String(rows[i].value || '');
  }
  return c;
}
function setConfigKey_(key, value) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_CONFIG);
  var rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].key === key) { sh.getRange(i + 2, 2).setNumberFormat('@').setValue(String(value)); return; }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 2).setNumberFormat('@').setValues([[key, String(value)]]);
}
/** Kata semangat di beranda (diganti admin, boleh tiap hari). */
function actSaveSemangat_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var t = String(p.teks || '').replace(/\s+/g, ' ').trim().substring(0, 300);
  setConfigKey_('semangat', t);
  setConfigKey_('semangatTgl', Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
  return { ok: true };
}
function actSemangat_() { var c = getConfig_(); return { teks: c.semangat || '', tgl: c.semangatTgl || '' }; }
function actSaveConfig_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var lok = [];
  var src = p.lokasi || [];
  for (var i = 0; i < src.length && i < 20; i++) {
    var lat = parseFloat(src[i].lat), lng = parseFloat(src[i].lng), rad = parseInt(src[i].radius, 10);
    if (isNaN(lat) || isNaN(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) continue;
    lok.push({ nama: String(src[i].nama || 'Lokasi ' + (i + 1)).substring(0, 60), lat: lat, lng: lng, radius: rad > 0 ? rad : DEFAULT_RADIUS });
  }
  setConfigKey_('lokasi', JSON.stringify(lok));
  var r = parseInt(p.retensiFotoHari, 10);
  if (r >= 7 && r <= 3650) setConfigKey_('retensiFotoHari', r);
  if (p.waAdmin !== undefined) setConfigKey_('waAdmin', normWa_(p.waAdmin));
  if (p.emailRekap !== undefined) {
    var em = parseEmails_(p.emailRekap);
    if (em.bad.length) throw fail_('Alamat email tidak valid: ' + em.bad.join(', '));
    if (em.ok.length > 10) throw fail_('Maksimal 10 alamat email.');
    setConfigKey_('emailRekap', em.ok.join(', '));
    if (em.ok.length) ensureRekapTrigger_();
  }
  if (typeof p.waGatewayToken === 'string' && p.waGatewayToken.trim()) {
    if (p.waGatewayToken.trim() === '-') PropertiesService.getScriptProperties().deleteProperty('WA_GATEWAY_TOKEN');
    else PropertiesService.getScriptProperties().setProperty('WA_GATEWAY_TOKEN', p.waGatewayToken.trim());
  }
  return { ok: true };
}

/* ====================== REKAP EXCEL OTOMATIS KE EMAIL ====================== */
function parseEmails_(txt) {
  var parts = String(txt || '').split(/[\s,;]+/), ok = [], bad = [], seen = {};
  for (var i = 0; i < parts.length; i++) {
    var e = parts[i].trim().toLowerCase();
    if (!e) continue;
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e)) { bad.push(parts[i]); continue; }
    if (!seen[e]) { seen[e] = true; ok.push(e); }
  }
  return { ok: ok, bad: bad };
}
/** Jumlah tugas pada satu laporan: bila ada baris bertanda (-, *, titik, 1.) tiap tanda = 1 tugas (baris lanjutan ikut tugas sebelumnya); bila tidak ada tanda, tiap baris = 1 tugas. */
function taskCount_(t) {
  var ls = String(t || '').split(/\r?\n/), n = 0, b = 0;
  for (var i = 0; i < ls.length; i++) {
    if (!/[0-9A-Za-z\u00C0-\u024F]/.test(ls[i])) continue;
    n++;
    if (/^\s*([-\u2022*\u2013]|\d+[.)])\s*\S/.test(ls[i])) b++;
  }
  return b ? b : n;
}
function jamDes_(menit) { return Math.round((menit || 0) / 6) / 10; }   // menit -> jam, 1 desimal
/** Data satu periode untuk Excel/email: ringkasan per karyawan, per unit, dan detail absen. */
function rekapData_(key) {
  var users = readAll_(karSheet_()).filter(function (x) { return x.aktif === 'Y'; });
  var sh = absenSheet_(key, false), rows = [];
  if (sh) { var all = readAll_(sh); for (var i = 0; i < all.length; i++) rows.push(pubRecord_(all[i])); }
  rows.sort(function (a, b) { return a.tanggal < b.tanggal ? -1 : a.tanggal > b.tanggal ? 1 : (a.jamMasuk < b.jamMasuk ? -1 : 1); });
  var summary = summarize_(rows, users), lem = {};
  for (var j = 0; j < rows.length; j++) {
    var r = rows[j];
    if (r.shift === 'R' && !hasFlag_(r.flag, 'TIDAK_SAH') && r.durasi) lem[r.userId] = (lem[r.userId] || 0) + r.durasi;
  }
  var kerja = {};
  for (var k = 0; k < rows.length; k++) {
    var q = rows[k];
    if (q.shift !== 'R' && q.shift !== 'L' && !hasFlag_(q.flag, 'TIDAK_SAH') && q.durasi) kerja[q.userId] = (kerja[q.userId] || 0) + q.durasi;
  }
  var lapAll = laporanMap_(key, null), tugas = {};
  for (var lk in lapAll) { var mm = /^(.*)_(\d{4}-\d{2}-\d{2})_(.*)$/.exec(lk); if (mm) tugas[mm[1]] = (tugas[mm[1]] || 0) + taskCount_(lapAll[lk]); }
  var units = {};
  for (var m = 0; m < summary.length; m++) {
    var s = summary[m]; s.lembur = lem[s.userId] || 0; s.kerja = kerja[s.userId] || 0; s.shiftTot = s.P + s.S + s.D + s.M; s.tugas = tugas[s.userId] || 0;
    var un = String(s.unit || '').trim() || 'Tanpa unit';
    var U = units[un] || (units[un] = { unit: un, n: 0, hari: 0, shift: 0, tugas: 0, kerja: 0, lembur: 0, cek: 0 });
    U.n++; U.hari += s.hari; U.shift += s.shiftTot; U.tugas += s.tugas; U.kerja += s.kerja; U.lembur += s.lembur; U.cek += s.cek;
  }
  var ul = Object.keys(units).sort().map(function (x) { return units[x]; });
  return { key: key, range: periodRange_(key), rows: rows, summary: summary, units: ul, laporan: lapAll };
}
function flagText_(f) {
  var o = [], t = String(f || '');
  var map = { LOKASI_JAUH: 'Lokasi jauh', GPS_GAGAL: 'GPS gagal', JAM_BEDA: 'Jam beda', JADWAL_L: 'Jadwal libur', GPS_CURIGA: 'GPS mencurigakan', LUPA_PULANG: 'Lupa pulang', TIDAK_SAH: 'Tidak sah', DICEK: 'Sudah dicek' };
  for (var k in map) if (hasFlag_(t, k)) o.push(map[k]);
  return o.join(', ');
}
/** Buat berkas Excel (.xlsx) lewat spreadsheet sementara lalu diekspor. */
function rekapXlsx_(d) {
  var ss = SpreadsheetApp.create('Rekap Absensi ' + d.range.start + ' sd ' + d.range.end + ' (sementara)');
  var id = ss.getId();
  try {
    function mk(i, nama, hdr, data, textCols) {
      var sh = (i === 0 && ss.getSheets().length) ? ss.getSheets()[0] : ss.insertSheet(nama);
      if (sh.getName() !== nama) sh.setName(nama);
      var all = [hdr].concat(data.length ? data : [['(tidak ada data)']]);
      for (var r = 0; r < all.length; r++) while (all[r].length < hdr.length) all[r].push('');
      for (var tc = 0; tc < (textCols || []).length; tc++) sh.getRange(1, textCols[tc], all.length, 1).setNumberFormat('@');
      sh.getRange(1, 1, all.length, hdr.length).setValues(all);
      sh.getRange(1, 1, 1, hdr.length).setFontWeight('bold').setBackground('#DCE8FA');
      sh.setFrozenRows(1);
      return sh;
    }
    var rk = d.summary.map(function (s, i) {
      return [i + 1, s.nama, s.unit || '', s.hari, s.shiftTot, s.tugas, jamDes_(s.kerja), s.P, s.S, s.D, s.M, s.R, jamDes_(s.lembur), s.belum, s.cek, s.tidak];
    });
    mk(0, 'Rekap Karyawan', ['No', 'Nama', 'Unit', 'Hari Hadir', 'Total Shift', 'Jumlah Tugas', 'Jam Kerja', 'Pagi', 'Siang', 'Middle', 'Malam', 'Lembur (kali)', 'Jam Lembur', 'Belum Pulang', 'Perlu Dicek', 'Tidak Sah'], rk);
    var av = function (x, n) { return n ? Math.round(x / n * 10) / 10 : 0; };
    var ru = d.units.map(function (u) { return [u.unit, u.n, u.hari, av(u.hari, u.n), u.shift, av(u.shift, u.n), u.tugas, av(u.tugas, u.n), jamDes_(u.kerja), jamDes_(u.lembur), u.cek]; });
    mk(1, 'Ringkasan Unit', ['Unit', 'Jumlah Pegawai', 'Total Hari Hadir', 'Rata Hari/Pegawai', 'Total Shift', 'Rata Shift/Pegawai', 'Total Tugas', 'Rata Tugas/Pegawai', 'Jam Kerja', 'Jam Lembur', 'Perlu Dicek'], ru);
    var rd = d.rows.map(function (r) {
      var lap = d.laporan[r.userId + '_' + r.tanggal + '_' + (r.shift || '')] || d.laporan[r.userId + '_' + r.tanggal + '_'] || '';
      return [r.tanggal, r.nama, r.unit || '', r.shift, r.jamMasuk || '', r.jamPulang || '', r.durasi ? jamDes_(r.durasi) : '', flagText_(r.flag), r.noteMasuk || '', r.notePulang || '', lap];
    });
    mk(2, 'Detail Absen', ['Tanggal', 'Nama', 'Unit', 'Shift', 'Jam Masuk', 'Jam Pulang', 'Durasi (jam)', 'Status', 'Catatan Masuk', 'Catatan Pulang', 'Laporan Harian'], rd, [1, 5, 6]);
    SpreadsheetApp.flush && SpreadsheetApp.flush();
    var resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw fail_('Gagal membuat berkas Excel (kode ' + resp.getResponseCode() + ').');
    return resp.getBlob().setName('Rekap-Absensi-' + d.range.start + '_sd_' + d.range.end + '.xlsx');
  } finally {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* abaikan */ }
  }
}
function kirimRekap_(key, to, penanda) {
  var d = rekapData_(key), blob = rekapXlsx_(d);
  var hari = 0, kerja = 0, lem = 0, cek = 0, belum = 0;
  for (var i = 0; i < d.summary.length; i++) { var s = d.summary[i]; hari += s.hari; kerja += s.kerja; lem += s.lembur; cek += s.cek; belum += s.belum; }
  var lines = ['Assalamualaikum Wr. Wb.', '',
    'Berikut rekap absensi karyawan RSI At-Tin Husada Ngawi untuk periode ' + d.range.start + ' s/d ' + d.range.end + (penanda ? ' (' + penanda + ')' : '') + '.', '',
    'RINGKASAN',
    '- Karyawan aktif   : ' + d.summary.length,
    '- Total hari hadir : ' + hari,
    '- Total jam kerja  : ' + Math.round(kerja / 60) + ' jam',
    '- Total jam lembur : ' + Math.round(lem / 60) + ' jam',
    '- Absen perlu dicek: ' + cek,
    '- Belum/lupa pulang: ' + belum, '',
    'BEBAN KERJA PER UNIT (rata-rata per pegawai)'];
  for (var u = 0; u < d.units.length; u++) { var X = d.units[u], nn = X.n || 1; lines.push('- ' + X.unit + ' (' + X.n + ' pegawai): hadir ' + Math.round(X.hari / nn * 10) / 10 + ' hari, ' + Math.round(X.shift / nn * 10) / 10 + ' shift, ' + Math.round(X.tugas / nn * 10) / 10 + ' tugas per pegawai'); }
  lines.push('', 'Rincian lengkap (rekap karyawan, ringkasan unit, dan detail absen beserta laporan harian) ada pada lampiran Excel.', '', 'Email ini dikirim otomatis oleh aplikasi Absensi RSI At-Tin Husada.');
  MailApp.sendEmail({ to: to.join(','), subject: 'Rekap Absensi RSI At-Tin Husada ' + d.range.start + ' s/d ' + d.range.end, body: lines.join('\n'), attachments: [blob], name: 'Absensi RSI At-Tin Husada' });
  return { periode: d.range, karyawan: d.summary.length, hari: hari };
}
/** Dipanggil trigger harian sekitar pukul 08.00. Dua kiriman per periode:
 *  - tanggal 15 : rekap tengah periode (data periode berjalan sampai saat itu);
 *  - tanggal 27 : rekap akhir periode yang baru selesai (27 - 26).
 *  Jika gagal, dicoba lagi hari berikutnya (15-26 untuk tengah periode, 27-31 untuk akhir periode). Tidak pernah dobel. */
function rekapOtomatis() {
  var now = nowJ_(), today = now.substring(0, 10), tgl = parseInt(today.substring(8, 10), 10);
  var cfg = getConfig_(), em = parseEmails_(cfg.emailRekap).ok;
  if (tgl < 15) return { dilewati: 'belum tanggal 15' };
  if (!em.length) return { dilewati: 'tidak ada penerima' };
  if (tgl >= 27) {
    var kA = prevKey_(periodKey_(today));
    if (cfg.emailRekapTerakhir === kA) return { dilewati: 'sudah terkirim' };
    var rA = kirimRekap_(kA, em, 'rekap akhir periode');
    setConfigKey_('emailRekapTerakhir', kA);
    return rA;
  }
  var kT = periodKey_(today);   // tanggal 15-26: periode berjalan
  if (cfg.emailRekapTengah === kT) return { dilewati: 'sudah terkirim' };
  var rT = kirimRekap_(kT, em, 'rekap tengah periode, data sampai ' + now.substring(0, 16).replace('T', ' '));
  setConfigKey_('emailRekapTengah', kT);
  return rT;
}
/** Admin: kirim contoh/rekap sekarang (default periode berjalan sampai hari ini). */
function actKirimRekap_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var em = parseEmails_(p.to !== undefined ? p.to : getConfig_().emailRekap).ok;
  if (!em.length) throw fail_('Isi dulu alamat email penerima lalu simpan.');
  var key = validKey_(p.period) ? p.period : periodKey_(nowJ_().substring(0, 10));
  var r = kirimRekap_(key, em, 'kiriman manual ' + nowJ_().substring(0, 16));
  r.ke = em.length;
  return r;
}

/* ====================== ABSENSI ====================== */
function savePhoto_(dataUrl, key, name) {
  var m = /^data:image\/(jpeg|jpg|png|webp);base64,(.+)$/.exec(String(dataUrl || ''));
  if (!m) throw fail_('Foto wajib dilampirkan.');
  if (m[2].length > MAX_FOTO_B64) throw fail_('Ukuran foto terlalu besar.');
  var bytes = Utilities.base64Decode(m[2]);
  var blob = Utilities.newBlob(bytes, 'image/' + (m[1] === 'jpg' ? 'jpeg' : m[1]), name + '.jpg');
  return subFolder_(key).createFile(blob).getId();
}
function geoCheck_(p, cfg) {
  var lat = parseFloat(p.lat), lng = parseFloat(p.lng);
  if (isNaN(lat) || isNaN(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) return { flag: 'GPS_GAGAL', jarak: '', lat: '', lng: '' };
  if (!cfg.lokasi.length) return { flag: '', jarak: '', lat: lat, lng: lng };
  var best = null, bestRad = DEFAULT_RADIUS;
  for (var i = 0; i < cfg.lokasi.length; i++) {
    var L = cfg.lokasi[i];
    var d = haversine_(lat, lng, L.lat, L.lng);
    if (best === null || d - (L.radius || DEFAULT_RADIUS) < best - bestRad) { best = d; bestRad = L.radius || DEFAULT_RADIUS; }
  }
  return { flag: best > bestRad ? 'LOKASI_JAUH' : '', jarak: Math.round(best), lat: lat, lng: lng };
}
/**
 * Deteksi GPS palsu (heuristik; browser tidak bisa membaca status "mock location").
 * Ditandai GPS_CURIGA bila: (1) akurasi <= 1 m, (2) koordinat persis sama (6 desimal) dengan absen masuk user
 * di >= 3 hari berbeda, (3) persis sama dengan absen orang lain dalam 48 jam, (4) berpindah > 5 km dengan kecepatan > 200 km/jam.
 * Hanya menandai untuk dicek atasan, tidak menolak absen.
 */
function gpsCuriga_(userId, p, g, nowTs) {
  try {
    if (g.lat === '' || g.lat === undefined || g.lat === null) return false;
    var acc = parseFloat(p.akurasi);
    if (!isNaN(acc) && acc <= 1) return true;
    var sh = absenSheet_(periodKey_(nowTs.substring(0, 10)), false);
    if (!sh) return false;
    var tail = readTail_(sh, ABSEN_HDR, TAIL_ROWS);
    var key6 = Number(g.lat).toFixed(6) + ',' + Number(g.lng).toFixed(6), today = nowTs.substring(0, 10);
    var days = {}, nDays = 0, last = null, nowMs = tsMs_(nowTs);
    for (var i = tail.length - 1; i >= 0; i--) {
      var o = tail[i].o;
      var ck = (o.latMasuk !== '' && o.latMasuk !== undefined) ? Number(o.latMasuk).toFixed(6) + ',' + Number(o.lngMasuk).toFixed(6) : '';
      if (o.userId === userId) {
        if (last === null && o.serverMasuk) last = o;
        if (ck === key6 && o.tanggal !== today && !days[o.tanggal]) { days[o.tanggal] = 1; nDays++; }
      } else if (ck === key6 && o.serverMasuk && (nowMs - tsMs_(o.serverMasuk)) / 3600000 < 48) {
        return true;
      }
    }
    if (nDays >= 3) return true;
    if (last) {
      var useP = last.serverPulang && last.latPulang !== '' && last.latPulang !== undefined;
      var la = useP ? last.latPulang : last.latMasuk, ln = useP ? last.lngPulang : last.lngMasuk, ts = useP ? last.serverPulang : last.serverMasuk;
      if (la !== '' && la !== undefined && ts) {
        var km = haversine_(Number(la), Number(ln), Number(g.lat), Number(g.lng)) / 1000;
        var hrs = Math.max((nowMs - tsMs_(ts)) / 3600000, 1 / 60);
        if (km > 5 && km / hrs > 200) return true;
      }
    }
  } catch (e) { /* jangan sampai deteksi menggagalkan absen */ }
  return false;
}
function addFlag_(flag, f) {
  if (!f) return flag;
  var a = flag ? flag.split(',') : [];
  if (a.indexOf(f) < 0) a.push(f);
  return a.join(',');
}
function removeFlag_(flag, f) {
  var a = flag ? flag.split(',') : [];
  var r = [];
  for (var i = 0; i < a.length; i++) if (a[i] !== f && a[i]) r.push(a[i]);
  return r.join(',');
}
function hasFlag_(flag, f) { return (',' + (flag || '') + ',').indexOf(',' + f + ',') >= 0; }
function jamBeda_(jam, serverTs) {
  var sm = minutesOf_(serverTs.substring(11, 16));
  var d = Math.abs(minutesOf_(jam) - sm);
  d = Math.min(d, 1440 - d);
  return d > JAM_BEDA_MENIT;
}
function validJam_(j) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(j || ''); }
function validDate_(d) { return /^\d{4}-\d{2}-\d{2}$/.test(d || ''); }
function isOpen_(o) { return o.serverMasuk && !o.serverPulang && !hasFlag_(o.flag, 'LUPA_PULANG') && !hasFlag_(o.flag, 'TIDAK_SAH'); }

/** Cari absen terbuka milik user (periode sekarang + sebelumnya). Menutup otomatis yang sudah > 20 jam. */
function findOpen_(userId, nowTs, autoClose) {
  var today = nowTs.substring(0, 10);
  var k = periodKey_(today);
  var keys = [k, prevKey_(k)];
  var found = null;
  for (var ki = 0; ki < keys.length; ki++) {
    var sh = absenSheet_(keys[ki], false);
    if (!sh) continue;
    var tail = readTail_(sh, ABSEN_HDR, TAIL_ROWS);
    for (var i = tail.length - 1; i >= 0; i--) {
      var o = tail[i].o;
      if (o.userId !== userId || !isOpen_(o)) continue;
      var ageH = (tsMs_(nowTs) - tsMs_(o.serverMasuk)) / 3600000;
      if (ageH > 20) {
        if (autoClose) { o.flag = addFlag_(o.flag, 'LUPA_PULANG'); writeRow_(sh, ABSEN_HDR, tail[i].row, o); }
        continue;
      }
      if (!found) found = { sh: sh, row: tail[i].row, o: o, key: keys[ki] };
    }
    if (found) break;
  }
  return found;
}

function actMasuk_(u, p) {
  var id = String(p.id || '');
  if (!/^[A-Za-z0-9_-]{8,64}$/.test(id)) throw fail_('ID absen tidak valid.');
  var shift = String(p.shift || '').toUpperCase();
  if (SHIFTS_PICK.indexOf(shift) < 0) throw fail_('Pilih shift (Pagi, Siang, Middle, Malam atau Lembur).');
  if (!validJam_(p.jam)) throw fail_('Jam masuk tidak valid.');
  var now = nowJ_(), today = now.substring(0, 10), key = periodKey_(today);
  var sh = absenSheet_(key, true);
  // idempoten: id yang sama tidak disimpan dua kali
  var dup = findRowById_(sh, ABSEN_HDR, id);
  if (dup) return { ok: true, duplicate: true };
  var open = findOpen_(u.id, now, true);
  if (open) throw fail_('Anda belum absen Pulang untuk Masuk tanggal ' + open.o.tanggal + '. Absen Pulang dulu, atau minta atasan mengoreksi.');
  var cfg = getConfig_();
  var g = geoCheck_(p, cfg);
  var fotoId = savePhoto_(p.foto, key, today + '_' + u.id + '_masuk');
  var flag = '';
  flag = addFlag_(flag, g.flag);
  if (jamBeda_(p.jam, now)) flag = addFlag_(flag, 'JAM_BEDA');
  if (gpsCuriga_(u.id, p, g, now)) flag = addFlag_(flag, 'GPS_CURIGA');
  if (shift === 'L' || (shift !== 'R' && jadwalFor_(u.id, today) === 'L')) flag = addFlag_(flag, 'JADWAL_L');
  appendObj_(sh, ABSEN_HDR, {
    id: id, tanggal: today, userId: u.id, nama: u.nama, unit: u.unit, shift: shift,
    jamMasuk: p.jam, jamPulang: '', tglPulang: '', fotoMasuk: fotoId, fotoPulang: '',
    latMasuk: g.lat, lngMasuk: g.lng, latPulang: '', lngPulang: '', jarakMasuk: g.jarak, jarakPulang: '',
    flag: flag, serverMasuk: now, serverPulang: '', catatan: '', pulangId: '', noteMasuk: noteClean_(p.note), notePulang: ''
  });
  return { ok: true };
}

function actPulang_(u, p) {
  var id = String(p.id || '');
  if (!/^[A-Za-z0-9_-]{8,64}$/.test(id)) throw fail_('ID absen tidak valid.');
  if (!validJam_(p.jam)) throw fail_('Jam pulang tidak valid.');
  var now = nowJ_();
  // idempoten
  var today = now.substring(0, 10), k = periodKey_(today);
  var keys = [k, prevKey_(k)];
  for (var a = 0; a < keys.length; a++) {
    var s0 = absenSheet_(keys[a], false);
    if (!s0) continue;
    var tl = readTail_(s0, ABSEN_HDR, TAIL_ROWS);
    for (var b = 0; b < tl.length; b++) if (tl[b].o.pulangId === id) return { ok: true, duplicate: true };
  }
  var open = findOpen_(u.id, now, true);
  if (!open) throw fail_('Belum ada absen Masuk yang aktif.');
  var cfg = getConfig_();
  var g = geoCheck_(p, cfg);
  var fotoId = savePhoto_(p.foto, open.key, today + '_' + u.id + '_pulang');
  var o = open.o;
  o.jamPulang = p.jam; o.tglPulang = today; o.fotoPulang = fotoId;
  o.latPulang = g.lat; o.lngPulang = g.lng; o.jarakPulang = g.jarak;
  o.serverPulang = now; o.pulangId = id; o.notePulang = noteClean_(p.note);
  o.flag = addFlag_(o.flag, g.flag);
  if (jamBeda_(p.jam, now)) o.flag = addFlag_(o.flag, 'JAM_BEDA');
  if (gpsCuriga_(u.id, p, g, now)) o.flag = addFlag_(o.flag, 'GPS_CURIGA');
  if (durMenit_(o) === null) o.flag = addFlag_(o.flag, 'JAM_BEDA');
  writeRow_(open.sh, ABSEN_HDR, open.row, o);
  return { ok: true };
}

/** Catatan alasan dari karyawan saat absen (mis. terlambat / pulang awal), maks 200 karakter. */
function noteClean_(v) { return String(v || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '').substring(0, 200); }
function durMenit_(o) {
  if (!o.jamMasuk || !o.jamPulang || !o.tglPulang) return null;
  var d = utcMin_(o.tglPulang, o.jamPulang) - utcMin_(o.tanggal, o.jamMasuk);
  if (d < 0 || d > 36 * 60) return null;
  return d;
}
function pubRecord_(o) {
  return {
    id: o.id, tanggal: o.tanggal, userId: o.userId, nama: o.nama, unit: o.unit, shift: o.shift,
    jamMasuk: o.jamMasuk, jamPulang: o.jamPulang, tglPulang: o.tglPulang,
    flag: o.flag, catatan: o.catatan, noteMasuk: o.noteMasuk || '', notePulang: o.notePulang || '', durasi: durMenit_(o),
    jarakMasuk: o.jarakMasuk, jarakPulang: o.jarakPulang,
    latMasuk: o.latMasuk, lngMasuk: o.lngMasuk, latPulang: o.latPulang, lngPulang: o.lngPulang,
    fotoM: !!o.fotoMasuk && o.fotoMasuk !== 'dihapus', fotoP: !!o.fotoPulang && o.fotoPulang !== 'dihapus',
    fotoDihapus: o.fotoMasuk === 'dihapus' || o.fotoPulang === 'dihapus',
    open: isOpen_(o)
  };
}

/* ====================== LAPORAN HARIAN ====================== */
function actSaveLaporan_(u, p) {
  var tgl = String(p.tanggal || '');
  if (!validDate_(tgl)) throw fail_('Tanggal tidak valid.');
  var shift = String(p.shift || '').toUpperCase();
  if (SHIFTS.indexOf(shift) < 0) throw fail_('Pilih shift untuk laporan ini.');
  var today = nowJ_().substring(0, 10);
  if (tgl > today || tgl < addDays_(today, -LAPOR_HARI)) throw fail_('Laporan hanya bisa diisi/diubah untuk ' + LAPOR_HARI + ' hari terakhir.');
  var isi = String(p.isi || '').substring(0, 4000).trim();
  if (!isi) throw fail_('Isi laporan masih kosong.');
  var sh = laporSheet_(periodKey_(tgl), true);
  var id = u.id + '_' + tgl + '_' + shift;
  var f = findRowById_(sh, LAPOR_HDR, id);
  var o = { id: id, tanggal: tgl, userId: u.id, nama: u.nama, isi: isi, updatedAt: nowJ_(), shift: shift };
  if (f) writeRow_(sh, LAPOR_HDR, f.row, o); else appendObj_(sh, LAPOR_HDR, o);
  return { ok: true };
}
/** Hapus laporan milik sendiri (batas hari sama dengan mengubah). Shift kosong = laporan lama. */
function actHapusLaporan_(u, p) {
  var tgl = String(p.tanggal || '');
  if (!validDate_(tgl)) throw fail_('Tanggal tidak valid.');
  var shift = String(p.shift || '').toUpperCase();
  if (shift && SHIFTS.indexOf(shift) < 0) throw fail_('Shift tidak valid.');
  var today = nowJ_().substring(0, 10);
  if (tgl > today || tgl < addDays_(today, -LAPOR_HARI)) throw fail_('Laporan hanya bisa dihapus untuk ' + LAPOR_HARI + ' hari terakhir.');
  var sh = laporSheet_(periodKey_(tgl), false);
  if (!sh) return { ok: true };
  var f = findRowById_(sh, LAPOR_HDR, u.id + '_' + tgl + '_' + shift);
  if (!f && !shift) f = findRowById_(sh, LAPOR_HDR, u.id + '_' + tgl);
  if (f) sh.deleteRow(f.row);
  return { ok: true };
}
/** Peta laporan: kunci userId_tanggal_shift (shift kosong = laporan lama sebelum ada pembagian shift). */
function laporanMap_(key, userId) {
  var sh = laporSheet_(key, false);
  var m = {};
  if (!sh) return m;
  var ck = userId ? 'LP:' + key + ':' + userId : '';
  if (ck) { var hit = cGet_(ck); if (hit) return hit; }
  var rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (!userId || rows[i].userId === userId) m[rows[i].userId + '_' + rows[i].tanggal + '_' + (rows[i].shift || '')] = rows[i].isi;
  }
  if (ck) cPut_(ck, m, CACHE_USER_SEC);
  return m;
}

/* ====================== STATE / RIWAYAT / REKAP ====================== */
function actState_(u) {
  var now = nowJ_(), today = now.substring(0, 10);
  var key = periodKey_(today);
  var open = findOpen_(u.id, now, false);
  var recs = [];
  var sh = absenSheet_(key, false);
  if (sh) {
    var tail = readTail_(sh, ABSEN_HDR, TAIL_ROWS);
    for (var i = 0; i < tail.length; i++) {
      var o = tail[i].o;
      if (o.userId === u.id && (o.tanggal === today || o.tglPulang === today)) recs.push(pubRecord_(o));
    }
  }
  var yRec = open && open.o.tanggal !== today ? pubRecord_(open.o) : null;
  var lap = laporanMap_(key, u.id);
  if (open && open.key !== key) { var l2 = laporanMap_(open.key, u.id); for (var kk in l2) lap[kk] = l2[kk]; }
  var cfg = getConfig_();
  var lapAll = {};
  for (var lk in lap) { var pp = lk.substring(u.id.length + 1); var tt = pp.substring(0, 10), ss2 = pp.substring(11); lapAll[tt + '_' + ss2] = lap[lk]; }
  return {
    me: pubUserFull_(u), now: now, today: today, period: periodRange_(key),
    open: open ? pubRecord_(open.o) : null, todayRecords: recs, olderOpen: yRec,
    laporan: lapAll, lokasi: cfg.lokasi, defaultRadius: DEFAULT_RADIUS, units: getUnits_(), areas: getAreas_(),
    counts: u.role === 'admin' ? adminCounts_() : null,
    jadwalHariIni: jadwalFor_(u.id, today), jadwalBesok: jadwalFor_(u.id, addDays_(today, 1))
  };
}

function summarize_(rows, users) {
  var map = {}, order = [];
  function ensure(r) {
    if (!map[r.userId]) {
      map[r.userId] = { userId: r.userId, nama: r.nama, unit: r.unit, hari: 0, menit: 0, P: 0, S: 0, D: 0, M: 0, R: 0, L: 0, cek: 0, belum: 0, tidak: 0 };
      order.push(r.userId);
    }
    return map[r.userId];
  }
  if (users) {
    for (var i = 0; i < users.length; i++) ensure({ userId: users[i].id, nama: users[i].nama, unit: users[i].unit });
  }
  for (var j = 0; j < rows.length; j++) {
    var r = rows[j], s = ensure(r);
    if (hasFlag_(r.flag, 'TIDAK_SAH')) { s.tidak++; continue; }
    if (r.shift === 'L') { s.L++; }
    else if (r.jamPulang) {
      s.hari++; if (r.durasi) s.menit += r.durasi;
      if (s[r.shift] !== undefined) s[r.shift]++;
    } else if (hasFlag_(r.flag, 'LUPA_PULANG') || r.open) { s.belum++; if (s[r.shift] !== undefined) s[r.shift]++; }
    var f = r.flag || '';
    for (var k = 0; k < FLAG_CEK.length; k++) {
      if (hasFlag_(f, FLAG_CEK[k]) && !hasFlag_(f, 'DICEK')) { s.cek++; break; }
    }
  }
  var res = [];
  for (var q = 0; q < order.length; q++) res.push(map[order[q]]);
  res.sort(function (a, b) { return a.nama < b.nama ? -1 : a.nama > b.nama ? 1 : 0; });
  return res;
}

function actRiwayat_(u, p) {
  var key = validKey_(p.period) ? p.period : periodKey_(nowJ_().substring(0, 10));
  var rwk = 'RW:' + key + ':' + u.id, rwHit = cGet_(rwk);
  if (rwHit) return rwHit;
  var sh = absenSheet_(key, false);
  var rows = [];
  if (sh) {
    var all = readAll_(sh);
    for (var i = 0; i < all.length; i++) if (all[i].userId === u.id) rows.push(pubRecord_(all[i]));
  }
  rows.sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : a.tanggal > b.tanggal ? -1 : (a.jamMasuk < b.jamMasuk ? 1 : -1); });
  var lap = laporanMap_(key, u.id);
  var rwOut = { period: periodRange_(key), rows: rows, laporan: lap, summary: summarize_(rows, null)[0] || null };
  cPut_(rwk, rwOut, CACHE_RIWAYAT_SEC);
  return rwOut;
}

function actRekap_(u, p) {
  if (!isManager_(u)) throw fail_('Tidak punya akses.');
  var key = validKey_(p.period) ? p.period : periodKey_(nowJ_().substring(0, 10));
  var users = readAll_(karSheet_()).filter(function (x) {
    return x.aktif === 'Y' && canView_(u);
  });
  var sh = absenSheet_(key, false);
  var rows = [];
  if (sh) {
    var all = readAll_(sh);
    for (var i = 0; i < all.length; i++) if (canView_(u)) rows.push(pubRecord_(all[i]));
  }
  rows.sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : a.tanggal > b.tanggal ? -1 : 0; });
  var lap = laporanMap_(key, null);
  var lapOut = {};
  for (var k in lap) { lapOut[k] = lap[k]; }
  var units = {};
  for (var j = 0; j < users.length; j++) units[users[j].unit] = true;
  return { period: periodRange_(key), rows: rows, laporan: lapOut, summary: summarize_(rows, users), units: Object.keys(units).sort() };
}

function actKoreksi_(u, p) {
  if (!isManager_(u)) throw fail_('Tidak punya akses.');
  var tgl = String(p.tanggal || '');
  if (!validDate_(tgl)) throw fail_('Tanggal tidak valid.');
  var sh = absenSheet_(periodKey_(tgl), false);
  if (!sh) throw fail_('Data tidak ditemukan.');
  var f = findRowById_(sh, ABSEN_HDR, String(p.id || ''));
  if (!f) throw fail_('Data tidak ditemukan.');
  var o = f.o;
  if (!canSee_(u, o.unit)) throw fail_('Tidak punya akses ke unit ini.');
  if (p.tandaiDicek) o.flag = addFlag_(o.flag, 'DICEK');
  if (p.shift) {
    var s = String(p.shift).toUpperCase();
    if (SHIFTS.indexOf(s) < 0) throw fail_('Shift tidak valid.');
    o.shift = s;
  }
  if (p.jamMasuk) { if (!validJam_(p.jamMasuk)) throw fail_('Jam masuk tidak valid.'); o.jamMasuk = p.jamMasuk; }
  if (p.jamPulang) {
    if (!validJam_(p.jamPulang)) throw fail_('Jam pulang tidak valid.');
    var tp = String(p.tglPulang || o.tglPulang || o.tanggal);
    if (!validDate_(tp)) throw fail_('Tanggal pulang tidak valid.');
    o.jamPulang = p.jamPulang; o.tglPulang = tp;
    o.flag = removeFlag_(o.flag, 'LUPA_PULANG');
    if (!o.serverPulang) o.serverPulang = nowJ_();
  }
  o.catatan = String(p.catatan !== undefined ? p.catatan : o.catatan).substring(0, 300);
  o.flag = addFlag_(o.flag, 'KOREKSI');
  o.flag = addFlag_(o.flag, 'DICEK');
  writeRow_(sh, ABSEN_HDR, f.row, o);
  dropUserCache_(o.userId, [periodKey_(tgl)]);
  return { ok: true };
}

/** Tandai absen TIDAK SAH (mis. absen palsu/titipan) atau pulihkan. Baris, foto dan lokasi tetap disimpan sebagai bukti. */
function actTidakSah_(u, p) {
  if (!isManager_(u)) throw fail_('Tidak punya akses.');
  var tgl = String(p.tanggal || '');
  if (!validDate_(tgl)) throw fail_('Tanggal tidak valid.');
  var sh = absenSheet_(periodKey_(tgl), false);
  if (!sh) throw fail_('Data tidak ditemukan.');
  var f = findRowById_(sh, ABSEN_HDR, String(p.id || ''));
  if (!f) throw fail_('Data tidak ditemukan.');
  var o = f.o;
  if (!canSee_(u, o.unit)) throw fail_('Tidak punya akses ke unit ini.');
  var alasan = String(p.alasan || '').replace(/[\r\n]+/g, ' ').trim();
  var stamp = '(' + u.nama + ', ' + nowJ_().substring(0, 16) + ')';
  if (p.pulihkan) {
    if (!hasFlag_(o.flag, 'TIDAK_SAH')) throw fail_('Absen ini tidak ditandai tidak sah.');
    o.flag = removeFlag_(o.flag, 'TIDAK_SAH');
    o.catatan = ('Dipulihkan ' + stamp + (alasan ? ': ' + alasan : '')).substring(0, 300);
  } else {
    if (alasan.length < 5) throw fail_('Tulis alasan (minimal 5 huruf).');
    o.flag = addFlag_(o.flag, 'TIDAK_SAH');
    o.catatan = ('Tidak sah ' + stamp + ': ' + alasan).substring(0, 300);
  }
  o.flag = addFlag_(o.flag, 'DICEK');
  writeRow_(sh, ABSEN_HDR, f.row, o);
  dropUserCache_(o.userId, [periodKey_(tgl)]);
  return { ok: true };
}

function actFoto_(u, p) {
  var tgl = String(p.tanggal || '');
  if (!validDate_(tgl)) throw fail_('Tanggal tidak valid.');
  var sh = absenSheet_(periodKey_(tgl), false);
  if (!sh) throw fail_('Data tidak ditemukan.');
  var f = findRowById_(sh, ABSEN_HDR, String(p.id || ''));
  if (!f) throw fail_('Data tidak ditemukan.');
  var o = f.o;
  if (o.userId !== u.id && !canView_(u)) throw fail_('Tidak punya akses.');
  var fid = p.which === 'pulang' ? o.fotoPulang : o.fotoMasuk;
  if (!fid) throw fail_('Foto tidak ada.');
  if (fid === 'dihapus') throw fail_('Foto sudah dihapus otomatis (lewat masa simpan).');
  var blob = DriveApp.getFileById(fid).getBlob();
  return { dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
}

/* ====================== MANAJEMEN KARYAWAN ====================== */
function actKaryawanList_(u) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var rows = readAll_(karSheet_());
  return { rows: rows.map(function (r) { return { id: r.id, nip: r.nip, nama: r.nama, unit: r.unit, username: r.username, role: r.role, aktif: r.aktif, email: r.email || '', hp: r.hp || '' }; }) };
}
function actKaryawanSave_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var d = p.data || {};
  var nama = String(d.nama || '').trim(), username = String(d.username || '').trim().toLowerCase();
  if (!nama || !/^[a-z0-9._-]{3,30}$/.test(username)) throw fail_('Nama wajib diisi dan username 3-30 karakter (huruf kecil/angka).');
  var role = ['admin', 'atasan', 'karyawan'].indexOf(d.role) >= 0 ? d.role : 'karyawan';
  var sh = karSheet_();
  var rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].username === username && rows[i].id !== d.id) throw fail_('Username sudah dipakai.');
  }
  if (d.id) {
    var f = findRowById_(sh, KARYAWAN_HDR, d.id);
    if (!f) throw fail_('Karyawan tidak ditemukan.');
    if (f.o.id === u.id && (d.aktif === 'N' || role !== 'admin')) throw fail_('Tidak dapat menonaktifkan/menurunkan akun Anda sendiri.');
    f.o.nip = String(d.nip || ''); f.o.nama = nama; f.o.unit = addUnit_(d.unit); f.o.username = username;
    f.o.role = role; f.o.aktif = d.aktif === 'N' ? 'N' : 'Y';
    if (d.email !== undefined) { if (!validEmail_(String(d.email).trim())) throw fail_('Format email tidak valid.'); f.o.email = String(d.email).trim().toLowerCase(); }
    if (d.hp !== undefined) f.o.hp = normWa_(d.hp);
    if (d.password) {
      if (String(d.password).length < 6) throw fail_('Password minimal 6 karakter.');
      var salt = randomSalt_(); f.o.salt = salt; f.o.hash = hash_(salt, String(d.password)); f.o.wajibGanti = 'Y';
    }
    writeRow_(sh, KARYAWAN_HDR, f.row, f.o);
    CacheService.getScriptCache().remove('U:' + f.o.id);
    return { ok: true };
  }
  var pw = String(d.password || d.nip || '123456');
  saveKaryawanRow_(sh, { nip: String(d.nip || ''), nama: nama, unit: addUnit_(d.unit), username: username, role: role, aktif: 'Y', email: validEmail_(String(d.email || '').trim()) ? String(d.email || '').trim().toLowerCase() : '', hp: normWa_(d.hp) }, pw, true);
  return { ok: true, password: pw };
}
/** Impor massal: baris {nip,nama,unit,username,role,password}. Password awal default = NIP. */
function actKaryawanImport_(u, p) {
  if (u.role !== 'admin') throw fail_('Hanya admin.');
  var list = p.rows || [];
  if (list.length > 500) throw fail_('Maksimal 500 baris per impor.');
  var sh = karSheet_();
  var exist = {};
  var rows = readAll_(sh);
  for (var i = 0; i < rows.length; i++) exist[rows[i].username] = true;
  var made = [], skipped = [];
  for (var j = 0; j < list.length; j++) {
    var d = list[j];
    var nama = String(d.nama || '').trim(), un = String(d.username || '').trim().toLowerCase();
    if (!nama || !/^[a-z0-9._-]{3,30}$/.test(un) || exist[un]) { skipped.push(un || nama || ('baris ' + (j + 1))); continue; }
    var pw = String(d.password || d.nip || '123456');
    var role = ['admin', 'atasan', 'karyawan'].indexOf(d.role) >= 0 ? d.role : 'karyawan';
    saveKaryawanRow_(sh, { nip: String(d.nip || ''), nama: nama, unit: addUnit_(d.unit), username: un, role: role, aktif: 'Y', email: validEmail_(String(d.email || '').trim()) ? String(d.email || '').trim().toLowerCase() : '', hp: normWa_(d.hp) }, pw, true);
    exist[un] = true; made.push(un);
  }
  return { ok: true, dibuat: made.length, dilewati: skipped };
}

/* ====================== RETENSI FOTO ====================== */
function hapusFotoLama() {
  var cfg = getConfig_();
  var cutoff = addDays_(nowJ_().substring(0, 10), -cfg.retensiFotoHari);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  var t0 = Date.now(), n = 0;
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    if (sh.getName().indexOf(PFX_ABSEN) !== 0) continue;
    var last = sh.getLastRow();
    if (last < 2) continue;
    var vals = sh.getRange(2, 1, last - 1, ABSEN_HDR.length).getValues();
    var cm = ABSEN_HDR.indexOf('fotoMasuk'), cp = ABSEN_HDR.indexOf('fotoPulang'), ct = ABSEN_HDR.indexOf('tanggal');
    for (var i = 0; i < vals.length; i++) {
      if (Date.now() - t0 > 4.5 * 60 * 1000) { Logger.log('Waktu habis, dilanjutkan besok. Dihapus: ' + n); return; }
      var tgl = str_(vals[i][ct]);
      if (!tgl || tgl >= cutoff) continue;
      var changed = false;
      [cm, cp].forEach(function (c) {
        var fid = str_(vals[i][c]);
        if (fid && fid !== 'dihapus') {
          try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) { /* sudah hilang */ }
          sh.getRange(i + 2, c + 1).setNumberFormat('@').setValue('dihapus');
          changed = true; n++;
        }
      });
    }
  }
  Logger.log('Foto dihapus: ' + n + ' (lebih tua dari ' + cutoff + ')');
}

/* ====================== ROUTER ====================== */
/* ====================== CACHE PER PENGGUNA ====================== */
var CACHE_USER_SEC = 300;       // laporan per pengguna
var CACHE_RIWAYAT_SEC = 120;    // riwayat per pengguna
function cGet_(k) { try { var v = CacheService.getScriptCache().get(k); return v ? JSON.parse(v) : null; } catch (e) { return null; } }
function cPut_(k, obj, sec) { try { var s = JSON.stringify(obj); if (s.length < 90000) CacheService.getScriptCache().put(k, s, sec); } catch (e) { /* cache hanya percepatan */ } }
/** Buang cache riwayat & laporan satu pengguna (periode berjalan, sebelumnya, dan periode tambahan). */
function dropUserCache_(userId, extraKeys) {
  try {
    var k = periodKey_(nowJ_().substring(0, 10)), ks = [k, prevKey_(k)].concat(extraKeys || []);
    var c = CacheService.getScriptCache();
    for (var i = 0; i < ks.length; i++) { c.remove('RW:' + ks[i] + ':' + userId); c.remove('LP:' + ks[i] + ':' + userId); }
  } catch (e) { /* abaikan */ }
}

/* ====================== ARSIP BULAN LAMA ======================
 * Satu spreadsheet maksimal 10 juta sel. Tab bulan lama dapat dipindah ke file arsip per tahun
 * ("Arsip Absensi RSI - <tahun>", dibuat otomatis di Drive Anda).
 * Jalankan manual dari editor Apps Script:
 *   1) arsipkanBulanLama()            -> hanya MENYALIN (aman, tidak menghapus apa pun)
 *   2) buka file arsip, periksa isinya
 *   3) arsipkanDanHapusBulanLama()    -> menyalin lagi bila perlu, memastikan jumlah baris sama, baru menghapus tab asli
 */
var ARSIP_BULAN_TAHAN = 14;     // tab yang lebih tua dari 14 periode dipindah
function arsipBulanLama_(hapus) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  var cut = periodKey_(nowJ_().substring(0, 10));
  for (var i = 0; i < ARSIP_BULAN_TAHAN; i++) cut = prevKey_(cut);
  var all = ss.getSheets(), todo = [];
  for (var s = 0; s < all.length; s++) {
    var m = /^(Absensi|Laporan)_(\d{4}-\d{2})$/.exec(all[s].getName());
    if (m && m[2] < cut) todo.push({ sh: all[s], name: all[s].getName(), year: m[2].substring(0, 4) });
  }
  var res = { batas: cut, ditemukan: todo.length, disalin: 0, dihapus: 0, dilewati: 0 }, dest = {};
  for (var t = 0; t < todo.length; t++) {
    var it = todo[t], d = dest[it.year];
    if (!d) {
      var id = props.getProperty('ARSIP_' + it.year);
      if (id) { try { d = SpreadsheetApp.openById(id); } catch (e) { d = null; } }
      if (!d) { d = SpreadsheetApp.create('Arsip Absensi RSI - ' + it.year); props.setProperty('ARSIP_' + it.year, d.getId()); Logger.log('Dibuat file arsip ' + it.year + ': ' + d.getUrl()); }
      dest[it.year] = d;
    }
    var copy = d.getSheetByName(it.name);
    if (!copy) { copy = it.sh.copyTo(d); copy.setName(it.name); res.disalin++; Logger.log('Disalin: ' + it.name); }
    var same = copy.getLastRow() === it.sh.getLastRow() && copy.getLastColumn() === it.sh.getLastColumn();
    if (!same) { res.dilewati++; Logger.log('PERIKSA: jumlah baris/kolom ' + it.name + ' berbeda di arsip; tab asli tidak dihapus.'); continue; }
    if (hapus) { ss.deleteSheet(it.sh); res.dihapus++; Logger.log('Dihapus dari file utama: ' + it.name); }
  }
  Logger.log('Arsip selesai: ' + JSON.stringify(res));
  return res;
}
function arsipkanBulanLama() { return arsipBulanLama_(false); }
function arsipkanDanHapusBulanLama() { return arsipBulanLama_(true); }


/* ====================== JADWAL (rencana shift) ====================== */
function addDays_(d, n) {
  var p = d.split('-'); var t = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n));
  return t.getUTCFullYear() + '-' + pad_(t.getUTCMonth() + 1) + '-' + pad_(t.getUTCDate());
}
function nextKey_(key) {
  var p = key.split('-'); var y = +p[0], m = +p[1] + 1; if (m > 12) { m = 1; y += 1; }
  return y + '-' + pad_(m);
}
/** Peta {tanggal: shift} milik satu pengguna pada satu periode (di-cache 6 jam). */
/** Normalisasi isi jadwal: '' (kosong), 'L' (libur), satu shift, atau dobel 'P+S' (maks 2 shift berbeda, tanpa Libur). null = tidak valid. */
function jadwalNorm_(v) {
  var s = String(v || '').toUpperCase().replace(/\s/g, '');
  if (!s) return '';
  if (s === 'L') return 'L';
  var a = s.split('+');
  if (a.length > 2) return null;
  for (var i = 0; i < a.length; i++) if (SHIFTS_PICK.indexOf(a[i]) < 0) return null;
  if (a.length === 2 && a[0] === a[1]) return null;
  return a.join('+');
}
function jadwalMap_(userId, key) {
  var cache = CacheService.getScriptCache(), ck = 'JD_' + userId + '_' + key;
  var hit = cache.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e0) { /* baca ulang */ } }
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PFX_JADWAL + key);
  var map = {};
  if (sh) {
    var rows = readAll_(sh);
    for (var i = 0; i < rows.length; i++) if (rows[i].userId === userId && rows[i].shift) map[rows[i].tanggal] = rows[i].shift;
  }
  try { cache.put(ck, JSON.stringify(map), 21600); } catch (e1) { /* abaikan */ }
  return map;
}
function jadwalFor_(userId, dateStr) { return jadwalMap_(userId, periodKey_(dateStr))[dateStr] || ''; }
function actJadwal_(u, p) {
  var today = nowJ_().substring(0, 10);
  var key = validKey_(p.key) ? p.key : periodKey_(today);
  return { period: periodRange_(key), today: today, jadwal: jadwalMap_(u.id, key), area: areaMapUser_(u.id, key), areas: getAreas_() };
}
/** Jadwal rencana shift semua karyawan aktif (untuk Koord./Admin): {period, today, users:[{id,nama,unit}], jadwal:{userId:{tanggal:shift}}} */
function actJadwalTim_(u, p) {
  if (!isManager_(u)) throw fail_('Tidak punya akses.');
  var today = nowJ_().substring(0, 10);
  var key = validKey_(p.key) ? p.key : periodKey_(today);
  var users = readAll_(karSheet_()).filter(function (x) { return x.aktif === 'Y'; });
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PFX_JADWAL + key);
  var map = {}, rows = sh ? readAll_(sh) : [];
  for (var i = 0; i < rows.length; i++) {
    if (!rows[i].shift) continue;
    (map[rows[i].userId] = map[rows[i].userId] || {})[rows[i].tanggal] = rows[i].shift;
  }
  var outU = users.map(function (x) { return { id: x.id, nama: x.nama, unit: x.unit || '' }; });
  return { period: periodRange_(key), today: today, users: outU, jadwal: map };
}
function actSaveJadwal_(u, p) {
  var today = nowJ_().substring(0, 10), cur = periodKey_(today);
  var key = String(p.key || '');
  if (!validKey_(key) || (key !== cur && key !== nextKey_(cur))) throw fail_('Periode tidak valid.');
  var per = periodRange_(key), items = p.items || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ensureSheet_(ss, PFX_JADWAL + key, JADWAL_HDR);
  if (sh.getLastColumn() < 4) { sh.getRange(1, 4).setValue('area').setFontWeight('bold').setBackground('#DCE8FA'); sh.getRange(1, 4, sh.getMaxRows(), 1).setNumberFormat('@'); }
  var areas = p.areas || {};
  var last = sh.getLastRow(), idx = {};
  var vals = last >= 2 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]) === u.id) idx[String(vals[i][1])] = i + 2;
  var add = [], n = 0;
  for (var d in items) {
    if (!validDate_(d) || d < per.start || d > per.end) continue;
    if (d < today) continue;                         // hari yang sudah lewat tidak bisa diubah
    var s = jadwalNorm_(items[d]);
    if (s === null) continue;
    var as = areaStr_(areas[d], s);
    if (idx[d]) { sh.getRange(idx[d], 3, 1, 2).setValues([[s, as]]); } else if (s) add.push([u.id, d, s, as]);
    n++;
  }
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 4).setValues(add);
  CacheService.getScriptCache().remove('JD_' + u.id + '_' + key);
  return { ok: true, n: n };
}

function doGet(e) {
  try {
    var p = e.parameter || {};
    var a = p.action;
    if (!a) return out_({ ok: true, app: 'absensi-rsi', time: nowJ_() });
    if (a === 'ping') return out_({ ok: true, time: nowJ_() });
    if (a === 'login') return out_(actLogin_(p));
    if (a === 'cekUsername') return out_(actCekUsername_(p));
    if (a === 'cekDaftar') return out_(actCekDaftar_(p));
    if (a === 'infoPublik') return out_(actInfoPublik_());
    if (a === 'lupaPassword') {
      var lk0 = LockService.getScriptLock(); lk0.waitLock(20000);
      try { return out_(actLupa_(p)); } finally { try { lk0.releaseLock(); } catch (e0) { /* tidak terkunci */ } }
    }
    var u = auth_(p.token);
    switch (a) {
      case 'state': return out_(actState_(u));
      case 'riwayat': return out_(actRiwayat_(u, p));
      case 'rekap': return out_(actRekap_(u, p));
      case 'foto': return out_(actFoto_(u, p));
      case 'profilFoto': return out_(actProfilFoto_(u, p));
      case 'fotoBanyak': return out_(actFotoBanyak_(u, p));
      case 'changePassword': return out_(actChangePassword_(u, p));
      case 'karyawanList': return out_(actKaryawanList_(u));
      case 'pendingList': return out_(actPendingList_(u));
      case 'resetList': return out_(actResetList_(u));
      case 'resetBuat':
        var lk = LockService.getScriptLock(); lk.waitLock(20000);
        try { return out_(actResetBuat_(u, p)); } finally { try { lk.releaseLock(); } catch (e3) { /* tidak terkunci */ } }
      case 'config': { var cfgOut = getConfig_(); cfgOut.waGatewaySet = !!waToken_(); if (u.role !== 'admin') { delete cfgOut.emailRekap; delete cfgOut.emailRekapTerakhir; delete cfgOut.emailRekapTengah; } return out_(cfgOut); }
      case 'jaga': return out_(actJaga_(u));
      case 'jadwal': return out_(actJadwal_(u, p));
      case 'jadwalTim': return out_(actJadwalTim_(u, p));
      case 'semangat': return out_(actSemangat_());
      default: return out_({ error: 'Aksi tidak dikenal: ' + a });
    }
  } catch (err) {
    return out_({ error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var p = JSON.parse(e.postData.contents);
    var r;
    if (p.action === 'signup' || p.action === 'lupaPassword') {   // publik (tanpa login)
      lock.waitLock(25000);
      r = p.action === 'signup' ? actSignup_(p) : actLupa_(p);
      return out_(r);
    }
    var u = auth_(p.token);
    lock.waitLock(25000);
    switch (p.action) {
      case 'masuk': r = actMasuk_(u, p); CacheService.getScriptCache().remove('JAGA'); break;
      case 'pulang': r = actPulang_(u, p); CacheService.getScriptCache().remove('JAGA'); break;
      case 'saveLaporan': r = actSaveLaporan_(u, p); break;
      case 'hapusLaporan': r = actHapusLaporan_(u, p); break;
      case 'saveJadwal': r = actSaveJadwal_(u, p); break;
      case 'koreksi': r = actKoreksi_(u, p); CacheService.getScriptCache().remove('JAGA'); break;
      case 'tidakSah': r = actTidakSah_(u, p); CacheService.getScriptCache().remove('JAGA'); break;
      case 'saveConfig': r = actSaveConfig_(u, p); break;
      case 'kirimRekap': r = actKirimRekap_(u, p); break;
      case 'saveSemangat': r = actSaveSemangat_(u, p); break;
      case 'karyawanSave': r = actKaryawanSave_(u, p); break;
      case 'karyawanImport': r = actKaryawanImport_(u, p); break;
      case 'karyawanApprove': r = actApprove_(u, p); break;
      case 'saveFotoProfil': r = actSaveFotoProfil_(u, p); break;
      case 'saveProfil': r = actSaveProfil_(u, p); break;
      case 'areaSave': r = actAreaSave_(u, p); break;
      case 'areaHapus': r = actAreaHapus_(u, p); break;
      case 'unitSave': r = actUnitSave_(u, p); break;
      case 'unitHapus': r = actUnitHapus_(u, p); break;
      default: r = { error: 'Aksi tidak dikenal: ' + p.action };
    }
    if (r && !r.error) dropUserCache_(u.id);   // data pengguna ini berubah: cache riwayat/laporannya dibuang
    return out_(r);
  } catch (err) {
    return out_({ error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* tidak terkunci */ }
  }
}

/* ==== BERSIHKAN DATA UJI COBA (jalankan SEKALI dari editor Apps Script sebelum dipakai resmi) ====
 * Langkah: ubah KONFIRMASI jadi 'HAPUS' (dan HAPUS_AKUN_UJI jika akun uji ingin ikut dibuang),
 * pilih fungsi bersihkanDataUji, klik Run, lalu kembalikan KONFIRMASI ke ''.
 * Yang dihapus : semua sheet Absensi_*, Laporan_*, Jadwal_*, isi ResetReq, dan semua foto absen di Drive.
 * Yang tetap   : Config (lokasi RS, email), Unit, akun karyawan (kecuali HAPUS_AKUN_UJI = true; admin tidak pernah dihapus). */
function bersihkanDataUji() {
  var KONFIRMASI = '';            // <- ubah jadi 'HAPUS' untuk menjalankan
  var HAPUS_AKUN_UJI = false;     // true = hapus semua akun selain role admin (daftar ulang / import karyawan asli)
  if (KONFIRMASI !== 'HAPUS') { Logger.log('Dibatalkan. Ubah KONFIRMASI menjadi \'HAPUS\' bila yakin.'); return; }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var n = 0;
  ss.getSheets().forEach(function (sh) {
    var nm = sh.getName();
    if (nm.indexOf(PFX_ABSEN) === 0 || nm.indexOf(PFX_LAPOR) === 0 || nm.indexOf(PFX_JADWAL) === 0) { ss.deleteSheet(sh); n++; }
  });
  var rs = ss.getSheetByName(SH_RESET);
  if (rs && rs.getLastRow() > 1) rs.deleteRows(2, rs.getLastRow() - 1);
  var fl = 0, root = ensureFolder_(), subs = root.getFolders();
  while (subs.hasNext()) { subs.next().setTrashed(true); fl++; }
  var files = root.getFiles();
  while (files.hasNext()) { files.next().setTrashed(true); fl++; }
  var ak = 0;
  if (HAPUS_AKUN_UJI) {
    var ks = karSheet_(), v = ks.getDataRange().getValues(), h = v[0], ir = h.indexOf('role'), iu = h.indexOf('id');
    var fs = ss.getSheetByName(SH_FOTO);
    for (var i = v.length - 1; i >= 1; i--) {
      if (v[i][ir] !== 'admin') { ks.deleteRow(i + 1); ak++; }
    }
    if (fs && fs.getLastRow() > 1) fs.deleteRows(2, fs.getLastRow() - 1);
  }
  Logger.log('Selesai: ' + n + ' sheet data dihapus, ' + fl + ' item Drive dibuang ke sampah, ' + ak + ' akun dihapus.');
}
