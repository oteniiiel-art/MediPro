/**
 * MediProc — Support Rumah Sakit (Dexa Arfindo Pratama)
 * Backend: Login + Database Spreadsheet + Upload nota ke Google Drive
 *
 * SETUP: Spreadsheet baru -> Extensions > Apps Script -> paste file ini
 * -> jalankan fungsi setup() sekali -> Deploy > New deployment > Web app
 *    (Execute as: Me, Who has access: Anyone) -> salin URL /exec
 */
const COLS = ['ID','Timestamp','Tanggal','RumahSakit','Kota','Unit','Jenis','Deskripsi','Jumlah','Nilai','NoNota','Status','PIC','Telepon','Berkas','DibuatOleh','DiubahOleh','DiubahPada'];
const SHEETS = {
  Support: COLS,
  Users: ['Username','PasswordHash','Nama','Role','Aktif'],
  Log: ['Waktu','User','Aksi','Detail']
};
const ROOT_FOLDER_NAME = 'Support RS - Dexa Arfindo Pratama';
const SHARE_LINK = false;      // true = berkas bisa dibuka siapa pun yang punya link
const SESSION_SEC = 21600;     // sesi login 6 jam
const MAX_FAIL = 5;            // gagal login sebelum diblokir 10 menit

// ---------- SETUP ----------
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const P = PropertiesService.getScriptProperties();
  P.setProperty('SS_ID', ss.getId());
  if (!P.getProperty('SALT')) P.setProperty('SALT', Utilities.getUuid());
  Object.keys(SHEETS).forEach(n => {
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) {
      sh.appendRow(SHEETS[n]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, SHEETS[n].length).setFontWeight('bold');
    }
    if (n === 'Support') sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@'); // semua teks
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  root_();
  if (ss.getSheetByName('Users').getLastRow() < 2) {
    const pw = Utilities.getUuid().slice(0, 8);
    tambahUser('admin', pw, 'Administrator', 'Admin');
    Logger.log('User admin dibuat. Username: admin | Password: ' + pw + ' (segera simpan / ganti)');
  }
}

// Jalankan dari editor untuk menambah / reset user. Role: Admin atau User
function tambahUser(username, password, nama, role) {
  const sh = ss_().getSheetByName('Users');
  const key = String(username).toLowerCase();
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === key) {   // reset password user yang sudah ada
      sh.getRange(i + 1, 2).setValue(sha_(password));
      Logger.log('Password ' + key + ' diperbarui'); return;
    }
  }
  sh.appendRow([key, sha_(password), nama, role || 'User', 'Ya']);
  Logger.log('User ' + key + ' ditambahkan');
}

// ---------- HELPERS ----------
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function ss_() { return SpreadsheetApp.openById(prop_('SS_ID')); }
function sha_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, prop_('SALT') + s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function root_() {
  let id = prop_('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(ROOT_FOLDER_NAME);
  PropertiesService.getScriptProperties().setProperty('ROOT_ID', f.getId());
  return f;
}
function sub_(name) {
  const root = root_(), n = String(name || 'Tanpa RS').replace(/[\\\/:*?"<>|]/g, '-').slice(0, 80);
  const it = root.getFoldersByName(n);
  return it.hasNext() ? it.next() : root.createFolder(n);
}
function log_(user, aksi, detail) {
  ss_().getSheetByName('Log').appendRow([new Date(), user, aksi, detail || '']);
}
function auth_(token) {
  if (!token) return null;
  const v = CacheService.getScriptCache().get('tok_' + token);
  return v ? JSON.parse(v) : null;
}

// ---------- ROUTER ----------
function doGet(e) { return handle_(e.parameter || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (x) { return out_({ status: 'error', message: 'Request tidak valid' }); }
  return handle_(p);
}

function handle_(p) {
  try {
    if (p.action === 'ping') return out_({ status: 'ok' });
    if (p.action === 'login') return out_(login_(p));
    const user = auth_(p.token);
    if (!user) return out_({ status: 'unauth', message: 'Sesi berakhir, silakan masuk lagi' });

    if (p.action === 'logout') {
      CacheService.getScriptCache().remove('tok_' + p.token);
      return out_({ status: 'ok' });
    }
    if (p.action === 'getData') return out_({ status: 'ok', rows: readAll_() });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      switch (p.action) {
        case 'uploadFile': return out_(upload_(p, user));
        case 'addRow':     return out_(add_(p, user));
        case 'updateRow':  return out_(update_(p, user));
        case 'deleteRow':  return out_(delete_(p, user));
      }
    } finally { lock.releaseLock(); }
    return out_({ status: 'error', message: 'Aksi tidak dikenal' });
  } catch (err) {
    return out_({ status: 'error', message: String(err.message || err) });
  }
}

// ---------- AUTH ----------
function login_(p) {
  const cache = CacheService.getScriptCache();
  const uname = String(p.username || '').trim().toLowerCase();
  const failKey = 'fail_' + uname;
  if (Number(cache.get(failKey) || 0) >= MAX_FAIL)
    return { status: 'error', message: 'Terlalu banyak percobaan. Coba lagi dalam 10 menit.' };
  const rows = ss_().getSheetByName('Users').getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]).toLowerCase() === uname && r[1] === sha_(String(p.password || '')) && String(r[4]) !== 'Tidak') {
      const token = Utilities.getUuid() + Utilities.getUuid();
      const user = { username: uname, name: r[2], role: r[3] };
      cache.put('tok_' + token, JSON.stringify(user), SESSION_SEC);
      cache.remove(failKey);
      log_(uname, 'LOGIN');
      return { status: 'ok', token, user, sheetUrl: ss_().getUrl(), folderUrl: root_().getUrl() };
    }
  }
  cache.put(failKey, String(Number(cache.get(failKey) || 0) + 1), 600);
  return { status: 'error', message: 'Username atau password salah.' };
}

// ---------- DATA ----------
function readAll_() {
  const v = ss_().getSheetByName('Support').getDataRange().getValues();
  const h = v.shift();
  return v.filter(r => r[0] !== '').map(r => {
    const o = {}; h.forEach((k, i) => o[k] = r[i] instanceof Date ? Utilities.formatDate(r[i], 'Asia/Jakarta', 'yyyy-MM-dd') : String(r[i]));
    return o;
  });
}
function clean_(d) {
  const o = {};
  COLS.forEach(k => { if (d && d[k] !== undefined && !['ID','Timestamp','DibuatOleh','DiubahOleh','DiubahPada'].includes(k)) o[k] = String(d[k]).slice(0, 5000); });
  return o;
}
function add_(p, user) {
  const sh = ss_().getSheetByName('Support'), d = clean_(p.data);
  if (!d.RumahSakit || !d.Tanggal) throw new Error('Nama RS dan tanggal wajib diisi');
  const id = 'SP-' + Date.now().toString(36).toUpperCase();
  d.ID = id; d.Timestamp = new Date().toISOString(); d.DibuatOleh = user.username;
  sh.appendRow(COLS.map(k => d[k] === undefined ? '' : d[k]));
  log_(user.username, 'TAMBAH', id + ' ' + d.RumahSakit);
  return { status: 'ok', id };
}
function update_(p, user) {
  const sh = ss_().getSheetByName('Support'), d = clean_(p.data);
  const row = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().findIndex(r => r[0] === p.id) + 1;
  if (!row) throw new Error('Data tidak ditemukan');
  d.DiubahOleh = user.username; d.DiubahPada = new Date().toISOString();
  Object.keys(d).forEach(k => sh.getRange(row, COLS.indexOf(k) + 1).setValue(d[k]));
  log_(user.username, 'UBAH', p.id);
  return { status: 'ok' };
}
function delete_(p, user) {
  if (user.role !== 'Admin') throw new Error('Hanya Admin yang dapat menghapus data');
  const sh = ss_().getSheetByName('Support');
  const row = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().findIndex(r => r[0] === p.id) + 1;
  if (!row) throw new Error('Data tidak ditemukan');
  sh.deleteRow(row);
  log_(user.username, 'HAPUS', p.id);
  return { status: 'ok' };
}

// ---------- DRIVE ----------
function upload_(p, user) {
  if (!p.data || !p.name) throw new Error('File kosong');
  const safe = String(p.name).replace(/[\\\/:*?"<>|]/g, '-');
  const fname = [p.tanggal, p.nota, safe].filter(Boolean).join('_');
  const blob = Utilities.newBlob(Utilities.base64Decode(p.data), p.mime || 'application/octet-stream', fname);
  const f = sub_(p.rs).createFile(blob);
  if (SHARE_LINK) f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  log_(user.username, 'UPLOAD', fname);
  return { status: 'ok', id: f.getId(), name: safe, url: f.getUrl() };
}
