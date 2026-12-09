/**
 * ============================================================
 *  GMI Portal Backend (FINAL) — Google Apps Script
 *  PT. Global Mega Indonesia — Generator Laporan Inspeksi Mesin
 * ============================================================
 *  Cara pasang:
 *   1. Buat Google Sheet baru -> Ekstensi -> Apps Script -> tempel file ini.
 *   2. Jalankan fungsi  authorize()  sekali, setujui izin Sheets + Gmail.
 *   3. Deploy -> Deployment baru -> Jenis: Aplikasi web
 *        Jalankan sebagai : Saya
 *        Yang memiliki akses : Siapa saja (Anyone)
 *      (Setiap mengubah kode: Deploy -> Kelola deployment -> Versi baru)
 *   4. Daftar akun Anda lewat portal, lalu jalankan  makeAdmin()  sekali
 *      di editor (email diatur di ADMIN_EMAIL_TO_PROMOTE di bawah).
 * ============================================================
 */

const SHEET_NAME = 'GMI_Users';
const LEGACY_HEADERS = ['id', 'name', 'role', 'email', 'passwordHash', 'salt', 'isAdmin',
                        'verified', 'activationSent', 'activationToken', 'registeredAt', 'verifiedAt'];
// Status akun: pending (approved=FALSE) -> approved (Admin setuju, email aktivasi terkirim) -> aktif (verified=TRUE)
// photo = foto profil (data URL JPEG kecil) | passwordChangedAt = waktu ubah password terakhir (epoch ms)
const HEADERS = LEGACY_HEADERS.concat(['approved', 'approvedAt', 'photo', 'passwordChangedAt', 'nik', 'phone', 'username']);

const SENDER_NAME = 'Admin PT. Global Mega Indonesia';
const ADMIN_EMAIL_TO_PROMOTE = 'gmielectric1507@gmail.com';   // dipakai oleh makeAdmin()
const ALLOWED_PORTAL_PREFIXES = ['https://portal-gmi.my.id/', 'https://luthv34-99.github.io/']; // tautan aktivasi hanya boleh ke portal ini
const DEFAULT_PORTAL_URL = 'https://portal-gmi.my.id/'; // dipakai bila Admin membuka web dari alamat lain (mis. file lokal)

const SESSION_TTL = 21600;     // detik: masa cache (maks 6 jam, batas CacheService); sesi asli disimpan di sheet
const SESSION_IDLE_MS = 3 * 24 * 3600 * 1000;   // sesi berakhir bila 3 hari tidak dipakai (sliding)
const SESSION_TOUCH_SEC = 3600;                 // perbarui "terakhir aktif" paling sering 1x / jam
const SESSION_SHEET = 'GMI_Sessions';
const SESSION_HEADERS = ['tokenHash', 'email', 'createdAt', 'lastSeen'];
const MAX_LOGIN_FAILS = 5;     // percobaan gagal per email
const LOCK_SECONDS = 900;      // 15 menit
const MAX_VERIFY_FAILS = 20;   // percobaan token salah (global) per 10 menit
const PASSWORD_CHANGE_INTERVAL_DAYS = 30;  // user hanya boleh ganti password 1x per 30 hari
const PHOTO_MAX_CHARS = 45000;             // batas sel Google Sheets = 50.000 karakter

// ---- Kop laporan (hanya Admin yang boleh mengubah) & database laporan ----
const CONFIG_SHEET = 'GMI_Config';          // key | value  (kop perusahaan resmi)
const REPORT_SHEET = 'GMI_Reports';         // 1 baris = 1 laporan (ringkasan)
const REPORT_DATA_SHEET = 'GMI_ReportData'; // isi laporan (JSON) dipecah per 45.000 karakter
const REPORT_HEADERS = ['id', 'docNo', 'customer', 'machineName', 'ownerEmail', 'ownerName',
                        'createdAt', 'updatedAt', 'chunks', 'sizeChars'];
const DATA_HEADERS = ['reportId', 'idx', 'chunk'];
const CONFIG_HEADERS = ['key', 'value'];
const CHUNK_SIZE = 45000;                   // batas sel Google Sheets = 50.000 karakter
const MAX_REPORT_CHARS = 4000000;           // batas ukuran satu laporan (~4 juta karakter)
const LOGO_MAX_CHARS = 45000;
const KOP_KEYS = ['compName', 'compAddress', 'compPhone', 'logo'];
const MAX_REPORT_LIST = 500;

/* ======================= ENTRY POINTS ======================= */

function doGet(e) { return handle_((e && e.parameter) || {}); }

function doPost(e) {
  let p = {};
  try {
    p = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    p = (e && e.parameter) || {};
  }
  return handle_(p);
}

function handle_(p) {
  let out;
  try {
    switch (String(p.action || 'ping')) {
      case 'ping':              out = { ok: true, message: 'GMI portal backend aktif' }; break;
      case 'register':          out = register_(p); break;
      case 'login':             out = login_(p); break;
      case 'whoami':            out = whoami_(p); break;
      case 'logout':            out = logout_(p); break;
      case 'update_profile':    out = updateProfile_(p); break;       // user: foto profil
      case 'update_profile_info': out = updateProfileInfo_(p); break;   // user: nama, username, NIK, HP
      case 'admin_set_role':    out = adminSetRole_(p); break;        // admin: ubah jabatan/divisi user
      case 'change_password':   out = changePassword_(p); break;      // user: maks 1x / 30 hari
      case 'verify_token':      out = verifyToken_(p); break;
      case 'list':              out = listUsers_(p); break;           // admin
      case 'activate_user':     out = activateUser_(p); break;        // admin
      case 'approve_user':      out = approveUser_(p); break;         // admin (approve + kirim email)
      case 'send_verification': out = sendVerification_(p); break;    // admin (kirim ulang email)
      case 'delete_user':       out = deleteUser_(p); break;          // admin
      case 'get_email_template':    out = getEmailTemplate_(p); break;     // HANYA admin
      case 'set_email_template':    out = setEmailTemplate_(p); break;     // HANYA admin
      case 'preview_email':         out = previewEmail_(p); break;         // HANYA admin
      case 'send_test_email':       out = sendTestEmail_(p); break;        // HANYA admin
      case 'get_kop':           out = getKop_(p); break;              // semua user login
      case 'set_kop':           out = setKop_(p); break;              // HANYA admin
      case 'save_report':       out = saveReport_(p); break;          // user login (simpan/ubah milik sendiri)
      case 'list_reports':      out = listReports_(p); break;         // user: miliknya | admin: semua
      case 'get_report':        out = getReport_(p); break;           // pemilik / admin
      case 'delete_report':     out = deleteReport_(p); break;        // pemilik / admin
      case 'chat_users':           out = chatUsers_(p); break;     // user login: daftar teman chat
      case 'chat_send':            out = chatSend_(p); break;      // user login: kirim pesan
      case 'chat_ping':            out = chatPing_(p); break;      // detak status online
      case 'chat_offline':         out = chatOffline_(p); break;   // keluar dari portal
      case 'chat_delete':          out = chatDelete_(p); break;    // hapus untuk saya / tarik pesan
      case 'chat_file':            out = chatFile_(p); break;      // peserta percakapan: unduh lampiran
      case 'chat_poll':            out = chatPoll_(p); break;      // user login: ambil pesan baru
      case 'chat_summary':         out = chatSummary_(p); break;   // user login: ringkasan percakapan (titik belum dibaca)
      case 'call_config':          out = callConfig_(p); break;    // user login: daftar server ICE (STUN/TURN)
      case 'call_send':            out = callSend_(p); break;      // user login: kirim sinyal panggilan video
      case 'call_poll':            out = callPoll_(p); break;      // user login: ambil sinyal panggilan masuk
      case 'get_attendance_data':  out = attGetData_(p); break;    // user: data + riwayat (admin: semua)
      case 'submit_attendance':    out = attSubmit_(p); break;     // user: absen masuk/pulang (GPS + selfie)
      case 'get_attendance_photo': out = attPhoto_(p); break;      // pemilik / admin: foto bukti
      case 'set_work_config':      out = attConfigSet_(p); break;  // HANYA admin
      case 'shop_get':          out = shopGet_(p); break;
      case 'shop_order_create': out = shopOrderCreate_(p); break;
      case 'shop_order_status': out = shopOrderStatus_(p); break;
      case 'shop_stock_save':   out = shopStockSave_(p); break;
      case 'shop_stock_delete': out = shopStockDelete_(p); break;
      case 'mom_save':          out = momSave_(p); break;      // Minute of Meeting: simpan/ubah milik sendiri
      case 'mom_list':          out = momList_(p); break;      // miliknya | admin: semua
      case 'mom_get':           out = momGet_(p); break;
      case 'mom_delete':        out = momDelete_(p); break;
      case 'elc_me':            out = elcMe_(p); break;
      case 'elc_set_role':      out = elcSetRole_(p); break;   // HANYA Admin ELC: ubah role akun
      case 'elc_acts_get':      out = elcActsGet_(p); break;     // aktivitas milik saya (Admin: semua)
      case 'elc_act_create':    out = elcActCreate_(p); break;   // HANYA Admin ELC: buat & tugaskan
      case 'elc_act_submit':    out = elcActSubmit_(p); break;   // PIC / Admin: submit hasil
      case 'elc_act_delete':    out = elcActDelete_(p); break;   // HANYA Admin ELC
      case 'elc_act_import':    out = elcActImport_(p); break;   // HANYA Admin ELC: pindahkan data lama dari browser
      case 'elc_home_get':      out = elcHomeGet_(p); break;     // konten Beranda divisi (semua tim ELC)
      case 'elc_home_save':     out = elcHomeSave_(p); break;    // HANYA Admin ELC: edit Beranda
      default: out = { ok: false, message: 'Action tidak dikenali: ' + p.action };
    }
  } catch (err) {
    out = { ok: false, message: 'Server error: ' + err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ======================= HELPERS ======================= */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  if (sh.getMaxColumns() < HEADERS.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), HEADERS.length - sh.getMaxColumns());
  }
  const head = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0].map(String);
  if (head.join('|') === HEADERS.join('|')) return sh;

  // Sheet versi lama (12 atau 14 kolom) -> tambahkan kolom baru secara otomatis
  let have = head.length;
  while (have > 0 && head[have - 1] === '') have--;
  const prefixOk = have >= LEGACY_HEADERS.length &&
                   head.slice(0, have).join('|') === HEADERS.slice(0, have).join('|');
  if (prefixOk) {
    migrateSchema_(sh, have);
    return sh;
  }
  throw new Error('Header sheet "' + SHEET_NAME + '" tidak sesuai. Hapus sheet tersebut agar dibuat ulang.');
}

function migrateSchema_(sh, have) {
  for (let c = have; c < HEADERS.length; c++) sh.getRange(1, c + 1).setValue(HEADERS[c]);
  if (have <= LEGACY_HEADERS.length) {   // kolom approved baru ditambahkan: isi untuk akun lama
    const iVerified = LEGACY_HEADERS.indexOf('verified');
    const iSent = LEGACY_HEADERS.indexOf('activationSent');
    const v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      const ok = bool_(v[i][iVerified]) || bool_(v[i][iSent]);
      sh.getRange(i + 1, LEGACY_HEADERS.length + 1).setValue(ok);
    }
  }
}

function rows_() {
  const v = sheet_().getDataRange().getValues();
  return v.slice(1).map(function (r, i) {
    const o = { _row: i + 2 };
    HEADERS.forEach(function (k, c) { o[k] = r[c]; });
    return o;
  });
}

function bool_(x) { return x === true || String(x).toUpperCase() === 'TRUE'; }
function lower_(x) { return String(x || '').trim().toLowerCase(); }
function now_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss') + ' WIB';
}

function hash_(salt, pw) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return d.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function setCell_(row, header, value) {
  sheet_().getRange(row, HEADERS.indexOf(header) + 1).setValue(value);
}

function publicUser_(u, includeToken, self) {
  const o = {
    id: u.id, name: u.name, role: u.role, email: u.email,
    isAdmin: bool_(u.isAdmin), verified: bool_(u.verified),
    activationSent: bool_(u.activationSent), registeredAt: u.registeredAt,
    approved: bool_(u.approved) || bool_(u.verified), approvedAt: u.approvedAt
  };
  if (includeToken) o.activationToken = u.activationToken;
  if (self) {   // data milik user sendiri (tidak dikirim di daftar admin agar ringan)
    o.photo = String(u.photo || '');
    o.nik = String(u.nik || ''); o.phone = String(u.phone || ''); o.username = String(u.username || '');
    const next = nextPasswordChangeMs_(u);
    o.nextPasswordChangeAt = next && next > Date.now() ? new Date(next).toISOString() : '';
  }
  return o;
}

/* ---------- Sesi ---------- */

function sessHash_(t) { return hash_('gmi-session', String(t)); }

function sessSheet_() { return plainSheet_(SESSION_SHEET, SESSION_HEADERS); }

/** Cari baris sesi berdasarkan token. Mengembalikan {row, email, last} atau null. */
function sessFind_(token) {
  const sh = sessSheet_();
  const last = sh.getLastRow();
  if (last < 2) return null;
  const h = sessHash_(token);
  const vals = sh.getRange(2, 1, last - 1, 4).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === h) return { row: i + 2, email: lower_(vals[i][1]), last: Number(vals[i][3]) || 0 };
  }
  return null;
}

/** Hapus semua sesi yang sudah lewat batas tidak aktif. Dipanggil saat login baru. */
function sessPurge_() {
  const sh = sessSheet_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const vals = sh.getRange(2, 1, last - 1, 4).getValues();
  const now = Date.now();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (now - (Number(vals[i][3]) || 0) > SESSION_IDLE_MS) sh.deleteRow(i + 2);
  }
}

function newSession_(email) {
  const t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const now = String(Date.now());
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sessPurge_();
    sessSheet_().appendRow([sessHash_(t), lower_(email), now, now]);
  } finally { lock.releaseLock(); }
  const cache = CacheService.getScriptCache();
  cache.put('sess_' + t, lower_(email), SESSION_TTL);
  cache.put('seen_' + t, '1', SESSION_TOUCH_SEC);
  return t;
}

function sessEnd_(token) {
  const cache = CacheService.getScriptCache();
  cache.remove('sess_' + token); cache.remove('seen_' + token);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const f = sessFind_(token);
    if (f) sessSheet_().deleteRow(f.row);
  } finally { lock.releaseLock(); }
}

/**
 * Sesi bertahan selama dipakai: tiap akses memperbarui "terakhir aktif".
 * Bila 3 hari tidak ada akses sama sekali, sesi berakhir dan user harus login ulang.
 */
function sessionUser_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  let email = cache.get('sess_' + token);
  if (!email || !cache.get('seen_' + token)) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const f = sessFind_(token);
      if (!f) { cache.remove('sess_' + token); cache.remove('seen_' + token); return null; }
      if (Date.now() - f.last > SESSION_IDLE_MS) {
        sessSheet_().deleteRow(f.row);
        cache.remove('sess_' + token); cache.remove('seen_' + token);
        return null;
      }
      sessSheet_().getRange(f.row, 4).setValue(String(Date.now()));
      email = f.email;
      cache.put('sess_' + token, email, SESSION_TTL);
      cache.put('seen_' + token, '1', SESSION_TOUCH_SEC);
    } finally { lock.releaseLock(); }
  }
  const u = rows_().find(function (x) { return lower_(x.email) === email; });
  return (u && bool_(u.verified)) ? u : null;
}

function requireAdmin_(p) {
  const u = sessionUser_(p.sessionToken);
  return (u && bool_(u.isAdmin)) ? u : null;
}

/* ======================= ACTIONS ======================= */

function register_(p) {
  const name = String(p.name || '').trim().slice(0, 80);
  const role = String(p.role || '').trim().slice(0, 80);
  const email = lower_(p.email);
  const pw = String(p.password || '');
  const nik = String(p.nik || '').trim().slice(0, 30);
  const phone = String(p.phone || '').trim().slice(0, 20);
  const username = lower_(p.username);

  if (!name || !role) return { ok: false, message: 'Nama dan jabatan wajib diisi' };
  if (!nik) return { ok: false, message: 'Nomor Induk Karyawan wajib diisi' };
  if (!/^\+?[0-9][0-9 \-]{7,18}$/.test(phone)) return { ok: false, message: 'Nomor handphone tidak valid' };
  if (!/^[a-z0-9._]{3,30}$/.test(username)) return { ok: false, message: 'Username 3-30 karakter: huruf kecil, angka, titik, atau garis bawah' };
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, message: 'Format email tidak valid' };
  if (pw.length < 6) return { ok: false, message: 'Password minimal 6 karakter' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const all = rows_();
    if (all.some(function (u) { return lower_(u.email) === email; })) return { ok: false, message: 'Email sudah terdaftar' };
    if (all.some(function (u) { return lower_(u.username) === username; })) return { ok: false, message: 'Username sudah dipakai' };
    if (all.some(function (u) { return lower_(u.nik) === lower_(nik); })) return { ok: false, message: 'Nomor Induk Karyawan sudah terdaftar' };
    const salt = Utilities.getUuid();
    const token = 'ACT-' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase();
    const sh = sheet_();
    sh.appendRow(['usr_' + Date.now(), name, role, email, hash_(salt, pw), salt,
                  false, false, false, token, now_(), '', false, '', '', '']);
    const r = sh.getLastRow(), c = HEADERS.indexOf('nik') + 1;
    sh.getRange(r, c, 1, 3).setNumberFormat('@').setValues([[nik, phone, username]]);   // teks agar angka 0 di depan tidak hilang
    return { ok: true, message: 'Pendaftaran berhasil, menunggu persetujuan Admin' };
  } finally {
    lock.releaseLock();
  }
}


function login_(p) {
  const email = lower_(p.email);
  const pw = String(p.password || '');
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get('fail_' + email) || '0', 10);

  if (fails >= MAX_LOGIN_FAILS) {
    return { ok: false, message: 'Terlalu banyak percobaan gagal. Coba lagi dalam 15 menit.' };
  }

  const u = rows_().find(function (x) { return lower_(x.email) === email; });
  if (!u || hash_(u.salt, pw) !== u.passwordHash) {
    cache.put('fail_' + email, String(fails + 1), LOCK_SECONDS);
    return { ok: false, message: 'Email atau password salah' };
  }
  if (!bool_(u.verified)) {
    cache.remove('fail_' + email);
    if (!bool_(u.approved)) {
      return { ok: false, message: 'Akun Anda belum disetujui Admin. Mohon tunggu persetujuan.' };
    }
    return { ok: false, message: 'Akun sudah disetujui Admin. Buka email aktivasi lalu klik tautannya atau masukkan kodenya di tab Aktivasi.' };
  }
  cache.remove('fail_' + email);
  return { ok: true, user: publicUser_(u, false, true), token: newSession_(u.email) };
}

function whoami_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  return { ok: true, user: publicUser_(u, false, true) };
}

function logout_(p) {
  if (p.sessionToken) {
    const who = sessionUser_(p.sessionToken);
    if (who) presSet_(who.email, false);
    sessEnd_(p.sessionToken);
  }
  return { ok: true };
}

/* ---------- Profil user ---------- */

function toMs_(x) {
  if (x === '' || x === null || x === undefined) return 0;
  if (Object.prototype.toString.call(x) === '[object Date]') return x.getTime();
  const n = Number(x);
  return isNaN(n) ? 0 : n;
}

/** Waktu (ms) paling awal user boleh mengganti password lagi; 0 = boleh sekarang. */
function nextPasswordChangeMs_(u) {
  const last = toMs_(u.passwordChangedAt);
  return last ? last + PASSWORD_CHANGE_INTERVAL_DAYS * 24 * 3600 * 1000 : 0;
}

/** User mengubah / menghapus foto profilnya sendiri. photo = data URL gambar kecil, atau '' untuk menghapus. */
function updateProfile_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  if (p.photo === undefined || p.photo === null) return { ok: false, message: 'Data foto tidak ada' };

  const photo = String(p.photo);
  if (photo === '') {
    setCell_(me._row, 'photo', '');
    return { ok: true, photo: '', message: 'Foto profil dihapus' };
  }
  if (!/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(photo)) {
    return { ok: false, message: 'Format foto tidak valid (gunakan JPG, PNG, atau WebP)' };
  }
  if (photo.length > PHOTO_MAX_CHARS) {
    return { ok: false, message: 'Ukuran foto terlalu besar setelah diproses. Coba foto lain.' };
  }
  setCell_(me._row, 'photo', photo);
  return { ok: true, photo: photo, message: 'Foto profil diperbarui' };
}

/** User mengubah data profilnya sendiri. Email & jabatan/divisi TIDAK bisa diubah di sini (jabatan hanya oleh Admin). */
function updateProfileInfo_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const name = String(p.name || '').trim().replace(/\s+/g, ' ');
  const nik = String(p.nik || '').trim().slice(0, 30);
  const phone = String(p.phone || '').trim();
  const username = lower_(p.username);
  if (name.length < 2 || name.length > 80) return { ok: false, message: 'Nama lengkap 2-80 karakter' };
  if (!nik) return { ok: false, message: 'Nomor Induk Karyawan wajib diisi' };
  if (!/^\+?[0-9][0-9 \-]{7,18}$/.test(phone)) return { ok: false, message: 'Nomor HP tidak valid' };
  if (!/^[a-z0-9._]{3,30}$/.test(username)) return { ok: false, message: 'Username 3-30 karakter: huruf kecil, angka, titik, atau garis bawah' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const all = rows_();
    const self = all.find(function (u) { return lower_(u.email) === lower_(me.email); });
    if (!self) return { ok: false, message: 'Akun tidak ditemukan' };
    if (all.some(function (u) { return u._row !== self._row && lower_(u.username) === username; })) return { ok: false, message: 'Username sudah dipakai' };
    if (all.some(function (u) { return u._row !== self._row && lower_(u.nik) === lower_(nik); })) return { ok: false, message: 'Nomor Induk Karyawan sudah terdaftar' };
    const sh = sheet_();
    sh.getRange(self._row, HEADERS.indexOf('nik') + 1, 1, 3).setNumberFormat('@').setValues([[nik, phone, username]]);
    setCell_(self._row, 'name', name);
    return { ok: true, message: 'Profil diperbarui', name: name, nik: nik, phone: phone, username: username };
  } finally {
    lock.releaseLock();
  }
}

/** Admin mengubah jabatan/divisi user (menentukan akses mis. Web App Electrical). */
function adminSetRole_(p) {
  const admin = requireAdmin_(p);
  if (!admin) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  const role = String(p.role || '').trim().replace(/\s+/g, ' ');
  if (role.length < 2 || role.length > 80) return { ok: false, message: 'Jabatan/divisi 2-80 karakter' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const u = findUser_(p.email);
    if (!u) return { ok: false, message: 'User tidak ditemukan' };
    setCell_(u._row, 'role', role);
    return { ok: true, message: 'Jabatan ' + u.email + ' diubah menjadi ' + role, role: role };
  } finally {
    lock.releaseLock();
  }
}

/** User mengganti password sendiri. Hanya boleh 1x setiap PASSWORD_CHANGE_INTERVAL_DAYS hari. */
function changePassword_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };

  const cur = String(p.currentPassword || '');
  const nw = String(p.newPassword || '');
  const email = lower_(me.email);
  const cache = CacheService.getScriptCache();

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const u = findUser_(email);
    if (!u) return { ok: false, message: 'User tidak ditemukan' };

    const nextMs = nextPasswordChangeMs_(u);
    if (nextMs && Date.now() < nextMs) {
      return {
        ok: false,
        nextPasswordChangeAt: new Date(nextMs).toISOString(),
        message: 'Password hanya dapat diubah 1 kali setiap ' + PASSWORD_CHANGE_INTERVAL_DAYS +
                 ' hari. Perubahan berikutnya tersedia mulai ' +
                 Utilities.formatDate(new Date(nextMs), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm') + ' WIB.'
      };
    }

    const fails = parseInt(cache.get('fail_' + email) || '0', 10);
    if (fails >= MAX_LOGIN_FAILS) {
      return { ok: false, message: 'Terlalu banyak percobaan gagal. Coba lagi dalam 15 menit.' };
    }
    if (hash_(u.salt, cur) !== u.passwordHash) {
      cache.put('fail_' + email, String(fails + 1), LOCK_SECONDS);
      return { ok: false, message: 'Password saat ini salah' };
    }
    cache.remove('fail_' + email);

    if (nw.length < 6) return { ok: false, message: 'Password baru minimal 6 karakter' };
    if (nw.length > 100) return { ok: false, message: 'Password baru terlalu panjang' };
    if (nw === cur) return { ok: false, message: 'Password baru harus berbeda dari password saat ini' };

    const salt = Utilities.getUuid();
    const nowMs = Date.now();
    setCell_(u._row, 'passwordHash', hash_(salt, nw));
    setCell_(u._row, 'salt', salt);
    setCell_(u._row, 'passwordChangedAt', nowMs);
    return {
      ok: true,
      message: 'Password berhasil diubah',
      nextPasswordChangeAt: new Date(nowMs + PASSWORD_CHANGE_INTERVAL_DAYS * 24 * 3600 * 1000).toISOString()
    };
  } finally {
    lock.releaseLock();
  }
}

function verifyToken_(p) {
  const cache = CacheService.getScriptCache();
  const bad = parseInt(cache.get('verify_fails') || '0', 10);
  if (bad >= MAX_VERIFY_FAILS) {
    return { ok: false, message: 'Terlalu banyak kode salah. Coba lagi beberapa menit lagi.' };
  }

  const token = String(p.token || '').trim().toUpperCase();
  const email = lower_(p.email);
  const u = token ? rows_().find(function (x) {
    return String(x.activationToken).toUpperCase() === token && (!email || lower_(x.email) === email);
  }) : null;

  if (!u) {
    cache.put('verify_fails', String(bad + 1), 600);
    return { ok: false, message: 'Kode token tidak valid' };
  }
  if (!bool_(u.verified)) {
    if (!bool_(u.approved)) return { ok: false, message: 'Akun belum disetujui Admin' };
    setCell_(u._row, 'verified', true);
    setCell_(u._row, 'verifiedAt', now_());
  }
  return { ok: true, email: u.email };
}

function listUsers_(p) {
  if (!requireAdmin_(p)) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  return { ok: true, users: rows_().map(function (u) { return publicUser_(u, true); }) };
}

function activateUser_(p) {
  if (!requireAdmin_(p)) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  const email = lower_(p.email);
  const u = rows_().find(function (x) { return lower_(x.email) === email; });
  if (!u) return { ok: false, message: 'User tidak ditemukan' };
  setCell_(u._row, 'approved', true);
  if (!u.approvedAt) setCell_(u._row, 'approvedAt', now_());
  setCell_(u._row, 'verified', true);
  setCell_(u._row, 'verifiedAt', now_());
  return { ok: true, message: 'Akun ' + u.email + ' diaktifkan' };
}

function findUser_(email) {
  const e = lower_(email);
  return rows_().find(function (x) { return lower_(x.email) === e; }) || null;
}

function checkPortal_(portal) {
  const u = String(portal || '');
  return ALLOWED_PORTAL_PREFIXES.some(function (pre) { return u.indexOf(pre) === 0; });
}

/** URL tautan aktivasi: alamat dari halaman bila diizinkan, selain itu alamat portal resmi. */
function portalUrl_(portal) {
  return checkPortal_(portal) ? String(portal) : DEFAULT_PORTAL_URL;
}

/* ---------- Template email verifikasi (diatur Admin) ---------- */

const MAIL_DEFAULT_SUBJECT = '[AKTIVASI AKUN GMI] Akun Anda Disetujui - Verifikasi Akses Laporan Inspeksi Mesin';
const MAIL_DEFAULT_BODY =
  'Halo {nama},\n\n' +
  'Pendaftaran akun Anda di Portal Generator Laporan Inspeksi Mesin (PT. Global Mega Indonesia) telah DISETUJUI oleh Admin.\n\n' +
  'Kode Aktivasi : {kode}\n' +
  'Tautan verifikasi:\n{tautan}\n\n' +
  'Atau masukkan kode di tab "Aktivasi Kode Gmail" pada halaman login.\n\n' +
  'Hormat kami,\nAdmin PT. Global Mega Indonesia\nKawasan Industri Jababeka 1, Cikarang Utara - Bekasi';
const MAIL_SUBJECT_MAX = 150, MAIL_BODY_MAX = 3000, MAIL_LOGO_MAX = 45000;
// Logo GMI bawaan (PNG 400x148, transparan) dipakai bila Admin tidak mengunggah logo lain.
const MAIL_DEFAULT_LOGO_B64 = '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';

function mailTemplate_() {
  const c = readConfig_();
  const mode = (c.mail_logoMode === 'none' || c.mail_logoMode === 'custom') ? c.mail_logoMode : 'default';
  return {
    subject: c.mail_subject || MAIL_DEFAULT_SUBJECT,
    body: c.mail_body || MAIL_DEFAULT_BODY,
    logoMode: (mode === 'custom' && !c.mail_logo) ? 'default' : mode,
    customLogo: c.mail_logo || ''
  };
}

function mailEsc_(t) {
  return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function mailFill_(text, v) {
  return String(text).replace(/\{(nama|email|kode|tautan)\}/g, function (m, k) { return v[k]; });
}

/** Susun email dari template. preview=true: gambar disisipkan sebagai data URL (untuk pratinjau di panel). */
function buildEmail_(tpl, v, preview) {
  const plain = mailFill_(tpl.body, v);
  const subject = mailFill_(tpl.subject, v).replace(/[\r\n]+/g, ' ');
  // HTML: teks template di-escape dulu, baru {kode}/{tautan} diganti elemen HTML (nama user ikut di-escape)
  const safe = { nama: mailEsc_(v.nama), email: mailEsc_(v.email),
    kode: '<span style="font-family:Consolas,monospace;font-weight:bold;font-size:15px;background:#eef2ff;color:#0f2c8c;padding:2px 8px;border-radius:4px;letter-spacing:1px">' + mailEsc_(v.kode) + '</span>',
    tautan: '<a href="' + mailEsc_(v.tautan) + '" style="color:#1d4ed8;word-break:break-all">' + mailEsc_(v.tautan) + '</a>' };
  const bodyHtml = mailFill_(mailEsc_(tpl.body), safe).replace(/\r?\n/g, '<br>');

  let logoBlob = null, logoSrc = '';
  if (tpl.logoMode !== 'none') {
    let mime = 'image/png', b64 = MAIL_DEFAULT_LOGO_B64;
    if (tpl.logoMode === 'custom' && tpl.customLogo) {
      const m = String(tpl.customLogo).match(/^data:(image\/(?:png|jpeg|webp));base64,([A-Za-z0-9+\/=]+)$/);
      if (m) { mime = m[1]; b64 = m[2]; }
    }
    if (preview) {
      logoSrc = 'data:' + mime + ';base64,' + b64;
    } else {
      logoBlob = Utilities.newBlob(Utilities.base64Decode(b64), mime, 'logo-gmi');
      logoSrc = 'cid:logogmi';
    }
  }
  const html =
    '<div style="background:#f1f5f9;padding:24px 12px;font-family:Arial,Helvetica,sans-serif">' +
    '<div style="max-width:560px;margin:0 auto;background:#ffffff;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden">' +
    (logoSrc ? '<div style="padding:20px 28px 14px;border-bottom:3px solid #0f2c8c"><img src="' + logoSrc + '" alt="PT. Global Mega Indonesia" height="48" style="display:block;height:48px;width:auto;border:0"></div>' : '<div style="height:6px;background:#0f2c8c"></div>') +
    '<div style="padding:24px 28px;font-size:14px;line-height:1.6;color:#0f172a">' + bodyHtml + '</div>' +
    '<div style="padding:12px 28px;background:#f8fafc;border-top:1px solid #e2e8f0;font-size:11px;color:#64748b">Email otomatis dari GMI Portal - PT. Global Mega Indonesia</div>' +
    '</div></div>';
  return { subject: subject, plain: plain, html: html, logoBlob: logoBlob };
}

function sendMailBuilt_(to, mail) {
  const opts = { to: to, subject: mail.subject, body: mail.plain, htmlBody: mail.html, name: SENDER_NAME };
  if (mail.logoBlob) opts.inlineImages = { logogmi: mail.logoBlob };
  MailApp.sendEmail(opts);
}

function sendActivationEmail_(u, portal) {
  const link = portal + '?activate_email=' + encodeURIComponent(u.email) +
               '&activate_token=' + encodeURIComponent(u.activationToken);
  const mail = buildEmail_(mailTemplate_(), { nama: String(u.name), email: String(u.email),
    kode: String(u.activationToken), tautan: link }, false);
  sendMailBuilt_(u.email, mail);
}

const MAIL_SAMPLE = { nama: 'Budi Santoso', email: 'budi@contoh.com', kode: 'ACT-1A2B3C4D5E',
  tautan: DEFAULT_PORTAL_URL + '?activate_email=budi%40contoh.com&activate_token=ACT-1A2B3C4D5E' };

function getEmailTemplate_(p) {
  if (!requireAdmin_(p)) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  const t = mailTemplate_();
  return { ok: true, template: t, defaults: { subject: MAIL_DEFAULT_SUBJECT, body: MAIL_DEFAULT_BODY },
           defaultLogo: 'data:image/png;base64,' + MAIL_DEFAULT_LOGO_B64 };
}

/** Validasi masukan template dari Admin -> objek template, atau {error}. */
function mailParse_(p) {
  const subject = String(p.subject || '').replace(/[\r\n]+/g, ' ').trim();
  const body = String(p.body || '').replace(/\r/g, '').trim();
  const logoMode = String(p.logoMode || 'default');
  const customLogo = String(p.customLogo || '');
  if (!subject) return { error: 'Subjek email wajib diisi' };
  if (subject.length > MAIL_SUBJECT_MAX) return { error: 'Subjek terlalu panjang (maks ' + MAIL_SUBJECT_MAX + ' karakter)' };
  if (!body) return { error: 'Isi email wajib diisi' };
  if (body.length > MAIL_BODY_MAX) return { error: 'Isi email terlalu panjang (maks ' + MAIL_BODY_MAX + ' karakter)' };
  if (body.indexOf('{tautan}') < 0 && body.indexOf('{kode}') < 0) {
    return { error: 'Isi email harus memuat {tautan} atau {kode} agar user bisa mengaktifkan akun' };
  }
  if (['default', 'none', 'custom'].indexOf(logoMode) < 0) return { error: 'Pilihan logo tidak valid' };
  if (logoMode === 'custom') {
    if (!/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(customLogo)) return { error: 'Format logo tidak valid (gunakan PNG, JPG, atau WebP)' };
    if (customLogo.length > MAIL_LOGO_MAX) return { error: 'Ukuran logo terlalu besar setelah diproses' };
  }
  return { tpl: { subject: subject, body: body, logoMode: logoMode, customLogo: logoMode === 'custom' ? customLogo : '' } };
}

function setEmailTemplate_(p) {
  const admin = requireAdmin_(p);
  if (!admin) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  if (p.reset === true) {
    writeConfig_({ mail_subject: '', mail_body: '', mail_logoMode: 'default', mail_logo: '' });
    return { ok: true, message: 'Template email dikembalikan ke bawaan' };
  }
  const r = mailParse_(p);
  if (r.error) return { ok: false, message: r.error };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    writeConfig_({ mail_subject: r.tpl.subject, mail_body: r.tpl.body, mail_logoMode: r.tpl.logoMode, mail_logo: r.tpl.customLogo });
  } finally {
    lock.releaseLock();
  }
  return { ok: true, message: 'Template email verifikasi disimpan' };
}

/** Pratinjau HTML dari isian form (belum disimpan). */
function previewEmail_(p) {
  if (!requireAdmin_(p)) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  const r = mailParse_(p);
  if (r.error) return { ok: false, message: r.error };
  const m = buildEmail_(r.tpl, MAIL_SAMPLE, true);
  return { ok: true, subject: m.subject, html: m.html };
}

/** Kirim email uji (data contoh) ke alamat Admin yang sedang login. */
function sendTestEmail_(p) {
  const admin = requireAdmin_(p);
  if (!admin) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  const r = mailParse_(p);
  if (r.error) return { ok: false, message: r.error };
  const sample = Object.assign({}, MAIL_SAMPLE, { nama: String(admin.name) });
  try {
    sendMailBuilt_(admin.email, buildEmail_(r.tpl, sample, false));
  } catch (err) {
    return { ok: false, message: 'Email uji gagal dikirim: ' + err.message };
  }
  return { ok: true, message: 'Email uji (data contoh) dikirim ke ' + admin.email };
}

/** Admin menyetujui akun -> status approved + email aktivasi dikirim otomatis. */
function approveUser_(p) {
  if (!requireAdmin_(p)) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  const u = findUser_(p.email);
  if (!u) return { ok: false, message: 'User tidak ditemukan' };
  if (bool_(u.verified)) return { ok: false, message: 'Akun sudah aktif' };
  const portal = portalUrl_(p.portalUrl);

  setCell_(u._row, 'approved', true);
  setCell_(u._row, 'approvedAt', now_());
  try {
    sendActivationEmail_(u, portal);
    setCell_(u._row, 'activationSent', true);
    return { ok: true, emailSent: true, message: 'Akun ' + u.email + ' disetujui & email aktivasi terkirim' };
  } catch (err) {
    // Persetujuan tetap tersimpan; Admin bisa kirim ulang setelah masalah email diperbaiki.
    return { ok: true, emailSent: false, message: 'Akun disetujui, tetapi email gagal dikirim: ' + err.message };
  }
}

/** Kirim ulang email aktivasi untuk akun yang sudah disetujui. */
function sendVerification_(p) {
  if (!requireAdmin_(p)) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  const u = findUser_(p.email);
  if (!u) return { ok: false, message: 'User tidak ditemukan' };
  if (bool_(u.verified)) return { ok: false, message: 'Akun sudah aktif' };
  if (!bool_(u.approved)) return { ok: false, message: 'Akun belum disetujui. Gunakan tombol Approve terlebih dahulu.' };
  const portal = portalUrl_(p.portalUrl);

  sendActivationEmail_(u, portal);
  setCell_(u._row, 'activationSent', true);
  return { ok: true, message: 'Email verifikasi terkirim ke ' + u.email };
}

/** Hapus akun user. Admin tidak bisa menghapus dirinya sendiri atau akun Admin lain. */
function deleteUser_(p) {
  const admin = requireAdmin_(p);
  if (!admin) return { ok: false, message: 'Akses ditolak: hanya Admin' };
  const email = lower_(p.email);
  if (email === lower_(admin.email)) return { ok: false, message: 'Anda tidak dapat menghapus akun Anda sendiri' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const u = findUser_(email);
    if (!u) return { ok: false, message: 'User tidak ditemukan' };
    if (bool_(u.isAdmin)) return { ok: false, message: 'Akun Admin tidak dapat dihapus dari panel' };
    sheet_().deleteRow(u._row);
    return { ok: true, message: 'Akun ' + u.email + ' dihapus' };
  } finally {
    lock.releaseLock();
  }
}

/* ======================= KOP LAPORAN (ADMIN) ======================= */

/** Sheet teks-biasa (format '@') agar nomor seperti 0001 tidak berubah jadi angka 1. */
function plainSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function readConfig_() {
  const sh = plainSheet_(CONFIG_SHEET, CONFIG_HEADERS);
  const last = sh.getLastRow();
  const cfg = {};
  if (last < 2) return cfg;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) { cfg[String(r[0])] = String(r[1]); });
  return cfg;
}

function writeConfig_(obj) {
  const sh = plainSheet_(CONFIG_SHEET, CONFIG_HEADERS);
  const last = sh.getLastRow();
  const rowOf = {};
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) { rowOf[String(r[0])] = i + 2; });
  }
  Object.keys(obj).forEach(function (k) {
    const v = String(obj[k]);
    if (rowOf[k]) {
      sh.getRange(rowOf[k], 2).setValue(v);
    } else {
      const nr = sh.getLastRow() + 1;
      if (sh.getMaxRows() < nr) sh.insertRowsAfter(sh.getMaxRows(), 1);
      sh.getRange(nr, 1, 1, 2).setValues([[k, v]]);
      rowOf[k] = nr;
    }
  });
}

/** Kop resmi untuk semua user yang sudah login. kop = null jika Admin belum pernah menyimpan. */
function getKop_(p) {
  if (!sessionUser_(p.sessionToken)) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const cfg = readConfig_();
  if (!cfg.kopUpdatedAt) return { ok: true, kop: null };
  return {
    ok: true,
    kop: {
      compName: cfg.compName || '', compAddress: cfg.compAddress || '',
      compPhone: cfg.compPhone || '', logo: cfg.logo || '',
      updatedAt: cfg.kopUpdatedAt, updatedBy: cfg.kopUpdatedBy || ''
    }
  };
}

/** HANYA Admin: simpan kop resmi (nama, alamat, telepon, logo) untuk semua pengguna. */
function setKop_(p) {
  const admin = requireAdmin_(p);
  if (!admin) return { ok: false, message: 'Akses ditolak: hanya Admin yang dapat mengubah kop laporan' };

  const compName = String(p.compName || '').trim();
  const compAddress = String(p.compAddress || '').replace(/\r/g, '').trim();
  const compPhone = String(p.compPhone || '').trim();
  const logo = String(p.logo || '');

  if (!compName) return { ok: false, message: 'Nama perusahaan pada kop wajib diisi' };
  if (compName.length > 120) return { ok: false, message: 'Nama perusahaan terlalu panjang (maks 120 karakter)' };
  if (compAddress.length > 400) return { ok: false, message: 'Alamat terlalu panjang (maks 400 karakter)' };
  if (compPhone.length > 160) return { ok: false, message: 'Teks telepon terlalu panjang (maks 160 karakter)' };
  if (logo !== '') {
    if (!/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(logo)) {
      return { ok: false, message: 'Format logo tidak valid (gunakan JPG, PNG, atau WebP)' };
    }
    if (logo.length > LOGO_MAX_CHARS) {
      return { ok: false, message: 'Ukuran logo terlalu besar setelah diproses. Gunakan gambar yang lebih sederhana.' };
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    writeConfig_({
      compName: compName, compAddress: compAddress, compPhone: compPhone, logo: logo,
      kopUpdatedAt: now_(), kopUpdatedBy: lower_(admin.email)
    });
  } finally {
    lock.releaseLock();
  }
  return { ok: true, message: 'Kop laporan resmi disimpan untuk semua pengguna' };
}

/* ======================= DATABASE LAPORAN ======================= */

function reportRows_() {
  const sh = plainSheet_(REPORT_SHEET, REPORT_HEADERS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, REPORT_HEADERS.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    REPORT_HEADERS.forEach(function (k, c) { o[k] = r[c]; });
    return o;
  });
}

function findReport_(id) {
  const sid = String(id || '');
  if (!sid) return null;
  return reportRows_().find(function (r) { return String(r.id) === sid; }) || null;
}

function canAccessReport_(user, rep) {
  return bool_(user.isAdmin) || lower_(rep.ownerEmail) === lower_(user.email);
}

/** Nomor baris (di sheet data) milik satu laporan. */
function chunkRowNumbers_(id) {
  const sh = plainSheet_(REPORT_DATA_SHEET, DATA_HEADERS);
  const last = sh.getLastRow();
  const rows = [];
  if (last < 2) return rows;
  sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) {
    if (String(r[0]) === String(id)) rows.push(i + 2);
  });
  return rows;
}

function deleteChunks_(id) {
  const sh = plainSheet_(REPORT_DATA_SHEET, DATA_HEADERS);
  const rows = chunkRowNumbers_(id);
  for (let i = rows.length - 1; i >= 0; i--) sh.deleteRow(rows[i]);   // dari bawah agar nomor baris tidak bergeser
}

function summaryOf_(r) {
  return {
    id: String(r.id), docNo: String(r.docNo), customer: String(r.customer),
    machineName: String(r.machineName), ownerEmail: String(r.ownerEmail), ownerName: String(r.ownerName),
    createdAt: String(r.createdAt), updatedAt: String(r.updatedAt), sizeChars: Number(r.sizeChars) || 0
  };
}

/**
 * Simpan laporan baru, atau perbarui laporan (reportId) milik sendiri.
 * p.dataJson = isi formulir (string JSON). Kop TIDAK ikut disimpan: selalu memakai kop resmi dari Admin.
 */
function saveReport_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };

  const dataJson = String(p.dataJson || '');
  if (!dataJson || dataJson.charAt(0) !== '{') return { ok: false, code: 'bad', message: 'Data laporan kosong atau tidak valid' };
  if (dataJson.length > MAX_REPORT_CHARS) {
    return { ok: false, code: 'toobig', message: 'Laporan terlalu besar (' + Math.round(dataJson.length / 1000) +
             ' ribu karakter, maks ' + Math.round(MAX_REPORT_CHARS / 1000) + ' ribu). Kurangi jumlah/ukuran foto.' };
  }
  const docNo = String(p.docNo || '').trim().slice(0, 40);
  const customer = String(p.customer || '').trim().slice(0, 120);
  const machineName = String(p.machineName || '').trim().slice(0, 120);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const repSheet = plainSheet_(REPORT_SHEET, REPORT_HEADERS);
    const dataSheet = plainSheet_(REPORT_DATA_SHEET, DATA_HEADERS);

    let existing = null;
    if (p.reportId) {
      existing = findReport_(p.reportId);
      if (!existing) return { ok: false, code: 'notfound', message: 'Laporan tidak ditemukan di database' };
      if (!canAccessReport_(me, existing)) return { ok: false, code: 'forbidden', message: 'Laporan ini milik pengguna lain' };
    }

    const id = existing ? String(existing.id) : 'rpt_' + Date.now() + '_' + Utilities.getUuid().slice(0, 6);
    if (existing) deleteChunks_(id);

    // isi laporan -> sel-sel berukuran aman; awalan "D" mencegah teks diperlakukan sebagai rumus
    const chunks = [];
    for (let i = 0; i < dataJson.length; i += CHUNK_SIZE) chunks.push(dataJson.slice(i, i + CHUNK_SIZE));
    const start = dataSheet.getLastRow() + 1;
    const need = start + chunks.length - 1;
    if (dataSheet.getMaxRows() < need) dataSheet.insertRowsAfter(dataSheet.getMaxRows(), need - dataSheet.getMaxRows());
    dataSheet.getRange(start, 1, chunks.length, 3)
      .setValues(chunks.map(function (c, i) { return [id, String(i), 'D' + c]; }));

    const ts = now_();
    if (existing) {
      repSheet.getRange(existing._row, 1, 1, REPORT_HEADERS.length).setValues([[
        id, docNo, customer, machineName, existing.ownerEmail, existing.ownerName,
        existing.createdAt, ts, String(chunks.length), String(dataJson.length)
      ]]);
    } else {
      const nr = repSheet.getLastRow() + 1;
      if (repSheet.getMaxRows() < nr) repSheet.insertRowsAfter(repSheet.getMaxRows(), 1);
      repSheet.getRange(nr, 1, 1, REPORT_HEADERS.length).setValues([[
        id, docNo, customer, machineName, lower_(me.email), String(me.name),
        ts, ts, String(chunks.length), String(dataJson.length)
      ]]);
    }
    return { ok: true, id: id, updated: Boolean(existing), updatedAt: ts,
             message: existing ? 'Laporan diperbarui di database' : 'Laporan disimpan ke database' };
  } finally {
    lock.releaseLock();
  }
}

/** Daftar ringkasan laporan: user biasa = miliknya sendiri, Admin = semua (atau hanya miliknya jika p.mine). */
function listReports_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const all = bool_(me.isAdmin) && !bool_(p.mine);
  const list = reportRows_()
    .filter(function (r) { return all || lower_(r.ownerEmail) === lower_(me.email); })
    .sort(function (a, b) { return String(b.updatedAt) < String(a.updatedAt) ? -1 : 1; })
    .slice(0, MAX_REPORT_LIST)
    .map(summaryOf_);
  return { ok: true, reports: list, scope: all ? 'all' : 'mine' };
}

function getReport_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const rep = findReport_(p.id);
  if (!rep) return { ok: false, code: 'notfound', message: 'Laporan tidak ditemukan' };
  if (!canAccessReport_(me, rep)) return { ok: false, code: 'forbidden', message: 'Akses ditolak: laporan milik pengguna lain' };

  const rows = chunkRowNumbers_(rep.id);
  if (!rows.length) return { ok: false, code: 'empty', message: 'Isi laporan tidak ditemukan di sheet ' + REPORT_DATA_SHEET };
  const sh = plainSheet_(REPORT_DATA_SHEET, DATA_HEADERS);
  const first = rows[0], lastRow = rows[rows.length - 1];
  const parts = [];
  sh.getRange(first, 1, lastRow - first + 1, 3).getValues().forEach(function (r) {
    if (String(r[0]) === String(rep.id)) parts.push({ idx: Number(r[1]), chunk: String(r[2]).slice(1) });
  });
  parts.sort(function (a, b) { return a.idx - b.idx; });
  const dataJson = parts.map(function (x) { return x.chunk; }).join('');
  if (dataJson.length !== Number(rep.sizeChars)) {
    return { ok: false, code: 'corrupt', message: 'Isi laporan tidak lengkap di database (ukuran tidak cocok).' };
  }
  return { ok: true, report: Object.assign(summaryOf_(rep), { dataJson: dataJson }) };
}

function deleteReport_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const rep = findReport_(p.id);
    if (!rep) return { ok: false, code: 'notfound', message: 'Laporan tidak ditemukan' };
    if (!canAccessReport_(me, rep)) return { ok: false, code: 'forbidden', message: 'Akses ditolak: laporan milik pengguna lain' };
    deleteChunks_(rep.id);
    plainSheet_(REPORT_SHEET, REPORT_HEADERS).deleteRow(rep._row);
    return { ok: true, message: 'Laporan dihapus dari database' };
  } finally {
    lock.releaseLock();
  }
}

/* ======================= ABSENSI KARYAWAN ======================= */

const ATT_SHEET = 'GMI_Attendance';
const ATT_PHOTO_SHEET = 'GMI_AttPhotos';   // foto selfie dipisah agar tabel absensi tetap ringan
const ATT_HEADERS = ['date', 'email', 'name', 'role', 'clockIn', 'clockInStatus', 'lateMinutes', 'clockInLat', 'clockInLng',
  'clockInAcc', 'clockInDist', 'clockOut', 'overtimeMinutes', 'clockOutLat', 'clockOutLng', 'clockOutAcc', 'clockOutDist',
  'deviceIn', 'deviceOut', 'createdAt', 'updatedAt', 'flags'];
const ATT_PHOTO_HEADERS = ['key', 'photo'];
const ATT_DEFAULTS = { officeLat: '', officeLng: '', officeRadius: '100', workStartTime: '08:00', workEndTime: '17:00',
  lateToleranceMin: '10', overtimeMinThreshold: '30' };
const ATT_MAX_ACCURACY = 200;       // meter, sama dengan batas di halaman absensi
const ATT_PHOTO_MAX = 45000;        // batas sel Google Sheets = 50.000 karakter
const ATT_HISTORY_ADMIN = 300, ATT_HISTORY_USER = 120;

function attSheet_() { return plainSheet_(ATT_SHEET, ATT_HEADERS); }
function attPhotoSheet_() { return plainSheet_(ATT_PHOTO_SHEET, ATT_PHOTO_HEADERS); }

function attConfig_() {
  const cfg = readConfig_(), o = {};
  Object.keys(ATT_DEFAULTS).forEach(function (k) {
    const v = cfg['att_' + k];
    o[k] = (v === undefined || v === '') ? ATT_DEFAULTS[k] : v;
  });
  return {
    officeLat: o.officeLat === '' ? '' : parseFloat(o.officeLat), officeLng: o.officeLng === '' ? '' : parseFloat(o.officeLng),
    officeRadius: parseInt(o.officeRadius, 10) || 100, workStartTime: o.workStartTime, workEndTime: o.workEndTime,
    lateToleranceMin: parseInt(o.lateToleranceMin, 10) || 0, overtimeMinThreshold: parseInt(o.overtimeMinThreshold, 10) || 0
  };
}

function attNow_() {
  const d = new Date();
  return { date: Utilities.formatDate(d, 'Asia/Jakarta', 'yyyy-MM-dd'), time: Utilities.formatDate(d, 'Asia/Jakarta', 'HH:mm') };
}
function attValidTime_(s) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(s)); }
function attMin_(hhmm) { const a = String(hhmm).split(':'); return parseInt(a[0], 10) * 60 + parseInt(a[1], 10); }
function attIsWeekday_(date) {   // Senin-Jumat
  const a = date.split('-').map(Number);
  const g = new Date(Date.UTC(a[0], a[1] - 1, a[2])).getUTCDay();
  return g >= 1 && g <= 5;
}
/** Penanda GPS mencurigakan (tidak memblokir, tetapi ditandai untuk Admin). */
function attFlags_(p, lat, lng, acc, rec) {
  const f = [];
  if (acc !== null && acc < 1) f.push('akurasi 0 m');
  const dec = function (x) { const m = String(x).match(/\.(\d+)/); return m ? m[1].length : 0; };
  if (dec(lat) <= 3 && dec(lng) <= 3) f.push('koordinat dibulatkan');
  const gt = attNum_(p.gpsTime);
  if (gt !== null && Math.abs(Date.now() - gt) > 120000) f.push('waktu GPS tidak sinkron');
  if (rec && rec.clockInLat !== '' && String(rec.clockInLat) === String(lat) && String(rec.clockInLng) === String(lng)) f.push('koordinat sama persis dengan absen masuk');
  return f;
}
function attNum_(x) { const n = parseFloat(x); return isFinite(n) ? n : null; }

function attDistance_(lat1, lng1, lat2, lng2) {   // haversine, meter
  const R = 6371000, rad = Math.PI / 180;
  const dLat = (lat2 - lat1) * rad, dLng = (lng2 - lng1) * rad;
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(lat1 * rad) * Math.cos(lat2 * rad) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return Math.round(2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a)));
}

function attRows_() {
  const sh = attSheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, ATT_HEADERS.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    ATT_HEADERS.forEach(function (k, c) { o[k] = String(r[c] === undefined || r[c] === null ? '' : r[c]); });
    return o;
  });
}

function attPublic_(r) {
  if (!r) return null;
  const o = {};
  ATT_HEADERS.forEach(function (k) { if (k !== 'deviceIn' && k !== 'deviceOut') o[k] = r[k]; });
  o.lateMinutes = parseInt(r.lateMinutes, 10) || 0;
  o.overtimeMinutes = parseInt(r.overtimeMinutes, 10) || 0;
  return o;
}

function attWrite_(sh, rec, rowNo) {
  const arr = ATT_HEADERS.map(function (k) { return rec[k] === undefined || rec[k] === null ? '' : String(rec[k]); });
  if (!rowNo) {
    rowNo = sh.getLastRow() + 1;
    if (sh.getMaxRows() < rowNo) sh.insertRowsAfter(sh.getMaxRows(), 1);
  }
  sh.getRange(rowNo, 1, 1, ATT_HEADERS.length).setValues([arr]);
  return rowNo;
}

function attSavePhoto_(key, photo) {
  const sh = attPhotoSheet_(), last = sh.getLastRow();
  let rowNo = 0;
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) { if (String(r[0]) === key) rowNo = i + 2; });
  }
  if (!rowNo) {
    rowNo = last + 1;
    if (sh.getMaxRows() < rowNo) sh.insertRowsAfter(sh.getMaxRows(), 1);
  }
  sh.getRange(rowNo, 1, 1, 2).setValues([[key, photo]]);
}

function attPhotoOf_(key) {
  const sh = attPhotoSheet_(), last = sh.getLastRow();
  if (last < 2) return '';
  const v = sh.getRange(2, 1, last - 1, 2).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === key) return String(v[i][1]);
  return '';
}

/** Data untuk halaman absensi: konfigurasi, catatan hari ini, riwayat, dan (admin) daftar yang belum absen. */
function attGetData_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const isAdmin = bool_(u.isAdmin), cfg = attConfig_(), n = attNow_();
  const all = attRows_();
  const mine = lower_(u.email);
  const today = all.find(function (r) { return r.date === n.date && lower_(r.email) === mine; });
  const onlyMine = !isAdmin || p.mine === true || p.mine === 'true';
  const list = all.filter(function (r) { return onlyMine ? lower_(r.email) === mine : true; })
    .sort(function (a, b) { return (a.date + a.clockIn) < (b.date + b.clockIn) ? 1 : -1; })
    .slice(0, isAdmin ? ATT_HISTORY_ADMIN : ATT_HISTORY_USER).map(attPublic_);
  const out = { ok: true, isAdmin: isAdmin, config: cfg, todayRecord: attPublic_(today), history: list, serverDate: n.date, serverTime: n.time };
  if (isAdmin) {
    const done = {};
    all.forEach(function (r) { if (r.date === n.date) done[lower_(r.email)] = true; });
    const pastDeadline = attMin_(n.time) > attMin_(cfg.workStartTime) + cfg.lateToleranceMin;
    out.absentToday = (attIsWeekday_(n.date) && pastDeadline) ? rows_().filter(function (x) {
      return bool_(x.verified) && !bool_(x.isAdmin) && !done[lower_(x.email)];
    }).map(function (x) { return { name: x.name, role: x.role, email: lower_(x.email) }; }) : [];
  }
  return out;
}

function attSubmit_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const type = String(p.type || '').toUpperCase();
  if (type !== 'IN' && type !== 'OUT') return { ok: false, message: 'Jenis absen tidak valid' };
  const cfg = attConfig_();
  if (cfg.officeLat === '' || cfg.officeLng === '' || isNaN(cfg.officeLat) || isNaN(cfg.officeLng)) {
    return { ok: false, message: 'Admin belum mengatur lokasi kantor. Hubungi Admin.' };
  }
  const lat = attNum_(p.lat), lng = attNum_(p.lng), acc = attNum_(p.accuracy);
  if (lat === null || lng === null || Math.abs(lat) > 90 || Math.abs(lng) > 180) return { ok: false, message: 'Lokasi GPS tidak valid' };
  if (acc !== null && acc > ATT_MAX_ACCURACY) return { ok: false, message: 'Akurasi GPS terlalu rendah (±' + Math.round(acc) + ' m). Pindah ke area terbuka lalu refresh GPS.' };
  const dist = attDistance_(lat, lng, cfg.officeLat, cfg.officeLng);
  if (dist > cfg.officeRadius) return { ok: false, message: 'Anda berada ' + dist + ' m dari kantor. Maksimal ' + cfg.officeRadius + ' m.' };
  const photo = String(p.photo || '');
  if (!/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(photo)) return { ok: false, message: 'Foto selfie wajib diambil dari kamera' };
  if (photo.length > ATT_PHOTO_MAX) return { ok: false, message: 'Ukuran foto terlalu besar. Ambil ulang foto.' };
  const device = String(p.deviceInfo || '').slice(0, 200);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const n = attNow_(), stamp = n.date + ' ' + n.time, email = lower_(u.email);
    const sh = attSheet_();
    const rec = attRows_().find(function (r) { return r.date === n.date && lower_(r.email) === email; });
    if (type === 'IN') {
      if (rec && rec.clockIn) return { ok: false, message: 'Anda sudah absen masuk hari ini pukul ' + rec.clockIn + '.' };
      const diff = attMin_(n.time) - attMin_(cfg.workStartTime);
      const late = diff > cfg.lateToleranceMin;
      const row = { date: n.date, email: email, name: u.name, role: u.role, clockIn: n.time,
        clockInStatus: late ? 'TERLAMBAT' : 'TEPAT WAKTU', lateMinutes: late ? diff : 0,
        clockInLat: lat, clockInLng: lng, clockInAcc: acc === null ? '' : Math.round(acc), clockInDist: dist,
        overtimeMinutes: 0, deviceIn: device, createdAt: stamp, updatedAt: stamp,
        flags: attFlags_(p, lat, lng, acc, null).join('; ') };
      attSavePhoto_(n.date + '|' + email + '|IN', photo);
      attWrite_(sh, row, rec ? rec._row : 0);
      return { ok: true, message: late ? 'Absen masuk tercatat pukul ' + n.time + ' (terlambat ' + diff + ' menit)' : 'Absen masuk tercatat pukul ' + n.time + ' WIB. Tepat waktu!' };
    }
    if (!rec || !rec.clockIn) return { ok: false, message: 'Anda belum absen masuk hari ini.' };
    if (rec.clockOut) return { ok: false, message: 'Anda sudah absen pulang hari ini pukul ' + rec.clockOut + '.' };
    if (attMin_(n.time) < attMin_(rec.clockIn)) return { ok: false, message: 'Jam pulang tidak boleh sebelum jam masuk.' };
    const over = attMin_(n.time) - attMin_(cfg.workEndTime);
    rec.clockOut = n.time;
    rec.overtimeMinutes = over >= cfg.overtimeMinThreshold && over > 0 ? over : 0;
    rec.clockOutLat = lat; rec.clockOutLng = lng; rec.clockOutAcc = acc === null ? '' : Math.round(acc); rec.clockOutDist = dist;
    rec.deviceOut = device; rec.updatedAt = stamp;
    const fo = attFlags_(p, lat, lng, acc, rec);
    if (fo.length) rec.flags = (rec.flags ? rec.flags + '; ' : '') + 'pulang: ' + fo.join(', ');
    attSavePhoto_(n.date + '|' + email + '|OUT', photo);
    attWrite_(sh, rec, rec._row);
    return { ok: true, message: 'Absen pulang tercatat pukul ' + n.time + ' WIB' + (rec.overtimeMinutes ? ' (lembur ' + rec.overtimeMinutes + ' menit)' : '') };
  } finally {
    lock.releaseLock();
  }
}

/** Foto bukti selfie diambil terpisah (hanya pemilik catatan atau Admin). */
function attPhoto_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const date = String(p.date || ''), email = lower_(p.email);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, message: 'Tanggal tidak valid' };
  if (!bool_(u.isAdmin) && lower_(u.email) !== email) return { ok: false, message: 'Tidak berhak melihat foto ini' };
  return { ok: true, in: attPhotoOf_(date + '|' + email + '|IN'), out: attPhotoOf_(date + '|' + email + '|OUT') };
}

function attConfigSet_(p) {
  if (!requireAdmin_(p)) return { ok: false, message: 'Hanya Admin yang boleh mengubah pengaturan' };
  const lat = attNum_(p.officeLat), lng = attNum_(p.officeLng), radius = parseInt(p.officeRadius, 10);
  const tol = parseInt(p.lateToleranceMin, 10), ot = parseInt(p.overtimeMinThreshold, 10);
  if (lat === null || lng === null || Math.abs(lat) > 90 || Math.abs(lng) > 180) return { ok: false, message: 'Koordinat kantor tidak valid' };
  if (!(radius >= 10 && radius <= 5000)) return { ok: false, message: 'Radius 10-5000 meter' };
  if (!attValidTime_(p.workStartTime) || !attValidTime_(p.workEndTime)) return { ok: false, message: 'Jam kerja tidak valid (HH:MM)' };
  if (attMin_(p.workEndTime) <= attMin_(p.workStartTime)) return { ok: false, message: 'Jam pulang harus setelah jam masuk' };
  if (!(tol >= 0 && tol <= 120)) return { ok: false, message: 'Toleransi telat 0-120 menit' };
  if (!(ot >= 0 && ot <= 240)) return { ok: false, message: 'Minimal lembur 0-240 menit' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    writeConfig_({ att_officeLat: lat, att_officeLng: lng, att_officeRadius: radius, att_workStartTime: p.workStartTime,
      att_workEndTime: p.workEndTime, att_lateToleranceMin: tol, att_overtimeMinThreshold: ot });
  } finally {
    lock.releaseLock();
  }
  return { ok: true, message: 'Pengaturan jam kerja & lokasi kantor disimpan' };
}

/* ======================= UTILITAS EDITOR ======================= */

/** Jalankan sekali: memberi izin Sheets + Gmail dan membuat sheet. */
function authorize() {
  MailApp.getRemainingDailyQuota();
  sheet_();
  plainSheet_(CONFIG_SHEET, CONFIG_HEADERS);
  plainSheet_(REPORT_SHEET, REPORT_HEADERS);
  plainSheet_(REPORT_DATA_SHEET, DATA_HEADERS);
  plainSheet_(ATT_SHEET, ATT_HEADERS);
  plainSheet_(ATT_PHOTO_SHEET, ATT_PHOTO_HEADERS);
  plainSheet_(SESSION_SHEET, SESSION_HEADERS);
  plainSheet_(CHAT_SHEET, CHAT_HEADERS);
  chatFolder_();   // izin Google Drive untuk lampiran chat
  Logger.log('Izin OK. Sheet "' + SHEET_NAME + '" siap.');
}

/**
 * Jalankan sekali jika muncul error "Anda tidak memiliki izin untuk memanggil MailApp.sendEmail".
 * Fungsi ini benar-benar mengirim 1 email uji ke ADMIN_EMAIL_TO_PROMOTE sehingga Google
 * menampilkan layar izin "Kirim email sebagai Anda". Setujui, lalu buat Deploy -> Versi baru.
 */
/**
 * Jalankan sekali agar lampiran chat bisa disimpan ke Google Drive.
 * Pilih fungsi "authorizeDrive" di editor Apps Script -> Run -> setujui izin Google Drive.
 * Lalu Deploy -> Manage deployments -> Edit -> New version.
 */
function authorizeDrive() {
  const f = chatFolder_();
  Logger.log('Izin Drive OK. Folder lampiran chat: ' + f.getName() + ' (' + f.getId() + ')');
}

function authorizeEmail() {
  MailApp.sendEmail({
    to: ADMIN_EMAIL_TO_PROMOTE,
    subject: '[GMI Portal] Tes izin pengiriman email',
    body: 'Izin pengiriman email Apps Script GMI Portal sudah aktif.',
    name: SENDER_NAME
  });
  Logger.log('Email uji terkirim ke ' + ADMIN_EMAIL_TO_PROMOTE + '. Sekarang buat Deploy -> Kelola deployment -> Versi baru.');
}

/** Jalankan sekali SETELAH akun ADMIN_EMAIL_TO_PROMOTE mendaftar lewat portal. */
function makeAdmin() {
  const email = lower_(ADMIN_EMAIL_TO_PROMOTE);
  const u = rows_().find(function (x) { return lower_(x.email) === email; });
  if (!u) throw new Error('Email ' + email + ' belum mendaftar. Daftar dulu lewat portal.');
  setCell_(u._row, 'isAdmin', true);
  setCell_(u._row, 'approved', true);
  setCell_(u._row, 'verified', true);
  setCell_(u._row, 'verifiedAt', now_());
  Logger.log(email + ' sekarang Admin & terverifikasi.');
}

/**
 * Buat (atau reset password) akun Admin langsung dari editor.
 * 1) Isi PASSWORD di bawah dengan password baru, 2) jalankan fungsi ini sekali,
 * 3) kembalikan PASSWORD ke teks semula agar tidak tersimpan di kode.
 */
function createAdmin() {
  const EMAIL = ADMIN_EMAIL_TO_PROMOTE;
  const NAME = 'Admin PT. Global Mega Indonesia';
  const ROLE = 'System Administrator';
  const PASSWORD = 'GANTI_DENGAN_PASSWORD_BARU';   // minimal 6 karakter

  if (PASSWORD === 'GANTI_DENGAN_PASSWORD_BARU' || PASSWORD.length < 6) {
    throw new Error('Isi konstanta PASSWORD dengan password baru (min. 6 karakter) lalu jalankan lagi.');
  }
  const email = lower_(EMAIL);
  const salt = Utilities.getUuid();
  const existing = rows_().find(function (x) { return lower_(x.email) === email; });

  if (existing) {
    setCell_(existing._row, 'passwordHash', hash_(salt, PASSWORD));
    setCell_(existing._row, 'salt', salt);
    setCell_(existing._row, 'isAdmin', true);
    setCell_(existing._row, 'approved', true);
    setCell_(existing._row, 'verified', true);
    setCell_(existing._row, 'verifiedAt', now_());
  } else {
    sheet_().appendRow(['usr_admin_' + Date.now(), NAME, ROLE, email, hash_(salt, PASSWORD), salt,
                        true, true, true, 'ACT-ADMIN', now_(), now_(), true, now_(), '', '']);
  }
  Logger.log('Admin ' + email + ' siap. Kembalikan PASSWORD di kode ke teks semula.');
}

/**
 * Pindahkan akun dari tab lama "Users" (kolom: ID, Nama, Jabatan, Email, Password, IsAdmin,
 * Verified, ActivationSent, ActivationToken, RegisteredAt, VerifiedAt) ke tab GMI_Users.
 * Password teks biasa otomatis di-hash. Email yang sudah ada dilewati. Aman dijalankan berulang.
 */
function migrateOldUsers() {
  const OLD_SHEET = 'Users';
  const old = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(OLD_SHEET);
  if (!old) throw new Error('Tab "' + OLD_SHEET + '" tidak ditemukan.');

  const v = old.getDataRange().getValues();
  const h = v[0].map(function (x) { return String(x).trim().toLowerCase(); });
  const col = function (name) { return h.indexOf(name); };
  if (col('email') === -1 || col('password') === -1) {
    throw new Error('Tab "' + OLD_SHEET + '" harus punya kolom Email dan Password.');
  }

  const existing = rows_().map(function (x) { return lower_(x.email); });
  let added = 0;
  v.slice(1).forEach(function (r) {
    const email = lower_(r[col('email')]);
    const pw = String(r[col('password')] || '');
    if (!email || !pw || existing.indexOf(email) !== -1) return;

    const get = function (name, def) { const i = col(name); return (i === -1 || r[i] === '') ? def : r[i]; };
    const salt = Utilities.getUuid();
    sheet_().appendRow([
      get('id', 'usr_' + Date.now() + '_' + added),
      get('nama', ''), get('jabatan', ''), email,
      hash_(salt, pw), salt,
      bool_(get('isadmin', false)), bool_(get('verified', false)), bool_(get('activationsent', false)),
      get('activationtoken', 'ACT-' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase()),
      get('registeredat', now_()), get('verifiedat', ''),
      bool_(get('verified', false)) || bool_(get('activationsent', false)), '', '', ''
    ]);
    existing.push(email);
    added++;
  });
  Logger.log('Migrasi selesai: ' + added + ' akun dipindahkan ke ' + SHEET_NAME + '.');
}

/* ======================= CHAT ANTAR USER ======================= */
/* Ruang: 'all' (semua karyawan) atau 'dm:emailA|emailB' (email terurut). Polling ringan memakai cache 'chat_max'.
 * Lampiran disimpan di Google Drive (folder "GMI Chat Files", privat) dan hanya bisa diunduh lewat chat_file
 * oleh peserta percakapan. Jalankan authorize() sekali agar izin Drive diberikan. */

const CHAT_SHEET = 'GMI_Chat';
const CHAT_HEADERS = ['id', 'room', 'fromEmail', 'fromName', 'text', 'ts', 'fileId', 'fileName', 'fileType', 'fileSize', 'hiddenBy', 'deletedAt'];
const CHAT_MAX_LEN = 1000;
const CHAT_KEEP_ROWS = 6000;
const CHAT_FILE_MAX_BYTES = 5 * 1024 * 1024;
const CHAT_FILE_BLOCKED = /\.(exe|bat|cmd|com|scr|msi|dll|js|jse|vbs|vbe|wsf|ps1|sh|jar|apk|app|html?|svg|hta|lnk|reg)$/i;

let chatSheetReady_ = false;
function chatSheet_() {
  const sh = plainSheet_(CHAT_SHEET, CHAT_HEADERS);
  if (!chatSheetReady_) {
    if (sh.getMaxColumns() < CHAT_HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), CHAT_HEADERS.length - sh.getMaxColumns());
    const head = sh.getRange(1, 1, 1, CHAT_HEADERS.length).getValues()[0].map(String);
    if (head.join('|') !== CHAT_HEADERS.join('|')) sh.getRange(1, 1, 1, CHAT_HEADERS.length).setValues([CHAT_HEADERS]);   // migrasi sheet lama
    chatSheetReady_ = true;
  }
  return sh;
}

function chatRow_(r) {
  return { id: String(r[0]), room: String(r[1]), from: lower_(r[2]), name: String(r[3]), text: String(r[4]), ts: String(r[5]),
           fileId: String(r[6] || ''), fileName: String(r[7] || ''), fileType: String(r[8] || ''), fileSize: Number(r[9]) || 0,
           hiddenBy: String(r[10] || '').toLowerCase().split(',').filter(Boolean), deletedAt: Number(r[11]) || 0 };
}

/** Baca paling banyak n baris terakhir sebagai objek. */
function chatTail_(n) {
  const sh = chatSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - n + 1);
  return sh.getRange(start, 1, last - start + 1, CHAT_HEADERS.length).getValues().map(chatRow_);
}

function chatMax_() {
  const cache = CacheService.getScriptCache();
  let m = cache.get('chat_max');
  if (m === null) {
    const t = chatTail_(1);
    m = t.length ? t[0].id : '0';
    cache.put('chat_max', m, SESSION_TTL);
  }
  return m;
}

function chatRoom_(me, withEmail) {
  const w = lower_(withEmail);
  if (!w || w === 'all') return 'all';
  if (w === lower_(me.email)) return null;
  const other = rows_().find(function (x) { return lower_(x.email) === w && bool_(x.verified); });
  if (!other) return null;
  return 'dm:' + [lower_(me.email), w].sort().join('|');
}

function chatCanSee_(room, myEmail) {
  if (room === 'all') return true;
  if (room.indexOf('dm:') !== 0) return false;
  return room.slice(3).split('|').indexOf(myEmail) >= 0;
}

function chatSeen_(m, mine) { return m.hiddenBy.indexOf(mine) < 0; }

function chatOut_(m) {
  if (m.deletedAt) return { id: m.id, from: m.from, name: m.name, text: '', ts: m.ts, recalled: true };
  const o = { id: m.id, from: m.from, name: m.name, text: m.text, ts: m.ts };
  if (m.fileId) o.file = { name: m.fileName, type: m.fileType, size: m.fileSize };
  return o;
}

function chatPreview_(m) { if (m.deletedAt) return 'Pesan ditarik'; return m.text ? m.text.slice(0, 80) : (m.fileId ? '📎 ' + m.fileName : ''); }

/* ---- Status online ---- */
const PRES_ONLINE_MS = 90 * 1000;   // dianggap online bila ada aktivitas dalam 90 detik terakhir

function presSet_(email, on) {
  CacheService.getScriptCache().put('pres_' + lower_(email), Date.now() + ',' + (on ? 1 : 0), SESSION_TTL);
}

function chatEmails_() {
  const cache = CacheService.getScriptCache();
  const raw = cache.get('chat_emails');
  if (raw) { try { return JSON.parse(raw); } catch (e) {} }
  const list = rows_().filter(function (u) { return bool_(u.verified); }).map(function (u) { return lower_(u.email); });
  cache.put('chat_emails', JSON.stringify(list), 300);
  return list;
}

/** {email: {t: waktuAktifTerakhir(ms), on: 1|0}} untuk semua user yang pernah terlihat. */
function presGet_() {
  const cache = CacheService.getScriptCache();
  const emails = chatEmails_(), out = {}, now = Date.now();
  for (let i = 0; i < emails.length; i += 90) {
    const part = emails.slice(i, i + 90);
    const got = cache.getAll(part.map(function (e) { return 'pres_' + e; }));
    part.forEach(function (e) {
      const v = got['pres_' + e];
      if (!v) return;
      const sp = String(v).split(',');
      const t = Number(sp[0]) || 0;
      out[e] = { t: t, on: (sp[1] === '1' && now - t < PRES_ONLINE_MS) ? 1 : 0 };
    });
  }
  return out;
}

function chatUpd_() {
  const cache = CacheService.getScriptCache();
  let u = cache.get('chat_upd');
  if (u === null) {
    u = String(chatTail_(800).reduce(function (mx, m) { return Math.max(mx, m.deletedAt); }, 0));
    cache.put('chat_upd', u, SESSION_TTL);
  }
  return u;
}

function chatPing_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  presSet_(me.email, true);
  return { ok: true, presence: presGet_() };
}

function chatOffline_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false };
  presSet_(me.email, false);
  return { ok: true };
}

/** Hapus pesan. mode 'me' = sembunyikan untuk saya saja; 'all' = tarik pesan (pengirim atau Admin). */
function chatDelete_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const mine = lower_(me.email);
  const id = String(p.id || '');
  const mode = p.mode === 'all' ? 'all' : 'me';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = chatSheet_();
    const last = sh.getLastRow();
    if (last < 2) return { ok: false, message: 'Pesan tidak ditemukan' };
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    let row = 0;
    for (let i = ids.length - 1; i >= 0; i--) { if (String(ids[i][0]) === id) { row = i + 2; break; } }
    if (!row) return { ok: false, message: 'Pesan tidak ditemukan' };
    const m = chatRow_(sh.getRange(row, 1, 1, CHAT_HEADERS.length).getValues()[0]);
    if (!chatCanSee_(m.room, mine)) return { ok: false, message: 'Pesan tidak ditemukan' };

    if (mode === 'me') {
      if (m.hiddenBy.indexOf(mine) < 0) sh.getRange(row, 11).setValue(m.hiddenBy.concat([mine]).join(','));
      return { ok: true, mode: 'me' };
    }
    if (m.from !== mine && !bool_(me.isAdmin)) return { ok: false, message: 'Hanya pengirim yang dapat menarik pesan' };
    if (m.deletedAt) return { ok: true, mode: 'all' };
    if (m.fileId) { try { DriveApp.getFileById(m.fileId).setTrashed(true); } catch (e) {} }
    const now = Date.now();
    sh.getRange(row, 5).setValue('');                       // teks
    sh.getRange(row, 7, 1, 4).setValues([['', '', '', 0]]); // fileId, fileName, fileType, fileSize
    sh.getRange(row, 12).setValue(now);                     // deletedAt
    CacheService.getScriptCache().put('chat_upd', String(now), SESSION_TTL);
    return { ok: true, mode: 'all', upd: String(now) };
  } finally { lock.releaseLock(); }
}

function chatFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('CHAT_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* folder dihapus: buat ulang */ } }
  const f = DriveApp.createFolder('GMI Chat Files');
  props.setProperty('CHAT_FOLDER_ID', f.getId());
  return f;
}

function chatSafeName_(n) {
  return String(n || 'file').replace(/[\\\/\r\n\t<>:"|?*]/g, '_').replace(/\s+/g, ' ').trim().slice(0, 120) || 'file';
}

function chatUsers_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const users = rows_().filter(function (u) { return bool_(u.verified) && lower_(u.email) !== lower_(me.email); })
    .map(function (u) { return { name: u.name, role: u.role, email: lower_(u.email) }; });
  users.sort(function (a, b) { return String(a.name).localeCompare(String(b.name)); });
  presSet_(me.email, true);
  return { ok: true, users: users, presence: presGet_() };
}

function chatSend_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const text = String(p.text || '').replace(/\r\n/g, '\n').trim().slice(0, CHAT_MAX_LEN);
  const f = p.file && typeof p.file === 'object' ? p.file : null;
  if (!text && !f) return { ok: false, message: 'Pesan kosong' };
  const room = chatRoom_(me, p.to);
  if (!room) return { ok: false, message: 'Penerima tidak valid' };

  const cache = CacheService.getScriptCache();
  const rlKey = 'chat_rl_' + lower_(me.email);
  if (cache.get(rlKey)) return { ok: false, message: 'Terlalu cepat, tunggu sebentar' };
  cache.put(rlKey, '1', 1);

  let fileId = '', fileName = '', fileType = '', fileSize = 0;
  if (f) {
    fileName = chatSafeName_(f.name);
    if (CHAT_FILE_BLOCKED.test(fileName)) return { ok: false, message: 'Jenis file tidak diizinkan' };
    const b64 = String(f.data || '');
    if (!b64 || !/^[A-Za-z0-9+\/=\r\n]+$/.test(b64)) return { ok: false, message: 'Data file tidak valid' };
    if (b64.length > CHAT_FILE_MAX_BYTES * 1.4) return { ok: false, message: 'Ukuran file maksimal 5 MB' };
    const bytes = Utilities.base64Decode(b64);
    if (bytes.length > CHAT_FILE_MAX_BYTES) return { ok: false, message: 'Ukuran file maksimal 5 MB' };
    fileType = String(f.type || 'application/octet-stream').slice(0, 100);
    fileSize = bytes.length;
    try {
      const file = chatFolder_().createFile(Utilities.newBlob(bytes, fileType, fileName));
      fileId = file.getId();
    } catch (err) {
      if (/izin|permission|authoriz/i.test(String(err && err.message))) {
        return { ok: false, message: 'Izin Google Drive belum diberikan. Admin: jalankan fungsi authorizeDrive di Apps Script, lalu Deploy versi baru.' };
      }
      return { ok: false, message: 'Gagal menyimpan lampiran: ' + (err && err.message) };
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const id = String(Math.max(Date.now(), Number(chatMax_()) + 1));
    const ts = new Date().toISOString();
    const sh = chatSheet_();
    sh.appendRow([id, room, lower_(me.email), me.name, text, ts, fileId, fileName, fileType, fileSize]);
    cache.put('chat_max', id, SESSION_TTL);
    if (sh.getLastRow() > CHAT_KEEP_ROWS + 1000) sh.deleteRows(2, 1000);   // buang pesan terlama
    return { ok: true, message: chatOut_({ id: id, from: lower_(me.email), name: me.name, text: text, ts: ts, fileId: fileId, fileName: fileName, fileType: fileType, fileSize: fileSize }) };
  } finally { lock.releaseLock(); }
}

/** Unduh lampiran. Hanya peserta percakapan yang boleh. */
function chatFile_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const id = String(p.id || '');
  if (!id) return { ok: false, message: 'Pesan tidak valid' };
  const sh = chatSheet_();
  const last = sh.getLastRow();
  if (last < 2) return { ok: false, message: 'Lampiran tidak ditemukan' };
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  let row = 0;
  for (let i = ids.length - 1; i >= 0; i--) { if (String(ids[i][0]) === id) { row = i + 2; break; } }
  if (!row) return { ok: false, message: 'Lampiran tidak ditemukan' };
  const m = chatRow_(sh.getRange(row, 1, 1, CHAT_HEADERS.length).getValues()[0]);
  if (!m.fileId || !chatCanSee_(m.room, lower_(me.email))) return { ok: false, message: 'Lampiran tidak ditemukan' };
  try {
    const blob = DriveApp.getFileById(m.fileId).getBlob();
    return { ok: true, name: m.fileName, type: m.fileType, data: Utilities.base64Encode(blob.getBytes()) };
  } catch (e) {
    return { ok: false, message: 'File sudah tidak tersedia' };
  }
}

function chatPoll_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const room = chatRoom_(me, p.with);
  if (!room) return { ok: false, message: 'Percakapan tidak valid' };
  const mine = lower_(me.email);
  const since = Number(p.since) || 0;
  const updSince = Number(p.upd) || 0;
  const max = chatMax_(), upd = chatUpd_();
  if (since && since >= Number(max) && updSince >= Number(upd)) return { ok: true, messages: [], recalled: [], max: max, upd: upd };

  const tail = chatTail_(since ? 400 : 2000).filter(function (m) { return m.room === room && chatSeen_(m, mine); });
  let msgs = tail.filter(function (m) { return Number(m.id) > since; });
  if (!since) msgs = msgs.slice(-60);      // muat awal: 60 pesan terakhir
  const recalled = since ? tail.filter(function (m) { return m.deletedAt > updSince && Number(m.id) <= since; }).map(function (m) { return m.id; }) : [];
  return { ok: true, messages: msgs.map(chatOut_), recalled: recalled, max: max, upd: upd };
}

/* ======================= PANGGILAN VIDEO (WebRTC signaling) ======================= */
/* Media (suara & gambar) mengalir langsung antar browser (peer-to-peer). Server ini hanya menyampaikan
 * pesan sinyal singkat (invite/accept/offer/answer/ice/end) lewat antrean CacheService per penerima.
 * Server TURN (opsional, untuk jaringan yang memblokir P2P): isi baris di sheet GMI_Config:
 *   turn_urls  = turn:host:3478,turns:host:5349     turn_user = ...     turn_cred = ...
 */
const CALL_TYPES = ['invite', 'accept', 'reject', 'busy', 'end', 'offer', 'answer', 'ice'];
const CALL_Q_TTL = 180;            // detik: antrean hangus bila tidak diambil
const CALL_ITEM_MAX_AGE = 120000;  // ms: sinyal lebih tua dari ini dibuang
const CALL_DATA_MAX = 14000;       // karakter per sinyal (SDP video ~3-8 ribu)
const CALL_Q_MAX_CHARS = 90000;    // batas nilai CacheService = 100 KB

/** Email dari token sesi tanpa membaca seluruh sheet user (dipanggil sering saat polling). */
function callEmail_(token) {
  if (!token) return '';
  const cache = CacheService.getScriptCache();
  const e = cache.get('sess_' + token);
  if (e && cache.get('seen_' + token)) return lower_(e);
  const u = sessionUser_(token);
  return u ? lower_(u.email) : '';
}

function callQGet_(email) {
  const raw = CacheService.getScriptCache().get('callq_' + lower_(email));
  if (!raw) return [];
  try { const a = JSON.parse(raw); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}

function callQPut_(email, q) {
  const cache = CacheService.getScriptCache(), key = 'callq_' + lower_(email);
  const cutoff = Date.now() - CALL_ITEM_MAX_AGE;
  q = q.filter(function (x) { return x.ts >= cutoff; });
  let s = JSON.stringify(q);
  while (s.length > CALL_Q_MAX_CHARS && q.length) { q.shift(); s = JSON.stringify(q); }
  if (q.length) cache.put(key, s, CALL_Q_TTL); else cache.remove(key);
}

function callConfig_(p) {
  if (!callEmail_(p.sessionToken)) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const cache = CacheService.getScriptCache();
  const hit = cache.get('call_ice');
  if (hit) { try { return { ok: true, iceServers: JSON.parse(hit) }; } catch (e) {} }
  const cfg = readConfig_();
  const servers = [{ urls: ['stun:stun.l.google.com:19302', 'stun:stun1.l.google.com:19302'] }];
  if (cfg.turn_urls && cfg.turn_user && cfg.turn_cred) {
    servers.push({
      urls: String(cfg.turn_urls).split(',').map(function (s) { return s.trim(); }).filter(Boolean),
      username: cfg.turn_user, credential: cfg.turn_cred
    });
  }
  cache.put('call_ice', JSON.stringify(servers), 300);
  return { ok: true, iceServers: servers };
}

/** Kirim satu atau beberapa sinyal ke lawan bicara. p = {to, callId, items:[{type, data}]} */
function callSend_(p) {
  const me = callEmail_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const to = lower_(p.to);
  const callId = String(p.callId || '').slice(0, 60);
  if (!callId || !to || to === me) return { ok: false, message: 'Tujuan panggilan tidak valid' };
  if (chatEmails_().indexOf(to) < 0) return { ok: false, message: 'Pengguna tujuan tidak ditemukan' };
  const items = Array.isArray(p.items) ? p.items.slice(0, 20) : [];
  if (!items.length) return { ok: false, message: 'Tidak ada sinyal' };

  let fromName = '';
  if (items.some(function (x) { return x && x.type === 'invite'; })) {
    const u = sessionUser_(p.sessionToken);
    fromName = u ? String(u.name) : me;
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    const q = callQGet_(to);
    let seq = q.length ? q[q.length - 1].seq : 0;
    items.forEach(function (x) {
      if (!x || CALL_TYPES.indexOf(x.type) < 0) return;
      const data = x.data === undefined || x.data === null ? '' : String(x.data);
      if (data.length > CALL_DATA_MAX) return;
      seq = Math.max(Date.now(), seq + 1);
      q.push({ seq: seq, from: me, fromName: x.type === 'invite' ? fromName : '', callId: callId, type: x.type, data: data, ts: Date.now() });
    });
    callQPut_(to, q);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/** Ambil sinyal untuk saya. p.ack = seq terakhir yang sudah diproses (dihapus dari antrean). */
function callPoll_(p) {
  const me = callEmail_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  let q = callQGet_(me);
  if (!q.length) return { ok: true, items: [], now: Date.now() };
  const ack = Number(p.ack) || 0;
  if (q.some(function (x) { return x.seq <= ack; })) {
    const lock = LockService.getScriptLock();
    lock.waitLock(8000);
    try {
      q = callQGet_(me).filter(function (x) { return x.seq > ack; });
      callQPut_(me, q);
    } finally { lock.releaseLock(); }
  }
  return { ok: true, items: q.filter(function (x) { return x.seq > ack; }), now: Date.now() };
}

/** Ringkasan percakapan + jumlah belum dibaca + status online. p.read = {room: idTerakhirDibaca} dari browser. */
function chatSummary_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const mine = lower_(me.email);
  presSet_(mine, true);                       // setiap ringkasan = detak "sedang online"
  const presence = presGet_();
  const max = chatMax_(), upd = chatUpd_();
  if (p.since && String(p.since) === max && String(p.upd || '') === upd) return { ok: true, unchanged: true, max: max, upd: upd, presence: presence };
  const read = p.read && typeof p.read === 'object' ? p.read : {};
  const last = {}, unread = {};
  chatTail_(800).forEach(function (m) {
    if (!chatCanSee_(m.room, mine) || !chatSeen_(m, mine)) return;
    last[m.room] = m;
    if (m.from !== mine && !m.deletedAt && Number(m.id) > (Number(read[m.room]) || 0)) unread[m.room] = (unread[m.room] || 0) + 1;
  });
  const rooms = Object.keys(last).map(function (r) {
    const m = last[r];
    const other = r === 'all' ? 'all' : r.slice(3).split('|').filter(function (e) { return e !== mine; })[0] || '';
    return { room: r, with: other, lastId: m.id, lastFrom: m.from, lastName: m.name, lastText: chatPreview_(m), lastTs: m.ts, unread: unread[r] || 0 };
  });
  return { ok: true, rooms: rooms, max: max, upd: upd, presence: presence };
}
