/**
 * ============================================================
 *  Electric.gs — akses Electrical Engineering Division
 *  File TAMBAHAN: di Apps Script klik "+" -> Script -> beri nama "Electric", tempel isi file ini.
 *  Memakai fungsi dari Code.gs (sessionUser_, rows_, attConfig_, bool_).
 *
 *  Lalu di Code.gs, fungsi handle_, harus ada dua baris:
 *      case 'elc_me': out = elcMe_(p); break;
 *      case 'elc_set_role': out = elcSetRole_(p); break;
 *      case 'elc_acts_get' / 'elc_act_create' / 'elc_act_submit' / 'elc_act_delete' / 'elc_act_import'  (lihat Code.gs)
 *  dan Deploy -> Kelola deployment -> Versi baru.
 *
 *  Aturan akses: akun GMI Portal yang sudah aktif DAN Jabatan/Divisi-nya memuat kata "Electric"/"Electrical"/"ELC",
 *  atau akun Admin portal (menjadi Admin ELC). Selain itu ditolak.
 * ============================================================
 */

const ELC_ROLE_RE = /electric|\belc\b/i;

/* ---- Role akun Electrical: Admin, Leader, Manager, Staff, Intern ----
 * Disimpan di sheet GMI_ElcRoles (email, role). Admin Portal selalu berstatus "Admin" dan tidak bisa diubah.
 * Akun tanpa data = "Staff". Hanya role "Admin" yang membuka Panel Admin ELC dan boleh mengubah role. */
const ELC_ROLES = ['Admin', 'Leader', 'Manager', 'Staff', 'Intern'];
const ELC_DEFAULT_ROLE = 'Staff';
const ELC_ROLE_SHEET = 'GMI_ElcRoles';
const ELC_ROLE_HEADERS = ['email', 'role', 'updatedBy', 'updatedAt'];

function elcRoleMap_() {
  const sh = plainSheet_(ELC_ROLE_SHEET, ELC_ROLE_HEADERS);
  const last = sh.getLastRow(), map = {};
  if (last < 2) return map;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) {
    const role = ELC_ROLES.filter(function (x) { return x.toLowerCase() === String(r[1]).toLowerCase(); })[0];
    if (r[0] && role) map[lower_(r[0])] = role;
  });
  return map;
}

function elcRoleOf_(u, map) {
  if (bool_(u.isAdmin)) return 'Admin';            // Admin Portal selalu Admin
  return (map || elcRoleMap_())[lower_(u.email)] || ELC_DEFAULT_ROLE;
}

function elcIsAdmin_(u) { return elcRoleOf_(u) === 'Admin'; }

function elcIsTeam_(u) { return bool_(u.isAdmin) || ELC_ROLE_RE.test(String(u.role || '')) || elcRoleOf_(u) === 'Admin'; }

function elcMe_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, code: 'session', message: 'Sesi tidak valid atau sudah berakhir' };
  if (!elcIsTeam_(u)) {
    return { ok: false, code: 'forbidden', message: 'Halaman ini hanya untuk tim Electrical Engineering yang terdaftar di GMI Portal. Jabatan/Divisi akun Anda: "' + String(u.role || '-') + '".' };
  }
  const map = elcRoleMap_();
  const elcRole = elcRoleOf_(u, map);
  const isAdmin = elcRole === 'Admin', cfg = attConfig_();
  const member = function (x) {
    return { name: String(x.name), email: lower_(x.email), jabatan: String(x.role || ''), elcRole: elcRoleOf_(x, map), locked: bool_(x.isAdmin) };
  };
  const team = isAdmin ? rows_().filter(function (x) { return bool_(x.verified) && (ELC_ROLE_RE.test(String(x.role || '')) || elcRoleOf_(x, map) === 'Admin'); })
    .map(member).sort(function (a, b) { return a.name.localeCompare(b.name); }) : [];
  return {
    ok: true,
    me: { name: String(u.name), email: lower_(u.email), role: String(u.role || ''), nik: String(u.nik || ''), phone: String(u.phone || ''),
          photo: String(u.photo || ''), isElcAdmin: isAdmin, elcRole: elcRole },
    roles: ELC_ROLES,
    team: team,
    work: { configured: cfg.officeLat !== '' && cfg.officeLng !== '' && !isNaN(cfg.officeLat), lat: cfg.officeLat, lng: cfg.officeLng, radius: cfg.officeRadius },
    home: elcHomeRead_()   // konten Beranda (null = belum pernah diedit Admin, klien memakai teks bawaan)
  };
}

/** Ubah role akun anggota tim. HANYA role Admin. p.email, p.elcRole. */
function elcSetRole_(p) {
  const me = sessionUser_(p.sessionToken);
  if (!me) return { ok: false, code: 'session', message: 'Sesi tidak valid atau sudah berakhir' };
  if (!elcIsAdmin_(me)) return { ok: false, message: 'Hanya Admin yang dapat mengubah role akun.' };
  const email = lower_(p.email);
  const role = ELC_ROLES.filter(function (x) { return x.toLowerCase() === String(p.elcRole || '').toLowerCase(); })[0];
  if (!role) return { ok: false, message: 'Role tidak valid. Pilihan: ' + ELC_ROLES.join(', ') };
  const target = rows_().find(function (x) { return lower_(x.email) === email && bool_(x.verified); });
  if (!target) return { ok: false, message: 'Akun tidak ditemukan atau belum aktif.' };
  if (bool_(target.isAdmin)) return { ok: false, message: 'Role Admin Portal tidak dapat diubah.' };
  if (!ELC_ROLE_RE.test(String(target.role || '')) && elcRoleOf_(target) !== 'Admin') {
    return { ok: false, message: 'Akun ini bukan anggota tim Electrical (Jabatan/Divisi: "' + String(target.role || '-') + '").' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = plainSheet_(ELC_ROLE_SHEET, ELC_ROLE_HEADERS);
    const last = sh.getLastRow();
    let row = 0;
    if (last >= 2) {
      const emails = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < emails.length; i++) { if (lower_(emails[i][0]) === email) { row = i + 2; break; } }
    }
    const vals = [email, role, lower_(me.email), now_()];
    if (row) sh.getRange(row, 1, 1, 4).setValues([vals]); else sh.appendRow(vals);
  } finally { lock.releaseLock(); }
  return { ok: true, email: email, elcRole: role };
}

/* ---- Aktivitas penugasan (disimpan di server agar sampai ke user yang ditugaskan) ---- */
const ELC_ACT_SHEET = 'GMI_ElcActivities';
const ELC_ACT_HEADERS = ['id', 'title', 'description', 'assignedEmail', 'assignedName', 'createdBy', 'createdByEmail',
  'priority', 'deadline', 'status', 'submittedNote', 'submittedAt', 'evidenceFile', 'createdAt',
  'customerName', 'projectNo', 'tasks'];   // kolom 15-17 ditambahkan belakangan; sheet lama dimigrasi otomatis oleh elcActSheet_
const ELC_MAX_TASKS = 20;
const ELC_PRIORITIES = ['Tinggi', 'Sedang', 'Normal'];
const ELC_STATUSES = ['Selesai', 'Belum Selesai'];

function elcActSheet_() {
  const sh = plainSheet_(ELC_ACT_SHEET, ELC_ACT_HEADERS);
  const n = ELC_ACT_HEADERS.length, have = sh.getLastColumn();
  if (have < n) {   // sheet lama (14 kolom): tambahkan kolom baru customerName, projectNo, tasks
    if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
    sh.getRange(1, have + 1, sh.getMaxRows(), n - have).setNumberFormat('@');
    sh.getRange(1, have + 1, 1, n - have).setValues([ELC_ACT_HEADERS.slice(have)]);
  }
  return sh;
}

/** Daftar pekerjaan: array teks, dibersihkan (trim, buang yang kosong, maks ELC_MAX_TASKS item @300 karakter). */
function elcCleanTasks_(arr) {
  return (Array.isArray(arr) ? arr : []).map(function (t) { return String(t === undefined || t === null ? '' : t).replace(/\s+/g, ' ').trim().slice(0, 300); })
    .filter(function (t) { return t; }).slice(0, ELC_MAX_TASKS);
}

/** Baca kolom tasks (JSON). Data lama tanpa tasks: pecah kolom description per baris. */
function elcTasksOf_(o) {
  let t = [];
  try { t = JSON.parse(o.tasks || '[]'); } catch (e) { t = []; }
  t = elcCleanTasks_(t);
  if (!t.length && o.description) t = elcCleanTasks_(String(o.description).split(/\r?\n/));
  return t;
}

function elcActObj_(r) {
  const o = {};
  ELC_ACT_HEADERS.forEach(function (h, i) { o[h] = String(r[i] === undefined || r[i] === null ? '' : r[i]); });
  return o;
}

function elcActOut_(o) {
  return { id: o.id, title: o.title, description: o.description, customerName: o.customerName, projectNo: o.projectNo, tasks: elcTasksOf_(o),
    assignedTo: o.assignedName, assignedEmail: lower_(o.assignedEmail),
    createdBy: o.createdBy, priority: o.priority, deadline: o.deadline, status: o.status || 'Belum Selesai',
    submittedNote: o.submittedNote, submittedAt: o.submittedAt, evidenceFile: o.evidenceFile, createdAt: o.createdAt };
}

/** Pengguna tim ELC yang sudah login; mengembalikan {u} atau {err}. */
function elcAuth_(p, needAdmin) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { err: { ok: false, code: 'session', message: 'Sesi tidak valid atau sudah berakhir' } };
  if (!elcIsTeam_(u)) return { err: { ok: false, code: 'forbidden', message: 'Akses khusus tim Electrical Engineering.' } };
  const isAdmin = elcIsAdmin_(u);
  if (needAdmin && !isAdmin) return { err: { ok: false, message: 'Hanya Admin ELC yang dapat melakukan ini.' } };
  return { u: u, isAdmin: isAdmin };
}

function elcFindActRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) { if (String(ids[i][0]) === String(id)) return i + 2; }
  return 0;
}

function elcActsGet_(p) {
  const a = elcAuth_(p, false); if (a.err) return a.err;
  const sh = elcActSheet_(), last = sh.getLastRow();
  let list = last < 2 ? [] : sh.getRange(2, 1, last - 1, ELC_ACT_HEADERS.length).getValues().map(elcActObj_);
  const mine = lower_(a.u.email);
  if (!a.isAdmin) list = list.filter(function (o) { return lower_(o.assignedEmail) === mine; });
  list.reverse();   // terbaru di atas
  return { ok: true, activities: list.slice(0, 500).map(elcActOut_), isAdmin: a.isAdmin };
}

function elcAssignee_(email) {
  const e = lower_(email);
  return rows_().find(function (x) { return lower_(x.email) === e && bool_(x.verified) && ELC_ROLE_RE.test(String(x.role || '')); }) || null;
}

function elcNewActId_() { return 'ACT-' + Date.now().toString(36).toUpperCase() + Math.floor(Math.random() * 36).toString(36).toUpperCase(); }

function elcActCreate_(p) {
  const a = elcAuth_(p, true); if (a.err) return a.err;
  const title = String(p.title || '').trim().slice(0, 150);
  const customerName = String(p.customerName || '').trim().slice(0, 120);
  const projectNo = String(p.projectNo || '').trim().toUpperCase().slice(0, 40);
  // Daftar pekerjaan (p.tasks). Klien lama hanya mengirim p.description: dipecah per baris.
  const tasks = elcCleanTasks_(Array.isArray(p.tasks) ? p.tasks : String(p.description || '').split(/\r?\n/));
  if (!title) return { ok: false, message: 'Nama aktivitas wajib diisi' };
  if (!customerName) return { ok: false, message: 'Customer name wajib diisi' };
  if (!projectNo) return { ok: false, message: 'No project wajib diisi' };
  if (!tasks.length) return { ok: false, message: 'Isi minimal satu deskripsi pekerjaan' };
  // Deadline 'YYYY-MM-DD' atau 'YYYY-MM-DD HH:mm' (WIB). Kosong = 3 hari dari sekarang, jam 17:00 (kompatibel dengan klien lama).
  let deadline = String(p.deadline || '').trim();
  if (!deadline) deadline = Utilities.formatDate(new Date(Date.now() + 3 * 86400000), 'Asia/Jakarta', 'yyyy-MM-dd') + ' 17:00';
  if (!/^\d{4}-\d{2}-\d{2}( \d{2}:\d{2})?$/.test(deadline)) return { ok: false, message: 'Format deadline tidak valid' };
  const desc = tasks.join('\n').slice(0, 3000);
  const target = elcAssignee_(p.assigneeEmail);
  if (!target) return { ok: false, message: 'PIC harus anggota tim Electrical yang aktif' };
  const priority = ELC_PRIORITIES.indexOf(p.priority) >= 0 ? p.priority : 'Sedang';
  const o = { id: elcNewActId_(), title: title, description: desc, assignedEmail: lower_(target.email), assignedName: String(target.name),
    createdBy: String(a.u.name), createdByEmail: lower_(a.u.email), priority: priority, deadline: deadline,
    status: 'Belum Selesai', submittedNote: '', submittedAt: '', evidenceFile: '', createdAt: now_(),
    customerName: customerName, projectNo: projectNo, tasks: JSON.stringify(tasks) };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { elcActSheet_().appendRow(ELC_ACT_HEADERS.map(function (h) { return o[h]; })); } finally { lock.releaseLock(); }
  return { ok: true, activity: elcActOut_(o) };
}

function elcActSubmit_(p) {
  const a = elcAuth_(p, false); if (a.err) return a.err;
  const status = ELC_STATUSES.indexOf(p.status) >= 0 ? p.status : null;
  if (!status) return { ok: false, message: 'Status tidak valid' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = elcActSheet_(), row = elcFindActRow_(sh, p.id);
    if (!row) return { ok: false, message: 'Aktivitas tidak ditemukan' };
    const o = elcActObj_(sh.getRange(row, 1, 1, ELC_ACT_HEADERS.length).getValues()[0]);
    if (!a.isAdmin && lower_(o.assignedEmail) !== lower_(a.u.email)) return { ok: false, message: 'Aktivitas ini bukan penugasan Anda' };
    o.status = status; o.submittedNote = String(p.note || '').trim().slice(0, 1000);
    o.evidenceFile = String(p.evidence || '').trim().slice(0, 300); o.submittedAt = now_();
    sh.getRange(row, 1, 1, ELC_ACT_HEADERS.length).setValues([ELC_ACT_HEADERS.map(function (h) { return o[h]; })]);
    return { ok: true, activity: elcActOut_(o) };
  } finally { lock.releaseLock(); }
}

function elcActDelete_(p) {
  const a = elcAuth_(p, true); if (a.err) return a.err;
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = elcActSheet_(), row = elcFindActRow_(sh, p.id);
    if (!row) return { ok: true };
    sh.deleteRow(row);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/** Pindahkan aktivitas lama yang tersimpan di browser Admin (localStorage). PIC dicocokkan lewat nama. */
function elcActImport_(p) {
  const a = elcAuth_(p, true); if (a.err) return a.err;
  const items = Array.isArray(p.items) ? p.items.slice(0, 100) : [];
  const team = rows_().filter(function (x) { return bool_(x.verified) && ELC_ROLE_RE.test(String(x.role || '')); });
  let imported = 0, skipped = 0;
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = elcActSheet_();
    items.forEach(function (it) {
      const t = team.find(function (x) { return lower_(x.name) === lower_(it.assignedTo); });
      const id = String(it.id || '').slice(0, 40);
      if (!t || !it.title || !id || elcFindActRow_(sh, id)) { skipped++; return; }
      const tasks = elcCleanTasks_(Array.isArray(it.tasks) ? it.tasks : String(it.description || '').split(/\r?\n/));
      const o = { id: id, title: String(it.title).slice(0, 150), description: String(it.description || '').slice(0, 1000),
        customerName: String(it.customerName || '').slice(0, 120), projectNo: String(it.projectNo || '').toUpperCase().slice(0, 40), tasks: JSON.stringify(tasks),
        assignedEmail: lower_(t.email), assignedName: String(t.name), createdBy: String(it.createdBy || a.u.name).slice(0, 80), createdByEmail: lower_(a.u.email),
        priority: ELC_PRIORITIES.indexOf(it.priority) >= 0 ? it.priority : 'Sedang', deadline: String(it.deadline || '').slice(0, 30),
        status: ELC_STATUSES.indexOf(it.status) >= 0 ? it.status : 'Belum Selesai', submittedNote: String(it.submittedNote || '').slice(0, 1000),
        submittedAt: String(it.submittedAt || '').slice(0, 40), evidenceFile: String(it.evidenceFile || '').slice(0, 300), createdAt: now_() };
      sh.appendRow(ELC_ACT_HEADERS.map(function (h) { return o[h]; }));
      imported++;
    });
  } finally { lock.releaseLock(); }
  return { ok: true, imported: imported, skipped: skipped };
}

/* ---- Konten Beranda divisi (sapaan, kartu info, pengumuman) — diedit oleh Admin ELC ----
 * Disimpan sebagai satu baris JSON di sheet GMI_ElcHome (key = 'home'). Dibaca semua anggota tim. */
const ELC_HOME_SHEET = 'GMI_ElcHome';
const ELC_HOME_HEADERS = ['key', 'json', 'updatedBy', 'updatedAt'];
const ELC_HOME_ICONS = ['shield-check', 'cpu', 'megaphone', 'info', 'alert-triangle', 'wrench', 'calendar-days', 'book-open', 'zap', 'users', 'clipboard-list', 'bell', 'file-text', 'star'];
const ELC_HOME_COLORS = ['blue', 'green', 'amber', 'red', 'purple', 'slate'];
const ELC_HOME_MAX_CARDS = 12, ELC_HOME_MAX_ANN = 20;

function elcHomeRead_() {
  const sh = plainSheet_(ELC_HOME_SHEET, ELC_HOME_HEADERS), last = sh.getLastRow();
  if (last < 2) return null;
  const v = sh.getRange(2, 1, last - 1, 4).getValues();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]) !== 'home') continue;
    try { const h = JSON.parse(String(v[i][1])); h.updatedBy = String(v[i][2] || ''); h.updatedAt = String(v[i][3] || ''); return h; } catch (e) { return null; }
  }
  return null;
}

/** Teks bersih. multi=true mempertahankan baris baru (maks 1 baris kosong berturut-turut). */
function elcHomeStr_(v, max, multi) {
  let s = String(v === undefined || v === null ? '' : v).replace(/\r\n?/g, '\n');
  s = multi ? s.replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n') : s.replace(/\s+/g, ' ');
  return s.trim().slice(0, max);
}

function elcHomeClean_(h) {
  h = h || {};
  const hero = h.hero || {};
  const out = { hero: { label: elcHomeStr_(hero.label, 80), title: elcHomeStr_(hero.title, 120), text: elcHomeStr_(hero.text, 600, true) }, cards: [], announcements: [] };
  (Array.isArray(h.cards) ? h.cards : []).slice(0, ELC_HOME_MAX_CARDS).forEach(function (c) {
    c = c || {};
    const title = elcHomeStr_(c.title, 80), text = elcHomeStr_(c.text, 500, true);
    if (!title && !text) return;
    out.cards.push({ icon: ELC_HOME_ICONS.indexOf(c.icon) >= 0 ? c.icon : 'info', color: ELC_HOME_COLORS.indexOf(c.color) >= 0 ? c.color : 'blue', title: title, text: text });
  });
  (Array.isArray(h.announcements) ? h.announcements : []).slice(0, ELC_HOME_MAX_ANN).forEach(function (a) {
    a = a || {};
    const title = elcHomeStr_(a.title, 100), text = elcHomeStr_(a.text, 800, true);
    if (!title && !text) return;
    out.announcements.push({ date: /^\d{4}-\d{2}-\d{2}$/.test(String(a.date || '')) ? String(a.date) : '', title: title, text: text });
  });
  return out;
}

function elcHomeGet_(p) {
  const a = elcAuth_(p, false); if (a.err) return a.err;
  return { ok: true, home: elcHomeRead_() };
}

/** HANYA Admin ELC. p.home = {hero:{label,title,text}, cards:[{icon,color,title,text}], announcements:[{date,title,text}]} */
function elcHomeSave_(p) {
  const a = elcAuth_(p, true); if (a.err) return a.err;
  const home = elcHomeClean_(p.home);
  if (!home.hero.title) return { ok: false, message: 'Judul sapaan wajib diisi' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = plainSheet_(ELC_HOME_SHEET, ELC_HOME_HEADERS), last = sh.getLastRow();
    let row = 0;
    if (last >= 2) { const keys = sh.getRange(2, 1, last - 1, 1).getValues(); for (let i = 0; i < keys.length; i++) { if (String(keys[i][0]) === 'home') { row = i + 2; break; } } }
    const vals = ['home', JSON.stringify(home), String(a.u.name), now_()];
    if (row) sh.getRange(row, 1, 1, 4).setValues([vals]); else sh.appendRow(vals);
    home.updatedBy = vals[2]; home.updatedAt = vals[3];
  } finally { lock.releaseLock(); }
  return { ok: true, home: home };
}
