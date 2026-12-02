/**
 * ============================================================
 *  Electric.gs — akses Electrical Engineering Division
 *  File TAMBAHAN: di Apps Script klik "+" -> Script -> beri nama "Electric", tempel isi file ini.
 *  Memakai fungsi dari Code.gs (sessionUser_, rows_, attConfig_, bool_).
 *
 *  Lalu di Code.gs, fungsi handle_, harus ada dua baris:
 *      case 'elc_me': out = elcMe_(p); break;
 *      case 'elc_set_role': out = elcSetRole_(p); break;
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
    work: { configured: cfg.officeLat !== '' && cfg.officeLng !== '' && !isNaN(cfg.officeLat), lat: cfg.officeLat, lng: cfg.officeLng, radius: cfg.officeRadius }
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
