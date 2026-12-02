/**
 * ============================================================
 *  Electric.gs — akses Electrical Engineering Division
 *  File TAMBAHAN: di Apps Script klik "+" -> Script -> beri nama "Electric", tempel isi file ini.
 *  Memakai fungsi dari Code.gs (sessionUser_, rows_, attConfig_, bool_).
 *
 *  Lalu di Code.gs, fungsi handle_, tambahkan satu baris tepat di bawah  case 'set_work_config': ...
 *      case 'elc_me': out = elcMe_(p); break;
 *  dan Deploy -> Kelola deployment -> Versi baru.
 *
 *  Aturan akses: akun GMI Portal yang sudah aktif DAN Jabatan/Divisi-nya memuat kata "Electric"/"Electrical"/"ELC",
 *  atau akun Admin portal (menjadi Admin ELC). Selain itu ditolak.
 * ============================================================
 */

const ELC_ROLE_RE = /electric|\belc\b/i;

function elcIsTeam_(u) { return bool_(u.isAdmin) || ELC_ROLE_RE.test(String(u.role || '')); }

function elcMe_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, code: 'session', message: 'Sesi tidak valid atau sudah berakhir' };
  if (!elcIsTeam_(u)) {
    return { ok: false, code: 'forbidden', message: 'Halaman ini hanya untuk tim Electrical Engineering yang terdaftar di GMI Portal. Jabatan/Divisi akun Anda: "' + String(u.role || '-') + '".' };
  }
  const isAdmin = bool_(u.isAdmin), cfg = attConfig_();
  const team = isAdmin ? rows_().filter(function (x) { return bool_(x.verified) && ELC_ROLE_RE.test(String(x.role || '')); })
    .map(function (x) { return { name: String(x.name), email: lower_(x.email) }; })
    .sort(function (a, b) { return a.name.localeCompare(b.name); }) : [];
  return {
    ok: true,
    me: { name: String(u.name), email: lower_(u.email), role: String(u.role || ''), nik: String(u.nik || ''), phone: String(u.phone || ''),
          photo: String(u.photo || ''), isElcAdmin: isAdmin },
    team: team,
    work: { configured: cfg.officeLat !== '' && cfg.officeLng !== '' && !isNaN(cfg.officeLat), lat: cfg.officeLat, lng: cfg.officeLng, radius: cfg.officeRadius }
  };
}