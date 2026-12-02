/**
 * ============================================================
 *  Shop.gs — backend aplikasi Shop (order barang & stok gudang)
 *  File TAMBAHAN: di Apps Script klik "+" -> Script -> beri nama "Shop", tempel isi file ini.
 *  Memakai fungsi yang sudah ada di Code.gs (sessionUser_, plainSheet_, attNow_, bool_, lower_).
 *
 *  Setelah ditempel, buka Code.gs -> fungsi handle_ -> tambahkan 5 baris ini
 *  tepat di bawah  case 'set_work_config': ...  lalu Deploy -> Kelola deployment -> Versi baru:
 *
 *      case 'shop_get':          out = shopGet_(p); break;
 *      case 'shop_order_create': out = shopOrderCreate_(p); break;
 *      case 'shop_order_status': out = shopOrderStatus_(p); break;
 *      case 'shop_stock_save':   out = shopStockSave_(p); break;
 *      case 'shop_stock_delete': out = shopStockDelete_(p); break;
 * ============================================================
 */

/* ======================= SHOP: ORDER BARANG & STOK GUDANG ======================= */

const SHOP_STOCK_SHEET = 'GMI_ShopStock', SHOP_ORDER_SHEET = 'GMI_ShopOrders', SHOP_LOG_SHEET = 'GMI_ShopLog';
const SHOP_STOCK_HEADERS = ['id', 'name', 'spec', 'unit', 'qty', 'updatedAt', 'updatedBy'];
const SHOP_ORDER_HEADERS = ['id', 'createdAt', 'requesterEmail', 'requesterName', 'project', 'status', 'items', 'updatedAt', 'updatedBy'];
const SHOP_LOG_HEADERS = ['at', 'by', 'itemId', 'name', 'spec', 'delta', 'qtyAfter'];
const SHOP_STATUSES = ['Menunggu', 'Diproses', 'Selesai', 'Ditolak'];
const SHOP_MAX_ITEMS = 30, SHOP_MAX_QTY = 1000000;

function shopRows_(name, headers) {
  const sh = plainSheet_(name, headers), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, headers.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    headers.forEach(function (k, c) { o[k] = String(r[c] === undefined || r[c] === null ? '' : r[c]); });
    return o;
  });
}
function shopWrite_(name, headers, obj, row) {
  const sh = plainSheet_(name, headers);
  const vals = headers.map(function (k) { return obj[k] === undefined ? '' : obj[k]; });
  if (row) sh.getRange(row, 1, 1, headers.length).setValues([vals]); else sh.appendRow(vals);
}
function shopStamp_() { const n = attNow_(); return n.date + ' ' + n.time; }
function shopNum_(v) { const x = Number(v); return isFinite(x) ? Math.round(x * 100) / 100 : NaN; }

function shopGet_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const isAdmin = bool_(u.isAdmin), me = lower_(u.email);
  const stock = shopRows_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS).map(function (r) {
    return { id: r.id, name: r.name, spec: r.spec, unit: r.unit, qty: Number(r.qty) || 0, updatedAt: r.updatedAt };
  }).sort(function (a, b) { return a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1; });
  const orders = shopRows_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS)
    .filter(function (r) { return isAdmin || lower_(r.requesterEmail) === me; })
    .sort(function (a, b) { return a.id < b.id ? 1 : -1; }).slice(0, 300)
    .map(function (r) {
      let items = []; try { items = JSON.parse(r.items); } catch (e) {}
      return { id: r.id, createdAt: r.createdAt, requesterName: r.requesterName, project: r.project, status: r.status, items: items };
    });
  return { ok: true, isAdmin: isAdmin, user: { name: u.name, email: lower_(u.email) }, stock: stock, orders: orders };
}

function shopOrderCreate_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const project = String(p.project || '').trim().toUpperCase();
  if (!/^[A-Z0-9][A-Z0-9\-_\/.]{2,29}$/.test(project)) return { ok: false, message: 'Kode project tidak valid (contoh: GMI26-E12).' };
  const src = Array.isArray(p.items) ? p.items : [];
  if (!src.length) return { ok: false, message: 'Tambahkan minimal satu item.' };
  if (src.length > SHOP_MAX_ITEMS) return { ok: false, message: 'Maksimal ' + SHOP_MAX_ITEMS + ' item per order.' };
  const items = [];
  for (let i = 0; i < src.length; i++) {
    const name = String((src[i] || {}).name || '').trim().slice(0, 100), spec = String((src[i] || {}).spec || '').trim().slice(0, 200);
    const qty = shopNum_((src[i] || {}).qty);
    if (!name) return { ok: false, message: 'Nama item pada baris ' + (i + 1) + ' wajib diisi.' };
    if (!(qty > 0) || qty > SHOP_MAX_QTY) return { ok: false, message: 'Quantity pada baris ' + (i + 1) + ' tidak valid.' };
    items.push({ name: name, spec: spec, qty: qty });
  }
  const json = JSON.stringify(items);
  if (json.length > 45000) return { ok: false, message: 'Isi order terlalu besar.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const n = attNow_(), prefix = 'SO' + n.date.slice(2).replace(/-/g, '');
    const seq = shopRows_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS).filter(function (r) { return r.id.indexOf(prefix + '-') === 0; }).length + 1;
    const id = prefix + '-' + ('00' + seq).slice(-3), stamp = n.date + ' ' + n.time;
    shopWrite_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS, { id: id, createdAt: stamp, requesterEmail: lower_(u.email), requesterName: u.name,
      project: project, status: 'Menunggu', items: json, updatedAt: stamp, updatedBy: u.name }, 0);
    return { ok: true, id: id, message: 'Order ' + id + ' berhasil dikirim.' };
  } finally { lock.releaseLock(); }
}

function shopOrderStatus_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  if (!bool_(u.isAdmin)) return { ok: false, message: 'Hanya Admin yang boleh mengubah status order.' };
  const status = String(p.status || '');
  if (SHOP_STATUSES.indexOf(status) < 0) return { ok: false, message: 'Status tidak valid.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const o = shopRows_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS).find(function (r) { return r.id === String(p.id || ''); });
    if (!o) return { ok: false, message: 'Order tidak ditemukan.' };
    o.status = status; o.updatedAt = shopStamp_(); o.updatedBy = u.name;
    shopWrite_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS, o, o._row);
    return { ok: true, message: 'Status ' + o.id + ' diubah menjadi ' + status + '.' };
  } finally { lock.releaseLock(); }
}

function shopStockSave_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  if (!bool_(u.isAdmin)) return { ok: false, message: 'Hanya Admin yang boleh mengubah stok gudang.' };
  const name = String(p.name || '').trim().slice(0, 100), spec = String(p.spec || '').trim().slice(0, 200), unit = String(p.unit || '').trim().slice(0, 20);
  const qty = shopNum_(p.qty);
  if (!name) return { ok: false, message: 'Nama barang wajib diisi.' };
  if (!(qty >= 0) || qty > SHOP_MAX_QTY) return { ok: false, message: 'Jumlah stok tidak valid.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rows = shopRows_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS), id = String(p.id || '');
    const cur = id ? rows.find(function (r) { return r.id === id; }) : null;
    if (id && !cur) return { ok: false, message: 'Barang tidak ditemukan.' };
    const dup = rows.some(function (r) { return r.id !== id && lower_(r.name) === lower_(name) && lower_(r.spec) === lower_(spec); });
    if (dup) return { ok: false, message: 'Barang dengan nama & spesifikasi yang sama sudah ada.' };
    const before = cur ? Number(cur.qty) || 0 : 0, stamp = shopStamp_();
    const row = { id: cur ? cur.id : Utilities.getUuid().slice(0, 8), name: name, spec: spec, unit: unit, qty: qty, updatedAt: stamp, updatedBy: u.name };
    shopWrite_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS, row, cur ? cur._row : 0);
    if (!cur || qty !== before) shopWrite_(SHOP_LOG_SHEET, SHOP_LOG_HEADERS, { at: stamp, by: u.name, itemId: row.id, name: name, spec: spec, delta: qty - before, qtyAfter: qty }, 0);
    return { ok: true, message: cur ? 'Stok "' + name + '" diperbarui.' : 'Barang "' + name + '" ditambahkan.' };
  } finally { lock.releaseLock(); }
}

function shopStockDelete_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  if (!bool_(u.isAdmin)) return { ok: false, message: 'Hanya Admin yang boleh menghapus barang.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cur = shopRows_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS).find(function (r) { return r.id === String(p.id || ''); });
    if (!cur) return { ok: false, message: 'Barang tidak ditemukan.' };
    shopWrite_(SHOP_LOG_SHEET, SHOP_LOG_HEADERS, { at: shopStamp_(), by: u.name, itemId: cur.id, name: cur.name, spec: cur.spec, delta: -(Number(cur.qty) || 0), qtyAfter: 0 }, 0);
    plainSheet_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS).deleteRow(cur._row);
    return { ok: true, message: 'Barang "' + cur.name + '" dihapus.' };
  } finally { lock.releaseLock(); }
}