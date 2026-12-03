/**
 * Shop.gs — backend GMI Shop (katalog barang, keranjang->order, stok gudang)
 * Ganti SELURUH isi file Shop.gs lama dengan ini. Baris case di Code.gs tidak berubah
 * (shop_get, shop_order_create, shop_order_status, shop_stock_save, shop_stock_delete).
 * Lalu Deploy -> Kelola deployment -> Versi baru.
 * Order disimpan di sheet baru 'GMI_ShopOrdersV2' (kolom tambahan: NIK, divisi, customer, keterangan, tipe).
 * Catatan: stok sekarang disimpan di sheet baru 'GMI_ShopItems' (ada kolom merk, deskripsi, foto).
 * Data lama di 'GMI_ShopStock' tidak dipindah otomatis; input ulang lewat menu Input Barang.
 */
const SHOP_STOCK_SHEET = 'GMI_ShopItems', SHOP_ORDER_SHEET = 'GMI_ShopOrdersV2', SHOP_LOG_SHEET = 'GMI_ShopLog';
const SHOP_STOCK_HEADERS = ['id', 'name', 'brand', 'spec', 'unit', 'qty', 'desc', 'image', 'updatedAt', 'updatedBy', 'category'];
const SHOP_ORDER_HEADERS = ['id', 'createdAt', 'requesterEmail', 'requesterName', 'nik', 'divisi', 'project', 'customer', 'note', 'type', 'status', 'items', 'updatedAt', 'updatedBy'];
const SHOP_LOG_HEADERS = ['at', 'by', 'itemId', 'name', 'spec', 'delta', 'qtyAfter'];
const SHOP_CATS = ['Elektrik', 'Mekanik', 'Umum', 'Lainnya'];
const SHOP_STATUSES = ['Menunggu', 'Diproses', 'Selesai', 'Ditolak'];
const SHOP_MAX_ITEMS = 30, SHOP_MAX_QTY = 1000000, SHOP_MAX_IMG = 45000;

// Sheet lama otomatis diberi kolom tambahan (mis. 'category') tanpa menghapus data.
function shopSheet_(name, headers) {
  const sh = plainSheet_(name, headers), n = headers.length;
  if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
  if (!sh.getRange(1, n).getValue()) sh.getRange(1, n).setValue(headers[n - 1]);
  return sh;
}
function shopRows_(name, headers) {
  const sh = shopSheet_(name, headers), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, headers.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    headers.forEach(function (k, c) { o[k] = String(r[c] === undefined || r[c] === null ? '' : r[c]); });
    return o;
  });
}
function shopWrite_(name, headers, obj, row) {
  const sh = shopSheet_(name, headers);
  const vals = headers.map(function (k) { return obj[k] === undefined ? '' : obj[k]; });
  if (row) sh.getRange(row, 1, 1, headers.length).setValues([vals]); else sh.appendRow(vals);
}
function shopStamp_() { const n = attNow_(); return n.date + ' ' + n.time; }
function shopNum_(v) { const x = Number(v); return isFinite(x) ? Math.round(x * 100) / 100 : NaN; }
function shopStr_(v, n) { return String(v === undefined || v === null ? '' : v).trim().slice(0, n); }

function shopGet_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const isAdmin = bool_(u.isAdmin), me = lower_(u.email);
  const stock = shopRows_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS).map(function (r) {
    return { id: r.id, name: r.name, brand: r.brand, spec: r.spec, unit: r.unit, qty: Number(r.qty) || 0, desc: r.desc, image: r.image, category: r.category || 'Lainnya', updatedAt: r.updatedAt };
  }).sort(function (a, b) { return a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1; });
  const orders = shopRows_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS)
    .filter(function (r) { return isAdmin || lower_(r.requesterEmail) === me; })
    .sort(function (a, b) { return a.id < b.id ? 1 : -1; }).slice(0, 300)
    .map(function (r) {
      let items = []; try { items = JSON.parse(r.items); } catch (e) {}
      return { id: r.id, createdAt: r.createdAt, requesterName: r.requesterName, divisi: r.divisi, project: r.project, customer: r.customer, note: r.note, type: r.type || 'Ambil', status: r.status, items: items };
    });
  return { ok: true, isAdmin: isAdmin, user: { name: u.name, email: lower_(u.email), nik: String(u.nik || u.employeeId || u.nomorInduk || ''), divisi: String(u.divisi || u.division || u.jabatan || '') }, stock: stock, orders: orders };
}

// Kurangi (sign=-1) atau kembalikan (sign=+1) stok sesuai item order. Mengembalikan pesan error bila stok kurang.
function shopAdjust_(items, sign, u) {
  const tot = {};
  items.forEach(function (i) { if (i.itemId) tot[i.itemId] = (tot[i.itemId] || 0) + Number(i.qty); });
  const rows = shopRows_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS), plan = [];
  for (const id in tot) {
    const cur = rows.find(function (r) { return r.id === id; });
    if (!cur) { if (sign < 0) return 'Barang pada order tidak ada lagi di gudang.'; continue; }
    const after = (Number(cur.qty) || 0) + sign * tot[id];
    if (after < 0) return 'Stok "' + cur.name + '" tidak cukup (tersisa ' + cur.qty + ').';
    plan.push({ cur: cur, after: after, delta: sign * tot[id] });
  }
  const stamp = shopStamp_();
  plan.forEach(function (x) {
    x.cur.qty = x.after; x.cur.updatedAt = stamp; x.cur.updatedBy = u.name;
    shopWrite_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS, x.cur, x.cur._row);
    shopWrite_(SHOP_LOG_SHEET, SHOP_LOG_HEADERS, { at: stamp, by: u.name, itemId: x.cur.id, name: x.cur.name, spec: x.cur.spec, delta: x.delta, qtyAfter: x.after }, 0);
  });
  return '';
}

function shopOrderCreate_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  const type = p.type === 'Pesan' ? 'Pesan' : 'Ambil';
  const project = shopStr_(p.project, 30).toUpperCase(), customer = shopStr_(p.customer, 100);
  if (!/^[A-Z0-9][A-Z0-9\-_\/.]{2,29}$/.test(project)) return { ok: false, message: 'Kode project tidak valid (contoh: GMI26-E12).' };
  if (!customer) return { ok: false, message: 'Nama customer wajib diisi.' };
  const src = Array.isArray(p.items) ? p.items : [];
  if (!src.length) return { ok: false, message: 'Tambahkan minimal satu item.' };
  if (src.length > SHOP_MAX_ITEMS) return { ok: false, message: 'Maksimal ' + SHOP_MAX_ITEMS + ' item per order.' };
  const items = [];
  for (let i = 0; i < src.length; i++) {
    const s = src[i] || {}, name = shopStr_(s.name, 100), qty = shopNum_(s.qty);
    if (!name) return { ok: false, message: 'Nama item pada baris ' + (i + 1) + ' wajib diisi.' };
    if (!(qty > 0) || qty > SHOP_MAX_QTY) return { ok: false, message: 'Quantity pada baris ' + (i + 1) + ' tidak valid.' };
    if (type === 'Ambil' && !s.itemId) return { ok: false, message: 'Barang pada baris ' + (i + 1) + ' tidak valid.' };
    items.push({ itemId: type === 'Ambil' ? shopStr_(s.itemId, 20) : '', name: name, brand: shopStr_(s.brand, 60), spec: shopStr_(s.spec, 200), unit: shopStr_(s.unit, 20), qty: qty, note: shopStr_(s.note, 100) });
  }
  const json = JSON.stringify(items);
  if (json.length > 45000) return { ok: false, message: 'Isi order terlalu besar.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (type === 'Ambil') { const err = shopAdjust_(items, -1, u); if (err) return { ok: false, message: err }; }
    const n = attNow_(), prefix = (type === 'Pesan' ? 'PO' : 'SO') + n.date.slice(2).replace(/-/g, '');
    const seq = shopRows_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS).filter(function (r) { return r.id.indexOf(prefix + '-') === 0; }).length + 1;
    const id = prefix + '-' + ('00' + seq).slice(-3), stamp = n.date + ' ' + n.time;
    shopWrite_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS, { id: id, createdAt: stamp, requesterEmail: lower_(u.email), requesterName: u.name,
      nik: shopStr_(p.nik, 30), divisi: shopStr_(p.divisi, 60), project: project, customer: customer, note: shopStr_(p.note, 200), type: type,
      status: 'Menunggu', items: json, updatedAt: stamp, updatedBy: u.name }, 0);
    return { ok: true, id: id, message: (type === 'Pesan' ? 'Pesanan ' : 'Pengambilan ') + id + ' berhasil dikirim.' };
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
    // Pengambilan yang ditolak mengembalikan stok; dibuka lagi dari Ditolak memotong stok lagi.
    if ((o.type || 'Ambil') === 'Ambil' && (o.status === 'Ditolak') !== (status === 'Ditolak')) {
      let items = []; try { items = JSON.parse(o.items); } catch (e) {}
      const err = shopAdjust_(items, status === 'Ditolak' ? 1 : -1, u);
      if (err) return { ok: false, message: err };
    }
    o.status = status; o.updatedAt = shopStamp_(); o.updatedBy = u.name;
    shopWrite_(SHOP_ORDER_SHEET, SHOP_ORDER_HEADERS, o, o._row);
    return { ok: true, message: 'Status ' + o.id + ' diubah menjadi ' + status + '.' };
  } finally { lock.releaseLock(); }
}

function shopStockSave_(p) {
  const u = sessionUser_(p.sessionToken);
  if (!u) return { ok: false, message: 'Sesi tidak valid atau sudah berakhir' };
  if (!bool_(u.isAdmin)) return { ok: false, message: 'Hanya Admin yang boleh mengubah stok gudang.' };
  const name = shopStr_(p.name, 100), brand = shopStr_(p.brand, 60), spec = shopStr_(p.spec, 200), unit = shopStr_(p.unit, 20), desc = shopStr_(p.desc, 1000);
  const category = SHOP_CATS.indexOf(String(p.category)) >= 0 ? String(p.category) : 'Lainnya';
  const qty = shopNum_(p.qty);
  let image = String(p.image || '');
  if (image && (image.indexOf('data:image/') !== 0 || image.length > SHOP_MAX_IMG)) return { ok: false, message: 'Foto tidak valid atau terlalu besar.' };
  if (!name) return { ok: false, message: 'Nama barang wajib diisi.' };
  if (!(qty >= 0) || qty > SHOP_MAX_QTY) return { ok: false, message: 'Jumlah stok tidak valid.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rows = shopRows_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS), id = String(p.id || '');
    const cur = id ? rows.find(function (r) { return r.id === id; }) : null;
    if (id && !cur) return { ok: false, message: 'Barang tidak ditemukan.' };
    const dup = rows.some(function (r) { return r.id !== id && lower_(r.name) === lower_(name) && lower_(r.brand) === lower_(brand) && lower_(r.spec) === lower_(spec); });
    if (dup) return { ok: false, message: 'Barang dengan nama, merk & spesifikasi yang sama sudah ada.' };
    if (!image && cur) image = cur.image; // foto tidak diganti
    const before = cur ? Number(cur.qty) || 0 : 0, stamp = shopStamp_();
    const row = { id: cur ? cur.id : Utilities.getUuid().slice(0, 8), name: name, brand: brand, spec: spec, unit: unit, qty: qty, desc: desc, image: image, category: category, updatedAt: stamp, updatedBy: u.name };
    shopWrite_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS, row, cur ? cur._row : 0);
    if (!cur || qty !== before) shopWrite_(SHOP_LOG_SHEET, SHOP_LOG_HEADERS, { at: stamp, by: u.name, itemId: row.id, name: name, spec: spec, delta: qty - before, qtyAfter: qty }, 0);
    return { ok: true, message: cur ? 'Barang "' + name + '" diperbarui.' : 'Barang "' + name + '" ditambahkan.' };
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
    shopSheet_(SHOP_STOCK_SHEET, SHOP_STOCK_HEADERS).deleteRow(cur._row);
    return { ok: true, message: 'Barang "' + cur.name + '" dihapus.' };
  } finally { lock.releaseLock(); }
}
