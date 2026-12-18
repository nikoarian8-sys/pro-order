/**
 * PRO ORDER — web app API (replaces the AppSheet app; same PRO Order Entry sheet).
 * Front end: GitHub Pages (index.html + sw.js). This script: Deploy > Web app,
 * Execute as: Me, Who has access: Anyone.
 *
 * One-time: run setup() (creates App_Access / App_Push tabs, hourly-ish reminder trigger),
 * then issueLinks() to create each person's activation link (column Link in App_Access).
 */

const OE_ID = '1cpX9PMZ6-suv7wuuKDsB49zb0UDbbp8S7_dcWQAnY8c';     // PRO Order Entry
const PAGES_URL = 'https://nikoarian8-sys.github.io/pro-order/';     // front end
const OWNER_EMAIL = 'nikoarian8@gmail.com';
const TZ = 'Asia/Jakarta';
const PHOTO_FOLDER_NAME = 'PRO Order - New Customer Photos';

/* ------------------------------------------------------------------ */
/* Plumbing                                                            */
/* ------------------------------------------------------------------ */

function doPost(e) {
  let res;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const fn = API[req.action];
    if (!fn) throw new Error('Unknown action: ' + req.action);
    res = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    res = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('PRO Order API is running.');
}

function ss_() { return SpreadsheetApp.openById(OE_ID); }
function sh_(name) { return ss_().getSheetByName(name); }
function now_() { return new Date(); }
function ymd_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }

/* The sheet's own time zone may differ from Jakarta (AppSheet writes Jakarta wall-clock times).
   Dates are written/read as Jakarta wall-clock so both apps and the sync script agree. */
const WALL_ = "yyyy-MM-dd'T'HH:mm:ss";
/* Looked up once per request. (It used to hit the cache and Utilities for every date cell, which made
   reading orders take ~30 s and grew with every new order.) */
let STZ_ = null;
function sheetTz_() {
  if (STZ_) return STZ_;
  const c = CacheService.getScriptCache(); let z = c.get('stz');
  if (!z) { z = ss_().getSpreadsheetTimeZone() || 'GMT'; c.put('stz', z, 21600); }   // this sheet has no zone set → behaves as GMT
  return (STZ_ = z);
}
const JKT_MS_ = 7 * 3600e3;   // Jakarta is UTC+7 all year (no daylight saving)
function isUtc_(z) { return /^(GMT|UTC|Etc\/GMT|Etc\/UTC)$/.test(z); }
function toSheet_(d) { const z = sheetTz_(); if (z === TZ) return d; if (isUtc_(z)) return new Date(d.getTime() + JKT_MS_); return Utilities.parseDate(Utilities.formatDate(d, TZ, WALL_), z, WALL_); }
function fromSheet_(d) { const z = sheetTz_(); if (z === TZ) return d; if (isUtc_(z)) return new Date(d.getTime() - JKT_MS_); return Utilities.parseDate(Utilities.formatDate(d, z, WALL_), TZ, WALL_); }
function hex_(n) { let s = ''; while (s.length < n) s += Utilities.getUuid().replace(/-/g, ''); return s.slice(0, n); }
function num_(v) { if (v === '' || v === null || v === undefined) return null; const n = Number(v); return isNaN(n) ? null : n; }
function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function low_(v) { return str_(v).toLowerCase(); }

/** Read a sheet as objects (header row 1). Skips fully blank rows; keeps _row (1-based sheet row). */
function table_(name) {
  const sh = sh_(name);
  const v = sh.getDataRange().getValues();
  const head = v[0].map(String);
  const rows = [];
  for (let i = 1; i < v.length; i++) {
    if (v[i].every(c => c === '' || c === null)) continue;
    const o = { _row: i + 1 };
    head.forEach((h, j) => { if (h) o[h] = v[i][j] instanceof Date ? fromSheet_(v[i][j]) : v[i][j]; });
    rows.push(o);
  }
  return { sh: sh, head: head, rows: rows };
}

function appendObj_(t, obj) {
  const row = t.head.map(h => (h in obj ? (obj[h] instanceof Date ? toSheet_(obj[h]) : obj[h]) : ''));
  t.sh.appendRow(row);
}

/* Write several cells of one row in a single call (one call per cell was slow). The cells in between
   are rewritten with the values just read, which is safe because writes happen inside the script lock. */
function setCells_(t, rowNum, obj) {
  const cols = Object.keys(obj).map(k => t.head.indexOf(k)).filter(c => c >= 0);
  if (!cols.length) return;
  const row = t.rows.find(r => r._row === rowNum);
  const lo = Math.min.apply(null, cols), hi = Math.max.apply(null, cols);
  if (!row || lo === hi) {
    cols.forEach(c => { const v = obj[t.head[c]]; t.sh.getRange(rowNum, c + 1).setValue(v instanceof Date ? toSheet_(v) : v); });
  } else {
    const vals = [];
    for (let c = lo; c <= hi; c++) {
      const h = t.head[c];
      const v = h in obj ? obj[h] : row[h];
      vals.push(v instanceof Date ? toSheet_(v) : (v === undefined || v === null ? '' : v));
    }
    t.sh.getRange(rowNum, lo + 1, 1, hi - lo + 1).setValues([vals]);
  }
  if (row) Object.assign(row, obj);
}

/* Append many rows in one call. */
function appendRows_(t, objs) {
  if (!objs.length) return;
  const rows = objs.map(obj => t.head.map(h => (h in obj ? (obj[h] instanceof Date ? toSheet_(obj[h]) : obj[h]) : '')));
  t.sh.getRange(t.sh.getLastRow() + 1, 1, rows.length, t.head.length).setValues(rows);
}

/* Notifications raised inside a lock are queued and sent after the lock is released,
   so slow push delivery never blocks other users' saves. */
let NOTIFY_Q_ = null;
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Server sedang sibuk, coba lagi sebentar.');
  const outer = NOTIFY_Q_ === null;
  if (outer) NOTIFY_Q_ = [];
  let res;
  try { res = fn(); } finally { lock.releaseLock(); }
  if (outer) {
    const q = NOTIFY_Q_; NOTIFY_Q_ = null;
    q.forEach(a => { try { sendStatus_.apply(null, a); } catch (e) { console.log('notify failed: ' + e); } });
  }
  return res;
}

/* ------------------------------------------------------------------ */
/* Users, access, auth                                                 */
/* ------------------------------------------------------------------ */

function users_() {
  const t = table_('Users');
  const list = t.rows.filter(r => r.Email).map(r => ({
    email: low_(r.Email), name: str_(r.Name), role: str_(r.Role),
    warehouse: str_(r.Warehouse) || 'Nambo', active: low_(r.Active) !== 'no',
  }));
  if (!list.some(u => u.email === OWNER_EMAIL)) {
    list.push({ email: OWNER_EMAIL, name: 'Niko', role: 'Owner', warehouse: 'Nambo', active: true });
  }
  return list;
}

const ACCESS_HEAD = ['Email', 'Name', 'Role', 'Token', 'Device', 'Activated At', 'Last Seen', 'Link'];
const PUSH_HEAD = ['Email', 'Endpoint', 'Subscription', 'Device Label', 'Updated At'];

function accessSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('App_Access');
  if (!sh) {
    sh = ss.insertSheet('App_Access');
    sh.getRange(1, 1, 1, ACCESS_HEAD.length).setValues([ACCESS_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function pushSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('App_Push');
  if (!sh) {
    sh = ss.insertSheet('App_Push');
    sh.getRange(1, 1, 1, PUSH_HEAD.length).setValues([PUSH_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Create a link for every active user who doesn't have one yet (run from the editor). */
function issueLinks() {
  accessSheet_();
  const t = table_('App_Access');
  const have = {};
  t.rows.forEach(r => { have[low_(r.Email)] = r; });
  users_().filter(u => u.active).forEach(u => {
    if (have[u.email]) {
      setCells_(t, have[u.email]._row, { Name: u.name, Role: u.role });
      return;
    }
    const tok = hex_(24);
    appendObj_(t, { Email: u.email, Name: u.name, Role: u.role, Token: tok, Link: PAGES_URL + '?a=' + tok });
  });
}

/** Clear a person's device so their link can be activated on a new phone. */
function resetDevice(email) {
  const t = table_('App_Access');
  const r = t.rows.find(x => low_(x.Email) === low_(email));
  if (r) setCells_(t, r._row, { Device: '', 'Activated At': '' });
}

function activate(token, device) {
  return withLock_(() => {
    const t = table_('App_Access');
    const r = t.rows.find(x => str_(x.Token) === str_(token));
    if (!r) throw new Error('Link aktivasi tidak dikenal. Minta link baru ke admin.');
    // Within 2 hours of the first activation the link may move to another device (e.g. iPhone: Safari → home-screen app).
    const firstAt = r['Activated At'] instanceof Date ? r['Activated At'].getTime() : 0;
    const grace = firstAt && (Date.now() - firstAt) < 2 * 3600e3;
    if (str_(r.Device) && str_(r.Device) !== str_(device) && !grace) {
      throw new Error('Link ini sudah dipakai di HP lain. Minta admin untuk reset.');
    }
    setCells_(t, r._row, { Device: device, 'Activated At': firstAt ? r['Activated At'] : now_() });
    const me = meFor_(low_(r.Email));
    return { token: str_(r.Token), device: device, me: me };
  });
}

function meFor_(email) {
  const u = users_().find(x => x.email === email);
  if (!u || !u.active) throw new Error('Akses Anda sudah tidak aktif.');
  return u;
}

/** Every call passes auth = {token, device}. Returns the user. */
function auth_(auth) {
  if (!auth || !auth.token) throw new Error('Belum login.');
  const cache = CacheService.getScriptCache();
  const key = 'a:' + auth.token + ':' + auth.device;
  const hit = cache.get(key);
  if (hit) return meFor_(hit);
  const t = table_('App_Access');
  const r = t.rows.find(x => str_(x.Token) === str_(auth.token));
  if (!r || str_(r.Device) !== str_(auth.device)) throw new Error('Sesi tidak valid. Buka lagi link aktivasi Anda.');
  setCells_(t, r._row, { 'Last Seen': now_() });
  cache.put(key, low_(r.Email), 600);
  return meFor_(low_(r.Email));
}

function isAdmin_(u) { return u.role === 'Sales Admin' || u.role === 'Manager' || u.role === 'Owner'; }
function isManager_(u) { return u.role === 'Manager' || u.role === 'Owner'; }
function isWarehouse_(u) { return u.role === 'Warehouse' || isAdmin_(u); }

/* ------------------------------------------------------------------ */
/* Reference lists                                                     */
/* ------------------------------------------------------------------ */

function refs_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('refs');
  if (hit) return JSON.parse(hit);
  const cust = table_('Ref_Customers').rows.filter(r => r['Customer ID']).map(r => [
    str_(r['Customer ID']), str_(r['Customer Name']), str_(r.Category), str_(r['Assigned Sales Rep']), num_(r['ToP Days'])]);
  const outs = table_('Ref_Outlets').rows.filter(r => r['Outlet Key']).map(r => [
    str_(r['Outlet Key']), str_(r['Customer ID']), str_(r['Outlet Name']), str_(r['Delivery Address']), str_(r.GMaps)]);
  const prods = table_('Ref_Products').rows.filter(r => r.SKU && low_(r['Show In App']) === 'yes').map(r => [
    str_(r.SKU), str_(r['Product Name']), str_(r.Category), num_(r['Pack Kg'])]);
  const out = { customers: cust, outlets: outs, products: prods };
  try { cache.put('refs', JSON.stringify(out), 900); } catch (e) {}
  return out;
}

function allProducts_() {
  const m = {};
  table_('Ref_Products').rows.forEach(r => { if (r.SKU) m[str_(r.SKU)] = { name: str_(r['Product Name']), pack: num_(r['Pack Kg']) }; });
  return m;
}

function lastPrices(auth, customerName) {
  auth_(auth);
  const key = low_(customerName);
  const out = {};
  table_('Ref_LastPrice').rows.forEach(r => {
    if (low_(r['Customer Name']) === key && r.SKU) out[str_(r.SKU)] = num_(r['Last Price']);
  });
  return out;
}

/* ------------------------------------------------------------------ */
/* Orders                                                              */
/* ------------------------------------------------------------------ */

function orderOut_(o, lines) {
  const d = v => (v instanceof Date ? v.toISOString() : (v || ''));
  return {
    id: str_(o['Order ID']), date: d(o['Order Date']), repEmail: low_(o['Sales Rep Email']), rep: str_(o['Sales Rep']),
    custType: str_(o['Customer Type']), custId: str_(o['Customer ID']), cust: str_(o['Customer Name']),
    newReq: str_(o['New Customer Request ID']), outlet: str_(o['Outlet Key']), newOutlet: str_(o['New Outlet Name']),
    address: str_(o['Delivery Address']), delivery: o['Delivery Date'] instanceof Date ? ymd_(o['Delivery Date']) : str_(o['Delivery Date']).slice(0, 10),
    type: str_(o['Order Type']), pay: str_(o['Payment Method']), top: num_(o['ToP Days']), wh: str_(o.Warehouse),
    notes: str_(o.Notes), status: str_(o.Status), total: num_(o['Total Value']) || 0, reason: str_(o['Status Reason']),
    confirmedBy: low_(o['Confirmed By']), confirmedAt: d(o['Confirmed At']),
    approvedBy: low_(o['Approved By']), approvedAt: d(o['Approved At']),
    entered: str_(o['Exported To Input Sales']) === 'Yes',
    lines: (lines || []).map(l => ({
      id: str_(l['Line ID']), sku: str_(l.SKU), name: str_(l['Product Name']), unit: str_(l['Input Unit']),
      qty: num_(l['Qty Input']), pack: num_(l['Pack Kg']), kgEst: num_(l['Qty Kg Est']), kgAct: num_(l['Qty Kg Actual']),
      billUnit: str_(l['Billing Unit']), billQty: num_(l['Billing Qty']), price: num_(l.Price), last: num_(l['Last Price']),
      note: str_(l['Price Note']), total: num_(l['Line Total']) || 0,
    })),
  };
}

function canSee_(u, o) {
  if (isAdmin_(u)) {
    if (u.role === 'Sales Admin' && u.warehouse === 'Bandung' && str_(o.Warehouse) !== 'Bandung') return false;
    return true;
  }
  if (u.role === 'Warehouse') return ['Approved', 'Delivered'].indexOf(str_(o.Status)) >= 0;
  return low_(o['Sales Rep Email']) === u.email;
}

/** Orders the user may see: all open ones + closed ones from the last `days` days. */
function listOrders(auth, days) {
  const u = auth_(auth);
  const since = new Date(Date.now() - (days || 60) * 864e5);
  const ot = table_('Orders'), lt = table_('Order_Lines');
  const byOrder = {};
  lt.rows.forEach(l => { const k = str_(l['Order ID']); (byOrder[k] = byOrder[k] || []).push(l); });
  const open = ['Submitted', 'Confirmed', 'Approved'];
  const out = ot.rows.filter(o => o['Order ID'] && o.Status && canSee_(u, o) &&
      (open.indexOf(str_(o.Status)) >= 0 || !(o['Order Date'] instanceof Date) || o['Order Date'] >= since ||
       (str_(o.Status) === 'Delivered' && str_(o['Exported To Input Sales']) !== 'Yes')))
    .map(o => orderOut_(o, byOrder[str_(o['Order ID'])]));
  return { me: u, orders: out, newCustomers: isAdmin_(u) ? newCustomersOut_() : newCustomersOut_().filter(c => c.by === u.email), users: users_().map(x => ({ email: x.email, name: x.name, role: x.role })), serverTime: now_().toISOString() };
}

function boot(auth) {
  const u = auth_(auth);
  return { me: u, refs: refs_() };
}

function lineCalc_(l, prod, orderType) {
  const unit = l.unit === 'Pack' ? 'Pack' : 'Kg';
  const qty = num_(l.qty) || 0;
  const pack = prod ? prod.pack : null;
  const kgAct = num_(l.kgAct);
  const qtyPack = unit === 'Pack' ? qty : (pack > 0 ? qty / pack : '');
  const kgEst = unit === 'Kg' ? qty : (pack > 0 ? qty * pack : '');
  // Tally (kg) changes the bill only for Kg lines and for variable-weight items with no fixed pack size.
  // Fixed-size packs (e.g. 500GR) stay billed per pack at the per-pack price.
  const byKg = kgAct !== null && (unit === 'Kg' || !(pack > 0));
  const billUnit = byKg ? 'Kg' : unit;
  const billQty = byKg ? kgAct : qty;
  const price = num_(l.price) || 0;
  const total = orderType === 'Sample' ? 0 : Math.round(billQty * price * 100) / 100;
  return {
    'Input Unit': unit, 'Qty Input': qty, 'Pack Kg': pack === null ? '' : pack, 'Qty Pack': qtyPack, 'Qty Kg Est': kgEst,
    'Qty Kg Actual': kgAct === null ? '' : kgAct, 'Billing Unit': billUnit, 'Billing Qty': billQty, Price: price, 'Line Total': total,
  };
}

/**
 * Create (no p.id) or edit (p.id) an order.
 * p = {id?, custType:'Existing'|'New', custId, outlet, newOutlet, address, delivery:'yyyy-mm-dd', type, pay, top, wh, notes,
 *      location, newCustomer:{business,pic,phone,category,outletName,address,mapPin,payment,npwp,nib,photo(dataUrl)},
 *      lines:[{id?, sku, unit, qty, price, last, note}]}
 */
function saveOrder(auth, p) {
  const u = auth_(auth);
  return withLock_(() => {
    const ot = table_('Orders'), lt = table_('Order_Lines');
    const prods = allProducts_();
    const refs = refs_();
    let order = null;
    if (p.id) {
      order = ot.rows.find(o => str_(o['Order ID']) === p.id);
      if (!order) throw new Error('Order tidak ditemukan.');
      const st = str_(order.Status);
      const own = low_(order['Sales Rep Email']) === u.email;
      const ok = (st === 'Submitted' && (own || isAdmin_(u))) || (st === 'Confirmed' && isAdmin_(u)) || (st === 'Approved' && isManager_(u));
      if (!ok) throw new Error('Order dengan status ' + st + ' tidak bisa diubah oleh Anda.');
    }
    if (!p.lines || !p.lines.length) throw new Error('Tambahkan minimal 1 produk.');
    p.lines.forEach(l => {
      if (!l.sku || !prods[l.sku]) throw new Error('Produk belum dipilih / SKU tidak dikenal.');
      if (!(num_(l.qty) > 0)) throw new Error('Qty untuk ' + prods[l.sku].name + ' harus lebih dari 0.');
      if (p.type !== 'Sample' && !(num_(l.price) > 0)) throw new Error('Harga untuk ' + prods[l.sku].name + ' belum diisi.');
    });

    let custName = '', custId = '', newReq = order ? str_(order['New Customer Request ID']) : '';
    if (p.custType === 'New') {
      const nc = p.newCustomer || {};
      if (!str_(nc.business)) throw new Error('Nama usaha pelanggan baru wajib diisi.');
      custName = str_(nc.business);
      if (!newReq) newReq = createNewCustomer_(u, nc);
      else updateReturnedCustomer_(u, newReq, nc, p.address);
    } else {
      const c = refs.customers.find(x => x[0] === p.custId);
      if (!c) throw new Error('Pilih pelanggan dari daftar.');
      custId = c[0]; custName = c[1];
    }

    const id = order ? str_(order['Order ID']) : nextOrderId_(ot);
    const delivery = p.delivery ? new Date(p.delivery + 'T00:00:00+07:00') : '';
    let top = num_(p.top);
    if (p.pay === 'Credit' && top === null && custId) {
      const c = refs.customers.find(x => x[0] === custId); top = c ? c[4] : null;
    }
    if (p.pay !== 'Credit') top = '';

    // lines: delete removed, update existing, add new
    const existing = lt.rows.filter(l => str_(l['Order ID']) === id);
    const keep = {};
    let total = 0;
    const adds = [];
    p.lines.forEach(l => {
      const calc = lineCalc_(l, prods[l.sku], p.type);
      // keep tally when editing an existing line
      const old = l.id ? existing.find(x => str_(x['Line ID']) === l.id) : null;
      if (old && num_(old['Qty Kg Actual']) !== null && l.kgAct === undefined) {
        Object.assign(calc, lineCalc_(Object.assign({}, l, { kgAct: old['Qty Kg Actual'] }), prods[l.sku], p.type));
      }
      total += calc['Line Total'];
      const vals = Object.assign({ SKU: l.sku, 'Product Name': prods[l.sku].name, 'Last Price': num_(l.last) === null ? '' : num_(l.last),
        'Price Note': str_(l.note) }, calc);
      if (old) { setCells_(lt, old._row, vals); keep[l.id] = true; }
      else adds.push(Object.assign({ 'Line ID': hex_(8), 'Order ID': id }, vals));
    });
    appendRows_(lt, adds);
    existing.filter(l => !keep[str_(l['Line ID'])]).sort((a, b) => b._row - a._row).forEach(l => lt.sh.deleteRow(l._row));

    const vals = {
      'Customer Type': p.custType === 'New' ? 'New' : 'Existing', 'Customer ID': custId, 'Customer Name': custName,
      'New Customer Request ID': newReq, 'Outlet Key': p.custType === 'New' ? '' : str_(p.outlet), 'New Outlet Name': str_(p.newOutlet),
      'Delivery Address': str_(p.address), 'Delivery Date': delivery, 'Order Type': p.type || 'Regular',
      'Payment Method': p.pay || '', 'ToP Days': top === null ? '' : top, Warehouse: p.wh || u.warehouse, Notes: str_(p.notes),
      'Total Value': Math.round(total * 100) / 100, 'Last Edited At': now_(),
    };
    if (order) {
      setCells_(ot, order._row, vals);
    } else {
      appendObj_(ot, Object.assign({
        'Order ID': id, 'Order Date': now_(), 'Sales Rep Email': u.email, 'Sales Rep': u.name, Status: 'Submitted',
        Location: str_(p.location), 'Exported To Input Sales': 'No',
      }, vals));
      notifyStatus_(id, 'Submitted', { Warehouse: vals.Warehouse, 'Customer Name': custName, 'Sales Rep': u.name, 'Total Value': vals['Total Value'] });
    }
    return { id: id };
  });
}

function nextOrderId_(ot) {
  const ids = {};
  ot.rows.forEach(o => { ids[str_(o['Order ID'])] = 1; });
  const base = 'SO-' + Utilities.formatDate(now_(), TZ, 'yyMMdd') + '-';
  let id;
  do { id = base + hex_(4).toUpperCase(); } while (ids[id]);
  return id;
}

/** action: confirm | approve | cancel | deliver | entered | unenter | reopen */
function setStatus(auth, id, action, reason) {
  const u = auth_(auth);
  return withLock_(() => {
    const ot = table_('Orders');
    const o = ot.rows.find(x => str_(x['Order ID']) === id);
    if (!o) throw new Error('Order tidak ditemukan.');
    const st = str_(o.Status);
    const set = { 'Last Edited At': now_() };
    let notify = null;
    const req = str_(o['New Customer Request ID']);
    const reqSt = req ? str_((table_('New_Customers').rows.find(x => str_(x['Request ID']) === req) || {}).Status) || 'Pending' : '';
    if (action === 'confirm') {
      if (st !== 'Submitted' || !isAdmin_(u)) throw new Error('Tidak bisa konfirmasi order ini.');
      if (req && ['Confirmed', 'Approved'].indexOf(reqSt) < 0) throw new Error('Pelanggan baru belum dicek. Buka tab Pelanggan Baru dan konfirmasi pelanggannya dulu.');
      Object.assign(set, { Status: 'Confirmed', 'Confirmed By': u.email, 'Confirmed At': now_() }); notify = 'Confirmed';
    } else if (action === 'approve') {
      if (st !== 'Confirmed' || !isManager_(u)) throw new Error('Tidak bisa approve order ini.');
      if (req && reqSt !== 'Approved') throw new Error('Pelanggan baru belum di-approve. Approve pelanggannya dulu di tab Pelanggan Baru.');
      Object.assign(set, { Status: 'Approved', 'Approved By': u.email, 'Approved At': now_() }); notify = 'Approved';
    } else if (action === 'cancel') {
      const own = low_(o['Sales Rep Email']) === u.email;
      if (['Submitted', 'Confirmed', 'Approved'].indexOf(st) < 0 && !(st === 'Delivered' && isManager_(u))) throw new Error('Order ini tidak bisa dibatalkan.');
      if (!(isAdmin_(u) || (own && st === 'Submitted'))) throw new Error('Anda tidak bisa membatalkan order ini.');
      if (!str_(reason)) throw new Error('Isi alasan pembatalan.');
      Object.assign(set, { Status: 'Cancelled', 'Status Reason': str_(reason) }); notify = 'Cancelled';
    } else if (action === 'deliver') {
      if (st !== 'Approved' || !isWarehouse_(u)) throw new Error('Tidak bisa tandai terkirim.');
      const missing = table_('Order_Lines').rows.filter(l => str_(l['Order ID']) === id && num_(l['Qty Kg Actual']) === null);
      if (missing.length) throw new Error('Isi qty tally untuk semua produk dulu (' + missing.length + ' belum).');
      Object.assign(set, { Status: 'Delivered' }); notify = 'Delivered';
    } else if (action === 'entered') {
      if (!isAdmin_(u) || ['Approved', 'Delivered'].indexOf(st) < 0) throw new Error('Tidak bisa ditandai sudah input.');
      set['Exported To Input Sales'] = 'Yes';
    } else if (action === 'unenter') {
      if (!isAdmin_(u)) throw new Error('Tidak diizinkan.');
      set['Exported To Input Sales'] = 'No';
    } else if (action === 'reopen') {
      if (!isManager_(u) || st !== 'Cancelled') throw new Error('Tidak diizinkan.');
      Object.assign(set, { Status: 'Submitted', 'Status Reason': '' }); notify = 'Submitted';
      // Reopening an order whose new customer was rejected: send the customer back to the rep to complete, instead of leaving it stuck.
      if (req && reqSt === 'Rejected') {
        const nt = table_('New_Customers'); const nr = nt.rows.find(x => str_(x['Request ID']) === req);
        const why = 'Order dibuka lagi — lengkapi data (sebelumnya ditolak: ' + str_(nr['Admin Note']) + ')';
        setCells_(nt, nr._row, { Status: 'Returned', 'Admin Note': why, 'Reviewed By': u.email, 'Reviewed At': now_() });
        notifyEmails_([low_(nr['Requested By'])], 'Data pelanggan perlu dilengkapi', str_(nr['Business Name']) + ': ' + why, 'mine');
      }
    } else throw new Error('Aksi tidak dikenal.');
    setCells_(ot, o._row, set);
    if (notify) notifyStatus_(id, notify, Object.assign({}, o, set));
    return { id: id, status: set.Status || st };
  });
}

/** Warehouse tally: kg actual for one line (blank clears). Recomputes the order total. */
function saveTally(auth, lineId, kg) {
  const u = auth_(auth);
  if (!isWarehouse_(u)) throw new Error('Hanya gudang/admin yang bisa isi tally.');
  return withLock_(() => {
    const lt = table_('Order_Lines');
    const l = lt.rows.find(x => str_(x['Line ID']) === lineId);
    if (!l) throw new Error('Baris tidak ditemukan.');
    const ot = table_('Orders');
    const o = ot.rows.find(x => str_(x['Order ID']) === str_(l['Order ID']));
    if (!o || ['Approved', 'Delivered'].indexOf(str_(o.Status)) < 0) throw new Error('Tally hanya untuk order yang sudah di-approve.');
    const kgv = num_(kg);
    // Pack size is already stored on the line, so no product lookup is needed here.
    const calc = lineCalc_({ unit: str_(l['Input Unit']), qty: l['Qty Input'], price: l.Price, kgAct: kgv }, { pack: num_(l['Pack Kg']) }, str_(o['Order Type']));
    const upd = { 'Qty Kg Actual': calc['Qty Kg Actual'], 'Billing Unit': calc['Billing Unit'], 'Billing Qty': calc['Billing Qty'], 'Line Total': calc['Line Total'] };
    setCells_(lt, l._row, upd);
    Object.assign(l, upd);
    const total = lt.rows.filter(x => str_(x['Order ID']) === str_(o['Order ID'])).reduce((s, x) => s + (num_(x['Line Total']) || 0), 0);
    setCells_(ot, o._row, { 'Total Value': Math.round(total * 100) / 100, 'Last Edited At': now_() });
    return { total: total };
  });
}

/* ------------------------------------------------------------------ */
/* New customers                                                       */
/* ------------------------------------------------------------------ */

function newCustomersOut_() {
  const d = v => (v instanceof Date ? v.toISOString() : (v || ''));
  return table_('New_Customers').rows.filter(r => r['Request ID']).map(r => ({
    id: str_(r['Request ID']), at: d(r['Requested At']), by: low_(r['Requested By']), business: str_(r['Business Name']),
    pic: str_(r['PIC Name']), phone: str_(r['PIC Phone']), category: str_(r.Category), outletName: str_(r['Outlet Name']),
    address: str_(r['Delivery Address']), mapPin: str_(r['Map Pin']), payment: str_(r['Requested Payment']),
    npwp: str_(r.NPWP), nib: str_(r.NIB), photo: str_(r['Storefront Photo']), status: str_(r.Status) || 'Pending',
    assigned: str_(r['Assigned Customer ID']), note: str_(r['Admin Note']), reviewedBy: low_(r['Reviewed By']),
  }));
}

function createNewCustomer_(u, nc) {
  const t = table_('New_Customers');
  const id = 'NEW-' + hex_(6);
  let photo = '';
  if (nc.photo && /^data:image\//.test(nc.photo)) {
    try {
      const m = nc.photo.match(/^data:(image\/\w+);base64,(.*)$/);
      const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], id + '.jpg');
      const f = photoFolder_().createFile(blob);
      photo = f.getUrl();
    } catch (e) { photo = ''; }
  }
  appendObj_(t, {
    'Request ID': id, 'Requested At': now_(), 'Requested By': u.email, 'Business Name': str_(nc.business),
    'PIC Name': str_(nc.pic), 'PIC Phone': str_(nc.phone), Category: str_(nc.category), 'Outlet Name': str_(nc.outletName) || str_(nc.business),
    'Delivery Address': str_(nc.address), 'Map Pin': cleanPin_(nc.mapPin), 'Requested Payment': str_(nc.payment),
    NPWP: str_(nc.npwp), NIB: str_(nc.nib), 'Storefront Photo': photo, Status: 'Pending',
  });
  notifyRoles_(['Sales Admin'], null, 'Pelanggan baru perlu dicek', str_(nc.business) + ' — dari ' + u.name, 'customers');
  return id;
}

/** A request sent back to the rep: save the completed data and put it back in the admin's queue. */
function updateReturnedCustomer_(u, id, nc, address) {
  const t = table_('New_Customers');
  const r = t.rows.find(x => str_(x['Request ID']) === id);
  if (!r || str_(r.Status) !== 'Returned') return;
  const set = {
    'Business Name': str_(nc.business), 'PIC Name': str_(nc.pic), 'PIC Phone': str_(nc.phone), Category: str_(nc.category),
    'Outlet Name': str_(nc.outletName) || str_(nc.business), 'Delivery Address': str_(nc.address || address),
    'Requested Payment': str_(nc.payment) || str_(r['Requested Payment']), NPWP: str_(nc.npwp), NIB: str_(nc.nib), Status: 'Pending',
    'Admin Note': 'Dilengkapi sales (' + Utilities.formatDate(now_(), TZ, 'dd MMM HH:mm') + ') — sebelumnya: ' + str_(r['Admin Note']),
  };
  const pin = cleanPin_(nc.mapPin); if (pin) set['Map Pin'] = pin;
  if (nc.photo && /^data:image\//.test(nc.photo)) {
    try {
      const m = nc.photo.match(/^data:(image\/\w+);base64,(.*)$/);
      set['Storefront Photo'] = photoFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], id + '.jpg')).getUrl();
    } catch (e) {}
  }
  setCells_(t, r._row, set);
  notifyRoles_(['Sales Admin'], null, 'Pelanggan baru sudah dilengkapi', str_(nc.business) + ' — dari ' + u.name, 'customers');
}

/** "lat, lng" from coordinates or a Google / Apple Maps link (short links are followed); '' for 0,0 / junk. */
function cleanPin_(v) {
  v = str_(v);
  const num = '(-?\\d{1,3}\\.\\d+)';
  const pats = [
    new RegExp('!3d' + num + '!4d' + num),
    new RegExp('@' + num + ',' + num),
    new RegExp('[?&](?:q|query|ll|sll|daddr|destination|coordinate|center)=' + num + '(?:,|%2C)\\s*' + num),
    new RegExp('center=' + num + '(?:%2C|,)' + num),
    new RegExp('\\[null,null,' + num + ',' + num + '\\]'),
    new RegExp('^\\s*' + num + '\\s*,\\s*' + num + '\\s*$'),
  ];
  const pick = t => {
    for (const re of pats) {
      const m = String(t || '').match(re);
      if (!m) continue;
      const a = Number(m[1]), b = Number(m[2]);
      // only accept points inside Indonesia (Google pages carry default map centres elsewhere)
      if (!isFinite(a) || !isFinite(b) || a < -11.5 || a > 6.5 || b < 94 || b > 141.5) continue;
      return a.toFixed(6) + ', ' + b.toFixed(6);
    }
    return '';
  };
  let got = pick(v);
  if (got) return got;
  const url = (v.match(/https?:\/\/\S+/) || [])[0];
  if (!url) return '';
  let u = url, lastQ = '';
  for (let i = 0; i < 8; i++) {
    try {
      const r = UrlFetchApp.fetch(u, { followRedirects: false, muteHttpExceptions: true,
        headers: { 'User-Agent': 'Mozilla/5.0 (Linux; Android 13) AppleWebKit/537.36 Chrome/120 Mobile Safari/537.36', 'Accept-Language': 'id,en' } });
      const h = r.getHeaders(); const loc = h.Location || h.location || '';
      const dec = decodeURIComponent(loc);
      const qm = (dec || decodeURIComponent(u)).match(/[?&]q=([^&]+)/); if (qm) lastQ = qm[1].replace(/\+/g, ' ');
      got = pick(dec);
      if (got) return got;
      if (!loc) { got = pick(r.getContentText().slice(0, 400000)); if (got) return got; break; }
      u = /^https?:/.test(loc) ? loc : u.match(/^https?:\/\/[^/]+/)[0] + loc;
    } catch (e) { break; }
  }
  // Google share links often carry only the place name/address (?q=...&ftid=...): look that up
  if (lastQ && !/^-?\d/.test(lastQ)) {
    try {
      const res = Maps.newGeocoder().setRegion('id').setLanguage('id').geocode(lastQ);
      const g = res.results && res.results[0];
      if (g) { const got2 = pick(g.geometry.location.lat + ', ' + g.geometry.location.lng); if (got2) return got2; }
    } catch (e) {}
  }
  logPin_(v);
  return url;   // keep the link even if we could not read coordinates from it
}

function logPin_(v) {
  try {
    const ss = ss_(); let sh = ss.getSheetByName('App_Log');
    if (!sh) { sh = ss.insertSheet('App_Log'); sh.appendRow(['At', 'What', 'Detail']); }
    sh.appendRow([toSheet_(now_()), 'map link not read', String(v).slice(0, 500)]);
  } catch (e) {}
}

/** Front end: turn a pasted Google Maps link into coordinates (to show the user before saving). */
function resolvePin(auth, v) { auth_(auth); return cleanPin_(v); }

/** Storefront photo for the in-app viewer (no Google login needed). */
function getPhoto(auth, id) {
  const u = auth_(auth);
  if (!isAdmin_(u)) throw new Error('Hanya admin/manager.');
  const r = table_('New_Customers').rows.find(x => str_(x['Request ID']) === id);
  const ref = r ? str_(r['Storefront Photo']) : '';
  if (!ref) throw new Error('Tidak ada foto.');
  let file = null;
  const m = ref.match(/\/d\/([\w-]{20,})/) || ref.match(/[?&]id=([\w-]{20,})/);
  if (m) file = DriveApp.getFileById(m[1]);
  else { const it = DriveApp.getFilesByName(ref.split('/').pop()); if (it.hasNext()) file = it.next(); }
  if (!file) throw new Error('File foto tidak ditemukan.');
  const b = file.getBlob();
  if (b.getBytes().length > 4.5e6) throw new Error('Foto terlalu besar untuk ditampilkan.');
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

/** Place/address search for the new-customer form (Apps Script Maps service: free, no API key). */
function searchPlace(auth, q) {
  auth_(auth);
  q = str_(q);
  if (q.length < 3) return [];
  const cache = CacheService.getScriptCache();
  const key = 'geo:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, q.toLowerCase()));
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const res = Maps.newGeocoder().setRegion('id').setLanguage('id').geocode(q);
  const out = (res.results || []).slice(0, 6).map(r => ({
    address: r.formatted_address,
    lat: r.geometry.location.lat, lng: r.geometry.location.lng,
    exact: (r.types || []).some(t => ['establishment', 'point_of_interest', 'premise', 'street_address'].indexOf(t) >= 0),
  }));
  cache.put(key, JSON.stringify(out), 21600);
  return out;
}

function photoFolder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
}

/** action: confirm (admin) | approve (manager) | reject (admin/manager, needs note) */
function decideCustomer(auth, id, action, note) {
  const u = auth_(auth);
  return withLock_(() => {
    const t = table_('New_Customers');
    const r = t.rows.find(x => str_(x['Request ID']) === id);
    if (!r) throw new Error('Permintaan tidak ditemukan.');
    const st = str_(r.Status) || 'Pending';
    if (action === 'confirm') {
      if (!isAdmin_(u) || st !== 'Pending') throw new Error('Tidak bisa konfirmasi.');
      setCells_(t, r._row, { Status: 'Confirmed', 'Reviewed By': u.email, 'Reviewed At': now_() });
      notifyRoles_(['Manager'], null, 'Pelanggan baru perlu approval', str_(r['Business Name']), 'customers');
    } else if (action === 'approve') {
      if (!isManager_(u) || st !== 'Confirmed') throw new Error('Tidak bisa approve.');
      const old = str_(r['Admin Note']);
      setCells_(t, r._row, { Status: 'Approved', 'Admin Note': (old ? old + ' | ' : '') + 'Approved by ' + u.email + ' ' +
        Utilities.formatDate(now_(), TZ, 'dd MMM yyyy HH:mm') });
    } else if (action === 'return') {
      // Send back to the sales rep to complete the data. The order stays open (back to Submitted) until it is resubmitted.
      if (!isAdmin_(u) || ['Pending', 'Confirmed', 'Rejected'].indexOf(st) < 0) throw new Error('Tidak bisa dikembalikan.');
      if (!str_(note)) throw new Error('Tulis data apa yang perlu dilengkapi.');
      setCells_(t, r._row, { Status: 'Returned', 'Admin Note': str_(note), 'Reviewed By': u.email, 'Reviewed At': now_() });
      const ot = table_('Orders');
      ot.rows.filter(o => str_(o['New Customer Request ID']) === id && ['Confirmed', 'Approved'].indexOf(str_(o.Status)) >= 0)
        .forEach(o => setCells_(ot, o._row, { Status: 'Submitted', 'Confirmed By': '', 'Confirmed At': '', 'Approved By': '', 'Approved At': '', 'Last Edited At': now_() }));
      notifyEmails_([low_(r['Requested By'])], 'Data pelanggan perlu dilengkapi', str_(r['Business Name']) + ': ' + str_(note), 'mine');
    } else if (action === 'reject') {
      if (!isAdmin_(u) || ['Pending', 'Confirmed', 'Returned'].indexOf(st) < 0) throw new Error('Tidak bisa tolak.');
      if (!str_(note)) throw new Error('Isi alasan penolakan.');
      setCells_(t, r._row, { Status: 'Rejected', 'Admin Note': str_(note), 'Reviewed By': u.email, 'Reviewed At': now_() });
      const ot = table_('Orders');
      ot.rows.filter(o => str_(o['New Customer Request ID']) === id && ['Submitted', 'Confirmed', 'Approved'].indexOf(str_(o.Status)) >= 0)
        .forEach(o => setCells_(ot, o._row, { Status: 'Cancelled', 'Status Reason': 'Pelanggan baru ditolak: ' + str_(note), 'Last Edited At': now_() }));
      notifyEmails_([low_(r['Requested By'])], 'Pelanggan baru ditolak', str_(r['Business Name']) + ': ' + str_(note), 'mine');
    } else throw new Error('Aksi tidak dikenal.');
    return { id: id };
  });
}

/* ------------------------------------------------------------------ */
/* Notifications (Web Push, VAPID, no payload: the SW asks getPushMsg) */
/* ------------------------------------------------------------------ */

function notifyStatus_(id, status, o) {
  if (NOTIFY_Q_) NOTIFY_Q_.push([id, status, o]); else sendStatus_(id, status, o);
}
function sendStatus_(id, status, o) {
  const cust = str_(o['Customer Name']);
  const val = 'Rp ' + Math.round(num_(o['Total Value']) || 0).toLocaleString('id-ID');
  const wh = str_(o.Warehouse);
  const rep = low_(o['Sales Rep Email']);
  if (status === 'Submitted') {
    notifyRoles_(['Sales Admin'], wh, 'Order baru perlu konfirmasi', cust + ' · ' + val + ' · ' + str_(o['Sales Rep']), 'confirm');
  } else if (status === 'Confirmed') {
    notifyRoles_(['Manager'], null, 'Order perlu approval', cust + ' · ' + val, 'approve');
  } else if (status === 'Approved') {
    notifyRoles_(['Warehouse'], null, 'Order siap disiapkan', cust + ' · kirim ' + fmtDate_(o['Delivery Date']) + ' · ' + wh, 'prepare');
    notifyEmails_([rep], 'Order di-approve', cust + ' · ' + id, 'mine');
  } else if (status === 'Delivered') {
    notifyEmails_([rep], 'Order terkirim', cust + ' · ' + id, 'mine');
    notifyRoles_(['Sales Admin'], wh, 'Order terkirim — siap diinput', cust + ' · ' + val, 'enter');
  } else if (status === 'Cancelled') {
    notifyEmails_([rep], 'Order dibatalkan', cust + ' · ' + str_(o['Status Reason']), 'mine');
  }
}

function fmtDate_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'dd MMM') : str_(v); }

/** Sales Admin routing: Bandung admin only gets Bandung orders; others get everything. */
function roleEmails_(roles, wh) {
  return users_().filter(u => u.active && roles.indexOf(u.role) >= 0 &&
    !(u.role === 'Sales Admin' && wh && u.warehouse === 'Bandung' && wh !== 'Bandung')).map(u => u.email);
}

function notifyRoles_(roles, wh, title, body, tab) { notifyEmails_(roleEmails_(roles, wh), title, body, tab); }

function notifyEmails_(emails, title, body, tab) {
  emails = emails.filter(Boolean);
  if (!emails.length) return;
  const subs = readPush_().filter(s => emails.indexOf(s.email) >= 0);
  const cache = CacheService.getScriptCache();
  subs.forEach(s => {
    cache.put('pm:' + pushKey_(s.endpoint), JSON.stringify({ title: title, body: body, tab: tab }), 21600);
    sendPush_(s);
  });
}

function readPush_() {
  const sh = pushSheet_();
  const v = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][1]) continue;
    out.push({ row: i + 1, email: low_(v[i][0]), endpoint: str_(v[i][1]) });
  }
  return out;
}

function pushKey_(endpoint) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, endpoint)).slice(0, 40);
}

function getPushKey() { return vapidKeys_().pub; }

function savePush(auth, sub, label) {
  const u = auth_(auth);
  if (!sub || !sub.endpoint) throw new Error('Langganan notifikasi tidak valid.');
  return withLock_(() => {
    const sh = pushSheet_();
    const rows = readPush_();
    const hit = rows.find(r => r.endpoint === sub.endpoint);
    const vals = [u.email, sub.endpoint, JSON.stringify(sub), str_(label), toSheet_(now_())];
    if (hit) sh.getRange(hit.row, 1, 1, vals.length).setValues([vals]);
    else sh.appendRow(vals);
    return true;
  });
}

function removePush(auth, endpoint) {
  const u = auth_(auth);
  return withLock_(() => {
    const sh = pushSheet_();
    readPush_().filter(r => r.email === u.email && (!endpoint || r.endpoint === endpoint))
      .sort((a, b) => b.row - a.row).forEach(r => sh.deleteRow(r.row));
    return true;
  });
}

/** Called by the service worker when a push arrives. */
function getPushMsg(endpoint) {
  const hit = CacheService.getScriptCache().get('pm:' + pushKey_(endpoint));
  if (hit) return JSON.parse(hit);
  return { title: 'PRO Order', body: 'Ada order yang menunggu tindakan Anda.', tab: '' };
}

function sendPush_(s) {
  try {
    const aud = s.endpoint.match(/^https:\/\/[^/]+/)[0];
    const k = vapidKeys_();
    const res = UrlFetchApp.fetch(s.endpoint, {
      method: 'post', payload: '', muteHttpExceptions: true,
      headers: { TTL: '43200', Urgency: 'high', Authorization: 'vapid t=' + vapidJwt_(aud) + ', k=' + k.pub },
    });
    const code = res.getResponseCode();
    if (code === 404 || code === 410) pushSheet_().deleteRow(s.row);
    return code;
  } catch (e) { return -1; }
}

/** Reminder sweep (time trigger every 30 min). One push per person if something waits >= 45 min. */
function reminderTick() {
  const h = Number(Utilities.formatDate(now_(), TZ, 'H'));
  if (h < 7 || h >= 21) return;
  const orders = table_('Orders').rows.filter(o => o['Order ID']);
  const ncs = table_('New_Customers').rows.filter(r => r['Request ID']);
  const old = d => d instanceof Date && (Date.now() - d.getTime()) > 45 * 60000;
  const props = PropertiesService.getScriptProperties();
  const subs = readPush_();
  const cache = CacheService.getScriptCache();
  users_().filter(u => u.active).forEach(u => {
    const parts = []; let tab = '';
    if (u.role === 'Sales Admin') {
      const n = orders.filter(o => str_(o.Status) === 'Submitted' && old(o['Order Date']) &&
        !(u.warehouse === 'Bandung' && str_(o.Warehouse) !== 'Bandung')).length;
      const c = ncs.filter(r => (str_(r.Status) || 'Pending') === 'Pending').length;
      if (n) { parts.push(n + ' order perlu konfirmasi'); tab = 'confirm'; }
      if (c) { parts.push(c + ' pelanggan baru perlu dicek'); tab = tab || 'customers'; }
    }
    if (u.role === 'Manager') {
      const n = orders.filter(o => str_(o.Status) === 'Confirmed' && old(o['Confirmed At'])).length;
      const c = ncs.filter(r => str_(r.Status) === 'Confirmed').length;
      if (n) { parts.push(n + ' order perlu approval'); tab = tab || 'approve'; }
      if (c) { parts.push(c + ' pelanggan baru perlu approval'); tab = tab || 'customers'; }
    }
    if (u.role === 'Warehouse') {
      const today = ymd_(now_());
      const n = orders.filter(o => str_(o.Status) === 'Approved' && o['Delivery Date'] instanceof Date && ymd_(o['Delivery Date']) <= today).length;
      if (n) { parts.push(n + ' order kirim hari ini belum ditandai terkirim'); tab = 'prepare'; }
    }
    if (!parts.length) return;
    // at most one reminder per person every 2 hours, unless the count went up
    const key = 'rem:' + u.email, sig = parts.join('|');
    const last = JSON.parse(props.getProperty(key) || '{}');
    if (last.sig === sig && Date.now() - (last.at || 0) < 2 * 3600e3) return;
    props.setProperty(key, JSON.stringify({ sig: sig, at: Date.now() }));
    subs.filter(s => s.email === u.email).forEach(s => {
      cache.put('pm:' + pushKey_(s.endpoint), JSON.stringify({ title: 'Pengingat PRO Order', body: parts.join(' · '), tab: tab }), 21600);
      sendPush_(s);
    });
  });
}


/** End-of-day summary (daily trigger ~17:00 WIB): anything still waiting for confirmation/approval. */
function dailyDigest() {
  const orders = table_('Orders').rows.filter(o => o['Order ID']);
  const ncs = table_('New_Customers').rows.filter(r => r['Request ID']);
  const sumVal = list => 'Rp ' + Math.round(list.reduce((s, o) => s + (num_(o['Total Value']) || 0), 0)).toLocaleString('id-ID');
  const subs = readPush_();
  const cache = CacheService.getScriptCache();
  const send = (email, body, tab) => subs.filter(s => s.email === email).forEach(s => {
    cache.put('pm:' + pushKey_(s.endpoint), JSON.stringify({ title: 'Rekap akhir hari — PRO Order', body: body, tab: tab }), 21600);
    sendPush_(s);
  });
  const allSub = orders.filter(o => str_(o.Status) === 'Submitted');
  const allConf = orders.filter(o => str_(o.Status) === 'Confirmed');
  const ncPend = ncs.filter(r => (str_(r.Status) || 'Pending') === 'Pending').length;
  const ncConf = ncs.filter(r => str_(r.Status) === 'Confirmed').length;
  users_().filter(u => u.active).forEach(u => {
    const parts = []; let tab = '';
    if (u.role === 'Sales Admin') {
      const mine = allSub.filter(o => !(u.warehouse === 'Bandung' && str_(o.Warehouse) !== 'Bandung'));
      if (mine.length) { parts.push(mine.length + ' order belum dikonfirmasi (' + sumVal(mine) + ')'); tab = 'confirm'; }
      if (ncPend) { parts.push(ncPend + ' pelanggan baru belum dicek'); tab = tab || 'customers'; }
    } else if (u.role === 'Manager') {
      if (allConf.length) { parts.push(allConf.length + ' order belum di-approve (' + sumVal(allConf) + ')'); tab = 'approve'; }
      if (ncConf) { parts.push(ncConf + ' pelanggan baru belum di-approve'); tab = tab || 'customers'; }
    } else if (u.role === 'Owner') {
      if (allSub.length) parts.push(allSub.length + ' belum dikonfirmasi');
      if (allConf.length) parts.push(allConf.length + ' belum di-approve');
      if (ncPend + ncConf) parts.push((ncPend + ncConf) + ' pelanggan baru menunggu');
      tab = allSub.length ? 'confirm' : (allConf.length ? 'approve' : 'customers');
    }
    if (parts.length) send(u.email, parts.join(' · '), tab);
  });
}

function setupDigest() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'dailyDigest') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(17).nearMinute(0).inTimezone(TZ).create();
}

/* ---- P-256 / ES256 for VAPID (BigInt) ---- */
const B0_ = BigInt(0);
const B1_ = BigInt(1);
const B12345678901234567890_ = BigInt(12345678901234567890);
const B2_ = BigInt(2);
const B3_ = BigInt(3);
const B987654321987654321_ = BigInt(987654321987654321);

const P_ = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
const N_ = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
const A_ = P_ - B3_;
const G_ = [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
            BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')];

function md_(a, m) { const r = a % m; return r < B0_ ? r + m : r; }
function inv_(a, m) {
  let [o, r] = [md_(a, m), m], [x0, x1] = [B1_, B0_];
  while (r) { const q = o / r; [o, r] = [r, o - q * r]; [x0, x1] = [x1, x0 - q * x1]; }
  return md_(x0, m);
}
function ptAdd_(P, Q) {
  if (!P) return Q; if (!Q) return P;
  if (P[0] === Q[0]) {
    if (md_(P[1] + Q[1], P_) === B0_) return null;
    const l = md_((B3_ * P[0] * P[0] + A_) * inv_(B2_ * P[1], P_), P_);
    const x = md_(l * l - B2_ * P[0], P_);
    return [x, md_(l * (P[0] - x) - P[1], P_)];
  }
  const l = md_((Q[1] - P[1]) * inv_(Q[0] - P[0], P_), P_);
  const x = md_(l * l - P[0] - Q[0], P_);
  return [x, md_(l * (P[0] - x) - P[1], P_)];
}
function ptMul_(k, P) {
  let R = null, Q = P;
  while (k > B0_) { if (k & B1_) R = ptAdd_(R, Q); Q = ptAdd_(Q, Q); k >>= B1_; }
  return R;
}
function u8_(b) { return b.map(x => (x + 256) % 256); }
function toBig_(b) { return BigInt('0x' + (u8_(b).map(x => ('0' + x.toString(16)).slice(-2)).join('') || '0')); }
function toBytes_(n, len) {
  let h = n.toString(16); while (h.length < len * 2) h = '0' + h;
  const out = []; for (let i = 0; i < len * 2; i += 2) out.push(parseInt(h.substr(i, 2), 16));
  return out;
}
function signed_(b) { return b.map(x => (x > 127 ? x - 256 : x)); }
function b64url_(bytes) { return Utilities.base64EncodeWebSafe(signed_(bytes)).replace(/=+$/, ''); }
function sha256_(bytes) { return u8_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, signed_(bytes))); }

function vapidKeys_() {
  const props = PropertiesService.getScriptProperties();
  const hit = props.getProperty('vapid');
  if (hit) return JSON.parse(hit);
  let d = B0_;
  while (d === B0_ || d >= N_) {
    d = toBig_(sha256_(Utilities.newBlob(Utilities.getUuid() + Utilities.getUuid() + Date.now() + Math.random()).getBytes().map(x => (x + 256) % 256)));
  }
  const Q = ptMul_(d, G_);
  const pub = b64url_([4].concat(toBytes_(Q[0], 32), toBytes_(Q[1], 32)));
  const k = { d: d.toString(16), pub: pub };
  props.setProperty('vapid', JSON.stringify(k));
  return k;
}

function vapidJwt_(aud) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('jwt:' + aud);
  if (hit) return hit;
  const enc = o => b64url_(u8_(Utilities.newBlob(JSON.stringify(o)).getBytes()));
  const input = enc({ typ: 'JWT', alg: 'ES256' }) + '.' +
    enc({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'mailto:' + OWNER_EMAIL });
  const d = BigInt('0x' + vapidKeys_().d);
  const z = toBig_(sha256_(u8_(Utilities.newBlob(input).getBytes())));
  let r = B0_, s = B0_;
  while (r === B0_ || s === B0_) {
    const kb = u8_(Utilities.computeHmacSha256Signature(input + Utilities.getUuid(), d.toString(16)));
    const k = md_(toBig_(kb), N_ - B1_) + B1_;
    r = md_(ptMul_(k, G_)[0], N_);
    s = md_(inv_(k, N_) * (z + r * d), N_);
  }
  const jwt = input + '.' + b64url_(toBytes_(r, 32).concat(toBytes_(s, 32)));
  cache.put('jwt:' + aud, jwt, 6 * 3600);
  return jwt;
}

/** Self-check of the signature math (run from the editor; should log true). */
function testVapid() {
  const k = vapidKeys_();
  const d = BigInt('0x' + k.d);
  const z = B12345678901234567890_, kk = B987654321987654321_;
  const r = md_(ptMul_(kk, G_)[0], N_), s = md_(inv_(kk, N_) * (z + r * d), N_);
  const w = inv_(s, N_), Q = ptMul_(d, G_);
  const X = ptAdd_(ptMul_(md_(z * w, N_), G_), ptMul_(md_(r * w, N_), Q));
  Logger.log(md_(X[0], N_) === r);
}

/** Send yourself a test notification (run from the editor after enabling notifications in the app). */
function testPush() {
  notifyEmails_([OWNER_EMAIL], 'Tes notifikasi PRO Order', 'Kalau ini muncul, notifikasi sudah jalan.', '');
}

/* ------------------------------------------------------------------ */
/* Setup                                                               */
/* ------------------------------------------------------------------ */

function setup() {
  accessSheet_(); pushSheet_(); vapidKeys_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'reminderTick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('reminderTick').timeBased().everyMinutes(30).create();
  setupDigest();
}

const API = {
  activate: activate, boot: boot, listOrders: listOrders, lastPrices: lastPrices, saveOrder: saveOrder,
  setStatus: setStatus, saveTally: saveTally, decideCustomer: decideCustomer,
  searchPlace: searchPlace, resolvePin: resolvePin, getPhoto: getPhoto, setCustomerPin: setCustomerPin, getPushKey: getPushKey, savePush: savePush, removePush: removePush, getPushMsg: getPushMsg,
};

/** Admin/manager sets or fixes the shop location of a new-customer request before approval. */
function setCustomerPin(auth, id, pin) {
  const u = auth_(auth);
  if (!isAdmin_(u)) throw new Error('Hanya admin/manager.');
  const v = cleanPin_(pin);
  if (!v) throw new Error('Lokasi tidak valid. Pilih dari hasil pencarian atau tempel link Google Maps.');
  return withLock_(() => {
    const t = table_('New_Customers');
    const r = t.rows.find(x => str_(x['Request ID']) === id);
    if (!r) throw new Error('Permintaan tidak ditemukan.');
    setCells_(t, r._row, { 'Map Pin': v });
    return { pin: v };
  });
}

/** One-time: shift dates the API wrote (10–11 Dec) in the sheet's time zone back to Jakarta wall-clock. Run from the editor once. */
function fixApiDates() {
  const z = ss_().getSpreadsheetTimeZone() || 'GMT';
  if (z === TZ) { Logger.log('Sheet already in Jakarta time; nothing to fix'); return; }
  const fixCols = { Orders: ['Order Date', 'Delivery Date', 'Confirmed At', 'Approved At', 'Last Edited At'],
    New_Customers: ['Requested At', 'Reviewed At'], App_Access: ['Activated At', 'Last Seen'], App_Push: ['Updated At'] };
  const since = new Date('2026-12-10T00:00:00Z').getTime();
  let n = 0;
  Object.keys(fixCols).forEach(name => {
    const sh = sh_(name); const v = sh.getDataRange().getValues(); const head = v[0].map(String);
    fixCols[name].forEach(col => {
      const c = head.indexOf(col); if (c < 0) return;
      for (let i = 1; i < v.length; i++) {
        const d = v[i][c];
        if (!(d instanceof Date) || d.getTime() < since) continue;
        const apiWritten = d.getMilliseconds() !== 0 ||
          (col === 'Delivery Date' && Utilities.formatDate(d, z, 'HH:mm:ss') === Utilities.formatDate(new Date('2026-01-01T00:00:00+07:00'), z, 'HH:mm:ss'));
        if (!apiWritten) continue;
        // value was a real instant stored in sheet tz; rewrite as Jakarta wall-clock
        const fixed = Utilities.parseDate(Utilities.formatDate(d, TZ, WALL_), z, WALL_);
        sh.getRange(i + 1, c + 1).setValue(fixed); n++;
      }
    });
  });
  Logger.log('fixed ' + n + ' cells');
}

/** Editor check for place search. */
function testGeo() {
  const r = Maps.newGeocoder().setRegion('id').setLanguage('id').geocode("McDonald's Kemang Raya");
  Logger.log(JSON.stringify((r.results || []).slice(0, 3).map(x => [x.formatted_address, x.geometry.location, x.types])));
}

/** Editor check for map links. */
function testPin() {
  ['https://maps.google.com/?q=Mie+Gacoan+Kemang,+Jl.+Kemang+Raya&ftid=0x2e69f1b2c0000001:0x1',
   'https://www.google.com/maps/place/Monas/@-6.1753924,106.8245779,17z'].forEach(u => Logger.log(u.slice(0, 40) + ' -> ' + cleanPin_(u)));
}

/** Editor helper: add (or update) app users and issue their activation links. Returns the links. */
function addOpsUsers() {
  const ref = users_().find(u => u.role === 'Warehouse') || {};
  const add = [
    { Email: 'pandu.ops@profoods.id', Name: 'Pandu', Role: 'Warehouse', Warehouse: ref.warehouse || 'Nambo', Active: 'Yes' },
    { Email: 'wahyudin.ops@profoods.id', Name: 'Wahyudin', Role: 'Warehouse', Warehouse: ref.warehouse || 'Nambo', Active: 'Yes' },
  ];
  const sh = ss_().getSheetByName('Users');
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const have = users_().map(u => u.email);
  add.forEach(a => {
    if (have.includes(low_(a.Email))) return;
    sh.appendRow(head.map(h => a[h] !== undefined ? a[h] : ''));
  });
  issueLinks();
  const out = table_('App_Access').rows.filter(r => add.some(a => low_(a.Email) === low_(r.Email)))
    .map(r => r.Name + ' (' + r.Role + '): ' + r.Link);
  Logger.log('Users head: ' + head.join(' | ') + '\nRef warehouse user: ' + JSON.stringify(ref) + '\n' + out.join('\n'));
  return out;
}

/** Editor helper: time each sheet read, to find what makes the app slow. */
function perfTest() {
  const out = [];
  const t0 = Date.now();
  const ss = ss_();
  ss.getSheets().forEach(sh => {
    const a = Date.now();
    const r = sh.getDataRange();
    const v = r.getValues();
    let f = 0;
    try { f = r.getFormulas().reduce((s, row) => s + row.filter(x => x).length, 0); } catch (e) {}
    out.push(sh.getName() + ': ' + v.length + 'x' + (v[0] || []).length + ' (max ' + sh.getMaxRows() + 'x' + sh.getMaxColumns() + '), formulas ' + f + ', ' + (Date.now() - a) + ' ms');
  });
  const a = Date.now(); listOrders_noAuth_(); out.push('listOrders core: ' + (Date.now() - a) + ' ms');
  // write + read back, which is what every action does (same value rewritten, nothing changes)
  const b = Date.now(); const ot = table_('Orders'); const last = ot.rows[ot.rows.length - 1];
  setCells_(ot, last._row, { Notes: last.Notes }); SpreadsheetApp.flush(); table_('Order_Lines');
  out.push('write + reread: ' + (Date.now() - b) + ' ms');
  out.push('TOTAL ' + (Date.now() - t0) + ' ms');
  Logger.log(out.join('\n'));
}
function listOrders_noAuth_() { table_('Orders'); table_('Order_Lines'); newCustomersOut_(); users_(); }


/* The Export_Input_Sales tab holds one big formula that looks up every order line against every order.
   Google Sheets recalculates it after every save, and it gets slower with each new order. Export is off
   (orders are entered manually), so the formula is parked here and can be put back with restoreExportFormula(). */
function parkExportFormula() {
  const sh = sh_('Export_Input_Sales');
  const f = sh.getRange('A2').getFormula();
  if (!f) { Logger.log('Already parked.'); return; }
  PropertiesService.getScriptProperties().setProperty('EXPORT_FORMULA', f);
  sh.getRange('A2').clearContent();
  sh.getRange('A1').setNote('Formula parked on ' + new Date() + ' to keep PRO Order fast. Run restoreExportFormula() in PRO Order API to bring it back.');
  Logger.log('Parked (' + f.length + ' chars).');
}
function restoreExportFormula() {
  const f = PropertiesService.getScriptProperties().getProperty('EXPORT_FORMULA');
  if (!f) throw new Error('Nothing parked.');
  sh_('Export_Input_Sales').getRange('A2').setFormula(f);
  Logger.log('Restored.');
}
