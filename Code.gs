// OUTILLAGE DZ — Google Apps Script backend (phase 1)
// Sheets: "products", "orders", "settings" (rows: "rates", "store")
// Deploy: Deploy > Manage deployments > Edit > Version: New version > Deploy.
// Script property required: ADMIN_PASSWORD

const STATUSES = ['New', 'Confirmed', 'Preparing', 'Shipped', 'Delivered', 'Cancelled'];

const sh = n => { const s = SpreadsheetApp.getActive(); return s.getSheetByName(n) || s.insertSheet(n); };
const rows = n => sh(n).getDataRange().getValues().filter(r => r[0]).map(r => JSON.parse(r[1]));
const getOne = (n, id) => {
  const r = sh(n).getDataRange().getValues().find(x => String(x[0]) === String(id));
  return r ? JSON.parse(r[1]) : null;
};
function put(n, id, obj) {
  const json = JSON.stringify(obj);
  if (json.length > 49000) throw Error('data too large for one cell');
  const s = sh(n), i = s.getDataRange().getValues().findIndex(r => String(r[0]) === String(id));
  const row = [id, json];
  if (i < 0) s.appendRow(row); else s.getRange(i + 1, 1, 1, 2).setValues([row]);
}
function del(n, id) {
  const s = sh(n), i = s.getDataRange().getValues().findIndex(r => String(r[0]) === String(id));
  if (i >= 0) s.deleteRow(i + 1);
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const rates = () => getOne('settings', 'rates') || {};
const store = () => getOne('settings', 'store') || {};
const price = p => Math.round(p.original * (1 - (p.discount || 0) / 100));

function doGet() {
  return out({ ok: true, products: rows('products'), rates: rates(), store: store() });
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    return out(d.action === 'order' ? order(d) : admin(d));
  } catch (err) {
    return out({ ok: false, error: String(err.message) });
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

// ---------- Stock ----------
// sign = -1 deducts, +1 restores. Validates everything before writing anything.
function adjustStock(items, sign) {
  const products = rows('products'), changed = [];
  items.forEach(i => {
    const p = products.find(x => x.id === i.id);
    if (!p || p.stock == null) return;
    const next = p.stock + sign * i.qty;
    if (next < 0) throw Error('unavailable');
    p.stock = next;
    if (!changed.includes(p)) changed.push(p);
  });
  changed.forEach(p => put('products', p.id, p));
}

// ---------- Customer order ----------
function order(d) {
  const name = String(d.name || '').trim().slice(0, 80), commune = String(d.commune || '').trim().slice(0, 60);
  if (!name || !commune || !/^0[567]\d{8}$/.test(d.phone) || !/^ORCA-[A-Z0-9]+$/.test(d.id)) throw Error('invalid');
  if (!Array.isArray(d.items) || !d.items.length || d.items.length > 30) throw Error('invalid');

  const all = rows('orders');
  const key = [d.phone, d.wilaya, commune, d.ship, JSON.stringify(d.items)].join('|');
  const dup = all.find(o => o.id === d.id || (o.key === key && Date.now() - o.time < 600000 && o.status !== 'Cancelled'));
  if (dup) return { ok: true, order: dup, duplicate: true };

  const w = rates()[d.wilaya]; if (!w) throw Error('wilaya');
  const products = rows('products');
  const items = d.items.map(i => {
    const p = products.find(x => x.id === i.id), qty = Math.floor(Number(i.qty));
    if (!p || p.available === false || !(qty > 0 && qty < 100)) throw Error('unavailable');
    return { id: p.id, title: p.title, qty: qty, price: price(p) };
  });
  const delivery = d.ship === 'office' ? w.office : w.home;
  const o = {
    id: d.id, key: key, time: Date.now(), name: name, phone: d.phone, wilaya: w.label, commune: commune,
    ship: d.ship === 'office' ? 'office' : 'home', items: items, delivery: delivery,
    total: items.reduce((s, i) => s + i.price * i.qty, delivery), status: 'New'
  };
  adjustStock(items, -1);          // throws if stock is insufficient
  put('orders', o.id, o);
  return { ok: true, order: o };
}

// ---------- Admin ----------
function admin(d) {
  const c = CacheService.getScriptCache(), fails = Number(c.get('fails') || 0);
  if (fails >= 10) throw Error('locked: wait 15 minutes');
  const pass = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pass || d.password !== pass) { c.put('fails', String(fails + 1), 900); throw Error('wrong password'); }
  c.remove('fails');

  switch (d.action) {
    case 'save': {
      const p = cleanProduct(d.product);
      put('products', p.id, { ...(getOne('products', p.id) || {}), ...p });
      break;
    }
    case 'delete':
      del('products', String(d.id));
      break;
    case 'status': {
      const o = getOne('orders', d.id); if (!o) throw Error('order not found');
      if (!STATUSES.includes(d.status)) throw Error('invalid status');
      if (d.status === 'Cancelled' && o.status !== 'Cancelled') adjustStock(o.items, +1);
      if (o.status === 'Cancelled' && d.status !== 'Cancelled') adjustStock(o.items, -1);
      o.status = d.status;
      put('orders', o.id, o);
      break;
    }
    case 'deleteOrder': {
      const o = getOne('orders', d.id); if (!o) throw Error('order not found');
      if (o.status !== 'Cancelled') adjustStock(o.items, +1);
      del('orders', o.id);
      break;
    }
    case 'store':
      put('settings', 'store', cleanStore(d.store));
      break;
    case 'rates':
      put('settings', 'rates', cleanRates(d.rates));
      break;
    case 'list':
      break;
    default:
      throw Error('unknown action');
  }
  return { ok: true, products: rows('products'), orders: rows('orders'), rates: rates(), store: store() };
}

// ---------- Validation ----------
function cleanProduct(p) {
  if (!p || typeof p !== 'object') throw Error('invalid product');
  const str = (v, n) => String(v == null ? '' : v).trim().slice(0, n);
  if (String(p.img || '').length > 45000) throw Error('image too large');
  const title = str(p.title, 150), category = str(p.category, 80);
  const original = Math.round(Number(p.original)), discount = Math.round(Number(p.discount || 0));
  const stock = (p.stock === null || p.stock === undefined || p.stock === '') ? null : Math.floor(Number(p.stock));
  if (!title || !category) throw Error('invalid product');
  if (!(original >= 1 && original <= 100000000)) throw Error('invalid price');
  if (!(discount >= 0 && discount <= 90)) throw Error('invalid discount');
  if (stock !== null && !(stock >= 0 && stock <= 1000000)) throw Error('invalid stock');
  return {
    id: str(p.id, 40) || 'p' + Date.now(), title: title, brand: str(p.brand, 60), category: category,
    reference: str(p.reference, 60), description: str(p.description, 2000), specs: str(p.specs, 2000),
    warranty: str(p.warranty, 120), original: original, discount: discount, stock: stock,
    img: str(p.img, 45000), available: p.available !== false, featured: !!p.featured
  };
}

function cleanStore(s) {
  if (!s || typeof s !== 'object') throw Error('invalid store');
  const str = (v, n) => String(v == null ? '' : v).trim().slice(0, n);
  const phone = str(s.phone, 20).replace(/\s+/g, ''), whatsapp = str(s.whatsapp, 20).replace(/\s+/g, '');
  const email = str(s.email, 120);
  if (phone && !/^0[567]\d{8}$/.test(phone)) throw Error('invalid phone');
  if (whatsapp && !/^0[567]\d{8}$/.test(whatsapp)) throw Error('invalid whatsapp');
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw Error('invalid email');
  return {
    name: str(s.name, 80), owner: str(s.owner, 80), description: str(s.description, 500),
    phone: phone, whatsapp: whatsapp, email: email, wilaya: str(s.wilaya, 60),
    municipality: str(s.municipality, 60), address: str(s.address, 200),
    facebook: str(s.facebook, 200), instagram: str(s.instagram, 200), tiktok: str(s.tiktok, 200),
    hours: str(s.hours, 200)
  };
}

function cleanRates(r) {
  const result = {};
  Object.entries(r || {}).forEach(([k, v]) => {
    if (!/^DZ-\d{2}$/.test(k) || !v) return;
    const h = Math.round(Number(v.home)), o = Math.round(Number(v.office));
    if (!(h >= 0 && h <= 100000 && o >= 0 && o <= 100000)) throw Error('invalid rate ' + k);
    result[k] = { label: String(v.label || '').slice(0, 80), home: h, office: o };
  });
  if (!Object.keys(result).length) throw Error('no rates');
  return result;
}
