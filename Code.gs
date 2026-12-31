const sh = n => { const s = SpreadsheetApp.getActive(); return s.getSheetByName(n) || s.insertSheet(n); };
const rows = n => sh(n).getDataRange().getValues().filter(r => r[0]).map(r => JSON.parse(r[1]));
function put(n, id, obj) {
  const s = sh(n), i = s.getDataRange().getValues().findIndex(r => String(r[0]) === String(id));
  const row = [id, JSON.stringify(obj)];
  if (i < 0) s.appendRow(row); else s.getRange(i + 1, 1, 1, 2).setValues([row]);
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const rates = () => rows('settings')[0] || {};
const price = p => Math.round(p.original * (1 - (p.discount || 0) / 100));
function doGet() { return out({ ok: true, products: rows('products'), rates: rates() }); }
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const d = JSON.parse(e.postData.contents); return out(d.action === 'order' ? order(d) : admin(d)); }
  catch (err) { return out({ ok: false, error: String(err.message) }); }
  finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}
function order(d) {
  const all = rows('orders'), name = String(d.name || '').trim().slice(0, 80), commune = String(d.commune || '').slice(0, 60);
  if (!name || !commune || !/^0[567]\d{8}$/.test(d.phone) || !/^ORCA-[A-Z0-9]+$/.test(d.id)) throw Error('invalid');
  const key = [d.phone, d.wilaya, commune, d.ship, JSON.stringify(d.items)].join('|');
  const dup = all.find(o => o.id === d.id || (o.key === key && Date.now() - o.time < 600000 && o.status !== 'Cancelled'));
  if (dup) return { ok: true, order: dup, duplicate: true };
  const w = rates()[d.wilaya]; if (!w) throw Error('wilaya');
  const products = rows('products');
  const items = d.items.map(i => {
    const p = products.find(x => x.id === i.id), qty = Math.floor(i.qty);
    if (!p || p.available === false || !(qty > 0 && qty < 100)) throw Error('unavailable');
    return { id: p.id, title: p.title, qty: qty, price: price(p) };
  });
  const delivery = d.ship === 'office' ? w.office : w.home;
  const o = { id: d.id, key: key, time: Date.now(), name: name, phone: d.phone, wilaya: w.label, commune: commune,
    ship: d.ship === 'office' ? 'office' : 'home', items: items, delivery: delivery,
    total: items.reduce((s, i) => s + i.price * i.qty, delivery), status: 'New' };
  put('orders', o.id, o);
  return { ok: true, order: o };
}
function admin(d) {
  const c = CacheService.getScriptCache(), fails = Number(c.get('fails') || 0);
  if (fails >= 10) throw Error('locked: wait 15 minutes');
  const pass = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pass || d.password !== pass) { c.put('fails', String(fails + 1), 900); throw Error('wrong password'); }
  if (d.action === 'save') put('products', d.product.id, d.product);
  if (d.action === 'delete') {
    const s = sh('products'), i = s.getDataRange().getValues().findIndex(r => String(r[0]) === d.id);
    if (i >= 0) s.deleteRow(i + 1);
  }
  if (d.action === 'status') { const o = rows('orders').find(x => x.id === d.id); o.status = d.status; put('orders', o.id, o); }
  if (d.action === 'rates') put('settings', 'rates', d.rates);
  return { ok: true, products: rows('products'), orders: rows('orders'), rates: rates() };
}
