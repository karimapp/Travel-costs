// Travel costs: Google Sheet sync
// Paste this into Extensions > Apps Script of your Google Sheet, then Deploy > New deployment > Web app
// (Execute as: Me, Who has access: Anyone). Copy the /exec address into the app.
// Use the app to change expenses; edits typed directly in the sheet can be overwritten.

const EH = ['date', 'trip', 'category', 'note', 'paid_by', 'amount', 'currency', 'rate', 'amount_mad', 'id', 'trip_id', 'payer', 'updated'];
const TH = ['name', 'budget_mad', 'rates', 'id', 'updated'];
const SH = ['key', 'value', 'updated'];
const TEXT = { Expenses: ['date', 'trip', 'note', 'id', 'trip_id'], Trips: ['name', 'id'], Settings: ['key', 'value'] };

function doGet() {
  return json_({ ok: true, msg: 'Travel costs sync is running. Paste this address into the app.' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    let b = {};
    try { b = JSON.parse(e.postData.contents); } catch (x) {}
    return json_(sync_(b));
  } catch (err) {
    return json_({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    s.setFrozenRows(1);
    (TEXT[name] || []).forEach(k => s.getRange(1, head.indexOf(k) + 1, s.getMaxRows(), 1).setNumberFormat('@'));
  }
  return s;
}

function read_(s, head) {
  const n = s.getLastRow() - 1;
  if (n < 1) return [];
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return s.getRange(2, 1, n, head.length).getValues().map(r => {
    const o = {};
    head.forEach((k, i) => {
      let v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      o[k] = v;
    });
    return o;
  }).filter(o => String(o.id || o.key || '') !== '');
}

function write_(s, head, rows) {
  const n = s.getLastRow() - 1;
  if (n > 0) s.getRange(2, 1, n, head.length).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, head.length).setValues(rows.map(o => head.map(k => o[k] == null ? '' : o[k])));
}

function sync_(b) {
  const es = sheet_('Expenses', EH), ts = sheet_('Trips', TH), ss = sheet_('Settings', SH);
  let E = read_(es, EH), T = read_(ts, TH);
  const M = read_(ss, SH);
  const setting = k => M.find(r => r.key === k);

  // deleted ids (tombstones) so a delete on one phone removes it on the other
  let dm = setting('deleted');
  let dels = [];
  try { dels = dm ? JSON.parse(dm.value) : []; } catch (x) {}
  const del = new Set(dels.map(String));
  (b.del || []).forEach(d => del.add(String(d)));

  const ti = new Map(T.map((r, i) => [String(r.id), i]));
  const ei = new Map(E.map((r, i) => [String(r.id), i]));

  (b.trips || []).forEach(t => {
    const id = String(t.id), i = ti.get(id);
    if (del.has(id)) return;
    if (i != null && Number(T[i].updated) > Number(t.u)) return;
    const r = { name: t.name, budget_mad: Number(t.budget) || 0, rates: JSON.stringify(t.rates || { MAD: 1 }), id: id, updated: Number(t.u) || 0 };
    if (i == null) { ti.set(id, T.length); T.push(r); } else T[i] = r;
  });

  (b.ex || []).forEach(x => {
    const id = String(x.id), i = ei.get(id);
    if (del.has(id) || del.has(String(x.trip))) return;
    if (i != null && Number(E[i].updated) > Number(x.t)) return;
    const r = { date: String(x.d), category: x.cat, note: x.n || '', paid_by: x.pn || '', amount: Number(x.a), currency: x.c,
      id: id, trip_id: String(x.trip), payer: Number(x.p) || 0, updated: Number(x.t) || 0 };
    if (i == null) { ei.set(id, E.length); E.push(r); } else E[i] = r;
  });

  T = T.filter(t => !del.has(String(t.id)));
  E = E.filter(r => !del.has(String(r.id)) && !del.has(String(r.trip_id)));

  const tm = {};
  T.forEach(t => {
    let rates = { MAD: 1 };
    try { rates = JSON.parse(t.rates); } catch (x) {}
    tm[String(t.id)] = { name: t.name, rates: rates };
  });
  E.forEach(r => {
    const t = tm[String(r.trip_id)];
    const rate = (t && t.rates[r.currency]) || 1;
    r.trip = t ? t.name : '';
    r.rate = rate;
    r.amount_mad = Math.round(Number(r.amount) * rate * 100) / 100;
  });
  E.sort((a, c) => String(a.trip).localeCompare(String(c.trip)) || String(a.date).localeCompare(String(c.date)));

  let nm = setting('names');
  if (Array.isArray(b.names) && Number(b.namesU) > (nm ? Number(nm.updated) : 0)) {
    if (!nm) { nm = { key: 'names' }; M.push(nm); }
    nm.value = JSON.stringify(b.names);
    nm.updated = Number(b.namesU);
  }
  const delList = [...del].slice(-3000);
  if (!dm) { dm = { key: 'deleted' }; M.push(dm); }
  dm.value = JSON.stringify(delList);
  dm.updated = Date.now();

  write_(es, EH, E);
  write_(ts, TH, T);
  write_(ss, SH, M);

  return {
    trips: T.map(t => ({ id: String(t.id), name: t.name, budget: Number(t.budget_mad) || 0, rates: tm[String(t.id)].rates, u: Number(t.updated) || 0 })),
    ex: E.map(r => ({ id: String(r.id), trip: String(r.trip_id), a: Number(r.amount), c: r.currency, cat: r.category,
      p: Number(r.payer) || 0, n: String(r.note), d: String(r.date), t: Number(r.updated) || 0 })),
    del: delList,
    names: nm ? JSON.parse(nm.value) : null,
    namesU: nm ? Number(nm.updated) : 0
  };
}
