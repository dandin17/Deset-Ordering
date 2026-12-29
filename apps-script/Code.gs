/**
 * Dessert orders backend - Google Apps Script bound to a Google Sheet.
 * Setup guide: README.md (same folder).
 */

// ===== SETTINGS: change these =====
// ADMIN_KEY is NOT stored in this file (the code is public on GitHub).
// Set it in the Apps Script editor: Project Settings > Script Properties > ADMIN_KEY.
var SHOP_NAME = 'הזמנות קינוחים';                  // sender name and title in the confirmation email
var NOTIFY_OWNER = true;                           // true = email the owner on every order sent from the order page.
// The mail goes to the Google account that runs this script. To use another address, set the
// Script Property OWNER_EMAIL (do not write an address here, the code is public).
var LOGO_URL = 'https://dandin17.github.io/Deset-Ordering/logo-email.png'; // logo at the top of the customer confirmation mail
var SHEET_ID = '1fMsZStdz7jFdYqezlhulDigRAGHFv7G8_mPkHXsMcBM';                                 // leave empty if the script was opened from the sheet (Extensions > Apps Script). If you created a separate script, paste the sheet id here (the long text between /d/ and /edit in the sheet address)
// ==================================

var COLS = {
  Desserts: ['name', 'price', 'pair', 'off'],
  Customers: ['name', 'phone', 'email'],
  Orders: ['id', 'ref', 'dessert', 'qty', 'price', 'customer', 'date', 'phone', 'email', 'source', 'batch', 'closedAt', 'created', 'paid', 'pair', 'mailed', 'want', 'note', 'req']
};
var TEXT_COLS = {
  Desserts: ['name', 'off'],
  Customers: ['name', 'phone', 'email'],
  Orders: ['id', 'ref', 'dessert', 'customer', 'date', 'phone', 'email', 'source', 'batch', 'closedAt', 'created', 'paid', 'mailed', 'want', 'note', 'req']
};
var DEFAULT_DESSERTS = ['בננה', 'פקאן', 'פיסטוק', 'פופקורן', 'מנגו', 'תות', 'אננס', 'פסיפלורה', 'פטל', 'פולי קפה', 'כדור קינדר', 'אוכמניות'];

/** Run this once from the editor (Run > setup) to create the tabs and approve permissions. */
function setup() {
  ensureSheet_('Desserts');
  ensureSheet_('Customers');
  ensureSheet_('Orders');
  if (readTable_('Desserts').length === 0) {
    writeTable_('Desserts', DEFAULT_DESSERTS.map(function (n) { return { name: n, price: 0 }; }));
  }
  Logger.log('Ready. Set prices in the Desserts tab (a dessert with price 0 is hidden from customers).');
}

function doGet(e) {
  return handle_((e && e.parameter) || {});
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { body = {}; }
  return handle_(body);
}

function handle_(p) {
  var out;
  try {
    switch (p.action) {
      case 'menu': out = { ok: true, desserts: menu_(), soldOut: soldOut_(), idem: true }; break; // idem: a repeated 'order' with the same req is safe
      case 'order': out = placeOrder_(p); break;
      case 'history': out = history_(p); break;
      case 'bitPaid': out = bitPaid_(p); break;
      case 'sync': checkKey_(p); out = sync_(p); break;
      default: out = { ok: false, error: 'unknown action' };
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function adminKey_() {
  return String(PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || '').trim();
}

function checkKey_(p) {
  var adminKey = adminKey_();
  if (!adminKey) throw new Error('ADMIN_KEY script property is not set');
  if (!p.key || String(p.key) !== adminKey) throw new Error('unauthorized');
}

// ---------- sheet helpers ----------
function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }

function ensureSheet_(name) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    var cols = COLS[name];
    TEXT_COLS[name].forEach(function (c) {
      sh.getRange(1, cols.indexOf(c) + 1, sh.getMaxRows(), 1).setNumberFormat('@');
    });
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    var need = COLS[name];
    if (sh.getMaxColumns() < need.length) sh.insertColumnsAfter(sh.getMaxColumns(), need.length - sh.getMaxColumns());
    if (String(sh.getRange(1, need.length).getValue()) !== need[need.length - 1]) {
      sh.getRange(1, 1, 1, need.length).setValues([need]).setFontWeight('bold');
      TEXT_COLS[name].forEach(function (c) {
        sh.getRange(1, need.indexOf(c) + 1, sh.getMaxRows(), 1).setNumberFormat('@');
      });
    }
  }
  return sh;
}

function readTable_(name) {
  var sh = ensureSheet_(name);
  var cols = COLS[name];
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var tz = Session.getScriptTimeZone();
  var vals = sh.getRange(2, 1, n, cols.length).getValues();
  return vals.filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    var o = {};
    cols.forEach(function (c, i) {
      var v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      if (c === 'phone' && typeof v === 'number') v = '0' + String(v);
      o[c] = v;
    });
    return o;
  });
}

function writeTable_(name, objs) {
  var sh = ensureSheet_(name);
  var cols = COLS[name];
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, cols.length).clearContent();
  if (!objs.length) return;
  var vals = objs.map(function (o) {
    return cols.map(function (c) { var v = o[c]; return v == null ? '' : v; });
  });
  textFormat_(sh, name, 2, vals.length);
  sh.getRange(2, 1, vals.length, cols.length).setValues(vals);
}

/** Keep text columns (phone, names...) as plain text so Sheets does not drop a phone's leading 0. */
function textFormat_(sh, name, row, count) {
  var cols = COLS[name];
  TEXT_COLS[name].forEach(function (c) {
    sh.getRange(row, cols.indexOf(c) + 1, count, 1).setNumberFormat('@');
  });
}

function appendOrders_(rows) {
  var sh = ensureSheet_('Orders');
  var cols = COLS.Orders;
  var vals = rows.map(function (o) {
    return cols.map(function (c) { var v = o[c]; return v == null ? '' : v; });
  });
  var start = sh.getLastRow() + 1;
  textFormat_(sh, 'Orders', start, vals.length);
  sh.getRange(start, 1, vals.length, cols.length).setValues(vals);
}

function str_(v, max) { return String(v == null ? '' : v).trim().slice(0, max || 200); }
function num_(v) { var n = Number(v); return isFinite(n) && n >= 0 ? n : 0; }
function validEmail_(s) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s); }
/** Phone compare key: digits only, 972 prefix -> 0, and a lost leading 0 (sheet turned it into a number) is put back. */
function phoneKey_(s) {
  var d = String(s == null ? '' : s).replace(/\D/g, '');
  if (d.indexOf('972') === 0) d = d.slice(3);
  if (d && d.charAt(0) !== '0') d = '0' + d;
  return d;
}
/** Invisible direction marks (often pasted from WhatsApp) break name matching. */
function cleanName_(n) {
  return String(n == null ? '' : n).replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, '').trim().replace(/\s+/g, ' ');
}
/** Free text from the customer. A leading "=" is dropped so Sheets never reads it as a formula. */
function note_(s) { return str_(s, 300).replace(/^[=\s]+/, ''); }
/** Requested date: '' or yyyy-MM-dd, never a day that already passed. */
function wantDate_(s) {
  var v = str_(s, 10);
  if (!v) return '';
  var m = v.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  var t = m && new Date(Date.UTC(+m[1], m[2] - 1, +m[3]));
  if (!t || t.toISOString().slice(0, 10) !== v) throw new Error('התאריך הרצוי לא תקין');
  if (v < Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')) throw new Error('התאריך הרצוי כבר עבר');
  return v;
}
function dmy_(v) { return String(v || '').replace(/^(\d{4})-(\d{2})-(\d{2})$/, '$3/$2/$1'); }
function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Line total with the pair deal: every 2 units cost `pair`, a leftover unit costs `price`. pair 0 = no deal. */
function lineTotal_(qty, price, pair) {
  qty = num_(qty); price = num_(price); pair = num_(pair);
  return pair > 0 ? Math.floor(qty / 2) * pair + (qty % 2) * price : qty * price;
}

function readDesserts_() {
  return readTable_('Desserts').map(function (d) { return { name: str_(d.name, 100), price: num_(d.price), pair: num_(d.pair), off: d.off ? 1 : 0 }; });
}

function readOrders_() {
  return readTable_('Orders').map(function (o) {
    o.qty = num_(o.qty);
    o.price = num_(o.price);
    o.pair = num_(o.pair);
    ['id', 'ref', 'dessert', 'customer', 'date', 'phone', 'email', 'source', 'batch', 'closedAt', 'created', 'paid', 'mailed', 'want', 'note', 'req'].forEach(function (k) { o[k] = String(o[k] == null ? '' : o[k]); });
    return o;
  });
}

/** Menu shown to customers: only desserts with a price above 0 that are not marked as sold out. */
function menu_() {
  return readDesserts_().filter(function (d) { return d.price > 0 && !d.off; });
}
/** Names of desserts that are temporarily sold out ('off' column): shown to customers, but can not be ordered. */
function soldOut_() {
  return readDesserts_().filter(function (d) { return d.price > 0 && d.off; }).map(function (d) { return d.name; });
}

function cleanOrder_(o) {
  var id = str_(o.id, 60);
  return {
    id: id,
    ref: str_(o.ref, 60) || id,
    dessert: str_(o.dessert, 100),
    qty: Math.min(num_(o.qty), 100000),
    price: Math.min(num_(o.price), 1000000),
    customer: cleanName_(o.customer).slice(0, 80),
    date: str_(o.date, 20),
    phone: str_(o.phone, 30),
    email: str_(o.email, 120).toLowerCase(),
    source: str_(o.source, 20) || 'owner',
    batch: str_(o.batch, 60),
    closedAt: str_(o.closedAt, 40),
    created: str_(o.created, 40),
    paid: str_(o.paid, 10),
    pair: Math.min(num_(o.pair), 1000000),
    want: str_(o.want, 10),
    note: note_(o.note)
  };
}

/** One customer record per name + phone: names compared without extra spaces, phones by digits only. */
function nameKey_(n) { return cleanName_(n).toLowerCase(); }
function sameCustomer_(c, name, phone) {
  if (nameKey_(c.name) !== nameKey_(name)) return false;
  var a = phoneKey_(c.phone), b = phoneKey_(phone);
  return !a || !b || a === b;
}
function readCustomers_() {
  var out = [];
  readTable_('Customers').forEach(function (c) {
    c = { name: cleanName_(c.name), phone: String(c.phone == null ? '' : c.phone), email: String(c.email || '') };
    if (!c.name && !c.phone) return;
    var f = null;
    out.forEach(function (x) { if (!f && sameCustomer_(x, c.name, c.phone)) f = x; });
    if (!f) { out.push(c); return; }
    if (!f.phone && c.phone) f.phone = c.phone;
    if (!f.email && c.email) f.email = c.email;
  });
  return out;
}

function upsertCustomer_(name, phone, email) {
  var list = readCustomers_();
  name = cleanName_(name);
  var found = null;
  list.forEach(function (c) { if (!found && sameCustomer_(c, name, phone)) found = c; });
  if (found) {
    if (!found.phone && phone) found.phone = phone;
    if (email) found.email = email;
  } else {
    list.push({ name: name, phone: phone, email: email });
  }
  writeTable_('Customers', list);
}

/** Make sure every customer that appears in Orders also exists in Customers (once), and drop duplicates. */
function ensureCustomersFromOrders_() {
  var before = readTable_('Customers').length;
  var list = readCustomers_();
  var added = list.length !== before;
  readOrders_().forEach(function (o) {
    var n = cleanName_(o.customer);
    if (!n) return;
    var found = null;
    list.forEach(function (c) { if (!found && sameCustomer_(c, n, o.phone)) found = c; });
    if (!found) { list.push({ name: n, phone: String(o.phone || ''), email: String(o.email || '').toLowerCase() }); added = true; return; }
    if (!found.phone && o.phone) { found.phone = String(o.phone); added = true; }
    if (!found.email && o.email) { found.email = String(o.email).toLowerCase(); added = true; }
  });
  if (added) writeTable_('Customers', list);
}

// ---------- customer actions ----------
/**
 * Order number: month (2 digits) + a rising 3 digit middle + year (2 digits), e.g. 1221426 or 0117327.
 * It is text, not a number: months 01-09 start with 0 ('ref' is in TEXT_COLS, so Sheets keeps the 0).
 * Each month the middle starts at a random 100-399 and goes up by a random 1-3, so numbers are unique and in
 * order but do not show how many orders there are. At least 200 orders a month fit in 3 digits (about 375 on
 * average); after 999 the middle simply grows to 4 digits, so a number never repeats and orders never stop.
 * The last one used is kept in the Script Property LAST_ORDER_SEQ as "yyyy-MM:middle", so deleting orders never
 * makes a number come back. Call only while holding the script lock.
 */
function newOrderRef_(date) {
  var month = String(date).slice(0, 7), mm = month.slice(5), yy = month.slice(2, 4);
  var saved = String(PropertiesService.getScriptProperties().getProperty('LAST_ORDER_SEQ') || '').split(':');
  var last = saved[0] === month ? Number(saved[1]) || 0 : 0;
  if (!last) last = 100 + Math.floor(Math.random() * 300);
  // never go below a number that is already in the sheet, even if the saved one is missing or behind
  var re = new RegExp('^' + mm + '(\\d{3,4})' + yy + '$');
  readOrders_().forEach(function (o) {
    var m = o.source === 'customer' && o.ref.match(re);
    if (m) last = Math.max(last, Number(m[1]));
  });
  return mm + (last + 1 + Math.floor(Math.random() * 3)) + yy;
}

/** Record the number as used. Called only after the order itself was saved. */
function saveOrderRef_(ref, date) {
  try {
    PropertiesService.getScriptProperties().setProperty('LAST_ORDER_SEQ', String(date).slice(0, 7) + ':' + ref.slice(2, -2));
  } catch (e) { console.error('order number not recorded for ' + ref + ': ' + e); }
}

function placeOrder_(p) {
  var c = p.customer || {};
  var name = cleanName_(c.name).slice(0, 80);
  var phone = str_(c.phone, 30);
  var email = str_(c.email, 120).toLowerCase();
  if (!name) throw new Error('חסר שם');
  if (phoneKey_(phone).length < 9) throw new Error('טלפון לא תקין');
  if (email && !validEmail_(email)) throw new Error('אימייל לא תקין');
  var items = Array.isArray(p.items) ? p.items.slice(0, 40) : [];
  var req = str_(p.req, 60);
  var note = note_(p.note);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // Same request sent again (the customer did not get our answer): return the saved order, never save it twice.
    var saved = req ? savedOrder_(req) : null;
    if (saved) return saved;
    var want = wantDate_(p.want);
    var menu = {};
    var pairs = {};
    menu_().forEach(function (d) { menu[d.name] = d.price; pairs[d.name] = d.pair; });
    var merged = {};
    var order = [];
    var gone = [];
    items.forEach(function (it) {
      var dn = str_(it && it.dessert, 100);
      var q = Math.floor(Number(it && it.qty));
      if (!dn || !(q >= 1)) return;
      if (!Object.prototype.hasOwnProperty.call(menu, dn)) { if (gone.indexOf(dn) < 0) gone.push(dn); return; }
      if (!Object.prototype.hasOwnProperty.call(merged, dn)) { merged[dn] = 0; order.push(dn); }
      merged[dn] = Math.min(merged[dn] + q, 99);
    });
    if (gone.length) throw new Error('לא זמין כרגע: ' + gone.join(', ')); // never drop an item silently
    if (!order.length) throw new Error('לא נבחרו קינוחים');

    var rowKey = Utilities.getUuid().replace(/-/g, '').slice(0, 8); // internal row id, not the order number
    var now = new Date();
    var date = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    var ref = newOrderRef_(date);
    var created = now.toISOString();
    var total = 0;
    var lines = order.map(function (dn, i) {
      var t = lineTotal_(merged[dn], menu[dn], pairs[dn]);
      total += t;
      return { dessert: dn, qty: merged[dn], price: menu[dn], pair: pairs[dn], total: t, row: {
        id: rowKey + '-' + (i + 1), ref: ref, dessert: dn, qty: merged[dn], price: menu[dn], pair: pairs[dn] || '',
        customer: name, date: date, phone: phone, email: email, source: 'customer',
        batch: '', closedAt: '', created: created, mailed: NOTIFY_OWNER ? 'pending' : '',
        want: want, note: note, req: req } };
    });
    appendOrders_(lines.map(function (l) { return l.row; }));
    saveOrderRef_(ref, date);
    upsertCustomer_(name, phone, email);

    var emailSent = false;
    if (email) {
      try { sendConfirmation_(email, name, phone, ref, date, lines, total, want, note); emailSent = true; } catch (e) { emailSent = false; }
    }
    if (NOTIFY_OWNER) {
      // The order is already saved: a mail failure must never fail the order.
      notifyOwnerOnce_(name, phone, email, ref, date, lines, total, want, note);
    }
    return {
      ok: true, ref: ref, date: date, total: total, emailSent: emailSent, want: want, note: note,
      items: lines.map(function (l) { return { dessert: l.dessert, qty: l.qty, price: l.price, pair: l.pair, total: l.total }; })
    };
  } finally {
    lock.releaseLock();
  }
}

/** The order that was already saved for this request id, in the same shape placeOrder_ returns, or null. */
function savedOrder_(req) {
  var rows = readOrders_().filter(function (o) { return o.req === req; });
  if (!rows.length) return null;
  var total = 0;
  var items = rows.map(function (o) {
    var t = lineTotal_(o.qty, o.price, o.pair);
    total += t;
    return { dessert: o.dessert, qty: o.qty, price: o.price, pair: o.pair, total: t };
  });
  return { ok: true, repeat: true, ref: rows[0].ref, date: rows[0].date, total: total, want: rows[0].want, note: rows[0].note, items: items };
}

/** Customer pressed the bit button after ordering: mark that order (matched by ref + phone) as paid by bit. */
function bitPaid_(p) {
  var ref = str_(p.ref, 60), pk = phoneKey_(p.phone);
  if (!ref || !pk) return { ok: false, error: 'missing ref or phone' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var rows = readOrders_(), hit = 0;
    rows.forEach(function (r) {
      if (r.ref === ref && phoneKey_(r.phone) === pk) { r.paid = 'bit'; hit++; }
    });
    if (hit) writeTable_('Orders', rows);
    return { ok: true, marked: hit };
  } finally {
    lock.releaseLock();
  }
}

function history_(p) {
  var pk = phoneKey_(p.phone);
  var em = str_(p.email, 120).toLowerCase();
  if (pk.length < 9) throw new Error('טלפון לא תקין');
  var groups = {};
  var list = [];
  readOrders_().forEach(function (o) {
    if (phoneKey_(o.phone) !== pk) return;
    if (o.email && o.email.toLowerCase() !== em) return;
    var key = o.ref || o.id;
    if (!groups[key]) {
      // no: number to show (orders typed by the owner have none). open: not delivered yet. The note is left out on
      // purpose: without an email on the order, a phone number alone is enough to read this list.
      groups[key] = { ref: key, no: o.source === 'customer' ? o.ref : '', date: o.date, created: o.created, want: o.want,
        paid: true, open: false, items: [], total: 0 };
      list.push(groups[key]);
    }
    var t = lineTotal_(o.qty, o.price, o.pair);
    groups[key].items.push({ dessert: o.dessert, qty: o.qty, price: o.price, total: t });
    groups[key].total += t;
    if (o.paid !== 'bit') groups[key].paid = false;
    if (!o.batch) groups[key].open = true;
  });
  list.sort(function (a, b) { return String(b.created || b.date).localeCompare(String(a.created || a.date)); });
  return { ok: true, orders: list.slice(0, 50) };
}

function itemsTable_(lines) {
  var rows = lines.map(function (l) {
    return '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee">' + esc_(l.dessert) +
      '</td><td style="padding:6px 10px;border-bottom:1px solid #eee">' + l.qty +
      '</td><td style="padding:6px 10px;border-bottom:1px solid #eee">' + l.price + ' ₪' + (l.pair > 0 ? ' (2 ב-' + l.pair + ' ₪)' : '') +
      '</td><td style="padding:6px 10px;border-bottom:1px solid #eee"><b>' + l.total + ' ₪</b></td></tr>';
  }).join('');
  return '<table style="border-collapse:collapse;width:100%;text-align:right"><tr style="background:#F3E9E4">' +
    '<th style="padding:6px 10px">קינוח</th><th style="padding:6px 10px">כמות</th>' +
    '<th style="padding:6px 10px">מחיר</th><th style="padding:6px 10px">סה"כ</th></tr>' + rows + '</table>';
}

/** Customer confirmation mail design: the app colors, inline styles and tables only (mail apps ignore most other CSS). */
function customerMailHtml_(name, phone, email, ref, date, lines, total, want, note) {
  var when = String(date).replace(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}:\d{2}).*$/, '$3/$2/$1 $4');
  var cell = 'padding:11px 6px;border-bottom:1px solid #EBD7BC;font-size:15px;color:#3E2A1E;';
  var th = 'padding:9px 6px;font-size:13px;font-weight:600;color:#5C4030;background:#FBF1EC;';
  function title(t) {
    return '<div style="font-size:16px;font-weight:700;color:#B25E73;padding:0 0 6px;border-bottom:2px solid #D4B26A;margin-bottom:6px">' + t + '</div>';
  }
  function field(label, value) {
    return '<tr><td style="padding:6px 0;font-size:14px;color:#7A6250;width:96px">' + label +
      '</td><td style="padding:6px 0;font-size:16px;font-weight:600;color:#3E2A1E">' + value + '</td></tr>';
  }
  function ltr(v) { return '<span dir="ltr">' + esc_(v) + '</span>'; }
  var rows = lines.map(function (l) {
    return '<tr><td align="right" style="' + cell + 'font-weight:600">' + esc_(l.dessert) + '</td>' +
      '<td align="center" style="' + cell + '">' + l.qty + '</td>' +
      '<td align="center" style="' + cell + '">' + l.price + ' ₪' +
        (l.pair > 0 ? '<div style="font-size:12px;color:#B25E73">2 ב-' + l.pair + ' ₪</div>' : '') + '</td>' +
      '<td align="left" style="' + cell + 'font-weight:700;white-space:nowrap">' + l.total + ' ₪</td></tr>';
  }).join('');
  var tbl = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" dir="rtl" style="border-collapse:collapse">';
  return '<div dir="rtl" style="background:#F6E4DF;padding:20px 10px;font-family:Arial,Helvetica,sans-serif">' +
    '<table role="presentation" align="center" width="100%" cellpadding="0" cellspacing="0" border="0" dir="rtl" style="max-width:560px;margin:0 auto;background:#ffffff;border:1px solid #D4B26A;border-radius:14px;overflow:hidden;border-collapse:separate">' +
    '<tr><td align="center" style="background:#FBF1EC;padding:18px 16px 12px">' +
      '<img src="' + LOGO_URL + '" width="230" alt="דניאל אודיה - קינוחי פירות מעוצבים" style="display:block;width:230px;max-width:80%;height:auto;border:0;margin:0 auto;font-size:22px;font-weight:700;color:#5C4030"></td></tr>' +
    '<tr><td align="center" style="background:#B25E73;padding:14px 16px;color:#ffffff">' +
      '<div style="font-size:21px;font-weight:700">ההזמנה שלך התקבלה</div>' +
      '<div style="font-size:14px;margin-top:4px">שלום ' + esc_(name) + ', תודה שהזמנת!</div></td></tr>' +
    '<tr><td align="right" style="padding:20px 20px 6px">' + title('הפרטים שלך') + tbl +
      field('שם', esc_(name)) + field('טלפון', ltr(phone)) + field('אימייל', email ? ltr(email) : 'לא הוזן') + '</table></td></tr>' +
    '<tr><td align="right" style="padding:14px 20px 6px">' + title('פרטי ההזמנה') + tbl +
      field('מספר הזמנה', ltr(ref)) + field('תאריך', ltr(when)) +
      (want ? field('תאריך רצוי', ltr(dmy_(want))) : '') + (note ? field('הערה', esc_(note)) : '') + '</table></td></tr>' +
    '<tr><td style="padding:8px 20px 18px">' + tbl +
      '<tr><th align="right" style="' + th + '">קינוח</th><th align="center" style="' + th + '">כמות</th>' +
      '<th align="center" style="' + th + '">מחיר</th><th align="left" style="' + th + '">סה"כ</th></tr>' + rows + '</table></td></tr>' +
    '<tr><td style="background:#5C4030;padding:16px 20px">' + tbl +
      '<tr><td align="right" style="color:#EED9C5;font-size:16px">סה"כ הזמנה</td>' +
      '<td align="left" style="color:#ffffff;font-size:26px;font-weight:700;white-space:nowrap">' + total + ' ₪</td></tr></table></td></tr>' +
    '</table>' +
    '<div style="text-align:center;font-size:12px;color:#7A6250;padding-top:12px">מייל זה נשלח אוטומטית.</div></div>';
}

function sendConfirmation_(email, name, phone, ref, date, lines, total, want, note) {
  MailApp.sendEmail({
    to: email,
    subject: SHOP_NAME + ' - אישור הזמנה ' + ref,
    htmlBody: customerMailHtml_(name, phone, email, ref, date, lines, total, want, note),
    name: SHOP_NAME
  });
}

function ownerEmail_() {
  return String(PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL') || '').trim() ||
    Session.getEffectiveUser().getEmail();
}

/**
 * Orders 'mailed' column: 'pending' = owner mail not sent yet, a date = sent at that time (never sent again),
 * empty = no mail needed (orders typed by the owner, and orders from before this column existed).
 * Call only while holding the script lock, so the same order can not be mailed twice in parallel.
 */
function notifyOwnerOnce_(name, phone, email, ref, date, lines, total, want, note) {
  try {
    sendOwnerNotice_(name, phone, email, ref, date, lines, total, want, note);
    markMailed_(ref);
    return true;
  } catch (e) {
    console.error('owner notice failed for ' + ref + ': ' + e);
    return false;
  }
}

function markMailed_(ref) {
  var sh = ensureSheet_('Orders');
  var n = sh.getLastRow() - 1;
  if (n < 1) return;
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  var refs = sh.getRange(2, COLS.Orders.indexOf('ref') + 1, n, 1).getValues();
  var col = COLS.Orders.indexOf('mailed') + 1;
  refs.forEach(function (r, i) {
    if (String(r[0]) === ref) sh.getRange(i + 2, col).setNumberFormat('@').setValue(stamp);
  });
  SpreadsheetApp.flush();
}

/** Orders whose mail failed get another try on each admin sync, until it succeeds once. */
function retryOwnerMails_() {
  if (!NOTIFY_OWNER) return;
  var groups = {}, refs = [];
  readOrders_().forEach(function (o) {
    if (o.mailed !== 'pending') return;
    if (!groups[o.ref]) { groups[o.ref] = []; refs.push(o.ref); }
    groups[o.ref].push(o);
  });
  for (var i = 0; i < refs.length && i < 5; i++) {
    var rows = groups[refs[i]], f = rows[0], total = 0;
    var lines = rows.map(function (o) {
      var t = lineTotal_(o.qty, o.price, o.pair);
      total += t;
      return { dessert: o.dessert, qty: o.qty, price: o.price, pair: o.pair, total: t };
    });
    if (!notifyOwnerOnce_(f.customer, f.phone, f.email, f.ref, f.date, lines, total, f.want, f.note)) return;
  }
}

function sendOwnerNotice_(name, phone, email, ref, date, lines, total, want, note) {
  var when = String(date).replace(/^(\d{4})-(\d{2})-(\d{2})/, '$3/$2/$1');
  var html = '<div dir="rtl" style="font-family:Arial,sans-serif;max-width:560px">' +
    '<h2 style="color:#7A2336">הזמנה חדשה</h2>' +
    '<p><b>פרטי הלקוח</b><br>שם: ' + esc_(name) +
    '<br>טלפון: <span dir="ltr">' + esc_(phone) + '</span>' +
    '<br>אימייל: ' + (email ? '<span dir="ltr">' + esc_(email) + '</span>' : 'לא הוזן') + '</p>' +
    '<p><b>פרטי ההזמנה</b><br>מספר הזמנה: ' + esc_(ref) + '<br>תאריך: ' + esc_(when) +
    (want ? '<br><b>תאריך רצוי: ' + esc_(dmy_(want)) + '</b>' : '') +
    (note ? '<br><b>הערה: ' + esc_(note) + '</b>' : '') + '</p>' +
    itemsTable_(lines) +
    '<p style="font-size:18px"><b>סה"כ: ' + total + ' ₪</b></p></div>';
  var msg = { to: ownerEmail_(), subject: 'הזמנה חדשה מ-' + name + ' - ' + total + ' ₪ (' + ref + ')', htmlBody: html, name: SHOP_NAME };
  if (email) msg.replyTo = email;
  MailApp.sendEmail(msg);
}

// ---------- owner sync ----------
function state_() {
  return {
    desserts: readDesserts_(),
    customers: readCustomers_(),
    orders: readOrders_()
  };
}

/**
 * Dessert edits from the admin page: set = [{name, price?, pair?, off?, at?}], remove = [names].
 * Only the fields that were sent change. A field that was not sent keeps its saved value; pair: 0 removes the deal.
 */
function applyDessertOps_(ops) {
  var set = Array.isArray(ops.set) ? ops.set.slice(0, 300) : [];
  var remove = Array.isArray(ops.remove) ? ops.remove.map(String) : [];
  if (!set.length && !remove.length) return;
  var list = readDesserts_().filter(function (d) { return remove.indexOf(d.name) < 0; });
  set.forEach(function (x) {
    var n = str_(x && x.name, 100);
    if (!n) return;
    var d = list.filter(function (y) { return y.name === n; })[0];
    if (!d) {
      d = { name: n, price: 0, pair: 0 };
      list.splice(x.at === undefined ? list.length : num_(x.at), 0, d);
    }
    ['price', 'pair', 'off'].forEach(function (f) { if (x[f] !== undefined) d[f] = num_(x[f]); });
  });
  list.forEach(function (d) { d.off = d.off ? '1' : ''; });
  writeTable_('Desserts', list);
}

function sync_(p) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (p.dessertOps) applyDessertOps_(p.dessertOps);
    else if (Array.isArray(p.desserts)) {
      // Older admin pages send the whole list, without the columns they do not know: an empty deal price never
      // deletes a saved one (pages before v1.8.5), and a missing 'off' keeps what is in the sheet.
      var now = {};
      readDesserts_().forEach(function (d) { now[d.name] = d; });
      writeTable_('Desserts', p.desserts.slice(0, 300).map(function (d) {
        var n = str_(d.name, 100), was = now[n] || {};
        var off = d.off === undefined ? was.off : d.off;
        return { name: n, price: num_(d.price), pair: num_(d.pair) || was.pair || 0, off: off ? '1' : '' };
      }).filter(function (d) { return d.name; }));
    }
    if (Array.isArray(p.customers)) {
      writeTable_('Customers', p.customers.slice(0, 5000).map(function (c) {
        return { name: str_(c.name, 80), phone: str_(c.phone, 30), email: str_(c.email, 120).toLowerCase() };
      }).filter(function (c) { return c.name || c.phone; }));
    }
    var upsert = Array.isArray(p.upsert) ? p.upsert : [];
    var remove = Array.isArray(p.remove) ? p.remove : [];
    if (upsert.length || remove.length) {
      var rows = readOrders_();
      var idx = {};
      rows.forEach(function (r, i) { idx[r.id] = i; });
      upsert.forEach(function (o) {
        var r = cleanOrder_(o || {});
        if (!r.id) return;
        if (Object.prototype.hasOwnProperty.call(idx, r.id)) {
          var old = rows[idx[r.id]];
          r.created = old.created || r.created || new Date().toISOString();
          // only the server sets these, the admin page can not change them
          r.mailed = old.mailed; r.want = old.want; r.note = old.note; r.req = old.req;
          if (o.pair === undefined) r.pair = old.pair; // sent by a page that does not know the deal price
          rows[idx[r.id]] = r;
        } else {
          r.created = r.created || new Date().toISOString();
          idx[r.id] = rows.length;
          rows.push(r);
        }
      });
      var rm = {};
      remove.forEach(function (id) { rm[String(id)] = 1; });
      rows = rows.filter(function (r) { return !rm[r.id]; });
      writeTable_('Orders', rows);
    }
    ensureCustomersFromOrders_();
    retryOwnerMails_();
    return { ok: true, dessertOps: true, state: state_() };
  } finally {
    lock.releaseLock();
  }
}
