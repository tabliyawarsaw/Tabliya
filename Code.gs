/**
 * Tabliya – Backend (Google Apps Script + Google Sheets + Drive)
 * 1) Edit ADMIN_PASSWORD below  2) Run setup() once  3) Deploy as Web app
 * After setup() succeeds, DELETE the password text from this file.
 */
const ADMIN_USERNAME = 'admin';
const ADMIN_NAME = 'Admin';
const ADMIN_PASSWORD = 'CHANGE_ME';

const SHEETS = {
  Users:       ['username', 'name', 'role', 'hash', 'salt', 'lang', 'active', 'sharePct'],
  Settings:    ['key', 'value'],
  Orders:      ['id', 'date', 'channel', 'type', 'payMethod', 'total', 'vatAmount', 'commissionPct', 'commissionAmount', 'net', 'itemsText', 'items', 'createdBy', 'createdAt'],
  Expenses:    ['id', 'date', 'category', 'amount', 'payMethod', 'note', 'fileId', 'createdBy', 'createdAt'],
  Withdrawals: ['id', 'date', 'person', 'empId', 'type', 'amount', 'note', 'createdBy', 'createdAt'],
  Employees:   ['id', 'name', 'monthly', 'start', 'end', 'active', 'createdAt'],
  Menu:        ['id', 'ar', 'en', 'pl', 'store', 'app', 'opts', 'kind', 'active'],
  Messages:    ['id', 'date', 'from', 'text', 'createdBy', 'createdAt']
};
const WRITABLE = ['Orders', 'Expenses', 'Withdrawals', 'Messages', 'Employees', 'Menu']; // admin add/update/delete
const DEFAULT_SETTINGS = {
  comm_uber: 30, comm_bolt: 30, comm_pyszne: 30, eur_rate: 4.25,
  salary: 5000, salary_start: '2026-12', vat_on: 1, vat_food: 8, vat_drink: 23
};

/* ---------- One-time setup ---------- */
function setup() {
  if (ADMIN_PASSWORD === 'CHANGE_ME') throw new Error('Edit ADMIN_PASSWORD first.');
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(function (n) {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (s.getLastRow() === 0) { s.appendRow(SHEETS[n]); s.setFrozenRows(1); }
    if (n === 'Users') s.getRange(1, 1, 500, SHEETS[n].length).setNumberFormat('@');
    else if (n === 'Settings') s.getRange('B:B').setNumberFormat('@');
    else s.getRange('B:B').setNumberFormat('@'); // dates stay plain text
  });
  const st = ss.getSheetByName('Settings');
  if (st.getLastRow() < 2) Object.keys(DEFAULT_SETTINGS).forEach(function (k) { st.appendRow([k, String(DEFAULT_SETTINGS[k])]); });
  const us = ss.getSheetByName('Users');
  if (us.getLastRow() < 2) {
    const salt = Utilities.getUuid();
    us.appendRow([ADMIN_USERNAME, ADMIN_NAME, 'admin', hash_(ADMIN_PASSWORD, salt), salt, 'ar', 'yes', '']);
  }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER_ID')) props.setProperty('FOLDER_ID', DriveApp.createFolder('Tabliya Invoices').getId());
  Logger.log('Setup done. Now delete the password from ADMIN_PASSWORD.');
}

/* ---------- Web app entry points ---------- */
function doGet() { return out_({ ok: true, app: 'Tabliya API' }); }

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'login') return out_(login_(b));
    const me = auth_(b.token);
    if (!me) return out_({ ok: false, error: 'auth' });
    const admin = me.role === 'admin';
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      switch (b.action) {
        case 'load': return out_(load_(me));
        case 'message':
          return out_(add_('Messages', { date: today_(), from: me.name, text: str_(b.text).slice(0, 1000) }, me));
        case 'getFile': return out_(getFile_(b.fileId));
      }
      if (me.role === 'staff' && b.action === 'add' && ['Orders', 'Expenses'].indexOf(b.sheet) >= 0) {
        b.row = b.row || {}; b.row.date = today_();
        return out_(add_(b.sheet, b.row, me));
      }
      if (me.role === 'staff' && b.action === 'uploadInvoice') return out_(upload_(b.file || {}));
      if (!admin) return out_({ ok: false, error: 'forbidden' });
      switch (b.action) {
        case 'add': return out_(add_(sheet_(b.sheet), b.row || {}, me));
        case 'update': return out_(update_(sheet_(b.sheet), b.id, b.fields || {}));
        case 'delete': return out_(delete_(sheet_(b.sheet), b.id));
        case 'saveSettings': return out_(saveSettings_(b.settings || {}));
        case 'addUser': return out_(addUser_(b));
        case 'setPassword': return out_(setPassword_(b));
        case 'setActive': return out_(setActive_(b, me));
        case 'uploadInvoice': return out_(upload_(b.file || {}));
      }
      return out_({ ok: false, error: 'unknown action' });
    } finally { lock.releaseLock(); }
  } catch (x) { return out_({ ok: false, error: String(x) }); }
}

/* ---------- Auth ---------- */
function login_(b) {
  const name = String(b.username || '').toLowerCase().trim();
  const cache = CacheService.getScriptCache(), k = 'fail_' + name;
  if (Number(cache.get(k)) >= 5) return { ok: false, error: 'locked' };
  const u = rows_('Users').filter(function (r) { return String(r.username).toLowerCase() === name && r.active === 'yes'; })[0];
  if (!u || hash_(String(b.password || ''), u.salt) !== u.hash) {
    cache.put(k, String((Number(cache.get(k)) || 0) + 1), 600);
    return { ok: false, error: 'bad' };
  }
  cache.remove(k);
  const token = Utilities.getUuid() + Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('t_' + token, JSON.stringify({ u: u.username, exp: Date.now() + 30 * 864e5 }));
  return { ok: true, token: token, me: pub_(u) };
}

function auth_(token) {
  if (!token) return null;
  const p = PropertiesService.getScriptProperties(), raw = p.getProperty('t_' + token);
  if (!raw) return null;
  const t = JSON.parse(raw);
  if (t.exp < Date.now()) { p.deleteProperty('t_' + token); return null; }
  const u = rows_('Users').filter(function (r) { return r.username === t.u && r.active === 'yes'; })[0];
  return u ? pub_(u) : null;
}

function hash_(pw, salt) {
  var h = salt + pw;
  for (var i = 0; i < 2000; i++) {
    h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt)
      .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
  }
  return h;
}
function pub_(u) { return { username: u.username, name: u.name, role: u.role, lang: u.lang, sharePct: u.sharePct, active: u.active }; }

/* ---------- Data ---------- */
function load_(me) {
  const st = settings_(), t = today_(), role = me.role, all = role !== 'staff';
  const mine = function (r) { return r.createdBy === me.username && String(r.date) === t; };
  if (!all) { delete st.salary; delete st.salary_start; }
  const msgs = rows_('Messages');
  return {
    ok: true, me: me, settings: st,
    orders: all ? rows_('Orders') : rows_('Orders').filter(mine),
    expenses: all ? rows_('Expenses') : rows_('Expenses').filter(mine),
    withdrawals: all ? rows_('Withdrawals') : [],
    messages: role === 'admin' ? msgs : msgs.filter(function (m) { return m.createdBy === me.username; }),
    employees: all ? rows_('Employees') : [], menu: rows_('Menu'),
    users: role === 'admin' ? rows_('Users').map(pub_) : []
  };
}

function add_(name, row, me) {
  row.id = name === 'Menu' ? nextId_(name) : Utilities.getUuid(); row.createdBy = me.username; row.createdAt = new Date().toISOString();
  if (!row.date) row.date = today_();
  if (row.items && typeof row.items !== 'string') row.items = JSON.stringify(row.items);
  getSheet_(name).appendRow(SHEETS[name].map(function (h) { return clean_(row[h]); }));
  return { ok: true, id: row.id };
}

function update_(name, id, fields) {
  const s = getSheet_(name), r = findRow_(s, id);
  if (!r) return { ok: false, error: 'not found' };
  if (fields.items && typeof fields.items !== 'string') fields.items = JSON.stringify(fields.items);
  SHEETS[name].forEach(function (h, i) {
    if (h !== 'id' && h !== 'createdBy' && h !== 'createdAt' && fields[h] !== undefined) s.getRange(r, i + 1).setValue(clean_(fields[h]));
  });
  return { ok: true };
}

function delete_(name, id) {
  const s = getSheet_(name), r = findRow_(s, id);
  if (!r) return { ok: false, error: 'not found' };
  s.deleteRow(r);
  return { ok: true };
}

function saveSettings_(obj) {
  const s = getSheet_('Settings'), keys = s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 1).getValues().map(function (r) { return r[0]; });
  Object.keys(obj).forEach(function (k) {
    const i = keys.indexOf(k);
    if (i >= 0) s.getRange(i + 2, 2).setValue(String(obj[k])); else s.appendRow([k, String(obj[k])]);
  });
  return { ok: true };
}

/* ---------- Users ---------- */
function addUser_(b) {
  const uname = String(b.username || '').toLowerCase().trim();
  if (!uname || !b.password || String(b.password).length < 6) return { ok: false, error: 'username and password (6+) required' };
  if (rows_('Users').some(function (r) { return String(r.username).toLowerCase() === uname; })) return { ok: false, error: 'exists' };
  const salt = Utilities.getUuid();
  getSheet_('Users').appendRow([uname, clean_(b.name || uname), ['admin', 'staff'].indexOf(b.role) >= 0 ? b.role : 'partner', hash_(String(b.password), salt), salt, b.lang || 'ar', 'yes', b.sharePct || '']);
  return { ok: true };
}

function setPassword_(b) {
  const s = getSheet_('Users'), r = findRow_(s, b.username);
  if (!r || !b.password || String(b.password).length < 6) return { ok: false, error: 'invalid' };
  const salt = Utilities.getUuid();
  s.getRange(r, 4, 1, 2).setValues([[hash_(String(b.password), salt), salt]]);
  return { ok: true };
}

function setActive_(b, me) {
  const s = getSheet_('Users'), r = findRow_(s, b.username);
  if (!r || b.username === me.username) return { ok: false, error: 'invalid' };
  s.getRange(r, 7).setValue(b.active === 'yes' ? 'yes' : 'no');
  return { ok: true };
}

/** Run ONCE after updating: clears test data in Orders & Expenses and applies new headers. */
function resetHeaders() {
  ['Orders', 'Expenses'].forEach(function (n) {
    const s = getSheet_(n);
    s.clearContents();
    s.appendRow(SHEETS[n]);
    s.setFrozenRows(1);
    s.getRange('B:B').setNumberFormat('@');
  });
}

/* ---------- Invoice photos (Google Drive) ---------- */
function upload_(f) {
  if (!f.data) return { ok: false, error: 'no data' };
  if (f.data.length > 6000000) return { ok: false, error: 'file too large' };
  const folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(f.data), f.mime || 'image/jpeg', (today_() + '_' + (f.name || 'invoice')).replace(/[^\w.\-]/g, '_')));
  return { ok: true, fileId: file.getId() };
}

function getFile_(id) {
  const fid = PropertiesService.getScriptProperties().getProperty('FOLDER_ID'), file = DriveApp.getFileById(id), ps = file.getParents();
  if (!ps.hasNext() || ps.next().getId() !== fid) return { ok: false, error: 'forbidden' };
  return { ok: true, mime: file.getMimeType(), data: Utilities.base64Encode(file.getBlob().getBytes()) };
}


const MENU_SEED = [
  [0, 'كشري وسط', 'Koshary Medium', 'Koshary Średnie', 33, 44, '', 'f'], [1, 'كشري كبير', 'Koshary Large', 'Koshary Duże', 39, 52, '', 'f'],
  [2, 'مكرونة لحم', 'Pasta Beef', 'Makaron wołowina', 37, 49, '', 'f'], [3, 'مكرونة دجاج', 'Pasta Chicken', 'Makaron kurczak', 33, 44, '', 'f'],
  [4, 'مكرونة كبدة', 'Pasta Liver', 'Makaron wątróbka', 37, 48, '', 'f'], [5, 'مكرونة سجق', 'Pasta Sojok', 'Makaron sojok', 35, 47, '', 'f'],
  [6, 'مكرونة جمبري', 'Pasta Shrimp', 'Makaron krewetki', 40, 53, '', 'f'], [7, 'مكرونة بشاميل', 'Béchamel Pasta', 'Makaron beszamel', 25, 29, '', 'f'],
  [8, 'حواوشي', 'Hawawshi', 'Hawawshi', 25, 33, 'h', 'f'], [9, 'أرز باللبن', 'Rice Pudding', 'Ryż na mleku', 15, 20, '', 'f'],
  [10, 'شاي مصري', 'Egyptian Tea', 'Herbata', 5, 7, '', 'd'], [11, 'مشروب غازي', 'Soft Drink', 'Napój gazowany', 8, 11, 's', 'd'],
  [12, 'كركديه', 'Karkade', 'Karkade', 10, 14, '', 'd'], [13, 'ليمونادة نعناع', 'Mint Lemonade', 'Lemoniada z miętą', 12, 16, '', 'd'],
  [14, 'مياه معدنية', 'Mineral Water', 'Woda mineralna', 5, 7, 'w', 'd'], [15, 'بطاطس', 'Fries', 'Frytki', 12, 16, '', 'f'],
  [16, 'خبز مقرمش', 'Fried Bread', 'Chrupiące pieczywo', 4, 5.28, '', 'f'], [17, 'بصل زيادة', 'Extra Onion', 'Cebula', 4, 5.5, '', 'f'],
  [18, 'صلصة طماطم', 'Tomato Sauce', 'Sos pomidorowy', 8, 11, '', 'f'], [19, 'شطة', 'Shatta', 'Shatta', 3, 4, '', 'f'],
  [20, 'دقة ثوم', 'Garlic Dakka', 'Dakka', 3, 4, '', 'f']
];

/** Run ONCE after updating the code: adds Employees + Menu sheets and new Withdrawals columns. */
function upgrade() {
  const ss = SpreadsheetApp.getActive();
  ['Employees', 'Menu'].forEach(function (n) {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (s.getLastRow() === 0) { s.appendRow(SHEETS[n]); s.setFrozenRows(1); }
  });
  const e = getSheet_('Employees');
  e.getRange('D:E').setNumberFormat('@');
  if (e.getLastRow() < 2) e.appendRow([Utilities.getUuid(), 'Hossam', 5000, '2026-12-01', '', 'yes', new Date().toISOString()]);
  const m = getSheet_('Menu');
  if (m.getLastRow() < 2) MENU_SEED.forEach(function (r) { m.appendRow(r.concat(['yes'])); });
  const w = getSheet_('Withdrawals');
  w.clearContents(); w.appendRow(SHEETS.Withdrawals); w.setFrozenRows(1); w.getRange('B:B').setNumberFormat('@');
}
function nextId_(name) {
  var mx = -1;
  rows_(name).forEach(function (r) { mx = Math.max(mx, Number(r.id)); });
  return mx + 1;
}

/* ---------- Helpers ---------- */
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function today_() { return Utilities.formatDate(new Date(), 'Europe/Warsaw', 'yyyy-MM-dd'); }
function str_(s) { return String(s === undefined ? '' : s); }
function clean_(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? ' ' + v : (v === undefined || v === null ? '' : v); }
function sheet_(n) { if (WRITABLE.indexOf(n) < 0) throw new Error('bad sheet'); return n; }
function getSheet_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function rows_(n) {
  const s = getSheet_(n), v = s.getDataRange().getValues(), h = v.shift();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) { const o = {}; h.forEach(function (k, i) { o[k] = r[i]; }); return o; });
}
function findRow_(s, id) {
  const col = s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 1).getValues();
  for (var i = 0; i < col.length; i++) if (String(col[i][0]) === String(id)) return i + 2;
  return 0;
}
function settings_() { const o = {}; rows_('Settings').forEach(function (r) { o[r.key] = r.value; }); return o; }
