// Pet Point Incentive Log - Google Apps Script web app (bound to the "Pet Point Incentive Data" sheet)
var TZ = 'Asia/Kolkata';
var STORES = ['Dwarka','Punjabi Bagh','Rajouri Garden','Model Town','Vasant Kunj','Rohini','Chandigarh','M3M','Floating Pool'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Pet Point Incentive Log')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOW_ALL);
}

function sh_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function employees_() {
  var v = sh_('Employees').getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    out.push({ id: String(v[i][0]).trim(), name: String(v[i][1]), store: String(v[i][2]), role: String(v[i][3]),
      status: String(v[i][4]), pin: String(v[i][5]).trim(), note: String(v[i][6] || '') });
  }
  return out;
}

function isActive_(e) { return e.status === 'Active' || e.status === 'Notice Period'; }
function isManager_(e) { return e.role === 'Store Manager' || (/manager/i.test(e.note) && e.role === 'Head Groomer'); }

function auth_(id, pin) {
  id = String(id || '').trim(); pin = String(pin || '').trim();
  var list = employees_();
  for (var i = 0; i < list.length; i++) {
    var e = list[i];
    if (e.id === id) {
      if (!isActive_(e)) throw new Error('This ID is not active.');
      // December: no PIN required (login by store + name only)
      return e;
    }
  }
  throw new Error('Employee not found.');
}

function itemsFor_(e) {
  var v = sh_('Items').getDataRange().getValues(), out = [];
  var roles = [e.role]; if (isManager_(e) && e.role !== 'Store Manager') roles.push('Store Manager');
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] && roles.indexOf(String(v[i][1])) >= 0)
      out.push({ code: String(v[i][0]), item: String(v[i][2]), type: String(v[i][3]), unit: String(v[i][6]) });
  }
  return out;
}

function getBootstrap() {
  var list = employees_().filter(isActive_).map(function (e) { return { id: e.id, name: e.name, store: e.store, role: e.role }; });
  return { stores: STORES, employees: list };
}

function login(id, pin) {
  var e = auth_(id, pin);
  return { id: e.id, name: e.name, store: e.store, role: e.role, floating: e.store === 'Floating Pool',
    canApprove: isManager_(e), items: itemsFor_(e), minDate: minDate_() };
}

function minDate_() {
  var v = sh_('Settings').getRange('B1').getValue();
  return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '2026-12-01');
}

function fmtDate_(d) { return Utilities.formatDate(new Date(d), TZ, 'yyyy-MM-dd'); }

function submitEntries(id, pin, dateStr, storeWorked, rows) {
  var e = auth_(id, pin);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(dateStr))) throw new Error('Choose a date.');
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var min = minDate_();
  if (dateStr > today) throw new Error('Future dates are not allowed.');
  if (dateStr < min) throw new Error('You can log only from ' + min + ' (start of the payout month).');
  var store = e.store === 'Floating Pool' ? String(storeWorked || '') : e.store;
  if (STORES.indexOf(store) < 0 || store === 'Floating Pool') throw new Error('Choose the store you worked at.');
  var allowed = {}; itemsFor_(e).forEach(function (it) { allowed[it.code] = it; });
  var out = [], now = new Date(), parts = dateStr.split('-');
  var wd = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  (rows || []).forEach(function (r) {
    var it = allowed[r.code]; if (!it) throw new Error('Item not allowed: ' + r.code);
    var q = Number(r.qty); if (!q) return;
    if (it.type === 'Count') { if (q < 0 || q % 1 !== 0 || q > 500) throw new Error('Invalid number for ' + it.item); }
    else if (q < 0 || q > 1000000) throw new Error('Invalid amount for ' + it.item);
    out.push(['L' + Utilities.getUuid().slice(0, 8).toUpperCase(), now, wd, store, e.id, e.name, e.role, it.code, it.item, q, 'Pending', '', '', '']);
  });
  if (!out.length) throw new Error('Enter at least one number.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var s = sh_('Entries'); var start = s.getLastRow() + 1;
    s.getRange(start, 1, out.length, 14).setValues(out);
    s.getRange(start, 3, out.length, 1).setNumberFormat('yyyy-mm-dd');
  } finally { lock.releaseLock(); }
  return { saved: out.length };
}

function entryRow_(r) {
  return { id: r[0], date: fmtDate_(r[2]), store: r[3], empId: r[4], name: r[5], item: r[8], qty: r[9], status: r[10], by: r[11] };
}

function myEntries(id, pin) {
  var e = auth_(id, pin);
  var v = sh_('Entries').getDataRange().getValues(), out = [];
  for (var i = v.length - 1; i >= 1 && out.length < 300; i--) {
    if (String(v[i][4]) === e.id) out.push(entryRow_(v[i]));
  }
  return out;
}

function storeFor_(e, store) {
  if (!isManager_(e)) throw new Error('Managers only.');
  if (e.store === 'Floating Pool') { if (STORES.indexOf(store) < 0 || store === 'Floating Pool') throw new Error('Choose a store.'); return store; }
  return e.store;
}

function pending(id, pin, store) {
  var e = auth_(id, pin); var st = storeFor_(e, store);
  var v = sh_('Entries').getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i][10] === 'Pending' && v[i][3] === st) out.push(entryRow_(v[i]));
  }
  return { store: st, entries: out };
}

function decide(id, pin, entryIds, action, store) {
  var e = auth_(id, pin); var st = storeFor_(e, store);
  if (action !== 'Approved' && action !== 'Rejected') throw new Error('Bad action.');
  var want = {}; (entryIds || []).forEach(function (x) { want[x] = true; });
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  var n = 0;
  try {
    var s = sh_('Entries'), v = s.getDataRange().getValues(), now = new Date();
    for (var i = 1; i < v.length; i++) {
      if (want[v[i][0]] && v[i][10] === 'Pending' && v[i][3] === st) {
        s.getRange(i + 1, 11, 1, 3).setValues([[action, e.name + ' (' + e.id + ')', now]]); n++;
      }
    }
  } finally { lock.releaseLock(); }
  return { updated: n };
}

// ---- JSON API used by the installable web app (GitHub Pages) ----
// The browser sends POST with Content-Type text/plain: {"fn":"login","args":["E001","1234"]}
function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    var allowed = { getBootstrap: getBootstrap, login: login, submitEntries: submitEntries, myEntries: myEntries, pending: pending, decide: decide };
    if (!allowed[req.fn]) throw new Error('Unknown request.');
    out = { ok: true, data: allowed[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
