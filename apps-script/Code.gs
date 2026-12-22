// Pet Point - December 2026 incentive data collection (Google Apps Script, bound to the data sheet).
// Store managers send December totals for their store (self + helpers).
// Floating managers, vets and paravets send their own totals.
var TZ = 'Asia/Kolkata';
var STORES = ['Dwarka','Punjabi Bagh','Rajouri Garden','Model Town','Vasant Kunj','Rohini','Chandigarh','M3M'];

function doGet() { return HtmlService.createHtmlOutput('Pet Point December incentive data - server is running.'); }

function sh_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }

function employees_() {
  var v = sh_('Employees').getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    out.push({ id: String(v[i][0]).trim(), name: String(v[i][1]), store: String(v[i][2]), role: String(v[i][3]),
      status: String(v[i][4]), note: String(v[i][6] || '') });
  }
  return out;
}
function active_(e) { return e.status === 'Active' || e.status === 'Notice Period'; }
function floating_(e) { return e.store === 'Floating Pool'; }
function isManager_(e) { return e.role === 'Store Manager' || (/manager/i.test(e.note) && e.role === 'Head Groomer'); }
// Who may use the form: store managers, floating managers, vets, paravets
function eligible_(e) { return active_(e) && (isManager_(e) || e.role === 'Vet' || e.role === 'Paravet'); }

function itemsFor_(e) {
  var v = sh_('Items').getDataRange().getValues(), out = [];
  var roles = [e.role]; if (isManager_(e) && e.role !== 'Store Manager') roles.push('Store Manager');
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] && roles.indexOf(String(v[i][1])) >= 0)
      out.push({ code: String(v[i][0]), item: String(v[i][2]), type: String(v[i][3]) });
  }
  return out;
}

function getBootstrap() {
  return { stores: STORES, employees: employees_().filter(eligible_).map(function (e) { return { id: e.id, name: e.name, store: e.store, role: e.role }; }) };
}

function periodEnd_() {
  var v = sh_('Settings').getRange('B2').getValue();
  return v instanceof Date ? v : new Date(String(v || '2026-12-31') + 'T00:00:00');
}

// current approved totals: key empId|code|store -> qty
function totals_() {
  var v = sh_('Entries').getDataRange().getValues(), t = {};
  for (var i = 1; i < v.length; i++) if (v[i][10] === 'Approved') t[v[i][4] + '|' + v[i][7] + '|' + v[i][3]] = Number(v[i][9]);
  return t;
}

function people_(e, store) {
  var list = [e];
  if (isManager_(e) && !floating_(e)) {
    employees_().forEach(function (x) { if (x.id !== e.id && active_(x) && x.store === e.store && x.role === 'Store Helper') list.push(x); });
  }
  var t = totals_();
  return list.map(function (x) {
    return { id: x.id, name: x.name, role: x.role, items: itemsFor_(x).map(function (it) {
      return { code: it.code, item: it.item, type: it.type, qty: t[x.id + '|' + it.code + '|' + store] || 0 }; }) };
  });
}

function me_(id) {
  id = String(id || '').trim();
  var l = employees_();
  for (var i = 0; i < l.length; i++) if (l[i].id === id) {
    if (!eligible_(l[i])) throw new Error('This person does not send data in this form.');
    return l[i];
  }
  throw new Error('Employee not found.');
}

// Returns who the person can send data for, with current totals. Floating people choose the store.
function load(id, store) {
  var e = me_(id);
  var st = floating_(e) ? String(store || '') : e.store;
  if (floating_(e) && STORES.indexOf(st) < 0) return { me: { id: e.id, name: e.name, role: e.role, store: e.store, floating: true }, store: '', people: [] };
  return { me: { id: e.id, name: e.name, role: e.role, store: e.store, floating: floating_(e) }, store: st, people: people_(e, st) };
}

function submitTotals(id, store, data) {
  var e = me_(id);
  var st = floating_(e) ? String(store || '') : e.store;
  if (STORES.indexOf(st) < 0) throw new Error('Choose the store.');
  var allowed = {}; people_(e, st).forEach(function (p) { allowed[p.id] = p; });
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  var changed = 0;
  try {
    var s = sh_('Entries'), v = s.getDataRange().getValues(), now = new Date(), wd = periodEnd_(), add = [];
    var cur = {};  // key -> row numbers (1-based) of Approved rows
    for (var i = 1; i < v.length; i++) if (v[i][10] === 'Approved') {
      var k = v[i][4] + '|' + v[i][7] + '|' + v[i][3]; (cur[k] = cur[k] || []).push(i + 1);
    }
    (data || []).forEach(function (p) {
      var person = allowed[p.id]; if (!person) throw new Error('Not allowed for ' + p.id);
      var byCode = {}; person.items.forEach(function (it) { byCode[it.code] = it; });
      (p.items || []).forEach(function (r) {
        var it = byCode[r.code]; if (!it) throw new Error('Item not allowed: ' + r.code);
        var q = Number(r.qty) || 0;
        if (it.type === 'Count') { if (q < 0 || q % 1 !== 0 || q > 5000) throw new Error('Invalid number for ' + it.item); }
        else if (q < 0 || q > 100000000) throw new Error('Invalid amount for ' + it.item);
        var key = p.id + '|' + r.code + '|' + st, rows = cur[key] || [];
        var old = rows.length ? Number(v[rows[rows.length - 1] - 1][9]) : 0;
        if (q === old) return;
        rows.forEach(function (rn) { s.getRange(rn, 11).setValue('Replaced'); });
        if (q > 0) add.push(['L' + Utilities.getUuid().slice(0, 8).toUpperCase(), now, wd, st, person.id, person.name, person.role, r.code, it.item, q,
          'Approved', (person.id === e.id ? 'Self' : 'Manager ' + e.name + ' (' + e.id + ')'), now, '']);
        changed++;
      });
    });
    if (add.length) {
      var start = s.getLastRow() + 1;
      s.getRange(start, 1, add.length, 14).setValues(add);
      s.getRange(start, 3, add.length, 1).setNumberFormat('yyyy-mm-dd');
    }
  } finally { lock.releaseLock(); }
  return { changed: changed, time: Utilities.formatDate(new Date(), TZ, 'dd MMM yyyy, hh:mm a') };
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    var allowed = { getBootstrap: getBootstrap, load: load, submitTotals: submitTotals };
    if (!allowed[req.fn]) throw new Error('Unknown request.');
    out = { ok: true, data: allowed[req.fn].apply(null, req.args || []) };
  } catch (err) { out = { ok: false, error: String(err && err.message ? err.message : err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
