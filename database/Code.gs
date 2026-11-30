/**
 * Invitation card maker - database (Google Sheet + Apps Script).
 *
 * Setup (once): see "Shared database" in README.md. In short: make a Google Sheet,
 * Extensions > Apps Script, paste this file, Deploy > New deployment > Web app,
 * Execute as: Me, Who has access: Anyone. Put the web app URL in DB_URL in index.html.
 *
 * Sheets (made automatically):
 *   Sends  - one row for every card saved, sent or shared, from every device. Never edited by the script.
 *   Guests - one row per guest, rebuilt from Sends after every upload (first/last sent, times, who sent it).
 *
 * POST (from the page): {"rows":[{id, at, name, admits, how, by, device, times}]}
 *   Rows whose id is already in Sends are skipped, so a retry never adds a card twice.
 * GET: {"ok":true, "guests":N, "people":N} - totals only; guest names are never sent out.
 */

var SENDS = 'Sends', GUESTS = 'Guests';
var SEND_HEAD = ['ID', 'Time sent', 'Guest name', 'Admits', 'How', 'Sent by', 'Device', 'Times', 'Received'];
var GUEST_HEAD = ['Guest name', 'Admits', 'First sent', 'Last sent', 'Times sent', 'How (last)', 'Sent by (last)', 'Sent by (all)'];
var MAX_ROWS = 1000;  // per upload

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var rows = Array.isArray(body.rows) ? body.rows.slice(0, MAX_ROWS) : [];
    lock.waitLock(30000);
    var sh = sheet_(SENDS, SEND_HEAD);
    var seen = {};
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { seen[r[0]] = true; });
    }
    var now = new Date(), add = [], ids = [];
    rows.forEach(function (r) {
      var id = text_(r && r.id, 100);
      if (!id) return;
      ids.push(id);  // known ids are reported back as stored, so the page can drop them from its queue
      var name = text_(r.name, 200);
      if (seen[id] || !name) return;
      seen[id] = true;
      var at = new Date(r.at);
      add.push([id, isNaN(at) ? now : at, cell_(name), text_(r.admits, 6).replace(/\D+/g, ''), cell_(text_(r.how, 60)),
        cell_(text_(r.by, 100)), text_(r.device, 40), Math.max(1, Math.min(9999, parseInt(r.times, 10) || 1)), now]);
    });
    if (add.length) {
      sh.getRange(sh.getLastRow() + 1, 1, add.length, SEND_HEAD.length).setValues(add);
      rebuildGuests_();
    }
    return json_({ok: true, added: add.length, stored: ids, totals: totals_()});
  } catch (err) {
    return json_({ok: false, error: String(err)});
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  try { var t = totals_(); t.ok = true; return json_(t); }
  catch (err) { return json_({ok: false, error: String(err)}); }
}

// Run this from the editor (select rebuildGuests, press Run) after editing the Sends sheet by hand.
function rebuildGuests() { rebuildGuests_(); }

function rebuildGuests_() {
  var sh = sheet_(SENDS, SEND_HEAD), g = sheet_(GUESTS, GUEST_HEAD);
  var data = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, SEND_HEAD.length).getValues() : [];
  data.sort(function (a, b) { return time_(a[1]) - time_(b[1]); });
  var by = {}, order = [];
  data.forEach(function (r) {
    var name = String(r[2]).replace(/^'/, ''), key = name.replace(/\s+/g, ' ').trim().toLowerCase();
    if (!key) return;
    var who = String(r[5]).replace(/^'/, ''), x = by[key];
    if (!x) { x = by[key] = {name: name, admits: '', first: r[1], last: r[1], times: 0, how: '', by: '', all: []}; order.push(key); }
    x.name = name; x.last = r[1]; x.times += Number(r[7]) || 1;
    if (String(r[3])) x.admits = String(r[3]);
    x.how = String(r[4]).replace(/^'/, '');
    if (who) { x.by = who; if (x.all.indexOf(who) < 0) x.all.push(who); }
  });
  var out = order.map(function (k) { var x = by[k]; return [cell_(x.name), x.admits, x.first, x.last, x.times, cell_(x.how), cell_(x.by), cell_(x.all.join(', '))]; });
  out.sort(function (a, b) { return time_(b[3]) - time_(a[3]); });
  if (g.getLastRow() > 1) g.getRange(2, 1, g.getLastRow() - 1, GUEST_HEAD.length).clearContent();
  if (out.length) g.getRange(2, 1, out.length, GUEST_HEAD.length).setValues(out);
  g.getRange('C:D').setNumberFormat('yyyy-mm-dd hh:mm');
}

function totals_() {
  var g = sheet_(GUESTS, GUEST_HEAD), n = g.getLastRow() - 1;
  if (n < 1) return {guests: 0, people: 0};
  var people = g.getRange(2, 2, n, 1).getValues().reduce(function (s, r) { return s + (parseInt(r[0], 10) || 0); }, 0);
  return {guests: n, people: people};
}

function sheet_(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (name === SENDS) { sh.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm:ss'); sh.getRange('I:I').setNumberFormat('yyyy-mm-dd hh:mm:ss'); }
  }
  return sh;
}
function text_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]+/g, ' ').trim().slice(0, max); }
// Keeps the sheet from reading a guest name such as "=..." as a formula.
function cell_(v) { v = String(v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function time_(v) { var d = v instanceof Date ? v : new Date(v); return isNaN(d) ? 0 : d.getTime(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
