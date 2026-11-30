/**
 * Invitation card maker - database (Google Sheet + Apps Script).
 *
 * Setup (once): see "Shared database" in README.md. In short: make a Google Sheet,
 * Extensions > Apps Script, paste this file, Deploy > New deployment > Web app,
 * Execute as: Me, Who has access: Anyone. Put the web app URL in DB_URL in index.html.
 *
 * Sheets (made automatically):
 *   Sends  - one row for every card saved, sent or shared, from every device, and one row for every name
 *            in a guest list when the list is opened (How = "Loaded, not sent"). Never edited by the script.
 *   Guests - one row per guest whose card was sent, rebuilt from Sends after every upload.
 *   Not sent yet - names from opened guest lists that have no card sent yet, rebuilt the same way.
 *   Deleted - guests the admin deleted, and when. An uploaded card made before that time is not added back.
 *
 * POST (from the page): {"rows":[{id, at, name, admits, how, by, device, times}]}
 *   Rows whose id is already in Sends are skipped, so a retry never adds a card twice.
 * POST {"action":"delete", "pin":"...", "names":["..."]} (admin, from the page): removes every row in Sends
 *   for those guests and rebuilds Guests. Needs the admin passphrase; three wrong tries lock it for a minute.
 * POST {"action":"check", "pin":"..."} (admin): {ok:true} when the passphrase is right.
 * POST {"action":"list", "pin":"..."} (admin): {ok, sent:[{name, admits}], notSent:[{name, admits}]}.
 *   The passphrase is set in the Sheet with Invitations (admin) > Set admin passphrase.
 * GET: {"ok":true, "guests":N, "people":N} - totals only; guest names are never sent out.
 */

var SENDS = 'Sends', GUESTS = 'Guests', NOT_SENT = 'Not sent yet', LOADED = 'Loaded, not sent';
var NOT_SENT_HEAD = ['Guest name', 'Admits', 'First loaded', 'Last loaded', 'Loaded by'];
var DELETED = 'Deleted', DELETED_HEAD = ['Guest name', 'Deleted at'];
var SEND_HEAD = ['ID', 'Time sent', 'Guest name', 'Admits', 'How', 'Sent by', 'Device', 'Times', 'Received'];
var GUEST_HEAD = ['Guest name', 'Admits', 'First sent', 'Last sent', 'Times sent', 'How (last)', 'Sent by (last)', 'Sent by (all)'];
var MAX_ROWS = 1000;  // per upload

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'delete') { lock.waitLock(30000); return json_(deleteGuests_(body)); }
    if (body.action === 'check') {
      lock.waitLock(30000);
      var p = PropertiesService.getScriptProperties();
      return json_(pinOk_(p, String(body.pin || '')) ? {ok: true} : {ok: false, error: pinError_(p)});
    }
    if (body.action === 'list') { lock.waitLock(30000); return json_(listGuests_(body)); }
    var rows = Array.isArray(body.rows) ? body.rows.slice(0, MAX_ROWS) : [];
    lock.waitLock(30000);
    var sh = sheet_(SENDS, SEND_HEAD);
    var seen = {};
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { seen[r[0]] = true; });
    }
    var deletedAt = {}, dsh = sheet_(DELETED, DELETED_HEAD);
    if (dsh.getLastRow() > 1) {
      dsh.getRange(2, 1, dsh.getLastRow() - 1, 2).getValues().forEach(function (r) {
        var k = key_(r[0]), t = time_(r[1]);
        if (k && t > (deletedAt[k] || 0)) deletedAt[k] = t;
      });
    }
    var now = new Date(), add = [], ids = [];
    rows.forEach(function (r) {
      var id = text_(r && r.id, 100);
      if (!id) return;
      ids.push(id);  // known ids are reported back as stored, so the page can drop them from its queue
      var name = text_(r.name, 200);
      if (seen[id] || !name) return;
      // A card made before its guest was deleted is not added back. A new card sent later is.
      var made = time_(r.at);
      if (deletedAt[key_(name)] && made && made <= deletedAt[key_(name)]) return;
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

function deleteGuests_(body) {
  var props = PropertiesService.getScriptProperties();
  if (!pinOk_(props, String(body.pin || ''))) {
    return {ok: false, error: pinError_(props)};
  }
  var keys = {};
  (Array.isArray(body.names) ? body.names : []).forEach(function (n) { var k = key_(text_(n, 200)); if (k) keys[k] = true; });
  var sh = sheet_(SENDS, SEND_HEAD), n = sh.getLastRow() - 1, deleted = 0;
  if (n > 0) {
    var data = sh.getRange(2, 1, n, SEND_HEAD.length).getValues();
    var keep = data.filter(function (r) { return !keys[key_(r[2])]; });
    deleted = data.length - keep.length;
    if (deleted) {
      // Text read back from the sheet loses its leading ' so it is added again before writing.
      keep.forEach(function (r) { r[2] = cell_(r[2]); r[4] = cell_(r[4]); r[5] = cell_(r[5]); });
      sh.getRange(2, 1, n, SEND_HEAD.length).clearContent();
      if (keep.length) sh.getRange(2, 1, keep.length, SEND_HEAD.length).setValues(keep);
      rebuildGuests_();
    }
  }
  var del = sheet_(DELETED, DELETED_HEAD), when = new Date();
  var gone = Object.keys(keys).map(function (k) { return [cell_(k), when]; });
  if (gone.length) del.getRange(del.getLastRow() + 1, 1, gone.length, 2).setValues(gone);
  return {ok: true, deleted: deleted, totals: totals_()};
}

// Admin only: every guest name in Guests and Not sent yet, so the page can offer them for deletion.
function listGuests_(body) {
  var props = PropertiesService.getScriptProperties();
  if (!pinOk_(props, String(body.pin || ''))) return {ok: false, error: pinError_(props)};
  function read(name, head) {
    var sh = sheet_(name, head), n = sh.getLastRow() - 1;
    if (n < 1) return [];
    return sh.getRange(2, 1, n, 2).getValues().map(function (r) {
      return {name: String(r[0]).replace(/^'/, ''), admits: String(r[1])};
    });
  }
  return {ok: true, sent: read(GUESTS, GUEST_HEAD), notSent: read(NOT_SENT, NOT_SENT_HEAD)};
}

// Checks the admin passphrase against Script Properties. No passphrase set = admin actions are off.
function pinOk_(props, pin) {
  var hash = props.getProperty('adminPassHash'), salt = props.getProperty('adminPassSalt');
  if (!hash || !salt) return false;
  if (Date.now() < Number(props.getProperty('pinLockedUntil') || 0)) return false;
  if (sha256_(salt + String(pin).trim()) === hash) { props.setProperty('pinTries', '0'); return true; }
  var tries = Number(props.getProperty('pinTries') || 0) + 1;
  if (tries >= 3) { props.setProperty('pinLockedUntil', String(Date.now() + 60000)); tries = 0; }
  props.setProperty('pinTries', String(tries));
  return false;
}
function pinError_(props) {
  if (!props.getProperty('adminPassHash')) return 'not-set';
  return Date.now() < Number(props.getProperty('pinLockedUntil') || 0) ? 'locked' : 'pin';
}
function key_(name) { return String(name).replace(/^'/, '').replace(/\s+/g, ' ').trim().toLowerCase(); }

function doGet() {
  try { var t = totals_(); t.ok = true; return json_(t); }
  catch (err) { return json_({ok: false, error: String(err)}); }
}

// Run this from the editor (select rebuildGuests, press Run) after editing the Sends sheet by hand.
function rebuildGuests() { rebuildGuests_(); }

// Admin menu: "Invitations (admin)" at the top of the Sheet.
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Invitations (admin)')
    .addItem('Update guest list', 'adminUpdateGuests')
    .addItem('Set admin passphrase', 'adminSetPassphrase')
    .addToUi();
}

// Only people who can edit the Sheet see this menu. The passphrase is stored as a salted hash
// in Script Properties, which are not part of Code.gs and never reach GitHub or the page.
function adminSetPassphrase() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('New admin passphrase', 'At least 16 characters, for example four unrelated words.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var pass = a.getResponseText().trim();
  if (pass.length < 16) { ui.alert('Too short. Nothing changed.'); return; }
  var b = ui.prompt('Type the passphrase again', '', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK || b.getResponseText().trim() !== pass) { ui.alert('They did not match. Nothing changed.'); return; }
  var salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({
    adminPassSalt: salt, adminPassHash: sha256_(salt + pass), pinTries: '0', pinLockedUntil: '0'
  });
  ui.alert('Admin passphrase saved.');
}

// Only Sheet editors can open this menu, so it asks for no passphrase.
function adminUpdateGuests() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { rebuildGuests_(); } finally { lock.releaseLock(); }
  var t = totals_();
  ss.toast(t.guests + ' guests, ' + t.people + ' people.', 'Guest list updated', 5);
}

function sha256_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function rebuildGuests_() {
  var sh = sheet_(SENDS, SEND_HEAD);
  var data = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, SEND_HEAD.length).getValues() : [];
  data.sort(function (a, b) { return time_(a[1]) - time_(b[1]); });
  var by = {}, order = [], loaded = {}, loadedOrder = [];
  data.forEach(function (r) {
    var name = String(r[2]).replace(/^'/, ''), key = key_(name);
    if (!key) return;
    var who = String(r[5]).replace(/^'/, ''), how = String(r[4]).replace(/^'/, ''), x;
    if (how === LOADED) {
      x = loaded[key];
      if (!x) { x = loaded[key] = {name: name, admits: '', first: r[1], last: r[1], by: ''}; loadedOrder.push(key); }
      x.name = name; x.last = r[1];
      if (String(r[3])) x.admits = String(r[3]);
      if (who) x.by = who;
      return;
    }
    x = by[key];
    if (!x) { x = by[key] = {name: name, admits: '', first: r[1], last: r[1], times: 0, how: '', by: '', all: []}; order.push(key); }
    x.name = name; x.last = r[1]; x.times += Number(r[7]) || 1;
    if (String(r[3])) x.admits = String(r[3]);
    x.how = how;
    if (who) { x.by = who; if (x.all.indexOf(who) < 0) x.all.push(who); }
  });
  var out = order.map(function (k) { var x = by[k]; return [cell_(x.name), x.admits, x.first, x.last, x.times, cell_(x.how), cell_(x.by), cell_(x.all.join(', '))]; });
  writeTab_(GUESTS, GUEST_HEAD, out);
  var notSent = loadedOrder.filter(function (k) { return !by[k]; })
    .map(function (k) { var x = loaded[k]; return [cell_(x.name), x.admits, x.first, x.last, cell_(x.by)]; });
  writeTab_(NOT_SENT, NOT_SENT_HEAD, notSent);
}

// Replaces a summary tab's rows (newest first by column 4) and formats its two date columns.
function writeTab_(name, head, rows) {
  var g = sheet_(name, head);
  rows.sort(function (a, b) { return time_(b[3]) - time_(a[3]); });
  if (g.getLastRow() > 1) g.getRange(2, 1, g.getLastRow() - 1, head.length).clearContent();
  if (rows.length) g.getRange(2, 1, rows.length, head.length).setValues(rows);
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
