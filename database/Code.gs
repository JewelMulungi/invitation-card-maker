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
 *   Tokens - one row per gate pass (the code in a card's QR): Token, Guest name, Issued at, Revoked at.
 *            A guest can have more than one (two phones made cards offline); they share one admits count.
 * New columns are only ever added at the end of a tab. An existing tab gets a missing heading on its next use.
 *
 * POST (from the page): {"rows":[{id, at, name, admits, how, by, device, times, token}]}
 *   Rows whose id is already in Sends are skipped, so a retry never adds a card twice.
 *   token is 12 characters of 0-9 and A-Z without I, L, O, U; anything else is stored without it.
 * POST {"action":"delete", "pin":"...", "names":["..."]} (admin, from the page): removes every row in Sends
 *   for those guests, rebuilds Guests and sets Revoked at on their tokens. Needs the admin passphrase; each wrong one waits 2 seconds (no lockout).
 * Uploads are checked: links in names are dropped, odd times, admits and How values are corrected, and
 *   at most 2,000 new rows are taken in 10 minutes ({ok:false, error:'busy'} after that).
 * POST {"action":"check", "pin":"..."} (admin): {ok:true} when the passphrase is right.
 * POST {"action":"revoke", "pin":"...", "names":["..."]} (admin, "Reissue card"): sets Revoked at on every token of
 *   those guests, so their old cards show "cancelled" at the gate; their next card gets a new token. A token made
 *   before the reissue that reaches the Sheet later (a phone that was offline) is stored as cancelled too.
 *   A card upload answers with revoked:[...] for any of its tokens that are cancelled, so the phone makes a new one.
 * POST {"action":"list", "pin":"..."} (admin): {ok, sent:[{name, admits}], notSent:[{name, admits}]}.
 * POST {"action":"report", "pin":"..."} (admin, "Event report"): {ok, at, notSent:N, guests:[{name, admits, sentBy}],
 *   checkins:[{at, guest, name, people, gate}]}. guest is the index in guests of the guest the check-in belongs to
 *   (by token, else by name), or -1 when that guest is no longer in Guests. The page makes the Excel and PDF files.
 *   The passphrase is set in the Sheet with Invitations (admin) > Set admin passphrase.
 * Gate (the page opened with #gate). "code" is the gate code (Invitations (admin) > Set gate code) or the admin
 * passphrase; a wrong one waits 2 seconds, with no lockout, before the lock is taken.
 * POST {"action":"gateList", "code":"..."}: {ok, guests:[{name, admits, tokens:[...], used, lastAt, lastGate}],
 *   revoked:[...tokens]}. used = people already checked in. A guest with no admits number counts as 1.
 * POST {"action":"checkin", "code":"...", "rows":[{id, at, name, token, people, gate, device}]}: adds them to
 *   Check-ins; ids already there are skipped, like Sends. The same 2,000-rows-in-10-minutes cap applies.
 *   Check-ins - one row per group let in at a gate: ID, Time, Guest name, Token, People, Gate, Device, Received.
 *   Rows are only ever added. Guests gets "Checked in" (people) and "Over-admitted" (e.g. "4 of 2").
 * POST {"action":"pass", "token":"..."} (no passphrase: the guest's own page, opened from their card's QR):
 *   {ok, found, name, admits, used, cancelled} for that one token only. found is false when the token is not in
 *   Tokens (yet). The token is the secret: 12 random characters, so no one can guess another guest's.
 * GET: {"ok":true, "guests":N, "people":N, "checkedIn":N} - totals only; guest names are never sent out.
 */

var SENDS = 'Sends', GUESTS = 'Guests', NOT_SENT = 'Not sent yet', LOADED = 'Loaded, not sent';
var NOT_SENT_HEAD = ['Guest name', 'Admits', 'First loaded', 'Last loaded', 'Loaded by'];
var DELETED = 'Deleted', DELETED_HEAD = ['Guest name', 'Deleted at'];
var SEND_HEAD = ['ID', 'Time sent', 'Guest name', 'Admits', 'How', 'Sent by', 'Device', 'Times', 'Received', 'Token'];
var TOKENS = 'Tokens', TOKEN_HEAD = ['Token', 'Guest name', 'Issued at', 'Revoked at'];
var TOKEN_RE = /^[0-9A-HJKMNP-TV-Z]{12}$/;   // Crockford base32: no I, L, O or U
var GUEST_HEAD = ['Guest name', 'Admits', 'First sent', 'Last sent', 'Times sent', 'How (last)', 'Sent by (last)', 'Sent by (all)',
  'Checked in', 'Over-admitted'];
var CHECKINS = 'Check-ins', CHECKIN_HEAD = ['ID', 'Time', 'Guest name', 'Token', 'People', 'Gate', 'Device', 'Received'];
var MAX_ROWS = 500;  // was 1000; the page sends at most 500 at a time
var HOW_OK = ['PDF', 'Picture', 'Shared', 'Guest list, one PDF', 'Guest list, pictures', 'Guest list, PDFs',
  'Loaded, not sent', 'Earlier record', 'Merged record'];
var EARLIEST = new Date('2026-01-01').getTime();

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    // Admin actions: the passphrase is checked before taking the lock, so the 2-second wait after a
    // wrong one never holds up anyone's card uploads.
    if (body.action === 'delete' || body.action === 'list' || body.action === 'check' || body.action === 'revoke' ||
        body.action === 'report') {
      var props = PropertiesService.getScriptProperties();
      if (!pinOk_(props, String(body.pin || ''))) return json_({ok: false, error: pinError_(props)});
      if (body.action === 'check') return json_({ok: true});
      lock.waitLock(30000);
      if (body.action === 'revoke') return json_(revokeGuests_(body));
      if (body.action === 'report') return json_(report_());
      return json_(body.action === 'delete' ? deleteGuests_(body) : listGuests_(body));
    }
    // Gate actions: the gate code (or the admin passphrase) is checked first, the same way.
    if (body.action === 'gateList' || body.action === 'checkin') {
      var gp = PropertiesService.getScriptProperties();
      if (!gateOk_(gp, String(body.code || ''))) return json_({ok: false, error: gateError_(gp)});
      if (body.action === 'gateList') return json_(gateList_());
      lock.waitLock(30000);
      return json_(checkin_(body));
    }
    // A guest's own pass page: read only, so no lock.
    if (body.action === 'pass') return json_(pass_(body));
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
    var now = new Date(), add = [], ids = [], tokens = [], revoked = [];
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
      if (/https?:\/\/|www\./i.test(name)) return;                 // links are never guest names
      var at = time_(r.at);
      if (!at || at < EARLIEST || at > now.getTime() + 86400000) at = now.getTime();
      var admits = text_(r.admits, 6).replace(/\D+/g, '');
      if (admits && (+admits < 1 || +admits > 99)) admits = '';
      var how = text_(r.how, 60);
      if (HOW_OK.indexOf(how) < 0) how = 'Other';
      var token = how === LOADED ? '' : tokenText_(r.token);   // a name from an opened list has no card yet
      if (token) tokens.push([token, name, new Date(at)]);
      add.push([id, new Date(at), cell_(name), admits, how, cell_(text_(r.by, 100)), text_(r.device, 40),
        Math.max(1, Math.min(99, parseInt(r.times, 10) || 1)), now, token ? "'" + token : '']);
    });
    // At most 2,000 new rows in 10 minutes. Over that, the page keeps the cards in its queue and tries later.
    if (!rateOk_(add.length)) return json_({ok: false, error: 'busy'});
    if (add.length) {
      sh.getRange(sh.getLastRow() + 1, 1, add.length, SEND_HEAD.length).setValues(add);
      revoked = addTokens_(tokens);
      rebuildGuests_();
    }
    return json_({ok: true, added: add.length, stored: ids, totals: totals_(), revoked: revoked});
  } catch (err) {
    return json_({ok: false, error: String(err)});
  } finally {
    lock.releaseLock();
  }
}

// At most 2,000 new rows (cards and check-ins together) in 10 minutes. Counts n when there is room.
function rateOk_(n) {
  if (!n) return true;
  var cache = CacheService.getScriptCache(), used = Number(cache.get('rows10m') || 0);
  if (used + n > 2000) return false;
  cache.put('rows10m', String(used + n), 600);
  return true;
}

// Gate only; doPost has already checked the gate code. Ids already in Check-ins are reported as stored.
function checkin_(body) {
  var rows = Array.isArray(body.rows) ? body.rows.slice(0, MAX_ROWS) : [];
  var sh = sheet_(CHECKINS, CHECKIN_HEAD), seen = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { seen[r[0]] = true; });
  var now = new Date(), add = [], ids = [];
  rows.forEach(function (r) {
    var id = text_(r && r.id, 100);
    if (!id) return;
    ids.push(id);
    var name = text_(r.name, 200);
    if (seen[id] || !name) return;
    seen[id] = true;
    var at = time_(r.at);
    if (!at || at < EARLIEST || at > now.getTime() + 86400000) at = now.getTime();
    var people = parseInt(r.people, 10);
    if (!(people >= 1 && people <= 99)) people = 1;
    var token = tokenText_(r.token);
    add.push([id, new Date(at), cell_(name), token ? "'" + token : '', people, cell_(text_(r.gate, 60)), text_(r.device, 40), now]);
  });
  if (!rateOk_(add.length)) return {ok: false, error: 'busy'};
  if (add.length) {
    sh.getRange(sh.getLastRow() + 1, 1, add.length, CHECKIN_HEAD.length).setValues(add);
    rebuildGuests_();
  }
  return {ok: true, added: add.length, stored: ids, totals: totals_()};
}

// People checked in per guest key, with the latest time and gate. A check-in belongs to the guest who owns its
// token (Tokens tab); one with no token, or an unknown one, belongs to the guest with its name.
function checkedIn_() {
  var owner = {}, t = sheet_(TOKENS, TOKEN_HEAD), c = sheet_(CHECKINS, CHECKIN_HEAD), out = {};
  if (t.getLastRow() > 1) t.getRange(2, 1, t.getLastRow() - 1, 2).getValues().forEach(function (r) { owner[String(r[0])] = key_(r[1]); });
  if (c.getLastRow() > 1) c.getRange(2, 1, c.getLastRow() - 1, CHECKIN_HEAD.length).getValues().forEach(function (r) {
    var k = owner[String(r[3])] || key_(r[2]), at = time_(r[1]);
    if (!k) return;
    var x = out[k] = out[k] || {people: 0, at: 0, gate: ''};
    x.people += parseInt(r[4], 10) || 0;
    if (at >= x.at) { x.at = at; x.gate = String(r[5]).replace(/^'/, ''); }
  });
  return out;
}
function admitsOf_(v) { return parseInt(v, 10) || 1; }   // no admits number on the card counts as 1

// Gate only: every guest whose card was sent, with their valid tokens and how many people are already in,
// and every cancelled token. The gate phone keeps this list and decides at the gate without internet.
function gateList_() {
  var g = sheet_(GUESTS, GUEST_HEAD), n = g.getLastRow() - 1, guests = [], byKey = {}, revoked = [];
  var inside = checkedIn_();
  if (n > 0) g.getRange(2, 1, n, 2).getValues().forEach(function (r) {
    var name = String(r[0]).replace(/^'/, ''), k = key_(name);
    if (!k || byKey[k]) return;
    var x = inside[k] || {people: 0, at: 0, gate: ''};
    byKey[k] = {name: name, admits: admitsOf_(r[1]), tokens: [], used: x.people,
      lastAt: x.at ? new Date(x.at).toISOString() : '', lastGate: x.gate};
    guests.push(byKey[k]);
  });
  var t = sheet_(TOKENS, TOKEN_HEAD);
  if (t.getLastRow() > 1) t.getRange(2, 1, t.getLastRow() - 1, TOKEN_HEAD.length).getValues().forEach(function (r) {
    var tok = String(r[0]), x = byKey[key_(r[1])];
    if (r[3]) revoked.push(tok);
    else if (x) x.tokens.push(tok);
  });
  return {ok: true, guests: guests, revoked: revoked};
}

// The guest's own pass page: name, admits and people already in for one token, and whether it was cancelled.
function pass_(body) {
  var tok = tokenText_(body.token), t = sheet_(TOKENS, TOKEN_HEAD), name = '', cancelled = false;
  if (!tok) return {ok: true, found: false};
  if (t.getLastRow() > 1) t.getRange(2, 1, t.getLastRow() - 1, TOKEN_HEAD.length).getValues().forEach(function (r) {
    if (String(r[0]).replace(/^'/, '') !== tok) return;
    name = String(r[1]).replace(/^'/, ''); cancelled = !!r[3];
  });
  if (!name) return {ok: true, found: false};
  var k = key_(name), admits = 0, g = sheet_(GUESTS, GUEST_HEAD), n = g.getLastRow() - 1;
  if (n > 0) g.getRange(2, 1, n, 2).getValues().some(function (r) {
    if (key_(String(r[0]).replace(/^'/, '')) !== k) return false;
    name = String(r[0]).replace(/^'/, ''); admits = admitsOf_(r[1]); return true;
  });
  if (!admits) return {ok: true, found: false};   // the guest was deleted
  var x = checkedIn_()[k] || {people: 0};
  return {ok: true, found: true, name: name, admits: admits, used: x.people, cancelled: cancelled};
}

// Admin only; doPost has already checked the passphrase.
function deleteGuests_(body) {
  var keys = {};
  (Array.isArray(body.names) ? body.names : []).forEach(function (n) { var k = key_(text_(n, 200)); if (k) keys[k] = true; });
  var sh = sheet_(SENDS, SEND_HEAD), n = sh.getLastRow() - 1, deleted = 0;
  if (n > 0) {
    var data = sh.getRange(2, 1, n, SEND_HEAD.length).getValues();
    var keep = data.filter(function (r) { return !keys[key_(r[2])]; });
    deleted = data.length - keep.length;
    if (deleted) {
      // Text read back from the sheet loses its leading ' so it is added again before writing.
      keep.forEach(function (r) { r[2] = cell_(r[2]); r[4] = cell_(r[4]); r[5] = cell_(r[5]); if (r[9] !== '') r[9] = "'" + r[9]; });
      sh.getRange(2, 1, n, SEND_HEAD.length).clearContent();
      if (keep.length) sh.getRange(2, 1, keep.length, SEND_HEAD.length).setValues(keep);
      rebuildGuests_();
    }
  }
  var del = sheet_(DELETED, DELETED_HEAD), when = new Date();
  var gone = Object.keys(keys).map(function (k) { return [cell_(k), when]; });
  if (gone.length) del.getRange(del.getLastRow() + 1, 1, gone.length, 2).setValues(gone);
  revokeTokens_(keys, when);   // their cards' QR codes now show "cancelled" at the gate
  return {ok: true, deleted: deleted, totals: totals_()};
}

// A token from the page, or '' when it is not 12 characters of 0-9 and A-Z without I, L, O, U.
function tokenText_(v) { v = String(v == null ? '' : v).trim().toUpperCase(); return TOKEN_RE.test(v) ? v : ''; }

// Adds each token not yet in Tokens once: [token, guest name, issued at]. Two phones that made cards for
// the same guest offline give that guest two tokens; both stay valid and share the guest's admits.
// A token issued before its guest's card was reissued or deleted is added as cancelled.
// Returns the tokens in list that are cancelled, so the phone that sent them stops using them.
function addTokens_(list) {
  if (!list.length) return [];
  var sh = sheet_(TOKENS, TOKEN_HEAD), seen = {}, cancelledAt = {}, out = [];
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TOKEN_HEAD.length).getValues().forEach(function (r) {
    var k = key_(r[1]), t = time_(r[3]);
    seen[String(r[0])] = r[3] ? 'revoked' : 'ok';
    if (t > (cancelledAt[k] || 0)) cancelledAt[k] = t;
  });
  var add = [];
  list.forEach(function (t) {
    if (seen[t[0]]) { if (seen[t[0]] === 'revoked' && out.indexOf(t[0]) < 0) out.push(t[0]); return; }
    var c = cancelledAt[key_(t[1])], off = c && time_(t[2]) <= c ? new Date(c) : '';
    seen[t[0]] = off ? 'revoked' : 'ok';
    if (off) out.push(t[0]);
    add.push(["'" + t[0], cell_(t[1]), t[2], off]);   // ' keeps a token such as 0123... as text
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, TOKEN_HEAD.length).setValues(add);
  return out;
}

// Admin only ("Reissue card"); doPost has already checked the passphrase.
function revokeGuests_(body) {
  var keys = {};
  (Array.isArray(body.names) ? body.names : []).forEach(function (n) { var k = key_(text_(n, 200)); if (k) keys[k] = true; });
  return {ok: true, revoked: revokeTokens_(keys, new Date())};
}

// Sets Revoked at on every token of these guests ({key_(name): true}) that is not revoked yet.
function revokeTokens_(keys, when) {
  var sh = sheet_(TOKENS, TOKEN_HEAD), n = sh.getLastRow() - 1, count = 0;
  if (n < 1) return 0;
  var col = sh.getRange(2, 1, n, TOKEN_HEAD.length).getValues().map(function (r) {
    if (keys[key_(r[1])] && !r[3]) { count++; return [when]; }
    return [r[3]];
  });
  if (count) sh.getRange(2, 4, n, 1).setValues(col);
  return count;
}

// Admin only: every guest name in Guests and Not sent yet, so the page can offer them for deletion.
function listGuests_(body) {
  function read(name, head) {
    var sh = sheet_(name, head), n = sh.getLastRow() - 1;
    if (n < 1) return [];
    return sh.getRange(2, 1, n, 2).getValues().map(function (r) {
      return {name: String(r[0]).replace(/^'/, ''), admits: String(r[1])};
    });
  }
  return {ok: true, sent: read(GUESTS, GUEST_HEAD), notSent: read(NOT_SENT, NOT_SENT_HEAD)};
}

// Admin only: every guest and every check-in, for the event report. A check-in belongs to the guest who owns its
// token, else to the guest with its name, the same way as checkedIn_. Times are ISO; the page shows local time.
function report_() {
  var g = sheet_(GUESTS, GUEST_HEAD), n = g.getLastRow() - 1, guests = [], index = {};
  if (n > 0) g.getRange(2, 1, n, GUEST_HEAD.length).getValues().forEach(function (r) {
    var name = String(r[0]).replace(/^'/, ''), k = key_(name);
    if (!k || k in index) return;
    index[k] = guests.length;
    guests.push({name: name, admits: admitsOf_(r[1]), sentBy: String(r[7]).replace(/^'/, '')});
  });
  var owner = {}, t = sheet_(TOKENS, TOKEN_HEAD), c = sheet_(CHECKINS, CHECKIN_HEAD), checkins = [];
  if (t.getLastRow() > 1) t.getRange(2, 1, t.getLastRow() - 1, 2).getValues().forEach(function (r) { owner[String(r[0])] = key_(r[1]); });
  if (c.getLastRow() > 1) c.getRange(2, 1, c.getLastRow() - 1, CHECKIN_HEAD.length).getValues().forEach(function (r) {
    var name = String(r[2]).replace(/^'/, ''), k = owner[String(r[3]).replace(/^'/, '')] || key_(name), at = time_(r[1]);
    if (!k) return;
    checkins.push({at: at ? new Date(at).toISOString() : '', guest: k in index ? index[k] : -1, name: name,
      people: parseInt(r[4], 10) || 0, gate: String(r[5]).replace(/^'/, '')});
  });
  var ns = sheet_(NOT_SENT, NOT_SENT_HEAD);
  return {ok: true, at: new Date().toISOString(), guests: guests, checkins: checkins, notSent: Math.max(0, ns.getLastRow() - 1)};
}

// Checks the admin passphrase against Script Properties. No passphrase set = admin actions are off.
function pinOk_(props, pin) {
  if (!props.getProperty('adminPassHash')) return false;
  if (passOk_(props, 'adminPass', pin)) return true;
  Utilities.sleep(2000);  // slows guessing; there is no lockout, so nobody can lock the admin out
  return false;
}
function pinError_(props) { return props.getProperty('adminPassHash') ? 'pin' : 'not-set'; }
// The gate code, or the admin passphrase. Neither set = the gate is off.
function gateOk_(props, code) {
  if (!props.getProperty('gatePassHash') && !props.getProperty('adminPassHash')) return false;
  if (passOk_(props, 'gatePass', code) || passOk_(props, 'adminPass', code)) return true;
  Utilities.sleep(2000);
  return false;
}
function gateError_(props) { return props.getProperty('gatePassHash') || props.getProperty('adminPassHash') ? 'pin' : 'not-set'; }
// prefix 'adminPass' or 'gatePass': checks text against the salted hash in Script Properties.
function passOk_(props, prefix, text) {
  var hash = props.getProperty(prefix + 'Hash'), salt = props.getProperty(prefix + 'Salt');
  return !!(hash && salt && sha256_(salt + String(text).trim()) === hash);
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
    .addItem('Set gate code', 'adminSetGateCode')
    .addToUi();
}

// The code the ushers type on the gate phones (the page with #gate). Stored as a salted hash, like the
// admin passphrase. Setting a new one stops the old one; phones that are already open must type the new one.
function adminSetGateCode() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('New gate code', 'At least 8 characters. Give it only to the ushers at the gate.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var code = a.getResponseText().trim();
  if (code.length < 8) { ui.alert('Too short. Nothing changed.'); return; }
  var b = ui.prompt('Type the gate code again', '', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK || b.getResponseText().trim() !== code) { ui.alert('They did not match. Nothing changed.'); return; }
  var salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({
    gatePassSalt: salt, gatePassHash: sha256_(salt + code)
  });
  ui.alert('Gate code saved.');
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
    adminPassSalt: salt, adminPassHash: sha256_(salt + pass)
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
  var inside = checkedIn_();
  var out = order.map(function (k) {
    var x = by[k], m = inside[k] ? inside[k].people : 0, n = admitsOf_(x.admits);
    return [cell_(x.name), x.admits, x.first, x.last, x.times, cell_(x.how), cell_(x.by), cell_(x.all.join(', ')),
      m || '', m > n ? m + ' of ' + n : ''];
  });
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
  if (n < 1) return {guests: 0, people: 0, checkedIn: 0};
  var people = 0, checkedIn = 0;
  g.getRange(2, 1, n, GUEST_HEAD.length).getValues().forEach(function (r) {
    people += parseInt(r[1], 10) || 0;
    checkedIn += parseInt(r[8], 10) || 0;
  });
  return {guests: n, people: people, checkedIn: checkedIn};
}

var headOk_ = {};   // tabs whose headings were checked in this run
function sheet_(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (name === SENDS) { sh.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm:ss'); sh.getRange('I:I').setNumberFormat('yyyy-mm-dd hh:mm:ss'); }
    if (name === TOKENS) sh.getRange('C:D').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    if (name === CHECKINS) { sh.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm:ss'); sh.getRange('H:H').setNumberFormat('yyyy-mm-dd hh:mm:ss'); }
  } else if (!headOk_[name]) {
    // A tab made by an older version of this script gets its new headings, which are always at the end.
    var top = sh.getRange(1, 1, 1, head.length).getValues()[0], fill = false;
    top.forEach(function (v, i) { if (v === '') { top[i] = head[i]; fill = true; } });
    if (fill) sh.getRange(1, 1, 1, head.length).setValues([top]).setFontWeight('bold');
  }
  headOk_[name] = true;
  return sh;
}
function text_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]+/g, ' ').trim().slice(0, max); }
// Keeps the sheet from reading a guest name such as "=..." as a formula.
function cell_(v) { v = String(v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function time_(v) { var d = v instanceof Date ? v : new Date(v); return isNaN(d) ? 0 : d.getTime(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
