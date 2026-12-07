/**
 * Concept Map Studio: MGMT 400 class activity sheet
 *
 * Paste this whole file into the Google Sheet's Apps Script editor
 * (Extensions > Apps Script), then:
 *   1. Run setup() once. It builds every tab and asks for permission.
 *   2. Open the Settings tab and set the class code you'll give students.
 *   3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *   4. Copy the Web app URL (ends in /exec) into docs/config.js on the website.
 *
 * The sheet is the professor's dashboard. Students never see it.
 *   Students     one row per student, updated as they work
 *   Activity     every sign-in, guide, map, review, quiz, export and submission
 *   Submissions  every map a student submits, with its sentences and scores
 *   Feedback     type a note here and the student sees it in the app
 *   Due Dates    due date for each metaphor, shown to students
 *   Settings     class code, allowed email ending, reference map setting
 * Auth and Saves are hidden tabs the app needs. Leave them alone.
 */

var WORLDS = [['machine', 'Machine'], ['organism', 'Organism'], ['brain', 'Brain'], ['culture', 'Culture'], ['politics', 'Politics'], ['prison', 'Psychic Prison'], ['domination', 'Domination']];
var T = { students: 'Students', activity: 'Activity', subs: 'Submissions', feedback: 'Feedback', due: 'Due Dates', settings: 'Settings', auth: 'Auth', saves: 'Saves' };

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tab_(n) { return ss_().getSheetByName(n); }
function now_() { return new Date(); }
function tz_() { return Session.getScriptTimeZone(); }

/* ---------- one-time setup ---------- */
function setup() {
  var studentHead = ['Name', 'Email', 'Joined', 'Last active', 'Visits', 'Minutes'];
  WORLDS.forEach(function (w) { studentHead.push(w[1] + ' map %', w[1] + ' quiz', w[1] + ' submitted'); });
  make_(T.students, studentHead, 160);
  make_(T.activity, ['Time', 'Name', 'Email', 'Metaphor', 'What they did'], 160);
  make_(T.subs, ['Time', 'Name', 'Email', 'Metaphor', 'Map strength %', 'Levels', 'Cross-links', 'Clear sentences %', 'Focus question', 'Sentences', 'Map data (for the app)'], 160);
  make_(T.feedback, ['Student email', 'Metaphor', 'Feedback', 'Last changed'], 220);
  var due = make_(T.due, ['Metaphor', 'Due date'], 180);
  if (due.getLastRow() < 2) due.getRange(2, 1, WORLDS.length, 1).setValues(WORLDS.map(function (w) { return [w[1]]; }));
  due.getRange(2, 2, WORLDS.length, 1).setNumberFormat('ddd mmm d, yyyy');
  var st = make_(T.settings, ['Setting', 'Value', 'What it does'], 260);
  if (st.getLastRow() < 2) st.getRange(2, 1, 3, 3).setValues([
    ['Class code', 'CHANGE-ME', 'Students type this once when they sign up. Change it each semester.'],
    ['Email must end with', '@und.edu', 'Only these emails can sign up. Leave blank to allow any email.'],
    ['Reference maps', 'after', 'after: unlock once a student\'s map reaches 70%. concepts: always hidden. open: always shown.']]);
  st.getRange('B4').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['after', 'concepts', 'open']).build());
  var fb = tab_(T.feedback);
  fb.getRange('B2:B1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(WORLDS.map(function (w) { return w[1]; })).build());
  make_(T.auth, ['Email', 'Salt', 'PIN hash', 'Token'], 200).hideSheet();
  make_(T.saves, ['Email', 'Key', 'Data', 'Updated'], 200).hideSheet();
  var s1 = ss_().getSheetByName('Sheet1'); if (s1 && s1.getLastRow() === 0 && ss_().getSheets().length > 1) ss_().deleteSheet(s1);
}
function make_(name, head, w) {
  var sh = tab_(name) || ss_().insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#15181d').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    for (var i = 1; i <= head.length; i++) sh.setColumnWidth(i, w || 140);
  }
  return sh;
}

/* ---------- web app ---------- */
function doGet() { return out_({ ok: true, app: 'Concept Map Studio' }); }
function doPost(e) {
  var req; try { req = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'Bad request' }); }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var a = req.action;
    if (a === 'register') return out_(register_(req));
    if (a === 'login') return out_(login_(req));
    var who = auth_(req);
    if (!who) return out_({ ok: false, needSignIn: true, error: 'Please sign in again.' });
    if (a === 'load') return out_(load_(who));
    if (a === 'save') return out_(save_(who, req));
    if (a === 'sync') return out_(sync_(who, req));
    if (a === 'submit') return out_(submit_(who, req));
    return out_({ ok: false, error: 'Unknown action' });
  } catch (x) {
    return out_({ ok: false, error: 'The sheet is busy. Try again in a moment.' });
  } finally { try { lock.releaseLock(); } catch (x) {} }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- settings ---------- */
function setting_(name) {
  var v = tab_(T.settings).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]).trim().toLowerCase() === name.toLowerCase()) return String(v[i][1]).trim();
  return '';
}
function worldId_(label) { label = String(label).trim().toLowerCase(); for (var i = 0; i < WORLDS.length; i++) if (WORLDS[i][1].toLowerCase() === label || WORLDS[i][0] === label) return WORLDS[i][0]; return null; }
function worldName_(id) { for (var i = 0; i < WORLDS.length; i++) if (WORLDS[i][0] === id) return WORLDS[i][1]; return ''; }

/* ---------- accounts ---------- */
function hash_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function findRow_(sh, col, val) {
  var last = sh.getLastRow(); if (last < 2) return 0;
  var v = sh.getRange(2, col, last - 1, 1).getValues(); val = String(val).toLowerCase();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).toLowerCase() === val) return i + 2;
  return 0;
}
function cleanEmail_(e) { return String(e || '').trim().toLowerCase(); }
function register_(r) {
  var email = cleanEmail_(r.email), name = String(r.name || '').trim(), pin = String(r.pin || '');
  var code = setting_('Class code'), end = setting_('Email must end with').toLowerCase();
  if (!name || name.length > 80) return { ok: false, error: 'Enter your full name.' };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, error: 'Enter a valid email.' };
  if (end && email.slice(-end.length) !== end) return { ok: false, error: 'Use your ' + end + ' email.' };
  if (code && String(r.code || '').trim().toLowerCase() !== code.toLowerCase()) return { ok: false, error: 'That class code is not right. Check with your professor.' };
  if (!/^\d{4,8}$/.test(pin)) return { ok: false, error: 'Your PIN needs to be 4 to 8 numbers.' };
  var auth = tab_(T.auth);
  if (findRow_(auth, 1, email)) return { ok: false, error: 'That email already has an account. Sign in instead.' };
  var salt = Utilities.getUuid(), token = Utilities.getUuid();
  auth.appendRow([email, salt, hash_(salt + pin), token]);
  var row = [name, email, now_(), now_(), 1, 0]; WORLDS.forEach(function () { row.push('', '', ''); });
  tab_(T.students).appendRow(row);
  log_(name, email, '', 'Signed up');
  return { ok: true, token: token, name: name, email: email };
}
function login_(r) {
  var email = cleanEmail_(r.email), pin = String(r.pin || '');
  var cache = CacheService.getScriptCache(), key = 'f_' + email, fails = Number(cache.get(key) || 0);
  if (fails >= 5) return { ok: false, error: 'Too many tries. Wait 15 minutes and try again.' };
  var auth = tab_(T.auth), row = findRow_(auth, 1, email);
  if (!row) return { ok: false, error: 'No account with that email. Sign up first.' };
  var v = auth.getRange(row, 1, 1, 4).getValues()[0];
  if (hash_(v[1] + pin) !== v[2]) { cache.put(key, String(fails + 1), 900); return { ok: false, error: 'That PIN is not right.' }; }
  cache.remove(key);
  var token = Utilities.getUuid(); auth.getRange(row, 4).setValue(token);
  var st = tab_(T.students), sr = findRow_(st, 2, email), name = sr ? st.getRange(sr, 1).getValue() : email;
  if (sr) { st.getRange(sr, 4).setValue(now_()); st.getRange(sr, 5).setValue(Number(st.getRange(sr, 5).getValue() || 0) + 1); }
  log_(name, email, '', 'Signed in');
  return { ok: true, token: token, name: name, email: email };
}
function auth_(r) {
  var email = cleanEmail_(r.email); if (!email || !r.token) return null;
  var auth = tab_(T.auth), row = findRow_(auth, 1, email); if (!row) return null;
  if (String(auth.getRange(row, 4).getValue()) !== String(r.token)) return null;
  var st = tab_(T.students), sr = findRow_(st, 2, email);
  return { email: email, name: sr ? String(st.getRange(sr, 1).getValue()) : email, row: sr };
}

/* ---------- data ---------- */
function load_(who) {
  var saves = {}, sv = tab_(T.saves), last = sv.getLastRow();
  if (last > 1) sv.getRange(2, 1, last - 1, 3).getValues().forEach(function (r) { if (String(r[0]).toLowerCase() === who.email) saves[r[1]] = r[2]; });
  var feedback = {}, fb = tab_(T.feedback), fl = fb.getLastRow();
  if (fl > 1) fb.getRange(2, 1, fl - 1, 4).getValues().forEach(function (r) {
    var id = worldId_(r[1]); if (cleanEmail_(r[0]) === who.email && id && String(r[2]).trim()) feedback[id] = { text: String(r[2]), t: r[3] ? new Date(r[3]).getTime() : 0 };
  });
  var due = {}, dt = tab_(T.due), dl = dt.getLastRow();
  if (dl > 1) dt.getRange(2, 1, dl - 1, 2).getValues().forEach(function (r) { var id = worldId_(r[0]); if (id && r[1] instanceof Date) due[id] = Utilities.formatDate(r[1], tz_(), 'yyyy-MM-dd'); });
  var ref = setting_('Reference maps') || 'after';
  return { ok: true, name: who.name, saves: saves, feedback: feedback, due: due, settings: { ref: ref } };
}
function save_(who, r) {
  var key = String(r.key || ''), data = String(r.data || '');
  if (!/^[\w-]{1,40}$/.test(key)) return { ok: false, error: 'Bad key' };
  if (data.length > 45000) return { ok: false, error: 'This map is too big to save. Try removing a few concepts.' };
  var sv = tab_(T.saves), last = sv.getLastRow(), row = 0;
  if (last > 1) { var v = sv.getRange(2, 1, last - 1, 2).getValues(); for (var i = 0; i < v.length; i++) if (String(v[i][0]).toLowerCase() === who.email && v[i][1] === key) { row = i + 2; break; } }
  if (row) sv.getRange(row, 3, 1, 2).setValues([[data, now_()]]); else sv.appendRow([who.email, key, data, now_()]);
  return { ok: true };
}
function sync_(who, r) {
  var a = r.act || {}, st = tab_(T.students), row = who.row;
  if (row) {
    st.getRange(row, 4).setValue(now_());
    st.getRange(row, 6).setValue(Number(a.mins || 0));
    var vals = [];
    WORLDS.forEach(function (w) {
      var x = (a.worlds || {})[w[0]] || {};
      var cur = st.getRange(row, 7 + vals.length + 2).getValue();
      vals.push(x.nodes > 1 ? Number(x.strength || 0) : '', x.of ? (x.best + '/' + x.of) : '', cur);
    });
    st.getRange(row, 7, 1, vals.length).setValues([vals]);
  }
  (r.events || []).slice(0, 50).forEach(function (ev) { log_(who.name, who.email, worldName_(ev.w), String(ev.e || '').slice(0, 200)); });
  return { ok: true };
}
function submit_(who, r) {
  var w = worldName_(r.w); if (!w) return { ok: false, error: 'Unknown metaphor' };
  var map = JSON.stringify(r.map || {}); if (map.length > 45000) map = '(too large to store)';
  tab_(T.subs).appendRow([now_(), who.name, who.email, w, Number(r.score || 0), Number(r.levels || 0), Number(r.cross || 0), Number(r.pct || 0), String(r.focus || ''), String(r.sentences || '').slice(0, 45000), map]);
  if (who.row) { var idx = WORLDS.map(function (x) { return x[0]; }).indexOf(r.w); tab_(T.students).getRange(who.row, 7 + idx * 3 + 2).setValue(now_()); }
  log_(who.name, who.email, w, 'Submitted map (' + Number(r.score || 0) + '%)');
  return { ok: true };
}
function log_(name, email, metaphor, what) { tab_(T.activity).appendRow([now_(), name, email, metaphor, what]); }
