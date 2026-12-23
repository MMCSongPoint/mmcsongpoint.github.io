/* MMC SongPoint server (v2). Bound to the "SongPoint Log" Google Sheet; deployed as a web app.
   Every request is a POST with a JSON body { action: "...", token: "...", ... }.

   Tabs:  Log    one row per song in each saved song list / built slideshow
          Users  accounts (passwords stored only as salted, repeated SHA-256 hashes)
          SlideCache  converted copies of .ppt/.pptx files (so each converts once)   */

var TAB = 'Log', USERS = 'Users', CACHE = 'SlideCache';
var HEAD = ['Logged at', 'Date used', 'Leader', 'Event', 'Note', 'Note ID', 'Version', 'Position', 'Book', 'Number',
  'Title', 'Song key', 'Device', 'Comment', 'Entry ID', 'Username'];
var UHEAD = ['Username', 'Name', 'Admin', 'Salt', 'Hash', 'Must change password', 'Created', 'Last sign-in',
  'Signed out before', 'Disabled', 'Guest', 'Church'];

// ------------------------------------------------------------------ churches
// The app serves several churches in the district. Each user belongs to one; each church has its own song lists and usage,
// Songs We Know, saved keys, arrangements, admins and CCLI number, and sees the books the Super Admin picks for it, in its
// own colour and app name (no books picked = no books). The song library itself is shared. Martindale (the home church) looks after the library.
var SUPER = ['jadon1676', 'tyrell401'], HOME_CHURCH = 'martindale';
// beta testers: may use the features still being tried out (Score β) without being the Super Admin
var BETA = ['tyrell401'], BETA_ACTIONS = [];   // the drawn scores (Score) are for everyone now
var DEFAULT_CHURCHES = [
  { id: 'martindale', name: 'Martindale Mennonite', appName: 'SongPoint', accent: '', books: null },
  { id: 'cambridge', name: 'Cambridge Mennonite', appName: 'Cambridge SongPoint', accent: '#0071bb', books: null },
  { id: 'ephrata', name: 'Ephrata Bible Chapel', appName: 'EBC SongPoint', accent: '#2e7683', books: null },
  { id: 'parkview', name: 'Parkview Mennonite', appName: 'Parkview SongPoint', accent: '#7e2c18', books: null },
  { id: 'shiloh', name: 'Shiloh Mennonite', appName: 'Shiloh SongPoint', accent: '#0071bb', books: null }];
function churches_() {
  var p = PropertiesService.getScriptProperties(), v = p.getProperty('churches'), list;
  try { list = v ? JSON.parse(v) : null; } catch (e) { list = null; }
  if (!list || !list.length) {   // first time: the defaults, with the CCLI number Martindale already had
    list = JSON.parse(JSON.stringify(DEFAULT_CHURCHES));
    list[0].ccli = p.getProperty('set_ccli') || '';
  }
  // books: null = every book; a list = just those (an empty list = none). Before, an empty list meant every book.
  if (!p.getProperty('booksV2')) {
    list.forEach(function (c) { if (!c.books || !c.books.length) c.books = null; });
    if (v) saveChurches_(list);
    p.setProperty('booksV2', '1');
  }
  return list;
}
function saveChurches_(list) { PropertiesService.getScriptProperties().setProperty('churches', JSON.stringify(list)); }
function church_(id) { var l = churches_(); return l.filter(function (c) { return c.id === id; })[0] || l[0]; }
function churchPublic_(c) { return { id: c.id, name: c.name, appName: c.appName || 'SongPoint', accent: c.accent || '', books: Array.isArray(c.books) ? c.books : null, ccli: c.ccli || '', logo: c.logo || '', logoAt: c.logoAt || '' }; }
function rowChurch_(v) { return String(v || '').trim() || HOME_CHURCH; }
function churchMap_() { var m = {}; users_().forEach(function (u) { m[u.username] = u.church; }); return m; }
function sameChurch_(me, u) { return !!me.super || (u && u.church === me.church); }
// the header of a column added later (older sheets don't have it yet)
function ensureHead_(sh, col, name) { if (sh.getRange(1, col).getValue() !== name) sh.getRange(1, col).setValue(name).setFontWeight('bold'); }
// Super Admin: change a church (or add one)
function saveChurch_(d) {
  var c = d.church || {}, id = String(c.id || '').trim().toLowerCase();
  if (!/^[a-z0-9][a-z0-9-]{1,29}$/.test(id)) return { ok: false, error: 'A church id uses 2–30 letters, numbers or dashes.' };
  var list = churches_(), x = list.filter(function (y) { return y.id === id; })[0];
  if (!x) { x = { id: id }; list.push(x); }
  if (c.name !== undefined) x.name = String(c.name || id).trim().slice(0, 60);
  if (c.appName !== undefined) x.appName = String(c.appName || 'SongPoint').trim().slice(0, 40);
  if (c.accent !== undefined) x.accent = /^#[0-9a-f]{6}$/i.test(String(c.accent)) ? String(c.accent) : '';
  if (c.books !== undefined) x.books = (c.books || []).map(function (b) { return String(b).slice(0, 60); }).slice(0, 50);
  saveChurches_(list);
  return { ok: true, churches: list.map(churchPublic_) };
}
// a church's logo: a PNG (the app makes it at most 512 pixels square) kept as "Church Files/<church>/Logo.png", readable
// with the link (the app shows it in the header, the browser tab and the welcome slide); empty takes it away
function setChurchLogo_(me, d) {
  var id = String(d.church || me.church), list = churches_(), x = list.filter(function (y) { return y.id === id; })[0];
  if (!x) return { ok: false, error: 'No such church.' };
  if (!me.super && !(me.admin && me.church === id)) return { ok: false, error: 'Only that church\'s admins can change its logo.' };
  var data = String(d.png || ''), old = x.logo;
  if (data) {
    var m = data.match(/^data:image\/png;base64,([A-Za-z0-9+\/=]+)$/); if (!m || data.length > 3000000) return { ok: false, error: 'That picture couldn\'t be used.' };
    var root = folder_('Church Files'), it = root.getFoldersByName(id), dir = it.hasNext() ? it.next() : root.createFolder(id);
    var f = dir.createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/png', 'Logo.png'));
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    x.logo = f.getId(); x.logoAt = new Date().toISOString();
  } else { x.logo = ''; x.logoAt = new Date().toISOString(); }
  if (old) try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {}
  saveChurches_(list);
  return { ok: true, churches: list.map(churchPublic_) };
}
function setUserChurch_(d) {
  var u = findUser_(d.username); if (!u) return { ok: false, error: 'No such user.' };
  var id = String(d.church || ''); if (!churches_().some(function (c) { return c.id === id; })) return { ok: false, error: 'No such church.' };
  u.church = id; saveUser_(u);
  return { ok: true };
}
var ROUNDS = 2000;
// A guest account (shared, e.g. for visiting musicians): views songs and follows presentations; nothing else.
var GUEST_BLOCKED = ['setChurchLogo', 'listLink', 'setPhoto', 'shareSong', 'sharedAdd', 'sharedDismiss', 'chordIssueAdd', 'chordIssueDelete', 'changePassword', 'buildSlides', 'slidesExists', 'replaceSlides', 'finalizeSlides', 'chordUpload',
  'listSave', 'listKey', 'listDelete', 'listShare', 'listsImport', 'setArrangement', 'deleteArrangement', 'perfHost', 'perfCode', 'perfRemote', 'perfRemoteCode', 'perfChurch', 'log', 'slideUpload', 'listPeople', 'favsSync', 'playlistsSync', 'slideOffice'];
// A visitor (joined by QR code, no account) can only follow the performance they joined.
var VISITOR_OK = ['me', 'perfJoin', 'perfSend', 'perfPoll', 'perfState', 'file', 'slideDeck', 'deckFile', 'slideLive', 'getArrangements', 'slideSections',
  'slidesApproved', 'mp3Approved', 'getKnown', 'getTuneMains', 'getKeyChecks', 'churchChords', 'getTextDocs', 'slideImagesIndex', 'slideChordsIndex', 'slideChordsGet'];
var SUPER_ONLY = ['slideQueue', 'slideQueueSet', 'slideQueueNotify', 'restoreFiles', 'archiveFiles', 'activityStats', 'activityClear', 'logRecords', 'deleteLog', 'mp3Issues', 'mp3Review', 'mp3IssueDelete', 'getIgnored', 'setIgnored', 'setTextDoc'];
var LIBRARY_ADMIN = ['aiScoreApprove', 'ssInbox', 'setIgnored', 'setTextDoc', 'setSlidesApproved', 'setSlideSections', 'slideImagesRun', 'slideChordsSave', 'slideImagesIndexBuild',
  'slideImagesShare', 'slideImagesStatus', 'verseCountsBuild', 'slideImagesDedupe', 'mp3Review', 'mp3IssueDelete', 'setTuneMain', 'slideFix', 'slideFixes'];
var CHORDS_FOLDER = '1ep5r5BFyVg9Wu9tZvkEKQwcZc4Lm2tGQ';   // Chord Pro (one subfolder per book): uploaded chord sheets go here
var SHARED_SLIDES_FOLDER = '1A_h83VBsar3VD4j2LQ2js8sbdrBAIGQc';   // built PowerPoints are saved here (PowerPoint Presentations)

// ------------------------------------------------------------------ sheets
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tab_(name, head) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
    var first = ss.getSheetByName('Sheet1');
    if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  } else if (sh.getLastColumn() < head.length) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  }
  return sh;
}
function logTab_() { return tab_(TAB, HEAD); }
function usersTab_() { return tab_(USERS, UHEAD); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function setup() { logTab_(); usersTab_(); tab_(CACHE, ['Source ID', 'Source updated', 'Converted ID', 'Name']); }

/** Run once from the editor so Google asks for all the permissions the server needs. */
function authorize() {
  setup();
  DriveApp.getRootFolder();
  SlidesApp.getActivePresentation;
  UrlFetchApp.getRequest('https://www.googleapis.com/');
  return 'ok';
}

// ------------------------------------------------------------------ passwords and tokens
function key_() {
  var p = PropertiesService.getScriptProperties(), k = p.getProperty('KEY');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('KEY', k); }
  return k;
}
function b64_(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ''); }
function hash_(password, salt) {
  var saltBytes = Utilities.newBlob(salt).getBytes();
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  for (var i = 0; i < ROUNDS; i++) d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, d.concat(saltBytes));
  return b64_(d);
}
function newSalt_() { return Utilities.getUuid().replace(/-/g, ''); }
function tempPassword_() {
  var words = ['amen', 'anthem', 'bell', 'choir', 'chord', 'dove', 'grace', 'harp', 'hymn', 'joy', 'lamb', 'light',
    'lyre', 'psalm', 'rest', 'river', 'song', 'staff', 'tenor', 'tune', 'verse', 'voice', 'zion'];
  var pick = function () { return words[Math.floor(Math.random() * words.length)]; };
  return pick() + '-' + pick() + '-' + (100 + Math.floor(Math.random() * 900));
}
function token_(username) {
  var payload = username + '|' + Date.now();
  return b64_(Utilities.newBlob(payload).getBytes()) + '.' + b64_(Utilities.computeHmacSha256Signature(payload, key_()));
}
function sameText_(a, b) {
  if (a.length !== b.length) return false;
  var x = 0;
  for (var i = 0; i < a.length; i++) x |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return x === 0;
}

// ------------------------------------------------------------------ users
function users_() {
  var v = usersTab_().getDataRange().getValues();
  v.shift();
  return v.map(function (r, i) {
    return { row: i + 2, username: String(r[0]), name: String(r[1]), admin: r[2] === true || r[2] === 'TRUE',
      salt: String(r[3]), hash: String(r[4]), mustChange: r[5] === true || r[5] === 'TRUE',
      created: r[6], lastLogin: r[7], validAfter: Number(r[8]) || 0, disabled: r[9] === true || r[9] === 'TRUE',
      guest: r[10] === true || r[10] === 'TRUE', church: rowChurch_(r[11]), list: String(r[12] || ''), super: SUPER.indexOf(String(r[0])) >= 0, beta: SUPER.indexOf(String(r[0])) >= 0 || BETA.indexOf(String(r[0])) >= 0,
      books: String(r[13] || '').split('|').map(function (b) { return b.trim(); }).filter(Boolean),   // books seen besides their church's
      photo: String(r[14] || ''),   // their profile picture: a small square JPEG, as a data URL
      prayer: /^(add|secretary)$/.test(String(r[15] || '')) ? String(r[15]) : '' };   // prayer requests: 'add' (may add them) or 'secretary' (that screen only)
  }).filter(function (u) { return u.username; });
}
function findUser_(username) {
  username = String(username || '').trim().toLowerCase();
  return users_().filter(function (u) { return u.username === username; })[0] || null;
}
function saveUser_(u) {
  var row = [u.username, u.name, u.admin, u.salt, u.hash, u.mustChange, u.created || new Date(), u.lastLogin || '',
    u.validAfter || 0, u.disabled, !!u.guest, u.church || HOME_CHURCH, u.list || '', (u.books || []).join('|'), u.photo || '', u.prayer || ''];
  var sh = usersTab_(); ensureHead_(sh, 12, 'Church'); ensureHead_(sh, 13, 'Import list'); ensureHead_(sh, 14, 'Extra books'); ensureHead_(sh, 15, 'Photo'); ensureHead_(sh, 16, 'Prayer requests');
  if (u.row) sh.getRange(u.row, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}
function publicUser_(u) {
  return { username: u.username, name: u.name, admin: u.admin, guest: !!u.guest, visitor: !!u.visitor, mustChange: u.mustChange, disabled: u.disabled,
    lastLogin: u.lastLogin ? new Date(u.lastLogin).toISOString() : '', church: u.church || HOME_CHURCH, super: !!u.super, beta: !!u.beta, list: u.list || '', books: u.books || [], photo: u.photo || '', prayer: u.prayer || '' };
}
function checkToken_(token) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2) return null;
  var payload;
  try { payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString(); } catch (e) { return null; }
  if (!sameText_(b64_(Utilities.computeHmacSha256Signature(payload, key_())), parts[1])) return null;
  var bits = payload.split('|');
  if (bits[0].indexOf('visitor~') === 0) { var vc = bits[0].slice(8); return perfSession_(vc) ? visitorUser_(vc) : null; }   // only while that session runs
  var u = findUser_(bits[0]);
  if (!u || u.disabled || Number(bits[1]) < u.validAfter) return null;
  return u;
}
// Visitors: someone scans the QR code on the leader's screen and follows along without an account. Their pass has
// the guest account's limits (view songs, follow along) and stops working when that session ends.
function visitorUser_(code) {
  var s = perfSession_(code), host = s && s.user ? findUser_(s.user) : null;
  return { username: 'visitor~' + code, name: 'Visitor', admin: false, guest: true, visitor: true, mustChange: false, disabled: false, validAfter: 0, church: host ? host.church : HOME_CHURCH };
}
function visitorJoin_(d) {
  var code = String(d.code || '').replace(/\D/g, ''), c = CacheService.getScriptCache(), n = Number(c.get('vfail') || 0);
  if (n >= 40) return { ok: false, error: 'Too many tries. Wait a few minutes and scan the code again.' };
  if (!perfSession_(code)) { c.put('vfail', String(n + 1), 600); return { ok: false, error: 'That session has ended. Ask the leader for the new code.' }; }
  var u = visitorUser_(code);
  return { ok: true, token: token_(u.username), user: publicUser_(u) };
}
function validUsername_(s) { return /^[a-z0-9][a-z0-9._-]{1,29}$/.test(s); }
function validPassword_(s) { return typeof s === 'string' && s.length >= 1 && s.length <= 1000; }   // any password; just not empty

function tooManyTries_(username) {
  var c = CacheService.getScriptCache(), n = Number(c.get('fail:' + username) || 0);
  return n >= 6;
}
function failed_(username) {
  var c = CacheService.getScriptCache(), k = 'fail:' + username;
  c.put(k, String(Number(c.get(k) || 0) + 1), 600);
}

// ------------------------------------------------------------------ activity (Super Admin: who uses the app, and when)
// The "Activity" tab: one row per person per day they used the app: when they first and last used it that day, how many
// 10-minute spans they were active (roughly how long they used it) and which app (Android, Windows, browser…). Any
// signed-in request counts, at most once every 10 minutes per person, so it costs next to nothing. "Requests": every
// signed-in request, counted in the cache and added to the row when it's written (from 2026-12-08).
// (ACTHEAD: its own name: AHEAD is the Arrangements tab's, further down, and the later one wins)
// "Seconds in app": what the app itself measured (on screen and in use), from 2026-12-08: the minutes of the day it was
// in use on any of the person's devices ("Minutes map": 1,440 bits as hex), so two devices at once count once.
var ACT = 'Activity', ACTHEAD = ['Date', 'Username', 'Name', 'Church', 'First seen', 'Last seen', 'Active (10-min spans)', 'App', 'Requests', 'Seconds in app', 'Minutes map'];
function touch_(me, d) {
  if (!me || me.visitor) return;
  try {
    var c = CacheService.getScriptCache(), k = 'seen:' + me.username, rk = 'req:' + me.username;
    var req = Number(c.get(rk) || 0) + (d.action === 'useTime' ? 0 : 1);   // (the app's own time reports aren't counted as requests)
    if (c.get(k)) { c.put(rk, String(req), 21600); return; }
    c.put(k, '1', 600); c.put(rk, '0', 21600);
    var lock = LockService.getScriptLock(); if (!lock.tryLock(3000)) return;
    try {
      var now = new Date(), day = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd'), app = String(d.client || '').slice(0, 60);
      var sh = tab_(ACT, ACTHEAD), last = sh.getLastRow(); ensureHead_(sh, 9, 'Requests');
      if (last > 1) {
        var start = Math.max(2, last - 400), v = sh.getRange(start, 1, last - start + 1, ACTHEAD.length).getValues();
        for (var i = v.length - 1; i >= 0; i--) {
          if (day_(v[i][0]) !== day) break;   // the rows go in date order: today's are at the end
          if (String(v[i][1]) === me.username) {
            var apps = String(v[i][7] || '').split(' · ').filter(Boolean); if (app && apps.indexOf(app) < 0) apps.push(app);
            sh.getRange(start + i, 6, 1, 4).setValues([[now, (Number(v[i][6]) || 0) + 1, apps.join(' · '), (Number(v[i][8]) || 0) + req]]);
            return;
          }
        }
      }
      sh.appendRow(["'" + day, me.username, me.name || '', me.church || HOME_CHURCH, now, now, 1, app, req]);
    } finally { lock.releaseLock(); }
  } catch (e) {}
}
// The app's own measure of time in use: d.mins = { 'yyyy-MM-dd': [minute of the day, …] } (the last two weeks). Merged
// into the day's map, so a minute used on two devices counts once; "Seconds in app" = minutes marked × 60.
function useMapAdd_(hex, mins) {
  var b = []; for (var i = 0; i < 360; i++) b.push(parseInt((hex || '').charAt(i) || '0', 16) || 0);
  mins.forEach(function (m) { m = Math.floor(Number(m)); if (m >= 0 && m < 1440) b[m >> 2] |= 8 >> (m & 3); });
  var n = 0, out = b.map(function (x) { n += (x & 1) + (x >> 1 & 1) + (x >> 2 & 1) + (x >> 3 & 1); return x.toString(16); }).join('');
  return { hex: out, secs: n * 60 };
}
function useTime_(me, d) {
  if (me.visitor) return { ok: true };
  var days = d.mins || {}, tz = Session.getScriptTimeZone(), today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var oldest = Utilities.formatDate(new Date(Date.now() - 14 * 864e5), tz, 'yyyy-MM-dd'), got = {};
  Object.keys(days).forEach(function (k) { if (/^\d{4}-\d\d-\d\d$/.test(k) && k >= oldest && k <= today && (days[k] || []).length) got[k] = days[k].slice(0, 1440); });
  if (!Object.keys(got).length) return { ok: true };
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = tab_(ACT, ACTHEAD); ensureHead_(sh, 10, 'Seconds in app'); ensureHead_(sh, 11, 'Minutes map');
    var last = sh.getLastRow(), start = Math.max(2, last - 1500), v = last > 1 ? sh.getRange(start, 1, last - start + 1, 11).getValues() : [];
    Object.keys(got).sort().forEach(function (day) {
      for (var i = v.length - 1; i >= 0; i--) {
        if (day_(v[i][0]).replace(/^'/, '') === day && String(v[i][1]) === me.username) {
          var r = useMapAdd_(String(v[i][10] || ''), got[day]); v[i][9] = r.secs; v[i][10] = r.hex;
          sh.getRange(start + i, 10, 1, 2).setValues([[r.secs, "'" + r.hex]]); return;
        }
      }
      var now = new Date(), r2 = useMapAdd_('', got[day]);
      sh.appendRow(["'" + day, me.username, me.name || '', me.church || HOME_CHURCH, now, now, 0, String(d.client || '').slice(0, 60), 0, r2.secs, "'" + r2.hex]);
    });
  } finally { lock.releaseLock(); }
  return { ok: true };
}
// The chord sheets made by AI ({meta: ai_generated yes}), for the app's AI Chords tab: one Drive search inside the files'
// text finds the few that mention it, then each is read to make sure it says yes (not "ai_generated no"). Kept 10 minutes.
function aiChords_() {
  var c = CacheService.getScriptCache(), hit = c.get('aiChords'); if (hit) return { ok: true, ids: JSON.parse(hit) };
  var ids = [], it = DriveApp.searchFiles("fullText contains 'ai_generated' and trashed = false");
  var yes = /\{\s*(meta\s*[:\s]\s*)?(x_)?ai[_ -]?generated\b(?![^}]*\b(no|false)\s*\})/i, n = 0;
  while (it.hasNext() && n < 2000) {
    var f = it.next(); n++;
    if (!/\.(chordpro|cho|chopro|pro|txt)$/i.test(f.getName())) continue;
    try { if (yes.test(f.getBlob().getDataAsString())) ids.push(f.getId()); } catch (e) {}
  }
  c.put('aiChords', JSON.stringify(ids), 600);
  return { ok: true, ids: ids };
}
// ------------------------------------------------------------------ Topical Index: search by meaning
// Google's Gemini embedding model turns text into numbers that capture what it means. Each topic (its name and related
// words, sent by the app) is turned into numbers once and kept in the TopicVectors tab; a search is turned into numbers
// the same way, and the topics closest in meaning come back. Needs the script property GEMINI_KEY (a Gemini API key from
// aistudio.google.com). Answers are kept 6 hours, and at most 800 new searches a day are sent (the free allowance).
var TVHEAD = ['Set', 'Topic', 'Vector'], GEMINI_EMBED = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-embedding-001';
function gemEmbed_(key, texts, task, titles) {
  var r = UrlFetchApp.fetch(GEMINI_EMBED + ':batchEmbedContents', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ requests: texts.map(function (t, i) {
      var q = { model: 'models/gemini-embedding-001', content: { parts: [{ text: t }] }, taskType: task, outputDimensionality: 768 };
      if (titles) q.title = titles[i];
      return q;
    }) }) });
  if (r.getResponseCode() !== 200) throw new Error('Gemini ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
  return JSON.parse(r.getContentText()).embeddings.map(function (e) {   // made length 1, then kept as one byte a number
    var v = e.values, n = Math.sqrt(v.reduce(function (a, x) { return a + x * x; }, 0)) || 1;
    return v.map(function (x) { return x / n; });
  });
}
function vecPack_(v) { return Utilities.base64Encode(v.map(function (x) { var b = Math.max(-127, Math.min(127, Math.round(x * 400))); return b; })); }
function vecUnpack_(s) { return Utilities.base64Decode(s).map(function (b) { return b / 400; }); }
function topicVectors_(key, set, topics) {
  var c = CacheService.getScriptCache(), hit = c.get('tv:' + set); if (hit) return JSON.parse(hit);
  var sh = tab_('TopicVectors', TVHEAD), n = sh.getLastRow() - 1, rows = n > 0 ? sh.getRange(2, 1, n, 3).getValues() : [];
  var have = rows.filter(function (r) { return r[0] === set; }).map(function (r) { return [r[1], r[2]]; });
  if (!have.length) {
    if (!topics) return null;   // the app sends its topics when asked
    var lock = LockService.getScriptLock(); lock.waitLock(30000);
    try {
      var vs = [];
      for (var i = 0; i < topics.length; i += 50) vs = vs.concat(gemEmbed_(key, topics.slice(i, i + 50).map(function (t) { return t[1]; }), 'RETRIEVAL_DOCUMENT', topics.slice(i, i + 50).map(function (t) { return t[0]; })));
      have = topics.map(function (t, i) { return [t[0], vecPack_(vs[i])]; });
      if (n > 0) sh.getRange(2, 1, n, 3).clearContent();
      sh.getRange(2, 1, have.length, 3).setValues(have.map(function (h) { return [set, h[0], h[1]]; }));
    } finally { lock.releaseLock(); }
  }
  try { c.put('tv:' + set, JSON.stringify(have), 21600); } catch (e) {}
  return have;
}
function topicMeaning_(d) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY'); if (!key) return { ok: false, nokey: true };
  var q = String(d.q || '').toLowerCase().replace(/\s+/g, ' ').trim().slice(0, 120), set = String(d.set || '').slice(0, 40);
  if (q.length < 3 || !set) return { ok: true, topics: [] };
  var c = CacheService.getScriptCache(), ck = 'tq2:' + set + ':' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, q));
  var hit = c.get(ck); if (hit) return { ok: true, topics: JSON.parse(hit) };
  var tv = topicVectors_(key, set, Array.isArray(d.topics) ? d.topics.slice(0, 300).map(function (t) { return [String(t[0]).slice(0, 100), String(t[1]).slice(0, 1000)]; }) : null);
  if (!tv) return { ok: false, needTopics: true };
  var day = 'tqn:' + Utilities.formatDate(new Date(), 'America/Los_Angeles', 'yyyyMMdd'), used = +(c.get(day) || 0);
  if (used >= 800) return { ok: false, limit: true };
  c.put(day, String(used + 1), 90000);
  var qv;
  try { qv = gemEmbed_(key, [q], 'RETRIEVAL_QUERY')[0]; } catch (e) { return { ok: false, busy: /Gemini 429/.test(e.message), error: e.message }; }
  var all = tv.map(function (t) { var v = vecUnpack_(t[1]), s = 0; for (var i = 0; i < v.length; i++) s += v[i] * qv[i]; return [t[0], s]; });
  // closeness alone doesn't tell a real match from noise (every topic scores about the same for "asdfgh"), so each comes
  // with how far it stands above the rest: z, in standard deviations from the average topic
  var mean = all.reduce(function (a, t) { return a + t[1]; }, 0) / all.length;
  var sd = Math.sqrt(all.reduce(function (a, t) { return a + (t[1] - mean) * (t[1] - mean); }, 0) / all.length) || 1;
  var out = all.sort(function (a, b) { return b[1] - a[1]; }).slice(0, 12)
    .map(function (t) { return [t[0], Math.round(t[1] * 1000) / 1000, Math.round((t[1] - mean) / sd * 100) / 100]; });
  c.put(ck, JSON.stringify(out), 21600);
  return { ok: true, topics: out };
}
// the Super Admin: the usage rows before a day are deleted (e.g. the estimates from before time in the app was measured)
function activityClear_(d) {
  var before = String(d.before || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(before)) return { ok: false, error: 'Give a day (yyyy-mm-dd).' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(ACT, ACTHEAD), n = sh.getLastRow() - 1; if (n < 1) return { ok: true, deleted: 0 };
    var v = sh.getRange(2, 1, n, 1).getValues(), gone = 0;
    for (var i = v.length - 1; i >= 0; i--) {   // from the bottom up, a run of rows at a time
      if (!(day_(v[i][0]) < before)) continue;
      var j = i; while (j > 0 && day_(v[j - 1][0]) < before) j--;
      sh.deleteRows(j + 2, i - j + 1); gone += i - j + 1; i = j;
    }
    return { ok: true, deleted: gone };
  } finally { lock.releaseLock(); }
}
function activityStats_() {
  var tz = Session.getScriptTimeZone(), dayOf = function (ms) { return Utilities.formatDate(new Date(ms), tz, 'yyyy-MM-dd'); };
  var nowMs = Date.now(), d7 = dayOf(nowMs - 6 * 864e5), d30 = dayOf(nowMs - 29 * 864e5);
  var sh = tab_(ACT, ACTHEAD), n = sh.getLastRow() - 1, rows = n > 0 ? sh.getRange(2, 1, n, Math.min(ACTHEAD.length, sh.getLastColumn())).getValues() : [];
  var by = {}, daily = {}, dayMin = {}, dayReq = {}, dayUse = {};   // dayUse: minutes the app measured   // dayMin / dayReq: day -> username -> minutes / requests
  rows.forEach(function (r) {
    var day = day_(r[0]).replace(/^'/, ''), u = String(r[1]); if (!u || !day) return;
    var x = by[u] = by[u] || { days: 0, days7: 0, days30: 0, spans30: 0, first: '', last: '', apps: {} };
    x.days++; if (day >= d7) x.days7++;
    if (day >= d30) { x.days30++; x.spans30 += Number(r[6]) || 0; (daily[day] = daily[day] || {})[u] = 1;
      var dm = dayMin[day] = dayMin[day] || {}; dm[u] = (dm[u] || 0) + (Number(r[6]) || 0) * 10;
      if (Number(r[8])) { var dq = dayReq[day] = dayReq[day] || {}; dq[u] = (dq[u] || 0) + Number(r[8]); }
      if (Number(r[9])) { var du = dayUse[day] = dayUse[day] || {}; du[u] = (du[u] || 0) + Math.round(Number(r[9]) / 60); x.used30 = (x.used30 || 0) + Number(r[9]); } }
    var f = r[4] instanceof Date ? r[4].toISOString() : '', l = r[5] instanceof Date ? r[5].toISOString() : '';
    if (f && (!x.first || f < x.first)) x.first = f;
    if (l && (!x.last || l > x.last)) { x.last = l; }
    String(r[7] || '').split(' · ').forEach(function (a) { if (a) x.apps[a] = day; });
  });
  var cm = {}; churches_().forEach(function (c) { cm[c.id] = c; });
  var users = users_().filter(function (u) { return u.username.indexOf('visitor_') !== 0; }).map(function (u) {
    var x = by[u.username] || { days: 0, days7: 0, days30: 0, spans30: 0, first: '', last: '', apps: {} };
    var apps = Object.keys(x.apps).sort(function (a, b) { return x.apps[b] < x.apps[a] ? -1 : 1; });
    return { username: u.username, name: u.name, church: (cm[u.church] || {}).name || u.church, admin: u.admin, disabled: u.disabled, guest: u.guest,
      lastSeen: x.last, firstSeen: x.first, lastLogin: u.lastLogin ? new Date(u.lastLogin).toISOString() : '',
      days: x.days, days7: x.days7, days30: x.days30, minutes30: x.spans30 * 10, used30: Math.round((x.used30 || 0) / 60), apps: apps };
  });
  var out = []; for (var i = 29; i >= 0; i--) { var dd = dayOf(nowMs - i * 864e5); out.push({ day: dd, n: Object.keys(daily[dd] || {}).length, m: dayMin[dd] || {}, q: dayReq[dd] || {}, u: dayUse[dd] || {} }); }
  return { ok: true, users: users, daily: out, since: rows.length ? day_(rows[0][0]).replace(/^'/, '') : '' };
}

// ------------------------------------------------------------------ request handling
function doGet() { return json_({ ok: true, app: 'MMC SongPoint server', version: 136 }); }

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Bad request' }); }
  try {
    slideNotify_ = [];
    var out = handle_(d);
    // pushes ntfy turned away (it limits by address, and Google's servers are shared): the app that asked sends them
    if (slideNotify_.length && out && typeof out === 'object') out.notify = slideNotify_;
    return json_(out);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function handle_(d) {
  var a = d.action;
  if (a === 'status') return { ok: true, needsSetup: users_().length === 0 };
  if (a === 'setup') return setupAdmin_(d);
  if (a === 'login') return login_(d);
  if (a === 'visitorJoin') return visitorJoin_(d);
  if (a === 'listByLink') return listByLink_(d);   // a link someone sent: anyone can see that list
  // the shareable listening page (…/?listen): no account, it only needs to know which MIDI files are approved
  if (a === 'midiApproved') return { ok: true, reviewed: mp3Reviewed_() };
  // …and the hymnals' scores (SFP, Zion's Praises, Christian Hymnal), shown with the music: not ones marked copyrighted
  if (d.listen && a === 'scoresIndex') return scoresIndex_({});
  if (d.listen && a === 'scoreXml') {
    var bk = String(d.book || ''), no = String(d.num || '').replace(/^0+/, '');
    if (!/^(sfp|zp|ch)$/.test(bk)) return { ok: false, error: 'Not available here.' };
    var ix = scoresIndex_({}), cr = (ix.copyright || []).filter(function (r) { return String(r.book).toLowerCase().replace(/[^a-z]/g, '').replace(/^(songsoffaithandpraise)$/, 'sfp').replace(/^zions?praises$/, 'zp').replace(/^christianhymnal$/, 'ch') === bk && r.no === no && /^(yes|likely|copyright)/i.test(String(r.status || '')); });
    if (cr.length) return { ok: false, error: 'Not available here.' };
    return scoreXml_({ book: bk, num: no, mod: d.mod });
  }

  var me = checkToken_(d.token);
  if (!me) return { ok: false, error: 'Please sign in again.', signedOut: true };
  touch_(me, d);   // when each person last used the app (Activity tab)
  if (a === 'useTime') return useTime_(me, d);
  if (a === 'aiChords') return aiChords_();
  if (a === 'topicMeaning') return topicMeaning_(d);
  if (a === 'me') return { ok: true, user: publicUser_(me), church: churchPublic_(church_(me.church)) };
  if (me.visitor && VISITOR_OK.indexOf(a) < 0) return { ok: false, error: 'Visitors can only follow the performance.' };
  if (me.visitor && a === 'perfJoin' && String(d.code || '').replace(/\D/g, '') !== me.username.slice(8)) return { ok: false, error: 'Visitors can only follow the performance they joined.' };
  if (me.guest && GUEST_BLOCKED.indexOf(a) >= 0) return { ok: false, error: 'The guest account can view songs and follow along, but can\'t change things.' };
  if (a === 'changePassword') return changePassword_(me, d);
  if (me.mustChange) return { ok: false, error: 'Please choose a new password first.', mustChange: true };
  if (a === 'log') return log_(me, d);
  if (a === 'usage') return usage_(me, d);
  if (a === 'buildSlides') return buildSlides_(me, d);
  if (a === 'slidesExists') return slidesExists_(me, d);
  if (a === 'replaceSlides') return replaceSlides_(me, d);
  if (a === 'finalizeSlides') return finalizeSlides_(me, d);
  if (a === 'bugReport') return bugReport_(me, d);
  if (a === 'getTextDocs') return { ok: true, textDocs: textDocs_() };
  if (a === 'getKnown') return { ok: true, known: known_(me.church) };
  if (a === 'verseCounts') return verseCounts_();
  if (a === 'favsSync') return favsSync_(me, d);
  if (a === 'playlistsSync') return playlistsSync_(me, d);   // this person's playlists (kept per user, on every device)   // this person's favorite songs (kept per user, on every device)
  if (a === 'getKeyChecks') return { ok: true, keys: keyChecks_(me.church), starts: startNotes_(me.church) };
  if (a === 'churchChords') return { ok: true, chords: churchChords_(me.church) };
  if (a === 'mp3Approved') return { ok: true, reviewed: mp3Reviewed_() };
  if (a === 'slidesApproved') return { ok: true, approved: slidesApproved_() };
  if (a === 'slideSections') return { ok: true, sections: slideSections_() };
  if (a === 'file') return file_(d);
  if (a === 'slideDeck') return slideDeck_(d);
  if (a === 'slideUpload') return slideUpload_(me, d);
  if (a === 'slideLive') return slideLive_(d);
  if (a === 'slideOffice') return slideOffice_(d);
  if (a === 'deckFile') return deckFile_(d);
  // chord sheets are shared by every church: only Martindale's admins and the Super Admin replace them
  if (a === 'chordUpload') return me.super || me.admin ? chordUpload_(me, d) : { ok: false, error: 'Only admins can change chord sheets.' };
  if (a === 'listsGet') return listsGet_(me);
  if (a === 'listSave') return listSave_(me, d);
  if (a === 'listKey') return listKey_(me, d);
  if (a === 'listDelete') return listDelete_(me, d);
  if (a === 'listShare') return listShare_(me, d);
  if (a === 'listLink') return listLink_(me, d);
  if (a === 'listPeople') return { ok: true, people: users_().filter(function (u) { return !u.disabled && !u.guest && u.church === me.church; }).map(function (u) { return { username: u.username, name: u.name }; }) };
  if (a === 'listsImport') return listsImport_(me, d);
  if (a === 'perfHost') return perfHost_(me, d);
  if (a === 'perfCode') return perfCode_(me, d);
  if (a === 'perfJoin') return perfJoin_(d);
  if (a === 'perfSend') return perfSend_(d);
  if (a === 'perfPoll') return perfPoll_(d);
  if (a === 'perfState') return perfState_(d);
  if (a === 'perfEnd') return perfEnd_(d);
  if (a === 'perfMine') return perfMine_(me);
  if (a === 'perfRemote') return perfRemote_(me, d);
  if (a === 'perfRemoteCode') return perfRemoteCode_(d);
  if (a === 'perfChurch') return perfChurch_(me);
  if (a === 'slideImagesIndex') return slideImagesIndex_();
  if (a === 'slideChordsIndex') return { ok: true, index: slideChordsIndex_() };
  if (a === 'slideChordsGet') return slideChordsGet_(d);
  if (a === 'getArrangements') return { ok: true, arrangements: arrangements_(me.church) };
  if (a === 'setArrangement') return setArrangement_(me, d);
  if (a === 'deleteArrangement') return deleteArrangement_(me, d);

  if (a === 'scoreSlurs') return scoreSlurs_(d);   // for MIDI playback: which notes of each part are sung on one breath
  if (a === 'topicsFile') return topicsFile_(d);   // the Topical Index spreadsheet in the SongPoint folder
  if (a === 'tuneFile') return homeXlsx_('Hymn tune index.xlsx', d);   // songs that share a melody (tune groups)
  if (a === 'firstLinesFile') return homeXlsx_('First Lines.xlsx', d);   // the first words of each song (search by words)
  if (a === 'getSettings') return { ok: true, settings: settings_(me) };   // this church's settings (the CCLI license number)
  // Super Admin: the churches (books, colour, app name) and which church each person belongs to
  if (a === 'listChurches') return me.super ? { ok: true, churches: churches_().map(churchPublic_) } : { ok: false, error: 'Only the Super Admin can do that.' };
  if (a === 'saveChurch') return me.super ? saveChurch_(d) : { ok: false, error: 'Only the Super Admin can do that.' };
  if (a === 'setUserChurch') return me.super ? setUserChurch_(d) : { ok: false, error: 'Only the Super Admin can do that.' };
  if (a === 'getTuneMains') return { ok: true, mains: tuneMains_(), hidden: tuneHidden_() };
  if (a === 'setTuneHidden') return setTuneHidden_(me, d);
  if (a === 'mp3IssueAdd') return mp3IssueAdd_(me, d);   // anyone signed in can flag a problem with a track (their name is saved with it)
  // notes on problems with a chord sheet (anyone signed in; their own, or an admin, can remove one)
  if (a === 'chordIssues') return { ok: true, issues: chordIssues_(d.fileId) };
  if (a === 'chordIssueAdd') return chordIssueAdd_(me, d);
  if (a === 'chordIssueDelete') return chordIssueDelete_(me, d);
  // import lists (each church's own, and a private one per person) and songs shared between people
  if (a === 'importLists') return importLists_(me);
  if (a === 'shareSong') return shareSong_(me, d);
  if (a === 'sharedSongs') return { ok: true, shared: sharedFor_(me) };
  if (a === 'sharedAdd') return sharedAdd_(me, d);
  if (a === 'sharedDismiss') return sharedDismiss_(me, d);
  if (a === 'mySongDelete') return mySongDelete_(me, d);
  if (a === 'pushRegister') return pushRegister_(me, d);
  if (a === 'logCrash') { tab_('App Crashes', ['When', 'User', 'Device', 'Crash']).appendRow([new Date(), me.username, String(d.device || '').slice(0, 80), String(d.text || '').slice(0, 3000)]); return { ok: true }; }
  if (a === 'prayerList') return prayerList_(me);
  if (a === 'prayerEdit') return prayerEdit_(me, d);
  if (a === 'closingArrs') return { ok: true, arrs: closingArrs_(me) };
  if (!me.admin && !me.super) return { ok: false, error: 'Only admins can do that.' };
  // usage records, the library check and MIDI review: the Super Admin only
  if (SUPER_ONLY.indexOf(a) >= 0 && !me.super && !(me.beta && BETA_ACTIONS.indexOf(a) >= 0)) return { ok: false, error: 'Only the Super Admin can do that.' };
  // the shared library (slides, chord sheets, …) is looked after by Martindale's admins
  if (LIBRARY_ADMIN.indexOf(a) >= 0 && !me.super && me.church !== HOME_CHURCH) return { ok: false, error: 'The song library is looked after by Martindale\'s admins.' };
  if (a === 'listUsers') return { ok: true, users: users_().filter(function (u) { return sameChurch_(me, u); }).map(publicUser_) };
  if (a === 'createUser') return createUser_(me, d);
  if (a === 'resetPassword') return resetPassword_(me, d);
  if (a === 'setAdmin') return setAdmin_(me, d);
  if (a === 'setPrayerRole') return setPrayerRole_(me, d);
  if (a === 'setDisabled') return setDisabled_(me, d);
  if (a === 'renameUser') return renameUser_(me, d);
  if (a === 'getIgnored') return { ok: true, ignored: ignored_() };
  if (a === 'setIgnored') return setIgnored_(me, d);
  if (a === 'setTextDoc') return setTextDoc_(me, d);
  if (a === 'setKnown') return setKnown_(me, d);
  if (a === 'setTuneMain') return setTuneMain_(me, d);
  if (a === 'setSetting') return setSetting_(me, d);
  if (a === 'setClosingArr') return setClosingArr_(me, d);
  if (a === 'setKeyCheck') return setKeyCheck_(me, d);
  if (a === 'setStartNote') return setStartNote_(me, d);
  if (a === 'chordRevert') return chordRevert_(me, d);
  if (a === 'chordPush') return me.super ? chordPush_(me, d) : { ok: false, error: 'Only the Super Admin can change the shared chord sheets.' };
  if (a === 'setSlidesApproved') return setSlidesApproved_(me, d);
  if (a === 'setSlideSections') return setSlideSections_(me, d);
  if (a === 'importListCreate') return importListCreate_(me, d);
  if (a === 'setUserList') return setUserList_(me, d);
  if (a === 'setUserBooks') return setUserBooks_(me, d);
  if (a === 'setPhoto') return setPhoto_(me, d);
  if (a === 'setChurchLogo') return setChurchLogo_(me, d);
  if (a === 'aiKey') return aiSetKey_(me, d);   // scores from sheet music (Claude)
  if (a === 'aiScores') return aiScores_(me, d);
  if (a === 'aiScoreStart') { try { return aiScoreStart_(me, d); } catch (e) { return { ok: false, error: String(e.message || e) }; } }
  if (a === 'aiScoreDraft') return aiScoreDraft_(me, d);
  if (a === 'aiScoreSave') return aiScoreSave_(me, d);
  if (a === 'aiScoreMidi') { var xm = aiJob_(d, me); if (!xm || !xm.midi) return { ok: false, error: 'No MIDI for that.' }; return { ok: true, data: Utilities.base64Encode(DriveApp.getFileById(xm.midi).getBlob().getBytes()) }; }
  if (a === 'aiScoreApprove') return aiScoreApprove_(me, d);
  if (a === 'aiScoreDiscard') return aiScoreDiscard_(me, d);
  if (a === 'ssImport') return ssImport_(me, d);   // SongSelect downloads -> chord sheet, sheet music and slides
  if (a === 'ssImages') return ssImages_(d);
  if (a === 'ssInbox') return ssInbox_(me, d);
  if (a === 'slideImagesRun') return slideImagesRun_(Number(d.seconds) || 240, Number(d.part) || 0, Number(d.of) || 1);
  if (a === 'slideChordsSave') return slideChordsSave_(me, d);
  if (a === 'chordSave') return chordSave_(me, d);
  if (a === 'slideImagesIndexBuild') return slideImagesIndexBuild_();
  if (a === 'slideImagesShare') return slideImagesShare_(Number(d.seconds) || 240, Number(d.part) || 0, Number(d.of) || 1);
  if (a === 'slideImagesStatus') return slideImagesStatus_();
  if (a === 'verseCountsBuild') return verseCountsBuild_(Number(d.seconds) || 240);
  if (a === 'slideImagesDedupe') return slideImagesDedupe_(Number(d.seconds) || 240, !!d.dry, Number(d.part) || 0, Number(d.of) || 1);
  if (a === 'mp3Issues') return { ok: true, issues: mp3Issues_(), reviewed: mp3Reviewed_() };
  if (a === 'mp3Review') return mp3Review_(me, d);
  if (a === 'mp3IssueAdd') return mp3IssueAdd_(me, d);
  if (a === 'mp3IssueDelete') return mp3IssueDelete_(me, d);
  if (a === 'logRecords') return logRecords_(me);
  if (a === 'activityStats') return activityStats_();
  if (a === 'activityClear') return activityClear_(d);
  if (a === 'scoresIndex') return scoresIndex_(d);
  if (a === 'scoreXml') return scoreXml_(d);
  if (a === 'slideQueue') return slideQueue_();
  if (a === 'slideQueueSet') return slideQueueSet_(d);
  if (a === 'slideFix') return slideFix_(me, d);
  if (a === 'slideFixes') return slideFixes_();
  if (a === 'slideQueueNotify') return slideQueueNotify_(d);
  if (a === 'archiveFiles') return archiveFiles_(me, d);
  if (a === 'restoreFiles') return restoreFiles_(d);
  if (a === 'deleteLog') return deleteLog_(me, d);
  return { ok: false, error: 'Unknown action' };
}

function setupAdmin_(d) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (users_().length) return { ok: false, error: 'Setup is already done. Please sign in.' };
    var username = String(d.username || '').trim().toLowerCase();
    if (!validUsername_(username)) return { ok: false, error: 'Usernames use 2–30 letters, numbers, dots or dashes.' };
    if (!validPassword_(d.password)) return { ok: false, error: 'Enter a password.' };
    var salt = newSalt_();
    var u = { username: username, name: String(d.name || username).trim().slice(0, 40), admin: true, salt: salt,
      hash: hash_(d.password, salt), mustChange: false, created: new Date(), lastLogin: new Date(), validAfter: 0, disabled: false };
    saveUser_(u);
    return { ok: true, token: token_(username), user: publicUser_(u), church: churchPublic_(church_(u.church || HOME_CHURCH)) };
  } finally { lock.releaseLock(); }
}

function login_(d) {
  var username = String(d.username || '').trim().toLowerCase();
  if (tooManyTries_(username)) return { ok: false, error: 'Too many tries. Wait 10 minutes and try again.' };
  var u = findUser_(username);
  if (!u || u.disabled || !sameText_(hash_(String(d.password || ''), u.salt), u.hash)) {
    failed_(username);
    Utilities.sleep(700);
    return { ok: false, error: 'Wrong username or password.' };
  }
  u.lastLogin = new Date(); saveUser_(u);
  return { ok: true, token: token_(u.username), user: publicUser_(u), church: churchPublic_(church_(u.church)) };
}

function changePassword_(me, d) {
  if (!sameText_(hash_(String(d.current || ''), me.salt), me.hash)) return { ok: false, error: 'Your current password isn\'t right.' };
  if (!validPassword_(d.password)) return { ok: false, error: 'Enter a password.' };
  me.salt = newSalt_(); me.hash = hash_(d.password, me.salt); me.mustChange = false;
  me.validAfter = Date.now() - 1; saveUser_(me);           // signs out other devices
  return { ok: true, token: token_(me.username), user: publicUser_(me) };
}

function createUser_(me, d) {
  var church = me.super && d.church && churches_().some(function (c) { return c.id === d.church; }) ? String(d.church) : me.church;
  var username = String(d.username || '').trim().toLowerCase();
  if (!validUsername_(username)) return { ok: false, error: 'Usernames use 2–30 letters, numbers, dots or dashes.' };
  if (findUser_(username)) return { ok: false, error: 'That username is taken.' };
  var chosen = d.password != null && String(d.password) !== '';
  if (chosen && !validPassword_(d.password)) return { ok: false, error: 'Enter a password.' };
  var temp = chosen ? String(d.password) : tempPassword_(), salt = newSalt_(), must = chosen ? d.mustChange !== false : true;
  if (d.guest) must = false;   // a shared password: nobody changes it
  saveUser_({ username: username, name: String(d.name || username).trim().slice(0, 40), admin: !d.guest && !!d.admin, guest: !!d.guest, salt: salt,
    hash: hash_(temp, salt), mustChange: must, created: new Date(), lastLogin: '', validAfter: 0, disabled: false, church: church });
  return { ok: true, username: username, tempPassword: chosen ? '' : temp, mustChange: must };
}

function resetPassword_(me, d) {
  var u = findUser_(d.username);
  if (!u || !sameChurch_(me, u)) return { ok: false, error: 'No such user.' };
  var temp = tempPassword_();
  u.salt = newSalt_(); u.hash = hash_(temp, u.salt); u.mustChange = !u.guest; u.validAfter = Date.now();
  saveUser_(u);
  return { ok: true, username: u.username, tempPassword: temp };
}

function setAdmin_(me, d) {
  var u = findUser_(d.username);
  if (!u || !sameChurch_(me, u)) return { ok: false, error: 'No such user.' };
  if (!d.admin && users_().filter(function (x) { return x.admin && !x.disabled && x.church === u.church; }).length <= 1 && u.admin && !me.super)
    return { ok: false, error: 'There has to be at least one admin.' };
  if (u.guest && d.admin) return { ok: false, error: 'The guest account can\'t be an admin.' };
  u.admin = !!d.admin; saveUser_(u);
  return { ok: true };
}

// who may add prayer requests: '' (no one but these), 'add' (as well as everything else), 'secretary' (only the prayer screen)
function setPrayerRole_(me, d) {
  var u = findUser_(d.username);
  if (!u || !sameChurch_(me, u)) return { ok: false, error: 'No such user.' };
  if (u.guest) return { ok: false, error: 'The guest account can\'t add prayer requests.' };
  u.prayer = /^(add|secretary)$/.test(String(d.role || '')) ? String(d.role) : ''; saveUser_(u);
  return { ok: true };
}

function setDisabled_(me, d) {
  var u = findUser_(d.username);
  if (!u || !sameChurch_(me, u)) return { ok: false, error: 'No such user.' };
  if (u.username === me.username) return { ok: false, error: 'You can\'t turn off your own account.' };
  u.disabled = !!d.disabled; u.validAfter = Date.now(); saveUser_(u);
  return { ok: true };
}

// ------------------------------------------------------------------ log
function appendRows_(rows) {
  if (!rows.length) return;
  var sh = logTab_();
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
  sh.getRange(2, 2, sh.getLastRow() - 1, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(2, 10, sh.getLastRow() - 1, 1).setNumberFormat('@');
}
function rowsFor_(me, x) {
  var songs = x.songs && x.songs.length ? x.songs : [null];
  return songs.map(function (s, i) {
    return [new Date(x.at || Date.now()), x.dateUsed || '', me.name, x.event || '', x.noteTitle || '', x.noteId || '',
      x.version || '', s ? i + 1 : '', s ? s.book || '' : '', s ? String(s.number || '') : '', s ? s.title || '' : '',
      s ? s.key || '' : '', x.device || '', x.comment || '', x.id || '', me.username];
  });
}
function log_(me, d) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = logTab_(), seen = {}, last = sh.getLastRow();
    if (last > 1) {
      var start = Math.max(2, last - 3000);
      sh.getRange(start, 15, last - start + 1, 1).getValues().forEach(function (r) { seen[r[0]] = true; });
    }
    var rows = [], done = [];
    (d.entries || []).forEach(function (x) {
      done.push(x.id);
      if (!seen[x.id]) rows = rows.concat(rowsFor_(me, x));
    });
    appendRows_(rows);
    return { ok: true, saved: done, rows: rows.length };
  } finally { lock.releaseLock(); }
}

function day_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v || '');
}

function usage_(me, d) {
  var everyone = me.admin && d.scope === 'all', cm = churchMap_();
  var values = logTab_().getDataRange().getValues();
  values.shift();
  values = values.filter(function (r) {
    if (r[3] !== 'note saved') return false;
    if (everyone) return rowChurch_(cm[String(r[15])]) === me.church;
    return r[15] ? String(r[15]) === me.username : String(r[2]) === me.name;
  });
  var latest = {};
  values.forEach(function (r) { var v = Number(r[6]) || 0; if (latest[r[5]] === undefined || v > latest[r[5]]) latest[r[5]] = v; });
  var songs = {}, notes = {};
  values.forEach(function (r) {
    if ((Number(r[6]) || 0) !== latest[r[5]]) return;
    var date = day_(r[1]);
    var n = notes[r[5]] || (notes[r[5]] = { id: r[5], title: r[4], date: date, leader: r[2], username: r[15], songs: [] });
    if (!r[10]) return;
    n.songs.push({ book: r[8], number: String(r[9]), title: r[10], key: r[11] });
    var key = r[11] || (r[8] + '|' + String(r[10]).toLowerCase());
    var s = songs[key] || (songs[key] = { key: key, book: r[8], number: String(r[9]), title: r[10], count: 0, last: '', leaders: {} });
    s.count++;
    if (date > s.last) s.last = date;
    s.leaders[r[2]] = (s.leaders[r[2]] || 0) + 1;
  });
  var list = Object.keys(songs).map(function (k) { return songs[k]; });
  list.sort(function (a, b) { return b.count - a.count || (a.last < b.last ? 1 : -1); });
  var nl = Object.keys(notes).map(function (k) { return notes[k]; });
  nl.sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : 0; });
  return { ok: true, scope: everyone ? 'all' : 'me', songs: list, notes: nl, updated: new Date().toISOString() };
}

// ------------------------------------------------------------------ PowerPoint builder
function home_() {
  var parents = DriveApp.getFileById(ss_().getId()).getParents();
  return parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
}
function folder_(name) {
  var home = home_(), it = home.getFoldersByName(name);
  return it.hasNext() ? it.next() : home.createFolder(name);
}
function auth_() { return { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }; }

/** Google Slides copy of a .ppt/.pptx in Drive (converted once, reused until the source changes). */
function converted_(fileId) {
  var src = DriveApp.getFileById(fileId), updated = src.getLastUpdated().getTime();
  var sh = tab_(CACHE, ['Source ID', 'Source updated', 'Converted ID', 'Name']);
  var v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === fileId && Number(v[i][1]) === updated) {
      try { if (!DriveApp.getFileById(v[i][2]).isTrashed()) return v[i][2]; } catch (e) { /* gone: convert again */ }
    }
  }
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + fileId + '/copy?supportsAllDrives=true&fields=id', {
    method: 'post', contentType: 'application/json', headers: auth_(), muteHttpExceptions: true,
    payload: JSON.stringify({ name: src.getName().replace(/\.pptx?$/i, ''), mimeType: 'application/vnd.google-apps.presentation',
      parents: [folder_('SongPoint slide cache').getId()] })
  });
  if (r.getResponseCode() !== 200) throw new Error('Could not convert ' + src.getName() + ': ' + r.getContentText().slice(0, 200));
  var id = JSON.parse(r.getContentText()).id;
  sh.appendRow([fileId, updated, id, src.getName()]);
  return id;
}

function slidesBase_(me, title) {
  return title + ' (' + String(me.name || me.username).replace(/[\\/:*?"<>|]+/g, ' ').trim() + ')';
}
/** Is there already a PowerPoint with this name (title + leader) in the PowerPoint Presentations folder? */
function slidesExists_(me, d) {
  var title = String(d.title || 'SongPoint').replace(/[\\/:*?"<>|]+/g, ' ').trim().slice(0, 80) || 'SongPoint';
  var name = slidesBase_(me, title) + '.pptx', dest;
  try { dest = DriveApp.getFolderById(SHARED_SLIDES_FOLDER); } catch (e) { dest = folder_('SongPoint Slideshows'); }
  return { ok: true, exists: dest.getFilesByName(name).hasNext(), name: name };
}
/** After a build saved "Name (2).pptx": replace the older "Name.pptx" with it (old one goes to Drive's trash). */
function replaceSlides_(me, d) {
  var file = DriveApp.getFileById(String(d.fileId || '')), name = String(d.name || '');
  if (!/\.pptx$/i.test(name) || !/\.pptx$/i.test(file.getName())) return { ok: false, error: 'Not a PowerPoint.' };
  var parents = file.getParents(); if (!parents.hasNext()) return { ok: false, error: 'File has no folder.' };
  var folder = parents.next(), old = folder.getFilesByName(name), n = 0;
  while (old.hasNext()) { var f = old.next(); if (f.getId() !== file.getId()) { f.setTrashed(true); n++; } }
  file.setName(name);
  return { ok: true, name: name, replaced: n };
}
/** Moves a parked PowerPoint into the shared folder: 'replace' trashes the older same-named file(s) first,
    otherwise it's saved alongside as "Name (2).pptx", "(3)"... */
function finalizeSlides_(me, d) {
  var file = DriveApp.getFileById(String(d.fileId || '')), want = String(d.name || file.getName());
  if (!/\.pptx$/i.test(want)) return { ok: false, error: 'Not a PowerPoint.' };
  var dest; try { dest = DriveApp.getFolderById(SHARED_SLIDES_FOLDER); dest.getName(); } catch (e) { dest = folder_('SongPoint Slideshows'); }
  var name = want, base = want.replace(/\.pptx$/i, ''), trashed = 0;
  if (d.mode === 'replace') {
    var old = dest.getFilesByName(want);
    while (old.hasNext()) { var f = old.next(); if (f.getId() !== file.getId()) { f.setTrashed(true); trashed++; } }
  } else {
    for (var k = 2; dest.getFilesByName(name).hasNext() && k < 200; k++) name = base + ' (' + k + ').pptx';
  }
  file.setName(name);
  file.moveTo(dest);
  return { ok: true, name: name, replaced: trashed };
}
/** Editor test for finalizeSlides_ (makes and cleans up a small dummy file). */
function testFinalize() {
  var me = { name: 'Test', username: 'test' }, work = folder_('SongPoint slide cache');
  var a = DriveApp.getFolderById(SHARED_SLIDES_FOLDER).createFile('zz-songpoint-test.pptx', 'old', 'application/octet-stream');
  var b = work.createFile('zz-songpoint-test.pptx', 'new', 'application/octet-stream');
  var r = finalizeSlides_(me, { fileId: b.getId(), name: 'zz-songpoint-test.pptx', mode: 'replace' });
  var ok = a.isTrashed() && DriveApp.getFileById(b.getId()).getParents().next().getId() === SHARED_SLIDES_FOLDER && r.name === 'zz-songpoint-test.pptx';
  DriveApp.getFileById(b.getId()).setTrashed(true);
  if (!ok) throw new Error('finalize test failed: ' + JSON.stringify(r));
  return 'finalize ok';
}
function buildSlides_(me, d) {
  var files = (d.files || []).filter(function (f) { return f && f.id; });
  if (!files.length) return { ok: false, error: 'None of these songs have slides yet.' };
  if (files.length > 40) return { ok: false, error: 'That\'s too many songs for one slideshow (max 40).' };
  var title = String(d.title || 'SongPoint').replace(/[\\/:*?"<>|]+/g, ' ').trim().slice(0, 80) || 'SongPoint';
  var ids = files.map(function (f) { return converted_(f.id); });
  var work = folder_('SongPoint slide cache');           // temporary working copy (thrown away below)
  var copy = DriveApp.getFileById(ids[0]).makeCopy(title + ' (building)', work);
  var pres = SlidesApp.openById(copy.getId());
  for (var i = 1; i < ids.length; i++) {
    SlidesApp.openById(ids[i]).getSlides().forEach(function (s) { pres.appendSlide(s); });
  }
  pres.saveAndClose();
  var resp = UrlFetchApp.fetch('https://docs.google.com/presentation/d/' + copy.getId() + '/export/pptx',
    { headers: auth_(), muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) throw new Error('Export failed (' + resp.getResponseCode() + ')');
  // Save to the shared "PowerPoint Presentations" folder as "Title (Leader).pptx"; only if that fails, fall back to
  // SongPoint Slideshows. A file with the same name is replaced if the user chose that, otherwise numbered (2), (3)...
  var dest, shared = 'ok';
  try { dest = DriveApp.getFolderById(SHARED_SLIDES_FOLDER); dest.getName(); }
  catch (e) { shared = String(e && e.message || e); dest = folder_('SongPoint Slideshows'); }
  var base = slidesBase_(me, title), name = base + '.pptx', pending = false;
  // Same name already there? Don't touch the shared folder yet: park the new file in the working folder and let
  // the app ask "Replace or keep both?" (finalizeSlides_ then moves it in).
  if (dest.getFilesByName(name).hasNext()) pending = true;
  var blob = resp.getBlob().setName(name)
    .setContentType('application/vnd.openxmlformats-officedocument.presentationml.presentation');
  var saved = (pending ? work : dest).createFile(blob);
  copy.setTrashed(true);
  if (!d.noLog) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    appendRows_(rowsFor_(me, { id: Utilities.getUuid(), at: new Date().toISOString(), event: 'slides built',
      noteTitle: d.noteTitle || title, noteId: d.noteId || '', dateUsed: d.dateUsed || '', device: d.device || '',
      comment: saved.getName(), songs: d.songs || [] }));
  } finally { lock.releaseLock(); }
  }
  return { ok: true, name: saved.getName(), wanted: base + '.pptx', pending: pending, fileId: saved.getId(), url: saved.getUrl(), size: blob.getBytes().length, shared: shared,
    data: Utilities.base64Encode(blob.getBytes()) };
}

/** Editor test: builds a slideshow from the first two files in a slides folder. */
function testBuild() {
  var folder = DriveApp.getFolderById('14piomFAoPOo8nBAOT2qs3majiEtZunLq');
  var books = folder.getFolders(), files = [];
  while (books.hasNext() && files.length < 3) {
    var it = books.next().getFiles();
    while (it.hasNext() && files.length < 3) { var f = it.next(); if (/\.pptx?$/i.test(f.getName())) files.push({ id: f.getId() }); }
  }
  var admin = users_().filter(function (u) { return u.admin; })[0] || { name: 'Test', username: 'test' };
  var r = buildSlides_(admin, { files: files, title: 'SongPoint test build', noteTitle: 'Test build', device: 'editor', noLog: true });
  Logger.log('%s: %s bytes, %s', r.name, r.size, r.url);
  return r.name;
}

// ------------------------------------------------------------------ problem reports
/** "Report a problem" from the app: a row in the Bug Reports tab, plus the voice memo saved to Drive. */
function bugReport_(me, d) {
  var text = String(d.text || '').slice(0, 5000), link = '';
  if (!text && !d.audio) return { ok: false, error: 'Type a note or record a voice memo first.' };
  if (d.audio) {
    var bytes = Utilities.base64Decode(String(d.audio));
    if (bytes.length > 15 * 1024 * 1024) return { ok: false, error: 'That voice memo is too long.' };
    var ext = /mp4|m4a|aac/.test(d.audioType || '') ? 'm4a' : /ogg/.test(d.audioType || '') ? 'ogg' : 'webm';
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm');
    var file = folder_('SongPoint Problem Reports').createFile(
      Utilities.newBlob(bytes, d.audioType || 'audio/webm', stamp + ' ' + (me.name || me.username) + '.' + ext));
    link = file.getUrl();
  }
  var sh = tab_('Bug Reports', ['Time', 'Name', 'Username', 'Problem', 'Voice memo', 'Where', 'App version', 'Device', 'Status']);
  sh.appendRow([new Date(), me.name || '', me.username, text, link, String(d.where || '').slice(0, 300),
    String(d.version || ''), String(d.device || '').slice(0, 300), 'New']);
  return { ok: true };
}

// ------------------------------------------------------------------ library check (admins)
/** Songs admins have marked "ignore" on the Library check screen (shared by all admins). */
var IGNORE = 'Library Ignore', IHEAD = ['Song', 'Title', 'Book', 'Marked by', 'When'];
function ignored_() {
  var sh = tab_(IGNORE, IHEAD), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }).filter(String);
}
function setIgnored_(me, d) {
  var key = String(d.key || ''); if (!key) return { ok: false, error: 'No song given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(IGNORE, IHEAD), n = sh.getLastRow() - 1;
    var keys = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    var i = keys.indexOf(key);
    if (d.ignored && i < 0) sh.appendRow([key, String(d.title || ''), String(d.book || ''), me.name || me.username, new Date()]);
    if (!d.ignored && i >= 0) sh.deleteRow(i + 2);
  } finally { lock.releaseLock(); }
  return { ok: true, ignored: ignored_() };
}

/** Songs admins marked "Text doc" (readings etc.): no MP3 or key expected, and the app hides the key button. */
var TEXTDOCS = 'Text Docs';
function textDocs_() {
  var sh = tab_(TEXTDOCS, IHEAD), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }).filter(String);
}
function setTextDoc_(me, d) {
  var key = String(d.key || ''); if (!key) return { ok: false, error: 'No song given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(TEXTDOCS, IHEAD), n = sh.getLastRow() - 1;
    var keys = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    var i = keys.indexOf(key);
    if (d.textDoc && i < 0) sh.appendRow([key, String(d.title || ''), String(d.book || ''), me.name || me.username, new Date()]);
    if (!d.textDoc && i >= 0) sh.deleteRow(i + 2);
  } finally { lock.releaseLock(); }
  return { ok: true, textDocs: textDocs_() };
}

/** Keys checked by an admin against the sheet music (Settings › Verify keys): song -> { key, by, at }. */
var KEYCHK = 'Key Checks', KCHEAD = ['Song', 'Key', 'Title', 'Book', 'Was', 'Checked by', 'When', 'Church'];
function keyChecks_(church) {
  var sh = tab_(KEYCHK, KCHEAD), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 8).getValues().forEach(function (r) { if (r[0] && r[1] && rowChurch_(r[7]) === church) out[String(r[0])] = { key: String(r[1]), by: String(r[5] || ''), at: r[6] ? new Date(r[6]).toISOString() : '' }; });
  return out;
}
function setKeyCheck_(me, d) {
  var song = String(d.song || ''); if (!song) return { ok: false, error: 'No song given.' };
  var key = String(d.key || '');
  if (key && !/^[A-G][b#]?$/.test(key)) return { ok: false, error: 'That isn\'t a key.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(KEYCHK, KCHEAD), n = sh.getLastRow() - 1; ensureHead_(sh, 8, 'Church');
    var keys = n > 0 ? sh.getRange(2, 1, n, 8).getValues().map(function (r) { return String(r[0]) + '|' + rowChurch_(r[7]); }) : [], i = keys.indexOf(song + '|' + me.church);
    if (!key) { if (i >= 0) sh.deleteRow(i + 2); }   // "not checked" again
    else {
      var row = [song, key, String(d.title || ''), String(d.book || ''), String(d.was || ''), me.name || me.username, new Date(), me.church];
      if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    }
  } finally { lock.releaseLock(); }
  return { ok: true, keys: keyChecks_(me.church) };
}

/** A church's own starting note for a song: semitones above (or below) do, used instead of the one read from the MIDI. */
var STARTS = 'Start Notes', STHEAD = ['Song', 'Church', 'From do', 'Title', 'By', 'When'];
function startNotes_(church) {
  var sh = tab_(STARTS, STHEAD), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 6).getValues().forEach(function (r) { if (r[0] && rowChurch_(r[1]) === church && r[2] !== '') out[String(r[0])] = Number(r[2]); });
  return out;
}
function setStartNote_(me, d) {
  var song = String(d.song || ''); if (!song) return { ok: false, error: 'No song given.' };
  var off = d.off === null || d.off === undefined || d.off === '' ? null : Math.round(Number(d.off));
  if (off !== null && !(off >= -12 && off <= 12)) return { ok: false, error: 'That isn\'t a starting note.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(STARTS, STHEAD), n = sh.getLastRow() - 1;
    var ids = n > 0 ? sh.getRange(2, 1, n, 2).getValues().map(function (r) { return String(r[0]) + '|' + rowChurch_(r[1]); }) : [], i = ids.indexOf(song + '|' + me.church);
    if (off === null) { if (i >= 0) sh.deleteRow(i + 2); }   // back to the recording's
    else {
      var row = [song, me.church, off, String(d.title || '').slice(0, 120), me.name || me.username, new Date()];
      if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    }
  } finally { lock.releaseLock(); }
  return { ok: true, starts: startNotes_(me.church) };
}

// ---- chords placed on the slide pictures (musicians' "View Slides" + Chords): one JSON file per song in "Slide Chords"
var SCH = 'Slide Chords', SCHEAD = ['Song', 'Title', 'Book', 'Status', 'Slides', 'Unsure', 'Deck ID', 'Deck modified', 'Chart ID', 'File ID', 'By', 'When'];
function slideChordsRows_() {
  var sh = tab_(SCH, SCHEAD), n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, SCHEAD.length).getValues();
}
function slideChordsIndex_() {
  var out = {};
  slideChordsRows_().forEach(function (r) { if (r[0]) out[String(r[0])] = { status: String(r[3]), slides: Number(r[4]) || 0, unsure: Number(r[5]) || 0, deck: String(r[6]), deckMod: String(r[7]), chart: String(r[8]), by: String(r[10] || ''), at: r[11] ? new Date(r[11]).toISOString() : '' }; });
  return out;
}
function slideChordsGet_(d) {
  var song = String(d.song || ''), rows = slideChordsRows_();
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === song) {
    try { return { ok: true, data: JSON.parse(DriveApp.getFileById(String(rows[i][9])).getBlob().getDataAsString()) }; }
    catch (e) { return { ok: false, error: 'Couldn\'t read the chords for that song.' }; }
  }
  return { ok: true, data: null };
}
function slideChordsSave_(me, d) {
  var song = String(d.song || ''); if (!song) return { ok: false, error: 'No song given.' };
  var status = String(d.status || '');
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var sh = tab_(SCH, SCHEAD), rows = slideChordsRows_(), i = -1;
    for (var k = 0; k < rows.length; k++) if (String(rows[k][0]) === song) { i = k; break; }
    if (status === 'delete') {
      if (i >= 0) { try { DriveApp.getFileById(String(rows[i][9])).setTrashed(true); } catch (e) {} sh.deleteRow(i + 2); }
      return { ok: true };
    }
    if (['auto', 'check', 'ok'].indexOf(status) < 0) return { ok: false, error: 'Unknown status.' };
    var data = String(d.data || ''); JSON.parse(data);
    var name = song.replace(/[\\/:*?"<>|]+/g, '_').slice(0, 150) + '.json', fileId = i >= 0 ? String(rows[i][9]) : '', f = null;
    if (fileId) { try { f = DriveApp.getFileById(fileId); f.setContent(data); } catch (e) { f = null; } }
    if (!f) { f = folder_(SCH).createFile(name, data, 'application/json'); fileId = f.getId(); }
    var row = [song, String(d.title || ''), String(d.book || ''), status, Number(d.slides) || 0, Number(d.unsure) || 0, String(d.deck || ''), "'" + String(d.deckMod || ''), String(d.chart || ''), fileId, me.name || me.username, new Date()];
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/** Slides checked by an admin (the Slides tab in the song viewer): PowerPoint file id -> who and when, and the file's date then. */
var SAPP = 'Slides Approved', SAHEAD = ['Deck ID', 'Song', 'Title', 'Book', 'Deck modified', 'Approved by', 'When'];
function slidesApproved_() {
  var sh = tab_(SAPP, SAHEAD), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 7).getValues().forEach(function (r) { if (r[0]) out[String(r[0])] = { song: String(r[1]), mod: String(r[4]), by: String(r[5] || ''), at: r[6] ? new Date(r[6]).toISOString() : '' }; });
  return out;
}
function setSlidesApproved_(me, d) {
  var deck = String(d.deck || ''); if (!deck) return { ok: false, error: 'No slides given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(SAPP, SAHEAD), n = sh.getLastRow() - 1;
    var ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [], i = ids.indexOf(deck);
    if (!d.approved) { if (i >= 0) sh.deleteRow(i + 2); }
    else {
      var row = [deck, String(d.song || ''), String(d.title || ''), String(d.book || ''), "'" + String(d.mod || ''), me.name || me.username, new Date()];
      if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    }
  } finally { lock.releaseLock(); }
  return { ok: true, approved: slidesApproved_() };
}

/** Which part of the song each slide is (Verse 1, Chorus…), set by an admin in the Slides tab: PowerPoint file id -> labels by slide. */
var SSEC = 'Slide Sections', SSHEAD = ['Deck ID', 'Song', 'Title', 'Deck modified', 'Sections', 'By', 'When'];
function slideSections_() {
  var sh = tab_(SSEC, SSHEAD), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 7).getValues().forEach(function (r) { if (r[0]) { try { out[String(r[0])] = { mod: String(r[3]), sections: JSON.parse(String(r[4] || '[]')), by: String(r[5] || '') }; } catch (e) {} } });
  return out;
}
function setSlideSections_(me, d) {
  var deck = String(d.deck || ''), secs = d.sections;
  if (!deck || !Array.isArray(secs) || secs.length > 300) return { ok: false, error: 'Nothing to save.' };
  secs = secs.map(function (x) { return String(x || '').slice(0, 40); });
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(SSEC, SSHEAD), n = sh.getLastRow() - 1;
    var ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [], i = ids.indexOf(deck);
    var row = [deck, String(d.song || ''), String(d.title || ''), "'" + String(d.mod || ''), JSON.stringify(secs), me.name || me.username, new Date()];
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/** "Songs we know" changes made in the app (on top of the list built into the app): key -> known yes/no. */
var KNOWN = 'Known Songs', KHEAD = ['Song', 'Known', 'Title', 'Book', 'Marked by', 'When', 'Church'];
function known_(church) {
  var sh = tab_(KNOWN, KHEAD), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 7).getValues().forEach(function (r) { if (r[0] && rowChurch_(r[6]) === church) out[String(r[0])] = r[1] === true || r[1] === 'TRUE'; });
  return out;
}
function setKnown_(me, d) {
  var key = String(d.key || ''); if (!key) return { ok: false, error: 'No song given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(KNOWN, KHEAD), n = sh.getLastRow() - 1; ensureHead_(sh, 7, 'Church');
    var keys = n > 0 ? sh.getRange(2, 1, n, 7).getValues().map(function (r) { return String(r[0]) + '|' + rowChurch_(r[6]); }) : [];
    var row = [key, !!d.known, String(d.title || ''), String(d.book || ''), me.name || me.username, new Date(), me.church], i = keys.indexOf(key + '|' + me.church);
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return { ok: true, known: known_(me.church) };
}

/** Favorite songs, per person: one row per user and song in the "Favorites" tab. favsSync applies the changes made in
 *  the app ({ songKey: true/false }) and returns that person's favorites. */
var FAVS = 'Favorites', FHEAD = ['User', 'Song', 'When'];
function favsSync_(me, d) {
  var ch = d.changes || {}, user = me.username, lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(FAVS, FHEAD), n = sh.getLastRow() - 1;
    var rows = n > 0 ? sh.getRange(2, 1, n, 3).getValues() : [], changed = false;
    Object.keys(ch).forEach(function (k) {
      var i = -1; for (var j = 0; j < rows.length; j++) if (String(rows[j][0]) === user && String(rows[j][1]) === k) { i = j; break; }
      if (ch[k] && i < 0) { rows.push([user, k, new Date()]); changed = true; }
      if (!ch[k] && i >= 0) { rows.splice(i, 1); changed = true; }
    });
    if (changed) {
      if (n > 0) sh.getRange(2, 1, n, 3).clearContent();
      if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
    }
    return { ok: true, favs: rows.filter(function (r) { return String(r[0]) === user; }).map(function (r) { return String(r[1]); }) };
  } finally { lock.releaseLock(); }
}

/** Playlists, per person: one row per playlist in the "Playlists" tab (its songs as a JSON list of song keys).
 *  playlistsSync takes the playlists changed in the app ({ id, name, keys, plays, rate, updated } or { id, deleted, updated }):
 *  each replaces the saved one unless that was changed later. Returns that person's playlists. */
var PLISTS = 'Playlists', PLHEAD = ['User', 'Id', 'Name', 'Songs', 'Plays', 'Rate', 'Updated', 'Deleted'];
// a playlist's songs, as many as fit in one sheet cell (50,000 characters: about 3,500 songs)
function plKeys_(keys) {
  var k = (keys || []).map(String), j = JSON.stringify(k);
  while (j.length > 49000 && k.length) { k = k.slice(0, Math.floor(k.length * 0.95)); j = JSON.stringify(k); }
  return j;
}
function playlistsSync_(me, d) {
  var ch = d.changes || [], user = me.username, lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(PLISTS, PLHEAD), n = sh.getLastRow() - 1, W = PLHEAD.length;
    var rows = n > 0 ? sh.getRange(2, 1, n, W).getValues() : [], changed = false;
    ch.forEach(function (p) {
      if (!p || !p.id) return;
      var i = -1; for (var j = 0; j < rows.length; j++) if (String(rows[j][0]) === user && String(rows[j][1]) === String(p.id)) { i = j; break; }
      var when = +p.updated || Date.now();
      if (i >= 0 && +rows[i][6] > when) return;   // changed later on another device: that one stays
      var row = [user, String(p.id), String(p.name || '').slice(0, 200), p.deleted ? '' : plKeys_(p.keys),
        p.deleted ? '' : String(p.plays || 'all'), p.deleted ? '' : (+p.rate || 1), when, p.deleted ? 'yes' : ''];
      if (i >= 0) rows[i] = row; else rows.push(row);
      changed = true;
    });
    if (changed) sh.getRange(2, 1, rows.length, W).setValues(rows);
    var mine = rows.filter(function (r) { return String(r[0]) === user && !r[7]; }).map(function (r) {
      var keys = []; try { keys = JSON.parse(r[3] || '[]'); } catch (e) {}
      var pl = String(r[4] || 'all'); return { id: String(r[1]), name: String(r[2]), keys: keys, plays: /^\d+$/.test(pl) ? +pl : pl, rate: +r[5] || 1, updated: +r[6] || 0 };
    });
    mine.sort(function (a, b) { return a.updated - b.updated; });
    return { ok: true, playlists: mine };
  } finally { lock.releaseLock(); }
}

/** Church-wide settings, set by an admin in the app: ccli = the CCLI license number (shown on each song's first slide). */
var SETTING_KEYS = ['ccli'];
function settings_(me) {
  var c = church_(me.church), out = {};
  SETTING_KEYS.forEach(function (k) { out[k] = c[k] || ''; });
  return out;
}
function setSetting_(me, d) {
  var k = String(d.key || ''); if (SETTING_KEYS.indexOf(k) < 0) return { ok: false, error: 'Unknown setting.' };
  var v = String(d.value == null ? '' : d.value).trim().slice(0, 40), list = churches_();
  var c = list.filter(function (x) { return x.id === me.church; })[0]; if (!c) return { ok: false, error: 'No church.' };
  c[k] = v; saveChurches_(list);
  return { ok: true, settings: settings_(me) };
}

/** The Closing Songs' own arrangements, per church (an admin's): song key -> { order: [{ i, label }], title, by, at }.
 *  Used only when a song is added to a slideshow from the Closing Songs list; the song's usual order isn't changed. */
function closingArrs_(me) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('closingArr:' + (me.church || HOME_CHURCH)) || '{}'); } catch (e) { return {}; } }
function setClosingArr_(me, d) {
  var key = String(d.song || '').slice(0, 200); if (!key) return { ok: false, error: 'No song given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var all = closingArrs_(me), order = Array.isArray(d.order) ? d.order.slice(0, 60).map(function (o) { return { i: +o.i || 0, label: String(o.label || '').slice(0, 60) }; }) : null;
    if (order && order.length) all[key] = { order: order, title: String(d.title || '').slice(0, 120), by: me.name || me.username, at: new Date().toISOString() };
    else delete all[key];
    PropertiesService.getScriptProperties().setProperty('closingArr:' + (me.church || HOME_CHURCH), JSON.stringify(all));
    return { ok: true, arrs: all };
  } finally { lock.releaseLock(); }
}

/** The main tune of each tune group (the hymn people know that melody by), chosen by admins: song key -> main yes/no.
 *  Kept per song, so the choice survives the tune index being made again. */
var TMAIN = 'Main Tunes', TMHEAD = ['Song', 'Main', 'Title', 'Book', 'Marked by', 'When'];
function tuneMains_() {
  var sh = tab_(TMAIN, TMHEAD), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 2).getValues().forEach(function (r) { if (r[0]) out[String(r[0])] = r[1] === true || r[1] === 'TRUE'; });
  return out;
}
// Tunes the Super Admin left out of the Index of Tunes: each a tune group's song keys (sorted, joined with " + ")
function tuneHidden_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('TUNE_HIDDEN') || '[]'); } catch (e) { return []; } }
function setTuneHidden_(me, d) {
  if (!me.super) return { ok: false, error: 'Only the Super Admin can do that.' };
  var id = String(d.id || '').slice(0, 2000); if (!id) return { ok: false, error: 'No tune given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var l = tuneHidden_().filter(function (x) { return x !== id; }); if (d.hide) l.push(id);
    PropertiesService.getScriptProperties().setProperty('TUNE_HIDDEN', JSON.stringify(l));
    return { ok: true, hidden: l };
  } finally { lock.releaseLock(); }
}
// d.key: the song; d.main: true (this is the group's main tune) or false (no choice: the app suggests one);
// d.others: the other songs in its group (no longer the main one when this one is)
function setTuneMain_(me, d) {
  var key = String(d.key || ''); if (!key) return { ok: false, error: 'No song given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(TMAIN, TMHEAD), n = sh.getLastRow() - 1;
    var keys = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    var put = function (k, on, title, book) {
      var row = [k, on, String(title || ''), String(book || ''), me.name || me.username, new Date()], i = keys.indexOf(k);
      if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else { sh.appendRow(row); keys.push(k); }
    };
    if (d.main) (d.others || []).forEach(function (o) { if (o && o.key && o.key !== key && keys.indexOf(String(o.key)) >= 0) put(String(o.key), false, o.title, o.book); });
    put(key, !!d.main, d.title, d.book);
  } finally { lock.releaseLock(); }
  return { ok: true, mains: tuneMains_() };
}

// ------------------------------------------------------------------ MP3 review (admins)
// Flags on MP3s ("at 1:23 the alto drops out"). Kept in the "MP3 Issues" tab, and written out as text files in the
// "MP3 Issues" folder next to this sheet: one file per MP3, plus "_All MP3 issues.txt", for whoever fixes them.
// "Fix notes": whoever fixes the file (Claude) writes what was changed there; it shows under the flag in MIDI / MP3 Review.
var MP3I = 'MP3 Issues', MHEAD = ['ID', 'MP3 file ID', 'MP3 file', 'Folder', 'Book', 'Song', 'Part', 'Seconds', 'Time', 'Note', 'Flagged by', 'When', 'Fix notes'];
function mp3Rows_() {
  var sh = tab_(MP3I, MHEAD), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, MHEAD.length).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]), fileId: String(r[1]), file: String(r[2]), folder: String(r[3]), book: String(r[4]), song: String(r[5]),
      part: String(r[6]), t: Number(r[7]) || 0, time: String(r[8]), note: String(r[9]), by: String(r[10]), when: r[11] ? new Date(r[11]).toISOString() : '', fixNote: String(r[12] || '') };
  }).filter(function (x) { return x.id; });
}
function mp3Issues_() { return mp3Rows_().map(function (x) { delete x.row; return x; }); }
function mmss_(t) { t = Math.max(0, Number(t) || 0); var m = Math.floor(t / 60), s = t - m * 60; return m + ':' + (s < 10 ? '0' : '') + s.toFixed(1); }
function mp3IssueAdd_(me, d) {
  var fileId = String(d.fileId || ''); if (!fileId) return { ok: false, error: 'No MP3 given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var id = Utilities.getUuid().slice(0, 8), t = Math.round((Number(d.t) || 0) * 10) / 10;
    tab_(MP3I, MHEAD).appendRow([id, fileId, String(d.file || ''), String(d.folder || ''), String(d.book || ''), String(d.song || ''), String(d.part || ''),
      t, mmss_(t), String(d.note || '').slice(0, 1000), me.name || me.username, new Date(), '']);
    mp3IssueFiles_(fileId, String(d.file || ''), String(d.book || ''));
  } finally { lock.releaseLock(); }
  slidePush_('MIDI fix needed: ' + String(d.song || d.file || ''), (d.part ? d.part + ' at ' : 'At ') + mmss_(t) + ': ' + String(d.note || '').slice(0, 200) + ' (flagged by ' + (me.name || me.username) + ')');
  return { ok: true, issues: mp3Issues_() };
}
function mp3IssueDelete_(me, d) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var x = mp3Rows_().filter(function (r) { return r.id === String(d.id || ''); })[0];
    if (x) { tab_(MP3I, MHEAD).deleteRow(x.row); mp3IssueFiles_(x.fileId, x.file, x.book); }
  } finally { lock.releaseLock(); }
  return { ok: true, issues: mp3Issues_() };
}
// Chord sheet issues ("the chorus chords are a beat late"): the "Chord Issues" tab, one row per note. Whoever fixes the
// sheet (Claude) writes what was changed in "Fix notes"; it shows under the note on the chord sheet.
var CHI = 'Chord Issues', CHEAD = ['ID', 'Chord file ID', 'Chord file', 'Book', 'Song', 'Note', 'Noted by', 'When', 'Fix notes'];
function chordIssueRows_() {
  var sh = tab_(CHI, CHEAD), n = sh.getLastRow() - 1; if (n < 1) return [];
  return sh.getRange(2, 1, n, CHEAD.length).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]), fileId: String(r[1]), file: String(r[2]), book: String(r[3]), song: String(r[4]), note: String(r[5]),
      by: String(r[6]), when: r[7] ? new Date(r[7]).toISOString() : '', fixNote: String(r[8] || '') };
  }).filter(function (x) { return x.id; });
}
function chordIssues_(fileId) { return chordIssueRows_().filter(function (x) { return !fileId || x.fileId === String(fileId); }).map(function (x) { delete x.row; return x; }); }
function chordIssueAdd_(me, d) {
  var fileId = String(d.fileId || ''), note = String(d.note || '').trim().slice(0, 1000);
  if (!fileId || !note) return { ok: false, error: 'Write what\'s wrong first.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { tab_(CHI, CHEAD).appendRow([Utilities.getUuid().slice(0, 8), fileId, String(d.file || ''), String(d.book || ''), String(d.song || ''), note, me.name || me.username, new Date(), '']); }
  finally { lock.releaseLock(); }
  return { ok: true, issues: chordIssues_(fileId) };
}
function chordIssueDelete_(me, d) {
  var lock = LockService.getScriptLock(), fileId = ''; lock.waitLock(20000);
  try {
    var x = chordIssueRows_().filter(function (r) { return r.id === String(d.id || ''); })[0];
    if (x) {
      if (x.by !== (me.name || me.username) && !me.admin && !me.super) return { ok: false, error: 'Only the person who wrote it (or an admin) can remove it.' };
      fileId = x.fileId; tab_(CHI, CHEAD).deleteRow(x.row);
    }
  } finally { lock.releaseLock(); }
  return { ok: true, issues: chordIssues_(fileId || d.fileId) };
}

// MP3s that were listened to all the way through and sounded good (fileId -> the file's modified time when reviewed,
// so a replaced file shows up for review again).
var MP3R = 'MP3 Reviewed', RHEAD = ['MP3 file ID', 'MP3 file', 'Book', 'File modified', 'Reviewed by', 'When'];
function mp3Reviewed_() {
  var sh = tab_(MP3R, RHEAD), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 4).getValues().forEach(function (r) { if (r[0]) out[String(r[0])] = r[3] instanceof Date ? r[3].toISOString() : String(r[3] || ''); });
  return out;
}
function mp3Review_(me, d) {
  var fileId = String(d.fileId || ''); if (!fileId) return { ok: false, error: 'No MP3 given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(MP3R, RHEAD), n = sh.getLastRow() - 1;
    var ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [], i = ids.indexOf(fileId);
    if (d.reviewed === false) { if (i >= 0) sh.deleteRow(i + 2); }
    else {
      var row = [fileId, String(d.file || ''), String(d.book || ''), String(d.modified || ''), me.name || me.username, new Date()];
      if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    }
  } finally { lock.releaseLock(); }
  return { ok: true, reviewed: mp3Reviewed_() };
}
// Rewrite the text file for one MP3 (deleted when it has no flags left) and the summary of all of them.
function mp3IssueFiles_(fileId, fileName, book) {
  var folder = folder_('MP3 Issues'), rows = mp3Rows_(), mine = rows.filter(function (r) { return r.fileId === fileId; });
  mine.sort(function (a, b) { return a.t - b.t; });
  var name = (book ? book + ' - ' : '') + String(fileName || fileId).replace(/\.mp3$/i, '') + ' - issues.txt';
  var it = folder.getFilesByName(name), f = it.hasNext() ? it.next() : null;
  if (!mine.length) { if (f) f.setTrashed(true); }
  else {
    var x = mine[0], text = ['MP3: Hymnal Mp3s/' + (x.book ? x.book + '/' : '') + (x.folder ? x.folder + '/' : '') + x.file, 'Drive file ID: ' + fileId,
      'Song: ' + x.song + (x.book ? ' (' + x.book + ')' : '') + (x.part ? ' · part: ' + x.part : ''), '', 'Issues (time into the track — note — who, when):']
      .concat(mine.map(function (r) { return '- ' + r.time + ' — ' + (r.note || '(no note)') + ' — ' + r.by + ', ' + String(r.when).slice(0, 10) + (r.fixNote ? '\n    Fix notes: ' + r.fixNote : ''); })).join('\n') + '\n';
    if (f) f.setContent(text); else folder.createFile(name, text, 'text/plain');
  }
  // summary of every flagged MP3
  var by = {}; rows.forEach(function (r) { (by[r.fileId] = by[r.fileId] || []).push(r); });
  var all = Object.keys(by).map(function (k) {
    var l = by[k].sort(function (a, b) { return a.t - b.t; }), x = l[0];
    return 'Hymnal Mp3s/' + (x.book ? x.book + '/' : '') + (x.folder ? x.folder + '/' : '') + x.file + '  [Drive file ID ' + k + ']\n' + l.map(function (r) { return '  - ' + r.time + ' — ' + (r.note || '(no note)'); }).join('\n');
  }).sort().join('\n\n');
  var head = 'MP3 issues flagged in SongPoint (MP3 review). Updated ' + new Date().toString() + '\n' + Object.keys(by).length + ' MP3s, ' + rows.length + ' issues.\n\n';
  var sit = folder.getFilesByName('_All MP3 issues.txt'), sf = sit.hasNext() ? sit.next() : null;
  if (sf) sf.setContent(head + all + '\n'); else folder.createFile('_All MP3 issues.txt', head + all + '\n', 'text/plain');
}

// ------------------------------------------------------------------ usage records (admins)
/** Every logged song list (all versions together) and every PowerPoint build, newest first. */
function logRecords_(me) {
  var v = logTab_().getDataRange().getValues(); v.shift();
  var cm = churchMap_(); if (!me.super) v = v.filter(function (r) { return rowChurch_(cm[String(r[15])]) === me.church; });
  var groups = {}, order = [];
  v.forEach(function (r) {
    var event = String(r[3] || ''), noteId = String(r[5] || ''), entry = String(r[14] || '');
    var key = event === 'note saved' && noteId ? 'n:' + noteId : 'e:' + (entry || Utilities.getUuid());
    var g = groups[key];
    if (!g) {
      g = groups[key] = { key: key, kind: event === 'note saved' ? 'list' : 'slides', noteId: noteId, entryId: entry,
        title: String(r[4] || ''), leader: String(r[2] || ''), username: String(r[15] || ''), dateUsed: day_(r[1]),
        logged: '', versions: {}, latest: 0, songs: [], rows: 0, device: String(r[12] || ''), comment: String(r[13] || '') };
      order.push(key);
    }
    g.rows++;
    var ver = Number(r[6]) || 0; g.versions[ver] = true;
    var at = r[0] instanceof Date ? r[0].toISOString() : String(r[0] || '');
    if (at > g.logged) g.logged = at;
    if (ver > g.latest || (ver === g.latest && g.kind === 'list' && !g.songs.length)) {
      if (ver > g.latest) g.songs = [];
      g.latest = ver; g.title = String(r[4] || g.title); g.dateUsed = day_(r[1]) || g.dateUsed; g.leader = String(r[2] || g.leader);
    }
    if ((Number(r[6]) || 0) === g.latest && r[10]) g.songs.push(String(r[9] ? r[9] + '. ' : '') + String(r[10]));
  });
  var list = order.map(function (k) { var g = groups[k]; g.versions = Object.keys(g.versions).length; return g; });
  list.sort(function (a, b) { return a.logged < b.logged ? 1 : -1; });
  return { ok: true, records: list };
}

/** Deletes whole song-list records (every version) and/or single entries. Deleted rows go to a "Deleted log" tab. */
function deleteLog_(me, d) {
  var noteIds = {}, entryIds = {}, n = 0;
  (d.noteIds || []).forEach(function (x) { if (x) noteIds[String(x)] = true; });
  (d.entryIds || []).forEach(function (x) { if (x) entryIds[String(x)] = true; });
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = logTab_(), last = sh.getLastRow();
    if (last < 2) return { ok: true, deleted: 0 };
    var v = sh.getRange(2, 1, last - 1, HEAD.length).getValues(), keep = [], gone = [], cm = churchMap_();
    v.forEach(function (r) {
      var del = ((String(r[3]) === 'note saved' && noteIds[String(r[5])]) || entryIds[String(r[14])]) && (me.super || rowChurch_(cm[String(r[15])]) === me.church);
      (del ? gone : keep).push(r);
    });
    if (!gone.length) return { ok: true, deleted: 0 };
    var bin = tab_('Deleted log', HEAD.concat(['Deleted at', 'Deleted by']));
    var stamp = new Date(), by = me.name || me.username;
    bin.getRange(bin.getLastRow() + 1, 1, gone.length, HEAD.length + 2).setValues(gone.map(function (r) { return r.concat([stamp, by]); }));
    sh.getRange(2, 1, last - 1, HEAD.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, HEAD.length).setValues(keep);
    if (keep.length && last - 1 > keep.length) sh.deleteRows(keep.length + 2, last - 1 - keep.length);
    n = gone.length;
  } finally { lock.releaseLock(); }
  return { ok: true, deleted: n };
}

/** Editor check: can the server save into the shared PowerPoints folder? */
function checkSharedFolder() {
  var f = DriveApp.getFolderById(SHARED_SLIDES_FOLDER), t = f.createFile('songpoint-access-check.txt', 'ok');
  t.setTrashed(true);
  Logger.log('Can save to: ' + f.getName());
  return f.getName();
}

// ------------------------------------------------------------------ file relay
// Google sometimes blocks the app's direct Drive downloads from a busy network ("automated queries").
// The app then asks the server for the song (or sheet music image) instead. Only library media is served.
// The Topical Index: "Topical Index.xlsx" in the SongPoint folder (edit it there; the app reads it). Sent only when it
// changed since the copy the app has (d.mod).
function topicsFile_(d) { return homeXlsx_('Topical Index.xlsx', d); }
// a spreadsheet in the SongPoint folder, sent to the app (only when it changed since the copy the app has: d.mod)
function homeXlsx_(name, d) {
  var it = home_().getFilesByName(name), f = null;
  while (it.hasNext()) { var x = it.next(); if (!f || x.getLastUpdated() > f.getLastUpdated()) f = x; }
  if (!f) return { ok: false, error: 'There\'s no ' + name + ' in the SongPoint folder.' };
  var mod = f.getLastUpdated().toISOString();
  if (String(d.mod || '') === mod) return { ok: true, same: true, mod: mod };
  return { ok: true, mod: mod, data: Utilities.base64Encode(f.getBlob().getBytes()) };
}
function file_(d) {
  var f = DriveApp.getFileById(String(d.id || ''));
  var mime = f.getMimeType();
  var chordFile = /\.(cho|crd|chopro|chordpro|pro|onsong)$/i.test(f.getName());
  var slideInfo = f.getName() === 'slides.json';   // a song's slide pictures come with this
  if (!chordFile && !slideInfo && !/^(audio\/|image\/|application\/pdf$)/.test(mime)) return { ok: false, error: 'Not a song or sheet music file.' };
  if (f.getSize() > 30 * 1024 * 1024) return { ok: false, error: 'File is too large.' };
  return { ok: true, mime: mime, name: f.getName(), data: Utilities.base64Encode(f.getBlob().getBytes()) };
}

// ------------------------------------------------------------------ chord chart arrangements
// One shared section order (and key) per chord chart. The chart file itself is never changed.
// A church can also keep named arrangements of a chart ("Christmas", "Short"…), chosen when it's played: Name column.
var ARR = 'Arrangements', AHEAD = ['Chart ID', 'Song key', 'Title', 'Book', 'Order', 'Key', 'Updated by', 'Updated', 'Note', 'Church', 'Name'];
function arrangements_(church) {
  var sh = tab_(ARR, AHEAD), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, AHEAD.length).getValues().filter(function (r) { return r[0] && rowChurch_(r[9]) === church; }).map(function (r) {
    var order = []; try { order = JSON.parse(r[4] || '[]'); } catch (e) {}
    return { chartId: String(r[0]), songKey: String(r[1]), order: order, key: String(r[5] || ''), by: String(r[6] || ''),
      at: r[7] instanceof Date ? r[7].toISOString() : String(r[7] || ''), note: String(r[8] || ''), name: String(r[10] || '') };
  });
}
function setArrangement_(me, d) {
  if (!me.admin && !me.super) return { ok: false, error: 'Only admins can save arrangements for the church. (A song list can have its own order.)' };
  var id = String(d.chartId || ''); if (!id) return { ok: false, error: 'No chart given.' };
  var order = (d.order || []).slice(0, 60).map(function (x) { return { i: Number(x.i) || 0, label: String(x.label || '').slice(0, 60) }; });
  if (!order.length) return { ok: false, error: 'Choose at least one section.' };
  var row = [id, String(d.songKey || ''), String(d.title || '').slice(0, 120), String(d.book || '').slice(0, 60), JSON.stringify(order),
    String(d.key || '').slice(0, 8), me.name || me.username, new Date(), String(d.note || '').slice(0, 1000), me.church, String(d.name || '').trim().slice(0, 40)];
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(ARR, AHEAD), n = sh.getLastRow() - 1; ensureHead_(sh, 10, 'Church'); ensureHead_(sh, 11, 'Name');
    var ids = n > 0 ? sh.getRange(2, 1, n, 11).getValues().map(function (r) { return String(r[0]) + '|' + rowChurch_(r[9]) + '|' + String(r[10] || ''); }) : [];
    var i = ids.indexOf(id + '|' + me.church + '|' + row[10]);
    if (i < 0 && d.was !== undefined && String(d.was) !== row[10]) i = ids.indexOf(id + '|' + me.church + '|' + String(d.was));   // renamed
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return { ok: true, arrangements: arrangements_(me.church) };
}
function deleteArrangement_(me, d) {
  if (!me.admin && !me.super) return { ok: false, error: 'Only admins can change the church\'s arrangements.' };
  var id = String(d.chartId || '');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(ARR, AHEAD), n = sh.getLastRow() - 1;
    var ids = n > 0 ? sh.getRange(2, 1, n, 11).getValues().map(function (r) { return String(r[0]) + '|' + rowChurch_(r[9]) + '|' + String(r[10] || ''); }) : [];
    var i = ids.indexOf(id + '|' + me.church + '|' + String(d.name || ''));
    if (i >= 0) sh.deleteRow(i + 2);
  } finally { lock.releaseLock(); }
  return { ok: true, arrangements: arrangements_(me.church) };
}

// ------------------------------------------------------------------ performance mode (devices following a host)
// The server only introduces devices to each other (a short mailbox for connection details), then they talk
// directly. If a direct connection isn't possible, the host's current position is kept here for them to poll.
// Everything lives in the script cache and expires on its own (sessions after 6 hours, messages after 10 minutes).
function pc_() { return CacheService.getScriptCache(); }
function perfSession_(code) { var v = pc_().get('ps:' + code); return v ? JSON.parse(v) : null; }
// a code that stays the same on a computer (set in the presenter): kept for that church, so no one else is given it
function perfCodes_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('perfCodes') || '{}'); } catch (e) { return {}; } }
function perfCode_(me, d) {
  var code = String(d.code || '').replace(/\D/g, ''), was = String(d.was || '').replace(/\D/g, '');
  if (code && !/^[1-9]\d{3}$/.test(code)) return { ok: false, error: 'Use four digits (not starting with 0).' };
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var all = perfCodes_(), mine = me.church || HOME_CHURCH;
    if (code && all[code] && all[code].church !== mine) return { ok: false, error: 'Another church uses that code. Pick another.' };
    if (was && was !== code && all[was] && all[was].church === mine) delete all[was];
    if (code) all[code] = { church: mine, by: me.username, at: Date.now() };
    PropertiesService.getScriptProperties().setProperty('perfCodes', JSON.stringify(all));
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function perfHost_(me, d) {
  var c = pc_(), code = '', taken = false, codes = perfCodes_(), want = String(d && d.want || '').replace(/\D/g, '');
  // this computer's own code, when it has one (and no one else is using it right now)
  if (/^[1-9]\d{3}$/.test(want) && (!codes[want] || codes[want].church === (me.church || HOME_CHURCH))) {
    var cur = perfSession_(want);
    if (!cur || cur.user === me.username) code = want; else taken = true;
  }
  if (!code) for (var i = 0; i < 40; i++) { code = String(1000 + Math.floor(Math.random() * 9000)); if (!c.get('ps:' + code) && !codes[code]) break; }
  var s = { host: me.name || me.username, user: me.username, presenter: !!(d && d.presenter), hostPeer: 'h' + Utilities.getUuid().slice(0, 8), at: Date.now(), church: me.church || '',
    sid: (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '') };   // the session's private channel on Firebase
  c.put('ps:' + code, JSON.stringify(s), 21600);
  c.put('pu:' + me.username, code, 21600);   // so this person's phone can find the session (perfMine)
  var lock = LockService.getScriptLock(); lock.waitLock(10000);   // the church's running sessions, for the Remote Control list
  try {
    var k = 'pch:' + s.church, list = JSON.parse(c.get(k) || '[]').filter(function (x) { return x !== code && c.get('ps:' + x); });
    list.push(code); c.put(k, JSON.stringify(list.slice(-30)), 21600);
  } finally { lock.releaseLock(); }
  return { ok: true, code: code, peer: s.hostPeer, sid: s.sid, taken: taken };
}
function perfJoin_(d) {
  var code = String(d.code || '').replace(/\D/g, ''), s = perfSession_(code);
  if (!s) return { ok: false, error: 'No session with that code. Check the number on the host\'s screen.' };
  return { ok: true, code: code, host: s.host, hostPeer: s.hostPeer, sid: s.sid || '', peer: 'p' + Utilities.getUuid().slice(0, 8) };
}
function perfSend_(d) {
  var code = String(d.code || ''), to = String(d.to || ''); if (!perfSession_(code)) return { ok: false, ended: true };
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var k = 'pm:' + code + ':' + to, list = JSON.parse(pc_().get(k) || '[]');
    list.push(d.msg); if (list.length > 20) list = list.slice(-20);
    pc_().put(k, JSON.stringify(list), 600);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function perfPoll_(d) {
  var code = String(d.code || ''), peer = String(d.peer || '');
  if (!perfSession_(code)) return { ok: true, ended: true, msgs: [] };
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  var msgs = [];
  try { var k = 'pm:' + code + ':' + peer; msgs = JSON.parse(pc_().get(k) || '[]'); if (msgs.length) pc_().remove(k); }
  finally { lock.releaseLock(); }
  return { ok: true, msgs: msgs };
}
function perfState_(d) {
  var code = String(d.code || '');
  if (!perfSession_(code)) return { ok: true, ended: true };
  if (d.state) { pc_().put('pst:' + code, JSON.stringify(d.state), 21600); return { ok: true }; }
  var v = pc_().get('pst:' + code);
  return { ok: true, state: v ? JSON.parse(v) : null };
}
// The signed-in person's own running session (presenter or leader on another device), for adding songs from a phone.
function perfMine_(me) {
  var code = pc_().get('pu:' + me.username), s = code && perfSession_(code);
  if (!s || s.user !== me.username) return { ok: true, session: null };
  var st = pc_().get('pst:' + code); st = st ? JSON.parse(st) : null;
  return { ok: true, session: { code: code, sid: s.sid || '', presenter: !!(s.presenter || (st && st.presenter)), song: st ? st.song || '' : '', list: st ? st.list || [] : [], at: s.at } };
}
// The sessions running in this person's church (theirs and other people's), for the Remote Control list
function perfChurch_(me) {
  var c = pc_(), codes = JSON.parse(c.get('pch:' + (me.church || '')) || '[]'), out = [];
  codes.forEach(function (code) {
    var s = perfSession_(code); if (!s || (s.church || '') !== (me.church || '')) return;
    var st = c.get('pst:' + code); st = st ? JSON.parse(st) : null;
    out.push({ code: code, sid: s.sid || '', host: s.host || '', mine: s.user === me.username, presenter: !!(s.presenter || (st && st.presenter)), song: st ? st.song || '' : '', at: s.at });
  });
  out.sort(function (a, b) { return b.at - a.at; });
  return { ok: true, sessions: out };
}
// Someone else's session, found by the code on its screen, for controlling it from a phone (anyone signed in who has the code)
function perfRemoteCode_(d) {
  var code = String(d.code || '').replace(/\D/g, ''), s = code && perfSession_(code);
  if (!s) return { ok: false, error: 'No presentation with that code. Check the number on the computer\'s screen.' };
  var st = pc_().get('pst:' + code); st = st ? JSON.parse(st) : null;
  return { ok: true, session: { code: code, sid: s.sid || '', host: s.host || '', presenter: !!(s.presenter || (st && st.presenter)), song: st ? st.song || '' : '', list: st ? st.list || [] : [], at: s.at } };
}
// A command to the host from a phone: the same person's, or anyone signed in who has the session's code: { t: 'add', song, where: 'next'|'end' }
function perfRemote_(me, d) {
  var code = String(d.code || ''), s = perfSession_(code);
  if (!s) return { ok: false, ended: true, error: 'That session has ended.' };
  var cmd = d.cmd || {};
  if (cmd.t === 'add' && cmd.song) return perfSend_({ code: code, to: s.hostPeer, msg: { type: 'remote', cmd: { t: 'add', song: String(cmd.song), where: cmd.where === 'end' ? 'end' : 'next', order: Array.isArray(cmd.order) ? cmd.order.slice(0, 40).map(function (o) { return { i: Number(o && o.i) || 0, label: String(o && o.label || '').slice(0, 60) }; }) : null, drawn: !!cmd.drawn }, by: me.name || me.username } });
  // prayer requests typed on a phone: kept for the church today, and shown on the wall by the presenting computer
  if (['prayer', 'prayerDel', 'prayerClear'].indexOf(cmd.t) >= 0)
    return prayerEdit_(me, { op: cmd.t === 'prayer' ? 'add' : cmd.t === 'prayerDel' ? 'del' : 'clear', text: cmd.text, i: cmd.i });
  // remote control of a presentation from a phone: next / prev / blank / unblank / goto
  if (['next', 'prev', 'blank', 'unblank', 'goto', 'chordsOn', 'chordsOff'].indexOf(cmd.t) >= 0)
    return perfSend_({ code: code, to: s.hostPeer, msg: { type: 'remote', cmd: { t: cmd.t, si: Number(cmd.si) || 0, n: String(cmd.n || '') }, by: me.name || me.username } });
  return { ok: false, error: 'Unknown request.' };
}
// ------------------------------------------------------------------ prayer requests
// The church's list for today. Anyone signed in in the church sees it; people given the prayer role (and secretaries)
// add, remove and clear. Each change goes straight to any computer presenting in that church, which shows it on the wall.
function prayerDay_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function prayerKey_(me) { return 'prayers:' + (me.church || HOME_CHURCH) + ':'; }
function prayerList_(me) {
  var v = PropertiesService.getScriptProperties().getProperty(prayerKey_(me) + prayerDay_());
  return { ok: true, list: v ? JSON.parse(v) : [] };
}
function prayerEdit_(me, d) {
  if (!me.prayer) return { ok: false, error: 'Only a secretary can add prayer requests. An admin can give you that in Manage Users.' };
  var props = PropertiesService.getScriptProperties(), pre = prayerKey_(me), key = pre + prayerDay_(), lock = LockService.getScriptLock(); lock.waitLock(10000);
  var list;
  try {
    var v = props.getProperty(key); list = v ? JSON.parse(v) : [];
    if (d.op === 'add') { var t = String(d.text || '').trim().slice(0, 300); if (!t) return { ok: false, error: 'Type a prayer request.' }; if (list.length >= 60) return { ok: false, error: 'That\'s as many as fit.' }; list.push({ t: t, by: me.name || me.username, at: Date.now() }); }
    else if (d.op === 'del') { var i = Number(d.i); if (i >= 0 && i < list.length) list.splice(i, 1); }
    else if (d.op === 'clear') list = [];
    else return { ok: false, error: 'Unknown request.' };
    props.setProperty(key, JSON.stringify(list));
    props.getKeys().forEach(function (k) { if (k.indexOf(pre) === 0 && k !== key) props.deleteProperty(k); });   // earlier days
  } finally { lock.releaseLock(); }
  var shown = 0;
  perfChurch_(me).sessions.forEach(function (x) {
    if (!x.presenter) return; var ps = perfSession_(x.code); if (!ps || !ps.hostPeer) return;
    try { perfSend_({ code: x.code, to: ps.hostPeer, msg: { type: 'remote', cmd: { t: 'prayerSet', list: list.map(function (q) { return q.t; }), show: d.op === 'add' }, by: me.name || me.username } }); shown++; } catch (e) {}
  });
  return { ok: true, list: list, shown: shown };
}
function perfEnd_(d) { var code = String(d.code || ''); pc_().removeAll(['ps:' + code, 'pst:' + code]); return { ok: true }; }

// ------------------------------------------------------------------ song lists (stored here; private unless shared)
// Each list belongs to the person who made it. Shared lists can be seen by everyone; the owner (and the people they
// let edit it, "Can edit") can change them; only the owner shares or deletes it. Deleted lists are kept as a marked row so every device knows to drop its copy.
var LISTS = 'SongLists', LHEAD = ['ID', 'Owner', 'Owner name', 'Title', 'Date used', 'Shared', 'Updated', 'Deleted', 'Data', 'Shared with', 'Can edit'];
function listRows_() {
  var sh = tab_(LISTS, LHEAD), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, LHEAD.length).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]), owner: String(r[1]), ownerName: String(r[2]), shared: r[5] === true || r[5] === 'TRUE',
      updated: Number(r[6]) || 0, deleted: r[7] === true || r[7] === 'TRUE', data: String(r[8] || ''),
      sharedWith: String(r[9] || '').split(',').map(function (u) { return u.trim(); }).filter(Boolean),
      editors: String(r[10] || '').split(',').map(function (u) { return u.trim(); }).filter(Boolean) };
  }).filter(function (x) { return x.id; });
}
function listOut_(x) {
  var n = {}; try { n = JSON.parse(x.data || '{}'); } catch (e) {}
  n.id = x.id; n.owner = x.owner; n.ownerName = x.ownerName; n.shared = x.shared; n.updated = x.updated; n.sharedWith = x.sharedWith || []; n.editors = x.editors || [];
  return n;
}
// ---- a link to a song list, to send by text, WhatsApp or email: …/?list=<code>. The code is random (not the list's ID),
// and anyone with the link can see the list (its songs, date and note), but not change it.
var LLINKS = 'List Links', LLHEAD = ['Code', 'List ID', 'Made by', 'When'];
function listLink_(me, d) {
  var id = String(d.id || ''), cm = churchMap_(), x = listRows_().filter(function (r) { return r.id === id; })[0];
  if (!x || x.deleted) return { ok: false, error: 'Save the song list first.' };
  if (!(x.owner === me.username || (x.shared && rowChurch_(cm[x.owner]) === me.church) || (x.sharedWith || []).indexOf(me.username) >= 0)) return { ok: false, error: 'You can\'t send this song list.' };
  var sh = tab_(LLINKS, LLHEAD), n = sh.getLastRow() - 1, rows = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
  for (var i = 0; i < rows.length; i++) if (String(rows[i][1]) === id) return { ok: true, code: String(rows[i][0]) };
  var abc = 'abcdefghjkmnpqrstuvwxyz23456789', code = '';
  for (var k = 0; k < 10; k++) code += abc.charAt(Math.floor(Math.random() * abc.length));
  sh.appendRow([code, id, me.username, new Date()]);
  return { ok: true, code: code };
}
function listByLink_(d) {
  var code = String(d.code || '').replace(/[^a-z0-9]/gi, '').slice(0, 16); if (!code) return { ok: false, error: 'That link isn\'t complete.' };
  var sh = tab_(LLINKS, LLHEAD), n = sh.getLastRow() - 1, rows = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [], id = '';
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === code) { id = String(rows[i][1]); break; }
  var x = id && listRows_().filter(function (r) { return r.id === id; })[0];
  if (!x || x.deleted) return { ok: false, error: 'That song list isn\'t there any more.' };
  var l = listOut_(x);
  return { ok: true, list: { id: l.id, title: l.title, date: l.date, text: l.text || '', leader: l.leader || '', ownerName: l.ownerName, owner: l.owner,
    songs: (l.songs || []).map(function (r) { var o = { key: r.key, book: r.book, number: r.number, title: r.title }; if (r.arr) o.arr = r.arr; if (r.keyP !== undefined) o.keyP = r.keyP; return o; }) } };
}
function listCanEdit_(me, x) { return x.owner === me.username || (!me.guest && (x.editors || []).indexOf(me.username) >= 0 && (x.sharedWith || []).indexOf(me.username) >= 0); }
function listsGet_(me) {
  var lists = [], deleted = [], cm = churchMap_();
  listRows_().forEach(function (x) {
    if (x.deleted) deleted.push(x.id);
    else if (x.owner === me.username || (x.shared && rowChurch_(cm[x.owner]) === me.church) || (x.sharedWith || []).indexOf(me.username) >= 0) lists.push(listOut_(x));
  });
  return { ok: true, lists: lists, deleted: deleted };
}
function listClean_(n) {
  return { title: String(n.title || 'Untitled').slice(0, 80), date: String(n.date || '').slice(0, 10), text: String(n.text || '').slice(0, 4000),
    version: Number(n.version) || 1, created: Number(n.created) || Date.now(), leader: String(n.leader || '').slice(0, 40),
    songs: (n.songs || []).slice(0, 200).map(function (r) {
      var o = { key: String(r.key || ''), book: String(r.book || ''), number: String(r.number || ''), title: String(r.title || '') };
      var a = listArrClean_(r.arr); if (a) o.arr = a;
      if (r.keyP !== undefined && r.keyP !== null && isFinite(Number(r.keyP))) o.keyP = Math.round(Number(r.keyP));   // the key chosen for this song in this list
      return o;
    }) };
}
// A song's section order for this list only (the song's usual order and other lists aren't changed).
function listArrClean_(a) {
  if (!a || !a.order || !a.order.length) return null;
  return { order: a.order.slice(0, 60).map(function (x) { return { i: Number(x.i) || 0, label: String(x.label || '').slice(0, 60) }; }),
    key: String(a.key || '').slice(0, 8), note: String(a.note || '').slice(0, 1000), by: String(a.by || '').slice(0, 40), at: String(a.at || '').slice(0, 30) };
}
// Writes one list. Returns the stored row, or { error }.
function listWrite_(me, n, rows, onlyIfNewer) {
  var id = String(n.id || ''); if (!id) return { error: 'No list given.' };
  var x = rows.filter(function (r) { return r.id === id; })[0];
  if (x && x.deleted) return { error: 'This song list was deleted.' };
  if (x && !listCanEdit_(me, x)) return { error: 'Only the person who made this list (and the people they let edit it) can change it. Make a copy to change it.' };
  if (x && onlyIfNewer && (Number(n.updated) || 0) <= x.updated) return { row: x };
  var c = listClean_(n), now = Date.now();
  var row = [id, x ? x.owner : me.username, x ? x.ownerName : (me.name || me.username), c.title, c.date, x ? x.shared : !!n.shared, now, false, JSON.stringify(c)];
  var sh = tab_(LISTS, LHEAD);
  if (x) sh.getRange(x.row, 1, 1, row.length).setValues([row]);
  else { sh.appendRow(row); x = { row: sh.getLastRow() }; rows.push(x); }
  x.id = id; x.owner = row[1]; x.ownerName = row[2]; x.shared = row[5]; x.updated = now; x.deleted = false; x.data = row[8];
  return { row: x };
}
function listSave_(me, d) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { var r = listWrite_(me, d.list || {}, listRows_(), false); if (r.error) return { ok: false, error: r.error }; return { ok: true, list: listOut_(r.row) }; }
  finally { lock.releaseLock(); }
}
// One song's key in a list, by anyone who can see the list (not only its editors): a musician changes the key in practice
// or a presentation, and it's there next time. Nothing else in the list changes.
function listKey_(me, d) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var id = String(d.id || ''), song = String(d.song || ''), cm = churchMap_();
    var x = listRows_().filter(function (r) { return r.id === id && !r.deleted; })[0];
    if (!x || !song) return { ok: false, error: 'No such song list.' };
    if (!(x.owner === me.username || (x.shared && rowChurch_(cm[x.owner]) === me.church) || (x.sharedWith || []).indexOf(me.username) >= 0)) return { ok: false, error: 'You can\'t see this song list.' };
    var n = {}; try { n = JSON.parse(x.data || '{}'); } catch (e) {}
    var hit = false, p = d.keyP === null || d.keyP === undefined || d.keyP === '' || !isFinite(Number(d.keyP)) ? null : Math.round(Number(d.keyP));
    (n.songs || []).forEach(function (r) { if (r.key === song) { hit = true; if (p === null) delete r.keyP; else r.keyP = p; } });
    if (!hit) return { ok: false, error: 'That song isn\'t in this list.' };
    n.version = (Number(n.version) || 1) + 1;
    var now = Date.now(), sh = tab_(LISTS, LHEAD);
    sh.getRange(x.row, 7).setValue(now); sh.getRange(x.row, 9).setValue(JSON.stringify(n));
    x.updated = now; x.data = JSON.stringify(n);
    return { ok: true, list: listOut_(x) };
  } finally { lock.releaseLock(); }
}
function listsImport_(me, d) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { var rows = listRows_(); (d.lists || []).slice(0, 300).forEach(function (n) { listWrite_(me, n, rows, true); }); }
  finally { lock.releaseLock(); }
  return listsGet_(me);
}
function listShare_(me, d) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var x = listRows_().filter(function (r) { return r.id === String(d.id || '') && !r.deleted; })[0];
    if (!x) return { ok: false, error: 'No such song list.' };
    if (x.owner !== me.username) return { ok: false, error: 'Only the person who made this list can share it.' };
    var sh = tab_(LISTS, LHEAD), now = Date.now();
    if (d.users) {   // share with particular people (usernames); "everyone" stays as it was
      var ok = {}; users_().forEach(function (u) { if (!u.disabled && !u.guest && u.church === me.church) ok[u.username] = 1; });
      var list = []; d.users.forEach(function (u) { u = String(u || '').trim().toLowerCase(); if (ok[u] && u !== x.owner && list.indexOf(u) < 0) list.push(u); });
      if (sh.getRange(1, 10).getValue() !== 'Shared with') sh.getRange(1, 10).setValue('Shared with').setFontWeight('bold');
      sh.getRange(x.row, 10).setValue(list.join(','));
      x.sharedWith = list;
      // who of them can change it too (only people it's shared with)
      var ed = (d.editors || []).map(function (u) { return String(u || '').trim().toLowerCase(); }).filter(function (u, i, a) { return list.indexOf(u) >= 0 && a.indexOf(u) === i; });
      if (sh.getRange(1, 11).getValue() !== 'Can edit') sh.getRange(1, 11).setValue('Can edit').setFontWeight('bold');
      sh.getRange(x.row, 11).setValue(ed.join(','));
      x.editors = ed;
    }
    if (d.shared !== undefined) { sh.getRange(x.row, 6).setValue(!!d.shared); x.shared = !!d.shared; }
    sh.getRange(x.row, 7).setValue(now); x.updated = now;
    return { ok: true, list: listOut_(x) };
  } finally { lock.releaseLock(); }
}
function listDelete_(me, d) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var x = listRows_().filter(function (r) { return r.id === String(d.id || ''); })[0];
    if (!x || x.deleted) return { ok: true };
    if (x.owner !== me.username) return { ok: false, error: 'Only the person who made this list can delete it.' };
    tab_(LISTS, LHEAD).getRange(x.row, 7, 1, 2).setValues([[Date.now(), true]]);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

// ------------------------------------------------------------------ presenter: one song's slides as a PDF + slide text
// Uses the converted Google Slides copy (converted_). The PDF is kept in "SongPoint slide cache" so each song is
// exported once (again only when the PowerPoint changes). The text of each slide lets musicians' chord charts
// follow along.
function slideDeck_(d) {
  var src;
  try { src = DriveApp.getFileById(String(d.id || '')); }
  catch (e) { return { ok: false, error: 'Can\'t open those slides. In Google Slides, Share › General access › "Anyone with the link", then try again.' }; }
  var isSlides = src.getMimeType() === 'application/vnd.google-apps.presentation';
  if (src.getMimeType() === 'application/pdf' || /\.pdf$/i.test(src.getName()))   // a speaker's PDF: shown as it is
    return { ok: true, title: src.getName().replace(/\.pdf$/i, ''), texts: [], notes: [], pdf: Utilities.base64Encode(src.getBlob().getBytes()) };
  if (!isSlides && !/\.pptx?$/i.test(src.getName())) return { ok: false, error: 'Not a PowerPoint.' };
  var conv = isSlides ? src.getId() : converted_(src.getId()), convFile = DriveApp.getFileById(conv);
  var folder = folder_('SongPoint slide cache'), name = conv + '.pdf', pdf = null, it = folder.getFilesByName(name);
  while (it.hasNext()) { var f = it.next(); if (!pdf && f.getDateCreated().getTime() >= convFile.getLastUpdated().getTime()) pdf = f; else f.setTrashed(true); }
  if (!pdf) pdf = folder.createFile(convFile.getAs('application/pdf').setName(name));
  // Each slide's words and its speaker note (the note names the part: "Verse 1", "Chorus"…)
  var cacheKey = 'deckInfo:' + conv + ':' + convFile.getLastUpdated().getTime(), c = CacheService.getScriptCache(), info = c.get(cacheKey);
  if (info) info = JSON.parse(info);
  else {
    info = { texts: [], notes: [] };
    SlidesApp.openById(conv).getSlides().forEach(function (sl) {
      var out = [];
      sl.getPageElements().forEach(function (el) {
        try { if (el.getPageElementType() === SlidesApp.PageElementType.SHAPE) { var t = el.asShape().getText().asString().trim(); if (t) out.push(t); } } catch (e) {}
      });
      var note = '';
      try { note = sl.getNotesPage().getSpeakerNotesShape().getText().asString().trim(); } catch (e) {}
      info.texts.push(out.join('\n')); info.notes.push(note);
    });
    try { c.put(cacheKey, JSON.stringify(info), 21600); } catch (e) {}
  }
  return { ok: true, title: src.getName().replace(/\.pptx?$/i, ''), texts: info.texts, notes: info.notes, pdf: Utilities.base64Encode(pdf.getBlob().getBytes()) };
}
// ------------------------------------------------------------------ slide pictures
// Each song's PowerPoint (in Song Slides) as ready-made pictures: SongPoint/Slide Images/<song>/slide-01.png …, plus
// slides.json (each slide's words and speaker note), so presenting doesn't have to convert and draw a PDF.
// Remade when the PowerPoint changes. Runs a few minutes at a time (slideImagesRun_), from a timer or from the app.
var SLIDES_SRC = '1Hx53-izNpUViULSykFtNfmP0B_4ZNSf6', SIMG = 'Slide Images', SIHEAD = ['Source ID', 'Source updated', 'Folder ID', 'Name', 'Slides', 'When', 'Problem'];
function slideSources_() {
  var out = [], root = DriveApp.getFolderById(SLIDES_SRC);
  var add = function (folder, book) {
    var it = folder.getFiles();
    while (it.hasNext()) { var f = it.next(); if (/\.pptx?$/i.test(f.getName()) && !f.isTrashed()) out.push({ id: f.getId(), name: f.getName(), book: book, updated: f.getLastUpdated().getTime() }); }
  };
  add(root, '');
  var walk = function (folder, book, depth) { var subs = folder.getFolders(); while (subs.hasNext()) { var b = subs.next(); add(b, book || b.getName()); if (depth < 3) walk(b, book || b.getName(), depth + 1); } };
  walk(root, '', 0);
  return out;
}
function deckInfo_(conv) {
  var info = { texts: [], notes: [], ids: [] };
  SlidesApp.openById(conv).getSlides().forEach(function (sl) {
    var out = [];
    sl.getPageElements().forEach(function (el) {
      try { if (el.getPageElementType() === SlidesApp.PageElementType.SHAPE) { var t = el.asShape().getText().asString().trim(); if (t) out.push(t); } } catch (e) {}
    });
    var note = ''; try { note = sl.getNotesPage().getSpeakerNotesShape().getText().asString().trim(); } catch (e) {}
    info.texts.push(out.join('\n')); info.notes.push(note); info.ids.push(sl.getObjectId());
  });
  return info;
}
// the list of PowerPoints, kept for 30 minutes in Slide Images/_sources.json (listing them all takes a while)
function slideSourcesCached_(base) {
  var it = base.getFilesByName('_sources.json');
  if (it.hasNext()) { var f = it.next(); if (Date.now() - f.getLastUpdated().getTime() < 30 * 60000) return JSON.parse(f.getBlob().getDataAsString()); }
  var lock = LockService.getScriptLock(); lock.waitLock(120000);
  try {
    it = base.getFilesByName('_sources.json');   // another run may have just made it
    if (it.hasNext()) { var g = it.next(); if (Date.now() - g.getLastUpdated().getTime() < 30 * 60000) return JSON.parse(g.getBlob().getDataAsString()); g.setTrashed(true); }
    var list = slideSources_(); base.createFile('_sources.json', JSON.stringify(list), 'application/json'); return list;
  } finally { lock.releaseLock(); }
}
// part / of: several runs at once each take every of-th PowerPoint, so they don't collide
function slideImagesRun_(seconds, part, of, only) {
  var t0 = Date.now(), limit = Math.min(seconds, 330) * 1000;
  part = part || 0; of = of || 1;
  var lock = LockService.getScriptLock();
  {
    var sh = tab_(SIMG, SIHEAD), v = sh.getDataRange().getValues(), done = {};
    for (var i = 1; i < v.length; i++) done[v[i][0]] = { row: i + 1, updated: Number(v[i][1]), folder: v[i][2], problem: v[i][6] };
    var base = folder_(SIMG), list = only || slideSourcesCached_(base), made = 0, failed = 0, left = 0, folders = {};   // only: just these PowerPoints (a new import)
    for (var k = 0; k < list.length; k++) {
      if (k % of !== part) continue;
      var f = list[k], d = done[f.id];
      if (d && d.updated === f.updated && !d.problem) continue;
      if (Date.now() - t0 > limit) { left++; continue; }
      var row = [f.id, f.updated, '', f.name, 0, new Date(), ''];
      try {
        var conv = converted_(f.id), info = deckInfo_(conv), title = f.name.replace(/\.pptx?$/i, '');
        // Slide Images/<book>/<song>
        var bookName = (f.book || 'Other').replace(/[\\/:*?"<>|]+/g, ' ').trim(), bookFolder;
        lock.waitLock(30000); try { var bi = base.getFoldersByName(bookName); bookFolder = bi.hasNext() ? bi.next() : base.createFolder(bookName); } finally { lock.releaseLock(); }
        var name = title.replace(/[\\/:*?"<>|]+/g, ' ').trim(), it = bookFolder.getFoldersByName(name), folder;
        if (d && d.folder) { try { folder = DriveApp.getFolderById(d.folder); } catch (e) {} }
        if (!folder) folder = it.hasNext() ? it.next() : bookFolder.createFolder(name);
        var old = folder.getFiles(); while (old.hasNext()) old.next().setTrashed(true);
        var order = [], seen = {};   // a repeated slide (the chorus again) is saved once; "order" names the picture for each slide
        for (var n = 0, tries = 0; n < info.ids.length; n++) {
          var th;   // Slides API (Services › Slides): a 1600-wide picture of the slide
          try { th = Slides.Presentations.Pages.getThumbnail(conv, info.ids[n], { 'thumbnailProperties.thumbnailSize': 'LARGE', 'thumbnailProperties.mimeType': 'PNG' }); }
          catch (e) { if (/quota|rate|429/i.test(String(e)) && (tries = (tries || 0) + 1) < 6) { Utilities.sleep(15000); n--; continue; } throw new Error('picture ' + (n + 1) + ': ' + String(e).slice(0, 150)); }
          var png = UrlFetchApp.fetch(th.contentUrl).getBlob().setName('slide-' + ('0' + (n + 1)).slice(-2) + '.png');
          var h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, png.getBytes()));
          if (seen[h]) { order.push(seen[h]); continue; }
          seen[h] = png.getName(); order.push(png.getName()); folder.createFile(png);
        }
        folder.createFile('slides.json', JSON.stringify({ source: f.id, name: title, book: f.book, updated: f.updated, count: info.ids.length, order: order, texts: info.texts, notes: info.notes }), 'application/json');
        row[2] = folder.getId(); row[4] = info.ids.length; made++; folders[f.id] = folder.getId();
      } catch (e) { row[6] = String(e.message || e).slice(0, 300); failed++; }
      lock.waitLock(30000);
      try {
        if (d) sh.getRange(d.row, 1, 1, row.length).setValues([row]);
        else { sh.appendRow(row); done[f.id] = { row: sh.getLastRow(), updated: f.updated, folder: row[2] }; }
        SpreadsheetApp.flush();
      } finally { lock.releaseLock(); }
    }
    return { ok: true, made: made, failed: failed, left: left, total: list.length, folders: folders };
  }
}
// Tidy-up: in each song's Slide Images folder, a picture that's the same as an earlier one (the chorus again) goes to the
// trash, and slides.json gets "order" (the picture for each slide), which the app and the exporters follow. dry: only count.
// Runs a few minutes at a time; several at once each take every of-th folder.
function slideImagesDedupe_(seconds, dry, part, of) {
  var t0 = Date.now(), limit = Math.min(seconds, 330) * 1000, byFolder = {}, jsons = {};
  driveAll_("name contains 'slide-' and mimeType = 'image/png' and trashed = false", 'id,name,parents,md5Checksum,size').forEach(function (f) {
    if (!/^slide-\d+\.png$/.test(f.name) || !f.parents) return;
    (byFolder[f.parents[0]] = byFolder[f.parents[0]] || []).push(f);
  });
  driveAll_("name = 'slides.json' and trashed = false", 'id,parents').forEach(function (f) { if (f.parents) jsons[f.parents[0]] = f.id; });
  var out = { ok: true, dry: dry, folders: 0, withRepeats: 0, repeats: 0, repeatBytes: 0, totalBytes: 0, done: 0, left: 0, errors: [] };
  var hash = function (id) { var h = 0; for (var i = 0; i < id.length; i++) h = (h * 31 + id.charCodeAt(i)) % 100003; return h; };
  Object.keys(byFolder).forEach(function (fid) {
    if (!jsons[fid]) return;   // only song folders made by the exporters
    var files = byFolder[fid].sort(function (a, b) { return parseInt(a.name.slice(6), 10) - parseInt(b.name.slice(6), 10); });
    out.folders++; files.forEach(function (f) { out.totalBytes += Number(f.size) || 0; });
    var seen = {}, order = [], dups = [];
    files.forEach(function (f) { var k = f.md5Checksum; if (k && seen[k]) { order.push(seen[k]); dups.push(f); } else { if (k) seen[k] = f.name; order.push(f.name); } });
    if (!dups.length) return;
    out.withRepeats++; out.repeats += dups.length; dups.forEach(function (f) { out.repeatBytes += Number(f.size) || 0; });
    if (dry || hash(fid) % of !== part) return;
    if (Date.now() - t0 > limit) { out.left++; return; }
    try {
      var jf = DriveApp.getFileById(jsons[fid]), info = JSON.parse(jf.getBlob().getDataAsString());
      if (!info.order) {
        if (info.count && Number(info.count) !== files.length) throw new Error('slides.json says ' + info.count + ' slides, folder has ' + files.length);
        info.order = order; jf.setContent(JSON.stringify(info));
      }
      dups.forEach(function (f) { Drive.Files.update({ trashed: true }, f.id); });
      out.done++;
    } catch (e) { out.errors.push(fid + ': ' + String(e.message || e).slice(0, 150)); }
  });
  out.errors = out.errors.slice(0, 20);
  return out;
}
// ---- How many verses each song has (for the player's "once per verse" repeat): the "Verse Counts" tab of this sheet.
// Counted from each song's slides (the slide labels: Verse 1, Verse 2… or numbered lines). The Verses column is what the
// app uses: change it by hand and a later count leaves it alone.
var VCOUNT = 'Verse Counts', VCHEAD = ['Book', 'Song', 'Verses', 'From slides', 'Slides updated', 'slides.json'];
function verseCount_(info) {
  var max = 0, texts = info.texts || [], notes = info.notes || [];
  for (var i = 0; i < Math.max(texts.length, notes.length); i++) {
    var n = String(notes[i] || '').split('\n')[0].trim(), sec = '';
    if (n && n.length <= 30) sec = n;
    else { var lines = String(texts[i] || '').split('\n'); for (var k = 0; k < lines.length; k++) { var m = lines[k].trim().match(/^(\d{1,2})(?:[-.]\d{1,2})?\s+\S/); if (m) { sec = 'Verse ' + m[1]; break; } } }
    var v = sec.match(/^(?:verse|v)\s*(\d{1,2})/i); if (v) max = Math.max(max, Number(v[1]));
  }
  return max;
}
function verseCountsBuild_(seconds) {
  var t0 = Date.now(), limit = Math.min(seconds, 330) * 1000, base = folder_(SIMG), FOLDER = "mimeType = 'application/vnd.google-apps.folder' and trashed = false", books = {}, songs = {};
  driveAll_("'" + base.getId() + "' in parents and " + FOLDER, 'id,name').forEach(function (b) { books[b.id] = b.name; });
  var ids = Object.keys(books);
  for (var i = 0; i < ids.length; i += 30) driveAll_('(' + ids.slice(i, i + 30).map(function (id) { return "'" + id + "' in parents"; }).join(' or ') + ') and ' + FOLDER, 'id,name,parents').forEach(function (f) { songs[f.id] = { book: books[f.parents[0]], name: f.name }; });
  var sh = tab_(VCOUNT, VCHEAD), v = sh.getDataRange().getValues(), rows = {}, done = 0, left = 0;
  for (var r = 1; r < v.length; r++) rows[v[r][5]] = { row: r + 1, verses: v[r][2], from: v[r][3], upd: Number(v[r][4]) };
  var updates = [], adds = [];
  driveAll_("name = 'slides.json' and trashed = false", 'id,parents,modifiedTime').forEach(function (f) {
    var s = f.parents && songs[f.parents[0]]; if (!s) return;
    var x = rows[f.id], mod = Date.parse(f.modifiedTime); if (x && x.upd === mod) return;
    if (Date.now() - t0 > limit) { left++; return; }
    var n = 0; try { n = verseCount_(JSON.parse(DriveApp.getFileById(f.id).getBlob().getDataAsString())); } catch (e) { return; }
    var keep = x && x.verses !== '' && String(x.verses) !== String(x.from);   // changed by hand: left as it is
    var row = [s.book, s.name, keep ? x.verses : (n || ''), n || '', mod, f.id];
    if (x) updates.push([x.row, row]); else adds.push(row);
    done++;
  });
  updates.forEach(function (u) { sh.getRange(u[0], 1, 1, u[1].length).setValues([u[1]]); });
  if (adds.length) sh.getRange(sh.getLastRow() + 1, 1, adds.length, adds[0].length).setValues(adds);
  return { ok: true, done: done, left: left };
}
function verseCounts_() {
  var v = tab_(VCOUNT, VCHEAD).getDataRange().getValues(), out = [];
  for (var r = 1; r < v.length; r++) if (v[r][0] && v[r][1] && Number(v[r][2]) > 0) out.push([String(v[r][0]), String(v[r][1]), Number(v[r][2])]);
  return { ok: true, verses: out };
}
function slideImagesStatus_() {
  var v = tab_(SIMG, SIHEAD).getDataRange().getValues().slice(1);
  return { ok: true, done: v.filter(function (r) { return r[2] && !r[6]; }).length, problems: v.filter(function (r) { return r[6]; }).map(function (r) { return r[3] + ': ' + r[6]; }).slice(0, 20) };
}
// ---- which song has pictures where: Slide Images/_index.json, PowerPoint file id -> { f: song folder, n: pictures, t: newest picture, u: PowerPoint's date }
// (the pictures are made by "Save slides as pictures" on a Windows computer, or by slideImagesRun_ above)
// Super Admin: move songs' files out of the library into an archive folder in SongPoint (nothing is deleted): each file
// goes into a subfolder named for the folder it came from ("Chord Pro", "Song PDFs"…, keeping the book under it), and the
// slide pictures / slide chords folders of a moved PowerPoint go along. "_moved.csv" there lists what moved from where.
// d: { archive: 'Removed from Misc', book: 'Misc', ids: [file ids] }
function archiveFiles_(me, d) {
  var home = home_(), name = String(d.archive || 'Archive').replace(/[\\/:*?"<>|]/g, ''), book = String(d.book || '');
  var it = home.getFoldersByName(name), arch = it.hasNext() ? it.next() : home.createFolder(name);
  var sub = function (top) {
    var a = arch.getFoldersByName(top), f = a.hasNext() ? a.next() : arch.createFolder(top);
    if (!book) return f; var b = f.getFoldersByName(book); return b.hasNext() ? b.next() : f.createFolder(book);
  };
  var bookFolder = function (top) { var t = home.getFoldersByName(top); if (!t.hasNext()) return null; var b = t.next().getFoldersByName(book); return b.hasNext() ? b.next() : null; };
  var log = [], moved = 0, failed = [];
  (d.ids || []).forEach(function (id) {
    try {
      var f = DriveApp.getFileById(String(id)), p = f.getParents(), parent = p.hasNext() ? p.next() : null;
      var gp = parent && parent.getParents().hasNext() ? parent.getParents().next() : null;
      var top = gp && gp.getName() !== home.getName() ? gp.getName() : (parent ? parent.getName() : 'Other');
      f.moveTo(sub(top)); moved++; log.push([f.getName(), top + '/' + (parent ? parent.getName() : ''), parent ? parent.getId() : '']);
      if (/\.pptx?$/i.test(f.getName()) && book) {   // its slide pictures and slide chords (folders or files named like the deck)
        var base = f.getName().replace(/\.pptx?$/i, '').toLowerCase();
        ['Slide Images', 'Slide Chords'].forEach(function (t) {
          var bf = bookFolder(t); if (!bf) return;
          var fi = bf.getFolders(); while (fi.hasNext()) { var x = fi.next(); if (x.getName().toLowerCase() === base) { x.moveTo(sub(t)); log.push([x.getName() + '/', t + '/' + book, bf.getId()]); } }
          var ff = bf.getFiles(); while (ff.hasNext()) { var y = ff.next(); if (y.getName().replace(/\.[^.]+$/, '').toLowerCase() === base) { y.moveTo(sub(t)); log.push([y.getName(), t + '/' + book, bf.getId()]); } }
        });
      }
    } catch (e) { failed.push(String(id) + ': ' + e.message); }
  });
  // by name too (d.names, lower case): the PowerPoints in "Song Slides/<book>" and the "Slide Chords" files ("<book>_<name>.json")
  if (d.names && d.names.length && book) {
    var want = {}; d.names.forEach(function (n) { want[String(n).toLowerCase()] = 1; });
    var ss = bookFolder('Song Slides');
    if (ss) { var fs = ss.getFiles(); while (fs.hasNext()) { var z = fs.next(), zb = z.getName().replace(/\.pptx?$/i, '').toLowerCase(); if (want[zb] && /\.pptx?$/i.test(z.getName())) { z.moveTo(sub('Song Slides')); moved++; log.push([z.getName(), 'Song Slides/' + book, ss.getId()]); } } }
    var sc = home.getFoldersByName('Slide Chords');
    if (sc.hasNext()) { var scf = sc.next(), cf = scf.getFiles(), pre = book.toLowerCase() + '_';
      while (cf.hasNext()) { var w = cf.next(), wn = w.getName().toLowerCase(); if (wn.indexOf(pre) === 0 && want[wn.slice(pre.length).replace(/\.json$/, '')]) { var ta = arch.getFoldersByName('Slide Chords'); w.moveTo(ta.hasNext() ? ta.next() : arch.createFolder('Slide Chords')); moved++; log.push([w.getName(), 'Slide Chords', scf.getId()]); } } }
  }
  if (log.length) {
    var csv = log.map(function (r) { return r.map(function (c) { return '"' + String(c).replace(/"/g, '""') + '"'; }).join(','); }).join('\n') + '\n';
    var lf = arch.getFilesByName('_moved.csv');
    if (lf.hasNext()) { var l = lf.next(); l.setContent(l.getBlob().getDataAsString() + csv); } else arch.createFile('_moved.csv', 'Name,From,From folder id\n' + csv, MimeType.CSV);
  }
  return { ok: true, moved: moved, extra: log.length - moved, failed: failed, folder: arch.getUrl() };
}

// ...and back: every file and folder in the archive whose name starts with one of d.names (song titles; case, spaces
// and punctuation ignored) goes back to the folder it came from (from "_moved.csv").
function restoreFiles_(d) {
  var it = home_().getFoldersByName(String(d.archive || 'Archive')); if (!it.hasNext()) return { ok: false, error: 'No archive folder.' };
  var arch = it.next(), lf = arch.getFilesByName('_moved.csv'); if (!lf.hasNext()) return { ok: false, error: 'No _moved.csv in the archive.' };
  var key = function (s) { return String(s).toLowerCase().replace(/^misc_/, '').replace(/[^a-z0-9]+/g, ''); };
  var want = (d.names || []).map(key).filter(String), from = {};
  Utilities.parseCsv(lf.next().getBlob().getDataAsString()).slice(1).forEach(function (r) { if (r[0] && r[2]) from[r[0].replace(/\/$/, '')] = r[2]; });
  var hit = function (name) { var k = key(name.replace(/\.[a-z0-9]+$/i, '')); return want.some(function (w) { return k.indexOf(w) === 0; }); };
  var moved = [], failed = [];
  (function walk(f) {
    var fs = f.getFiles(); while (fs.hasNext()) { var x = fs.next(), n = x.getName(); if (n !== '_moved.csv' && hit(n) && from[n]) try { x.moveTo(DriveApp.getFolderById(from[n])); moved.push(n); } catch (e) { failed.push(n + ': ' + e.message); } }
    var ds = f.getFolders(); while (ds.hasNext()) { var y = ds.next(), m = y.getName(); if (from[m] && hit(m)) { try { y.moveTo(DriveApp.getFolderById(from[m])); moved.push(m + '/'); } catch (e) { failed.push(m + ': ' + e.message); } } else walk(y); }
  })(arch);
  return { ok: true, moved: moved, failed: failed };
}

// Library check: which hymns have a score (SongPoint › Hymnal Scores › <book> › "NNN Title.mxl"), and the copyright list
// (Hymnal Scores › _tools › copyright.csv: Book, No., Status, Note) of hymns whose score wasn't made, or was made with a
// part left out, because of copyright. Kept for 15 minutes.
// one hymn's score, unzipped (the MusicXML inside the .mxl): for the app's own shape-note music (prototype)
function scoreXml_(d) {
  var want = String(d.book || ''), num = String(d.num || ''); if (!/^t:/.test(num)) num = num.replace(/^0+/, ''); if (!want || !num) return { ok: false, error: 'No song given.' };
  // kept 6 hours (compressed: a score is too big for the cache as it is), so opening it again skips Drive
  var cache = CacheService.getScriptCache(), ck = 'sx2:' + want + ':' + num + (d.mod ? ':' + String(d.mod).slice(0, 12) : ''), hit = cache.get(ck);   // (a changed file: a new key)
  if (hit) try { return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(hit), 'application/x-gzip')).getDataAsString('UTF-8')); } catch (e) {}
  var out = scoreXmlRead_(want, num);
  if (out.ok) try { var z = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(out), 'application/json')).getBytes()); if (z.length < 100000) cache.put(ck, z, 21600); } catch (e) {}
  return out;
}
function scoreSquash_(t) { return String(t || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function scoreXmlRead_(want, num) {
  var BK = { sfp: 'sfp', songsoffaithandpraise: 'sfp', zp: 'zp', zionspraises: 'zp', zionpraises: 'zp', ch: 'ch', christianhymnal: 'ch', misc: 'misc', worshipteam: 'wt' };
  var it = home_().getFoldersByName('Hymnal Scores'); if (!it.hasNext()) return { ok: false, error: 'There\'s no Hymnal Scores folder in SongPoint.' };
  var fi = it.next().getFolders(), re = new RegExp('^0*' + num + '\\b.*\\.mxl$', 'i');
  while (fi.hasNext()) {
    var b = fi.next(); if (BK[b.getName().toLowerCase().replace(/[^a-z]/g, '')] !== want) continue;
    // Drive matches the start of a word: "008 I Will Sing…" is found by "008", not by "8"
    if (/^t:/.test(num)) {   // a song without a number: its file has its title
      var hitsT = driveAll_("'" + b.getId() + "' in parents and trashed = false", 'id,name,modifiedTime').filter(function (f) { return /\.mxl$/i.test(f.name) && 't:' + scoreSquash_(f.name.replace(/\.mxl$/i, '')) === num; });
      if (!hitsT.length) return { ok: false, error: 'No score for that song.' };
      var ft = DriveApp.getFileById(hitsT[0].id), pt = Utilities.unzip(ft.getBlob().setContentType('application/zip'));
      var xt = pt.filter(function (q) { return !/^META-INF\//i.test(q.getName()) && /\.(musicxml|xml)$/i.test(q.getName()); })[0];
      if (!xt) return { ok: false, error: 'That score file has no music in it.' };
      return { ok: true, name: hitsT[0].name, mod: hitsT[0].modifiedTime, xml: xt.getDataAsString('UTF-8') };
    }
    var hits = [], tries = [('0000' + num).slice(-Math.max(4, num.length)), ('000' + num).slice(-Math.max(3, num.length)), num].filter(function (t, i, a) { return a.indexOf(t) === i; });   // "0029 …", "029 …" or "29 …"
    for (var t = 0; t < tries.length && !hits.length; t++) hits = driveAll_("'" + b.getId() + "' in parents and trashed = false and name contains '" + tries[t] + "'", 'id,name,modifiedTime').filter(function (f) { return re.test(f.name); });
    if (!hits.length) return { ok: false, error: 'No score for that song.' };
    var f = DriveApp.getFileById(hits[0].id), parts = Utilities.unzip(f.getBlob().setContentType('application/zip'));
    var x = parts.filter(function (p) { return !/^META-INF\//i.test(p.getName()) && /\.(musicxml|xml)$/i.test(p.getName()); })[0];
    if (!x) return { ok: false, error: 'That score file has no music in it.' };
    return { ok: true, name: hits[0].name, mod: hits[0].modifiedTime, xml: x.getDataAsString('UTF-8') };
  }
  return { ok: false, error: 'No scores folder for that book.' };
}
// A hymn's slurs, for the MIDI player: for each voice part, its notes in order (tied notes counted once, as the MIDI
// plays them) and which ones flow on from the note before: under a slur, or a held syllable (no new word under it).
function scoreSlurs_(d) {
  var key = 'slur2:' + String(d.book) + ':' + String(d.num), c = CacheService.getScriptCache(), hit = c.get(key); if (hit) return JSON.parse(hit);
  var x = scoreXml_(d); if (!x.ok) return x;
  var root = XmlService.parse(x.xml).getRootElement(), ns = root.getNamespace(), names = {};
  var list = root.getChild('part-list', ns); if (list) list.getChildren('score-part', ns).forEach(function (sp) { names[sp.getAttribute('id').getValue()] = (sp.getChildText('part-name', ns) || '').trim(); });
  var parts = root.getChildren('part', ns).map(function (p) {
    var name = names[p.getAttribute('id').getValue()] || '', notes = [], active = {}, prevSung = false;
    p.getChildren('measure', ns).forEach(function (m) {
      m.getChildren('note', ns).forEach(function (n) {
        if (n.getChild('grace', ns) || n.getChild('chord', ns)) return;
        if (n.getChild('rest', ns)) { prevSung = false; return; }
        var ties = n.getChildren('tie', ns).map(function (t) { return t.getAttribute('type').getValue(); });
        var nt = n.getChild('notations', ns), slurs = nt ? nt.getChildren('slur', ns) : [];
        var under = Object.keys(active).length > 0;
        slurs.forEach(function (sl) { var num = (sl.getAttribute('number') || { getValue: function () { return '1'; } }).getValue(), ty = sl.getAttribute('type').getValue(); if (ty === 'stop') delete active[num]; else if (ty === 'start') active[num] = 1; });
        if (ties.indexOf('stop') >= 0) return;   // the rest of a tied note: the MIDI holds it as one
        notes.push({ s: under ? 1 : 0, w: n.getChildren('lyric', ns).length > 0 ? 1 : 0, after: prevSung ? 1 : 0 });
        prevSung = true;
      });
    });
    var withWords = notes.filter(function (q) { return q.w; }).length, useWords = withWords >= notes.length * 0.5;
    var leg = []; notes.forEach(function (q, i) { if (i && q.after && (q.s || (useWords && !q.w))) leg.push(i); });
    return { name: name, count: notes.length, legato: leg };
  });
  var out = { ok: true, parts: parts };
  try { c.put(key, JSON.stringify(out), 21600); } catch (e) {}
  return out;
}
function scoresIndex_(d) {
  var c = CacheService.getScriptCache(), hit = !d.fresh && c.get('scoresIndex'); if (hit) return JSON.parse(hit);
  var it = home_().getFoldersByName('Hymnal Scores'); if (!it.hasNext()) return { ok: false, error: 'There\'s no Hymnal Scores folder in SongPoint.' };
  var root = it.next(), FOLDER = "mimeType = 'application/vnd.google-apps.folder' and trashed = false", books = {}, mods = {}, copyright = [];
  driveAll_("'" + root.getId() + "' in parents and " + FOLDER, 'id,name').forEach(function (b) {
    if (/^_/.test(b.name)) return;
    // a numbered hymn ("0029 Title.mxl") by its number; a song without one (Misc: "Alive, Alive.mxl") by its title: "t:alivealive".
    // Each score's last change (seconds, base 36): a device's saved copy of a changed score is got again.
    var nums = {}, md = {};
    driveAll_("'" + b.id + "' in parents and trashed = false and mimeType != 'application/vnd.google-apps.folder'", 'name,modifiedTime').forEach(function (f) { var m = f.name.match(/^0*(\d+)(?=\s|\.mxl$)/i), k = m ? m[1] : /\.mxl$/i.test(f.name) ? 't:' + scoreSquash_(f.name.replace(/\.mxl$/i, '')) : ''; if (!k) return; nums[k] = 1; if (/\.mxl$/i.test(f.name)) md[k] = Math.round(new Date(f.modifiedTime).getTime() / 1000).toString(36); });
    books[b.name] = Object.keys(nums); mods[b.name] = md;
  });
  var ti = root.getFoldersByName('_tools');
  if (ti.hasNext()) { var cf = ti.next().getFilesByName('copyright.csv'); if (cf.hasNext()) try {
    Utilities.parseCsv(cf.next().getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, '')).slice(1).forEach(function (r) { if (r[0] && r[1]) copyright.push({ book: String(r[0]).trim(), no: String(r[1]).replace(/^0+/, '').trim(), status: String(r[2] || '').trim(), note: String(r[3] || '').trim() }); });
  } catch (e) {} }
  var out = { ok: true, books: books, mods: mods, copyright: copyright };
  try { c.put('scoresIndex', JSON.stringify(out), 900); } catch (e) {}
  return out;
}
function driveAll_(q, fields) {
  var out = [], tok = null;
  do {
    var r = Drive.Files.list({ q: q, fields: 'nextPageToken, files(' + fields + ')', pageSize: 1000, pageToken: tok, supportsAllDrives: true, includeItemsFromAllDrives: true });
    out = out.concat(r.files || []); tok = r.nextPageToken;
  } while (tok);
  return out;
}
function simgKey_(book, name) { var c = function (x) { return String(x || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase(); }; return c(book || 'Other') + '/' + c(name); }
function slideImagesIndexBuild_() {
  var base = folder_(SIMG), FOLDER = "mimeType = 'application/vnd.google-apps.folder' and trashed = false", books = {}, songs = {};
  driveAll_("'" + base.getId() + "' in parents and " + FOLDER, 'id,name').forEach(function (b) { books[b.id] = b.name; });
  var ids = Object.keys(books);
  for (var i = 0; i < ids.length; i += 30) {
    var q = '(' + ids.slice(i, i + 30).map(function (id) { return "'" + id + "' in parents"; }).join(' or ') + ') and ' + FOLDER;
    driveAll_(q, 'id,name,parents').forEach(function (f) { songs[f.id] = { book: books[f.parents[0]], name: f.name, n: 0, j: '', t: 0 }; });
  }
  driveAll_("((name contains 'slide-' and mimeType = 'image/png') or name = 'slides.json') and trashed = false", 'id,name,parents,modifiedTime').forEach(function (f) {
    var s = songs[f.parents && f.parents[0]]; if (!s) return;
    if (f.name === 'slides.json') s.j = f.id; else if (/^slide-\d+\.png$/.test(f.name)) s.n++;
    var t = Date.parse(f.modifiedTime); if (t > s.t) s.t = t;
  });
  var byName = {}; Object.keys(songs).forEach(function (id) { var s = songs[id]; if (s.n) byName[simgKey_(s.book, s.name)] = { f: id, n: s.n, t: s.t }; });
  var decks = {}, missing = 0, stale = 0;
  slideSourcesCached_(base).forEach(function (src) {
    var x = byName[simgKey_(src.book || 'Other', src.name.replace(/\.pptx?$/i, ''))];
    if (!x) { missing++; return; }
    decks[src.id] = { f: x.f, n: x.n, t: x.t, u: src.updated };
    if (x.t < src.updated) stale++;
  });
  var idx = { built: Date.now(), decks: decks }, text = JSON.stringify(idx), it = base.getFilesByName('_index.json');
  if (it.hasNext()) it.next().setContent(text); else base.createFile('_index.json', text, 'application/json');
  CacheService.getScriptCache().remove('simgidx');
  return { ok: true, decks: Object.keys(decks).length, missing: missing, stale: stale, folders: Object.keys(songs).length, bytes: text.length };
}
function slideImagesIndex_() {
  var c = CacheService.getScriptCache(), v = c.get('simgidx');
  if (!v) { var it = folder_(SIMG).getFilesByName('_index.json'); if (!it.hasNext()) return { ok: true, index: null }; v = it.next().getBlob().getDataAsString(); if (v.length < 95000) c.put('simgidx', v, 600); }
  return { ok: true, index: JSON.parse(v) };
}
// Pictures uploaded by Google Drive for desktop are private: make each one viewable by link (like the PowerPoints in Song Slides),
// so phones load them straight from Drive. Several runs at once each take every of-th file.
function slideImagesShare_(seconds, part, of) {
  var t0 = Date.now(), limit = Math.min(seconds, 300) * 1000, FOLDER = "mimeType = 'application/vnd.google-apps.folder' and trashed = false", folders = {};
  var books = driveAll_("'" + folder_(SIMG).getId() + "' in parents and " + FOLDER, 'id').map(function (b) { return b.id; });   // Slide Images/<book>/<song>
  for (var i = 0; i < books.length; i += 30) driveAll_('(' + books.slice(i, i + 30).map(function (id) { return "'" + id + "' in parents"; }).join(' or ') + ') and ' + FOLDER, 'id').forEach(function (f) { folders[f.id] = 1; });
  var done = 0, left = 0, tok = null, err = '', hash = function (id) { var h = 0; for (var i = 0; i < id.length; i++) h = (h * 31 + id.charCodeAt(i)) % 100003; return h; };
  do {
    var r = Drive.Files.list({ q: "((name contains 'slide-' and mimeType = 'image/png') or name = 'slides.json') and visibility = 'limited' and trashed = false", fields: 'nextPageToken, files(id,parents)', pageSize: 1000, pageToken: tok });
    (r.files || []).forEach(function (f) {
      if (!f.parents || !folders[f.parents[0]] || hash(f.id) % of !== part) return;
      if (Date.now() - t0 > limit) { left++; return; }
      try { Drive.Permissions.create({ type: 'anyone', role: 'reader' }, f.id); done++; } catch (e) { err = String(e).slice(0, 200); left++; }
    });
    tok = r.nextPageToken;
  } while (tok && Date.now() - t0 < limit);
  return { ok: true, done: done, left: left + (tok ? 1 : 0), error: err };
}
/** Run from the editor once: converts in the background every 10 minutes until all are done (and keeps them current). */
function slideImagesStart() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'slideImagesTimer') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('slideImagesTimer').timeBased().everyMinutes(10).create();
  return slideImagesTimer();
}
function slideImagesTimer() { return JSON.stringify(slideImagesRun_(300, 0, 1)); }

// A speaker's slides played "live" on the projector by Google Slides' own player (animations and transitions kept):
// a PowerPoint is played from its Google Slides copy, which is made viewable by link so the player can open it.
function slideLive_(d) {
  var src;
  try { src = DriveApp.getFileById(String(d.id || '')); } catch (e) { return { ok: false, error: 'Can\'t open those slides.' }; }
  if (src.getMimeType() === 'application/vnd.google-apps.presentation') return { ok: true, id: src.getId() };
  if (!/\.pptx?$/i.test(src.getName())) return { ok: false, error: 'Only PowerPoint and Google Slides can play with animations.' };
  var conv = converted_(src.getId()), f = DriveApp.getFileById(conv);
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return { ok: true, id: conv };
}
// A speaker's deck for Microsoft's online PowerPoint viewer (animations and transitions, no PowerPoint needed): it fetches
// the file itself, so the file is opened to "anyone with the link" while it's presented. off: private again (after).
function slideOffice_(d) {
  var src;
  try { src = DriveApp.getFileById(String(d.id || '')); } catch (e) { return { ok: false, error: 'Can\'t open those slides.' }; }
  var gs = src.getMimeType() === 'application/vnd.google-apps.presentation';
  if (!gs && !/\.pptx?$/i.test(src.getName())) return { ok: false, error: 'Only PowerPoint files play in Microsoft\'s viewer.' };
  if (d.off) {   // only uploaded speakers' slides go back to private (song decks keep their sharing)
    var p = src.getParents(), inSpeaker = false; while (p.hasNext()) if (p.next().getName() === 'Speaker Slides') inSpeaker = true;
    if (inSpeaker) try { src.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); } catch (e) {}
    return { ok: true };
  }
  try { src.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { return { ok: false, error: 'Couldn\'t share the file for the viewer.' }; }
  return { ok: true, url: gs ? 'https://docs.google.com/presentation/d/' + src.getId() + '/export/pptx'
    : 'https://drive.usercontent.google.com/download?id=' + src.getId() + '&export=download&confirm=t' };
}
// A speaker's deck as a PowerPoint file, for the PowerPoint helper on the projector computer: the uploaded .pptx / .ppt
// itself, or a Google Slides deck exported as .pptx.
function deckFile_(d) {
  var src;
  try { src = DriveApp.getFileById(String(d.id || '')); } catch (e) { return { ok: false, error: 'Can\'t open those slides.' }; }
  if (src.getMimeType() === 'application/vnd.google-apps.presentation') {
    var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + src.getId() + '/export?mimeType=' +
      encodeURIComponent('application/vnd.openxmlformats-officedocument.presentationml.presentation'), { headers: auth_(), muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return { ok: false, error: 'Couldn\'t export those Google Slides as PowerPoint.' };
    return { ok: true, name: src.getName() + '.pptx', data: Utilities.base64Encode(r.getBlob().getBytes()) };
  }
  if (!/\.pptx?$/i.test(src.getName())) return { ok: false, error: 'Not a PowerPoint.' };
  if (src.getSize() > 35 * 1024 * 1024) return { ok: false, error: 'That PowerPoint is too big.' };
  return { ok: true, name: src.getName(), data: Utilities.base64Encode(src.getBlob().getBytes()) };
}
// A speaker's slides (PowerPoint .pptx / .ppt or a PDF) uploaded from the presenter: kept in "Speaker Slides".
function slideUpload_(me, d) {
  var name = String(d.name || 'Slides').replace(/[\\/:*?"<>|]+/g, ' ').trim().slice(0, 120);
  if (!/\.(pptx?|pdf)$/i.test(name)) return { ok: false, error: 'Use a PowerPoint (.pptx or .ppt) or a PDF.' };
  var bytes = Utilities.base64Decode(String(d.data || '')); if (!bytes.length) return { ok: false, error: 'That file is empty.' };
  var mime = /\.pdf$/i.test(name) ? 'application/pdf' : /\.ppt$/i.test(name) ? 'application/vnd.ms-powerpoint' : 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
  var f = folder_('Speaker Slides').createFile(Utilities.newBlob(bytes, mime, name));
  try { f.setDescription('Uploaded in SongPoint by ' + (me.name || me.username) + ' on ' + new Date().toDateString()); } catch (e) {}
  return { ok: true, id: f.getId(), name: f.getName() };
}

// ------------------------------------------------------------------ chord sheet uploads
// A signed-in user uploads a ChordPro text file for a song; it is saved in Chord Pro › <book>. A file with the same
// name is updated in place.
function chordUpload_(me, d) {
  var text = String(d.text || '');
  if (!text.trim() || text.length > 200000) return { ok: false, error: 'That file is empty or too big.' };
  if (!/\[[A-G][^\]]*\]/.test(text)) return { ok: false, error: 'No [chords] found. Upload a ChordPro chord sheet.' };
  if (d.replace) {   // a new chord sheet for a song that has one: it replaces that file (the old text goes to Chord Sheet Backups)
    var r = chordSave_(me, { id: d.replace, text: text, force: true, song: d.song, book: d.book, name: d.name, everyone: d.everyone });
    if (!r.ok) return r;
    var nn = String(d.name || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120);
    if (nn && nn !== r.name) { try { var g = DriveApp.getFileById(r.id); g.setName(nn); r.name = nn; r.modified = g.getLastUpdated().toISOString(); } catch (e) {} }
    return r;
  }
  var book = String(d.book || 'Misc').replace(/[\\/:*?"<>|]+/g, ' ').trim().slice(0, 60) || 'Misc';
  var name = String(d.name || 'Chord sheet').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120);
  if (!(me.super && d.everyone)) return churchChordSave_(me, String(d.song || ''), book, name, '', text);   // a church's own
  if (!/\.(cho|chordpro|chopro|crd|pro|onsong|txt)$/i.test(name)) name += '.chordpro';
  var root = DriveApp.getFolderById(CHORDS_FOLDER), it = root.getFoldersByName(book);
  var folder = it.hasNext() ? it.next() : root.createFolder(book);
  var same = folder.getFilesByName(name), f;
  if (same.hasNext()) { f = same.next(); f.setContent(text); }
  else f = folder.createFile(name, text, 'text/plain');
  try { f.setDescription('Uploaded in SongPoint by ' + (me.name || me.username) + ' on ' + new Date().toDateString()); } catch (e) {}
  return { ok: true, id: f.getId(), name: f.getName(), modified: f.getLastUpdated().toISOString() };
}

// ---- each church's own chord sheets. The shared Chord Pro files are never changed by a church: an admin's edit or upload
// is saved as the church's copy in "Church Files/<church>/<book>/", and that church sees it instead of the shared one. Only
// the Super Admin can put a church's copy into the shared file for everyone (chordPush; the old text goes to the backups).
var CCH = 'Church Chords', CCHEAD = ['Song', 'Church', 'File ID', 'Name', 'Shared file', 'Book', 'By', 'When'];
function churchChordRows_() { var sh = tab_(CCH, CCHEAD), n = sh.getLastRow() - 1; return { sh: sh, rows: n > 0 ? sh.getRange(2, 1, n, CCHEAD.length).getValues() : [] }; }
function churchChords_(church) {
  return churchChordRows_().rows.filter(function (r) { return r[0] && r[2] && rowChurch_(r[1]) === church; }).map(function (r) {
    var mod = ''; try { mod = DriveApp.getFileById(String(r[2])).getLastUpdated().toISOString(); } catch (e) { return null; }
    return { song: String(r[0]), id: String(r[2]), name: String(r[3]), core: String(r[4] || ''), book: String(r[5] || ''), by: String(r[6] || ''), at: r[7] ? new Date(r[7]).toISOString() : '', modified: mod };
  }).filter(Boolean);
}
function churchChordFolder_(church, book) {
  var root = folder_('Church Files'), it = root.getFoldersByName(church), c = it.hasNext() ? it.next() : root.createFolder(church);
  var b = String(book || 'Misc').replace(/[\\/:*?"<>|]+/g, ' ').trim().slice(0, 60) || 'Misc', jt = c.getFoldersByName(b);
  return jt.hasNext() ? jt.next() : c.createFolder(b);
}
// save text as this church's copy for a song (a new file, or its existing copy)
function churchChordSave_(me, song, book, name, core, text) {
  if (!song) return { ok: false, error: 'No song given.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var t = churchChordRows_(), i = -1;
    t.rows.forEach(function (r, k) { if (String(r[0]) === song && rowChurch_(r[1]) === me.church) i = k; });
    var f = null;
    if (i >= 0) { try { f = DriveApp.getFileById(String(t.rows[i][2])); f.setContent(text); if (name && f.getName() !== name) f.setName(name); } catch (e) { f = null; } }
    if (!f) {
      f = churchChordFolder_(me.church, book).createFile(name || 'Chord sheet.chordpro', text, 'text/plain');
      try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    }
    try { f.setDescription('Edited in SongPoint for ' + me.church + ' by ' + (me.name || me.username) + ' on ' + new Date().toDateString()); } catch (e) {}
    var row = [song, me.church, f.getId(), f.getName(), core || (i >= 0 ? String(t.rows[i][4] || '') : ''), String(book || ''), me.name || me.username, new Date()];
    if (i >= 0) t.sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else t.sh.appendRow(row);
    return { ok: true, id: f.getId(), name: f.getName(), modified: f.getLastUpdated().toISOString(), church: me.church, core: row[4], song: song };
  } finally { lock.releaseLock(); }
}
function churchChordFind_(church, song, id) {
  var t = churchChordRows_(), out = null;
  t.rows.forEach(function (r, k) { if (rowChurch_(r[1]) === church && ((song && String(r[0]) === song) || (id && String(r[2]) === id))) out = { t: t, k: k, r: r }; });
  return out;
}
// "Use the Original": the church's copy goes to the Drive trash and the shared file shows again
function chordRevert_(me, d) {
  var c = churchChordFind_(me.church, String(d.song || ''), String(d.id || '')); if (!c) return { ok: true, chords: churchChords_(me.church) };
  try { DriveApp.getFileById(String(c.r[2])).setTrashed(true); } catch (e) {}
  c.t.sh.deleteRow(c.k + 2);
  return { ok: true, chords: churchChords_(me.church) };
}
// the Super Admin: a church's copy becomes the shared file for every church (the shared text is backed up first)
function chordPush_(me, d) {
  var c = churchChordFind_(me.church, String(d.song || ''), String(d.id || '')); if (!c) return { ok: false, error: 'There\'s no church copy of that chord sheet.' };
  var text = DriveApp.getFileById(String(c.r[2])).getBlob().getDataAsString(), core = String(c.r[4] || ''), r;
  if (core) r = chordSave_(me, { id: core, text: text, force: true, everyone: true });
  else r = chordUpload_(me, { book: String(c.r[5] || 'Misc'), name: String(c.r[3]), text: text, everyone: true });
  if (!r.ok) return r;
  chordRevert_(me, { song: String(c.r[0]) });
  r.chords = churchChords_(me.church);
  return r;
}

/** An admin edited a chord sheet in the app. A church's copy is changed (or made); only the Super Admin, asking for
 * everyone, replaces the shared file in the Chord Pro folder (the old text is kept in "Chord Sheet Backups"). */
function chordSave_(me, d) {
  var text = String(d.text || '');
  if (!text.trim() || text.length > 200000) return { ok: false, error: 'The chord sheet is empty or too big.' };
  var f; try { f = DriveApp.getFileById(String(d.id || '')); } catch (e) { return { ok: false, error: 'Couldn\'t find that chord sheet.' }; }
  var mine = churchChordFind_(me.church, '', f.getId());
  if (mine || !(me.super && d.everyone)) {   // the church's copy
    if (!mine && !inFolder_(f, CHORDS_FOLDER)) return { ok: false, error: 'That file isn\'t in the Chord Pro folder.' };
    return churchChordSave_(me, String(d.song || (mine && mine.r[0]) || ''), String(d.book || (mine && mine.r[5]) || ''), String(d.name || f.getName()), mine ? '' : f.getId(), text);
  }
  if (!inFolder_(f, CHORDS_FOLDER)) return { ok: false, error: 'That file isn\'t in the Chord Pro folder.' };
  var was = Date.parse(String(d.was || ''));
  if (!d.force && was && Math.abs(f.getLastUpdated().getTime() - was) > 2000) return { ok: false, changed: true, error: 'This chord sheet was changed since you opened it.' };
  try { folder_('Chord Sheet Backups').createFile(f.getName() + ' (before ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmm') + ', ' + (me.name || me.username) + ')', f.getBlob().getDataAsString(), 'text/plain'); } catch (e) {}
  f.setContent(text);
  try { f.setDescription('Edited in SongPoint by ' + (me.name || me.username) + ' on ' + new Date().toDateString()); } catch (e) {}
  return { ok: true, id: f.getId(), name: f.getName(), modified: f.getLastUpdated().toISOString() };
}
function inFolder_(f, rootId) {
  var seen = 0, todo = [];
  var it = f.getParents(); while (it.hasNext()) todo.push(it.next());
  while (todo.length && seen++ < 20) {
    var p = todo.shift(); if (p.getId() === rootId) return true;
    var up = p.getParents(); while (up.hasNext()) todo.push(up.next());
  }
  return false;
}

// ------------------------------------------------------------------ change a username (admins)
// The password stays the same. The person signs in again with the new username (their old sign-in stops working),
// and their song lists move with them. An admin renaming themselves gets a new sign-in token straight away.
function renameUser_(me, d) {
  var from = String(d.username || '').trim().toLowerCase(), to = String(d.newUsername || '').trim().toLowerCase();
  if (!validUsername_(to)) return { ok: false, error: 'Usernames use 2–30 letters, numbers, dots or dashes.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var u = findUser_(from); if (!u || !sameChurch_(me, u)) return { ok: false, error: 'No such user.' };
    if (from === to) return { ok: true, username: to };
    if (findUser_(to)) return { ok: false, error: 'That username is taken.' };
    u.username = to; saveUser_(u);
    var sh = tab_(LISTS, LHEAD);
    listRows_().forEach(function (x) {
      if (x.owner === from) sh.getRange(x.row, 2).setValue(to);
      var i = (x.sharedWith || []).indexOf(from); if (i >= 0) { x.sharedWith[i] = to; sh.getRange(x.row, 10).setValue(x.sharedWith.join(',')); }
      var j = (x.editors || []).indexOf(from); if (j >= 0) { x.editors[j] = to; sh.getRange(x.row, 11).setValue(x.editors.join(',')); }
    });
    var out = { ok: true, username: to };
    if (me.username === from) out.token = token_(to);
    return out;
  } finally { lock.releaseLock(); }
}

/** Run once from the editor: phones load the slide pictures straight from Drive (view-only, by link, like Song Slides). */
function shareSlideImages() { var f = folder_(SIMG); f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); Logger.log(f.getSharingAccess() + ' ' + f.getSharingPermission()); }

// ------------------------------------------------------------------ scores from sheet music (Claude)
// A song's sheet music PDF (a SongSelect vocal sheet) becomes a score: Claude reads the printed music and writes it as
// MusicXML, route written out (so the MIDI made from it plays the song once through, as the house MIDIs do). It goes through Anthropic's Message Batches API (no time limit, half price), so it takes a few minutes: the
// SongSelect timer (every 10 minutes) and the app's "Scores from Sheet Music" screen collect what's done. Each score is
// saved as a draft (Hymnal Scores › _Drafts › <book>, which the app doesn't use) with a MIDI made from it (beside it: the
// app's library would show it under Hymnal MIDI), until the Super Admin checks it and approves it (moved beside the other scores). The API key is in
// the script's properties (ANTHROPIC_API_KEY), set from the app; never sent back.
var AIS = 'AI Scores', AISHEAD = ['When', 'By', 'Title', 'Book', 'PDF', 'Batch', 'Status', 'Score draft', 'MIDI draft', 'Note', 'Done', 'Church', 'Tokens', 'Stage', 'Progress', 'Plan', 'Method', 'Reviewed'];
var AI_MODEL_DEFAULT = 'claude-opus-5-5';
// each church its own key (and its own Anthropic bill): a score is made with the key of the church that started it
function aiKey_(church) {
  var p = PropertiesService.getScriptProperties(), c = church || HOME_CHURCH;
  return p.getProperty('ANTHROPIC_API_KEY:' + c) || (c === HOME_CHURCH ? p.getProperty('ANTHROPIC_API_KEY') || '' : '');
}
function aiAnyKey_() { var p = PropertiesService.getScriptProperties().getProperties(); return Object.keys(p).some(function (k) { return /^ANTHROPIC_API_KEY/.test(k) && p[k]; }); }
var AI_LIB = function (me) { return !!me.super || me.church === HOME_CHURCH; };   // the shared library's keepers: approve, see every church's drafts
function aiModel_() { return PropertiesService.getScriptProperties().getProperty('CLAUDE_MODEL') || AI_MODEL_DEFAULT; }
function aiSetKey_(me, d) {
  var p = PropertiesService.getScriptProperties(), k = String(d.key || '').trim(), c = me.church || HOME_CHURCH;
  if (d.clear) { p.deleteProperty('ANTHROPIC_API_KEY:' + c); if (c === HOME_CHURCH) p.deleteProperty('ANTHROPIC_API_KEY'); }
  else if (d.key !== undefined) { if (!/^sk-ant-/.test(k)) return { ok: false, error: 'That doesn\'t look like a Claude API key (they start with sk-ant-).' }; p.setProperty('ANTHROPIC_API_KEY:' + c, k); }
  if (d.model !== undefined && me.super) { var m = String(d.model || '').trim(); if (m) p.setProperty('CLAUDE_MODEL', m); else p.deleteProperty('CLAUDE_MODEL'); }
  // GitHub (Super Admin): starts the picture reader (Audiveris) on GitHub Actions and collects what it read
  if (d.ghClear && me.super) p.deleteProperty('GITHUB_TOKEN');
  else if (d.ghKey !== undefined && me.super) { var g = String(d.ghKey || '').trim(); if (!/^(github_pat_|ghp_)/.test(g)) return { ok: false, error: 'That doesn\'t look like a GitHub token (they start with github_pat_ or ghp_).' }; p.setProperty('GITHUB_TOKEN', g); }
  return { ok: true, hasKey: !!aiKey_(c), model: aiModel_(), hasGh: !!ghKey_() };
}
function aiApi_(church, path, method, body) {
  var o = { method: method || 'get', muteHttpExceptions: true, headers: { 'x-api-key': aiKey_(church), 'anthropic-version': '2023-06-01', 'anthropic-beta': 'output-300k-2026-03-24' } };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  var r = UrlFetchApp.fetch(path.indexOf('http') === 0 ? path : 'https://api.anthropic.com' + path, o), code = r.getResponseCode(), text = r.getContentText();
  if (code >= 300) { var msg = text; try { msg = JSON.parse(text).error.message; } catch (e) {} throw new Error('Claude: ' + msg); }
  return text;
}
// A score is made in two steps, so its progress can be followed: a first look over the whole song (its parts, key, how many
// lines of music there are and how many measures each has, and the order it's sung in), then each line of music read on its
// own (all at once, in one batch: the batch says how many are done). The server joins the lines and writes the song out in
// the order it's sung (aiJoin_).
var AI_RULES = [   // the house rules: Hymnal Scores › _tools › Score creation guide.md (sections 7-8) and SongPoint › Score-making context.md
  'Parts (only the parts the page prints):',
  '- Two staves of four voices (treble staff: upper voice stems up, lower voice stems down; bass staff the same): four parts named exactly "Soprano", "Alto", "Tenor", "Bass", each on one staff with one voice. Soprano and Alto in treble clef, Tenor and Bass in bass clef. Where the two voices of a staff share one notehead (stems both ways), both parts sing it. Where only one voice is printed on a staff for a passage, both parts of that staff sing it.',
  '- Fewer printed voices (for example S/A on the treble staff and one bass line): only the printed parts. A melody-only lead sheet: one part named "Soprano" (never "Melody"). Melody with a piano bass line: "Soprano" and "Bass".',
  '- Each part: one note at a time (no <chord/>). Where a part divides, keep the upper note in Soprano and Tenor and the lower note in Alto and Bass.',
  '- Notes printed only for the accompaniment (piano-only staves, small cue notes, unworded fills) are not sung: rests instead, keeping the bar length. A SOLO passage: only the solo part sings, the others rest. Where a voice is silent, give it rests so every part has every measure.'
];
var AI_READ = [
  'Reading the notes: read every bar from the page; never copy a bar because it looks like an earlier one, and never fill in the "usual" harmony.',
  '- Place every notehead against the staff lines and ledger lines, one by one; below the treble staff the first ledger line is middle C (C4), above the bass staff it is C4 too. Where two voices share a stem as a stacked pair, the upper head is the higher part and the lower head the lower part.',
  '- A curve joining two notes of different pitch is a slur (the notes are both sung, on one syllable): never turn it into a tie. Only a curve joining two notes of the same pitch is a tie.',
  '- Read each note fresh, also in a phrase that looks like one already read: the same words can start on different notes.',
  '- Before answering, go through the line again measure by measure and check each part\'s notes against the page.',
  '',
  'Music:',
  '- Every measure of every part adds up exactly to its time signature (a pickup measure: implicit="yes"; the last measure may be short to match it).',
  '- Accidentals as printed (<alter> plus <accidental>). Dots, triplets (<time-modification>), rests, fermatas (normal length).',
  '- A tie holds one sound (<tie> and <tied>); a slur joins different notes (<slur>). The same pitch printed twice under one syllable is tied; it is struck again only for a new syllable. A tie or slur running on from the line before, or on to the next line, is marked (its stop, or its start) on this line\'s note.',
  '- A printed tempo: a <direction> with <metronome> and <sound tempo="..."/> where it stands, in the first part.',
  '- Chord symbols over the music: <harmony> (root, kind, bass) in the first part at the right beat.',
  '- Section names printed in boxes (VERSE, CHORUS, BRIDGE, TAG, …): a <direction placement="above"> with <rehearsal> giving the name capitalized like "Verse", "Chorus", "Bridge", in the first part where the section starts.',
  '- Repeat signs, first and second endings, segno and coda signs and D.S./D.C./To Coda/Fine words: as printed (<barline> with <repeat> and <ending>, <direction> with <segno>, <coda> or <words>).',
  '',
  'Words:',
  '- Every line of words printed under this line of music, numbered as in the whole song: the top line of words is <lyric number="1">, the next <lyric number="2">, and so on; where only one line of words is printed, it is number 1. Each with <syllabic> (single, begin, middle, end) and <text>; <extend/> for a held word.',
  '- Put the words on every part that sings them: where the parts move together, each part gets the same words on its own notes. A part with its own rhythm or an echo gets the words printed for it; never leave a singing part wordless or borrowing another part\'s syllables unless the page prints no words for it.',
  '- Two printed words on one note stay together on that note. Words in parentheses that are an instruction, not sung, are left out.'
];
var AI_PLAN = [
  'Look over this sheet music and describe how it is laid out. Do not write out the notes.',
  'Answer with JSON only, in this form:',
  '{"parts":["Soprano","Alto","Tenor","Bass"],"clefs":["G","G","F","F"],"fifths":3,"mode":"major","time":"4/4","tempo":66,"pickup":false,',
  ' "lines":[{"page":1,"line":1,"measures":4},{"page":1,"line":2,"measures":5}],',
  ' "verses":2,"route":[{"from":1,"to":12,"words":1},{"from":5,"to":10,"words":2}],',
  ' "composer":"…","lyricist":"…","rights":"…"}',
  '- parts and clefs: the sung parts, by the rules below (clefs "G", "G8" for a tenor\'s treble clef with an 8, or "F"). fifths: the key signature (sharps positive, flats negative). time: the first time signature. tempo: the printed beats per minute, or a fitting one if none is printed.',
  '- lines: every line of music (a system: all its staves together), in order, page by page and from the top of each page down, with how many measures it holds. Count a measure cut by a line\'s end once, in the line where it starts.',
  '- pickup: true if the song starts with a pickup (an incomplete first measure): it is measure 0 and the next one is 1. Otherwise the first measure is 1. The measures are numbered straight on through every line.',
  '- verses: the most lines of words that stand under the music anywhere.',
  '- route: the order the song is sung, as runs of measure numbers: repeats, first and second endings (the second time through, skip the measures under the "1." bracket), D.C., D.S., To Coda and Coda followed as printed; "sing 3 times" listed three times. "words": which line of words is sung on that run (1 = the top line). Use 0 when the lines of words are stacked verses under music written once with no repeat sign (a plain hymn): then the whole song is one run and every verse stays under it. Leave out a separate closing Amen and segue directions.',
  '- composer, lyricist and rights (the copyright line) as printed; "" if none.'
];
function aiOmrPrompt_(om, title) {
  return ['Look over this sheet music. Its notes and words have already been read from it: you only need to work out the order the song is sung in, its tempo and its credits. Do not write out any notes.',
    'The lines of music as read, with their measures (numbered straight on through the song' + (om.pickup ? '; measure 0 is the pickup' : '') + '):',
    om.lines.map(function (L) { return '- page ' + L.page + ', line ' + L.line + ': measures ' + L.from + '–' + L.to; }).join('\n'),
    'Use exactly these measure numbers.',
    'Answer with JSON only, in this form:',
    '{"route":[{"from":1,"to":12,"words":1},{"from":5,"to":10,"words":2}],"tempo":66,"composer":"…","lyricist":"…","rights":"…","lines_check":"ok"}',
    '- route: the order the song is sung, as runs of measure numbers: repeats, first and second endings (the second time through, skip the measures under the "1." bracket), D.C., D.S., To Coda and Coda followed as printed; "sing 3 times" listed three times. "words": which line of words is sung on that run (1 = the top line of words under the music). Use 0 when the lines of words are stacked verses under music written once with no repeat sign (a plain hymn): then the whole song is one run and every verse stays under it. Leave out a separate closing Amen and segue directions.',
    '- tempo: the printed beats per minute, or a fitting one if none is printed. composer, lyricist and rights (the copyright line) as printed; "" if none.',
    '- lines_check: "ok" if the lines and measure counts listed match the page; otherwise a short note of where they differ.',
    '', 'The song: ' + title].join('\n');
}
/** The new method's plan is back: the score read from the PDF is written out in the order sung (true when there's a draft). */
function aiOmrDone_(x, res) {
  var om = JSON.parse(x.plan || '{}');
  if (!res || res.type !== 'succeeded') { aiSet_(x, { status: 'problem', note: 'Claude couldn\'t work out the order sung' + (res && res.error ? ': ' + (res.error.message || res.error.type || '') : '.') }); return false; }
  var cp; try { var t = aiText_(res); cp = JSON.parse(t.slice(t.indexOf('{'), t.lastIndexOf('}') + 1)); } catch (e) { aiSet_(x, { status: 'problem', note: 'Claude\'s answer about the order sung wasn\'t readable.' }); return false; }
  var plan = { pickup: om.pickup, lines: om.lines, route: cp.route || [], tempo: +cp.tempo || om.tempo || 0, composer: cp.composer || '', lyricist: cp.lyricist || '', rights: cp.rights || '' };
  var xml0; try { xml0 = DriveApp.getFileById(om.omrFile).getBlob().getDataAsString('UTF-8'); } catch (e) { aiSet_(x, { status: 'problem', note: 'The score read from the PDF is missing.' }); return false; }
  var xml; try { xml = aiJoin_([xml0], plan, x.title); } catch (e) { aiSet_(x, { status: 'problem', note: 'Couldn\'t write out the order sung: ' + String(e.message || e).slice(0, 150) }); return false; }
  om.route = plan.route; om.linesCheck = String(cp.lines_check || ''); om.warn = plan.warn || '';
  x.plan = JSON.stringify(om);
  aiFinish_(x, xml);
  var notes = ['Needs review'];
  if (om.linesCheck && !/^ok\.?$/i.test(om.linesCheck)) notes.push('measure count: ' + om.linesCheck);
  if (om.problems && om.problems.length) notes.push(om.problems.length + ' reader warning' + (om.problems.length > 1 ? 's' : ''));
  if (x.note) notes.push(x.note);
  if (om.reader === 'picture') notes.splice(1, 0, 'read from a picture: check the notes and proofread the words (shape notes aren\'t understood)');
  aiSet_(x, { note: notes.join(' · '), method: om.reader === 'picture' ? 'picture' : 'pdf', plan: JSON.stringify(om) });
  try { aiReviewAdd_(x, om); } catch (e) {}
  return true;
}
// ---- the review queue: drafts made from the PDF's shapes get a once-over (by a Claude session working from Drive) before
// they're approved. Hymnal Scores › _Drafts › Review queue.md: a section per draft; its Status line is the switch.
var AI_REVIEW = 'Review queue.md';
function aiReviewFile_() {
  var f = aiSub_('Hymnal Scores', ['_Drafts']), it = f.getFilesByName(AI_REVIEW);
  if (it.hasNext()) return it.next();
  return f.createFile(AI_REVIEW, [
    '# Scores from Sheet Music: review queue', '',
    'Each section below is a draft score that SongPoint made from a SongSelect PDF: the notes and words were read straight from the PDF\'s shapes and text, and Claude only worked out the order the song is sung in. Every one gets a once-over before it is approved into the library.', '',
    '## How to review one', '',
    '1. Open the draft (`Hymnal Scores/_Drafts/<book>/<Title>.mxl`, compressed MusicXML) and its MIDI (`<Title> - All parts.mid` beside it), and compare them with the source PDF (listed in the section, under `SongPoint/`). `<Title> - read from PDF.musicxml` beside them is the score as printed (repeats not written out), before the order sung was applied.',
    '2. Check: every part\'s notes, rhythms, ties and rests; the words of every verse (on the right notes, hyphens, the tenor and bass words where they have their own); chord symbols and section names; the order sung (the "Route used" line, in the as-printed measure numbers) against the repeats, endings and D.S./Coda on the page; and anything under "Reader warnings" or "Measure check".',
    '3. To correct it, write the whole corrected score as plain (uncompressed) MusicXML to `Hymnal Scores/_Drafts/<book>/<Title> - reviewed.musicxml`. When the draft is marked reviewed, SongPoint swaps it in for the draft and makes the MIDI again from it. Keep the part names (Soprano, Alto, Tenor, Bass, or the parts there are) and divisions as they are.',
    '4. Mark it reviewed: change its line `- Status: Needs review` to `- Status: Reviewed` (a note after it is fine: `- Status: Reviewed: fixed alto m12`). SongPoint picks this up the next time its Scores from Sheet Music screen is opened (or within ten minutes) and shows the draft as Reviewed, ready to approve. Don\'t change the `## #<id>` heading lines.', '',
    'SongPoint sets the Status to Approved or Discarded itself when that happens in the app.', ''].join('\n'), 'text/markdown');
}
function aiPathOf_(id) {
  try { var f = DriveApp.getFileById(id), parts = [f.getName()], p = f.getParents(), home = home_().getId(), n = 0;
    while (p.hasNext() && n++ < 6) { var q = p.next(); if (q.getId() === home) { parts.unshift('SongPoint'); break; } parts.unshift(q.getName()); p = q.getParents(); }
    return parts.join('/'); } catch (e) { return id; }
}
function aiReviewAdd_(x, om) {
  var f = aiReviewFile_(), text = f.getBlob().getDataAsString('UTF-8');
  var route = (om.route || []).map(function (r) { return r.from + '–' + r.to + (r.words ? ' (words line ' + r.words + ')' : ' (all verses)'); }).join(', ') || 'one pass through';
  var sec = ['', '## #' + x.row + ' · ' + x.title + ' (' + x.book + ')', '',
    '- Status: Needs review',
    '- Made: ' + Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd HH:mm') + ' for ' + x.church + ', started by ' + x.by,
    '- Draft: `Hymnal Scores/_Drafts/' + x.book + '/' + x.title + '.mxl`',
    '- MIDI: `Hymnal Scores/_Drafts/' + x.book + '/' + x.title + ' - All parts.mid`',
    (om.reader === 'picture'
      ? '- As read from the picture by Audiveris (before the order sung): `Hymnal Scores/_Drafts/' + x.book + '/' + x.title + ' - read from picture.musicxml`. Read from a picture: check every note, and proofread the words closely (the first word of a verse and the letter l are often misread). Audiveris doesn\'t understand shape notes.'
      : '- As read from the PDF (before the order sung): `Hymnal Scores/_Drafts/' + x.book + '/' + x.title + ' - read from PDF.musicxml`'),
    (om.reader === 'picture' ? '- Source picture: `' : '- Source PDF: `') + aiPathOf_(x.pdf) + '`',
    '- Parts: ' + ((om.parts || []).join(', ') || '?') + ' · lines: ' + (om.lines || []).map(function (L) { return 'p' + L.page + ' line ' + L.line + ' m' + L.from + '–' + L.to; }).join(', '),
    '- Route used: ' + route,
    '- Measure check: ' + (om.linesCheck ? om.linesCheck : '(none)') + (om.warn ? ' · ' + om.warn : ''),
    '- Reader warnings: ' + ((om.problems || []).length ? '' : 'none')].concat((om.problems || []).map(function (p) { return '  - ' + p; }));
  f.setContent(text.replace(/\s*$/, '\n') + sec.join('\n') + '\n');
}
/** The Status lines of the review queue: { id: 'Needs review' | 'Reviewed…' | … } */
function aiReviewRead_() {
  var it = aiSub_('Hymnal Scores', ['_Drafts']).getFilesByName(AI_REVIEW); if (!it.hasNext()) return {};
  var out = {}, cur = null;
  it.next().getBlob().getDataAsString('UTF-8').split(/\r?\n/).forEach(function (l) {
    var h = /^##\s+#(\d+)\b/.exec(l); if (h) { cur = h[1]; return; }
    var st = /^-\s*Status:\s*(.+)$/.exec(l); if (st && cur && out[cur] === undefined) out[cur] = st[1].trim();
  });
  return out;
}
function aiReviewSet_(id, status) {
  try { var it = aiSub_('Hymnal Scores', ['_Drafts']).getFilesByName(AI_REVIEW); if (!it.hasNext()) return; var f = it.next(), lines = f.getBlob().getDataAsString('UTF-8').split('\n'), cur = null, done = false;
    lines = lines.map(function (l) { var h = /^##\s+#(\d+)\b/.exec(l); if (h) cur = h[1]; if (!done && cur === String(id) && /^-\s*Status:/.test(l)) { done = true; return '- Status: ' + status; } return l; });
    if (done) f.setContent(lines.join('\n')); } catch (e) {}
}
/** Drafts marked Reviewed in the queue: shown as reviewed (a corrected score left beside the draft is swapped in, and its MIDI made again). */
function aiReviewSync_() {
  var rows = aiRows_().filter(function (x) { return (x.method === 'pdf' || x.method === 'picture') && x.status === 'ready' && !x.reviewed; }); if (!rows.length) return;
  var st = aiReviewRead_();
  rows.forEach(function (x) {
    var s0 = st[String(x.row)]; if (!s0 || !/^reviewed/i.test(s0)) return;
    var note = x.note.replace(/^Needs review( · )?/, '');
    try {
      var folder = DriveApp.getFileById(x.draft).getParents().next(), fx = folder.getFilesByName(x.title + ' - reviewed.musicxml');
      if (fx.hasNext()) { var rf = fx.next(), xml = rf.getBlob().getDataAsString('UTF-8'); XmlService.parse(xml);
        var nf = folder.createFile(aiMxl_(xml, x.title).setName(x.title + '.mxl')); DriveApp.getFileById(x.draft).setTrashed(true); x.draft = nf.getId();
        try { var mname = x.title + ' - All parts.mid', mm = folder.createFile(Utilities.newBlob(musicXmlMidi_(xml), 'audio/midi', mname)); if (x.midi) try { DriveApp.getFileById(x.midi).setTrashed(true); } catch (e) {} x.midi = mm.getId(); } catch (e) {}
        rf.setTrashed(true); note = 'corrected in review' + (note ? ' · ' + note : ''); }
    } catch (e) { note = 'the reviewed score couldn\'t be used: ' + String(e.message || e).slice(0, 80) + (note ? ' · ' + note : ''); }
    aiSet_(x, { reviewed: Date.now(), note: ('Reviewed' + (s0.length > 8 ? ' (' + s0.replace(/^reviewed[:\s]*/i, '') + ')' : '') + (note ? ' · ' + note : '')).slice(0, 400) });
  });
}
function aiLinePrompt_(plan, k) {
  var L = plan.lines[k];
  return ['Transcribe ONE line of music from this sheet music into a MusicXML 3.1 score-partwise document: line ' + L.line + ' on page ' + L.page +
    ' (counting the lines of music from the top of that page), which holds measures ' + L.from + ' to ' + L.to + ' of the song. Only that line: nothing before or after it.',
    'The song as a whole (from a first look over it): ' + JSON.stringify({ parts: plan.parts, clefs: plan.clefs, fifths: plan.fifths, mode: plan.mode, time: plan.time, verses: plan.verses }) + '.',
    'Use exactly those parts, in that order: <score-part id="P1"> with <part-name>' + plan.parts[0] + '</part-name>, and so on. Number the measures ' + L.from + ' to ' + L.to + ' (the measure number attribute)' + (L.from === 0 ? '; measure 0 is the pickup (implicit="yes")' : '') + '.',
    'In each part\'s first measure: <attributes> with <divisions>12</divisions>, the key and time signature in force on this line, and the part\'s clef.',
    ''].concat(AI_RULES, [''], AI_READ, ['',
    'No <work>, <identification>, <print>, <defaults> or <credit>.',
    'Answer with the MusicXML only, starting with <?xml and ending with </score-partwise>. No comments, no explanation.']).join('\n');
}
function aiReq_(id, pdf, text, max, media) {
  var src = media && /^image\//.test(media) ? { type: 'image', source: { type: 'base64', media_type: media, data: pdf } } : { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: pdf } };
  return { custom_id: id, params: { model: aiModel_(), max_tokens: max, messages: [{ role: 'user', content: [src, { type: 'text', text: text }] }] } };
}
// ---- pictures of sheet music (PNG/JPG): read by Audiveris (open-source music reader) on GitHub Actions (.github/workflows/omr.yml);
// what it reads comes back like the PDF reader's score, and Claude only works out the order sung. It doesn't know shape notes.
var GH_REPO = 'MMCSongPoint/mmcsongpoint.github.io';
function ghKey_() { return PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN') || ''; }
function ghApi_(path, method, body, raw) {
  var o = { method: method || 'get', muteHttpExceptions: true, followRedirects: !raw, headers: { Authorization: 'Bearer ' + ghKey_(), Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' } };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  var r = UrlFetchApp.fetch('https://api.github.com' + path, o);
  if (raw) return r;
  var code = r.getResponseCode(); if (code >= 300) { var msg = r.getContentText(); try { msg = JSON.parse(msg).message; } catch (e) {} throw new Error('GitHub: ' + msg); }
  return r.getContentText() ? JSON.parse(r.getContentText()) : {};
}
function aiIsPicture_(f) { return /^image\/(png|jpe?g)$/.test(f.getMimeType()) || /\.(png|jpe?g)$/i.test(f.getName()); }
function aiPicMime_(f) { return /\.jpe?g$/i.test(f.getName()) || /jpe?g/.test(f.getMimeType()) ? 'image/jpeg' : 'image/png'; }
/** The picture for Claude (at most about 4.5 MB: a bigger one is sent as Drive's smaller copy of it). */
function aiPicFor_(f) {
  if (/pdf/i.test(f.getMimeType())) return { data: Utilities.base64Encode(f.getBlob().getBytes()), media: 'application/pdf' };
  if (f.getSize() < 4.5 * 1024 * 1024) return { data: Utilities.base64Encode(f.getBlob().getBytes()), media: aiPicMime_(f) };
  var t = Drive.Files.get(f.getId(), { fields: 'thumbnailLink', supportsAllDrives: true }).thumbnailLink;
  var b = UrlFetchApp.fetch(String(t).replace(/=s\d+$/, '=s2400'), { headers: auth_() }).getBlob();
  return { data: Utilities.base64Encode(b.getBytes()), media: b.getContentType() || 'image/png' };
}
/** Starts the picture reader for a job; its run is found again by its name ("omr <tag>"). */
function aiPicStart_(x) {
  var tag = x.row + '-' + Date.now().toString(36);
  ghApi_('/repos/' + GH_REPO + '/actions/workflows/omr.yml/dispatches', 'post', { ref: 'main', inputs: { job: tag, fileId: x.pdf } });
  aiSet_(x, { batch: 'gh:' + tag, stage: 'picture', progress: '' });
}
/** The picture reader's run: when it's done, its score goes to Claude for the order sung (true if it moved on). */
function aiPicPoll_(x) {
  var tag = x.batch.slice(3), runs = ghApi_('/repos/' + GH_REPO + '/actions/workflows/omr.yml/runs?event=workflow_dispatch&per_page=40').workflow_runs || [];
  var run = runs.filter(function (r) { return r.display_title === 'omr ' + tag; })[0];
  if (!run) { if (Date.now() - x.when > 30 * 60000) aiSet_(x, { status: 'problem', note: 'The picture reader didn\'t start on GitHub.' }); return false; }
  if (run.status !== 'completed') { if (x.progress !== run.status) aiSet_(x, { progress: run.status }); return false; }
  if (run.conclusion !== 'success') { aiSet_(x, { status: 'problem', note: 'The picture reader stopped (' + run.conclusion + '): ' + run.html_url }); return false; }
  var arts = ghApi_('/repos/' + GH_REPO + '/actions/runs/' + run.id + '/artifacts').artifacts || [];
  if (!arts.length) { aiSet_(x, { status: 'problem', note: 'The picture reader left nothing: ' + run.html_url }); return false; }
  var r0 = ghApi_('/repos/' + GH_REPO + '/actions/artifacts/' + arts[0].id + '/zip', 'get', null, true), loc = r0.getHeaders()['Location'] || r0.getHeaders()['location'];
  var zip = (loc ? UrlFetchApp.fetch(loc) : r0).getBlob().setContentType('application/zip'), files = Utilities.unzip(zip), score = null, layout = null;
  files.forEach(function (b) { var n = b.getName(); if (/score\.musicxml$/.test(n)) score = b.getDataAsString('UTF-8'); if (/layout\.json$/.test(n)) layout = JSON.parse(b.getDataAsString('UTF-8')); });
  if (!score || !layout || !layout.lines || !layout.lines.length) {
    var why = layout && layout.problems && layout.problems.length ? layout.problems.join('; ') : 'no music was found in the picture (is it sheet music, and sharp enough?)';
    aiSet_(x, { status: 'problem', note: 'The picture reader couldn\'t read it: ' + why }); return false;
  }
  try { XmlService.parse(score); } catch (e) { aiSet_(x, { status: 'problem', note: 'The picture reader\'s score isn\'t valid MusicXML.' }); return false; }
  var sfo = aiSub_('Hymnal Scores', ['_Drafts', x.book]), oname = x.title + ' - read from picture.musicxml', oo = sfo.getFilesByName(oname); while (oo.hasNext()) oo.next().setTrashed(true);
  var of = sfo.createFile(Utilities.newBlob(score, 'application/xml', oname));
  var om = { omrFile: of.getId(), lines: layout.lines, pickup: !!layout.pickup, tempo: +layout.tempo || 0, problems: (layout.problems || []).slice(0, 80).map(String), parts: layout.parts || [], reader: 'picture' };
  var pic = aiPicFor_(DriveApp.getFileById(x.pdf));
  var id = aiBatch_(x.church, [aiReq_('plan', pic.data, aiOmrPrompt_(om, x.title), 32000, pic.media)]);
  aiSet_(x, { batch: id, stage: 'omr', plan: JSON.stringify(om), progress: '' });
  return true;
}
function aiBatch_(church, requests) { return JSON.parse(aiApi_(church, '/v1/messages/batches', 'post', { requests: requests })).id; }
function aiText_(res) { return (res.message.content || []).filter(function (c) { return c.type === 'text'; }).map(function (c) { return c.text; }).join(''); }
function aiXmlOf_(text) {
  var a = text.indexOf('<?xml'), z = text.lastIndexOf('</score-partwise>'); if (a < 0) a = text.indexOf('<score-partwise');
  if (a < 0 || z < 0) throw new Error('the answer wasn\'t a score');
  var xml = text.slice(a, z + '</score-partwise>'.length); XmlService.parse(xml); return xml;
}
function aiRows_() {
  var sh = tab_(AIS, AISHEAD), n = sh.getLastRow() - 1; if (n < 1) return [];
  return sh.getRange(2, 1, n, AISHEAD.length).getValues().map(function (r, i) {
    return { row: i + 2, when: r[0] ? new Date(r[0]).getTime() : 0, by: String(r[1]), title: String(r[2]), book: String(r[3]), pdf: String(r[4]), batch: String(r[5]),
      status: String(r[6]), draft: String(r[7]), midi: String(r[8]), note: String(r[9]), done: r[10] ? new Date(r[10]).getTime() : 0, church: String(r[11] || HOME_CHURCH), tokens: String(r[12] || ''), stage: String(r[13] || ''), progress: String(r[14] || ''), plan: String(r[15] || ''), method: String(r[16] || ''), reviewed: r[17] ? new Date(r[17]).getTime() || String(r[17]) : '' };
  });
}
function aiSet_(x, o) {
  var sh = tab_(AIS, AISHEAD); Object.keys(o).forEach(function (k) { x[k] = o[k]; });
  sh.getRange(x.row, 6, 1, 13).setValues([[x.batch, x.status, x.draft, x.midi, x.note, x.done ? new Date(x.done) : '', x.church || HOME_CHURCH, x.tokens || '', x.stage || '', x.progress || '', x.plan || '', x.method || '',
    x.reviewed ? (typeof x.reviewed === 'number' ? new Date(x.reviewed) : x.reviewed) : '']]);
}
/** Starts a score: { fileId (the PDF), title, book }. */
function aiScoreStart_(me, d) {
  var church = me.church || HOME_CHURCH;
  if (!aiKey_(church)) return { ok: false, error: 'Add your church\'s Claude API key first (Settings › Scores from Sheet Music).' };
  var f; try { f = DriveApp.getFileById(String(d.fileId || '')); } catch (e) { return { ok: false, error: 'That PDF isn\'t there.' }; }
  if (f.getSize() > 25 * 1024 * 1024) return { ok: false, error: 'That PDF is too big (25 MB at most).' };
  var title = ssSafe_(d.title || f.getName().replace(/[-_]+(vocal|lead|piano|choral|satb)\b.*$/i, '').replace(/\.(pdf|png|jpe?g)$/i, '')), book = ssSafe_(d.book || SS_DEFAULT_BOOK) || SS_DEFAULT_BOOK;
  var open = aiRows_().filter(function (x) { return x.title === title && x.book === book && /^(waiting|ready)$/.test(x.status); })[0];
  if (open) return { ok: true, job: aiOut_(open), already: true };
  // notes and words read from the PDF on the device (the app): Claude only works out the order the song is sung in
  if (d.omr && d.omr.xml && d.omr.lines && d.omr.lines.length) {
    try { XmlService.parse(String(d.omr.xml)); } catch (e) { return { ok: false, error: 'The score read from the PDF isn\'t valid MusicXML.' }; }
    var sfo = aiSub_('Hymnal Scores', ['_Drafts', book]), oname = title + ' - read from PDF.musicxml', oo = sfo.getFilesByName(oname); while (oo.hasNext()) oo.next().setTrashed(true);
    var of = sfo.createFile(Utilities.newBlob(String(d.omr.xml), 'application/xml', oname));
    var om = { omrFile: of.getId(), lines: d.omr.lines, pickup: !!d.omr.pickup, tempo: +d.omr.tempo || 0, problems: (d.omr.problems || []).slice(0, 80).map(String), parts: d.omr.parts || [] };
    var oid = aiBatch_(church, [aiReq_('plan', Utilities.base64Encode(f.getBlob().getBytes()), aiOmrPrompt_(om, title), 32000)]);
    var sh0 = tab_(AIS, AISHEAD); sh0.appendRow([new Date(), me.name || me.username, title, book, f.getId(), oid, 'waiting', '', '', '', '', church, '', 'omr', '', JSON.stringify(om), 'pdf', '']);
    return { ok: true, job: aiOut_({ row: sh0.getLastRow(), when: Date.now(), by: me.name || me.username, title: title, book: book, pdf: f.getId(), batch: oid, status: 'waiting', draft: '', midi: '', note: '', done: 0, church: church, stage: 'omr', progress: '', method: 'pdf' }) };
  }
  // a picture, or a PDF with nothing drawn to read (a scan): read by Audiveris on GitHub, then Claude works out the order
  // sung. (Claude reading every line itself costs dollars a song: only when there's no GitHub key.)
  if (aiIsPicture_(f) || (/pdf/i.test(f.getMimeType()) && ghKey_())) {
    if (!ghKey_()) return { ok: false, error: 'Pictures of sheet music are read on GitHub: the Super Admin needs to add the GitHub key first (Scores from Sheet Music).' };
    var shp = tab_(AIS, AISHEAD); shp.appendRow([new Date(), me.name || me.username, title, book, f.getId(), '', 'waiting', '', '', '', '', church, '', 'picture', '', '', 'picture', '']);
    var xp = aiRows_().filter(function (q) { return q.row === shp.getLastRow(); })[0];
    try { aiPicStart_(xp); } catch (e) { aiSet_(xp, { status: 'problem', note: String(e.message || e).slice(0, 200) }); return { ok: false, error: String(e.message || e) }; }
    return { ok: true, job: aiOut_(xp) };
  }
  // step 1: the first look over the song (Opus 5.5 thinks first, always, and that counts toward max_tokens)
  var id = aiBatch_(church, [aiReq_('plan', Utilities.base64Encode(f.getBlob().getBytes()), AI_PLAN.concat([''], AI_RULES, ['', 'The song: ' + title]).join('\n'), 64000)]);
  var sh = tab_(AIS, AISHEAD); sh.appendRow([new Date(), me.name || me.username, title, book, f.getId(), id, 'waiting', '', '', '', '', church, '', 'plan', '', '']);
  return { ok: true, job: aiOut_({ row: sh.getLastRow(), when: Date.now(), by: me.name || me.username, title: title, book: book, pdf: f.getId(), batch: id, status: 'waiting', draft: '', midi: '', note: '', done: 0, church: church, stage: 'plan', progress: '' }) };
}
// what a score cost, from the tokens Claude used (input/output; thinking counts as output). Batch prices (half the usual),
// per million tokens; a model not listed shows its tokens only.
var AI_PRICE = { 'claude-opus-5-5': [2, 10] };   // (Opus 5.5 batch, Dec 2026)
function aiCost_(x) {
  var m = String(x.tokens || '').match(/^(\d+)\/(\d+)(?:\/(.+))?$/); if (!m) return null;
  var pr = AI_PRICE[m[3] || AI_MODEL_DEFAULT]; return pr ? Math.round((m[1] * pr[0] + m[2] * pr[1]) / 1e4) / 100 : null;
}
function aiTokens_(x, res) {
  var u = res && res.message && res.message.usage; if (!u) return;
  var inp = (u.input_tokens || 0) + (u.cache_read_input_tokens || 0) + (u.cache_creation_input_tokens || 0);
  var m = String(x.tokens || '').match(/^(\d+)\/(\d+)/), a = m ? +m[1] : 0, b = m ? +m[2] : 0;
  x.tokens = (a + inp) + '/' + (b + (u.output_tokens || 0)) + '/' + (res.message.model || aiModel_());
}
function aiOut_(x) { return { id: x.row, when: x.when, by: x.by, title: x.title, book: x.book, pdf: x.pdf, status: x.status, draft: x.draft, midi: x.midi, note: x.note, done: x.done, church: x.church, tokens: x.tokens, cost: aiCost_(x), stage: x.stage || '', progress: x.progress || '', method: x.method || '', reviewed: !!x.reviewed }; }
function aiSub_(top, path) { var f = folder_(top); path.forEach(function (n) { var it = f.getFoldersByName(n); f = it.hasNext() ? it.next() : f.createFolder(n); }); return f; }
/** Collects finished scores: each becomes a draft score (.mxl) and a draft MIDI. */
function aiScoresPoll_() {
  if (!aiAnyKey_() && !ghKey_()) return 0;
  var n = 0;
  aiRows_().filter(function (x) { return x.status === 'waiting' && x.batch; }).forEach(function (x) {
    if (x.stage === 'picture') { try { if (ghKey_()) aiPicPoll_(x); } catch (e) { aiSet_(x, { note: String(e.message || e).slice(0, 200) }); } return; }
    try {
      var b = JSON.parse(aiApi_(x.church, '/v1/messages/batches/' + x.batch));
      if (b.processing_status !== 'ended') {
        var c = b.request_counts;   // the lines done so far
        if (x.stage === 'lines' && c) { var tot = c.processing + c.succeeded + c.errored + c.canceled + c.expired, pg = (tot - c.processing) + '/' + tot; if (pg !== x.progress) aiSet_(x, { progress: pg }); }
        if (Date.now() - x.when > 26 * 3600 * 1000) aiSet_(x, { status: 'problem', note: 'Claude didn\'t finish it in a day.' });
        return;
      }
      var results = aiApi_(x.church, b.results_url).split('\n').filter(String).map(function (l) { return JSON.parse(l); });
      results.forEach(function (r) { try { aiTokens_(x, r.result); } catch (e) {} });
      if (x.stage === 'plan') return aiPlanDone_(x, results[0] && results[0].result);
      if (x.stage === 'omr') { if (aiOmrDone_(x, results[0] && results[0].result)) n++; return; }
      if (x.stage === 'lines') { if (aiLinesDone_(x, results)) n++; return; }
      // made in one go (before the two steps)
      var res = results[0] && results[0].result;
      if (!res || res.type !== 'succeeded') return aiSet_(x, { status: 'problem', note: 'Claude couldn\'t do it' + (res && res.error ? ': ' + (res.error.message || res.error.type || '') : '.') });
      if (res.message.stop_reason === 'max_tokens') return aiSet_(x, { status: 'problem', note: 'The score was too long for one answer.' });
      var xml; try { xml = aiXmlOf_(aiText_(res)); } catch (e) { return aiSet_(x, { status: 'problem', note: 'Claude\'s answer: ' + String(e.message || e).slice(0, 120) }); }
      aiFinish_(x, xml); n++;
    } catch (e) { aiSet_(x, { note: String(e.message || e).slice(0, 200) }); }
  });
  return n;
}
/** Step 1 done: the lines of music, each read on its own (one batch). */
function aiPlanDone_(x, res) {
  if (!res || res.type !== 'succeeded') return aiSet_(x, { status: 'problem', note: 'Claude couldn\'t look over the song' + (res && res.error ? ': ' + (res.error.message || res.error.type || '') : '.') });
  var plan; try { var t = aiText_(res); plan = JSON.parse(t.slice(t.indexOf('{'), t.lastIndexOf('}') + 1)); } catch (e) { return aiSet_(x, { status: 'problem', note: 'Claude\'s look over the song wasn\'t readable.' }); }
  if (!plan.lines || !plan.lines.length || !plan.parts || !plan.parts.length) return aiSet_(x, { status: 'problem', note: 'Claude found no lines of music.' });
  var at = plan.pickup ? 0 : 1;
  plan.lines.forEach(function (L) { L.from = at; L.to = at + Math.max(1, +L.measures || 1) - 1; at = L.to + 1; });
  var pdf = Utilities.base64Encode(DriveApp.getFileById(x.pdf).getBlob().getBytes());
  var id = aiBatch_(x.church, plan.lines.map(function (L, k) { return aiReq_('L' + k, pdf, aiLinePrompt_(plan, k) + '\n\nThe song: ' + x.title, 64000); }));
  aiSet_(x, { batch: id, stage: 'lines', progress: '0/' + plan.lines.length, plan: JSON.stringify(plan) });
}
/** Step 2 done: the lines joined into the song (true when there's a draft). */
function aiLinesDone_(x, results) {
  var plan = JSON.parse(x.plan), by = {}, bad = [], xmls = [];
  results.forEach(function (r) { by[r.custom_id] = r.result; });
  plan.lines.forEach(function (L, k) {
    var res = by['L' + k];
    try { if (!res || res.type !== 'succeeded') throw new Error(); xmls.push(aiXmlOf_(aiText_(res))); } catch (e) { bad.push(k + 1); }
  });
  if (bad.length) { aiSet_(x, { status: 'problem', note: 'Claude couldn\'t read line' + (bad.length > 1 ? 's ' : ' ') + bad.join(', ') + ' of ' + plan.lines.length + '.' }); return false; }
  var xml; try { xml = aiJoin_(xmls, plan, x.title); } catch (e) { aiSet_(x, { status: 'problem', note: 'Couldn\'t join the lines: ' + String(e.message || e).slice(0, 150) }); return false; }
  aiFinish_(x, xml); return true;
}
/** A finished score: saved as a draft with its MIDI. */
function aiFinish_(x, xml) {
  var mxl = aiMxl_(xml, x.title);
  var sf = aiSub_('Hymnal Scores', ['_Drafts', x.book]), old = sf.getFilesByName(x.title + '.mxl'); while (old.hasNext()) old.next().setTrashed(true);
  var sfile = sf.createFile(mxl.setName(x.title + '.mxl')), mid = '', note = '';
  try {
    var mname = x.title + ' - All parts.mid', om = sf.getFilesByName(mname); while (om.hasNext()) om.next().setTrashed(true);
    mid = sf.createFile(Utilities.newBlob(musicXmlMidi_(xml), 'audio/midi', mname)).getId();
  } catch (e) { note = 'No MIDI: ' + String(e.message || e).slice(0, 120); }
  if (x.plan) try { var pl = JSON.parse(x.plan); if (pl.warn) note = (note ? note + ' · ' : '') + pl.warn; } catch (e) {}
  aiSet_(x, { status: 'ready', draft: sfile.getId(), midi: mid, note: note, done: Date.now(), progress: '' });
}
/** The lines of music joined into one score, then written out in the order the song is sung (the plan's route): each pass
 *  keeps the words sung on it; repeat signs, endings, segno and coda signs go. */
// a copy of an element that can go into another document (Apps Script's elements have no clone())
function xmlCopy_(el) { return XmlService.parse('<w>' + XmlService.getRawFormat().format(el).replace(/^\s*<\?xml[^>]*\?>/, '') + '</w>').getRootElement().getChildren()[0].detach(); }
function aiJoin_(xmls, plan, title) {
  var docs = xmls.map(function (t) { return XmlService.parse(t); }), base = docs[0], root = base.getRootElement(), ns = root.getNamespace();
  var nP = root.getChildren('part', ns).length, cols = [], nums = [];
  for (var p = 0; p < nP; p++) cols.push([]);
  docs.forEach(function (d, k) {
    var r = d.getRootElement(), ps = r.getChildren('part', r.getNamespace());
    if (ps.length !== nP) throw new Error('line ' + (k + 1) + ' has ' + ps.length + ' parts, not ' + nP);
    var ms0 = ps[0].getChildren('measure', r.getNamespace());
    ps.forEach(function (pt, pi) {
      var ms = pt.getChildren('measure', r.getNamespace());
      if (ms.length !== ms0.length) throw new Error('line ' + (k + 1) + ': the parts have different numbers of measures');
      ms.forEach(function (m) { cols[pi].push(xmlCopy_(m)); });
    });
    ms0.forEach(function (m, i) { var a = m.getAttribute('number'), v = a ? parseInt(a.getValue(), 10) : NaN; nums.push(isNaN(v) ? null : v); });
  });
  // the measure numbers: as the lines numbered them, if they run straight on; otherwise counted
  var first = plan.pickup ? 0 : 1, ok = nums.every(function (v, i) { return v === first + i; });
  if (!ok) { nums = nums.map(function (v, i) { return first + i; }); plan.warn = 'The lines\' measures didn\'t number straight on: the order sung may be off, check it'; }
  var at = {}; nums.forEach(function (v, i) { at[v] = i; });
  var last = nums[nums.length - 1], route = (plan.route || []).filter(function (r) { return r && r.from != null && r.to != null; });
  if (!route.length) route = [{ from: first, to: last, words: 0 }];
  var kids = function (e, n) { return e.getChildren(n, ns); }, kid = function (e, n) { return e.getChild(n, ns); };
  var lyricNo = function (l) { var a = l.getAttribute('number'); return a ? parseInt(a.getValue(), 10) || 1 : 1; };
  var notesOf = function (m) { return kids(m, 'note'); };
  // the route, measure by measure
  var seq = [];
  route.forEach(function (r) { for (var v = Math.max(first, +r.from); v <= Math.min(last, +r.to); v++) if (at[v] != null) seq.push({ i: at[v], v: v, w: +r.words || 0 }); });
  if (!seq.length) throw new Error('the order sung has no measures');
  var outParts = root.getChildren('part', ns);
  for (var pi = 0; pi < nP; pi++) {
    var part = outParts[pi]; kids(part, 'measure').forEach(function (m) { part.removeContent(m); });
    var lastKey = '', lastTime = '', lastClef = '';
    seq.forEach(function (q, si) {
      var m = xmlCopy_(cols[pi][q.i]), notes = notesOf(m);
      m.setAttribute('number', String(seq[0].v === 0 ? si : si + 1));
      if (q.v !== 0) m.removeAttribute('implicit');
      // words: the line sung on this pass (a measure with only one line of words keeps it)
      if (q.w > 0) {
        var higher = notes.some(function (n) { return kids(n, 'lyric').some(function (l) { return lyricNo(l) > 1; }); });
        notes.forEach(function (n) { kids(n, 'lyric').forEach(function (l) {
          var no = lyricNo(l); if (no === q.w || (!higher && no === 1)) l.setAttribute('number', '1'); else n.removeContent(l);
        }); });
      }
      // repeat signs, endings, segno, coda, D.S. and the like: gone (the song is written out)
      kids(m, 'barline').forEach(function (b) { if (kid(b, 'repeat') || kid(b, 'ending') || kid(b, 'segno') || kid(b, 'coda')) m.removeContent(b); });
      kids(m, 'direction').forEach(function (d) {
        var types = kids(d, 'direction-type'), jump = types.some(function (t) { return kid(t, 'segno') || kid(t, 'coda') || kids(t, 'words').some(function (w) { return /\b(d\.?\s?[sc]\.?|dal segno|da capo|to coda|coda|fine)\b/i.test(w.getText()); }); });
        var snd = kid(d, 'sound'); if (snd) ['dalsegno', 'dacapo', 'tocoda', 'coda', 'segno', 'fine'].forEach(function (a) { snd.removeAttribute(a); });
        if (jump) m.removeContent(d);
      });
      kids(m, 'sound').forEach(function (snd) { if (['dalsegno', 'dacapo', 'tocoda', 'coda', 'segno', 'fine'].some(function (a) { return snd.getAttribute(a); })) m.removeContent(snd); });
      // a tie can't run on across a jump in the music
      var prev = seq[si - 1], next = seq[si + 1];
      var cut = function (n, type) { kids(n, 'tie').forEach(function (t) { if (t.getAttribute('type').getValue() === type) n.removeContent(t); });
        var no = kid(n, 'notations'); if (no) kids(no, 'tied').forEach(function (t) { if (t.getAttribute('type').getValue() === type) no.removeContent(t); }); };
      if (!next || next.v !== q.v + 1) { var pn = notes.filter(function (n) { return kid(n, 'pitch'); }); if (pn.length) cut(pn[pn.length - 1], 'start'); }
      if (!prev || prev.v !== q.v - 1) { var fn = notes.filter(function (n) { return kid(n, 'pitch'); }); if (fn.length) cut(fn[0], 'stop'); }
      // key, time and clef only where they change
      kids(m, 'attributes').forEach(function (a) {
        var k = kid(a, 'key'), t = kid(a, 'time'), c = kid(a, 'clef'), dv = kid(a, 'divisions');
        var ks = k ? XmlService.getRawFormat().format(k) : '', ts = t ? XmlService.getRawFormat().format(t) : '', cs = c ? XmlService.getRawFormat().format(c) : '';
        if (si > 0) {
          if (k && ks === lastKey) a.removeContent(k);
          if (t && ts === lastTime) a.removeContent(t);
          if (c && cs === lastClef) a.removeContent(c);
          if (dv && dv.getText() === '12') a.removeContent(dv);
        }
        if (k) lastKey = ks; if (t) lastTime = ts; if (c) lastClef = cs;
        if (!a.getChildren().length) m.removeContent(a);
      });
      part.addContent(m);
    });
    // the end
    var ms = kids(part, 'measure'), lm = ms[ms.length - 1];
    kids(lm, 'barline').forEach(function (b) { lm.removeContent(b); });
    lm.addContent(XmlService.createElement('barline', ns).setAttribute('location', 'right').addContent(XmlService.createElement('bar-style', ns).setText('light-heavy')));
  }
  // title, credits, and the tempo if no line had it
  ['work', 'movement-title', 'identification', 'defaults', 'credit'].forEach(function (n) { kids(root, n).forEach(function (e) { root.removeContent(e); }); });
  var idn = XmlService.createElement('identification', ns);
  if (plan.composer) idn.addContent(XmlService.createElement('creator', ns).setAttribute('type', 'composer').setText(String(plan.composer)));
  if (plan.lyricist) idn.addContent(XmlService.createElement('creator', ns).setAttribute('type', 'lyricist').setText(String(plan.lyricist)));
  idn.addContent(XmlService.createElement('rights', ns).setText((plan.rights ? plan.rights + ' · ' : '') + 'Private practice copy'));
  root.addContent(0, idn);
  root.addContent(0, XmlService.createElement('work', ns).addContent(XmlService.createElement('work-title', ns).setText(title)));
  var hasTempo = XmlService.getRawFormat().format(base).indexOf('tempo=') >= 0;
  if (!hasTempo && plan.tempo) {
    var m1 = kids(outParts[0], 'measure')[0], dir = XmlService.createElement('direction', ns).setAttribute('placement', 'above');
    dir.addContent(XmlService.createElement('direction-type', ns).addContent(XmlService.createElement('metronome', ns)
      .addContent(XmlService.createElement('beat-unit', ns).setText('quarter')).addContent(XmlService.createElement('per-minute', ns).setText(String(plan.tempo)))));
    dir.addContent(XmlService.createElement('sound', ns).setAttribute('tempo', String(plan.tempo)));
    // first in the measure, after its attributes (Apps Script's elements have no indexOf: the attributes are put back in front)
    var at0 = kid(m1, 'attributes'); m1.addContent(0, dir); if (at0) { at0.detach(); m1.addContent(0, at0); }
  }
  return XmlService.getRawFormat().format(base);
}
function aiScores_(me, d) {
  var got = 0; try { got = aiScoresPoll_(); } catch (e) {}
  try { aiReviewSync_(); } catch (e) {}
  try { aiRows_().filter(function (x) { return !x.tokens && !x.stage && x.batch && /ready|approved|problem/.test(x.status) && aiKey_(x.church); }).slice(0, 5).forEach(function (x) {
    var b = JSON.parse(aiApi_(x.church, '/v1/messages/batches/' + x.batch)); if (!b.results_url) return;
    aiTokens_(x, JSON.parse(aiApi_(x.church, b.results_url).split('\n').filter(String)[0]).result);
  }); } catch (e) {}
  var lib = AI_LIB(me), mine = me.church || HOME_CHURCH;
  return { ok: true, hasKey: !!aiKey_(mine), hasGh: !!ghKey_(), model: aiModel_(), lib: lib, got: got,
    jobs: aiRows_().filter(function (x) { return x.status !== 'discarded' && (lib || x.church === mine); }).reverse().slice(0, 100).map(aiOut_) };
}
function aiJob_(d, me) { var id = Number(d.id); return aiRows_().filter(function (x) { return x.row === id && (!me || AI_LIB(me) || x.church === (me.church || HOME_CHURCH)); })[0]; }
function aiMxl_(xml, title) {
  var container = '<?xml version="1.0" encoding="UTF-8"?><container><rootfiles><rootfile full-path="score.musicxml" media-type="application/vnd.recordare.musicxml+xml"/></rootfiles></container>';
  return Utilities.zip([Utilities.newBlob('application/vnd.recordare.musicxml', 'text/plain', 'mimetype'), Utilities.newBlob(container, 'text/xml', 'META-INF/container.xml'),
    Utilities.newBlob(xml, 'application/xml', 'score.musicxml')], title + '.mxl');
}
/** A corrected draft: its score replaced and its MIDI made again. */
function aiScoreSave_(me, d) {
  var x = aiJob_(d, me); if (!x || x.status !== 'ready' || !x.draft) return { ok: false, error: 'Only a draft that\'s ready can be corrected.' };
  var xml = String(d.xml || ''); try { XmlService.parse(xml); } catch (e) { return { ok: false, error: 'That isn\'t valid MusicXML.' }; }
  var f = DriveApp.getFileById(x.draft), folder = f.getParents().next();
  var nf = folder.createFile(aiMxl_(xml, x.title).setName(x.title + '.mxl')); f.setTrashed(true);
  var mid = x.midi;
  try { var mname = x.title + ' - All parts.mid', nm = folder.createFile(Utilities.newBlob(musicXmlMidi_(xml), 'audio/midi', mname)); if (x.midi) try { DriveApp.getFileById(x.midi).setTrashed(true); } catch (e) {} mid = nm.getId(); } catch (e) {}
  aiSet_(x, { draft: nf.getId(), midi: mid, note: (x.note ? x.note + ' · ' : '') + 'corrected by ' + (me.name || me.username) });
  return { ok: true, job: aiOut_(x) };
}
function aiScoreDraft_(me, d) {
  var x = aiJob_(d, me); if (!x || !x.draft) return { ok: false, error: 'No draft for that.' };
  var parts = Utilities.unzip(DriveApp.getFileById(x.draft).getBlob().setContentType('application/zip'));
  var m = parts.filter(function (q) { return /\.(musicxml|xml)$/i.test(q.getName()) && !/^META-INF\//i.test(q.getName()); })[0];
  return m ? { ok: true, xml: m.getDataAsString('UTF-8'), job: aiOut_(x) } : { ok: false, error: 'The draft has no music in it.' };
}
/** Approved: the draft score and MIDI join the others (replacing an earlier one of the same name). */
function aiScoreApprove_(me, d) {
  var x = aiJob_(d, me); if (!x || x.status !== 'ready') return { ok: false, error: 'Nothing to approve.' };
  try { aiReviewSync_(); x = aiJob_(d, me); } catch (e) {}
  if ((x.method === 'pdf' || x.method === 'picture') && !x.reviewed && !me.super) return { ok: false, error: 'This draft needs its review first (Hymnal Scores › _Drafts › Review queue.md). The Super Admin can approve it anyway.' };
  var to = aiSub_('Hymnal Scores', [x.book]), old = to.getFilesByName(x.title + '.mxl'); while (old.hasNext()) old.next().setTrashed(true);
  DriveApp.getFileById(x.draft).moveTo(to);
  if (x.midi) { var mt = aiSub_('Hymnal MIDI', [x.book]), mname = x.title + ' - All parts.mid', om = mt.getFilesByName(mname); while (om.hasNext()) om.next().setTrashed(true); DriveApp.getFileById(x.midi).moveTo(mt); }
  aiSet_(x, { status: 'approved' });
  if (x.method === 'pdf' || x.method === 'picture') aiReviewSet_(x.row, 'Approved' + (x.reviewed ? '' : ' (without review, by ' + (me.name || me.username) + ')'));
  try { aiCopyrightRow_(x, me); } catch (e) {}
  try { CacheService.getScriptCache().remove('scoresIndex'); } catch (e) {}
  return { ok: true, job: aiOut_(x) };
}
/** The copyright log (Hymnal Scores › _tools › copyright.csv) gets a row for an approved score: a private practice copy. */
function aiCopyrightRow_(x, me) {
  var tools = aiSub_('Hymnal Scores', ['_tools']), it = tools.getFilesByName('copyright.csv'); if (!it.hasNext()) return;
  var f = it.next(), text = f.getBlob().getDataAsString('UTF-8'), q = function (v) { v = String(v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
  var note = 'Score made by Claude from the SongSelect sheet music, approved by ' + (me.name || me.username) + ' (' + Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd') + ')';
  if (text.indexOf(q(x.book) + ',' + q(x.title) + ',') >= 0) return;
  f.setContent(text.replace(/\s*$/, '') + '\r\n' + [x.book, x.title, 'Yes (private practice copy)', note].map(q).join(',') + '\r\n');
}
function aiScoreDiscard_(me, d) {
  var x = aiJob_(d, me); if (!x) return { ok: false, error: 'No such score.' };
  [x.draft, x.midi].forEach(function (id) { if (id && x.status === 'ready') try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} });
  aiSet_(x, { status: 'discarded' });
  if (x.method === 'pdf' || x.method === 'picture') aiReviewSet_(x.row, 'Discarded');
  return { ok: true };
}
/** A MIDI file from MusicXML: one track a part (named as the part), notes as written (Claude writes the route out). */
function musicXmlMidi_(xml) {
  var root = XmlService.parse(xml).getRootElement(), ns = root.getNamespace(), PPQ = 480, names = {}, tempo = 0, tracks = [];
  var list = root.getChild('part-list', ns); if (list) list.getChildren('score-part', ns).forEach(function (sp) { names[sp.getAttribute('id').getValue()] = (sp.getChildText('part-name', ns) || '').trim(); });
  var STEP = { C: 0, D: 2, E: 4, F: 5, G: 7, A: 9, B: 11 };
  root.getChildren('part', ns).forEach(function (p, pi) {
    var div = 1, t = 0, last = 0, ev = [], held = {};
    p.getChildren('measure', ns).forEach(function (m) {
      m.getChildren().forEach(function (e) {
        var nm = e.getName();
        if (nm === 'attributes') { var dv = e.getChildText('divisions', ns); if (dv) div = Number(dv) || div; }
        else if (nm === 'direction' || nm === 'sound') { var s = nm === 'sound' ? e : e.getChild('sound', ns); if (s && s.getAttribute('tempo') && !tempo) tempo = Number(s.getAttribute('tempo').getValue()) || 0; }
        else if (nm === 'backup') t -= Math.round((Number(e.getChildText('duration', ns)) || 0) * PPQ / div);
        else if (nm === 'forward') t += Math.round((Number(e.getChildText('duration', ns)) || 0) * PPQ / div);
        else if (nm === 'note') {
          if (e.getChild('grace', ns)) return;
          var dur = Math.round((Number(e.getChildText('duration', ns)) || 0) * PPQ / div), chord = !!e.getChild('chord', ns), at = chord ? last : t;
          var pt = e.getChild('pitch', ns);
          if (pt) {
            var k = 12 * ((Number(pt.getChildText('octave', ns)) || 4) + 1) + (STEP[pt.getChildText('step', ns)] || 0) + Math.round(Number(pt.getChildText('alter', ns)) || 0);
            var ties = e.getChildren('tie', ns).map(function (x) { return x.getAttribute('type').getValue(); });
            if (ties.indexOf('stop') >= 0 && held[k]) { held[k].end = at + dur; if (ties.indexOf('start') < 0) delete held[k]; }
            else { var nt = { k: k, at: at, end: at + dur }; ev.push(nt); if (ties.indexOf('start') >= 0) held[k] = nt; }
          }
          if (!chord) { last = t; t += dur; }
        }
      });
    });
    tracks.push({ name: names[p.getAttribute('id').getValue()] || 'Part ' + (pi + 1), notes: ev, ch: pi % 16 === 9 ? 10 : pi % 16 });
  });
  var vlq = function (n) { var b = [n & 0x7f]; while ((n >>= 7)) b.unshift((n & 0x7f) | 0x80); return b; };
  var str = function (s) { return Utilities.newBlob(s).getBytes().map(function (x) { return x & 0xff; }); };
  var chunk = function (events) { var data = []; events.forEach(function (e) { data = data.concat(e); }); data = data.concat([0, 0xff, 0x2f, 0]); var n = data.length; return str('MTrk').concat([(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255]).concat(data); };
  var us = Math.round(60000000 / (tempo || 80)), head = str('MThd').concat([0, 0, 0, 6, 0, 1, 0, tracks.length + 1, (PPQ >> 8) & 255, PPQ & 255]);
  var out = head.concat(chunk([[0, 0xff, 0x51, 3, (us >> 16) & 255, (us >> 8) & 255, us & 255]]));
  tracks.forEach(function (tr) {
    var list = []; tr.notes.forEach(function (nt) { if (nt.end > nt.at) { list.push({ t: nt.at, on: 1, k: nt.k }); list.push({ t: nt.end, on: 0, k: nt.k }); } });
    list.sort(function (a, b) { return a.t - b.t || a.on - b.on; });
    var nameB = str(tr.name), evs = [[0, 0xff, 0x03].concat(vlq(nameB.length)).concat(nameB), [0, 0xc0 | tr.ch, 0]], prev = 0;
    list.forEach(function (e) { evs.push(vlq(Math.max(0, e.t - prev)).concat([(e.on ? 0x90 : 0x80) | tr.ch, e.k & 127, e.on ? 80 : 0])); prev = e.t; });
    out = out.concat(chunk(evs));
  });
  return out.map(function (x) { return x > 127 ? x - 256 : x; });
}

// ------------------------------------------------------------------ SongSelect import
// Files downloaded from SongSelect (the ChordPro chord sheet, the vocal sheet PDF, the lyrics .txt) become a song in the
// library: the chord sheet goes to Chord Pro › <book>, the PDF to the sheet music folder, and slides are made from the
// words (one part per slide group, the CCLI song number, copyright and license number on the first and last slide) and
// saved to Song Slides › <book>, then turned into slide pictures. New slides start unapproved, so an admin checks them
// before they go on the wall. Files come from the app (ssImport) or are dropped in SongPoint › SongSelect Inbox (a
// subfolder named after a book files them there), which is checked every 10 minutes. Each import is listed in the
// "SongSelect Imports" tab.
var SHEETS_FOLDER = '1l_7KwdxcOQdNoQGOBykE-FU1yvYZjhRe', SS_INBOX = 'SongSelect Inbox', SS_DEFAULT_BOOK = 'Worship Team';
var SSLOG = 'SongSelect Imports', SSLHEAD = ['When', 'By', 'Title', 'Book', 'CCLI #', 'Key', 'Chord sheet', 'Sheet music', 'Slides', 'Known', 'Problems', 'Slides file ID'];
var SS_SEC = /^(verse|chorus|pre-?chorus|post-?chorus|bridge|tag|ending|intro|outro|interlude|refrain|vamp|instrumental|turnaround|misc(?:ellaneous)?|coda|channel|breakdown|spontaneous)(\s*\d+[a-z]?)?\s*:?$/i;
var SS_NOWORDS = /^(intro|outro|interlude|instrumental|turnaround)/i;
var SS_FOOT = /^(ccli song|ccli licen[cs]e|©|\(c\)|copyright|for use solely|all rights reserved|www\.ccli|words and music|words & music|music by|words by)/i;

function ssFold_(s) { return String(s || '').normalize('NFKD').replace(/[̀-ͯ]/g, '').replace(/['’]/g, '').toLowerCase(); }
function ssNorm_(s) { return ssFold_(s).replace(/[^\p{L}\p{N}\s]/gu, ' ').replace(/\s+/g, ' ').trim(); }
function ssSafe_(s) { return String(s || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 100); }
// the app's song key for a title in a book (the same rules as the app: a leading number is a hymn number)
function ssSongKey_(book, title) { var m = String(title).match(/^#?(\d{1,5})([a-z]?)(?:\s*[-.):]\s*|\s+)(?=\S)/i); return book + '|' + (m ? '#' + parseInt(m[1], 10) + m[2].toLowerCase() : ssNorm_(title)); }
// one line of words: chords, "(1.)" markers and "(To Chorus)" notes out; "ar - rived" (split by a chord) joined again
function ssLine_(t) {
  t = String(t || '').replace(/\[[^\]]*\]/g, '').replace(/\|/g, ' ')
    .replace(/^\s*\(\d+\.?\)\s*/, '')
    .replace(/\(\s*(?:to|repeat|go to|back to|optional|x\s*\d|\d+\s*x)\b[^)]*\)/gi, '')
    .replace(/(\S)\s+-\s+(?=\S)/g, '$1').replace(/\s+-\s*$/, '')
    .replace(/\s+/g, ' ').trim();
  return /[\p{L}]/u.test(t) ? t : '';
}
function ssAddSection_(out, name) { out.sections.push({ name: name.replace(/\s*:$/, '').replace(/\s+/g, ' ').trim(), lines: [] }); }
function ssAddLine_(out, line) {
  var t = ssLine_(line); if (!t) return;
  if (!out.sections.length) ssAddSection_(out, 'Verse 1');
  var sec = out.sections[out.sections.length - 1];
  if (sec.lines[sec.lines.length - 1] !== t) sec.lines.push(t);   // "(1.) … (2.) …" alternatives that read the same: once
}
function ssTidy_(out) {
  out.sections = out.sections.filter(function (s) { return s.lines.length && !(SS_NOWORDS.test(s.name) && !s.lines.length); });
  return out;
}
/** A ChordPro chord sheet (SongSelect's "ChordPro" download). */
function ssParseCho_(text) {
  var out = { kind: 'cho', title: '', artist: '', key: '', ccli: '', copyright: '', license: '', sections: [] };
  String(text).replace(/\r/g, '').split('\n').forEach(function (line) {
    var s = line.trim(), m = s.match(/^\{\s*([a-z_]+)\s*(?::\s*(.*?))?\s*\}$/i);
    if (m) {
      var k = m[1].toLowerCase(), v = (m[2] || '').trim();
      if (k === 'title' || k === 't') out.title = out.title || v;
      else if (k === 'artist') out.artist = out.artist || v;
      else if (k === 'key') out.key = out.key || v;
      else if (k === 'ccli') out.ccli = out.ccli || v.replace(/\D/g, '');
      else if (k === 'ccli_license') out.license = out.license || v.replace(/\D/g, '');
      else if (k === 'copyright') out.copyright = out.copyright || v;
      else if (/^(c|comment|ci|comment_italic|cb|comment_box)$/.test(k) && v) ssAddSection_(out, v);
      else if (/^(soc|start_of_chorus)$/.test(k)) ssAddSection_(out, v || 'Chorus');
      else if (/^(sov|start_of_verse)$/.test(k)) ssAddSection_(out, v || 'Verse');
      else if (/^(sob|start_of_bridge)$/.test(k)) ssAddSection_(out, v || 'Bridge');
      return;
    }
    if (!s || s.charAt(0) === '#') return;
    if (SS_SEC.test(s)) return ssAddSection_(out, s);
    if (SS_FOOT.test(s)) return;
    ssAddLine_(out, s);
  });
  return ssTidy_(out);
}
/** SongSelect's lyrics download (.txt): title, then parts ("Verse 1", "Chorus"…), then the CCLI lines. */
function ssParseLyrics_(text) {
  var out = { kind: 'lyrics', title: '', artist: '', key: '', ccli: '', copyright: '', license: '', sections: [] }, started = false;
  String(text).replace(/\r/g, '').split('\n').forEach(function (line) {
    var s = line.trim(), m;
    if (!s) return;
    if ((m = s.match(/CCLI\s+Song\s*(?:#|No\.?|Number)?\s*:?\s*(\d+)/i))) { out.ccli = out.ccli || m[1]; return; }
    if ((m = s.match(/CCLI\s+Licen[cs]e\s*(?:#|No\.?|Number)?\s*:?\s*(\d+)/i))) { out.license = out.license || m[1]; return; }
    if (/^(©|\(c\)|copyright)/i.test(s)) { out.copyright = out.copyright || s.replace(/^(©|\(c\)|copyright)\s*/i, ''); return; }
    if (SS_FOOT.test(s)) return;
    if (!out.title) { out.title = s; return; }
    if (SS_SEC.test(s)) { started = true; return ssAddSection_(out, s); }
    if (!started && !out.artist && (/[|,]/.test(s) || out.sections.length === 0)) { out.artist = s.replace(/\s*\|\s*/g, ', '); return; }
    ssAddLine_(out, s);
  });
  return ssTidy_(out);
}
// a PDF's kind and key from its file name: "Goodness-Of-God-Vocal-Sheet-G.pdf"
function ssPdfInfo_(name) {
  var stem = name.replace(/\.(pdf|png|jpe?g)$/i, '').replace(/(?:[\s_]*\(\d{1,2}\)|_\d{1,2})$/, ''), low = stem.toLowerCase(), m = stem.match(/(?:^|[-_\s(])([A-G](?:b|#)?m?)\)?$/);
  var kind = /lead/.test(low) ? 'lead' : /choral|satb|choir/.test(low) ? 'choral' : /piano/.test(low) ? 'piano' : /chord/.test(low) ? 'chords' : 'vocal';
  return { kind: kind, key: m ? m[1] : '', stem: stem };
}
// lines of one part shared out over slides (at most 4 lines a slide, fewer when the lines are long)
function ssChunks_(lines) {
  var n = lines.length; if (!n) return [];
  var weight = lines.reduce(function (a, l) { return a + Math.max(1, Math.ceil(l.length / 34)); }, 0);
  var k = Math.max(Math.ceil(n / 4), Math.ceil(weight / 5)), per = Math.ceil(n / k), out = [];
  for (var i = 0; i < n; i += per) out.push(lines.slice(i, i + per));
  return out;
}
/** Slides in the library's lyric style (white, the title top left, the words big and centred, the part in the speaker
 *  notes), as a PowerPoint blob. The page size and theme come from one of the book's own PowerPoints (so an import looks
 *  like the rest: 4:3), or a plain new presentation if the book has none. */
function ssTemplate_(book) {
  var root = DriveApp.getFolderById(SLIDES_SRC), names = [book, SS_DEFAULT_BOOK];
  for (var i = 0; i < names.length; i++) {
    var it = root.getFoldersByName(names[i]); if (!it.hasNext()) continue;
    var files = it.next().getFiles();
    while (files.hasNext()) { var f = files.next(); if (/\.pptx$/i.test(f.getName())) { try { return converted_(f.getId()); } catch (e) {} } }
  }
  return null;
}
function ssBuildDeck_(title, sections, foot, book, music) {
  var slides = [];
  if (music && music.length) {
    // the vocal sheet's systems, in order: two on a slide when they fit at full width, otherwise one
    // (up to three short ones, as in a lead sheet)
    var r = 9144000 * 0.94, room = 6858000 * (5.35 / 7.5), gap = 6858000 * (0.12 / 7.5);
    for (var i = 0; i < music.length; ) {
      var take = [music[i]], used = r * music[i].h / music[i].w;
      while (take.length < 3 && i + take.length < music.length) {
        var m = music[i + take.length], h = r * m.h / m.w;
        if (used + gap + h > room / 0.85) break;   // (shrunk a little if need be: never below 85%)
        take.push(m); used += gap + h;
      }
      slides.push({ name: '', imgs: take }); i += take.length;
    }
  } else sections.forEach(function (sec) { ssChunks_(sec.lines).forEach(function (ch) { slides.push({ name: sec.name, lines: ch }); }); });
  if (!slides.length) throw new Error('No words found for the slides.');
  var tpl = null; try { tpl = ssTemplate_(book); } catch (e) {}
  var work = folder_('SongPoint slide cache'), id;
  if (tpl) id = DriveApp.getFileById(tpl).makeCopy(title + ' (SongPoint import)', work).getId();
  else id = Slides.Presentations.create({ title: title + ' (SongPoint import)' }).presentationId;
  try {
    var pres = Slides.Presentations.get(id), W = pres.pageSize.width.magnitude, H = pres.pageSize.height.magnitude;
    var sx = W / 9144000, sy = H / 6858000, old = (pres.slides || []).map(function (x) { return x.objectId; });
    var layouts = pres.layouts || [], blank = null;
    layouts.forEach(function (l) { var p = l.layoutProperties || {}; if (!blank && (/blank/i.test(p.name || '') || /blank/i.test(p.displayName || ''))) blank = l.objectId; });
    if (!blank && pres.slides && pres.slides[0] && pres.slides[0].slideProperties) blank = pres.slides[0].slideProperties.layoutObjectId;
    var reqs = [];
    slides.forEach(function (s, i) {
      var c = { objectId: 'sspage_' + i, insertionIndex: i };
      if (blank) c.slideLayoutReference = { layoutId: blank }; else c.slideLayoutReference = { predefinedLayout: 'BLANK' };
      reqs.push({ createSlide: c });
    });
    old.forEach(function (o) { reqs.push({ deleteObject: { objectId: o } }); });
    Slides.Presentations.batchUpdate({ requests: reqs }, id);
    // empty placeholders the layout brought along: out
    reqs = [];
    (Slides.Presentations.get(id).slides || []).forEach(function (sl) { (sl.pageElements || []).forEach(function (el) { reqs.push({ deleteObject: { objectId: el.objectId } }); }); });
    var black = { opaqueColor: { rgbColor: { red: 0, green: 0, blue: 0 } } };
    var box = function (oid, page, x, y, w, h, text, font, size, bold, align, middle) {
      reqs.push({ createShape: { objectId: oid, shapeType: 'TEXT_BOX', elementProperties: { pageObjectId: page,
        size: { width: { magnitude: Math.round(w * sx), unit: 'EMU' }, height: { magnitude: Math.round(h * sy), unit: 'EMU' } },
        transform: { scaleX: 1, scaleY: 1, translateX: Math.round(x * sx), translateY: Math.round(y * sy), unit: 'EMU' } } } });
      reqs.push({ insertText: { objectId: oid, text: text } });
      reqs.push({ updateTextStyle: { objectId: oid, textRange: { type: 'ALL' }, fields: 'fontFamily,fontSize,bold,foregroundColor',
        style: { fontFamily: font, fontSize: { magnitude: size, unit: 'PT' }, bold: bold, foregroundColor: black } } });
      reqs.push({ updateParagraphStyle: { objectId: oid, textRange: { type: 'ALL' }, fields: 'alignment', style: { alignment: align } } });
      if (middle) reqs.push({ updateShapeProperties: { objectId: oid, fields: 'contentAlignment', shapeProperties: { contentAlignment: 'MIDDLE' } } });
    };
    slides.forEach(function (s, i) {
      var sid = 'sspage_' + i, longest = s.lines ? Math.max.apply(null, s.lines.map(function (l) { return l.length; })) : 0;
      var size = longest > 38 || (s.lines && s.lines.length > 4) ? 28 : longest > 30 ? 32 : 36;
      reqs.push({ updatePageProperties: { objectId: sid, fields: 'pageBackgroundFill', pageProperties: { pageBackgroundFill: { solidFill: { color: { rgbColor: { red: 1, green: 1, blue: 1 } } } } } } });
      box('sstitle_' + i, sid, 76320, 76320, 6000000, 459720, title, 'Times New Roman', 24, true, 'START', false);
      if (s.lines) box('sslines_' + i, sid, 457200, 1100000, 8229600, 4658000, s.lines.join('\n'), 'Arial', size, true, 'CENTER', true);
      if (foot && (i === 0 || i === slides.length - 1)) box('ssfoot_' + i, sid, 457200, 6000000, 8229600, 760000, foot, 'Times New Roman', 12, false, 'CENTER', false);
    });
    Slides.Presentations.batchUpdate({ requests: reqs }, id);
    var p = SlidesApp.openById(id);
    var pts = function (emu) { return emu / 12700; };
    p.getSlides().forEach(function (sl, i) {
      try { if (slides[i].name) sl.getNotesPage().getSpeakerNotesShape().getText().setText(slides[i].name); } catch (e) {}
      var im = slides[i].imgs; if (!im) return;
      // centred in the space under the title (and above the footer)
      var full = W * 0.94, top = H * (0.62 / 7.5), room = H * (5.35 / 7.5), gp = H * (0.12 / 7.5);
      var hs = im.map(function (m) { return full * m.h / m.w; }), tot = hs.reduce(function (a, b) { return a + b; }, 0) + gp * (im.length - 1);
      var k = Math.min(1, room / tot), y = top + (room - tot * k) / 2;
      im.forEach(function (m, j) {
        var w = full * k, h = hs[j] * k;
        sl.insertImage(m.blob, pts((W - w) / 2), pts(y), pts(w), pts(h));
        y += h + gp * k;
      });
    });
    p.saveAndClose();
    var r = UrlFetchApp.fetch('https://docs.google.com/presentation/d/' + id + '/export/pptx', { headers: auth_(), muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('Making the PowerPoint failed (' + r.getResponseCode() + ').');
    return { blob: r.getBlob(), count: slides.length };
  } finally { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
}
function ssSubfolder_(rootId, name) {
  var root = DriveApp.getFolderById(rootId), it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}
// a file in the folder whose name (without the key and extension) is this title
function ssExisting_(folder, title, re) {
  var want = ssNorm_(title), it = folder.getFiles();
  while (it.hasNext()) {
    var f = it.next(), n = f.getName();
    if (!re.test(n)) continue;
    var stem = n.replace(/\.[^.]+$/, '').replace(/\s+-\s*[A-G][#b]?m?$/, '').replace(/-(vocal|lead|piano|choral|satb|chords?)-[A-G][#b]?m?$/i, '');
    if (ssNorm_(stem) === want) return f;
  }
  return null;
}
function ssSave_(folder, name, blob, replace, existing) {
  if (existing) { if (!replace) return null; existing.setTrashed(true); }
  var same = folder.getFilesByName(name); while (same.hasNext()) { var g = same.next(); if (!replace) return null; g.setTrashed(true); }
  return folder.createFile(blob.setName(name));
}
/** The import itself. items: [{ name, blob }]; opts: { book, known, replace }. */
function ssProcess_(me, items, opts) {
  var book = ssSafe_(opts.book || SS_DEFAULT_BOOK) || SS_DEFAULT_BOOK, songs = [], problems = [];
  var find = function (ccli, title) {
    for (var i = 0; i < songs.length; i++) {
      if (ccli && songs[i].ccli && songs[i].ccli === ccli) return songs[i];
      if (title && ssNorm_(songs[i].title) === ssNorm_(title) && (!ccli || !songs[i].ccli)) return songs[i];
    }
    var s = { ccli: ccli || '', title: title || '', cho: null, choText: '', lyr: null, pdfs: [], items: [] }; songs.push(s); return s;
  };
  var pdfs = [];
  items.forEach(function (it) {
    var name = String(it.name || ''), ext = (name.match(/\.([a-z0-9]+)$/i) || [, ''])[1].toLowerCase();
    if (ext === 'pdf' || /^(png|jpe?g)$/.test(ext)) { it.ext = ext === 'jpeg' ? 'jpg' : ext; return pdfs.push(it); }   // sheet music: a PDF or a picture of it
    if (!/^(txt|cho|chordpro|chopro|pro|crd|onsong)$/.test(ext)) { problems.push(name + ': not a SongSelect file (use the ChordPro, PDF or lyrics downloads, or a PNG/JPG picture of the sheet music).'); it.bad = true; return; }
    var text = it.blob.getDataAsString('UTF-8').replace(/^﻿/, '');
    if (!text.trim()) { problems.push(name + ': the file is empty.'); it.bad = true; return; }
    var isCho = /\{\s*(title|t)\s*:/i.test(text) || /\[[A-G][^\]\n]{0,10}\]/.test(text);
    var p = isCho ? ssParseCho_(text) : ssParseLyrics_(text);
    if (!p.title) p.title = name.replace(/\.[^.]+$/, '').replace(/[-_]+(chord-?pro|lyrics)([-_]+[A-G][#b]?m?)?$/i, '').replace(/[-_]+/g, ' ');
    var s = find(p.ccli, p.title);
    if (!s.title || (isCho && s.title !== p.title)) s.title = p.title;
    if (isCho) { s.cho = p; s.choText = text; } else s.lyr = p;
    if (!s.ccli) s.ccli = p.ccli;
    s.items.push(it);
  });
  pdfs.forEach(function (it) {
    var info = ssPdfInfo_(it.name), low = ssNorm_(info.stem.replace(/[-_]+/g, ' ')), hit = null;
    songs.forEach(function (s) { if (s.ccli && it.name.indexOf(s.ccli) >= 0) hit = s; });
    if (!hit) {
      var best = 0;
      songs.forEach(function (s) { var t = ssNorm_(s.title); if (t && (' ' + low + ' ').indexOf(' ' + t + ' ') >= 0 && t.length > best) { best = t.length; hit = s; } });
    }
    if (!hit && songs.length === 1) hit = songs[0];
    if (!hit && !songs.length) {   // a PDF on its own: its name is the title
      var title = info.stem.replace(/[-_]+(vocal|lead|piano|choral|satb|chords?|chord-chart|sheet|music)\b.*$/i, '').replace(/[-_]+/g, ' ').trim();
      hit = find('', title.replace(/\b\w/g, function (c) { return c.toUpperCase(); }));
    }
    if (!hit) { problems.push(it.name + ': couldn\'t tell which song this PDF is for. Import it with that song\'s other files.'); it.bad = true; return; }
    hit.pdfs.push({ it: it, info: info }); hit.items.push(it);
  });
  var license = '', results = [], decks = [];
  try { license = settings_(me).ccli || ''; } catch (e) {}
  songs.forEach(function (s) {
    var title = ssSafe_(s.title), key = (s.cho && s.cho.key) || '', r = { title: title, book: book, ccli: s.ccli, key: key, saved: [], problems: [], known: false };
    try {
      if (!title) throw new Error('No song title found.');
      // chord sheet: Chord Pro › <book> › "Title - Key.chordpro"
      if (s.cho) {
        var cf = ssSubfolder_(CHORDS_FOLDER, book), name = title + (key ? ' - ' + key : '') + '.chordpro';
        var f = ssSave_(cf, name, Utilities.newBlob(s.choText, 'text/plain'), opts.replace, ssExisting_(cf, title, /\.(cho|chordpro|chopro|pro|txt|crd|onsong)$/i));
        if (f) { try { f.setDescription('Imported from SongSelect in SongPoint by ' + (me.name || me.username) + ' on ' + new Date().toDateString()); } catch (e) {} r.chords = name; r.chordId = f.getId(); r.saved.push('chord sheet'); }
        else r.problems.push('It already has a chord sheet (kept it; choose Replace to use the new one).');
      }
      // sheet music: <sheets> › <book> › "Title-vocal-Key.pdf"
      var sf = s.pdfs.length ? ssSubfolder_(SHEETS_FOLDER, book) : null, used = {};
      s.pdfs.forEach(function (p) {
        var k = p.info.key || key, base = title + (k ? '-' + p.info.kind + '-' + k : ''), ext = p.it.ext || 'pdf', name = base + '.' + ext;
        for (var n = 2; used[name]; n++) name = base + ' ' + n + '.' + ext;   // two of the same kind and key
        used[name] = 1;
        var f = ssSave_(sf, name, p.it.blob.setContentType(ext === 'pdf' ? 'application/pdf' : ext === 'png' ? 'image/png' : 'image/jpeg'), opts.replace, null);
        if (f) { r.sheets = (r.sheets ? r.sheets + ', ' : '') + name; (r.sheetIds = r.sheetIds || []).push(f.getId()); if (r.saved.indexOf('sheet music') < 0) r.saved.push('sheet music'); }
        else r.problems.push(name + ' is already there (kept it; choose Replace to use the new one).');
      });
      // slides: the music from the vocal sheet if the app cut it into systems; otherwise words from the lyrics download
      // (cleaner lines) or the chord sheet
      var words = s.lyr && s.lyr.sections.length ? s.lyr : s.cho, music = null;
      ['vocal', 'lead', 'choral', 'piano'].forEach(function (kind) {
        if (music) return;
        s.pdfs.forEach(function (p) { if (!music && p.info.kind === kind && p.it.music && p.it.music.length) music = p.it.music; });
      });
      if (SS_SLIDES === 'queue') {
        // slides are made by Claude (re-engraved, verse by verse, like the Worship Team decks): the song waits in the queue
        var have = ssExisting_(ssSubfolder_(SLIDES_SRC, book), title, /\.pptx?$/i);
        if (have && !opts.replace) r.problems.push('It already has slides (kept them).');
        else if (r.saved.length || s.pdfs.length) { slideQueueAdd_(me, { title: title, book: book, ccli: s.ccli, key: key, chords: r.chordId || '', sheets: r.sheetIds || [], replace: !!have }); r.queued = true; r.saved.push('slides requested'); }
      } else if (music || (words && words.sections.length)) {
        var lf = ssSubfolder_(SLIDES_SRC, book), old = ssExisting_(lf, title, /\.pptx?$/i);
        if (old && !opts.replace) r.problems.push('It already has slides (kept them; choose Replace to make new ones).');
        else {
          var c = (s.cho && s.cho.copyright) || (s.lyr && s.lyr.copyright) || '', authors = (s.cho && s.cho.artist) || (s.lyr && s.lyr.artist) || '';
          var lic = license || (s.cho && s.cho.license) || (s.lyr && s.lyr.license) || '';
          var foot = [authors ? 'Words & Music: ' + authors : '', c ? '© ' + c.replace(/^©\s*/, '') : '',
            [s.ccli ? 'CCLI Song # ' + s.ccli : '', lic ? 'CCLI License # ' + lic : ''].filter(String).join('   ')].filter(String).join('\n');
          var deck = ssBuildDeck_(title, words ? words.sections : [], foot, book, music), pname = title + '.pptx';
          var pf = ssSave_(lf, pname, deck.blob.setContentType('application/vnd.openxmlformats-officedocument.presentationml.presentation'), true, old);
          try { pf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
          r.slides = deck.count; r.deckId = pf.getId(); r.saved.push(deck.count + (music ? ' slides with music' : ' slides'));
          decks.push({ id: pf.getId(), name: pname, book: book, updated: pf.getLastUpdated().getTime() });
        }
      } else if (!s.pdfs.length || s.cho || s.lyr) r.problems.push('No words found, so no slides were made.');
      // its score, from the sheet music, by Claude (a draft to check): the vocal sheet if there is one
      if (r.sheetIds && r.sheetIds.length && aiKey_(me.church)) try {
        var pick = 0; s.pdfs.forEach(function (p, i) { if (p.info.kind === 'vocal' && !pick) pick = i; });
        var pk = s.pdfs[Math.min(pick, s.pdfs.length - 1)], sj = aiScoreStart_(me, { fileId: r.sheetIds[Math.min(pick, r.sheetIds.length - 1)], title: title, book: book, omr: pk && pk.it && pk.it.omr });
        if (sj.ok) { r.score = true; r.saved.push('score being made by Claude'); } else r.problems.push('Score: ' + sj.error);
      } catch (e) { r.problems.push('Score: ' + String(e.message || e)); }
      if (opts.known && r.saved.length) { setKnown_(me, { key: ssSongKey_(book, title), known: true, title: title, book: book }); r.known = true; }
    } catch (e) { r.problems.push(String(e && e.message || e)); }
    if (!r.saved.length) s.items.forEach(function (it) { it.bad = true; });   // nothing came of these files
    results.push(r);
  });
  if (decks.length) { var it = folder_(SIMG).getFilesByName('_sources.json'); while (it.hasNext()) it.next().setTrashed(true); }   // the timer's list of PowerPoints: make it again
  try {
    var sh = tab_(SSLOG, SSLHEAD);
    results.forEach(function (r) { sh.appendRow([new Date(), me.name || me.username, r.title, r.book, r.ccli ? "'" + r.ccli : '', r.key, r.chords || '', r.sheets || '', r.slides || '', r.known ? 'Yes' : '', r.problems.join(' '), r.deckId || '']); });
    problems.forEach(function (p) { sh.appendRow([new Date(), me.name || me.username, '', book, '', '', '', '', '', '', p, '']); });
  } catch (e) {}
  return { ok: true, songs: results, problems: problems, decks: decks };
}
/** From the app: { files: [{ name, data (base64) }], book, known, replace }. Slide pictures are made by ssImages next. */
function ssImport_(me, d) {
  var files = (d.files || []).filter(function (f) { return f && f.name && f.data; });
  if (!files.length) return { ok: false, error: 'No files given.' };
  if (files.length > 40) return { ok: false, error: 'That\'s too many files at once (40 at most).' };
  var book = String(d.book || '');
  if (!canImportTo_(me, book)) return { ok: false, error: 'You can\'t import into “' + book + '”. Pick one of your church\'s lists or your private list.' };
  var items = files.map(function (f) {
    var it = { name: String(f.name).slice(0, 200), blob: Utilities.newBlob(Utilities.base64Decode(String(f.data)), 'application/octet-stream', String(f.name)) };
    // a sheet-music PDF the app cut into systems (PNG pictures of each line of music, in order)
    if (Array.isArray(f.music) && f.music.length) it.music = f.music.slice(0, 60).filter(function (m) { return m && m.data && m.w > 0 && m.h > 0; }).map(function (m, i) {
      return { w: Number(m.w), h: Number(m.h), blob: Utilities.newBlob(Utilities.base64Decode(String(m.data)), 'image/png', 'system' + (i + 1) + '.png') };
    });
    return it;
  });
  var r = ssProcess_(me, items, { book: book, known: !!d.known && book.indexOf(PRIVATE_PREFIX) !== 0, replace: !!d.replace });
  ssEnsureTimer_();
  return r;
}
/** The slide pictures for just-imported PowerPoints (decks: [{ id, name, book, updated }]). */
function ssImages_(d) {
  var decks = (d.decks || []).filter(function (x) { return x && x.id; }).slice(0, 20);
  if (!decks.length) return { ok: true, made: 0 };
  var r = slideImagesRun_(240, 0, 1, decks.map(function (x) { return { id: String(x.id), name: String(x.name), book: String(x.book || ''), updated: Number(x.updated) || 0 }; }));
  return r;
}
/** The Inbox folder: files settle for 3 minutes (Drive for desktop may still be uploading), then each book's files are
 *  imported together; done files move to Inbox › Done, files that couldn't be used to Inbox › Problems. */
function ssInboxRun_(force) {
  var inbox = folder_(SS_INBOX), groups = [], newest = 0, count = 0;
  var gather = function (folder, book) {
    var files = [], it = folder.getFiles();
    while (it.hasNext()) { var f = it.next(); if (f.getName() === 'desktop.ini' || /^\./.test(f.getName())) continue; files.push(f); newest = Math.max(newest, f.getLastUpdated().getTime(), f.getDateCreated().getTime()); }
    if (files.length) { groups.push({ book: book, files: files }); count += files.length; }
  };
  gather(inbox, SS_DEFAULT_BOOK);
  var subs = inbox.getFolders();
  while (subs.hasNext()) { var b = subs.next(); if (!/^(done|problems)$/i.test(b.getName())) gather(b, b.getName()); }
  if (!count) return { ok: true, waiting: 0, imported: [], url: inbox.getUrl() };
  if (!force && Date.now() - newest < 3 * 60000) return { ok: true, waiting: count, imported: [], url: inbox.getUrl() };
  var cache = CacheService.getScriptCache(); if (cache.get('ssInboxBusy')) return { ok: true, waiting: count, busy: true, imported: [], url: inbox.getUrl() };
  cache.put('ssInboxBusy', '1', 360);   // one Inbox run at a time (the timer and the app's "Import Now")
  var imported = [], problems = [], decks = [];
  try {
    var sub = function (name) { var it = inbox.getFoldersByName(name); return it.hasNext() ? it.next() : inbox.createFolder(name); };
    var me = { name: 'SongSelect Inbox', username: 'inbox', church: HOME_CHURCH };
    groups.forEach(function (g) {
      var items = g.files.map(function (f) { return { name: f.getName(), blob: f.getBlob(), file: f }; });
      var r = ssProcess_(me, items, { book: g.book });
      imported = imported.concat(r.songs); problems = problems.concat(r.problems); decks = decks.concat(r.decks);
      var day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), done = sub('Done'), dit = done.getFoldersByName(day);
      var doneDay = dit.hasNext() ? dit.next() : done.createFolder(day);
      items.forEach(function (it) { try { it.file.moveTo(it.bad ? sub('Problems') : doneDay); } catch (e) {} });
    });
  } finally { cache.remove('ssInboxBusy'); }
  if (decks.length) try { slideImagesRun_(200, 0, 1, decks); } catch (e) {}
  return { ok: true, waiting: 0, imported: imported, problems: problems, url: inbox.getUrl() };
}
function ssInboxTimer() { try { aiScoresPoll_(); aiReviewSync_(); } catch (e) {} return JSON.stringify(ssInboxRun_(false)); }   // (and scores from sheet music Claude has finished)
// the 10-minute Inbox check (made once, the first time someone imports or opens the Inbox in the app)
function ssEnsureTimer_() {
  try {
    if (ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'ssInboxTimer'; })) return true;
    ScriptApp.newTrigger('ssInboxTimer').timeBased().everyMinutes(10).create(); return true;
  } catch (e) { return false; }
}
/** The app's Inbox section: what's waiting, the folder link, and the latest imports. run: import what's there now. */
function ssInbox_(me, d) {
  var timer = ssEnsureTimer_(), r = d.run ? ssInboxRun_(true) : ssInboxRun_(false);
  if (!d.run && r.waiting) r.note = 'Files arrived in the last few minutes; they\'ll be imported shortly.';
  r.timer = timer;
  var sh = tab_(SSLOG, SSLHEAD), n = sh.getLastRow() - 1, recent = [];
  if (n > 0) sh.getRange(Math.max(2, n - 28), 1, Math.min(n, 30), SSLHEAD.length).getValues().reverse().forEach(function (x) {
    recent.push({ at: x[0] ? new Date(x[0]).toISOString() : '', by: String(x[1]), title: String(x[2]), book: String(x[3]), ccli: String(x[4]), chords: String(x[6]), sheets: String(x[7]), slides: String(x[8]), known: String(x[9]), problems: String(x[10]) });
  });
  r.recent = recent;
  return r;
}
/** Editor test: a deck from a sample SongSelect chord sheet, saved as "zz SongSelect test.pptx" in the slide cache folder
 *  (the last one is thrown away first). Nothing in the library changes. */
function testSsDeck() {
  var text = '{title: Test Song}\n{artist: A Writer, B Writer}\n{key: G}\n{ccli: 1234567}\n{copyright: 2020 Test Music}\n\n{comment: Verse 1}\nI love You [G]Lord oh Your [C]mercy never [G]fails me\nAll my [Em7]days I\'ve been [C]held in Your [D]hands\nFrom the moment that I [Em7]wake up until I lay my head\nI will [C]sing of the [D]goodness of [G]God\n\n{comment: Chorus}\nAll my life You have been [G]faithful\nAll my life You have been [G]so so [D]good\nWith every breath that I am [G]able\n(1.) I will [C2]sing of the goodness of [G]God\n(2.) I will [C2]sing of the goodness of [Em7]God  (To Tag)\n';
  var p = ssParseCho_(text), work = folder_('SongPoint slide cache'), old = work.getFilesByName('zz SongSelect test.pptx');
  while (old.hasNext()) old.next().setTrashed(true);
  var deck = ssBuildDeck_(p.title, p.sections, 'Words & Music: ' + p.artist + '\n© ' + p.copyright + '\nCCLI Song # ' + p.ccli + '   CCLI License # 665602', SS_DEFAULT_BOOK);
  var f = work.createFile(deck.blob.setName('zz SongSelect test.pptx'));
  Logger.log('%s slides, %s bytes, %s', deck.count, f.getSize(), f.getUrl());
  return f.getUrl();
}

// ------------------------------------------------------------------ import lists and shared songs
// An import list is a book the SongSelect import saves into. Each church has its own (Martindale starts with Worship Team
// and Misc), made by its admins, and each person can have a private one ("Private · username", shown only to them in the
// app; the files sit in the library folders like everything else). Each person can be linked to a list (Manage Users):
// it's picked first when they import, and it's where songs shared with them can go. Songs are shared person to person
// ("Shared Songs" tab): the other person sees the song and can copy it into their linked list or their private list.
var PRIVATE_PREFIX = 'Private · ', ILISTS = 'Import Lists', ILHEAD = ['List', 'Church', 'Made by', 'When'];
var SHARES = 'Shared Songs', SHHEAD = ['ID', 'From', 'From name', 'To', 'Song', 'Title', 'Book', 'Files', 'When', 'Status', 'Added to'];
var HOME_LISTS = ['Worship Team', 'Misc'];
function privateList_(u) { return PRIVATE_PREFIX + u.username; }
function importListRows_() {
  var sh = tab_(ILISTS, ILHEAD), n = sh.getLastRow() - 1, out = [];
  if (n > 0) sh.getRange(2, 1, n, 2).getValues().forEach(function (r) { if (r[0]) out.push({ name: String(r[0]), church: rowChurch_(r[1]) }); });
  HOME_LISTS.forEach(function (b) { if (!out.some(function (x) { return x.name === b; })) out.push({ name: b, church: HOME_CHURCH }); });
  return out;
}
function churchLists_(church) { return importListRows_().filter(function (x) { return x.church === church; }).map(function (x) { return x.name; }); }
function linkedList_(u) {
  if (u.list) return u.list;
  var l = churchLists_(u.church); return l[0] || privateList_(u);
}
function canImportTo_(me, name) {
  if (!name) return false;
  if (name === privateList_(me)) return true;
  if (name.indexOf(PRIVATE_PREFIX) === 0) return false;
  if (me.super) return importListRows_().some(function (x) { return x.name === name; });
  return !!me.admin && churchLists_(me.church).indexOf(name) >= 0;
}
function importLists_(me) {
  var rows = importListRows_(), names = {};
  churches_().forEach(function (c) { names[c.id] = c.name; });
  var lists = rows.filter(function (x) { return me.super || x.church === me.church; }).map(function (x) { return { name: x.name, church: x.church, churchName: names[x.church] || x.church }; });
  return { ok: true, lists: lists, private: privateList_(me), linked: linkedList_(me), canImport: !!(me.admin || me.super) };
}
function importListCreate_(me, d) {
  var name = ssSafe_(d.name).slice(0, 50), church = me.super && d.church ? String(d.church) : me.church;
  if (!name || name.length < 2) return { ok: false, error: 'Give the list a name.' };
  if (/^private\b/i.test(name)) return { ok: false, error: 'That name is kept for private lists.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (importListRows_().some(function (x) { return ssNorm_(x.name) === ssNorm_(name); })) return { ok: false, error: 'There\'s already a list called “' + name + '”.' };
    tab_(ILISTS, ILHEAD).appendRow([name, church, me.name || me.username, new Date()]);
    var list = churches_(), c = list.filter(function (x) { return x.id === church; })[0];
    if (c && Array.isArray(c.books) && c.books.indexOf(name) < 0) { c.books.push(name); saveChurches_(list); }   // the church sees its new list
  } finally { lock.releaseLock(); }
  var r = importLists_(me); r.created = name; return r;
}
function setUserList_(me, d) {
  var u = findUser_(d.username); if (!u || !sameChurch_(me, u)) return { ok: false, error: 'No such user.' };
  var name = String(d.list || '');
  if (name && name !== privateList_(u) && churchLists_(u.church).indexOf(name) < 0) return { ok: false, error: 'That list isn\'t one of ' + u.name + '\'s church\'s lists.' };
  u.list = name; saveUser_(u);
  return { ok: true, user: publicUser_(u), linked: linkedList_(u) };
}
// Super Admin: books someone sees besides their church's (another church's list, say)
// your own profile picture (the app sends it already cut to a small square JPEG); empty takes it away
function setPhoto_(me, d) {
  var p = String(d.photo || '');
  if (p && (!/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(p) || p.length > 45000)) return { ok: false, error: 'That picture couldn\'t be used.' };
  var u = findUser_(me.username); if (!u) return { ok: false, error: 'No such user.' };
  u.photo = p; saveUser_(u);
  return { ok: true, user: publicUser_(u) };
}
function setUserBooks_(me, d) {
  if (!me.super) return { ok: false, error: 'Only the Super Admin can do that.' };
  var u = findUser_(d.username); if (!u) return { ok: false, error: 'No such user.' };
  u.books = (d.books || []).map(function (b) { return String(b || '').replace(/\|/g, '').trim().slice(0, 60); }).filter(function (b, i, a) { return b && a.indexOf(b) === i; }).slice(0, 30);
  saveUser_(u);
  return { ok: true, user: publicUser_(u) };
}
// a library file the app named (chord sheet, sheet music, slide pictures): it must sit in a book folder of that part of the library
function libFile_(id, rootId) {
  try {
    var f = DriveApp.getFileById(String(id)), p = f.getParents(); if (!p.hasNext()) return null;
    var book = p.next(), q = book.getParents(); if (!q.hasNext()) return null;
    return q.next().getId() === rootId ? { file: f, book: book.getName() } : null;
  } catch (e) { return null; }
}
function libFolder_(id) {   // Slide Images › <book> › <song>
  try {
    var f = DriveApp.getFolderById(String(id)), p = f.getParents(); if (!p.hasNext()) return null;
    var book = p.next(), q = book.getParents(); if (!q.hasNext()) return null;
    return q.next().getId() === folder_(SIMG).getId() ? { folder: f, book: book.getName() } : null;
  } catch (e) { return null; }
}
function shareRows_() {
  var sh = tab_(SHARES, SHHEAD), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, SHHEAD.length).getValues().map(function (r, i) {
    var files = {}; try { files = JSON.parse(String(r[7] || '{}')); } catch (e) {}
    return { row: i + 2, id: String(r[0]), from: String(r[1]), fromName: String(r[2]), to: String(r[3]), song: String(r[4]), title: String(r[5]), book: String(r[6]),
      files: files, at: r[8] ? new Date(r[8]).toISOString() : '', status: String(r[9] || ''), added: String(r[10] || '') };
  }) : [];
}
function shareSong_(me, d) {
  var to = [].concat(d.to || []).map(function (x) { return String(x).toLowerCase(); }).slice(0, 30);
  var title = String(d.title || '').slice(0, 120), song = String(d.song || '').slice(0, 200), book = String(d.book || '').slice(0, 80);
  if (!to.length || !song || !title) return { ok: false, error: 'Nothing to share.' };
  var clean = function (a) { return [].concat(a || []).map(String).filter(function (x) { return /^[\w-]{10,}$/.test(x); }).slice(0, 20); };
  var files = { chords: clean(d.chords), sheets: clean(d.sheets), slides: clean(d.slides) };
  if (!files.chords.length && !files.sheets.length && !files.slides.length) return { ok: false, error: 'This song has no chord sheet, sheet music or slides to share.' };
  var people = users_(), sent = [];
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(SHARES, SHHEAD), have = shareRows_();
    to.forEach(function (un) {
      var u = people.filter(function (x) { return x.username === un; })[0];
      if (!u || u.disabled || u.guest || u.username === me.username || !(me.super || u.church === me.church)) return;
      if (have.some(function (x) { return x.to === un && x.song === song && x.from === me.username && !x.status; })) { sent.push(u.name); return; }
      sh.appendRow([Utilities.getUuid(), me.username, me.name || me.username, un, song, title, book, JSON.stringify(files), new Date(), '', '']);
      sent.push(u.name);
    });
  } finally { lock.releaseLock(); }
  return sent.length ? { ok: true, sent: sent } : { ok: false, error: 'Couldn\'t share it with them.' };
}
function sharedFor_(me) {
  return shareRows_().filter(function (x) { return x.to === me.username && x.status !== 'dismissed'; }).map(function (x) { delete x.row; return x; });
}
function sharedDismiss_(me, d) {
  var x = shareRows_().filter(function (r) { return r.id === String(d.id) && r.to === me.username; })[0];
  if (!x) return { ok: false, error: 'Not found.' };
  tab_(SHARES, SHHEAD).getRange(x.row, 10).setValue('dismissed');
  return { ok: true, shared: sharedFor_(me) };
}
/** Copies a shared song's chord sheet, sheet music and slides into the person's linked list or private list. */
function sharedAdd_(me, d) {
  var x = shareRows_().filter(function (r) { return r.id === String(d.id) && r.to === me.username; })[0];
  if (!x) return { ok: false, error: 'Not found.' };
  var list = String(d.list || ''); if (list !== linkedList_(me) && list !== privateList_(me)) return { ok: false, error: 'Pick your list or your private list.' };
  if (list === x.book) return { ok: false, error: 'It\'s already in ' + list + '.' };
  var copied = [], skipped = [], decks = [];
  var copyTo = function (f, root) {
    var dest = ssSubfolder_(root, list), name = f.getName();
    if (dest.getFilesByName(name).hasNext()) { skipped.push(name); return null; }
    var c = f.makeCopy(name, dest); copied.push(name); return c;
  };
  (x.files.chords || []).forEach(function (id) { var o = libFile_(id, CHORDS_FOLDER); if (o) copyTo(o.file, CHORDS_FOLDER); });
  (x.files.sheets || []).forEach(function (id) { var o = libFile_(id, SHEETS_FOLDER); if (o) copyTo(o.file, SHEETS_FOLDER); });
  (x.files.slides || []).forEach(function (id) {
    var o = libFolder_(id); if (!o) return;
    var j = o.folder.getFilesByName('slides.json'); if (!j.hasNext()) return;
    var info = {}; try { info = JSON.parse(j.next().getBlob().getDataAsString()); } catch (e) { return; }
    var src; try { src = DriveApp.getFileById(String(info.source)); } catch (e) { return; }
    var c = copyTo(src, SLIDES_SRC); if (!c) return;
    try { c.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    decks.push({ id: c.getId(), name: c.getName(), book: list, updated: c.getLastUpdated().getTime() });
  });
  if (decks.length) {
    var it = folder_(SIMG).getFilesByName('_sources.json'); while (it.hasNext()) it.next().setTrashed(true);
    try { slideImagesRun_(200, 0, 1, decks); } catch (e) {}
  }
  if (!copied.length && !skipped.length) return { ok: false, error: 'The song\'s files aren\'t in the library any more.' };
  var sh = tab_(SHARES, SHHEAD); sh.getRange(x.row, 10, 1, 2).setValues([['added', list]]);
  return { ok: true, list: list, copied: copied, skipped: skipped, shared: sharedFor_(me) };
}

/** Deletes a song from the person's own private list ("My Songs"): its chord sheet, sheet music, PowerPoint and slide
 *  pictures go to the Drive trash. Only files in that person's private book folders are touched. */
function mySongDelete_(me, d) {
  var book = privateList_(me), gone = 0;
  var clean = function (a) { return [].concat(a || []).map(String).filter(function (x) { return /^[\w-]{10,}$/.test(x); }).slice(0, 20); };
  clean(d.chords).forEach(function (id) { var o = libFile_(id, CHORDS_FOLDER); if (o && o.book === book) { o.file.setTrashed(true); gone++; } });
  clean(d.sheets).forEach(function (id) { var o = libFile_(id, SHEETS_FOLDER); if (o && o.book === book) { o.file.setTrashed(true); gone++; } });
  clean(d.slides).forEach(function (id) {
    var o = libFolder_(id); if (!o || o.book !== book) return;
    var j = o.folder.getFilesByName('slides.json');
    if (j.hasNext()) { try { var info = JSON.parse(j.next().getBlob().getDataAsString()), p = libFile_(info.source, SLIDES_SRC); if (p && p.book === book) { p.file.setTrashed(true); gone++; } } catch (e) {} }
    o.folder.setTrashed(true); gone++;
  });
  if (!gone) return { ok: false, error: 'Nothing to delete: only songs in your own private list can be deleted here.' };
  var it = folder_(SIMG).getFilesByName('_sources.json'); while (it.hasNext()) it.next().setTrashed(true);
  return { ok: true, deleted: gone };
}

// ------------------------------------------------------------------ slides queue
// SongSelect imports don't make slides themselves (SS_SLIDES = 'queue'): each song waits here until Claude makes its
// slides the way the Worship Team decks are made (the music re-engraved, one verse at a time). The Super Admin sees a
// badge in the app and, optionally, a push notification on their phone through ntfy (the topic is a secret name kept
// in the script's properties; anyone who knows it gets the notices, so it's never shown to anyone but the Super Admin).
var SS_SLIDES = 'queue', SQ = 'Slides Queue', SQHEAD = ['ID', 'When', 'By', 'Title', 'Book', 'CCLI #', 'Key', 'Chord sheet ID', 'Sheet music IDs', 'Status', 'Done', 'Note'];
function slideQueueRows_() {
  var sh = tab_(SQ, SQHEAD), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, SQHEAD.length).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]), at: r[1] ? new Date(r[1]).toISOString() : '', by: String(r[2]), title: String(r[3]), book: String(r[4]), ccli: String(r[5]),
      key: String(r[6]), chords: String(r[7]), sheets: String(r[8]).split(',').filter(String), status: String(r[9] || 'waiting'), done: r[10] ? new Date(r[10]).toISOString() : '', note: String(r[11] || '') };
  }) : [];
}
function slideQueueAdd_(me, x) {
  var rows = slideQueueRows_(), same = rows.filter(function (r) { return r.status === 'waiting' && r.book === x.book && ssNorm_(r.title) === ssNorm_(x.title); })[0], sh = tab_(SQ, SQHEAD);
  if (same) sh.getRange(same.row, 2, 1, 8).setValues([[new Date(), me.name || me.username, x.title, x.book, x.ccli ? "'" + x.ccli : '', x.key, x.chords, x.sheets.join(',')]]);
  else sh.appendRow([Utilities.getUuid(), new Date(), me.name || me.username, x.title, x.book, x.ccli ? "'" + x.ccli : '', x.key, x.chords, x.sheets.join(','), 'waiting', '', x.replace ? 'replaces the slides it had' : '']);
  if (!same) slidePush_('Slides needed: ' + x.title, x.title + (x.book ? ' (' + (x.book.indexOf(PRIVATE_PREFIX) === 0 ? 'My Songs of ' + x.book.slice(PRIVATE_PREFIX.length) : x.book) + ')' : '') + ' was imported by ' + (me.name || me.username) + ' and is waiting for its slides.');
}
var slidePushLast_ = '', slideNotify_ = [];
function slidePush_(title, text) {
  try { fcmSend_(title, text); } catch (e) {}   // the SongPoint Android app (Firebase), if set up
  var topic = PropertiesService.getScriptProperties().getProperty('NTFY_TOPIC'); if (!topic) return false;
  try {
    var r = UrlFetchApp.fetch('https://ntfy.sh/' + topic, { method: 'post', payload: text, muteHttpExceptions: true,
      headers: { Title: title.replace(/[^\x20-\x7e]/g, ''), Tags: 'musical_note', Click: 'https://mmcsongpoint.github.io/' } });   // ntfy's default priority (add Priority: 'high' to pop up)
    slidePushLast_ = r.getResponseCode() + ' ' + String(r.getContentText()).slice(0, 200);
    if (r.getResponseCode() >= 300) slideNotify_.push({ topic: topic, title: title, text: text });
    return r.getResponseCode() < 300;
  } catch (e) { slidePushLast_ = String(e && e.message || e).slice(0, 200); slideNotify_.push({ topic: topic, title: title, text: text }); return false; }
}
/** The queue, for the Super Admin. A waiting song whose slides now exist (its PowerPoint is in its book) is marked done. */
function slideQueue_() {
  var rows = slideQueueRows_(), sh = tab_(SQ, SQHEAD), folders = {};
  rows.forEach(function (r) {
    if (r.status !== 'waiting') return;
    try {
      var f = folders[r.book] || (folders[r.book] = ssSubfolder_(SLIDES_SRC, r.book)), have = ssExisting_(f, r.title, /\.pptx?$/i);
      if (have && have.getLastUpdated().getTime() > new Date(r.at).getTime()) { r.status = 'done'; r.done = new Date().toISOString(); sh.getRange(r.row, 10, 1, 2).setValues([['done', new Date()]]); }
    } catch (e) {}
  });
  var props = PropertiesService.getScriptProperties();
  // MIDI fixes waiting too: flags from MIDI Review with no fix notes yet
  var midi = mp3Issues_().filter(function (x) { return !x.fixNote; }).map(function (x) { return { id: x.id, song: x.song, book: x.book, part: x.part, time: x.time, note: x.note, by: x.by, when: x.when }; });
  return { ok: true, queue: rows.map(function (r) { delete r.row; return r; }).reverse().slice(0, 200), midi: midi, push: !!props.getProperty('NTFY_TOPIC'), topic: props.getProperty('NTFY_TOPIC') || '',
    fcm: !!(props.getProperty('FCM_PROJECT') || FCM_DEFAULT), devices: pushDevices_().map(function (x) { return { device: x.device, when: x.when }; }) };
}
function slideQueueSet_(d) {
  var x = slideQueueRows_().filter(function (r) { return r.id === String(d.id); })[0]; if (!x) return { ok: false, error: 'Not found.' };
  var st = { done: 'done', remove: 'removed', waiting: 'waiting' }[d.status]; if (!st) return { ok: false, error: 'Bad status.' };
  tab_(SQ, SQHEAD).getRange(x.row, 10, 1, 2).setValues([[st, st === 'waiting' ? '' : new Date()]]);
  return slideQueue_();
}
// Review Slides: the songs sent to be fixed, and whether each is fixed yet (a waiting one stays out of the review list;
// a done one comes back to be checked). Marked done in the Slides Queue, or when the song's PowerPoint is replaced.
function slideFixes_() {
  var rows = slideQueueRows_().filter(function (r) { return /^Fix the slides/.test(r.note) && r.status !== 'removed'; }), sh = tab_(SQ, SQHEAD), folders = {};
  rows.forEach(function (r) {
    if (r.status !== 'waiting') return;
    try {
      var f = folders[r.book] || (folders[r.book] = ssSubfolder_(SLIDES_SRC, r.book)), have = ssExisting_(f, r.title, /\.pptx?$/i);
      if (have && have.getLastUpdated().getTime() > new Date(r.at).getTime()) { r.status = 'done'; r.done = new Date().toISOString(); sh.getRange(r.row, 10, 1, 2).setValues([['done', new Date()]]); }
    } catch (e) {}
  });
  return { ok: true, fixes: rows.map(function (r) { return { title: r.title, book: r.book, status: r.status, at: r.at, done: r.done }; }) };
}
// Review Slides: a song whose slides need fixing goes into the Slides Queue with what's wrong (done when its PowerPoint changes)
function slideFix_(me, d) {
  var title = String(d.title || '').slice(0, 120), book = String(d.book || '').slice(0, 60), note = String(d.note || '').slice(0, 1000);
  if (!title) return { ok: false, error: 'No song given.' };
  var open = slideQueueRows_().filter(function (r) { return r.status === 'waiting' && r.title === title && r.book === book; })[0];
  if (open) { tab_(SQ, SQHEAD).getRange(open.row, 12).setValue((open.note ? open.note + ' · ' : '') + note); return { ok: true }; }
  tab_(SQ, SQHEAD).appendRow([Utilities.getUuid().slice(0, 8), new Date(), me.name || me.username, title, book, '', '', '', '', 'waiting', '', 'Fix the slides: ' + note]);
  return { ok: true };
}
/** Push notifications: { on: true } makes a secret ntfy topic (or keeps it), { on: false } stops them, { test: true } sends one. */
function slideQueueNotify_(d) {
  var p = PropertiesService.getScriptProperties();
  if (d.on === true && !p.getProperty('NTFY_TOPIC')) p.setProperty('NTFY_TOPIC', 'songpoint-' + Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  if (d.on === false) p.deleteProperty('NTFY_TOPIC');
  var sent = d.test ? slidePush_('SongPoint test', 'Notifications for songs waiting for slides and MIDI fixes are working.') : null;
  var r = slideQueue_(); r.sent = sent; if (d.test) { r.sendInfo = slidePushLast_; r.fcm = fcmLast_; } return r;
}

// ------------------------------------------------------------------ Firebase pushes to the SongPoint Android app
// The Super Admin's phones register their Firebase token ("Push Devices" tab). Notices are sent through Firebase Cloud
// Messaging as the worship team account (its own sign-in, with the firebase.messaging permission in appsscript.json):
// no key is stored here. FCM_PROJECT (script property) is the Firebase project's ID; without it nothing is sent.
var FCM_DEFAULT = 'songpoint';   // the Firebase project (Jadon's; the worship team account is an owner of it)
var PUSHDEV = 'Push Devices', PDHEAD = ['Username', 'Token', 'Device', 'When'], fcmLast_ = '';
function pushDevices_() {
  var sh = tab_(PUSHDEV, PDHEAD), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, 4).getValues().map(function (r, i) { return { row: i + 2, username: String(r[0]), token: String(r[1]), device: String(r[2]), when: r[3] ? new Date(r[3]).toISOString() : '' }; }).filter(function (x) { return x.token; }) : [];
}
function pushRegister_(me, d) {
  if (!me.super) return { ok: true, skipped: true };   // only the Super Admin gets these notices for now
  var token = String(d.pushToken || '').slice(0, 400);   // (d.token is the sign-in) if (!/^[\w:\-.]{40,}$/.test(token)) return { ok: false, error: 'Bad token.' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tab_(PUSHDEV, PDHEAD), have = pushDevices_().filter(function (x) { return x.token === token; })[0];
    if (have) sh.getRange(have.row, 1, 1, 4).setValues([[me.username, token, String(d.device || '').slice(0, 80), new Date()]]);
    else sh.appendRow([me.username, token, String(d.device || '').slice(0, 80), new Date()]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function fcmSend_(title, body) {
  var project = PropertiesService.getScriptProperties().getProperty('FCM_PROJECT') || FCM_DEFAULT; if (!project) { fcmLast_ = 'not set up'; return 0; }
  var supers = users_().filter(function (u) { return u.super; }).map(function (u) { return u.username; });
  var devs = pushDevices_().filter(function (x) { return supers.indexOf(x.username) >= 0; }); if (!devs.length) { fcmLast_ = 'no phones registered'; return 0; }
  var token = ScriptApp.getOAuthToken(), sent = 0, gone = [];
  devs.forEach(function (x) {
    var r = UrlFetchApp.fetch('https://fcm.googleapis.com/v1/projects/' + project + '/messages:send', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + token, 'x-goog-user-project': project },
      payload: JSON.stringify({ message: { token: x.token, data: { title: String(title), body: String(body), open: 'claude' }, android: { priority: 'HIGH' } } }) });
    var c = r.getResponseCode(); fcmLast_ = c + ' ' + String(r.getContentText()).slice(0, 200);
    if (c < 300) sent++; else if (c === 404 || /UNREGISTERED|INVALID_ARGUMENT/.test(r.getContentText())) gone.push(x.row);
  });
  if (gone.length) { var sh = tab_(PUSHDEV, PDHEAD); gone.sort(function (a, b) { return b - a; }).forEach(function (row) { sh.deleteRow(row); }); }
  return sent;
}
