/* =====================================================================
   ORBIT — Google Apps Script backend
   1. Open the "Orbit Data" sheet (Drive › Orbit) → Extensions → Apps Script.
   2. Paste this whole file into Code.gs and save.
   3. Edit ADMIN below (your login), then Run ▸ setup  (approve permissions once).
   4. Deploy ▸ New deployment ▸ Web app — Execute as: Me, Who has access: Anyone.
   5. Copy the web app URL into CONFIG.API_URL at the top of index.html.
   ===================================================================== */

var ADMIN = {
  propertyCode: 'DXBAI',
  propertyName: 'Embassy Suites by Hilton Dubai Business Bay',
  teamName: 'Marketing',
  username: 'strivedi6',
  name: 'Shrikant Trivedi',
  jobTitle: 'Cluster Marketing Manager',
  pin: '0000'            // put your own PIN here before running setup(); never commit the real one
};
// Extra properties and teams created by setup(). Add or remove freely; you can also add them later in the app.
var SEED = {
  DXBAI: { name: 'Embassy Suites by Hilton Dubai Business Bay', teams: ['Marketing', 'Sales', 'Food & Beverage', 'Front Office', 'Human Resources', 'Finance', 'Engineering', 'Housekeeping'] },
  DXBPI: { name: 'Hilton Garden Inn Dubai Business Bay', teams: ['Marketing', 'Sales', 'Food & Beverage', 'Front Office', 'Human Resources', 'Finance', 'Engineering', 'Housekeeping'] }
};
// Your Drive: Orbit › Orbit Data (database) and Orbit › Orbit Uploads (task files)
var SPREADSHEET_ID = '1GxBNh_12qWoX-00D-M0Ibu-wAq8Hqr4AkUiWRrOO_ME';
var UPLOAD_FOLDER_ID = '1_yy9_fzZVAOIixQxLBDJosERv94NAX1k';
var TEAM_COLORS = ['blue', 'orange', 'red', 'teal', 'purple', 'green', 'indigo', 'brown'];

/* ---------------- web app entry points ---------------- */
function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Bad request.' }); }
  var lock = LockService.getScriptLock();
  var readOnly = req.action === 'sync' || req.action === 'teams' || req.action === 'pushSummary' || req.action === 'vapidKey' || req.action === 'linkTitles' || req.action === 'linkMeta';
  // notifications are sent by a second, separate request so nobody waits for them
  if (req.action === 'sendPushes') { try { flushPushQueue_(); } catch (err) { } return json_({ ok: true, data: { ok: true } }); }
  if (!readOnly) lock.waitLock(25000);
  var out;
  try { SheetDB.reset(); PUSH_Q_ = []; out = coreHandle(SheetDB, req); }
  finally { if (!readOnly) lock.releaseLock(); }
  if (PUSH_Q_.length) { try { queuePushes_(PUSH_Q_); out.pushQ = 1; } catch (err) { } }
  return json_(out);
}
function doGet() {
  return ContentService.createTextOutput('Orbit backend is running. The app talks to this URL with POST requests.');
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------------- one-time setup ---------------- */
function setup() {
  SheetDB.reset();
  Object.keys(TABLES).forEach(function (t) { SheetDB.sheet(t); });
  Object.keys(SEED).forEach(function (code) {
    var p = findProperty(SheetDB, code);
    if (!p) SheetDB.insert('properties', { id: uid('h'), code: code, name: SEED[code].name, createdAt: nowISO() });
    SEED[code].teams.forEach(function (name, i) {
      var ex = SheetDB.find('teams', function (t) { return t.propertyCode === code && t.name === name; });
      if (!ex) SheetDB.insert('teams', { id: uid('g'), propertyCode: code, name: name, color: TEAM_COLORS[i % TEAM_COLORS.length], createdAt: nowISO() });
    });
  });
  var u = seedAdmin(SheetDB, ADMIN);
  var book = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = book.getSheetByName('Sheet1'); if (sh && book.getSheets().length > 1) book.deleteSheet(sh);
  Logger.log('Ready. Main admin: ' + ADMIN.propertyCode + ' / ' + u.username + '. Now deploy as a web app.');
}

/* ---------------- Google Sheets storage adapter ---------------- */
var SheetDB = (function () {
  var cache = {};
  var book = null;
  function ss() { return book || (book = SpreadsheetApp.openById(SPREADSHEET_ID)); }
  function sheet(t) {
    var sh = ss().getSheetByName(t);
    if (!sh) {
      sh = ss().insertSheet(t);
      sh.getRange(1, 1, sh.getMaxRows(), TABLES[t].length).setNumberFormat('@');
      sh.getRange(1, 1, 1, TABLES[t].length).setValues([TABLES[t]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    return sh;
  }
  function load(t) {
    if (cache[t]) return cache[t];
    var sh = sheet(t), vals = sh.getDataRange().getValues(), head = vals[0], rows = [];
    // Add any columns a newer version of the app needs, at the end of the header row.
    var missing = TABLES[t].filter(function (k) { return head.indexOf(k) < 0; });
    if (missing.length) {
      var start = head.filter(function (h) { return h !== ''; }).length;
      head = head.slice(0, start).concat(missing);
      sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
      vals = sh.getDataRange().getValues();
    }
    for (var i = 1; i < vals.length; i++) {
      if (vals[i].join('') === '') continue;
      var o = {};
      for (var j = 0; j < head.length; j++) {
        var k = head[j], v = vals[i][j];
        if (JSON_COLS[k]) { try { v = v ? JSON.parse(v) : (k === 'reactions' ? {} : []); } catch (e) { v = k === 'reactions' ? {} : []; } }
        else if (v instanceof Date) v = k === 'due' ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : v.toISOString();
        else if (v === 'true') v = true; else if (v === 'false') v = false;
        else if (k === 'order' || k === 'failed') v = Number(v) || 0;
        else v = v === null || v === undefined ? '' : String(v);
        o[k] = v;
      }
      o.__row = i + 1;
      rows.push(o);
    }
    cache[t] = { head: head, rows: rows, sh: sh };
    return cache[t];
  }
  function strip(o) { if (!o) return null; var c = JSON.parse(JSON.stringify(o)); delete c.__row; return c; }
  function toRow(head, o) {
    return head.map(function (k) { var v = o[k]; if (JSON_COLS[k]) return JSON.stringify(v || (k === 'reactions' ? {} : [])); if (v === null || v === undefined) return ''; return typeof v === 'boolean' ? String(v) : v; });
  }
  return {
    reset: function () { cache = {}; },
    sheet: sheet,
    all: function (t) { return load(t).rows.map(strip); },
    get: function (t, id) { var r = load(t).rows.filter(function (x) { return x.id === id; })[0]; return strip(r); },
    find: function (t, fn) { var rows = load(t).rows; for (var i = 0; i < rows.length; i++) if (fn(rows[i])) return strip(rows[i]); return null; },
    insert: function (t, o) {
      var c = load(t); var row = toRow(c.head, o);
      c.sh.appendRow(row);
      var n = c.sh.getLastRow(); c.sh.getRange(n, 1, 1, row.length).setNumberFormat('@').setValues([row]);
      var copy = JSON.parse(JSON.stringify(o)); copy.__row = n; c.rows.push(copy);
    },
    update: function (t, id, patch) {
      var c = load(t), r = c.rows.filter(function (x) { return x.id === id; })[0]; if (!r) return;
      Object.keys(patch).forEach(function (k) { r[k] = patch[k]; });
      c.sh.getRange(r.__row, 1, 1, c.head.length).setValues([toRow(c.head, r)]);
    },
    remove: function (t, id) {
      var c = load(t), r = c.rows.filter(function (x) { return x.id === id; })[0]; if (!r) return;
      c.sh.deleteRow(r.__row); delete cache[t];
    },
    removeMany: function (t, ids) {
      var set = {}; ids.forEach(function (id) { set[id] = 1; });
      var c = load(t), rows = c.rows.filter(function (x) { return set[x.id]; }).map(function (x) { return x.__row; }).sort(function (a, b) { return b - a; });
      for (var i = 0; i < rows.length;) {   // delete runs of neighbouring rows in one go, bottom up
        var end = rows[i], start = end; i++;
        while (i < rows.length && rows[i] === start - 1) { start = rows[i]; i++; }
        c.sh.deleteRows(start, end - start + 1);
      }
      delete cache[t];
    },
    saveFile: function (name, type, b64) {
      var folder = DriveApp.getFolderById(UPLOAD_FOLDER_ID);
      var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), type, name));
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* some Workspace domains block link sharing */ }
      return { url: 'https://drive.google.com/file/d/' + file.getId() + '/view', fileId: file.getId() };
    }
  };
})();


/* ================= Push notifications (daily summary) =================
   Web Push with VAPID, signed here with P-256 ECDSA in plain JavaScript (no outside service).
   The push itself carries no data; the phone wakes up, asks Orbit for the summary, and shows it.
   One-time setup: run setupNotifications() once from the Apps Script editor (it asks for permission
   to send requests and to run on a timer), then every hour Orbit sends each person's summary at the
   hour they chose. */
var B0_ = BigInt(0), B1_ = BigInt(1), B2_ = BigInt(2), B3_ = BigInt(3);
var EC = (function () {
  var P = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
  var N = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
  var A = P - B3_;
  var G = [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')];
  function mod(a, m) { var r = a % m; return r < B0_ ? r + m : r; }
  function inv(a, m) { var lm = B1_, hm = B0_, low = mod(a, m), high = m; while (low > B1_) { var r = high / low; var nm = hm - lm * r, nw = high - low * r; hm = lm; high = low; lm = nm; low = nw; } return mod(lm, m); }
  function add(p1, p2) {
    if (!p1) return p2; if (!p2) return p1;
    if (p1[0] === p2[0]) { if (mod(p1[1] + p2[1], P) === B0_) return null; return dbl(p1); }
    var l = mod((p2[1] - p1[1]) * inv(p2[0] - p1[0], P), P), x = mod(l * l - p1[0] - p2[0], P);
    return [x, mod(l * (p1[0] - x) - p1[1], P)];
  }
  function dbl(p1) { var l = mod((B3_ * p1[0] * p1[0] + A) * inv(B2_ * p1[1], P), P), x = mod(l * l - B2_ * p1[0], P); return [x, mod(l * (p1[0] - x) - p1[1], P)]; }
  function mul(k, pt) { var r = null, q = pt; while (k > B0_) { if (k & B1_) r = add(r, q); q = dbl(q); k >>= B1_; } return r; }
  function hex(b) { return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join(''); }
  function toBytes(n, len) { var h = n.toString(16); while (h.length < len * 2) h = '0' + h; var out = []; for (var i = 0; i < h.length; i += 2) out.push(parseInt(h.substr(i, 2), 16)); return out; }
  function big(bytes) { return BigInt('0x' + (hex(bytes) || '0')); }
  return { N: N, G: G, mod: mod, inv: inv, mul: mul, toBytes: toBytes, big: big };
})();
function b64url_(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ''); }
function sha256_(bytes) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes); }
function randomScalar_() { var seed = ''; for (var i = 0; i < 4; i++) seed += Utilities.getUuid() + Math.random() + Date.now(); return EC.mod(EC.big(sha256_(Utilities.newBlob(seed).getBytes())), EC.N - B1_) + B1_; }
/* The VAPID key pair lives in Script Properties; it is made the first time it is needed. */
function vapidKeys_() {
  var props = PropertiesService.getScriptProperties(), d = props.getProperty('VAPID_D');
  if (!d) { var k = randomScalar_(); d = k.toString(16); props.setProperty('VAPID_D', d); }
  var priv = BigInt('0x' + d), Q = EC.mul(priv, EC.G);
  return { d: priv, pub: [4].concat(EC.toBytes(Q[0], 32), EC.toBytes(Q[1], 32)) };
}
function vapidPublic() { return b64url_(vapidKeys_().pub); }
function es256_(input, d) {
  var z = EC.big(sha256_(Utilities.newBlob(input).getBytes()));
  while (true) {
    var k = randomScalar_(), R = EC.mul(k, EC.G), r = EC.mod(R[0], EC.N); if (r === B0_) continue;
    var s = EC.mod(EC.inv(k, EC.N) * (z + r * d), EC.N); if (s === B0_) continue;
    return b64url_(EC.toBytes(r, 32).concat(EC.toBytes(s, 32)));
  }
}
var VAPID_SUB_ = 'https://strivedi6.github.io/orbit/';
var VAPID_JWT_ = {}, PUSH_Q_ = [];
function queuePushes_(ids) {
  var c = CacheService.getScriptCache(), cur = []; try { cur = JSON.parse(c.get('pushq') || '[]'); } catch (e) { }
  ids.forEach(function (id) { if (cur.indexOf(id) < 0) cur.push(id); }); c.put('pushq', JSON.stringify(cur), 21600);
}
function flushPushQueue_() {
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return;
  try {
    var c = CacheService.getScriptCache(), ids = []; try { ids = JSON.parse(c.get('pushq') || '[]'); } catch (e) { }
    if (!ids.length) return; c.remove('pushq'); SheetDB.reset(); sendEvents_(ids);
  } finally { lock.releaseLock(); }
}
function vapidAuth_(endpoint) {
  var keys = vapidKeys_(), aud = endpoint.match(/^https?:\/\/[^\/]+/)[0];
  // signing is slow in Apps Script, so each push service's token is reused for 11 hours
  var cache = null; try { cache = CacheService.getScriptCache(); } catch (e) { }
  var hit = VAPID_JWT_[aud] || (cache && cache.get('vj_' + aud)); if (hit) return hit;
  var enc = function (o) { return b64url_(Utilities.newBlob(JSON.stringify(o)).getBytes()); };
  var unsigned = enc({ typ: 'JWT', alg: 'ES256' }) + '.' + enc({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: VAPID_SUB_ });
  var v = 'vapid t=' + unsigned + '.' + es256_(unsigned, keys.d) + ', k=' + b64url_(keys.pub);
  VAPID_JWT_[aud] = v; if (cache) cache.put('vj_' + aud, v, 11 * 3600);
  return v;
}
/* Ping several devices at once (assignments, comments, replies, changes). */
function sendEvents_(targets) {
  var subs = SheetDB.all('pushsubs').filter(function (s) { return targets.indexOf(s.userId) >= 0 && s.events !== 'off'; });
  if (!subs.length) return;
  subs.forEach(function (s) { SheetDB.update('pushsubs', s.id, { pending: 'event' }); });
  var res = UrlFetchApp.fetchAll(subs.map(function (s) { return { url: s.endpoint, method: 'post', payload: '', muteHttpExceptions: true,
    headers: { Authorization: vapidAuth_(s.endpoint), TTL: '43200', Urgency: 'high' } }; }));
  res.forEach(function (r, i) { var c = r.getResponseCode(); if (c === 404 || c === 410) SheetDB.remove('pushsubs', subs[i].id); });
}
/* Sends an empty push; returns false when the subscription is gone (the phone unsubscribed). */
function sendPush_(sub) {
  var res = UrlFetchApp.fetch(sub.endpoint, { method: 'post', payload: '', muteHttpExceptions: true,
    headers: { Authorization: vapidAuth_(sub.endpoint), TTL: '43200', Urgency: 'normal' } });
  var code = res.getResponseCode();
  return !(code === 404 || code === 410);
}
function pushHook(kind, data) {
  if (kind === 'key') return vapidPublic();
  if (kind === 'send') return sendPush_(data);
  if (kind === 'event') return sendEvents_(data.targets || []);
  if (kind === 'queue') { (data.targets || []).forEach(function (t) { if (PUSH_Q_.indexOf(t) < 0) PUSH_Q_.push(t); }); return true; }
  if (kind === 'scheduled') return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'orbitNotify'; });
}
/* Runs every hour: anyone whose chosen hour it is (in their own time zone) gets today's summary. */
function orbitNotify() {
  try { flushPushQueue_(); } catch (e) { }
  SheetDB.reset();
  var now = new Date(), today = function (off) { return new Date(now.getTime() + off * 60000).toISOString().slice(0, 10); };
  SheetDB.all('pushsubs').forEach(function (s) {
    var off = Number(s.tzOffset) || 0, local = new Date(now.getTime() + off * 60000);
    if (local.getUTCHours() !== Number(s.hour) || s.lastSent === today(off)) return;
    var u = SheetDB.get('users', s.userId); if (!u || u.status !== 'active') return;
    var sum = dailySummary(SheetDB, u, today(off));
    SheetDB.update('pushsubs', s.id, { lastSent: today(off) });
    if (!sum.count) return;
    SheetDB.update('pushsubs', s.id, { pending: 'daily' });
    try { if (!sendPush_(s)) SheetDB.remove('pushsubs', s.id); } catch (e) { }
  });
}
/* Run this once from the editor: grants permission and starts the hourly check. */
function setupNotifications() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'orbitNotify') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('orbitNotify').timeBased().everyHours(1).create();
  vapidPublic(); SheetDB.reset(); SheetDB.sheet('pushsubs');
  Logger.log('Daily notifications are on. Orbit checks every hour and sends each person their summary at the time they chose.');
}
/* =====================================================================
   ORBIT CORE — shared business logic.
   The same code runs in the browser (demo mode, data on this device)
   and inside Google Apps Script (live mode, data in Google Sheets).
   A storage adapter "DB" is passed in with:
     all(t) get(t,id) find(t,fn) insert(t,o) update(t,id,patch) remove(t,id)
     saveFile(name,type,base64) -> {url,fileId}
   ===================================================================== */

var TABLES = {
  properties: ['id','code','name','createdAt','color','logo','palette'],
  teams:      ['id','propertyCode','name','color','createdAt'],
  users:      ['id','propertyCode','teamId','username','name','jobTitle','role','status','pinHash','salt','failed','lockedUntil','avatarColor','createdAt','approvedBy','approvedAt','photo','photoV','teamIds'],
  sessions:   ['id','userId','createdAt','lastSeen'],
  projects:   ['id','teamId','name','color','icon','description','ownerId','status','due','createdBy','createdAt','updatedAt','archived','stages','shareTeams','access','members','managers','campaign','budget'],
  tasks:      ['id','teamId','projectId','parentId','title','notes','status','priority','assignees','due','createdBy','createdAt','updatedAt','completedAt','order','attachments','repeat','nextId','repeatOn','subStages'],
  comments:   ['id','teamId','taskId','userId','text','createdAt','parentId','reactions','editedAt','files'],
  activity:   ['id','teamId','userId','type','refId','text','targets','createdAt'],
  settings:   ['id','value','updatedAt'],
  handovers:  ['id','teamId','fromId','toId','title','startDate','endDate','notes','projects','tasks','status','ackAt','createdAt','updatedAt'],
  pushsubs:   ['id','userId','endpoint','key','hour','tzOffset','device','lastSent','createdAt','events','pending','evAt'],
  calfeeds:   ['id','userId','key','mode','events','syncedAt','createdAt','diag'],
  meetings:   ['id','teamId','by','title','start','end','loc','link','people','createdAt','updatedAt']
};
var JSON_COLS = { projects: 1, tasks: 1, palette: 1, assignees: 1, attachments: 1, targets: 1, reactions: 1, teamIds: 1, stages: 1, subStages: 1, shareTeams: 1, mentions: 1, members: 1, managers: 1, events: 1, people: 1, files: 1, campaign: 1, budget: 1 };
var REACTIONS = ['👍', '❤️', '😂', '🎉', '👀', '✅', '🙏', '🔥'];
var DEFAULT_STAGES = [
  { id: 'todo', name: 'To Do', color: 'gray' }, { id: 'doing', name: 'In Progress', color: 'blue' },
  { id: 'review', name: 'In Review', color: 'purple' }, { id: 'followup', name: 'Follow Up', color: 'orange' },
  { id: 'done', name: 'Done', color: 'green' }];
/* Repeating tasks: when one is completed, the next one is created with the next due date. */
var REPEATS = ['daily', 'weekdays', 'weekly', 'biweekly', 'monthly', 'quarterly', 'yearly'];
function ymd(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
function addMonths(d, n) { var day = d.getDate(), r = new Date(d.getFullYear(), d.getMonth() + n, 1); r.setDate(Math.min(day, new Date(r.getFullYear(), r.getMonth() + 1, 0).getDate())); return r; }
function stepDate(d, rep) {
  var r = new Date(d.getTime());
  if (rep === 'daily') r.setDate(r.getDate() + 1);
  else if (rep === 'weekdays') { do { r.setDate(r.getDate() + 1); } while (r.getDay() === 0 || r.getDay() === 6); }
  else if (rep === 'weekly') r.setDate(r.getDate() + 7);
  else if (rep === 'biweekly') r.setDate(r.getDate() + 14);
  else if (rep === 'monthly') r = addMonths(d, 1);
  else if (rep === 'quarterly') r = addMonths(d, 3);
  else if (rep === 'yearly') r = addMonths(d, 12);
  return r;
}
/* "on" refines the frequency: weekdays for weekly ("1,3" = Mon, Wed), a day of the month for monthly/quarterly ("15" or "last"). */
function monthDay(y, m, on) { var last = new Date(y, m + 1, 0).getDate(); return new Date(y, m, on === 'last' ? last : Math.min(parseInt(on, 10), last)); }
function weekStart(d) { var r = new Date(d.getTime()); r.setDate(r.getDate() - ((r.getDay() + 6) % 7)); r.setHours(0, 0, 0, 0); return r.getTime(); }
function stepOn(d, rep, on) {
  if ((rep === 'weekly' || rep === 'biweekly') && on) {
    var days = String(on).split(',').map(Number).filter(function (x) { return x >= 0 && x <= 6; });
    if (days.length) {
      var r = new Date(d.getTime());
      for (var i = 0; i < 7; i++) { r.setDate(r.getDate() + 1); if (days.indexOf(r.getDay()) >= 0) break; }
      if (rep === 'biweekly' && weekStart(r) !== weekStart(d)) r.setDate(r.getDate() + 7);
      return r;
    }
  }
  if ((rep === 'monthly' || rep === 'quarterly') && on && (on === 'last' || /^\d{1,2}$/.test(String(on)))) {
    var step = rep === 'monthly' ? 1 : 3;
    var same = monthDay(d.getFullYear(), d.getMonth(), on);
    if (same > d) return same;
    return monthDay(d.getFullYear(), d.getMonth() + step, on);
  }
  return stepDate(d, rep);
}
function nextDue(due, rep, today, on) {
  var t = today ? new Date(today + 'T00:00:00') : new Date(); t.setHours(0, 0, 0, 0);
  var d = due ? new Date(due + 'T00:00:00') : new Date(t.getTime());
  var n = stepOn(d, rep, on), guard = 0;
  while (n < t && guard++ < 1000) n = stepOn(n, rep, on);
  if (n <= t && !due) n = stepOn(t, rep, on);
  return ymd(n);
}
/* First date on or after today for a new repeating task. */
function firstDue(rep, today, on) { var t = new Date(today + 'T00:00:00'); t.setDate(t.getDate() - 1); return nextDue(ymd(t), rep, today, on); }
function stagesOf(p) { return p && Array.isArray(p.stages) && p.stages.length ? p.stages : DEFAULT_STAGES; }
/* A stage list either ends in a Done column (completing moves the task there), or has none: then the stages are
   groups such as outlets, and completing only ticks the task, which stays where it is. */
function hasDoneStage(list) { return (list || []).some(function (s) { return s.id === 'done'; }); }
function taskDoneIn(t, list) { return hasDoneStage(list) ? t.status === 'done' : !!t.completedAt; }
var PRIORITIES = ['none','low','medium','high','urgent'];
var PROJECT_STATUSES = ['on_track','at_risk','off_track','on_hold','complete'];
var AVATAR_COLORS = ['blue','indigo','purple','pink','red','orange','green','teal','brown'];
var MAX_UPLOAD_BYTES = 10 * 1024 * 1024;
var MAX_IMAGE_CHARS = 48000; // one Google Sheets cell holds 50,000 characters
var ID_RE = /^[a-z][a-z0-9]{6,40}$/;
function cleanId(id, prefix) { return ID_RE.test(String(id || '')) ? String(id) : uid(prefix); }
function cleanImage(v) {
  v = String(v || '');
  if (!v) return '';
  if (!/^data:image\/(png|jpeg|webp|gif);base64,/.test(v)) fail('Choose a PNG, JPG or WebP image.');
  if (v.length > MAX_IMAGE_CHARS) fail('That image is too large. Try a smaller one.');
  return v;
}
function publicProperty(p) { return { id: p.id, code: p.code, name: p.name, color: p.color || 'blue', logo: p.logo || '', palette: Array.isArray(p.palette) ? p.palette : [] }; }

function sha256(ascii) {
  function rr(v, a) { return (v >>> a) | (v << (32 - a)); }
  var mp = Math.pow, maxWord = mp(2, 32), i, j, result = '';
  var words = [], bitLen = ascii.length * 8;
  var hash = [], k = [], pc = 0, isComposite = {};
  for (var c = 2; pc < 64; c++) {
    if (!isComposite[c]) {
      for (i = 0; i < 313; i += c) isComposite[i] = c;
      hash[pc] = (mp(c, .5) * maxWord) | 0;
      k[pc++] = (mp(c, 1 / 3) * maxWord) | 0;
    }
  }
  hash = hash.slice(0, 8);
  ascii += '\x80';
  while (ascii.length % 64 - 56) ascii += '\x00';
  for (i = 0; i < ascii.length; i++) {
    j = ascii.charCodeAt(i);
    if (j >> 8) return '';
    words[i >> 2] |= j << ((3 - i) % 4) * 8;
  }
  words[words.length] = ((bitLen / maxWord) | 0);
  words[words.length] = (bitLen);
  for (j = 0; j < words.length;) {
    var w = words.slice(j, j += 16), old = hash;
    hash = hash.slice(0, 8);
    for (i = 0; i < 64; i++) {
      var w15 = w[i - 15], w2 = w[i - 2], a = hash[0], e = hash[4];
      var t1 = hash[7] + (rr(e, 6) ^ rr(e, 11) ^ rr(e, 25)) + ((e & hash[5]) ^ ((~e) & hash[6])) + k[i] +
        (w[i] = (i < 16) ? w[i] : (w[i - 16] + (rr(w15, 7) ^ rr(w15, 18) ^ (w15 >>> 3)) + w[i - 7] + (rr(w2, 17) ^ rr(w2, 19) ^ (w2 >>> 10))) | 0);
      var t2 = (rr(a, 2) ^ rr(a, 13) ^ rr(a, 22)) + ((a & hash[1]) ^ (a & hash[2]) ^ (hash[1] & hash[2]));
      hash = [(t1 + t2) | 0].concat(hash);
      hash[4] = (hash[4] + t1) | 0;
    }
    for (i = 0; i < 8; i++) hash[i] = (hash[i] + old[i]) | 0;
  }
  for (i = 0; i < 8; i++) for (j = 3; j + 1; j--) { var b = (hash[i] >> (j * 8)) & 255; result += ((b < 16) ? 0 : '') + b.toString(16); }
  return result;
}

function uid(p) { return (p || '') + Date.now().toString(36) + Math.random().toString(36).slice(2, 9); }
function nowISO() { return new Date().toISOString(); }
function fail(m) { throw new Error(m); }
function str(v, max) { v = (v == null ? '' : String(v)).trim(); return max ? v.slice(0, max) : v; }
function lc(v) { return str(v).toLowerCase(); }
function truthy(v) { return v === true || v === 'true' || v === 1 || v === '1'; }
function pinHash(salt, username, pin) { return sha256(String(salt) + '|' + lc(username) + '|' + String(pin)); }
function makeToken() { return 't' + sha256(uid() + Math.random() + Date.now()).slice(0, 40); }

function publicUser(u) {
  return { id: u.id, propertyCode: u.propertyCode, teamId: u.teamId, username: u.username, name: u.name,
    jobTitle: u.jobTitle, role: u.role, status: u.status, avatarColor: u.avatarColor, createdAt: u.createdAt,
    approvedBy: u.approvedBy || '', approvedAt: u.approvedAt || '', teamIds: Array.isArray(u.teamIds) ? u.teamIds : [], photoV: u.photo ? String(u.photoV || '1') : '' };
}
function isAdmin(u) { return u.role === 'admin'; }
/* For the main admin: account state that isn't otherwise shared (locks, signed-in devices, last active). */
function adminInfo(DB) {
  var info = {}, now = Date.now(), sessions = DB.all('sessions'), cut = now - 90 * 864e5, stale = 0;
  DB.all('users').forEach(function (x) { info[x.id] = { locked: !!(x.lockedUntil && new Date(x.lockedUntil).getTime() > now), failed: Number(x.failed) || 0, devices: 0, lastSeen: '' }; });
  sessions.forEach(function (s) {
    var i = info[s.userId]; if (!i) { stale++; return; }
    var seen = s.lastSeen || s.createdAt; if (new Date(seen).getTime() < cut) stale++;
    i.devices++; if (!i.lastSeen || seen > i.lastSeen) i.lastSeen = seen;
  });
  return { users: info, sessions: sessions.length, staleSessions: stale };
}
/* A person's teams: their home team plus any extra teams (cluster colleagues working across properties). */
function userTeams(u) {
  var l = [u.teamId];
  (Array.isArray(u.teamIds) ? u.teamIds : []).forEach(function (t) { if (t && l.indexOf(t) < 0) l.push(t); });
  return l;
}
function canSeeTeam(u, teamId) { return isAdmin(u) || userTeams(u).indexOf(teamId) >= 0; }
function canManageTeam(u, teamId) { return isAdmin(u) || (u.role === 'head' && userTeams(u).indexOf(teamId) >= 0); }
/* A project belongs to one team and can be shared with teams at other properties. */
function projTeams(p) { return [p.teamId].concat(Array.isArray(p.shareTeams) ? p.shareTeams : []); }
/* Projects are open to their teams, or limited to chosen people. Managers edit the project, its stages and can archive it. */
function listOf(v) { return Array.isArray(v) ? v : []; }
function isProjectManager(u, p) { return p.createdBy === u.id || listOf(p.managers).indexOf(u.id) >= 0; }
function canSeeProject(u, p) {
  if (isAdmin(u) || isProjectManager(u, p)) return true;
  if (HO[u.id] && HO[u.id].p[p.id]) return true;
  if (p.access === 'private') return listOf(p.members).indexOf(u.id) >= 0;
  var ts = userTeams(u); return projTeams(p).some(function (t) { return ts.indexOf(t) >= 0; });
}
/* ---------- campaigns: a theme, a key date and a budget on a project ---------- */
var CAMPAIGN_THEMES = ['ramadan', 'eid', 'festive', 'summer', 'brand'];
function objOf_(v) { return v && typeof v === 'object' && !Array.isArray(v) ? v : {}; }
function money_(v) { var n = Math.round(Number(v) * 100) / 100; return n > 0 ? Math.min(n, 1e10) : 0; }
function isDay_(v) { return /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')); }
function dayMs_(d) { return Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)); }
/* Only the people who run a project see its money. */
function projectFor_(u, p) {
  if (!p || p.budget === undefined || canManageProject(u, p)) return p;
  var c = {}; Object.keys(p).forEach(function (k) { if (k !== 'budget') c[k] = p[k]; }); return c;
}
function cleanCampaign_(c) {
  c = objOf_(c);
  var out = { on: truthy(c.on), theme: CAMPAIGN_THEMES.indexOf(c.theme) >= 0 ? c.theme : 'ramadan', start: isDay_(c.start) ? c.start : '',
    tagline: str(c.tagline, 80), cover: c.cover ? cleanImage(c.cover) : '' };
  if (JSON.stringify(out).length > 49000) fail('That cover image is too large. Try a smaller one.');
  return out;
}
function cleanBudget_(b) {
  b = objOf_(b);
  return { total: money_(b.total), lines: (Array.isArray(b.lines) ? b.lines : []).slice(0, 60).map(function (l) {
    return { id: str(l.id, 40), stage: str(l.stage, 40), name: str(l.name, 60), planned: money_(l.planned), committed: money_(l.committed), actual: money_(l.actual) };
  }) };
}
function canManageProject(u, p) { return isAdmin(u) || isProjectManager(u, p) || projTeams(p).some(function (t) { return canManageTeam(u, t); }); }
function projectPeople(DB, p) {
  if (p.access === 'private') return [p.createdBy].concat(listOf(p.members), listOf(p.managers));
  var allowed = projTeams(p);
  return DB.all('users').filter(function (x) { return x.status === 'active' && userTeams(x).some(function (t) { return allowed.indexOf(t) >= 0; }); })
    .map(function (x) { return x.id; }).concat(listOf(p.managers));
}
function canSeeTask(DB, u, t) {
  if (HO[u.id] && (HO[u.id].t[t.id] || (t.parentId && HO[u.id].t[t.parentId]) || (t.projectId && HO[u.id].p[t.projectId]))) return true;
  var p = t.projectId ? DB.get('projects', t.projectId) : null;
  return p ? canSeeProject(u, p) : canSeeTeam(u, t.teamId);
}
/* Today's summary for one person: what's due today and what's overdue, with where a tap should go. */
function dailySummary(DB, u, today, off) {
  loadHandoverAccess(DB);
  var open = DB.all('tasks').filter(function (t) {
    if (!t.due || listOf(t.assignees).indexOf(u.id) < 0 || t.completedAt) return false;
    if (t.status === 'done') return false;
    return t.due <= today && canSeeTask(DB, u, t);
  });
  var dueToday = open.filter(function (t) { return t.due === today; }), overdue = open.filter(function (t) { return t.due < today; });
  var first = (u.name || '').split(' ')[0], n = dueToday.length, o = overdue.length;
  var mt = meetingsOn_(DB, u, today, Number(off) || 0), k = mt.length;
  var title = !n && !o && !k ? 'Nothing due today' : first ? 'Good morning, ' + first : 'Today in Orbit';
  var parts = []; if (k) parts.push(k + (k === 1 ? ' meeting' : ' meetings') + ', first at ' + mt[0]); if (n) parts.push(n + (n === 1 ? ' task due today' : ' tasks due today')); if (o) parts.push(o + ' overdue');
  var names = dueToday.concat(overdue).slice(0, 3).map(function (t) { return t.title; });
  var body = parts.join(' · ') + (names.length ? ': ' + names.join(', ') + (n + o > 3 ? '…' : '') : '');
  var url = n + o === 1 ? '#/task/' + (dueToday[0] || overdue[0]).id : n + o ? '#/mytasks' : '#/home';
  return { count: n + o + k, meetings: k, today: n, overdue: o, title: title, body: body || 'Open Orbit to plan your day.', url: url };
}
function removeAll_(DB, t, ids) { if (!ids.length) return; if (DB.removeMany) DB.removeMany(t, ids); else ids.forEach(function (id) { DB.remove(t, id); }); }
/* Delete a team and everything in it: its people (never the main admin), projects, tasks, comments, handovers and meetings. */
function purgeTeam_(DB, teamId, me) {
  var ids = function (l) { return l.map(function (x) { return x.id; }); };
  var gone = {}, users = DB.all('users').filter(function (x) { return x.teamId === teamId; });
  users.forEach(function (x) { if (x.role === 'admin' || x.id === me.id) DB.update('users', x.id, { teamId: '' }); else gone[x.id] = 1; });
  var projs = {}; DB.all('projects').forEach(function (x) { if (x.teamId === teamId) projs[x.id] = 1; });
  var tasks = DB.all('tasks').filter(function (x) { return x.teamId === teamId || projs[x.projectId]; }), tk = {}; tasks.forEach(function (x) { tk[x.id] = 1; });
  removeAll_(DB, 'comments', ids(DB.all('comments').filter(function (x) { return tk[x.taskId] || gone[x.userId]; })));
  removeAll_(DB, 'tasks', ids(tasks));
  removeAll_(DB, 'projects', Object.keys(projs));
  removeAll_(DB, 'handovers', ids(DB.all('handovers').filter(function (x) { return x.teamId === teamId || gone[x.fromId] || gone[x.toId]; })));
  removeAll_(DB, 'meetings', ids(DB.all('meetings').filter(function (x) { return x.teamId === teamId || gone[x.by]; })));
  removeAll_(DB, 'activity', ids(DB.all('activity').filter(function (x) { return x.teamId === teamId || gone[x.userId]; })));
  ['sessions', 'pushsubs', 'calfeeds'].forEach(function (tb) { removeAll_(DB, tb, ids(DB.all(tb).filter(function (x) { return gone[x.userId]; }))); });
  removeAll_(DB, 'users', Object.keys(gone));
  // people who were deleted drop off the tasks and projects that stay
  DB.all('tasks').forEach(function (x) { var a = listOf(x.assignees); if (a.some(function (id) { return gone[id]; })) DB.update('tasks', x.id, { assignees: a.filter(function (id) { return !gone[id]; }) }); });
  DB.all('meetings').forEach(function (x) { var a = listOf(x.people); if (a.some(function (id) { return gone[id]; })) DB.update('meetings', x.id, { people: a.filter(function (id) { return !gone[id]; }) }); });
}
function moveTeam_(DB, fromId, to) {
  DB.all('users').filter(function (x) { return x.teamId === fromId; }).forEach(function (x) {
    DB.update('users', x.id, { teamId: to.id, propertyCode: to.propertyCode, teamIds: listOf(x.teamIds).filter(function (id) { return id !== fromId && id !== to.id; }) }); });
  ['projects', 'tasks', 'handovers', 'meetings'].forEach(function (tb) {
    DB.all(tb).filter(function (x) { return x.teamId === fromId; }).forEach(function (x) { DB.update(tb, x.id, { teamId: to.id }); }); });
}
/* Outlook meetings: Hilton doesn't allow apps to connect to Outlook, so a Shortcut on the person's iPhone
   reads the meetings the phone already has and sends them here with a personal key. Only that person sees them. */
var JOIN_RE = /https:\/\/[^\s<>"')\]]*(?:teams\.microsoft\.com\/l\/meetup-join|teams\.live\.com\/meet|zoom\.us\/[jw]\/|meet\.google\.com\/|webex\.com\/)[^\s<>"')\]]*/i;
function calKey_() { return (typeof Utilities !== 'undefined' ? Utilities.getUuid() : (typeof crypto !== 'undefined' && crypto.randomUUID ? crypto.randomUUID() : uid('m') + uid('m'))).replace(/-/g, ''); }
function calFeed_(DB, u) { return DB.find('calfeeds', function (x) { return x.userId === u.id; }); }
function calOut_(f, withKey) { var o = { mode: f.mode || 'titles', syncedAt: f.syncedAt || '', events: listOf(f.events) }; if (withKey) o.key = f.key; return o; }
function calEvents_(v) {
  if (Array.isArray(v)) return v.map(function (x) { if (typeof x !== 'string') return x; try { return JSON.parse(x); } catch (e) { return null; } }).filter(Boolean);
  var s = String(v || ''), out = [], depth = 0, start = -1, inStr = false, esc = false;
  for (var i = 0; i < s.length; i++) {   // pull every {...} object out of the text, whatever separates them
    var c = s[i];
    if (inStr) { if (esc) esc = false; else if (c === '\\') esc = true; else if (c === '"') inStr = false; continue; }
    if (c === '"') { if (depth) inStr = true; continue; }
    if (c === '{') { if (!depth) start = i; depth++; }
    else if (c === '}' && depth) { depth--; if (!depth) { try { out.push(JSON.parse(s.slice(start, i + 1))); } catch (e) { } } }
  }
  return out;
}
function calClean_(x, mode) {
  if (!x || typeof x !== 'object') return null;
  var g = function () { for (var i = 0; i < arguments.length; i++) { var k = arguments[i]; if (x[k] != null && x[k] !== '') return x[k]; } return ''; };
  var st = Date.parse(str(g('s', 'start', 'Start Date'))), en = Date.parse(str(g('e', 'end', 'End Date')));
  if (isNaN(st)) return null; if (isNaN(en) || en < st) en = st;
  var loc = str(g('l', 'location', 'Location'), 200), notes = str(g('n', 'notes', 'Notes'), 20000), url = str(g('u', 'url', 'URL'), 2000);
  var join = ((url + ' ' + loc + ' ' + notes).match(JOIN_RE) || [''])[0].slice(0, 1500);
  var busy = mode === 'busy', org = str(g('o', 'organizer', 'Organizer'), 200).replace(/^mailto:/i, '').replace(/\s*<[^>]*>\s*$/, '').replace(/^"(.*)"$/, '$1').trim();
  if (/^[^\s@]+@[^\s@]+$/.test(org)) org = org.split('@')[0].replace(/[._]+/g, ' ').replace(/\b\w/g, function (c) { return c.toUpperCase(); });
  return { t: busy ? 'Busy' : (str(g('t', 'title', 'Title'), 150) || 'Meeting'), s: new Date(st).toISOString(), e: new Date(en).toISOString(),
    a: /^(1|true|yes)$/i.test(str(g('a', 'allDay', 'Is All Day'))) ? 1 : 0, l: busy ? '' : loc.slice(0, 120), o: busy ? '' : org.slice(0, 80), j: join, c: str(g('c', 'calendar', 'Calendar'), 60) };
}
function meetingsOn_(DB, u, today, off) {
  var f = calFeed_(DB, u), mine = DB.all('meetings').filter(function (m) { return m.by === u.id || listOf(m.people).indexOf(u.id) >= 0; }).map(function (m) { return { s: m.start, a: 0 }; });
  return listOf(f ? f.events : []).concat(mine).filter(function (ev) { return !ev.a && new Date(Date.parse(ev.s) + off * 60000).toISOString().slice(0, 10) === today; })
    .sort(function (a, b) { return a.s < b.s ? -1 : 1; }).map(function (ev) { return new Date(Date.parse(ev.s) + off * 60000).toISOString().slice(11, 16); });
}
/* Handovers: while one is active, the person covering can see and work on the projects and tasks in it. */
var HO = {};
function hoActive(h) { if (h.status === 'closed') return false; if (!h.endDate) return true; var end = new Date(h.endDate + 'T00:00:00Z').getTime() + 3 * 86400000; return Date.now() <= end; }
function loadHandoverAccess(DB) {
  HO = {};
  try { DB.all('handovers').forEach(function (h) { if (!h.toId || !hoActive(h)) return; var a = HO[h.toId] = HO[h.toId] || { p: {}, t: {} };
    listOf(h.projects).forEach(function (id) { a.p[id] = 1; }); listOf(h.tasks).forEach(function (id) { a.t[id] = 1; }); }); } catch (e) { HO = {}; }
}
function findProperty(DB, code) { code = str(code).toUpperCase(); return DB.find('properties', function (p) { return String(p.code).toUpperCase() === code; }); }

/* App-wide settings the main admin controls (one row per setting). */
var SESSION_HOURS = [0, 24, 48, 72, 168, 336, 720];
function getSetting(DB, k, def) { var r = DB.get('settings', k); return r && r.value !== '' && r.value !== undefined ? r.value : def; }
function setSetting(DB, k, v) { if (DB.get('settings', k)) DB.update('settings', k, { value: v, updatedAt: nowISO() }); else DB.insert('settings', { id: k, value: v, updatedAt: nowISO() }); }
function appSettings(DB) { return { sessionHours: Number(getSetting(DB, 'sessionHours', 0)) || 0, iconV: String(getSetting(DB, 'appIconV', '')) }; }
function auth(DB, token) {
  if (!token) fail('AUTH');
  var s = DB.get('sessions', token);
  if (!s) fail('AUTH');
  // the main admin can make every device sign in again after a set time
  var hrs = Number(getSetting(DB, 'sessionHours', 0)) || 0;
  if (hrs > 0 && s.createdAt && Date.now() - new Date(s.createdAt).getTime() > hrs * 3600000) { DB.remove('sessions', s.id); fail('AUTH'); }
  var u = DB.get('users', s.userId);
  if (!u || u.status !== 'active') fail('AUTH');
  // remember when each device was last used (at most every 30 minutes, to keep writes low)
  if (!s.lastSeen || Date.now() - new Date(s.lastSeen).getTime() > 30 * 60000) DB.update('sessions', s.id, { lastSeen: nowISO() });
  return u;
}
function log(DB, u, teamId, type, refId, text, targets) {
  var tg = (targets || []).filter(function (t, i, a) { return t && t !== u.id && a.indexOf(t) === i; });
  DB.insert('activity', { id: uid('a'), teamId: teamId, userId: u.id, type: type, refId: refId || '', text: text, targets: tg, createdAt: nowISO() });
  // ping the phones and computers of the people this is about (they fetch the details themselves)
  if (tg.length && typeof pushHook === 'function') { try { pushHook('queue', { targets: tg }); } catch (e) { } }
}
/* What a notification says about things that happened to me since the last one. */
function eventNote_(DB, u, s, again) {
  var since = Math.max(Date.now() - 86400000, Date.parse(s.evAt || '') || 0);
  var mine = DB.all('activity').filter(function (a) { return a.userId !== u.id && listOf(a.targets).indexOf(u.id) >= 0 && Date.parse(a.createdAt) > Date.now() - 86400000; })
    .sort(function (a, b) { return a.createdAt < b.createdAt ? 1 : -1; });
  var fresh = mine.filter(function (a) { return Date.parse(a.createdAt) > since; });
  var list = fresh.length ? fresh : (again && mine.length ? [mine[0]] : []);
  if (!list.length) return null;
  var who = function (a) { var x = DB.get('users', a.userId); return x ? x.name : 'Someone'; };
  var say = function (a) { return a.type === 'assign' ? a.text.replace(/^assigned /, 'assigned you ') : a.text; };
  var link = function (a) { return a.type === 'handover' ? '#/handover/' + a.refId : a.type === 'project' ? '#/project/' + a.refId : a.type === 'meeting' || a.type === 'approved' ? '#/home' : a.refId ? '#/task/' + a.refId : '#/activity'; };
  var snip = function (a) {
    if (a.type !== 'comment' && a.type !== 'mention') return '';
    var c = DB.all('comments').filter(function (x) { return x.taskId === a.refId && x.userId === a.userId; }).sort(function (x, y) { return x.createdAt < y.createdAt ? 1 : -1; })[0];
    if (!c) return '';
    var t = String(c.text || '').replace(/https?:\/\/\S+/g, '🔗').replace(/\*\*|__|\*/g, '').replace(/\s+/g, ' ').trim();
    if (!t && listOf(c.files).length) t = '📎 ' + listOf(c.files)[0].name;
    return t ? (t.length > 110 ? t.slice(0, 108) + '…' : t) : '';
  };
  var note;
  if (list.length === 1) { var a = list[0], sn = snip(a); note = { title: who(a), body: say(a) + (sn ? '\n' + sn : ''), url: link(a), tag: 'ev-' + a.id, renotify: !!fresh.length }; }
  else note = { title: 'Orbit · ' + list.length + ' updates', body: list.slice(0, 3).map(function (a) { return who(a).split(' ')[0] + ' ' + say(a); }).join('\n') + (list.length > 3 ? '\n+' + (list.length - 3) + ' more' : ''), url: '#/activity', tag: 'orbit-ev', renotify: true };
  if (fresh.length) DB.update('pushsubs', s.id, { evAt: fresh[0].createdAt, pending: '' });
  return note;
}
function headsOf(DB, teamId) {
  return DB.all('users').filter(function (x) { return x.status === 'active' && (x.role === 'admin' || (x.role === 'head' && x.teamId === teamId)); })
    .map(function (x) { return x.id; });
}
function taskOrFail(DB, u, id) {
  var t = DB.get('tasks', id);
  if (!t || !canSeeTask(DB, u, t)) fail('That task no longer exists.');
  return t;
}

var ACTIONS = {
  /* ---------- public: no login needed ---------- */
  teams: function (DB, r) {
    if (str(r.propertyCode).toUpperCase() === 'ADMIN') return { property: { code: 'ADMIN', name: 'Orbit Main Admin', color: 'blue', logo: '', admin: true }, teams: [] };
    var p = findProperty(DB, r.propertyCode);
    if (!p) fail('We could not find property code "' + str(r.propertyCode).toUpperCase() + '". Check the code with your department head.');
    var teams = DB.all('teams').filter(function (t) { return t.propertyCode === p.code; })
      .map(function (t) { return { id: t.id, name: t.name, color: t.color }; })
      .sort(function (a, b) { return a.name < b.name ? -1 : 1; });
    return { property: publicProperty(p), teams: teams };
  },

  appIcon: function (DB) { return { icon: String(getSetting(DB, 'appIcon', '')), v: String(getSetting(DB, 'appIconV', '')) }; },

  signup: function (DB, r) {
    var p = findProperty(DB, r.propertyCode);
    if (!p) fail('Unknown property code.');
    var team = DB.get('teams', r.teamId);
    if (!team || team.propertyCode !== p.code) fail('Choose a team for this property.');
    var name = str(r.name, 60), username = lc(r.username), jobTitle = str(r.jobTitle, 60), pin = str(r.pin);
    if (name.length < 2) fail('Enter your full name.');
    if (!/^[a-z0-9._-]{3,20}$/.test(username)) fail('Username must be 3–20 letters, numbers, dots or dashes.');
    if (!/^\d{4}$/.test(pin)) fail('Your PIN must be exactly 4 digits.');
    var taken = DB.find('users', function (x) { return x.propertyCode === p.code && lc(x.username) === username; });
    if (taken) fail('That username is already taken at ' + p.code + '. Try another.');
    var salt = uid('s');
    var u = { id: uid('u'), propertyCode: p.code, teamId: team.id, username: username, name: name, jobTitle: jobTitle,
      role: 'member', status: 'pending', pinHash: pinHash(salt, username, pin), salt: salt, failed: 0, lockedUntil: '',
      avatarColor: AVATAR_COLORS[Math.floor(Math.random() * AVATAR_COLORS.length)], createdAt: nowISO(), approvedBy: '', approvedAt: '' };
    DB.insert('users', u);
    DB.insert('activity', { id: uid('a'), teamId: team.id, userId: u.id, type: 'signup', refId: u.id,
      text: 'asked to join ' + team.name, targets: headsOf(DB, team.id), createdAt: nowISO() });
    return { status: 'pending', team: team.name, property: p.code };
  },

  login: function (DB, r) {
    var code = str(r.propertyCode).toUpperCase(), username = lc(r.username), pin = str(r.pin), u;
    if (code === 'ADMIN') {
      // the main admin signs in with the code ADMIN, not tied to any one property
      u = DB.find('users', function (x) { return x.role === 'admin' && lc(x.username) === username; });
    } else {
      var p = findProperty(DB, code);
      if (!p) fail('Unknown property code.');
      u = DB.find('users', function (x) { return x.propertyCode === p.code && lc(x.username) === username; });
      // cluster colleagues can sign in with the code of any property where they belong to a team
      if (!u) u = DB.find('users', function (x) { return lc(x.username) === username && userTeams(x).some(function (id) { var t = DB.get('teams', id); return t && t.propertyCode === p.code; }); });
      // the main admin may also use any property code
      if (!u) u = DB.find('users', function (x) { return x.role === 'admin' && lc(x.username) === username; });
    }
    if (!u) fail('Username or PIN is incorrect.');
    if (u.lockedUntil && new Date(u.lockedUntil) > new Date()) fail('Too many wrong PINs. Try again after 15 minutes, or ask your department head to reset your PIN.');
    if (pinHash(u.salt, u.username, pin) !== u.pinHash) {
      var f = (Number(u.failed) || 0) + 1;
      DB.update('users', u.id, { failed: f, lockedUntil: f >= 5 ? new Date(Date.now() + 15 * 60000).toISOString() : '' });
      fail(f >= 5 ? 'Too many wrong PINs. Your account is locked for 15 minutes.' : 'Username or PIN is incorrect.');
    }
    if (u.status === 'pending') fail('PENDING');
    if (u.status === 'disabled') fail('Your account has been turned off. Contact your department head.');
    DB.update('users', u.id, { failed: 0, lockedUntil: '' });
    var token = makeToken();
    DB.insert('sessions', { id: token, userId: u.id, createdAt: nowISO(), lastSeen: nowISO() });
    return { token: token, user: publicUser(u), photo: u.photo || '', data: ACTIONS.sync(DB, { token: token }) };
  },

  logout: function (DB, r) {
    if (r.token && DB.get('sessions', r.token)) DB.remove('sessions', r.token);
    return { ok: true };
  },

  /* ---------- everything the signed-in person can see ---------- */
  sync: function (DB, r) {
    var u = auth(DB, r.token), admin = isAdmin(u), mine = userTeams(u);
    var projects = DB.all('projects').filter(function (p) { return canSeeProject(u, p); });
    var pIds = {}, tset = {};
    mine.forEach(function (t) { tset[t] = 1; });
    projects.forEach(function (p) { pIds[p.id] = 1; projTeams(p).forEach(function (t) { tset[t] = 1; }); });
    var ho = HO[u.id] || { p: {}, t: {} };
    var tasks = DB.all('tasks').filter(function (t) { return admin || ho.t[t.id] || (t.parentId && ho.t[t.parentId]) || (t.projectId ? pIds[t.projectId] : mine.indexOf(t.teamId) >= 0); });
    var tIds = {}; tasks.forEach(function (t) { tIds[t.id] = 1; });
    var hoPeople = {}; DB.all('handovers').forEach(function (h) { if (h.fromId === u.id) hoPeople[h.toId] = 1; if (h.toId === u.id) hoPeople[h.fromId] = 1; });
    var users = DB.all('users').filter(function (x) {
      if (admin || hoPeople[x.id]) return true;
      var xt = userTeams(x);
      if (!xt.some(function (t) { return tset[t]; })) return false;
      if (x.status === 'active') return true;
      return u.role === 'head' && xt.some(function (t) { return mine.indexOf(t) >= 0; });
    }).map(publicUser);
    var activity = DB.all('activity').filter(function (a) {
      return admin || mine.indexOf(a.teamId) >= 0 || tIds[a.refId] || (a.targets || []).indexOf(u.id) >= 0;
    }).sort(function (a, b) { return a.createdAt < b.createdAt ? 1 : -1; }).slice(0, 250);
    return {
      me: publicUser(u),
      properties: DB.all('properties').map(publicProperty),
      teams: DB.all('teams'), users: users,
      projects: projects.map(function (p) { return projectFor_(u, p); }), tasks: tasks,
      features: { campaign: 1 },
      comments: DB.all('comments').filter(function (c) { return tIds[c.taskId]; }),
      handovers: DB.all('handovers').filter(function (h) { return admin || h.fromId === u.id || h.toId === u.id || (u.role === 'head' && mine.indexOf(h.teamId) >= 0); }),
      activity: activity,
      admin: admin ? adminInfo(DB) : null,
      app: appSettings(DB),
      calendar: (function () { var f = calFeed_(DB, u); return f ? calOut_(f) : null; })(),
      meetings: DB.all('meetings').filter(function (m) { return (m.by === u.id || listOf(m.people).indexOf(u.id) >= 0) && Date.parse(m.end || m.start) > Date.now() - 2 * 86400000; }),
      serverTime: nowISO()
    };
  },

  /* ---------- projects ---------- */
  saveCampaign: function (DB, r) {
    var u = auth(DB, r.token), p = DB.get('projects', str(r.projectId));
    if (!p || !canSeeProject(u, p)) fail('That project no longer exists.');
    if (!canManageProject(u, p)) fail('Only this project’s managers can change its campaign and budget.');
    var old = objOf_(p.campaign), now = nowISO(), f = { updatedAt: now };
    if (r.campaign !== undefined) f.campaign = cleanCampaign_(r.campaign);
    if (r.budget !== undefined) f.budget = cleanBudget_(r.budget);
    // moving the key date can carry every unfinished due date with it
    var days = truthy(r.shift) && isDay_(old.start) && f.campaign && f.campaign.start ? Math.round((dayMs_(f.campaign.start) - dayMs_(old.start)) / 86400000) : 0;
    var move = function (d) { return new Date(dayMs_(d) + days * 86400000).toISOString().slice(0, 10); };
    if (days && isDay_(p.due)) f.due = move(p.due);
    DB.update('projects', p.id, f);
    if (days) DB.all('tasks').filter(function (t) { return t.projectId === p.id && isDay_(t.due) && !t.completedAt; })
      .forEach(function (t) { DB.update('tasks', t.id, { due: move(t.due), updatedAt: now }); });
    return DB.get('projects', p.id);
  },

  saveProject: function (DB, r) {
    var u = auth(DB, r.token), p = r.project || {};
    var fields = { name: str(p.name, 80), color: str(p.color, 20) || 'blue', icon: str(p.icon, 8), description: str(p.description, 2000),
      ownerId: str(p.ownerId), status: PROJECT_STATUSES.indexOf(p.status) >= 0 ? p.status : 'on_track', due: str(p.due, 10),
      archived: truthy(p.archived), updatedAt: nowISO() };
    if (!fields.name) fail('Give the project a name.');
    // Only the main admin can share with any property; everyone else only with properties they belong to
    // (a share that is already on the project is kept).
    var myProps = userTeams(u).map(function (id) { return (DB.get('teams', id) || {}).propertyCode; });
    var shares = function (home, before) {
      var seen = {};
      return (Array.isArray(p.shareTeams) ? p.shareTeams : []).filter(function (id) {
        var t = id && DB.get('teams', id);
        if (!t || id === home || seen[id]) return false;
        if (!isAdmin(u) && myProps.indexOf(t.propertyCode) < 0 && (before || []).indexOf(id) < 0) return false;
        seen[id] = 1; return true;
      });
    };
    var people = function (list) { return listOf(list).filter(function (id, i, a) { return a.indexOf(id) === i && DB.get('users', id); }); };
    if (p.access !== undefined) fields.access = p.access === 'private' ? 'private' : 'team';
    if (p.members !== undefined) fields.members = people(p.members);
    if (p.managers !== undefined) fields.managers = people(p.managers);
    var existing = p.id ? DB.get('projects', p.id) : null;
    if (existing) {
      if (!canSeeProject(u, existing)) fail('That project no longer exists.');
      if (!canManageProject(u, existing)) fail('Only this project’s managers or a department head can change it.');
      if (p.shareTeams !== undefined) fields.shareTeams = shares(existing.teamId, existing.shareTeams);
      DB.update('projects', existing.id, fields);
      return DB.get('projects', existing.id);
    }
    var teamId = p.teamId && canSeeTeam(u, p.teamId) ? p.teamId : u.teamId;
    if (!DB.get('teams', teamId)) fail('Choose a team for this project.');
    fields.shareTeams = shares(teamId);
    var obj = Object.assign({ id: cleanId(p.id, 'p'), teamId: teamId, createdBy: u.id, createdAt: nowISO(), stages: [], access: 'team', members: [], managers: [] }, fields);
    if (!obj.ownerId) obj.ownerId = u.id;
    DB.insert('projects', obj);
    log(DB, u, teamId, 'project', obj.id, 'created the project ' + obj.name, []);
    return obj;
  },

  /* Start a new project from an existing one (a template): same stages, tasks and subtasks,
     due dates moved so the earliest one falls on the chosen start date; nothing is marked done. */
  duplicateProject: function (DB, r) {
    var u = auth(DB, r.token), src = DB.get('projects', str(r.projectId));
    if (!src || !canSeeProject(u, src)) fail('That project no longer exists.');
    var name = str(r.name, 80); if (!name) fail('Give the project a name.');
    var teamId = r.teamId && canSeeTeam(u, r.teamId) && DB.get('teams', r.teamId) ? r.teamId : (canSeeTeam(u, src.teamId) ? src.teamId : u.teamId);
    var now = nowISO(), tasks = DB.all('tasks').filter(function (t) { return t.projectId === src.id; });
    var dues = tasks.map(function (t) { return t.due; }).filter(Boolean).sort();
    var dayMs = 86400000, toMs = function (d) { return Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)); };
    var start = /^\d{4}-\d{2}-\d{2}$/.test(str(r.start)) ? str(r.start) : '';
    var shift = start && dues.length ? Math.round((toMs(start) - toMs(dues[0])) / dayMs) : 0;
    var move = function (d) { if (!d || !shift) return d || ''; var x = new Date(toMs(d) + shift * dayMs); return x.toISOString().slice(0, 10); };
    var people = DB.all('users').filter(function (x) { return x.status === 'active' && userTeams(x).indexOf(teamId) >= 0; }).map(function (x) { return x.id; });
    var keep = function (list) { return listOf(list).filter(function (id) { return people.indexOf(id) >= 0; }); };
    var proj = { id: uid('p'), teamId: teamId, name: name, color: src.color || 'blue', icon: src.icon || '', description: /^template\b/i.test(src.name) ? '' : (src.description || ''), ownerId: u.id,
      status: 'on_track', due: move(src.due), createdBy: u.id, createdAt: now, updatedAt: now, archived: false, stages: src.stages || [],
      shareTeams: teamId === src.teamId ? (src.shareTeams || []) : [], access: 'team', members: [], managers: [] };
    var camp = objOf_(src.campaign), bud = objOf_(src.budget);
    if (camp.on) proj.campaign = { on: true, theme: camp.theme, start: '', tagline: camp.tagline || '', cover: camp.cover || '' };
    if (camp.on && canManageProject(u, src)) proj.budget = { total: bud.total || 0, lines: (bud.lines || []).map(function (l) { return { id: l.id, stage: l.stage, name: l.name, planned: l.planned, committed: 0, actual: 0 }; }) };
    DB.insert('projects', proj);
    var ids = {}; tasks.forEach(function (t) { ids[t.id] = uid('t'); });
    tasks.sort(function (a, b) { return (a.parentId ? 1 : 0) - (b.parentId ? 1 : 0); }).forEach(function (t) {
      DB.insert('tasks', { id: ids[t.id], teamId: teamId, projectId: proj.id, parentId: t.parentId ? (ids[t.parentId] || '') : '', title: t.title, notes: t.notes || '',
        status: t.status, priority: t.priority || 'none', assignees: keep(t.assignees), due: move(t.due), createdBy: u.id, createdAt: now, updatedAt: now,
        completedAt: '', order: t.order, attachments: [], repeat: t.repeat || '', nextId: '', repeatOn: t.repeatOn || '', subStages: t.subStages || [] });
    });
    log(DB, u, teamId, 'project', proj.id, 'created the project ' + proj.name + ' from ' + src.name, []);
    return { project: proj, tasks: tasks.length };
  },

  deleteProject: function (DB, r) {
    var u = auth(DB, r.token), p = DB.get('projects', r.id);
    if (!p) return { ok: true };
    if (!canSeeProject(u, p)) fail('That project no longer exists.');
    if (!canManageProject(u, p)) fail('Only this project’s managers or a department head can delete it.');
    DB.all('tasks').filter(function (t) { return t.projectId === p.id; }).forEach(function (t) {
      DB.all('comments').filter(function (c) { return c.taskId === t.id; }).forEach(function (c) { DB.remove('comments', c.id); });
      DB.remove('tasks', t.id);
    });
    DB.remove('projects', p.id);
    log(DB, u, p.teamId, 'project', '', 'deleted the project ' + p.name, []);
    return { ok: true };
  },

  /* ---------- tasks & subtasks ---------- */
  saveTask: function (DB, r) {
    var u = auth(DB, r.token), t = r.task || {};
    var existing = t.id ? DB.get('tasks', t.id) : null;
    if (existing) { if (!canSeeTask(DB, u, existing)) fail('That task no longer exists.'); existing = JSON.parse(JSON.stringify(existing)); }
    var base = existing || {};
    // a subtask can be turned into a main task: parentId set to '' moves it up into the parent's project
    var promote = !!(existing && existing.parentId && t.parentId === '');
    var oldParent = promote ? DB.get('tasks', existing.parentId) : null;
    if (promote) { base = JSON.parse(JSON.stringify(base)); base.parentId = ''; if (t.projectId === undefined) t.projectId = oldParent ? oldParent.projectId || '' : base.projectId; }
    var projectId = t.projectId !== undefined ? str(t.projectId) : base.projectId;
    var project = projectId ? DB.get('projects', projectId) : null;
    if (projectId && (!project || !canSeeProject(u, project))) fail('Choose a project you belong to.');
    var parent = !promote && (t.parentId || base.parentId) ? DB.get('tasks', t.parentId || base.parentId) : null;
    var teamId = project ? project.teamId : (parent ? parent.teamId : (existing ? existing.teamId : u.teamId));
    if (!project && !parent && !existing && t.teamId && canSeeTeam(u, t.teamId)) teamId = t.teamId;
    if (project ? !canSeeProject(u, project) : parent ? !canSeeTask(DB, u, parent) : !canSeeTeam(u, teamId)) fail('You can’t add tasks to that team.');
    var team = project ? projectPeople(DB, project) : DB.all('users').filter(function (x) { return x.status === 'active' && userTeams(x).indexOf(teamId) >= 0; }).map(function (x) { return x.id; });
    var stageList = parent ? stagesOf({ stages: parent.subStages }) : stagesOf(project);
    var stageIds = stageList.map(function (s) { return s.id; }), doneCol = hasDoneStage(stageList);
    var admins = DB.all('users').filter(function (x) { return x.role === 'admin'; }).map(function (x) { return x.id; });

    var f = {};
    if (t.title !== undefined) f.title = str(t.title, 300);
    if (t.notes !== undefined) f.notes = str(t.notes, 10000);
    if (t.status !== undefined) f.status = stageIds.indexOf(t.status) >= 0 ? t.status : stageIds[0];
    if (t.priority !== undefined) f.priority = PRIORITIES.indexOf(t.priority) >= 0 ? t.priority : 'none';
    if (t.due !== undefined) f.due = str(t.due, 10);
    if (t.repeat !== undefined) f.repeat = REPEATS.indexOf(t.repeat) >= 0 ? t.repeat : '';
    if (t.repeatOn !== undefined) f.repeatOn = /^(last|[0-9,]{1,20})$/.test(String(t.repeatOn)) ? String(t.repeatOn) : '';
    if (t.order !== undefined) f.order = Number(t.order) || 0;
    if (t.projectId !== undefined) f.projectId = projectId || '';
    if (t.assignees !== undefined) f.assignees = (t.assignees || []).filter(function (id) { return team.indexOf(id) >= 0 || admins.indexOf(id) >= 0; });
    if (promote) { f.parentId = ''; f.projectId = projectId || ''; if (f.status === undefined) f.status = stageIds[0]; }
    f.teamId = teamId; f.updatedAt = nowISO();
    if (doneCol) { if (f.status) f.completedAt = f.status === 'done' ? (base.status === 'done' ? base.completedAt : nowISO()) : ''; }
    else if (t.done !== undefined) f.completedAt = t.done ? (base.completedAt || nowISO()) : '';
    var wasDone = existing ? taskDoneIn(existing, stageList) : false;

    if (existing) {
      if (f.title === '') fail('A task needs a title.');
      DB.update('tasks', existing.id, f);
      var after = DB.get('tasks', existing.id);
      var added = (f.assignees || []).filter(function (id) { return (existing.assignees || []).indexOf(id) < 0; });
      if (added.length) log(DB, u, teamId, 'assign', existing.id, 'assigned “' + after.title + '”', added);
      // tell the people on the task when someone else changes its stage, due date, priority or name
      var nowDone = taskDoneIn(after, stageList), ch = [], stName = function (id) { var x = stageList.filter(function (st) { return st.id === id; })[0]; return x ? x.name : id; };
      if (!nowDone && f.status !== undefined && f.status !== existing.status) ch.push('moved it to ' + stName(after.status));
      if (f.due !== undefined && f.due !== existing.due) ch.push(after.due ? 'changed the due date to ' + (function (d) { var m = String(d).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? Number(m[3]) + ' ' + ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][Number(m[2]) - 1] : d; })(after.due) : 'removed the due date');
      if (f.priority !== undefined && f.priority !== existing.priority && after.priority && after.priority !== 'none') ch.push('set priority to ' + after.priority);
      if (f.title && f.title !== existing.title) ch.push('renamed it from “' + existing.title + '”');
      var watchers = [after.createdBy].concat(after.assignees || []).filter(function (id) { return added.indexOf(id) < 0; });
      if (ch.length && watchers.some(function (id) { return id && id !== u.id; })) log(DB, u, teamId, 'update', existing.id, 'updated “' + after.title + '”: ' + ch.join(', '), watchers);
      if (!wasDone && nowDone) {
        log(DB, u, teamId, 'complete', existing.id, 'completed “' + after.title + '”', [after.createdBy].concat(after.assignees || []));
        if (after.repeat && !after.nextId) {
          var nid = cleanId(t.spawnId, 't');
          if (!DB.get('tasks', nid)) {
            var nx = { id: nid, teamId: after.teamId, projectId: after.projectId || '', parentId: after.parentId || '', title: after.title, notes: after.notes || '',
              status: doneCol ? stageIds[0] : after.status, priority: after.priority || 'none', assignees: after.assignees || [], due: nextDue(after.due, after.repeat, t.today, after.repeatOn), repeatOn: after.repeatOn || '', subStages: after.subStages || [],
              createdBy: after.createdBy, createdAt: nowISO(), updatedAt: nowISO(), completedAt: '', order: Date.now(), attachments: [], repeat: after.repeat, nextId: '' };
            DB.insert('tasks', nx);
            DB.all('tasks').filter(function (x) { return x.parentId === after.id; }).forEach(function (s, i) {
              DB.insert('tasks', { id: uid('t'), teamId: s.teamId, projectId: s.projectId || '', parentId: nid, title: s.title, notes: s.notes || '', status: stagesOf({ stages: after.subStages })[0].id,
                priority: s.priority || 'none', assignees: s.assignees || [], due: '', createdBy: s.createdBy, createdAt: nowISO(), updatedAt: nowISO(), completedAt: '',
                order: Date.now() + i, attachments: [], repeat: '', nextId: '' });
            });
          }
          DB.update('tasks', after.id, { nextId: nid });
          after = DB.get('tasks', after.id);
        }
      }
      return after;
    }
    if (!f.title) fail('A task needs a title.');
    var obj = Object.assign({ id: cleanId(t.id, 't'), parentId: parent ? parent.id : '', projectId: projectId || '', notes: '', status: 'todo',
      priority: 'none', assignees: [], due: '', order: Date.now(), attachments: [], completedAt: '',
      createdBy: u.id, createdAt: nowISO() }, f);
    DB.insert('tasks', obj);
    if ((obj.assignees || []).length) log(DB, u, teamId, 'assign', obj.id, 'assigned “' + obj.title + '”', obj.assignees);
    else if (!parent) log(DB, u, teamId, 'task', obj.id, 'added “' + obj.title + '”', []);
    return obj;
  },

  /* ---------- notifications: daily summary of today's and overdue tasks ---------- */
  vapidKey: function (DB, r) {
    auth(DB, r.token);
    if (typeof pushHook !== 'function') fail('Notifications work in the installed app, not in this demo.');
    return { key: pushHook('key'), scheduled: !!pushHook('scheduled') };
  },
  savePush: function (DB, r) {
    var u = auth(DB, r.token), ep = str(r.endpoint, 1000);
    if (!/^https:\/\//.test(ep)) fail('This device didn’t give a valid notification address.');
    var hour = Math.max(0, Math.min(23, Number(r.hour) || 8)), off = Math.max(-840, Math.min(840, Number(r.tzOffset) || 0));
    var ex = DB.find('pushsubs', function (x) { return x.endpoint === ep; });
    var ev = r.events === false ? 'off' : r.events === true ? 'on' : (ex && ex.events) || 'on';
    if (ex) { DB.update('pushsubs', ex.id, { userId: u.id, hour: hour, tzOffset: off, device: str(r.device, 60), events: ev }); return { key: ex.key, hour: hour, events: ev !== 'off' }; }
    var key = uid('k') + uid('k');
    DB.insert('pushsubs', { id: uid('n'), userId: u.id, endpoint: ep, key: key, hour: hour, tzOffset: off, device: str(r.device, 60), lastSent: '', createdAt: nowISO(), events: ev, pending: '', evAt: nowISO() });
    return { key: key, hour: hour, events: ev !== 'off' };
  },
  removePush: function (DB, r) {
    var u = auth(DB, r.token), ep = str(r.endpoint, 1000);
    DB.all('pushsubs').forEach(function (x) { if (x.userId === u.id && (!ep || x.endpoint === ep)) DB.remove('pushsubs', x.id); });
    return { ok: true };
  },
  /* Called by the phone when a push arrives (no sign-in token there, only the device's own key). */
  pushSummary: function (DB, r) {
    var s = r.key ? DB.find('pushsubs', function (x) { return x.key === r.key; }) : null;
    if (!s) fail('Not found.');
    var u = DB.get('users', s.userId); if (!u) fail('Not found.');
    if (s.pending !== 'daily') { var ev = eventNote_(DB, u, s, s.pending === 'event'); if (ev) return ev; }
    if (s.pending) DB.update('pushsubs', s.id, { pending: '' });
    var today = new Date(Date.now() + (Number(s.tzOffset) || 0) * 60000).toISOString().slice(0, 10);
    return dailySummary(DB, u, today, s.tzOffset);
  },
  testPush: function (DB, r) {
    var u = auth(DB, r.token);
    if (typeof pushHook !== 'function') fail('Notifications work in the installed app, not in this demo.');
    var subs = DB.all('pushsubs').filter(function (x) { return x.userId === u.id; }), sent = 0;
    subs.forEach(function (x) { DB.update('pushsubs', x.id, { pending: 'daily' }); if (pushHook('send', x)) sent++; else DB.remove('pushsubs', x.id); });
    if (!sent) fail('No device is set up for notifications yet.');
    return { sent: sent };
  },

  /* ---------- meetings made in Orbit (the people invited see them too) ---------- */
  saveMeeting: function (DB, r) {
    var u = auth(DB, r.token), m = r.meeting || {}, ex = m.id ? DB.get('meetings', m.id) : null;
    if (ex && ex.by !== u.id && !isAdmin(u)) fail('Only the person who set up this meeting can change it.');
    var st = Date.parse(m.start), en = Date.parse(m.end);
    if (!str(m.title)) fail('Give the meeting a name.');
    if (isNaN(st)) fail('Choose when the meeting starts.');
    if (isNaN(en) || en <= st) en = st + 3600000;
    var people = listOf(m.people).filter(function (id, i, a) { var x = DB.get('users', id); return a.indexOf(id) === i && x && x.status === 'active' && id !== (ex ? ex.by : u.id); });
    var link = str(m.link, 1500); if (link && !/^https?:\/\//i.test(link)) link = '';
    var f = { title: str(m.title, 150), start: new Date(st).toISOString(), end: new Date(en).toISOString(), loc: str(m.loc, 150), link: link, people: people, updatedAt: nowISO() };
    var before = ex ? listOf(ex.people) : [], added = people.filter(function (id) { return before.indexOf(id) < 0; });
    if (ex) DB.update('meetings', ex.id, f);
    else { ex = Object.assign({ id: cleanId(m.id, 'g'), teamId: u.teamId, by: u.id, createdAt: nowISO() }, f); DB.insert('meetings', ex); }
    if (added.length) log(DB, u, u.teamId, 'meeting', ex.id, 'invited you to “' + f.title + '”', added);
    return DB.get('meetings', ex.id);
  },
  deleteMeeting: function (DB, r) {
    var u = auth(DB, r.token), m = DB.get('meetings', str(r.id));
    if (!m) return { ok: true };
    if (m.by !== u.id && !isAdmin(u)) fail('Only the person who set up this meeting can delete it.');
    DB.remove('meetings', m.id);
    return { ok: true };
  },

  /* ---------- Outlook meetings from the person's iPhone ---------- */
  calLink: function (DB, r) {
    var u = auth(DB, r.token), f = calFeed_(DB, u);
    if (!f) { f = { id: uid('c'), userId: u.id, key: calKey_(), mode: 'titles', events: [], syncedAt: '', createdAt: nowISO() }; DB.insert('calfeeds', f); }
    var patch = {}, any = false;
    if (r.reset) { patch.key = calKey_(); any = true; }
    if (r.mode === 'titles' || r.mode === 'busy') { patch.mode = r.mode; any = true;
      if (r.mode === 'busy') patch.events = listOf(f.events).map(function (ev) { return { t: 'Busy', s: ev.s, e: ev.e, a: ev.a, l: '', o: '', j: ev.j, c: ev.c || '' }; }); }
    if (any) { DB.update('calfeeds', f.id, patch); f = DB.get('calfeeds', f.id); }
    return calOut_(f, true);
  },
  calUnlink: function (DB, r) {
    var u = auth(DB, r.token), f = calFeed_(DB, u);
    if (f) DB.remove('calfeeds', f.id);
    return { ok: true };
  },
  /* Called by the iPhone Shortcut (no sign-in there, only the personal key). */
  calPush: function (DB, r) {
    var key = str(r.key, 100), f = key ? DB.find('calfeeds', function (x) { return x.key === key; }) : null;
    if (!f) fail('This calendar key isn’t recognised. Copy it again from Orbit → Settings → Outlook Calendar.');
    var now = Date.now(), out = [], seen = {}, slot = {}, raw = calEvents_(r.events), diag = { n: raw.length, at: nowISO() };
    ['t', 's', 'e', 'l', 'n', 'o', 'a', 'u'].forEach(function (k) { diag[k] = raw.filter(function (x) { return x && x[k] != null && String(x[k]).trim() !== ''; }).length; });
    raw.forEach(function (x) { var ev = calClean_(x, f.mode); if (!ev) return; var k = ev.s + '|' + ev.e + '|' + ev.t; if (seen[k]) return; seen[k] = 1; slot[ev.s + '|' + ev.e] = 1; out.push(ev); });
    // the Shortcut only finds meetings that haven't ended, so keep the earlier ones from today,
    // unless the new list already has a meeting in the same slot (no doubles, e.g. an old "Busy" copy)
    listOf(f.events).forEach(function (ev) { var st = Date.parse(ev.e || ev.s); if (st < now && st > now - 86400000 && !slot[ev.s + '|' + ev.e]) { slot[ev.s + '|' + ev.e] = 1; out.push(ev); } });
    out = out.filter(function (ev) { return Date.parse(ev.e) > now - 86400000 && Date.parse(ev.s) < now + 15 * 86400000; })
      .sort(function (a, b) { return a.s < b.s ? -1 : 1; }).slice(0, 150);
    DB.update('calfeeds', f.id, { events: out, syncedAt: nowISO(), diag: JSON.stringify(diag) });
    return { ok: true, meetings: out.length };
  },

  /* ---------- handovers (someone leaving or going on leave) ---------- */
  saveHandover: function (DB, r) {
    var u = auth(DB, r.token), h = r.handover || {}, existing = h.id ? DB.get('handovers', h.id) : null;
    if (existing && existing.fromId !== u.id && !isAdmin(u)) fail('Only the person who wrote this handover can change it.');
    var to = DB.get('users', str(h.toId));
    if (!to || to.status !== 'active') fail('Choose who is covering.');
    if (to.id === (existing ? existing.fromId : u.id)) fail('Choose someone else to cover.');
    var projects = listOf(h.projects).filter(function (id, i, a) { var p = DB.get('projects', id); return a.indexOf(id) === i && p && canSeeProject(u, p); });
    var tasks = listOf(h.tasks).filter(function (id, i, a) { var t = DB.get('tasks', id); return a.indexOf(id) === i && t && canSeeTask(DB, u, t); });
    if (!projects.length && !tasks.length) fail('Pick at least one project or task to hand over.');
    var f = { toId: to.id, title: str(h.title, 120) || 'Handover', startDate: str(h.startDate, 10), endDate: str(h.endDate, 10), notes: str(h.notes, 5000),
      projects: projects, tasks: tasks, status: h.status === 'closed' ? 'closed' : 'active', updatedAt: nowISO() };
    if (existing) { if (existing.toId !== f.toId) f.ackAt = ''; DB.update('handovers', existing.id, f); return DB.get('handovers', existing.id); }
    var obj = Object.assign({ id: cleanId(h.id, 'o'), teamId: u.teamId, fromId: u.id, ackAt: '', createdAt: nowISO() }, f);
    DB.insert('handovers', obj);
    log(DB, u, u.teamId, 'handover', obj.id, 'handed over ' + projects.length + (projects.length === 1 ? ' project' : ' projects') + ' and ' + tasks.length + (tasks.length === 1 ? ' task' : ' tasks') + ' to ' + to.name, [to.id]);
    return obj;
  },
  ackHandover: function (DB, r) {
    var u = auth(DB, r.token), h = DB.get('handovers', str(r.id));
    if (!h || (h.toId !== u.id && h.fromId !== u.id && !isAdmin(u))) fail('That handover no longer exists.');
    var f = { updatedAt: nowISO() };
    if (r.close) f.status = 'closed'; else if (h.toId === u.id) f.ackAt = nowISO();
    DB.update('handovers', h.id, f);
    if (r.close) log(DB, u, h.teamId, 'handover', h.id, 'closed the handover ' + h.title, [h.toId === u.id ? h.fromId : h.toId]);
    else log(DB, u, h.teamId, 'handover', h.id, 'took over ' + h.title, [h.fromId]);
    return DB.get('handovers', h.id);
  },
  deleteHandover: function (DB, r) {
    var u = auth(DB, r.token), h = DB.get('handovers', str(r.id));
    if (!h) return { ok: true };
    if (h.fromId !== u.id && !isAdmin(u)) fail('Only the person who wrote this handover can delete it.');
    DB.remove('handovers', h.id); return { ok: true };
  },

  deleteTask: function (DB, r) {
    var u = auth(DB, r.token), t = DB.get('tasks', r.id);
    if (!t) return { ok: true };
    if (!canSeeTask(DB, u, t)) fail('That task no longer exists.');
    if (!(canManageTeam(u, t.teamId) || t.createdBy === u.id)) fail('Only the person who created this task or a department head can delete it.');
    var kill = function (id) {
      DB.all('tasks').filter(function (x) { return x.parentId === id; }).forEach(function (x) { kill(x.id); });
      DB.all('comments').filter(function (c) { return c.taskId === id; }).forEach(function (c) { DB.remove('comments', c.id); });
      DB.remove('tasks', id);
    };
    kill(t.id);
    return { ok: true };
  },

  addComment: function (DB, r) {
    var u = auth(DB, r.token), t = taskOrFail(DB, u, r.taskId), text = str(r.text, 4000);
    var files = (Array.isArray(r.files) ? r.files : []).slice(0, 10).filter(function (f) { return f && (/^https:\/\//.test(str(f.url)) || (typeof DriveApp === 'undefined' && /^data:/.test(String(f.url)))); })
      .map(function (f) { return { id: str(f.id, 40) || uid('f'), name: str(f.name, 120) || 'file', type: str(f.type, 100), size: Number(f.size) || 0, url: /^data:/.test(String(f.url)) ? String(f.url) : str(f.url, 500) }; });
    if (!text && !files.length) fail('Write a comment first.');
    if (r.id && DB.get('comments', r.id)) return DB.get('comments', r.id);
    var parent = r.parentId ? DB.get('comments', r.parentId) : null;
    if (parent && parent.parentId) parent = DB.get('comments', parent.parentId) || parent;
    var c = { id: cleanId(r.id, 'c'), teamId: t.teamId, taskId: t.id, userId: u.id, text: text, createdAt: nowISO(), parentId: parent ? parent.id : '', reactions: {}, files: files };
    DB.insert('comments', c);
    var mentioned = (Array.isArray(r.mentions) ? r.mentions : []).filter(function (id) {
      var x = DB.get('users', id); return x && x.id !== u.id && x.status === 'active' && canSeeTask(DB, x, t);
    });
    if (mentioned.length) log(DB, u, t.teamId, 'mention', t.id, 'mentioned you on “' + t.title + '”', mentioned);
    var others = function (l) { return l.filter(function (id) { return mentioned.indexOf(id) < 0; }); };
    if (parent) log(DB, u, t.teamId, 'comment', t.id, 'replied to a comment on “' + t.title + '”', others([parent.userId]));
    else log(DB, u, t.teamId, 'comment', t.id, 'commented on “' + t.title + '”', others([t.createdBy].concat(t.assignees || [])));
    return c;
  },

  /* Tap a reaction to add it; tap it again to take it back. */
  reactComment: function (DB, r) {
    var u = auth(DB, r.token), c = DB.get('comments', r.id);
    var ct = c ? DB.get('tasks', c.taskId) : null;
    if (!c || !ct || !canSeeTask(DB, u, ct)) fail('That comment no longer exists.');
    if (REACTIONS.indexOf(r.emoji) < 0) fail('Choose one of the reactions.');
    var re = c.reactions && !Array.isArray(c.reactions) ? c.reactions : {};
    var list = re[r.emoji] || [], i = list.indexOf(u.id);
    if (i >= 0) list.splice(i, 1); else list.push(u.id);
    if (list.length) re[r.emoji] = list; else delete re[r.emoji];
    DB.update('comments', c.id, { reactions: re });
    return DB.get('comments', c.id);
  },

  editComment: function (DB, r) {
    var u = auth(DB, r.token), c = DB.get('comments', r.id), text = str(r.text, 4000);
    if (!c) fail('That comment no longer exists.');
    if (c.userId !== u.id) fail('You can only edit your own comments.');
    if (!text && !listOf(c.files).length) fail('A comment can’t be empty. Delete it instead.');
    DB.update('comments', c.id, { text: text, editedAt: nowISO() });
    return DB.get('comments', c.id);
  },

  deleteComment: function (DB, r) {
    var u = auth(DB, r.token), c = DB.get('comments', r.id);
    if (!c) return { ok: true };
    if (!(c.userId === u.id || isAdmin(u))) fail('Only the person who wrote this comment or the main admin can delete it.');
    DB.all('comments').filter(function (x) { return x.parentId === c.id; }).forEach(function (x) { DB.remove('comments', x.id); });
    DB.remove('comments', c.id);
    return { ok: true };
  },

  upload: function (DB, r) {
    var u = auth(DB, r.token), t = taskOrFail(DB, u, r.taskId);
    var data = String(r.data || '');
    if (!data) fail('No file received.');
    if (data.length * 0.75 > MAX_UPLOAD_BYTES) fail('Files can be up to 10 MB.');
    var name = str(r.name, 120) || 'file';
    var saved = DB.saveFile(name, str(r.type, 100) || 'application/octet-stream', data);
    var att = { id: uid('f'), name: name, type: str(r.type, 100), size: Number(r.size) || Math.round(data.length * 0.75),
      url: saved.url, fileId: saved.fileId || '', by: u.id, at: nowISO() };
    if (r.forComment) return att;
    var list = (t.attachments || []).concat([att]);
    DB.update('tasks', t.id, { attachments: list, updatedAt: nowISO() });
    log(DB, u, t.teamId, 'file', t.id, 'attached ' + name + ' to “' + t.title + '”', [t.createdBy].concat(t.assignees || []));
    return att;
  },

  removeAttachment: function (DB, r) {
    var u = auth(DB, r.token), t = taskOrFail(DB, u, r.taskId);
    var att = (t.attachments || []).filter(function (a) { return a.id === r.attId; })[0];
    if (!att) return { ok: true };
    if (!(att.by === u.id || canManageTeam(u, t.teamId))) fail('Only the person who added this file or a department head can remove it.');
    DB.update('tasks', t.id, { attachments: (t.attachments || []).filter(function (a) { return a.id !== r.attId; }) });
    return { ok: true };
  },

  /* ---------- main admin: app settings ---------- */
  saveAppSettings: function (DB, r) {
    var u = auth(DB, r.token); if (!isAdmin(u)) fail('Only the main admin can change app settings.');
    if (r.sessionHours !== undefined) { var h = Number(r.sessionHours) || 0; if (SESSION_HOURS.indexOf(h) < 0) fail('Choose one of the listed times.'); setSetting(DB, 'sessionHours', String(h)); }
    if (r.appIcon !== undefined) { setSetting(DB, 'appIcon', cleanImage(r.appIcon)); setSetting(DB, 'appIconV', r.appIcon ? String(Date.now()) : ''); }
    return { app: appSettings(DB) };
  },
  signOutEveryone: function (DB, r) {
    var u = auth(DB, r.token); if (!isAdmin(u)) fail('Only the main admin can do that.');
    var n = 0; DB.all('sessions').forEach(function (x) { if (x.id !== r.token) { DB.remove('sessions', x.id); n++; } });
    return { signedOut: n };
  },

  /* ---------- people & approvals ---------- */
  updateUser: function (DB, r) {
    var u = auth(DB, r.token), target = DB.get('users', r.userId), patch = r.patch || {};
    if (!target) fail('That person no longer exists.');
    if (!userTeams(target).some(function (t) { return canManageTeam(u, t); })) fail('Only the main admin or this team’s department head can change this.');
    if (target.role === 'admin' && !isAdmin(u)) fail('You can’t change the main admin.');
    var f = {};
    if (patch.name !== undefined) f.name = str(patch.name, 60) || target.name;
    if (patch.jobTitle !== undefined) f.jobTitle = str(patch.jobTitle, 60);
    if (patch.photo !== undefined) { f.photo = cleanImage(patch.photo); f.photoV = String(Date.now()); }
    if (patch.role !== undefined) {
      var allowed = isAdmin(u) ? ['member', 'head', 'admin'] : ['member', 'head'];
      if (allowed.indexOf(patch.role) < 0) fail('You can’t give that role.');
      if (target.id === u.id && patch.role !== u.role) fail('You can’t change your own role.');
      f.role = patch.role;
    }
    if (patch.teamId !== undefined && patch.teamId !== target.teamId) {
      if (!isAdmin(u)) fail('Only the main admin can move people between teams.');
      var nt = DB.get('teams', patch.teamId); if (!nt) fail('Choose a team.');
      f.teamId = nt.id; f.propertyCode = nt.propertyCode;
    }
    if (patch.teamIds !== undefined) {
      var home = f.teamId || target.teamId, cur = Array.isArray(target.teamIds) ? target.teamIds : [], mineT = userTeams(u), next = [];
      (Array.isArray(patch.teamIds) ? patch.teamIds : []).forEach(function (id) {
        if (!id || id === home || next.indexOf(id) >= 0 || !DB.get('teams', id)) return;
        if (!isAdmin(u) && cur.indexOf(id) < 0 && mineT.indexOf(id) < 0) fail('You can only give access to teams you manage.');
        next.push(id);
      });
      if (!isAdmin(u)) cur.forEach(function (id) { if (next.indexOf(id) < 0 && mineT.indexOf(id) < 0) next.push(id); });
      f.teamIds = next;
    }
    if (patch.status !== undefined) {
      if (['active', 'disabled'].indexOf(patch.status) < 0) fail('Unknown status.');
      if (target.id === u.id) fail('You can’t turn off your own account.');
      f.status = patch.status;
      if (patch.status === 'active' && target.status === 'pending') { f.approvedBy = u.id; f.approvedAt = nowISO(); }
    }
    DB.update('users', target.id, f);
    if (f.status === 'active' && target.status === 'pending')
      log(DB, u, f.teamId || target.teamId, 'approved', target.id, 'approved ' + target.name + ' to join the team', [target.id]);
    if (f.status === 'disabled') DB.all('sessions').filter(function (s) { return s.userId === target.id; }).forEach(function (s) { DB.remove('sessions', s.id); });
    return publicUser(DB.get('users', target.id));
  },

  /* Main admin or a department head adds someone directly — no approval step. */
  addUser: function (DB, r) {
    var u = auth(DB, r.token), n = r.user || {};
    var team = DB.get('teams', n.teamId);
    if (!team) fail('Choose a team.');
    if (!canManageTeam(u, team.id)) fail('Only the main admin or this team’s department head can add people here.');
    var name = str(n.name, 60), username = lc(n.username), pin = str(n.pin), role = n.role || 'member';
    if (name.length < 2) fail('Enter their full name.');
    if (!/^[a-z0-9._-]{3,20}$/.test(username)) fail('Usernames are 3–20 letters, numbers, dots or dashes.');
    if (!/^\d{4}$/.test(pin)) fail('The PIN must be exactly 4 digits.');
    if ((isAdmin(u) ? ['member', 'head', 'admin'] : ['member', 'head']).indexOf(role) < 0) fail('You can’t give that role.');
    if (DB.find('users', function (x) { return x.propertyCode === team.propertyCode && lc(x.username) === username; })) fail('That username is already taken at ' + team.propertyCode + '.');
    var salt = uid('s');
    var nu = { id: uid('u'), propertyCode: team.propertyCode, teamId: team.id, username: username, name: name, jobTitle: str(n.jobTitle, 60), role: role, status: 'active',
      pinHash: pinHash(salt, username, pin), salt: salt, failed: 0, lockedUntil: '', avatarColor: AVATAR_COLORS[Math.floor(Math.random() * AVATAR_COLORS.length)],
      createdAt: nowISO(), approvedBy: u.id, approvedAt: nowISO(), photo: '', photoV: '' };
    if (n.photo) { nu.photo = cleanImage(n.photo); nu.photoV = String(Date.now()); }
    DB.insert('users', nu);
    log(DB, u, team.id, 'approved', nu.id, 'added ' + name + ' to ' + team.name, [nu.id]);
    return publicUser(nu);
  },

  /* ---------- main admin tools ---------- */
  unlockUser: function (DB, r) {
    var u = auth(DB, r.token), target = DB.get('users', r.userId);
    if (!target) fail('That person no longer exists.');
    if (!isAdmin(u) && !canManageTeam(u, target.teamId)) fail('You can’t unlock this account.');
    DB.update('users', target.id, { failed: 0, lockedUntil: '' });
    return { ok: true };
  },
  signOutUser: function (DB, r) {
    var u = auth(DB, r.token), target = DB.get('users', r.userId);
    if (!target) fail('That person no longer exists.');
    if (!isAdmin(u) && !canManageTeam(u, target.teamId)) fail('You can’t sign this person out.');
    var n = 0;
    DB.all('sessions').filter(function (s) { return s.userId === target.id && s.id !== r.token; }).forEach(function (s) { DB.remove('sessions', s.id); n++; });
    return { ok: true, count: n };
  },
  /* Repairs for data that went out of shape (deleted teams, renamed stages, removed projects). Main admin only. */
  fixData: function (DB, r) {
    var u = auth(DB, r.token); if (!isAdmin(u)) fail('Only the main admin can do this.');
    var n = 0, team = r.teamId ? DB.get('teams', r.teamId) : null;
    if (r.kind === 'orphanProjects') {
      if (!team) fail('Choose a team.');
      DB.all('projects').filter(function (p) { return !DB.get('teams', p.teamId); }).forEach(function (p) { DB.update('projects', p.id, { teamId: team.id, updatedAt: nowISO() }); n++; });
    } else if (r.kind === 'homelessUsers') {
      if (!team) fail('Choose a team.');
      DB.all('users').filter(function (x) { return !DB.get('teams', x.teamId); }).forEach(function (x) { DB.update('users', x.id, { teamId: team.id, propertyCode: team.propertyCode }); n++; });
    } else if (r.kind === 'orphanTasks') {
      DB.all('tasks').filter(function (t) { return t.projectId && !DB.get('projects', t.projectId); }).forEach(function (t) { DB.update('tasks', t.id, { projectId: '', updatedAt: nowISO() }); n++; });
      DB.all('tasks').filter(function (t) { return t.parentId && !DB.get('tasks', t.parentId); }).forEach(function (t) { DB.update('tasks', t.id, { parentId: '', updatedAt: nowISO() }); n++; });
    } else if (r.kind === 'badStatus') {
      DB.all('tasks').forEach(function (t) {
        var parent = t.parentId ? DB.get('tasks', t.parentId) : null, p = t.projectId ? DB.get('projects', t.projectId) : null;
        var list = parent ? stagesOf({ stages: parent.subStages }) : stagesOf(p), ids = list.map(function (s) { return s.id; });
        if (ids.indexOf(t.status) < 0) { DB.update('tasks', t.id, { status: ids[0], updatedAt: nowISO() }); n++; }
      });
    } else if (r.kind === 'staleSessions') {
      var cut = Date.now() - 90 * 864e5;
      DB.all('sessions').filter(function (s) { return !DB.get('users', s.userId) || new Date(s.lastSeen || s.createdAt).getTime() < cut; }).forEach(function (s) { DB.remove('sessions', s.id); n++; });
    } else fail('Unknown repair.');
    return { ok: true, count: n };
  },

  removeUser: function (DB, r) {
    var u = auth(DB, r.token), target = DB.get('users', r.userId);
    if (!target) return { ok: true };
    if (target.id === u.id) fail('You can’t remove yourself.');
    if (!canManageTeam(u, target.teamId) || (target.role === 'admin' && !isAdmin(u))) fail('You can’t remove this person.');
    DB.all('sessions').filter(function (s) { return s.userId === target.id; }).forEach(function (s) { DB.remove('sessions', s.id); });
    DB.remove('users', target.id);
    return { ok: true };
  },

  resetPin: function (DB, r) {
    var u = auth(DB, r.token), target = DB.get('users', r.userId), pin = str(r.pin);
    if (!target) fail('That person no longer exists.');
    if (!/^\d{4}$/.test(pin)) fail('The PIN must be exactly 4 digits.');
    if (target.id !== u.id && (!canManageTeam(u, target.teamId) || (target.role === 'admin' && !isAdmin(u)))) fail('You can’t reset this PIN.');
    if (target.id === u.id && pinHash(u.salt, u.username, str(r.oldPin)) !== u.pinHash) fail('Your current PIN is incorrect.');
    var salt = uid('s');
    DB.update('users', target.id, { salt: salt, pinHash: pinHash(salt, target.username, pin), failed: 0, lockedUntil: '' });
    return { ok: true };
  },

  /* Main admin or the project team's department head edits the stages (columns) of a project. Done always stays last. */
  saveStages: function (DB, r) {
    var u = auth(DB, r.token), task = r.taskId ? DB.get('tasks', r.taskId) : null;
    if (r.taskId && (!task || !canSeeTask(DB, u, task))) fail('That task no longer exists.');
    var p = task ? (task.projectId ? DB.get('projects', task.projectId) : null) : DB.get('projects', r.projectId);
    if (!task && (!p || !canSeeProject(u, p))) fail('That project no longer exists.');
    if (task) {
      if (!(task.createdBy === u.id || listOf(task.assignees).indexOf(u.id) >= 0 || (p ? canManageProject(u, p) : canManageTeam(u, task.teamId))))
        fail('Only the person who created this task, the people assigned to it or a manager can change its subtask stages.');
    } else if (!canManageProject(u, p)) fail('Only this project’s managers, a department head or the main admin can change stages.');
    var out = [], seen = {}, done = null;
    (Array.isArray(r.stages) ? r.stages : []).slice(0, 12).forEach(function (s) {
      var name = str(s && s.name, 30); if (!name) return;
      var id = /^[a-z][a-z0-9]{1,30}$/.test(String(s.id || '')) ? String(s.id) : uid('s');
      if (seen[id]) return; seen[id] = 1;
      var st = { id: id, name: name, color: str(s.color, 20) || 'gray' };
      if (id === 'done') done = st; else out.push(st);
    });
    if (!out.length) fail('Keep at least one stage before Done.');
    if (!r.noDone) out.push(done || { id: 'done', name: 'Done', color: 'green' });
    var ids = out.map(function (s) { return s.id; });
    var oldList = task ? stagesOf({ stages: task.subStages }) : stagesOf(p);
    var inScope = function (t) { return task ? t.parentId === task.id : t.projectId === p.id && !t.parentId; };
    var keepAs = r.noDone && ids.indexOf(String(r.doneAs || '')) >= 0 ? String(r.doneAs) : '';
    if (r.noDone && hasDoneStage(oldList))
      DB.all('tasks').filter(function (t) { return inScope(t) && t.status === 'done'; })   // stay completed, just leave the old Done column
        .forEach(function (t) { DB.update('tasks', t.id, { status: keepAs || ids[0], completedAt: t.completedAt || nowISO(), updatedAt: nowISO() }); });
    if (!r.noDone && !hasDoneStage(oldList))
      DB.all('tasks').filter(function (t) { return inScope(t) && t.completedAt && t.status !== 'done'; })
        .forEach(function (t) { DB.update('tasks', t.id, { status: 'done', updatedAt: nowISO() }); });
    if (task) {
      DB.all('tasks').filter(function (t) { return t.parentId === task.id && ids.indexOf(t.status) < 0; })
        .forEach(function (t) { DB.update('tasks', t.id, { status: ids[0], updatedAt: nowISO() }); });
      DB.update('tasks', task.id, { subStages: out, updatedAt: nowISO() });
      return DB.get('tasks', task.id);
    }
    DB.all('tasks').filter(function (t) { return t.projectId === p.id && !t.parentId && ids.indexOf(t.status) < 0; })
      .forEach(function (t) { DB.update('tasks', t.id, { status: ids[0], updatedAt: nowISO() }); });
    DB.update('projects', p.id, { stages: out, updatedAt: nowISO() });
    return projectFor_(u, DB.get('projects', p.id));
  },

  updateProfile: function (DB, r) {
    var u = auth(DB, r.token), p = r.profile || {}, f = {};
    if (p.name !== undefined) { f.name = str(p.name, 60); if (f.name.length < 2) fail('Enter your full name.'); }
    if (p.jobTitle !== undefined) f.jobTitle = str(p.jobTitle, 60);
    if (p.photo !== undefined) { f.photo = cleanImage(p.photo); f.photoV = String(Date.now()); }
    if (p.username !== undefined && lc(p.username) !== lc(u.username)) {
      var nu = lc(p.username);
      if (!/^[a-z0-9._-]{3,20}$/.test(nu)) fail('Usernames are 3–20 letters, numbers, dots or dashes.');
      if (DB.find('users', function (x) { return x.id !== u.id && x.propertyCode === u.propertyCode && lc(x.username) === nu; })) fail('That username is already taken at ' + u.propertyCode + '.');
      if (pinHash(u.salt, u.username, str(p.pin)) !== u.pinHash) fail('Enter your current PIN to change your username.');
      var salt = uid('s');
      f.username = nu; f.salt = salt; f.pinHash = pinHash(salt, nu, str(p.pin));
    }
    DB.update('users', u.id, f);
    return publicUser(DB.get('users', u.id));
  },

  /* Names for Google Drive links that appear in comments, notes, descriptions or handovers this person can see. */
  /* Page titles for links in comments, notes, descriptions and handovers this person can see (cards show them). */
  linkMeta: function (DB, r) {
    var u = auth(DB, r.token), urls = (r.urls || []).slice(0, 12).map(String), out = {};
    if (typeof UrlFetchApp === 'undefined' || !urls.length) return out;
    var hay = DB.all('comments').filter(function (c) { var t = DB.get('tasks', c.taskId); return t && canSeeTask(DB, u, t); }).map(function (c) { return c.text; })
      .concat(DB.all('tasks').filter(function (t) { return t.notes && canSeeTask(DB, u, t); }).map(function (t) { return t.notes; }))
      .concat(DB.all('projects').filter(function (p) { return p.description && canSeeProject(u, p); }).map(function (p) { return p.description; }))
      .concat(DB.all('handovers').map(function (h) { return h.notes || ''; })).join('\n');
    var cache = null; try { cache = CacheService.getScriptCache(); } catch (e) { }
    var dec = function (x) { return String(x).replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#0*39;|&apos;/g, "'").replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(Number(n)); }).replace(/&#x([0-9a-f]+);/gi, function (m, n) { return String.fromCharCode(parseInt(n, 16)); }).replace(/\s+/g, ' ').trim(); };
    var BAD = /^(figma|log ?in|sign ?in|instagram|facebook|linkedin|google drive|google docs|google sheets|google slides|tiktok|just a moment\.*|access denied|403 forbidden|404.*|page not found|error)$/i;
    var ask = [], askUrls = [];
    urls.forEach(function (url) {
      if (!/^https?:\/\/[^\s]+$/i.test(url) || url.length > 1500 || hay.indexOf(url) < 0) return;
      var k = 'lm_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, url)), hit = cache && cache.get(k);
      if (hit != null) { if (hit !== '-') out[url] = hit; return; }
      var id = (url.match(/(?:drive|docs)\.google\.com\/.*?(?:folders\/|\/d\/|[?&]id=)([A-Za-z0-9_-]{10,})/) || [])[1];
      if (id && typeof DriveApp !== 'undefined') {
        var nm = ''; try { nm = DriveApp.getFolderById(id).getName(); } catch (e) { try { nm = DriveApp.getFileById(id).getName(); } catch (e2) { } }
        if (cache) cache.put(k, nm || '-', 21600); if (nm) out[url] = nm; return;
      }
      ask.push({ url: url, muteHttpExceptions: true, followRedirects: true, validateHttpsCertificates: true, headers: { 'User-Agent': 'Mozilla/5.0 (compatible; OrbitLinkPreview/1.0)', 'Accept-Language': 'en' } }); askUrls.push([url, k]);
    });
    if (ask.length) {
      var res = []; try { res = UrlFetchApp.fetchAll(ask); } catch (e) { }
      res.forEach(function (resp, i) {
        var url = askUrls[i][0], k = askUrls[i][1], t = '';
        try {
          if (resp.getResponseCode() < 400) {
            var h = resp.getContentText().slice(0, 300000);
            var m = h.match(/<meta[^>]+(?:property|name)=["'](?:og:title|twitter:title)["'][^>]*content=["']([^"']+)["']/i) || h.match(/<meta[^>]+content=["']([^"']+)["'][^>]*(?:property|name)=["'](?:og:title|twitter:title)["']/i) || h.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
            t = m ? dec(m[1]).slice(0, 140) : '';
            if (BAD.test(t)) t = '';
          }
        } catch (e) { }
        if (cache) cache.put(k, t || '-', t ? 21600 : 3600); if (t) out[url] = t;
      });
    }
    return out;
  },
  linkTitles: function (DB, r) {
    var u = auth(DB, r.token), ids = (r.ids || []).slice(0, 30).map(String), out = {};
    if (typeof DriveApp === 'undefined' || !ids.length) return out;
    var hay = DB.all('comments').filter(function (c) { var t = DB.get('tasks', c.taskId); return t && canSeeTask(DB, u, t); }).map(function (c) { return c.text; })
      .concat(DB.all('tasks').filter(function (t) { return t.notes && canSeeTask(DB, u, t); }).map(function (t) { return t.notes; }))
      .concat(DB.all('projects').filter(function (p) { return p.description && canSeeProject(u, p); }).map(function (p) { return p.description; }))
      .concat(DB.all('handovers').map(function (h) { return h.notes || ''; })).join('\n');
    var cache = null; try { cache = CacheService.getScriptCache(); } catch (e) { }
    ids.forEach(function (id) {
      if (!/^[A-Za-z0-9_-]{10,}$/.test(id) || hay.indexOf(id) < 0) return;
      var hit = cache && cache.get('lt_' + id); if (hit) { out[id] = hit; return; }
      var name = '';
      try { name = DriveApp.getFolderById(id).getName(); } catch (e) { try { name = DriveApp.getFileById(id).getName(); } catch (e2) { } }
      if (name) { out[id] = name; if (cache) cache.put('lt_' + id, name, 21600); }
    });
    return out;
  },
  photos: function (DB, r) {
    var u = auth(DB, r.token), ids = r.ids || [], out = {};
    DB.all('users').forEach(function (x) {
      if (ids.indexOf(x.id) < 0) return;
      if (!(isAdmin(u) || x.teamId === u.teamId)) return;
      out[x.id] = { v: String(x.photoV || ''), data: x.photo || '' };
    });
    return out;
  },

  /* Several changes in one request, applied in order. Each change succeeds or fails on its own. */
  batch: function (DB, r) {
    auth(DB, r.token);
    return (r.ops || []).slice(0, 100).map(function (op) {
      if (!op || op.action === 'batch' || op.action === 'login' || op.action === 'signup') return { ok: false, error: 'Not allowed in a batch.' };
      op.token = r.token;
      return coreHandle(DB, op);
    });
  },

  /* ---------- properties & teams (main admin) ---------- */
  saveProperty: function (DB, r) {
    var u = auth(DB, r.token); if (!isAdmin(u)) fail('Only the main admin can add properties.');
    var code = str(r.property && r.property.code, 12).toUpperCase().replace(/[^A-Z0-9]/g, '');
    var name = str(r.property && r.property.name, 100);
    if (code.length < 3) fail('Property codes need at least 3 letters or numbers.');
    if (!name) fail('Enter the property name.');
    var look = {};
    if (r.property.color !== undefined) look.color = str(r.property.color, 20) || 'blue';
    if (r.property.logo !== undefined) look.logo = cleanImage(r.property.logo);
    if (Array.isArray(r.property.palette)) look.palette = r.property.palette.map(function (c) { return String(c || '').trim().toLowerCase(); })
      .filter(function (c, i, a) { return /^#[0-9a-f]{6}$/.test(c) && a.indexOf(c) === i; }).slice(0, 24);
    // renaming a property code: move its teams and people along with it
    var old = r.property.oldCode ? findProperty(DB, r.property.oldCode) : null;
    if (old && old.code !== code) {
      if (findProperty(DB, code)) fail('Another property already uses the code ' + code + '.');
      DB.all('teams').filter(function (t) { return t.propertyCode === old.code; }).forEach(function (t) { DB.update('teams', t.id, { propertyCode: code }); });
      DB.all('users').filter(function (x) { return x.propertyCode === old.code; }).forEach(function (x) { DB.update('users', x.id, { propertyCode: code }); });
      DB.update('properties', old.id, Object.assign({ code: code, name: name }, look));
      return publicProperty(DB.get('properties', old.id));
    }
    var ex = findProperty(DB, code);
    if (ex) { DB.update('properties', ex.id, Object.assign({ name: name }, look)); return publicProperty(DB.get('properties', ex.id)); }
    var p = Object.assign({ id: uid('h'), code: code, name: name, color: 'blue', logo: '', createdAt: nowISO() }, look);
    DB.insert('properties', p);
    return publicProperty(p);
  },

  saveTeam: function (DB, r) {
    var u = auth(DB, r.token); if (!isAdmin(u)) fail('Only the main admin can add teams.');
    var t = r.team || {}, name = str(t.name, 60);
    if (!name) fail('Enter a team name.');
    if (t.id) { DB.update('teams', t.id, { name: name, color: str(t.color, 20) || 'blue' }); return DB.get('teams', t.id); }
    var p = findProperty(DB, t.propertyCode); if (!p) fail('Choose a property.');
    var obj = { id: uid('g'), propertyCode: p.code, name: name, color: str(t.color, 20) || 'blue', createdAt: nowISO() };
    DB.insert('teams', obj);
    return obj;
  },

  /* Delete a team. Anything in it (people, projects, tasks, handovers, meetings) moves to the team the admin picks. */
  deleteTeam: function (DB, r) {
    var u = auth(DB, r.token); if (!isAdmin(u)) fail('Only the main admin can delete teams.');
    var team = DB.get('teams', str(r.id)); if (!team) return { ok: true };
    var to = r.moveTo ? DB.get('teams', str(r.moveTo)) : null;
    var people = DB.all('users').filter(function (x) { return x.teamId === team.id; });
    var busy = people.length || DB.find('projects', function (x) { return x.teamId === team.id; }) || DB.find('tasks', function (x) { return x.teamId === team.id; });
    if (r.mode === 'delete') purgeTeam_(DB, team.id, u);
    else {
      if (busy && !to) fail('Choose the team that takes over its people and projects.');
      if (to && to.id === team.id) fail('Choose a different team.');
      if (to) moveTeam_(DB, team.id, to);
    }
    DB.all('users').forEach(function (x) { var l = listOf(x.teamIds); if (l.indexOf(team.id) >= 0) DB.update('users', x.id, { teamIds: l.filter(function (id) { return id !== team.id && (!x.teamId || id !== x.teamId); }) }); });
    DB.all('projects').forEach(function (x) { var l = listOf(x.shareTeams); if (l.indexOf(team.id) >= 0) DB.update('projects', x.id, { shareTeams: l.filter(function (id) { return id !== team.id; }) }); });
    DB.remove('teams', team.id);
    return { ok: true };
  },

  /* Delete a property. Its teams and people move to the property the admin picks. */
  deleteProperty: function (DB, r) {
    var u = auth(DB, r.token); if (!isAdmin(u)) fail('Only the main admin can delete properties.');
    var p = findProperty(DB, r.code); if (!p) return { ok: true };
    var to = r.moveTo ? findProperty(DB, r.moveTo) : null;
    var teams = DB.all('teams').filter(function (t) { return t.propertyCode === p.code; }), people = DB.all('users').filter(function (x) { return x.propertyCode === p.code; });
    var used = function (t) { return DB.find('users', function (x) { return x.teamId === t.id; }) || DB.find('projects', function (x) { return x.teamId === t.id; }) || DB.find('tasks', function (x) { return x.teamId === t.id; }); };
    if (r.mode === 'delete') {
      teams.forEach(function (t) { purgeTeam_(DB, t.id, u); DB.remove('teams', t.id); });
      removeAll_(DB, 'users', DB.all('users').filter(function (x) { return x.propertyCode === p.code && x.role !== 'admin' && x.id !== u.id; }).map(function (x) { return x.id; }));
      teams = []; to = null;
    } else if (!to) {
      if (people.length || teams.some(used)) fail('Choose the property that takes over its teams and people.');
      teams.forEach(function (t) { DB.remove('teams', t.id); }); teams = [];
    }
    if (to && to.code === p.code) fail('Choose a different property.');
    if (to) {
      teams.forEach(function (t) {
        // a team with the same name already at the new property: merge into it instead of keeping two
        var twin = DB.find('teams', function (x) { return x.propertyCode === to.code && lc(x.name) === lc(t.name); });
        if (twin) { moveTeam_(DB, t.id, twin); DB.remove('teams', t.id); }
        else DB.update('teams', t.id, { propertyCode: to.code });
      });
      DB.all('users').filter(function (x) { return x.propertyCode === p.code; }).forEach(function (x) { DB.update('users', x.id, { propertyCode: to.code }); });
    }
    DB.remove('properties', p.id);
    return { ok: true };
  }
};

function coreHandle(DB, req) {
  try {
    var fn = ACTIONS[req && req.action];
    if (!fn) fail('Unknown request.');
    loadHandoverAccess(DB);
    return { ok: true, data: fn(DB, req) };
  } catch (e) {
    return { ok: false, error: String(e && e.message || e) };
  }
}

function seedAdmin(DB, cfg) {
  var p = findProperty(DB, cfg.propertyCode);
  if (!p) { p = { id: uid('h'), code: cfg.propertyCode, name: cfg.propertyName, createdAt: nowISO() }; DB.insert('properties', p); }
  var team = DB.find('teams', function (t) { return t.propertyCode === p.code && t.name === cfg.teamName; });
  if (!team) { team = { id: uid('g'), propertyCode: p.code, name: cfg.teamName, color: 'blue', createdAt: nowISO() }; DB.insert('teams', team); }
  var ex = DB.find('users', function (x) { return x.propertyCode === p.code && lc(x.username) === lc(cfg.username); });
  if (ex) return ex;
  var salt = uid('s');
  var u = { id: uid('u'), propertyCode: p.code, teamId: team.id, username: lc(cfg.username), name: cfg.name, jobTitle: cfg.jobTitle,
    role: 'admin', status: 'active', pinHash: pinHash(salt, cfg.username, cfg.pin), salt: salt, failed: 0, lockedUntil: '',
    avatarColor: 'indigo', createdAt: nowISO(), approvedBy: '', approvedAt: '' };
  DB.insert('users', u);
  return u;
}

/* Run once after pasting this version: lets Orbit read the names of Google Drive links shared in comments. */
function authorizeDrive() { DriveApp.getRootFolder().getName(); Logger.log('Drive access is ready.'); }
