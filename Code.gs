/**
 * Segment Chat - Google Apps Script
 * Files: Code.gs (this file) + Index.html
 *
 * Setup
 *  1. Paste this as Code.gs and add an HTML file named exactly "Index".
 *  2. Run setup() once from the editor and accept the permissions.
 *  3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *  4. After any code change: Deploy > Manage deployments > Edit > New version.
 *  5. Run createAdmin() once to create the admin account. Admins can make
 *     other users admin from the Admin panel inside the app.
 */

const SESSION_TTL = 21600;   // 6 hours (CacheService maximum)
const MAX_LEN = 1000;
const TAIL = 300;            // newest sheet rows scanned on each poll
const ONLINE_S = 20;         // a user counts as online for 20s after a poll

const ROOMS = [
  { id: 'general', name: 'General', adminOnly: false },
  { id: 'questions', name: 'Questions', adminOnly: false },
  { id: 'announcements', name: 'Announcements', adminOnly: true }
];
function room_(id) { return ROOMS.filter(function (r) { return r.id === id; })[0]; }

/* ---------- Helpers ---------- */
function k_(x) { return String(x).replace(/\s+/g, ' ').trim().toLowerCase(); }
function seg_(x) {
  const v = String(x || '').trim().toUpperCase();
  return /^[\p{L}\p{N}_-]{2,24}$/u.test(v) ? v : '';
}
function hash_(pass, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + ':' + pass, Utilities.Charset.UTF_8));
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Segment Chat')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- Storage (text-formatted columns, so "101" stays text) ---------- */
function db_() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const p = PropertiesService.getScriptProperties(), id = p.getProperty('DB_ID');
    if (id) ss = SpreadsheetApp.openById(id);
    else { ss = SpreadsheetApp.create('Segment Chat Database'); p.setProperty('DB_ID', ss.getId()); }
  }
  const sheet = function (name, head) {
    let s = ss.getSheetByName(name);
    if (!s) {
      s = ss.insertSheet(name);
      s.getRange(1, 1, s.getMaxRows(), head.length).setNumberFormat('@');
      s.appendRow(head);
      s.setFrozenRows(1);
    }
    return s;
  };
  return {
    users: sheet('ChatUsers', ['username', 'salt', 'hash', 'role', 'segment', 'created', 'status']),
    msgs: sheet('ChatMessages', ['id', 'time', 'username', 'segment', 'text', 'room', 'deleted'])
  };
}
function setup() { db_(); Logger.log('Database ready.'); }

/** Run once from the editor: creates the admin, or promotes that account and resets its password. */
function createAdmin() {
  const ADMIN_USER = 'SALEH SAAD';
  const ADMIN_PASS = '19522002';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const u = find_(ADMIN_USER), users = db_().users, salt = Utilities.getUuid();
    if (u) {
      users.getRange(u.row, 2, 1, 2).setValues([[salt, hash_(ADMIN_PASS, salt)]]);
      users.getRange(u.row, 4).setValue('admin');
      users.getRange(u.row, 7).setValue('active');
    } else {
      users.appendRow([ADMIN_USER, salt, hash_(ADMIN_PASS, salt), 'admin', '', Date.now(), 'active']);
    }
    Logger.log('Admin ready: ' + ADMIN_USER);
  } finally { lock.releaseLock(); }
}

/* ---------- Users and sessions ---------- */
function find_(name) {
  const rows = db_().users.getDataRange().getValues(), key = k_(name);
  for (let i = 1; i < rows.length; i++) {
    if (k_(rows[i][0]) === key) {
      const r = rows[i];
      return { row: i + 1, name: String(r[0]), salt: String(r[1]), hash: String(r[2]),
               role: String(r[3] || 'user'), segment: String(r[4] || ''), status: String(r[6] || 'active') };
    }
  }
  return null;
}

function open_(u) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('s:' + token, u.name, SESSION_TTL);
  return { ok: true, token: token, user: { name: u.name, role: u.role }, segment: u.segment };
}

function me_(token) {                       // role and segment always come from the sheet
  const name = token && CacheService.getScriptCache().get('s:' + token);
  const u = name && find_(name);
  if (!u) throw new Error('AUTH');
  if (u.status === 'banned') throw new Error('BANNED');
  return u;
}

function register(name, pass) {
  name = String(name || '').replace(/\s+/g, ' ').trim();
  pass = String(pass || '');
  if (name.length < 3 || name.length > 20) return { ok: false, error: 'Username must be 3–20 characters.' };
  if (pass.length < 6) return { ok: false, error: 'Password must be at least 6 characters.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (find_(name)) return { ok: false, error: 'That username is taken.' };
    const users = db_().users, salt = Utilities.getUuid();
    const role = 'user';   // admins come from createAdmin() or the Admin panel
    users.appendRow([name, salt, hash_(pass, salt), role, '', Date.now(), 'active']);
    return open_({ name: name, role: role, segment: '' });
  } finally { lock.releaseLock(); }
}

function login(name, pass) {
  const u = find_(String(name || ''));
  if (!u || hash_(String(pass || ''), u.salt) !== u.hash) return { ok: false, error: 'Wrong username or password.' };
  if (u.status === 'banned') return { ok: false, error: 'This account is banned.' };
  return open_(u);
}

function adminLogin(name, pass) {
  const r = login(name, pass);
  if (r.ok && r.user.role !== 'admin') { logout(r.token); return { ok: false, error: 'This account is not an admin.' }; }
  return r;
}

function resume(token) {
  try { const u = me_(token); return { ok: true, user: { name: u.name, role: u.role }, segment: u.segment }; }
  catch (e) { return { ok: false }; }
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('s:' + token);
  return true;
}

function join(token, segment) {
  const u = me_(token), seg = seg_(segment);
  if (!seg) return { ok: false, error: 'Segment ID: 2–24 letters, numbers, - or _' };
  db_().users.getRange(u.row, 5).setValue(seg);
  return { ok: true, segment: seg };
}

/* ---------- Messages (columns: id, time, username, segment, text, room, deleted) ---------- */
function send(token, segment, room, text) {
  const u = me_(token), admin = u.role === 'admin', r = room_(room);
  const seg = admin ? seg_(segment) : u.segment;
  text = String(text || '').trim();
  if (!r) return { ok: false, error: 'Unknown room.' };
  if (!seg) return { ok: false, error: 'Join a segment first.' };
  if (r.adminOnly && !admin) return { ok: false, error: 'Only admins can post here.' };
  if (u.status === 'muted') return { ok: false, error: 'An admin muted you.' };
  if (!text || text.length > MAX_LEN) return { ok: false, error: 'Message must be 1–' + MAX_LEN + ' characters.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const msgs = db_().msgs, id = msgs.getLastRow();               // header is row 1 => first id = 1
    msgs.appendRow([id, Date.now(), u.name, seg, text, room, '']);
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}

/** Names of the users of one segment who polled in the last ONLINE_S seconds (cached for 5s). */
function online_(seg) {
  const cache = CacheService.getScriptCache(), hit = cache.get('on:' + seg);
  if (hit) return JSON.parse(hit);
  const users = db_().users, ul = users.getLastRow();
  const ur = ul > 1 ? users.getRange(2, 1, ul - 1, 5).getValues() : [];
  const p = cache.getAll(ur.map(function (r) { return 'p:' + k_(r[0]); }));
  const names = ur.filter(function (r) { return String(r[4]) === seg && r[3] !== 'admin' && p['p:' + k_(r[0])]; })
    .map(function (r) { return String(r[0]); }).sort();
  cache.put('on:' + seg, JSON.stringify(names), 5);
  return names;
}

/** New messages of one room plus ids removed by an admin. Admins may read any segment. */
function poll(token, segment, room, after) {
  const u = me_(token), admin = u.role === 'admin';
  const seg = admin ? seg_(segment) : u.segment;
  after = Number(after) || 0;
  CacheService.getScriptCache().put('p:' + k_(u.name), '1', ONLINE_S);
  const msgs = db_().msgs, last = msgs.getLastRow(), out = [], removed = [];
  if (seg && room_(room) && last > 1) {
    const first = Math.max(2, last - TAIL + 1);
    msgs.getRange(first, 1, last - first + 1, 7).getValues().forEach(function (r) {
      if (String(r[3]) !== seg || String(r[5] || 'general') !== room) return;
      const id = Number(r[0]);
      if (String(r[6]) === 'x') removed.push(id);
      else if (id > after) out.push({ id: id, time: Number(r[1]), user: String(r[2]), text: String(r[4]) });
    });
  }
  return { ok: true, role: u.role, muted: u.status === 'muted', online: seg ? online_(seg) : [], messages: out.slice(-150), removed: removed, lastId: Math.max(0, last - 1) };
}

/* ---------- Admin: every segment in use ---------- */
function segments(token) {
  const u = me_(token);
  if (u.role !== 'admin') throw new Error('FORBIDDEN');
  const db = db_(), ul = db.users.getLastRow(), ml = db.msgs.getLastRow();
  const ur = ul > 1 ? db.users.getRange(2, 1, ul - 1, 5).getValues() : [];
  const online = CacheService.getScriptCache().getAll(ur.map(function (r) { return 'p:' + k_(r[0]); }));
  const map = {};
  const g = function (id) { return map[id] || (map[id] = { id: id, users: 0, online: 0, msgs: 0, last: 0, list: [] }); };
  ur.forEach(function (r) {
    const s = String(r[4]);
    if (!s || r[3] === 'admin') return;
    const x = g(s); x.users++;
    const on = !!online['p:' + k_(r[0])];
    if (on) x.online++;
    x.list.push({ name: String(r[0]), on: on });
  });
  if (ml > 1) db.msgs.getRange(2, 2, ml - 1, 3).getValues().forEach(function (r) {   // time, username, segment
    const s = String(r[2]);
    if (!s) return;
    const x = g(s); x.msgs++; x.last = Math.max(x.last, Number(r[0]) || 0);
  });
  return { ok: true, segments: Object.keys(map).sort().map(function (key) { return map[key]; }) };
}

/* ---------- Admin: moderation ---------- */
function admin_(token) {
  const u = me_(token);
  if (u.role !== 'admin') throw new Error('FORBIDDEN');
  return u;
}
function target_(token, name) {
  const a = admin_(token);
  if (k_(a.name) === k_(name)) throw new Error('You can’t do that to your own account.');
  const u = find_(name);
  if (!u) throw new Error('User not found.');
  return u;
}

function adminUsers(token) {
  admin_(token);
  const db = db_(), ul = db.users.getLastRow(), ml = db.msgs.getLastRow();
  const ur = ul > 1 ? db.users.getRange(2, 1, ul - 1, 7).getValues() : [];
  const online = CacheService.getScriptCache().getAll(ur.map(function (r) { return 'p:' + k_(r[0]); }));
  const count = {};
  if (ml > 1) db.msgs.getRange(2, 3, ml - 1, 1).getValues().forEach(function (r) { const k = k_(r[0]); count[k] = (count[k] || 0) + 1; });
  let on = 0;
  const users = ur.map(function (r) {
    const isOn = !!online['p:' + k_(r[0])]; if (isOn) on++;
    return { name: String(r[0]), role: String(r[3] || 'user'), segment: String(r[4]), status: String(r[6] || 'active'),
             online: isOn, msgs: count[k_(r[0])] || 0 };
  });
  return { ok: true, users: users, totals: { users: users.length, online: on, messages: Math.max(0, ml - 1) } };
}

function adminSetRole(token, name, role) {
  const u = target_(token, name);
  if (role !== 'admin' && role !== 'user') return { ok: false, error: 'Bad role.' };
  db_().users.getRange(u.row, 4).setValue(role);
  return { ok: true };
}

/** status: active | muted | banned. Takes effect on the user's next request. */
function adminSetStatus(token, name, status) {
  const u = target_(token, name);
  if (['active', 'muted', 'banned'].indexOf(status) < 0) return { ok: false, error: 'Bad status.' };
  db_().users.getRange(u.row, 7).setValue(status);
  return { ok: true };
}

function adminResetPassword(token, name, pass) {
  const u = target_(token, name);
  pass = String(pass || '');
  if (pass.length < 6) return { ok: false, error: 'Password must be at least 6 characters.' };
  const salt = Utilities.getUuid();
  db_().users.getRange(u.row, 2, 1, 2).setValues([[salt, hash_(pass, salt)]]);
  return { ok: true };
}

function adminDeleteUser(token, name) {
  const u = target_(token, name);
  db_().users.deleteRow(u.row);           // live sessions fail on their next request
  return { ok: true };
}

/** Soft delete: the text stays in the sheet as an audit trail. */
function deleteMessage(token, id) {
  admin_(token);
  id = Number(id);
  const msgs = db_().msgs;
  if (!(id >= 1) || id + 1 > msgs.getLastRow()) return { ok: false, error: 'Not found.' };
  msgs.getRange(id + 1, 7).setValue('x');
  return { ok: true };
}

function clearRoom(token, segment, room) {
  admin_(token);
  const seg = seg_(segment);
  if (!seg || !room_(room)) return { ok: false, error: 'Bad segment or room.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const msgs = db_().msgs, n = msgs.getLastRow() - 1;
    if (n < 1) return { ok: true, cleared: 0 };
    const v = msgs.getRange(2, 4, n, 4).getValues(), flags = [];       // segment, text, room, deleted
    let c = 0;
    v.forEach(function (r) {
      const hit = String(r[0]) === seg && String(r[2] || 'general') === room && r[3] !== 'x';
      if (hit) c++;
      flags.push([hit ? 'x' : r[3]]);
    });
    if (c) msgs.getRange(2, 7, n, 1).setValues(flags);
    return { ok: true, cleared: c };
  } finally { lock.releaseLock(); }
}
