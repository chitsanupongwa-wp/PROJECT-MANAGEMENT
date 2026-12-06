/**
 * Project To-Do Dashboard — Google Apps Script server
 * Data lives in the Google Sheet this script is attached to.
 * Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone
 */

var TZ = 'Asia/Bangkok';
var SESSION_SECONDS = 21600; // 6 hours idle, renewed on every call
var SESSION_MAX_MS = 24 * 3600 * 1000; // hard limit: sign in again after 24 h
function revokeSessions_(userId) { PropertiesService.getScriptProperties().setProperty('ep_' + userId, String(Date.now())); }

var T = {
  Users:    ['id','u','name','title','role','status','salt','hash','createdAt','lastLogin','photo'],
  Requests: ['id','u','name','title','salt','hash','at'],
  Projects: ['id','name','client','scope','start','finish','status','note','order','createdAt','links','weekly','photo','finance','pr'],
  Access:   ['projectId','userId'],
  Team:     ['name','role'],
  Tasks:    ['id','projectId','title','owner','due','priority','status','progress','done','doneAt','by','createdAt','note','checklist','comments'],
  Issues:   ['id','projectId','no','title','category','severity','location','owner','due','status','desc','resolution','resolvedAt','taskId','riskId','by','createdAt'],
  Risks:    ['id','projectId','no','title','category','L','I','response','plan','trigger','owner','review','status','history','createdAt'],
  Reports:  ['id','projectId','week','rev','status','summary','highlights','help','snap','by','createdBy','createdAt','submittedAt','approvedBy','approvedAt','returnReason'],
  Meetings: ['id','projectId','no','title','date','time','location','attendees','agenda','minutes','actions','status','by','createdAt'],
  Logins:   ['id','userId','u','name','at','type']
};
var KIDS = { tasks: 'Tasks', issues: 'Issues', risks: 'Risks', reports: 'Reports', meetings: 'Meetings' };
var JSONF = { checklist: 1, comments: 1, history: 1, snap: 1, actions: 1, links: 1, weekly: 1, finance: 1, pr: 1 };
var NUMF = { progress: 1, L: 1, I: 1, rev: 1, order: 1 };
var BOOLF = { done: 1 };

/* ---------- web app ---------- */
function doGet() {
  ensureSheets_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Project To-Do Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/* ---------- JSON API (for the Vercel front end) ---------- */
var API_VERSION = '2026-12-06i';
function version() { return API_VERSION; }
var API_ = { version: 1, bootstrap: 1, setupAdmin: 1, login: 1, signup: 1, logout: 1, ping: 1, getState: 1, saveProject: 1, deleteProject: 1, saveTeam: 1, removeTeamMember: 1, adminCreateUser: 1, approveRequest: 1, rejectRequest: 1, setUserTitle: 1, setUserAccess: 1, resetPassword: 1, changeMyPassword: 1, deleteUser: 1, updateMyProfile: 1, getHub: 1, saveHub: 1, listFiles: 1, uploadFile: 1, deleteFile: 1, setShareMode: 1, shareTeam: 1, unshareTeam: 1 };
function doPost(e) {
  var out;
  try {
    var body = (e && e.postData && e.postData.contents) || '{}';
    if (body.length > 22000000) throw new Error('Request too large');
    ensureSheets_();
    var req = JSON.parse(body);
    if (typeof req.fn !== 'string' || !Object.prototype.hasOwnProperty.call(API_, req.fn)) throw new Error('Unknown function');
    var args = Array.isArray(req.args) ? req.args : [];
    rateLimit_(req.fn, args[0]);
    out = { ok: true, data: this[req.fn].apply(null, args) };
  } catch (err) { out = { ok: false, error: safeErr_(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function rateLimit_(fn, tok) {
  var c = CacheService.getScriptCache(), key = 'rl_' + (typeof tok === 'string' && tok.length < 100 && fn !== 'login' ? tok : 'anon_' + fn);
  var n = Number(c.get(key) || 0) + 1; c.put(key, String(n), 60);
  if (n > (key.indexOf('rl_anon_') === 0 ? 40 : 240)) throw new Error('Too many requests — please wait a minute');
}
function safeErr_(err) {
  var m = String(err && err.message || err || 'Error');
  if (/Exception|TypeError|ReferenceError|at |line \d|script\.google|\.gs/i.test(m) && !/SESSION_EXPIRED/.test(m)) { console.error(m); return 'Server error — please try again'; }
  return m.slice(0, 300);
}
/* works both as a Sheet-bound script and as a standalone project */
var DB_CACHE_;
function db_() {
  if (DB_CACHE_) return DB_CACHE_;
  var ss = SpreadsheetApp.getActive();
  if (!ss) {
    var props = PropertiesService.getScriptProperties(), id = props.getProperty('DB_ID');
    if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
    if (!ss) { ss = SpreadsheetApp.create('PJM Database'); props.setProperty('DB_ID', ss.getId()); }
  }
  return (DB_CACHE_ = ss);
}

/* ---------- sheet helpers ---------- */
function sheet_(name) {
  var ss = db_();
  var s = ss.getSheetByName(name);
  var f = T[name];
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, s.getMaxRows(), Math.max(f.length, 1)).setNumberFormat('@');
    s.getRange(1, 1, 1, f.length).setValues([f]).setFontWeight('bold');
    s.setFrozenRows(1);
  } else if (s.getLastColumn() < f.length) {
    if (s.getMaxColumns() < f.length) s.insertColumnsAfter(s.getMaxColumns(), f.length - s.getMaxColumns());
    s.getRange(1, 1, s.getMaxRows(), f.length).setNumberFormat('@');
    s.getRange(1, 1, 1, f.length).setValues([f]).setFontWeight('bold');
  }
  return s;
}
function ensureSheets_() { Object.keys(T).forEach(sheet_); }
function dec_(k, v) {
  if (v instanceof Date) v = Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  if (JSONF[k]) { try { return v === '' ? (k === 'snap' ? null : []) : JSON.parse(v); } catch (e) { return k === 'snap' ? null : []; } }
  if (NUMF[k]) return v === '' ? 0 : Number(v);
  if (BOOLF[k]) return v === true || String(v).toLowerCase() === 'true';
  v = v === null || v === undefined ? '' : String(v);
  return /^'[=+\-@\t\r]/.test(v) ? v.slice(1) : v;
}
function enc_(k, v) {
  if (v === null || v === undefined) return '';
  var s = (JSONF[k] || typeof v === 'object') ? JSON.stringify(v) : String(v);
  if (!NUMF[k] && /^[=+\-@\t\r]/.test(s)) s = "'" + s; // block spreadsheet formula injection
  return s;
}
function read_(name) {
  var s = sheet_(name), f = T[name], n = s.getLastRow() - 1;
  if (n < 1) return [];
  var v = s.getRange(2, 1, n, f.length).getValues();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var o = {}; f.forEach(function (k, i) { o[k] = dec_(k, r[i]); }); return o;
  });
}
function write_(name, rows) {
  var s = sheet_(name), f = T[name], n = s.getLastRow() - 1;
  if (n > 0) s.getRange(2, 1, n, f.length).clearContent();
  if (rows.length) {
    var need = rows.length + 1 - s.getMaxRows();
    if (need > 0) s.insertRowsAfter(s.getMaxRows(), need);
    s.getRange(2, 1, rows.length, f.length).setNumberFormat('@')
      .setValues(rows.map(function (o) { return f.map(function (k) { return enc_(k, o[k]); }); }));
  }
}
function lock_(fn) {
  var l = LockService.getScriptLock(); l.waitLock(25000);
  try { return fn(); } finally { l.releaseLock(); }
}
function now_() { return new Date().toISOString(); }
function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }

/* ---------- passwords & sessions ---------- */
function hashV1_(pw, salt) {
  var h = salt + '|' + pw;
  for (var i = 0; i < 300; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  return h;
}
/* v2: HMAC-SHA256, 2000 rounds, server-side pepper (stored in Script Properties) */
function pepper_() {
  var pr = PropertiesService.getScriptProperties(), k = pr.getProperty('PEPPER');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('PEPPER', k); }
  return k;
}
function hash_(pw, salt) {
  var key = pepper_() + salt, h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(String(pw), key));
  for (var i = 0; i < 2000; i++) h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h + salt, key));
  return 'v2$' + h;
}
function verifyPw_(pw, user) {
  if (!user || !user.hash) return false;
  var ok = String(user.hash).indexOf('v2$') === 0 ? hash_(pw, user.salt) === user.hash : hashV1_(pw, user.salt) === user.hash;
  return ok;
}
function checkUsername_(u) {
  if (!/^[A-Za-z0-9._-]{3,30}$/.test(u || '')) throw new Error('Username must be 3–30 characters: letters, numbers, . _ -');
}
function checkPw_(pw) {
  pw = String(pw || '');
  if (pw.length < 8 || pw.length > 128 || !/[A-Za-z]/.test(pw) || !/[0-9]/.test(pw))
    throw new Error('Password must be 8+ characters with letters and numbers / รหัสผ่านต้องมี 8 ตัวขึ้นไป มีทั้งตัวอักษรและตัวเลข');
}
function taken_(u) {
  u = String(u).toLowerCase();
  return read_('Users').some(function (x) { return x.u.toLowerCase() === u; }) ||
         read_('Requests').some(function (x) { return x.u.toLowerCase() === u; });
}
function newSession_(user) {
  var t = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + t, user.id + '|' + Date.now(), SESSION_SECONDS);
  return t;
}
function me_(token) {
  if (typeof token !== 'string' || token.length > 100) throw new Error('SESSION_EXPIRED');
  var c = CacheService.getScriptCache(), v = c.get('tok_' + token);
  if (!v) throw new Error('SESSION_EXPIRED');
  var id = v.split('|')[0], born = Number(v.split('|')[1] || 0);
  if (born && Date.now() - born > SESSION_MAX_MS) { c.remove('tok_' + token); throw new Error('SESSION_EXPIRED'); }
  var ep = Number(PropertiesService.getScriptProperties().getProperty('ep_' + id) || 0);
  if (ep && (!born || born < ep)) { c.remove('tok_' + token); throw new Error('SESSION_EXPIRED'); }
  var u = read_('Users').filter(function (x) { return x.id === id && x.status !== 'inactive'; })[0];
  if (!u) throw new Error('SESSION_EXPIRED');
  c.put('tok_' + token, v, SESSION_SECONDS);
  return u;
}
function adminOnly_(u) { if (u.role !== 'admin') throw new Error('Only the Project Manager can do this'); }
function pub_(u) { return { id: u.id, u: u.u, name: u.name, title: u.title, role: u.role }; }

/* ---------- public calls ---------- */
function bootstrap() { ensureSheets_(); return { needsSetup: read_('Users').length === 0 }; }

function setupAdmin(u, name, pw) {
  return lock_(function () {
    if (read_('Users').length) throw new Error('Setup is already done — please sign in');
    checkUsername_(u); checkPw_(pw);
    var salt = uid_() + uid_();
    var user = { id: uid_(), u: u, name: name || u, title: 'Project Manager', role: 'admin', status: 'active', salt: salt, hash: hash_(pw, salt), createdAt: now_(), lastLogin: now_() };
    write_('Users', [user]);
    var team = read_('Team'); team.push({ name: user.name, role: 'Project Manager' }); write_('Team', team);
    logLogin_(user, 'in');
    return { token: newSession_(user), state: state_(user) };
  });
}

function login(u, pw) {
  var c = CacheService.getScriptCache(), k = 'fail_' + String(u).toLowerCase(), f = Number(c.get(k) || 0);
  if (typeof u !== 'string' || typeof pw !== 'string' || u.length > 60 || pw.length > 200) throw new Error('Incorrect username or password');
  var g = Number(c.get('fail_all') || 0);
  if (f >= 8 || g >= 60) throw new Error('Too many attempts — try again in 15 minutes');
  var users = read_('Users');
  var user = users.filter(function (x) { return x.u.toLowerCase() === String(u).trim().toLowerCase(); })[0];
  if (!user || user.status === 'inactive' || !verifyPw_(pw, user)) {
    c.put('fail_all', String(g + 1), 900);
    if (user) { try { lock_(function () { logLogin_(user, 'fail'); }); } catch (e) {} }
    if (!user && read_('Requests').some(function (x) { return x.u.toLowerCase() === String(u).trim().toLowerCase(); }))
      throw new Error('This account is waiting for approval');
    c.put(k, String(f + 1), 900);
    throw new Error('Incorrect username or password');
  }
  c.remove(k);
  lock_(function () { var all = read_('Users'); all.forEach(function (x) { if (x.id === user.id) { x.lastLogin = now_(); if (String(x.hash).indexOf('v2$') !== 0) { x.salt = uid_() + uid_(); x.hash = hash_(pw, x.salt); } } }); write_('Users', all); logLogin_(user, 'in'); });
  user.lastLogin = now_();
  return { token: newSession_(user), state: state_(user) };
}

function signup(u, name, title, pw) {
  return lock_(function () {
    checkUsername_(u); checkPw_(pw);
    if (!name) throw new Error('Please enter your name');
    if (taken_(u)) throw new Error('This username is already taken or pending approval');
    var salt = uid_() + uid_();
    var r = read_('Requests');
    r.push({ id: uid_(), u: u, name: name, title: title || '', salt: salt, hash: hash_(pw, salt), at: now_() });
    write_('Requests', r);
    return true;
  });
}

function logout(token) {
  if (!token) return true;
  try { var u = me_(token); setPresence_(u.id, null); lock_(function () { logLogin_(u, 'out'); }); } catch (e) {}
  CacheService.getScriptCache().remove('tok_' + token); return true;
}

/* ---------- presence & login log ---------- */
var ONLINE_MS = 150000;
function logLogin_(u, type) {
  var L = read_('Logins'); L.push({ id: uid_(), userId: u.id, u: u.u, name: u.name, at: now_(), type: type });
  if (L.length > 500) L = L.slice(L.length - 500);
  write_('Logins', L);
}
function getPresence_() { try { return JSON.parse(CacheService.getScriptCache().get('presence') || '{}'); } catch (e) { return {}; } }
function setPresence_(id, ts) {
  var c = CacheService.getScriptCache(), m = getPresence_(), now = Date.now();
  if (ts) m[id] = ts; else delete m[id];
  Object.keys(m).forEach(function (k) { if (now - m[k] > 3600000) delete m[k]; });
  c.put('presence', JSON.stringify(m), 21600);
}
function presence_(user, users) {
  var m = getPresence_(), last = m[user.id] || 0, now = Date.now();
  if (now - last > 30000) { setPresence_(user.id, now); m[user.id] = now; }
  return users.filter(function (u) { return u.status !== 'inactive'; }).map(function (u) {
    return { u: u.u, name: u.name, title: u.title, online: !!m[u.id] && now - m[u.id] < ONLINE_MS, seen: m[u.id] ? new Date(m[u.id]).toISOString() : '', lastLogin: u.lastLogin || '' };
  });
}
function ping(token) { var u = me_(token); return { presence: presence_(u, read_('Users')), logins: u.role === 'admin' ? read_('Logins').slice(-100).reverse().map(function (l) { return { u: l.u, name: l.name, at: l.at, type: l.type }; }) : [] }; }

/* ---------- state ---------- */
function visibleIds_(user) {
  var all = read_('Projects').map(function (p) { return p.id; });
  if (user.role === 'admin') return all;
  var mine = {}; read_('Access').forEach(function (a) { if (a.userId === user.id) mine[a.projectId] = 1; });
  return all.filter(function (id) { return mine[id]; });
}
function project_(p, kids, access, users) {
  var o = JSON.parse(JSON.stringify(p));
  Object.keys(KIDS).forEach(function (k) { o[k] = kids[k].filter(function (x) { return x.projectId === p.id; }).map(function (x) { var y = JSON.parse(JSON.stringify(x)); delete y.projectId; return y; }); });
  if (!access || Array.isArray(o.finance)) delete o.finance; // financial data: Project Manager only
  if (access) {
    var byId = {}; users.forEach(function (u) { byId[u.id] = u; });
    o.access = access.filter(function (a) { return a.projectId === p.id && byId[a.userId]; }).map(function (a) { return byId[a.userId].u; });
  }
  return o;
}
function state_(user) {
  var ids = visibleIds_(user), set = {}; ids.forEach(function (i) { set[i] = 1; });
  var kids = {}; Object.keys(KIDS).forEach(function (k) { kids[k] = read_(KIDS[k]).filter(function (x) { return set[x.projectId]; }); });
  var isA = user.role === 'admin', users = read_('Users'), access = isA ? read_('Access') : null;
  var projects = read_('Projects').filter(function (p) { return set[p.id]; })
    .sort(function (a, b) { return (a.order || 0) - (b.order || 0) || String(a.createdAt).localeCompare(String(b.createdAt)); })
    .map(function (p) { return project_(p, kids, access, users); });
  return {
    me: pub_(user),
    team: read_('Team'),
    projects: projects,
    users: isA ? users.filter(function (u) { return u.status !== 'inactive'; }).map(pub_) : users.filter(function (u) { return u.status !== 'inactive'; }).map(function (u) { return { u: u.u, name: u.name, title: u.title, role: u.role }; }),
    requests: isA ? read_('Requests').map(function (r) { return { id: r.id, u: r.u, name: r.name, role: r.title, at: r.at }; }) : [],
    presence: presence_(user, users),
    logins: isA ? read_('Logins').slice(-100).reverse().map(function (l) { return { u: l.u, name: l.name, at: l.at, type: l.type }; }) : [],
    photos: photos_(users),
    serverTime: now_()
  };
}
function getState(token) { return state_(me_(token)); }


/* ---------- App Hub (launcher page) ---------- */
function hubSheet_() {
  var ss = db_(), s = ss.getSheetByName('Hub');
  if (!s) { s = ss.insertSheet('Hub'); }
  return s;
}
function hubImg_(v, max) {
  v = String(v || '');
  return /^data:image\/(png|jpeg|webp|gif);base64,[A-Za-z0-9+\/=]+$/.test(v) && v.length <= max ? v : '';
}
function getHub(token) {
  me_(token);
  var s = hubSheet_(), n = s.getLastRow();
  if (!n) return null;
  var v = s.getRange(1, 1, n, 1).getValues().map(function (r) { var x = String(r[0] || ''); return x.charAt(0) === '~' ? x.slice(1) : x; }).join('');
  if (!v) return null;
  try { return JSON.parse(v); } catch (e) { return null; }
}
function saveHub(token, o) {
  var u = me_(token); adminOnly_(u); o = o || {};
  var str = function (x, n) { return String(x == null ? '' : x).trim().slice(0, n); };
  var cats = (Array.isArray(o.cats) ? o.cats : []).map(function (c) { return str(c, 40); }).filter(String).slice(0, 40);
  var apps = (Array.isArray(o.apps) ? o.apps : []).slice(0, 100).map(function (a) {
    var url = str(a.url, 500); if (url && !/^https?:\/\//i.test(url)) url = 'https://' + url;
    return { id: str(a.id, 24) || Utilities.getUuid().slice(0, 8), name: str(a.name, 60), url: url, cat: str(a.cat, 40),
      color: /^#[0-9a-f]{6}$/i.test(a.color || '') ? a.color : '', desc: str(a.desc, 120), icon: hubImg_(a.icon, 40000) };
  }).filter(function (a) { return a.name; });
  var data = { title: str(o.title, 40) || 'App Hub', subtitle: str(o.subtitle, 80), logo: hubImg_(o.logo, 40000), hero: hubImg_(o.hero, 420000),
    cats: cats, apps: apps, updated: new Date().toISOString(), by: u.name || u.u };
  var json = JSON.stringify(data), CH = 40000, parts = [];
  for (var i = 0; i < json.length; i += CH) parts.push(['~' + json.slice(i, i + CH)]);
  if (parts.length > 120) throw new Error('Too much data to save — use smaller logos');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var s = hubSheet_(), old = s.getLastRow();
    if (s.getMaxRows() < parts.length) s.insertRowsAfter(s.getMaxRows(), parts.length - s.getMaxRows());
    s.getRange(1, 1, parts.length, 1).setNumberFormat('@').setValues(parts);
    if (old > parts.length) { var blank = []; for (var k = parts.length; k < old; k++) blank.push(['']); s.getRange(parts.length + 1, 1, blank.length, 1).setValues(blank); }
  } finally { lock.releaseLock(); }
  return data;
}

/* ---------- financial: progress payments (Owner / Subcontract) ---------- */
function finance_(f) {
  f = f && typeof f === 'object' ? f : {};
  var num = function (v, mx) { v = Number(v); return isFinite(v) ? Math.max(0, Math.min(mx || 1e13, Math.round(v * 100) / 100)) : 0; };
  var str = function (v, n) { return String(v == null ? '' : v).slice(0, n); };
  var dt = function (v) { v = String(v || ''); return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : ''; };
  var ST = { Draft: 1, Submitted: 1, Certified: 1, Paid: 1, Rejected: 1 };
  var claims = function (a) { return (Array.isArray(a) ? a : []).slice(0, 120).map(function (c) { c = c || {};
    return { id: str(c.id, 24) || uid_(), no: str(c.no, 20), date: dt(c.date), work: num(c.work), status: ST[c.status] ? c.status : 'Draft',
      certified: num(c.certified), paid: num(c.paid), paidDate: dt(c.paidDate), doc: link(c.doc), file: str(c.file, 120), note: str(c.note, 300) }; }); };
  var link = function (v) { v = String(v || ''); return /^https:\/\/[^\s"<>]+$/i.test(v) ? v.slice(0, 1000) : ''; };
  var terms = function (o) { o = o || {}; return { drive: link(o.drive), contract: num(o.contract), advancePct: num(o.advancePct, 100), retentionPct: num(o.retentionPct, 100), vatPct: num(o.vatPct == null ? 7 : o.vatPct, 100), whtPct: num(o.whtPct, 100) }; };
  var own = f.owner || {}, out = { owner: Object.assign(terms(own), { name: str(own.name, 120), claims: claims(own.claims) }), subs: [] };
  out.subs = (Array.isArray(f.subs) ? f.subs : []).slice(0, 60).map(function (x) { x = x || {};
    return Object.assign(terms(x), { id: str(x.id, 24) || uid_(), name: str(x.name, 120), trade: str(x.trade, 80), claims: claims(x.claims) }); });
  return out;
}

/* ---------- PR: purchase requests with delivery tracking ---------- */
function pr_(a, user) {
  var str = function (v, n) { return String(v == null ? '' : v).slice(0, n); };
  var num = function (v) { v = Number(v); return isFinite(v) ? Math.max(0, Math.min(1e13, Math.round(v * 100) / 100)) : 0; };
  var dt = function (v) { v = String(v || ''); return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : ''; };
  var link = function (v) { v = String(v || ''); return /^https:\/\/[^\s"<>]+$/i.test(v) ? v.slice(0, 1000) : ''; };
  var ST = { Draft: 1, Requested: 1, Approved: 1, Ordered: 1, Partial: 1, Delivered: 1, Cancelled: 1 };
  return (Array.isArray(a) ? a : []).slice(-300).map(function (x) { x = x || {};
    return { id: str(x.id, 24) || uid_(), no: str(x.no, 30), date: dt(x.date), item: str(x.item, 200), spec: str(x.spec, 300), qty: num(x.qty), unit: str(x.unit, 20),
      supplier: str(x.supplier, 120), need: dt(x.need), eta: dt(x.eta), recv: dt(x.recv), status: ST[x.status] ? x.status : 'Requested', po: str(x.po, 40), amount: num(x.amount),
      doc: link(x.doc), note: str(x.note, 300), by: str(x.by, 60) || (user.name || user.u), createdAt: str(x.createdAt, 30) || now_() };
  }).filter(function (x) { return x.item; });
}

/* ---------- Files: automatic Google Drive storage & sharing ----------
 * PJM Files/<project>/<category>/<file>. Run SETUP_DRIVE once from the editor to grant Drive access. */
var DCATS = ['Contract', 'PR', 'Shop Drawing', 'Material Approval', 'Report', 'Photo', 'Payment', 'Other'];
var MAX_UPLOAD = 15 * 1024 * 1024;
function driveRoot_() {
  var pr = PropertiesService.getScriptProperties(), id = pr.getProperty('DRIVE_ROOT');
  if (id) { try { var f0 = DriveApp.getFolderById(id); if (!f0.isTrashed()) return f0; } catch (e) {} }
  var f = DriveApp.createFolder('PJM Files'); pr.setProperty('DRIVE_ROOT', f.getId()); return f;
}
function projFolder_(p) {
  var pr = PropertiesService.getScriptProperties(), k = 'DF_' + p.id, id = pr.getProperty(k);
  if (id) { try { var f0 = DriveApp.getFolderById(id); if (!f0.isTrashed()) return f0; } catch (e) {} }
  var f = driveRoot_().createFolder(String(p.name || p.id).replace(/[\\\/:*?"<>|]/g, ' ').slice(0, 100));
  pr.setProperty(k, f.getId()); return f;
}
function catFolder_(pf, cat) { var it = pf.getFoldersByName(cat); return it.hasNext() ? it.next() : pf.createFolder(cat); }
function projAccess_(user, pid) {
  var p = read_('Projects').filter(function (x) { return x.id === pid; })[0];
  if (!p) throw new Error('Project not found');
  if (user.role !== 'admin' && visibleIds_(user).indexOf(pid) < 0) throw new Error('You do not have access to this project');
  return p;
}
function shareMode_(pid) { return PropertiesService.getScriptProperties().getProperty('DS_' + pid) || 'private'; }
function applyShare_(f, mode) {
  try { if (mode === 'link') f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); else f.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); } catch (e) {}
}
function fileOut_(f, cat) {
  return { id: f.getId(), name: f.getName(), url: f.getUrl(), size: f.getSize(), mime: f.getMimeType(), at: f.getLastUpdated().toISOString(), cat: cat, by: String(f.getDescription() || '').replace(/^Uploaded by /, '').replace(/ via PJM.*$/, '') };
}
function inProject_(f, pf) {
  var ps = f.getParents();
  while (ps.hasNext()) { var a = ps.next(); if (a.getId() === pf.getId()) return true; var gp = a.getParents(); while (gp.hasNext()) if (gp.next().getId() === pf.getId()) return true; }
  return false;
}
function listFiles(token, pid) {
  var user = me_(token), p = projAccess_(user, pid), pf = projFolder_(p), out = [];
  var fl = pf.getFiles(); while (fl.hasNext() && out.length < 500) out.push(fileOut_(fl.next(), 'Other'));
  var fo = pf.getFolders();
  while (fo.hasNext()) { var c = fo.next(), cn = c.getName(), it = c.getFiles(); while (it.hasNext() && out.length < 500) out.push(fileOut_(it.next(), cn)); }
  out.sort(function (a, b) { return b.at.localeCompare(a.at); });
  var res = { folderUrl: pf.getUrl(), mode: shareMode_(pid), files: out, cats: DCATS };
  if (user.role === 'admin') {
    res.editors = pf.getEditors().map(function (u) { return u.getEmail(); });
    res.viewers = pf.getViewers().map(function (u) { return u.getEmail(); }).filter(function (e) { return res.editors.indexOf(e) < 0; });
  }
  return res;
}
function uploadFile(token, pid, cat, name, mime, b64) {
  var user = me_(token), p = projAccess_(user, pid);
  cat = DCATS.indexOf(cat) >= 0 ? cat : 'Other';
  name = String(name || 'file').replace(/[\\\/:*?"<>|\u0000-\u001f]/g, '_').slice(0, 150) || 'file';
  if (typeof b64 !== 'string' || !/^[A-Za-z0-9+\/=]+$/.test(b64)) throw new Error('Invalid file data');
  var bytes = Utilities.base64Decode(b64);
  if (bytes.length > MAX_UPLOAD) throw new Error('File is larger than 15 MB');
  if (/\.(exe|bat|cmd|com|scr|js|vbs|ps1|msi|jar)$/i.test(name)) throw new Error('This file type is not allowed');
  var f = catFolder_(projFolder_(p), cat).createFile(Utilities.newBlob(bytes, String(mime || 'application/octet-stream').slice(0, 100), name));
  f.setDescription('Uploaded by ' + (user.name || user.u) + ' via PJM');
  applyShare_(f, shareMode_(pid));
  return fileOut_(f, cat);
}
function deleteFile(token, pid, fileId) {
  var user = me_(token), p = projAccess_(user, pid), f = DriveApp.getFileById(String(fileId));
  if (!inProject_(f, projFolder_(p))) throw new Error('File is not in this project');
  if (user.role !== 'admin' && String(f.getDescription()).indexOf('Uploaded by ' + (user.name || user.u) + ' ') !== 0) throw new Error('Only the Project Manager or the uploader can delete this file');
  f.setTrashed(true); return true;
}
function setShareMode(token, pid, mode) {
  var user = me_(token); adminOnly_(user); var p = projAccess_(user, pid);
  mode = mode === 'link' ? 'link' : 'private';
  PropertiesService.getScriptProperties().setProperty('DS_' + pid, mode);
  var pf = projFolder_(p); applyShare_(pf, mode);
  var n = 0, fo = pf.getFolders(), each = function (it) { while (it.hasNext() && n < 400) { applyShare_(it.next(), mode); n++; } };
  each(pf.getFiles()); while (fo.hasNext()) { var c = fo.next(); applyShare_(c, mode); each(c.getFiles()); }
  return listFiles(token, pid);
}
function shareTeam(token, pid, emails, role) {
  var user = me_(token); adminOnly_(user); var pf = projFolder_(projAccess_(user, pid));
  (Array.isArray(emails) ? emails : []).slice(0, 50).forEach(function (e) {
    e = String(e || '').trim().toLowerCase(); if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e)) return;
    if (role === 'edit') pf.addEditor(e); else pf.addViewer(e);
  });
  return listFiles(token, pid);
}
function unshareTeam(token, pid, email) {
  var user = me_(token); adminOnly_(user); var pf = projFolder_(projAccess_(user, pid));
  email = String(email || '').trim(); try { pf.removeEditor(email); } catch (e) {} try { pf.removeViewer(email); } catch (e) {}
  return listFiles(token, pid);
}
/* run once from the Apps Script editor to grant Drive permission */
function SETUP_DRIVE() { Logger.log('Drive folder: ' + driveRoot_().getUrl()); }

/* ---------- saving ---------- */
function saveProject(token, p, loadedAt) {
  var user = me_(token);
  return lock_(function () {
    var projects = read_('Projects'), cur = projects.filter(function (x) { return x.id === p.id; })[0];
    if (!cur) {
      adminOnly_(user);
      cur = { id: p.id || uid_(), createdAt: now_(), order: projects.length };
      projects.push(cur);
    } else if (user.role !== 'admin' && visibleIds_(user).indexOf(p.id) < 0) {
      throw new Error('You do not have access to this project');
    }
    if (user.role === 'admin') { ['name','client','scope','start','finish','status','note'].forEach(function (k) { cur[k] = p[k] || ''; }); if (p.photo !== undefined) { var ph = String(p.photo || ''); if (ph && (!/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(ph) || ph.length > 48000)) throw new Error('Project photo is too large – please choose a smaller image'); cur.photo = ph; } cur.weekly = Array.isArray(p.weekly) ? p.weekly.filter(function (w) { return w && /^\d{4}-\d{2}-\d{2}$/.test(String(w.week || '')); }).slice(-260).map(function (w) { var n = function (v) { v = Number(v); return isFinite(v) ? Math.max(0, Math.min(100, Math.round(v * 10) / 10)) : null; }; return { week: String(w.week), plan: n(w.plan), actual: n(w.actual), note: String(w.note || '').slice(0, 300) }; }) : (cur.weekly || []); cur.links = Array.isArray(p.links) ? p.links.filter(function (l) { return l && /^https?:\/\//i.test(String(l.url || '')); }).slice(0, 20).map(function (l) { return { label: String(l.label || 'Link').slice(0, 60), url: String(l.url).slice(0, 2000) }; }) : (cur.links || []); }
    if (user.role === 'admin' && p.finance !== undefined) cur.finance = finance_(p.finance);
    if (p.pr !== undefined) cur.pr = pr_(p.pr, user);
    write_('Projects', projects);
    Object.keys(KIDS).forEach(function (k) {
      var all = read_(KIDS[k]);
      var server = all.filter(function (x) { return x.projectId === cur.id; });
      var others = all.filter(function (x) { return x.projectId !== cur.id; });
      var client = (p[k] || []).map(function (x) { var y = JSON.parse(JSON.stringify(x)); y.projectId = cur.id; return y; });
      var ids = {}; client.forEach(function (x) { ids[x.id] = 1; });
      // keep items someone else added after this user loaded the page
      var keep = server.filter(function (x) { return !ids[x.id] && String(x.createdAt || '') > String(loadedAt || ''); });
      write_(KIDS[k], others.concat(client, keep));
    });
    var st = state_(user);
    return { project: st.projects.filter(function (x) { return x.id === cur.id; })[0], serverTime: st.serverTime };
  });
}
function deleteProject(token, id) {
  var user = me_(token); adminOnly_(user);
  return lock_(function () {
    write_('Projects', read_('Projects').filter(function (x) { return x.id !== id; }));
    write_('Access', read_('Access').filter(function (x) { return x.projectId !== id; }));
    Object.keys(KIDS).forEach(function (k) { write_(KIDS[k], read_(KIDS[k]).filter(function (x) { return x.projectId !== id; })); });
    return true;
  });
}
function saveTeam(token, team) {
  me_(token);
  return lock_(function () {
    var cur = read_('Team'), by = {};
    cur.forEach(function (m) { by[m.name] = m; });
    (team || []).forEach(function (m) { if (m && m.name) by[m.name] = { name: m.name, role: m.role || '' }; });
    write_('Team', Object.keys(by).map(function (k) { return by[k]; }));
    return true;
  });
}
function removeTeamMember(token, name) {
  var user = me_(token); adminOnly_(user);
  return lock_(function () { write_('Team', read_('Team').filter(function (m) { return m.name !== name; })); return true; });
}

/* ---------- users (Project Manager) ---------- */
function setAccess_(userId, projectIds) {
  var a = read_('Access').filter(function (x) { return x.userId !== userId; });
  (projectIds || []).forEach(function (pid) { a.push({ projectId: pid, userId: userId }); });
  write_('Access', a);
}
function addTeam_(name, role) {
  var t = read_('Team'), m = t.filter(function (x) { return x.name === name; })[0];
  if (m) m.role = role || m.role; else t.push({ name: name, role: role || '' });
  write_('Team', t);
}
function adminCreateUser(token, o) {
  var admin = me_(token); adminOnly_(admin);
  return lock_(function () {
    checkUsername_(o.u); checkPw_(o.pw);
    if (taken_(o.u)) throw new Error('Username already exists or is pending');
    var salt = uid_() + uid_();
    var user = { id: uid_(), u: o.u, name: o.name || o.u, title: o.title || '', role: o.role === 'admin' ? 'admin' : 'member', status: 'active', salt: salt, hash: hash_(o.pw, salt), createdAt: now_(), lastLogin: '' };
    var users = read_('Users'); users.push(user); write_('Users', users);
    if (user.role !== 'admin') setAccess_(user.id, o.projects || []);
    addTeam_(user.name, user.title);
    return pub_(user);
  });
}
function approveRequest(token, reqId, role, title) {
  var admin = me_(token); adminOnly_(admin);
  return lock_(function () {
    var reqs = read_('Requests'), r = reqs.filter(function (x) { return x.id === reqId; })[0];
    if (!r) throw new Error('Request not found');
    var user = { id: uid_(), u: r.u, name: r.name, title: title || r.title || '', role: role === 'admin' ? 'admin' : 'member', status: 'active', salt: r.salt, hash: r.hash, createdAt: now_(), lastLogin: '' };
    var users = read_('Users'); users.push(user); write_('Users', users);
    write_('Requests', reqs.filter(function (x) { return x.id !== reqId; }));
    addTeam_(user.name, user.title);
    return pub_(user);
  });
}
function rejectRequest(token, reqId) {
  var admin = me_(token); adminOnly_(admin);
  return lock_(function () { write_('Requests', read_('Requests').filter(function (x) { return x.id !== reqId; })); return true; });
}
function setUserTitle(token, userId, title) {
  var admin = me_(token); adminOnly_(admin);
  return lock_(function () {
    var users = read_('Users'), u = users.filter(function (x) { return x.id === userId; })[0];
    if (!u) throw new Error('User not found');
    u.title = title; write_('Users', users); addTeam_(u.name, title); return true;
  });
}
function setUserAccess(token, userId, projectIds) {
  var admin = me_(token); adminOnly_(admin);
  return lock_(function () { setAccess_(userId, projectIds); return true; });
}
function resetPassword(token, userId, pw) {
  var admin = me_(token); adminOnly_(admin); checkPw_(pw);
  return lock_(function () {
    var users = read_('Users'), u = users.filter(function (x) { return x.id === userId; })[0];
    if (!u) throw new Error('User not found');
    u.salt = uid_() + uid_(); u.hash = hash_(pw, u.salt); write_('Users', users); revokeSessions_(u.id); return true;
  });
}
function changeMyPassword(token, pw) {
  var me = me_(token); checkPw_(pw);
  return lock_(function () {
    var users = read_('Users'), u = users.filter(function (x) { return x.id === me.id; })[0];
    u.salt = uid_() + uid_(); u.hash = hash_(pw, u.salt); write_('Users', users); revokeSessions_(u.id);
    return { token: newSession_(u) };
  });
}
/* ---------- my profile (name + photo) ---------- */
function photos_(users) { var m = {}; users.forEach(function (u) { if (u.status !== 'inactive' && u.photo) m[u.name] = u.photo; }); return m; }
function updateMyProfile(token, o) {
  var me = me_(token); o = o || {};
  var name = String(o.name == null ? me.name : o.name).trim().slice(0, 60);
  if (!name) throw new Error('Please enter your name');
  var photo = o.photo == null ? (me.photo || '') : String(o.photo);
  if (photo && (!/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(photo) || photo.length > 45000)) throw new Error('Photo is too large or not an image');
  return lock_(function () {
    var users = read_('Users'), u = users.filter(function (x) { return x.id === me.id; })[0], old = u.name;
    if (name !== old && users.some(function (x) { return x.id !== me.id && x.name === name; })) throw new Error('This name is already used by another user');
    u.name = name; u.photo = photo; write_('Users', users);
    if (name !== old) {   // keep assignments pointing at the renamed person
      var team = read_('Team'); team.forEach(function (m) { if (m.name === old) m.name = name; }); write_('Team', team);
      ['Tasks', 'Issues', 'Risks'].forEach(function (sh) { var rows = read_(sh), ch = false; rows.forEach(function (r) { if (r.owner === old) { r.owner = name; ch = true; } }); if (ch) write_(sh, rows); });
      var ms = read_('Meetings'), mc = false;
      ms.forEach(function (m) { (m.actions || []).forEach(function (a) { if (a.owner === old) { a.owner = name; mc = true; } }); }); if (mc) write_('Meetings', ms);
    }
    return state_(u);
  });
}
function deleteUser(token, userId) {
  var admin = me_(token); adminOnly_(admin);
  if (userId === admin.id) throw new Error('You cannot delete yourself');
  return lock_(function () {
    write_('Users', read_('Users').filter(function (x) { return x.id !== userId; }));
    write_('Access', read_('Access').filter(function (x) { return x.userId !== userId; }));
    return true;
  });
}

/* ---------- EMERGENCY: run from the Apps Script editor only ----------
 * Select RESET_ADMIN_PASSWORD in the toolbar ▸ Run. Check "Execution log"
 * for your exact username, then sign in with NEW_PASSWORD and change it.  */
function RESET_ADMIN_PASSWORD() {
  var NEW_PASSWORD = 'Reset2026!';
  ensureSheets_();
  lock_(function () {
    var users = read_('Users'), admins = users.filter(function (x) { return x.role === 'admin'; });
    if (!admins.length) { Logger.log('No admin account found – open the web app to run First-time Setup.'); return; }
    var a = admins[0]; a.salt = uid_() + uid_(); a.hash = hash_(NEW_PASSWORD, a.salt); a.status = 'active';
    write_('Users', users); revokeSessions_(a.id);
    CacheService.getScriptCache().remove('fail_' + a.u.toLowerCase()); CacheService.getScriptCache().remove('fail_all');
    Logger.log('Password reset for username: "' + a.u + '"  (name: ' + a.name + ')');
    Logger.log('All usernames: ' + users.map(function (x) { return x.u + ' [' + x.role + ']'; }).join(', '));
    Logger.log('Database: ' + db_().getUrl());
  });
}
