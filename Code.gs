/**
 * স্কুল ম্যানেজার — Google Sheets Backend (Google Apps Script)
 *
 * সেটআপ:
 * 1. Google Sheet খুলুন: https://docs.google.com/spreadsheets/d/1HfNXO61YhUEabpDfW70YtoHFPG1tslQeaVaFitv7Srk/edit
 * 2. মেনু থেকে Extensions -> Apps Script খুলুন।
 * 3. এই পুরো কোডটি Code.gs ফাইলে পেস্ট করে Save করুন।
 * 4. উপরের ডানদিকে Deploy -> New deployment ক্লিক করুন।
 *    - Type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Deploy করে প্রাপ্ত Web App URL (https://script.google.com/macros/s/.../exec) কপি করুন।
 * 6. ওয়েব অ্যাপ খুলে প্রথমবার এই URL-টি দিন (অথবা index.html-এর API_DEFAULT-এ বসিয়ে দিন)।
 */

const SPREADSHEET_ID = '1HfNXO61YhUEabpDfW70YtoHFPG1tslQeaVaFitv7Srk';
const CHUNK_SIZE = 40000;
const SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000; // 7 দিন
const MAX_LOG_ROWS = 500;
const HASH_ROUNDS = 400;

const TABS = {
  meta: ['key', 'value'],
  users: ['id', 'username', 'name', 'role', 'active', 'salt', 'passHash', 'lastLogin', 'createdAt'],
  sessions: ['token', 'uid', 'createdAt', 'expiresAt'],
  log: ['time', 'username', 'entity', 'op', 'target'],
  students: ['id', 'sno', 'name', 'cls', 'sec', 'roll', 'gender', 'phone', 'st', 'adm', '_json'],
  staff: ['id', 'eno', 'name', 'post', 'phone', 'join', 'salary', 'st', '_json'],
  classes: ['cls', 'secs', 'monthly', 'exam', '_json'],
  pay: ['id', 'rcpt', 'sid', 'key', 'amount', 'date', 'label', '_json'],
  sal: ['id', 'tid', 'key', 'amount', 'date', '_json'],
  results: ['id', 'sid', 'exam', 'marks', '_json'],
  acc: ['id', 'type', 'cat', 'amount', 'date', 'note', '_json'],
  notices: ['id', 'title', 'date', 'pin', 'body', '_json'],
  leaves: ['id', 'tid', 'type', 'from', 'to', 'why', '_json'],
  committee: ['id', 'name', 'role', 'phone', '_json'],
  scholarships: ['id', 'sid', 'name', 'amount', 'date', '_json'],
  exams: ['order', 'name'],
  ptime: ['order', 'label'],
  att: ['key', 'data'],
  tatt: ['key', 'data'],
  routine: ['key', 'data'],
  chunks: ['ref', 'idx', 'data']
};

const ALL_DB_KEYS = [
  'meta', 'students', 'staff', 'classes', 'pay', 'sal', 'results', 'acc',
  'notices', 'leaves', 'committee', 'scholarships', 'exams', 'ptime',
  'att', 'tatt', 'routine'
];

const ARRAY_OBJ_KEYS = [
  'students', 'staff', 'classes', 'pay', 'sal', 'results', 'acc',
  'notices', 'leaves', 'committee', 'scholarships'
];

const MAP_KEYS = ['att', 'tatt', 'routine'];
const LIST_STR_KEYS = ['exams', 'ptime'];

const WRITE_PERM = {
  admin: ALL_DB_KEYS,
  office: [
    'students', 'staff', 'att', 'tatt', 'leaves', 'results', 'exams',
    'notices', 'routine', 'ptime', 'committee', 'scholarships', 'meta'
  ],
  accountant: ['pay', 'sal', 'acc', 'scholarships', 'meta'],
  teacher: ['att', 'results', 'exams', 'notices']
};

const ROLE_MENU = {
  admin: ['dash', 'stu', 'stf', 'att', 'fee', 'sch', 'res', 'acct', 'ntc', 'rou', 'rep', 'cls', 'usr', 'bak'],
  office: ['dash', 'stu', 'stf', 'att', 'sch', 'res', 'ntc', 'rou', 'rep'],
  accountant: ['dash', 'fee', 'sch', 'acct', 'rep'],
  teacher: ['dash', 'att', 'res', 'rou', 'ntc']
};

const VALID_ROLES = ['admin', 'office', 'accountant', 'teacher'];

function doGet() {
  return jsonOut({
    ok: true,
    service: 'School Manager API',
    spreadsheetId: SPREADSHEET_ID,
    time: nowStr()
  });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = String(req.a || '').trim();
    if (!action) return jsonOut({ ok: false, err: 'missing_action' });

    const lock = LockService.getScriptLock();
    const needsLock = ['setup', 'login', 'logout', 'setPass', 'saveUser', 'delUser', 'saveDb'].indexOf(action) !== -1;
    if (needsLock) lock.waitLock(25000);

    try {
      ensureAllSheets();

      if (action === 'status') {
        const users = readUsers();
        return jsonOut({ ok: true, setup: users.length === 0 });
      }

      if (action === 'setup') {
        const users = readUsers();
        if (users.length > 0) return jsonOut({ ok: false, err: 'already_setup' });
        const name = String(req.name || '').trim();
        const username = String(req.username || '').trim();
        const password = String(req.password || '');
        if (!name) return jsonOut({ ok: false, err: 'নাম লিখুন' });
        if (!/^[A-Za-z0-9_.-]{3,30}$/.test(username)) {
          return jsonOut({ ok: false, err: 'ইউজারনেম ৩-৩০ অক্ষরের ইংরেজি অক্ষর বা সংখ্যা হতে হবে' });
        }
        if (password.length < 6) {
          return jsonOut({ ok: false, err: 'পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে' });
        }
        const salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
        const passHash = hashPass(password, salt);
        const u = {
          id: 'u' + Date.now(),
          username: username,
          name: name,
          role: 'admin',
          active: true,
          salt: salt,
          passHash: passHash,
          lastLogin: nowStr(),
          createdAt: nowStr()
        };
        writeUsers([u]);
        const token = createSession(u.id);
        appendLog(u.username, 'users', 'setup', u.username);
        return jsonOut({ ok: true, token: token, user: pubUser(u), perm: ROLE_MENU[u.role] });
      }

      if (action === 'login') {
        const username = String(req.username || '').trim();
        const password = String(req.password || '');
        const failKey = 'fail_' + username.toLowerCase();
        const cache = CacheService.getScriptCache();
        const fails = parseInt(cache.get(failKey) || '0', 10);
        if (fails >= 6) return jsonOut({ ok: false, err: 'locked' });

        const users = readUsers();
        const u = users.find(x => x.username.toLowerCase() === username.toLowerCase());
        if (!u || !u.active || hashPass(password, u.salt) !== u.passHash) {
          cache.put(failKey, String(fails + 1), 600);
          return jsonOut({ ok: false, err: 'badlogin' });
        }
        cache.remove(failKey);
        u.lastLogin = nowStr();
        writeUsers(users);
        const token = createSession(u.id);
        appendLog(u.username, 'auth', 'login', u.username);
        return jsonOut({ ok: true, token: token, user: pubUser(u), perm: ROLE_MENU[u.role] });
      }

      if (action === 'logout') {
        if (req.t) deleteSession(String(req.t));
        return jsonOut({ ok: true });
      }

      // নিচের সব কাজের জন্য লগইন টোকেন জরুরি
      const auth = verifySession(String(req.t || ''));
      if (!auth) return jsonOut({ ok: false, err: 'auth' });
      const me = auth.user;

      if (action === 'ping') {
        return jsonOut({ ok: true, user: pubUser(me), perm: ROLE_MENU[me.role] });
      }

      if (action === 'setPass') {
        const oldPass = String(req.oldPass !== undefined ? req.oldPass : (req.old || ''));
        const newPass = String(req.newPass !== undefined ? req.newPass : (req.password || ''));
        if (newPass.length < 6) return jsonOut({ ok: false, err: 'নতুন পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে' });
        const users = readUsers();
        const u = users.find(x => x.id === me.id);
        if (!u || hashPass(oldPass, u.salt) !== u.passHash) {
          return jsonOut({ ok: false, err: 'বর্তমান পাসওয়ার্ড ভুল' });
        }
        u.salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
        u.passHash = hashPass(newPass, u.salt);
        writeUsers(users);
        appendLog(me.username, 'users', 'setPass', me.username);
        return jsonOut({ ok: true });
      }

      if (action === 'loadDb') {
        const db = loadAllDb();
        return jsonOut({ ok: true, db: db, updatedAt: nowStr() });
      }

      if (action === 'saveDb') {
        const data = req.data || {};
        if (typeof data !== 'object' || Array.isArray(data)) {
          return jsonOut({ ok: false, err: 'invalid_data' });
        }
        const allowed = WRITE_PERM[me.role] || [];
        const keys = Object.keys(data).filter(k => ALL_DB_KEYS.indexOf(k) !== -1);
        for (let i = 0; i < keys.length; i++) {
          if (allowed.indexOf(keys[i]) === -1) {
            return jsonOut({ ok: false, err: 'forbidden' });
          }
        }
        saveDbKeys(data, keys, me.username);
        return jsonOut({ ok: true, savedKeys: keys, updatedAt: nowStr() });
      }

      if (action === 'users') {
        if (me.role !== 'admin') return jsonOut({ ok: false, err: 'forbidden' });
        return jsonOut({ ok: true, users: readUsers().map(safeUserRow) });
      }

      if (action === 'log') {
        if (me.role !== 'admin') return jsonOut({ ok: false, err: 'forbidden' });
        return jsonOut({ ok: true, rows: readLog() });
      }

      if (action === 'saveUser') {
        if (me.role !== 'admin') return jsonOut({ ok: false, err: 'forbidden' });
        const un = String(req.username || '').trim();
        const name = String(req.name || '').trim();
        const role = String(req.role || 'teacher');
        const active = req.active !== false;
        const pass = String(req.password || '');
        if (!/^[A-Za-z0-9_.-]{3,30}$/.test(un)) {
          return jsonOut({ ok: false, err: 'ইউজারনেম ৩-৩০ অক্ষরের (ইংরেজি অক্ষর, সংখ্যা, _ . -) হতে হবে' });
        }
        if (!name) return jsonOut({ ok: false, err: 'নাম লিখুন' });
        if (VALID_ROLES.indexOf(role) === -1) return jsonOut({ ok: false, err: 'অবৈধ ভূমিকা' });

        const users = readUsers();
        const id = req.id ? String(req.id) : '';
        if (users.some(x => x.id !== id && x.username.toLowerCase() === un.toLowerCase())) {
          return jsonOut({ ok: false, err: 'এই ইউজারনেম আগেই আছে' });
        }
        let u = id ? users.find(x => x.id === id) : null;
        const isNew = !u;
        if (isNew) {
          if (pass.length < 6) return jsonOut({ ok: false, err: 'পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে' });
          u = {
            id: 'u' + Date.now() + Math.floor(Math.random() * 100),
            salt: '',
            passHash: '',
            lastLogin: '',
            createdAt: nowStr()
          };
          users.push(u);
        } else {
          if (pass && pass.length < 6) return jsonOut({ ok: false, err: 'পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে' });
          const activeAdmins = users.filter(x => x.role === 'admin' && x.active).length;
          if (u.role === 'admin' && u.active && (role !== 'admin' || !active) && activeAdmins <= 1) {
            return jsonOut({ ok: false, err: 'শেষ অ্যাডমিনকে বদলানো বা বন্ধ করা যাবে না' });
          }
        }
        u.username = un;
        u.name = name;
        u.role = role;
        u.active = active;
        if (pass) {
          u.salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
          u.passHash = hashPass(pass, u.salt);
        }
        writeUsers(users);
        appendLog(me.username, 'users', isNew ? 'add' : 'edit', un);
        return jsonOut({ ok: true, users: users.map(safeUserRow) });
      }

      if (action === 'delUser') {
        if (me.role !== 'admin') return jsonOut({ ok: false, err: 'forbidden' });
        const id = String(req.id || '');
        const users = readUsers();
        const u = users.find(x => x.id === id);
        if (!u) return jsonOut({ ok: false, err: 'ইউজার পাওয়া যায়নি' });
        const activeAdmins = users.filter(x => x.role === 'admin' && x.active).length;
        if (u.role === 'admin' && u.active && activeAdmins <= 1) {
          return jsonOut({ ok: false, err: 'শেষ অ্যাডমিনকে মুছা যাবে না' });
        }
        const next = users.filter(x => x.id !== id);
        writeUsers(next);
        deleteSessionsByUser(id);
        appendLog(me.username, 'users', 'del', u.username);
        return jsonOut({ ok: true, users: next.map(safeUserRow) });
      }

      return jsonOut({ ok: false, err: 'unknown_action' });
    } finally {
      if (needsLock) lock.releaseLock();
    }
  } catch (err) {
    return jsonOut({ ok: false, err: String(err && err.message ? err.message : err) });
  }
}

/* ==================== helpers ==================== */

function getSS() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureAllSheets() {
  const ss = getSS();
  const existing = {};
  ss.getSheets().forEach(sh => { existing[sh.getName()] = sh; });
  Object.keys(TABS).forEach(name => {
    let sh = existing[name];
    if (!sh) {
      sh = ss.insertSheet(name);
      const hdr = TABS[name];
      sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else if (sh.getLastRow() === 0) {
      const hdr = TABS[name];
      sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function nowStr() {
  return Utilities.formatDate(new Date(), 'Asia/Dhaka', 'yyyy-MM-dd HH:mm:ss');
}

function hashPass(password, salt) {
  let bytes = Utilities.newBlob(salt + ':' + password).getBytes();
  for (let i = 0; i < HASH_ROUNDS; i++) {
    bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  }
  return Utilities.base64Encode(bytes);
}

function pubUser(u) {
  return { uid: u.id, username: u.username, name: u.name, role: u.role };
}

function safeUserRow(u) {
  return {
    id: u.id,
    username: u.username,
    name: u.name,
    role: u.role,
    active: !!u.active,
    lastLogin: u.lastLogin || '',
    createdAt: u.createdAt || ''
  };
}

function safeCell(v) {
  const s = v === null || v === undefined ? '' : String(v);
  return /^[=+\-@]/.test(s) ? ("'" + s) : s;
}

function readRows(name) {
  const sh = getSS().getSheetByName(name);
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return [];
  const width = TABS[name].length;
  return sh.getRange(2, 1, lastRow - 1, width).getDisplayValues();
}

function replaceRows(name, rows) {
  const sh = getSS().getSheetByName(name);
  const width = TABS[name].length;
  const maxRows = sh.getLastRow();
  if (maxRows > 1) {
    sh.getRange(2, 1, maxRows - 1, width).clearContent();
  }
  if (rows && rows.length > 0) {
    const normalized = rows.map(r => {
      const out = new Array(width);
      for (let i = 0; i < width; i++) out[i] = r[i] === undefined || r[i] === null ? '' : String(r[i]);
      return out;
    });
    const rng = sh.getRange(2, 1, normalized.length, width);
    rng.setNumberFormat('@');
    rng.setValues(normalized);
  }
}

/* ==================== chunks (for >40KB JSON/photos) ==================== */

function readChunkMap() {
  const map = {};
  readRows('chunks').forEach(r => {
    const ref = r[0], idx = parseInt(r[1], 10) || 0, data = r[2] || '';
    if (!ref) return;
    if (!map[ref]) map[ref] = [];
    map[ref][idx] = data;
  });
  const out = {};
  Object.keys(map).forEach(ref => { out[ref] = map[ref].join(''); });
  return out;
}

function decodePayload(val, chunkMap) {
  if (!val) return '';
  if (val.indexOf('__CHUNK__:') === 0) {
    const ref = val.slice(10);
    return chunkMap[ref] || '';
  }
  return val;
}

function encodePayload(ref, str, chunkRows) {
  if (str.length <= CHUNK_SIZE) return str;
  for (let i = 0, idx = 0; i < str.length; i += CHUNK_SIZE, idx++) {
    chunkRows.push([ref, String(idx), str.slice(i, i + CHUNK_SIZE)]);
  }
  return '__CHUNK__:' + ref;
}

/* ==================== users / sessions / log ==================== */

function readUsers() {
  return readRows('users').filter(r => r[0] && r[1]).map(r => ({
    id: r[0],
    username: r[1],
    name: r[2],
    role: r[3] || 'teacher',
    active: r[4] !== 'false' && r[4] !== '0' && r[4] !== 'FALSE',
    salt: r[5],
    passHash: r[6],
    lastLogin: r[7] || '',
    createdAt: r[8] || ''
  }));
}

function writeUsers(users) {
  const rows = users.map(u => [
    u.id, u.username, safeCell(u.name), u.role, u.active ? 'true' : 'false',
    u.salt, u.passHash, u.lastLogin || '', u.createdAt || ''
  ]);
  replaceRows('users', rows);
}

function createSession(uid) {
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const now = Date.now();
  const exp = now + SESSION_TTL_MS;
  const rows = readRows('sessions').filter(r => r[0] && Number(r[3]) > now);
  rows.push([token, uid, String(now), String(exp)]);
  replaceRows('sessions', rows);
  CacheService.getScriptCache().put('tok_' + token, uid, 3600);
  return token;
}

function verifySession(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  let uid = cache.get('tok_' + token);
  if (!uid) {
    const now = Date.now();
    const row = readRows('sessions').find(r => r[0] === token && Number(r[3]) > now);
    if (!row) return null;
    uid = row[1];
    cache.put('tok_' + token, uid, 3600);
  }
  const user = readUsers().find(u => u.id === uid && u.active);
  if (!user) return null;
  return { user: user };
}

function deleteSession(token) {
  CacheService.getScriptCache().remove('tok_' + token);
  const rows = readRows('sessions').filter(r => r[0] && r[0] !== token);
  replaceRows('sessions', rows);
}

function deleteSessionsByUser(uid) {
  const cache = CacheService.getScriptCache();
  const keep = [];
  readRows('sessions').forEach(r => {
    if (r[1] === uid) {
      if (r[0]) cache.remove('tok_' + r[0]);
    } else if (r[0]) {
      keep.push(r);
    }
  });
  replaceRows('sessions', keep);
}

function appendLog(username, entity, op, target) {
  const rows = readRows('log');
  rows.unshift([nowStr(), username || '', entity || '', op || '', String(target || '')]);
  if (rows.length > MAX_LOG_ROWS) rows.length = MAX_LOG_ROWS;
  replaceRows('log', rows);
}

function readLog() {
  return readRows('log').slice(0, 200);
}

/* ==================== db read / write ==================== */

function tryParse(str, fallback) {
  try { return JSON.parse(str); } catch (x) { return fallback; }
}

function loadAllDb() {
  const chunkMap = readChunkMap();
  const db = {};

  // meta
  const meta = {};
  readRows('meta').forEach(r => {
    if (!r[0]) return;
    const raw = decodePayload(r[1], chunkMap);
    meta[r[0]] = tryParse(raw, raw);
  });
  db.meta = meta;

  // array of objects
  ARRAY_OBJ_KEYS.forEach(k => {
    const rows = readRows(k);
    const jsonCol = TABS[k].length - 1;
    const list = [];
    rows.forEach(r => {
      const raw = decodePayload(r[jsonCol], chunkMap);
      if (raw) {
        const obj = tryParse(raw, null);
        if (obj && typeof obj === 'object') list.push(obj);
      }
    });
    db[k] = list;
  });

  // string lists
  LIST_STR_KEYS.forEach(k => {
    db[k] = readRows(k).filter(r => r[1] !== '').map(r => r[1]);
  });

  // maps
  MAP_KEYS.forEach(k => {
    const m = {};
    readRows(k).forEach(r => {
      if (!r[0]) return;
      const raw = decodePayload(r[1], chunkMap);
      const val = tryParse(raw, null);
      if (val !== null) m[r[0]] = val;
    });
    db[k] = m;
  });

  return db;
}

function rowForObj(tab, obj, jsonCell) {
  const o = obj || {};
  switch (tab) {
    case 'students':
      return [o.id || '', o.sno || '', safeCell(o.name), o.cls || '', o.sec || '', o.roll || '', o.gender || '', safeCell(o.phone), o.st || 'a', o.adm || '', jsonCell];
    case 'staff':
      return [o.id || '', o.eno || '', safeCell(o.name), safeCell(o.post), safeCell(o.phone), o.join || '', o.salary || '', o.st || 'a', jsonCell];
    case 'classes':
      return [o.cls || '', Array.isArray(o.secs) ? o.secs.join(', ') : '', o.monthly || 0, o.exam || 0, jsonCell];
    case 'pay':
      return [o.id || '', o.rcpt || '', o.sid || '', o.key || '', o.amount || 0, o.date || '', safeCell(o.label), jsonCell];
    case 'sal':
      return [o.id || '', o.tid || '', o.key || '', o.amount || 0, o.date || '', jsonCell];
    case 'results':
      return [o.id || '', o.sid || '', safeCell(o.exam), Array.isArray(o.marks) ? o.marks.join(',') : '', jsonCell];
    case 'acc':
      return [o.id || '', o.type || '', safeCell(o.cat), o.amount || 0, o.date || '', safeCell(o.note), jsonCell];
    case 'notices':
      return [o.id || '', safeCell(o.title), o.date || '', o.pin ? 'true' : 'false', safeCell(String(o.body || '').slice(0, 200)), jsonCell];
    case 'leaves':
      return [o.id || '', o.tid || '', safeCell(o.type), o.from || '', o.to || '', safeCell(o.why), jsonCell];
    case 'committee':
      return [o.id || '', safeCell(o.name), safeCell(o.role), safeCell(o.phone), jsonCell];
    case 'scholarships':
      return [o.id || '', o.sid || '', safeCell(o.name), o.amount || 0, o.date || '', jsonCell];
    default:
      return [jsonCell];
  }
}

function saveDbKeys(data, keys, username) {
  // পুরনো chunks রেখে শুধুমাত্র আপডেট হওয়া ট্যাবের chunks রিপ্লেস করি
  const oldChunks = readRows('chunks');
  const keepChunks = oldChunks.filter(r => {
    const ref = r[0] || '';
    return !keys.some(k => ref.indexOf(k + ':') === 0);
  });
  const newChunks = [];

  keys.forEach(k => {
    const val = data[k];
    if (k === 'meta') {
      const m = (val && typeof val === 'object') ? val : {};
      const rows = Object.keys(m).map(mk => {
        const s = JSON.stringify(m[mk]);
        return [mk, encodePayload('meta:' + mk, s, newChunks)];
      });
      replaceRows('meta', rows);
    } else if (ARRAY_OBJ_KEYS.indexOf(k) !== -1) {
      const arr = Array.isArray(val) ? val : [];
      const rows = arr.map((obj, idx) => {
        const s = JSON.stringify(obj);
        const ref = k + ':' + (obj && obj.id ? obj.id : (obj && obj.cls ? obj.cls : idx));
        const jsonCell = encodePayload(ref, s, newChunks);
        return rowForObj(k, obj, jsonCell);
      });
      replaceRows(k, rows);
    } else if (LIST_STR_KEYS.indexOf(k) !== -1) {
      const arr = Array.isArray(val) ? val : [];
      replaceRows(k, arr.map((s, idx) => [String(idx + 1), safeCell(s)]));
    } else if (MAP_KEYS.indexOf(k) !== -1) {
      const m = (val && typeof val === 'object') ? val : {};
      const rows = Object.keys(m).map(mk => {
        const s = JSON.stringify(m[mk]);
        return [mk, encodePayload(k + ':' + mk, s, newChunks)];
      });
      replaceRows(k, rows);
    }
  });

  replaceRows('chunks', keepChunks.concat(newChunks));
  if (keys.length) {
    appendLog(username, keys.join(','), 'save', keys.length + ' tab(s)');
  }
}
