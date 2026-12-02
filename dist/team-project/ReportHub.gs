/**
 * ReportHub – server code (built from app/*.gs by build.sh on 2026-12-02).
 * Paste this whole file into ReportHub.gs in the TEAM Gmail's Apps Script project.
 */

// ===== Config.gs =====
/**
 * ReportHub – configuration and constants.
 * Runs as the team Gmail (reporthubteam@gmail.com), deployed as a web app.
 */

var APP = {
  NAME: 'ReportHub',
  TZ: 'Asia/Kolkata',
  DATA_SHEET_PROP: 'REPORTHUB_DATA_SHEET_ID',
  PASSWORD_ITERATIONS: 3000,
  LOCKOUT_ATTEMPTS: 5,
  LOCKOUT_MINUTES: 15,
  RESET_LINK_MINUTES: 30,
  CONFLICT_WINDOW_HOURS: 24,
  XLSX_MIME: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
};

/** Built-in document categories. Folder names are what employees see on the G: drive. */
var CATEGORIES = [
  { key: 'daily',            label: 'Daily Reports',     folder: ['Daily Reports'] },
  { key: 'weekly',           label: 'Weekly Reports',    folder: ['Weekly Reports'] },
  { key: 'word',             label: 'Word Documents',    folder: ['Word Documents'] },
  { key: 'letters_received', label: 'Letters – Received', folder: ['Official Letters', 'Received'] },
  { key: 'letters_issued',   label: 'Letters – Issued',   folder: ['Official Letters', 'Issued'] }
];

/** Default settings written at setup. The admin can change them in the Admin panel. */
var DEFAULT_SETTINGS = {
  portal_title: 'Team Reports',
  admin_email: 'gandeshivakrishna@gmail.com',
  police_access: 'off',               // off | open | password | logins
  police_password_hash: '',
  approval_name: '', approval_designation: '', approval_reference: '', approval_date: '',
  daily_cutoff: '13:00',
  weekly_due_days_after_monday: '7',  // due on the following Monday at the cut-off time
  working_days: '1,2,3,4,5,6',        // Mon..Sat (0 = Sunday)
  session_hours: '8',
  idle_minutes: '30',
  backup_retention_days: '365',
  backup_last_run: '', backup_last_status: '', backup_size_mb: '',
  maintenance_last_run: '', maintenance_last_status: '',
  extra_categories: '[]',             // [{key,label}] added by the admin
  root_id: '', team_reports_id: '', published_id: '', archive_id: '', system_id: ''
};

/** Column layout of each tab in the "ReportHub Data" spreadsheet. */
var SCHEMA = {
  Settings: ['key', 'value'],
  Users: ['id', 'username', 'displayName', 'role', 'employeeId', 'passHash', 'mustChange', 'status',
          'failed', 'lockedUntil', 'resetHash', 'resetExpires', 'createdAt', 'lastLogin'],
  Employees: ['id', 'code', 'name', 'designation', 'status', 'dailyWorkbookId', 'dateCell',
              'workingFolderId', 'publishedFolderId', 'foldersJson', 'publishedWorkbookId',
              'publishedWorkbookAt', 'joinedOn', 'leftOn', 'sortOrder', 'createdAt'],
  Publications: ['id', 'employeeId', 'category', 'reportDate', 'periodStart', 'periodEnd', 'title',
                 'reference', 'version', 'sourceFileId', 'sourceName', 'sourceModified', 'sourceSize',
                 'sheetName', 'note', 'fileId', 'fileName', 'publishedBy', 'publishedAt', 'status',
                 'withdrawnBy', 'withdrawnAt', 'withdrawReason'],
  Sessions: ['tokenHash', 'userId', 'role', 'createdAt', 'expiresAt', 'lastSeen'],
  Holidays: ['id', 'date', 'type', 'employeeId', 'label'],   // type: holiday | leave | working_sunday
  Audit: ['at', 'userId', 'username', 'role', 'action', 'target', 'details']
};

function categoryList_() {
  var extra = [];
  try { extra = JSON.parse(Settings.get('extra_categories') || '[]'); } catch (e) { extra = []; }
  return CATEGORIES.concat(extra.map(function (c) {
    return { key: c.key, label: c.label, folder: [c.label], extra: true };
  }));
}

function categoryByKey_(key) {
  var c = categoryList_().filter(function (x) { return x.key === key; })[0];
  if (!c) throw userError_('Unknown category: ' + key);
  return c;
}

// ===== Db.gs =====
/**
 * ReportHub – data store on one Google Sheet ("ReportHub Data").
 * Every value is stored as plain text so Sheets never re-formats dates or numbers.
 */

var Db = (function () {
  var cache = {};
  var ss_ = null;

  function spreadsheet() {
    if (ss_) return ss_;
    var id = PropertiesService.getScriptProperties().getProperty(APP.DATA_SHEET_PROP);
    if (!id) throw userError_('ReportHub is not set up yet. Run setup() in the script editor first.');
    ss_ = SpreadsheetApp.openById(id);
    return ss_;
  }

  function sheet(name) {
    var sh = spreadsheet().getSheetByName(name);
    if (!sh) throw new Error('Missing tab "' + name + '" in ReportHub Data');
    return sh;
  }

  function header(name) { return SCHEMA[name]; }

  function all(name) {
    if (cache[name]) return cache[name];
    var sh = sheet(name);
    var cols = header(name);
    var last = sh.getLastRow();
    var rows = [];
    if (last >= 2) {
      var values = sh.getRange(2, 1, last - 1, cols.length).getValues();
      values.forEach(function (v, i) {
        var o = { _row: i + 2 };
        cols.forEach(function (c, j) { o[c] = cellText_(v[j]); });
        rows.push(o);
      });
    }
    cache[name] = rows;
    return rows;
  }

  function toRow(name, obj) {
    return header(name).map(function (c) {
      var v = obj[c];
      return v === undefined || v === null ? '' : String(v);
    });
  }

  /** Writes one row as plain text. The cells are set to text format first, so Sheets never turns "13:00" into a time. */
  function writeRow(sh, rowNum, values) {
    var range = sh.getRange(rowNum, 1, 1, values.length);
    range.setNumberFormat('@');
    range.setValues([values]);
  }

  function insert(name, obj) {
    var sh = sheet(name);
    writeRow(sh, sh.getLastRow() + 1, toRow(name, obj));
    delete cache[name];
    return obj;
  }

  function update(name, keyCol, keyVal, patch) {
    var rows = all(name);
    var row = rows.filter(function (r) { return r[keyCol] === String(keyVal); })[0];
    if (!row) throw new Error(name + ': no row with ' + keyCol + ' = ' + keyVal);
    var merged = {};
    header(name).forEach(function (c) { merged[c] = patch.hasOwnProperty(c) ? patch[c] : row[c]; });
    writeRow(sheet(name), row._row, toRow(name, merged));
    delete cache[name];
    return merged;
  }

  function remove(name, keyCol, keyVal) {
    var rows = all(name);
    var row = rows.filter(function (r) { return r[keyCol] === String(keyVal); })[0];
    if (!row) return false;
    sheet(name).deleteRow(row._row);
    delete cache[name];
    return true;
  }

  function find(name, pred) { return all(name).filter(pred); }
  function get(name, keyCol, keyVal) {
    return all(name).filter(function (r) { return r[keyCol] === String(keyVal); })[0] || null;
  }

  /** Runs fn while holding the script lock, so two people never write at the same moment. */
  var depth = 0;
  function withLock(fn) {
    if (depth > 0) return fn();           // already holding the lock in this request
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) throw userError_('ReportHub is busy. Please try again in a moment.');
    depth++;
    try { cache = {}; return fn(); } finally { depth--; lock.releaseLock(); }
  }

  function resetCache() { cache = {}; ss_ = null; }

  return { all: all, insert: insert, update: update, remove: remove, find: find, get: get,
           withLock: withLock, resetCache: resetCache, spreadsheet: spreadsheet };
})();

/** Settings stored as key/value rows. */
var Settings = {
  get: function (key) {
    var row = Db.get('Settings', 'key', key);
    if (row) return row.value;
    return DEFAULT_SETTINGS.hasOwnProperty(key) ? DEFAULT_SETTINGS[key] : '';
  },
  set: function (key, value) {
    if (Db.get('Settings', 'key', key)) Db.update('Settings', 'key', key, { value: String(value) });
    else Db.insert('Settings', { key: key, value: String(value) });
  },
  num: function (key) { return Number(Settings.get(key)) || 0; }
};

// ------------------------------------------------------------------ helpers

/** A cell value as text. A cell Sheets already turned into a time or a date is turned back into the text that was written. */
function cellText_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    var hm = Utilities.formatDate(v, APP.TZ, 'HH:mm');
    if (v.getTime() < Date.UTC(1900, 0, 1)) return hm;                       // time only, e.g. 13:00
    return hm === '00:00' ? fmtDate_(v) : v.toISOString();
  }
  return String(v);
}

function userError_(msg) { var e = new Error(msg); e.userFacing = true; return e; }

function newId_() { return Utilities.getUuid(); }

function nowIso_() { return new Date().toISOString(); }

/** "dd-mm-yyyy" for a Date in India time. */
function fmtDate_(d) { return Utilities.formatDate(d, APP.TZ, 'dd-MM-yyyy'); }
function fmtDateTime_(d) { return Utilities.formatDate(d, APP.TZ, 'dd-MM-yyyy HH:mm'); }

/** Validates and normalises "d-m-yyyy" → "dd-mm-yyyy". */
function normDate_(s) {
  var m = String(s || '').trim().match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/);
  if (!m) throw userError_('Dates must be written as dd-mm-yyyy, for example 30-11-2026.');
  var d = Number(m[1]), mo = Number(m[2]), y = Number(m[3]);
  var t = new Date(Date.UTC(y, mo - 1, d));
  if (t.getUTCDate() !== d || t.getUTCMonth() !== mo - 1) throw userError_('Not a real date: ' + s);
  return ('0' + d).slice(-2) + '-' + ('0' + mo).slice(-2) + '-' + y;
}

/** "dd-mm-yyyy" → sortable number yyyymmdd. */
function dateKey_(s) {
  var p = String(s).split('-');
  return p.length === 3 ? Number(p[2] + p[1] + p[0]) : 0;
}

/** Day of week (0 = Sunday) of a "dd-mm-yyyy" date. */
function weekday_(s) {
  var p = s.split('-').map(Number);
  return new Date(Date.UTC(p[2], p[1] - 1, p[0])).getUTCDay();
}

function addDays_(s, n) {
  var p = s.split('-').map(Number);
  var t = new Date(Date.UTC(p[2], p[1] - 1, p[0]) + n * 86400000);
  return ('0' + t.getUTCDate()).slice(-2) + '-' + ('0' + (t.getUTCMonth() + 1)).slice(-2) + '-' + t.getUTCFullYear();
}

/** Monday of the week containing the date. */
function mondayOf_(s) {
  var wd = weekday_(s);
  return addDays_(s, wd === 0 ? -6 : 1 - wd);
}

function todayIst_() { return fmtDate_(new Date()); }

/** Current minutes since midnight, India time. */
function nowMinutesIst_() {
  var hm = Utilities.formatDate(new Date(), APP.TZ, 'HH:mm').split(':');
  return Number(hm[0]) * 60 + Number(hm[1]);
}

function hhmmToMinutes_(s) {
  var p = String(s || '13:00').split(':');
  return Number(p[0]) * 60 + Number(p[1] || 0);
}

/** Safe file name part. */
function cleanName_(s) {
  return String(s || '').replace(/[\\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
}

/** Free text kept as typed (slashes allowed), without line breaks or control characters. */
function plainText_(s, max) {
  return String(s || '').replace(/[\u0000-\u001f\u007f]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max || 200);
}

// ===== Auth.gs =====
/**
 * ReportHub – logins and sessions.
 * Passwords are stored only as salted, repeatedly hashed values ("v1$iterations$salt$hash").
 * Sessions are random tokens; only their hash is stored.
 */

var Auth = (function () {

  function bytes(s) { return Utilities.newBlob(String(s)).getBytes(); }

  function b64(b) { return Utilities.base64EncodeWebSafe(b); }

  function hashWith(password, salt, iterations) {
    var key = bytes(password + '|' + salt);
    var h = Utilities.computeHmacSha256Signature(bytes(salt), key);
    for (var i = 1; i < iterations; i++) h = Utilities.computeHmacSha256Signature(h, key);
    return b64(h);
  }

  function makeHash(password) {
    var salt = Utilities.getUuid().replace(/-/g, '');
    return ['v1', APP.PASSWORD_ITERATIONS, salt, hashWith(password, salt, APP.PASSWORD_ITERATIONS)].join('$');
  }

  function checkHash(password, stored) {
    var p = String(stored || '').split('$');
    if (p.length !== 4 || p[0] !== 'v1') return false;
    var calc = hashWith(password, p[2], Number(p[1]));
    // Constant-time comparison.
    if (calc.length !== p[3].length) return false;
    var diff = 0;
    for (var i = 0; i < calc.length; i++) diff |= calc.charCodeAt(i) ^ p[3].charCodeAt(i);
    return diff === 0;
  }

  function tokenHash(token) {
    return b64(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes(token)));
  }

  function randomToken() {
    return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  }

  function tempPassword() {
    var alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
    var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes(randomToken()));
    var out = '';
    for (var i = 0; i < 10; i++) out += alphabet.charAt((raw[i] + 256) % alphabet.length);
    return out;
  }

  function validatePassword(pw) {
    if (String(pw || '').length < 8) throw userError_('Password must be at least 8 characters.');
    if (!/[A-Za-z]/.test(pw) || !/\d/.test(pw)) throw userError_('Password must contain letters and numbers.');
  }

  /** Signs in a ReportHub user. Returns {token, user}. */
  function login(username, password, allowedRoles) {
    return Db.withLock(function () {
      var u = Db.get('Users', 'username', String(username || '').trim().toLowerCase());
      var generic = userError_('Wrong username or password.');
      if (!u) { Audit.log(null, 'login_failed', username, 'unknown user'); throw generic; }
      if (u.status !== 'active') { Audit.log(u, 'login_failed', u.username, 'account inactive'); throw userError_('This account is deactivated.'); }
      if (allowedRoles && allowedRoles.indexOf(u.role) < 0) throw generic;
      if (u.lockedUntil && new Date(u.lockedUntil) > new Date()) {
        throw userError_('Too many failed attempts. Try again after ' + fmtDateTime_(new Date(u.lockedUntil)) + '.');
      }
      if (!checkHash(password, u.passHash)) {
        var failed = Number(u.failed || 0) + 1;
        var patch = { failed: failed };
        if (failed >= APP.LOCKOUT_ATTEMPTS) {
          patch.lockedUntil = new Date(Date.now() + APP.LOCKOUT_MINUTES * 60000).toISOString();
          patch.failed = 0;
        }
        Db.update('Users', 'id', u.id, patch);
        Audit.log(u, 'login_failed', u.username, 'wrong password (' + failed + ')');
        throw generic;
      }
      Db.update('Users', 'id', u.id, { failed: 0, lockedUntil: '', lastLogin: nowIso_() });
      var token = randomToken();
      var hours = Settings.num('session_hours') || 8;
      Db.insert('Sessions', {
        tokenHash: tokenHash(token), userId: u.id, role: u.role, createdAt: nowIso_(),
        expiresAt: new Date(Date.now() + hours * 3600000).toISOString(), lastSeen: nowIso_()
      });
      Audit.log(u, 'login', u.username, '');
      return { token: token, user: publicUser(u) };
    });
  }

  /** Returns the user for a token, or null if missing/expired/idle. */
  function session(token) {
    if (!token) return null;
    var th = tokenHash(token);
    var s = Db.get('Sessions', 'tokenHash', th);
    if (!s) return null;
    var now = Date.now();
    var idle = (Settings.num('idle_minutes') || 30) * 60000;
    if (new Date(s.expiresAt).getTime() < now || new Date(s.lastSeen).getTime() + idle < now) {
      Db.withLock(function () { Db.remove('Sessions', 'tokenHash', th); });
      return null;
    }
    var u = Db.get('Users', 'id', s.userId);
    if (!u || u.status !== 'active') return null;
    // Refresh "last seen" at most once a minute to limit writes.
    if (now - new Date(s.lastSeen).getTime() > 60000) {
      Db.withLock(function () { Db.update('Sessions', 'tokenHash', th, { lastSeen: new Date(now).toISOString() }); });
    }
    return u;
  }

  function logout(token) {
    if (!token) return;
    Db.withLock(function () { Db.remove('Sessions', 'tokenHash', tokenHash(token)); });
  }

  function endSessionsFor(userId) {
    Db.find('Sessions', function (s) { return s.userId === userId; }).forEach(function (s) {
      Db.remove('Sessions', 'tokenHash', s.tokenHash);
    });
  }

  function changePassword(user, oldPw, newPw) {
    validatePassword(newPw);
    return Db.withLock(function () {
      var u = Db.get('Users', 'id', user.id);
      if (!checkHash(oldPw, u.passHash)) throw userError_('Current password is wrong.');
      if (oldPw === newPw) throw userError_('The new password must be different.');
      Db.update('Users', 'id', u.id, { passHash: makeHash(newPw), mustChange: '' });
      Audit.log(u, 'password_changed', u.username, '');
      return true;
    });
  }

  /** Emails a one-time reset link to the admin Gmail. Only for Super Admin accounts. */
  function requestAdminReset(username) {
    Db.withLock(function () {
      var u = Db.get('Users', 'username', String(username || '').trim().toLowerCase());
      if (!u || u.role !== 'super_admin' || u.status !== 'active') return;  // reveal nothing
      var token = randomToken();
      Db.update('Users', 'id', u.id, {
        resetHash: tokenHash(token),
        resetExpires: new Date(Date.now() + APP.RESET_LINK_MINUTES * 60000).toISOString()
      });
      var url = ScriptApp.getService().getUrl() + '?page=reset&t=' + token;
      MailApp.sendEmail(Settings.get('admin_email'), 'ReportHub password reset',
        'A password reset was requested for the ReportHub admin account "' + u.username + '".\n\n' +
        'Open this link within ' + APP.RESET_LINK_MINUTES + ' minutes to set a new password:\n' + url +
        '\n\nIf you did not ask for this, ignore this email.');
      Audit.log(u, 'reset_requested', u.username, 'email sent to admin Gmail');
    });
    return true;
  }

  function completeReset(token, newPw) {
    validatePassword(newPw);
    return Db.withLock(function () {
      var th = tokenHash(token || '');
      var u = Db.find('Users', function (x) { return x.resetHash && x.resetHash === th; })[0];
      if (!u || new Date(u.resetExpires) < new Date()) throw userError_('This reset link is invalid or has expired.');
      Db.update('Users', 'id', u.id, { passHash: makeHash(newPw), resetHash: '', resetExpires: '', mustChange: '', failed: 0, lockedUntil: '' });
      endSessionsFor(u.id);
      Audit.log(u, 'password_reset', u.username, 'via email link');
      return true;
    });
  }

  function publicUser(u) {
    var emp = u.employeeId ? Db.get('Employees', 'id', u.employeeId) : null;
    return {
      id: u.id, username: u.username, displayName: u.displayName, role: u.role,
      employeeId: u.employeeId || '', employeeCode: emp ? emp.code : '', mustChange: u.mustChange === 'yes'
    };
  }

  return {
    makeHash: makeHash, checkHash: checkHash, login: login, session: session, logout: logout,
    endSessionsFor: endSessionsFor, changePassword: changePassword, tempPassword: tempPassword,
    validatePassword: validatePassword, requestAdminReset: requestAdminReset,
    completeReset: completeReset, publicUser: publicUser, tokenHash: tokenHash, randomToken: randomToken
  };
})();

// ===== Access.gs =====
/**
 * ReportHub – access control.
 *
 * Staff roles:  super_admin, employee.
 * Police access is a separate module with four modes, chosen in Admin › Police access:
 *   off       – nothing is served to police (default at installation)
 *   open      – anyone with the link (requires recorded approval)
 *   password  – one shared password given to the police team
 *   logins    – individual Police Viewer accounts
 * Every police-facing server function calls Access.police(...) FIRST, before reading anything.
 */

var Access = (function () {

  var POLICE_TOKEN_PREFIX = 'police:';

  function mode() { return Settings.get('police_access') || 'off'; }

  /**
   * Checks a police request. Returns a descriptor of who is asking, or throws.
   * token: null for open mode; a session token for password/logins modes.
   */
  function police(token) {
    var m = mode();
    if (m === 'off') throw userError_('PORTAL_CLOSED');
    if (m === 'open') return { kind: 'open', label: 'police (open link)' };
    if (m === 'password') {
      var s = sharedSession(token);
      if (!s) throw userError_('POLICE_LOGIN_REQUIRED');
      return { kind: 'password', label: 'police (shared password)' };
    }
    if (m === 'logins') {
      var u = Auth.session(token);
      if (!u || (u.role !== 'police' && u.role !== 'super_admin')) throw userError_('POLICE_LOGIN_REQUIRED');
      return { kind: 'login', label: u.username, user: u };
    }
    throw userError_('PORTAL_CLOSED');
  }

  /** Shared-password mode: sessions live in the script cache (max 6 hours). */
  function sharedLogin(password) {
    if (mode() !== 'password') throw userError_('Shared password sign-in is not enabled.');
    if (!Auth.checkHash(password, Settings.get('police_password_hash'))) {
      Audit.log(null, 'police_login_failed', 'shared password', '');
      throw userError_('Wrong password.');
    }
    var token = POLICE_TOKEN_PREFIX + Auth.randomToken();
    CacheService.getScriptCache().put(Auth.tokenHash(token), '1', 6 * 3600);
    Audit.log(null, 'police_login', 'shared password', '');
    return token;
  }

  function sharedSession(token) {
    if (!token || String(token).indexOf(POLICE_TOKEN_PREFIX) !== 0) return false;
    return CacheService.getScriptCache().get(Auth.tokenHash(token)) === '1';
  }

  /** Staff check. Returns the user or throws. */
  function staff(token, roles) {
    var u = Auth.session(token);
    if (!u) throw userError_('SESSION_EXPIRED');
    if (roles && roles.indexOf(u.role) < 0) throw userError_('You do not have permission for this action.');
    return u;
  }

  /** Changes the police access mode. Turning on any mode for the first time needs approval details. */
  function setMode(admin, newMode, opts) {
    opts = opts || {};
    if (['off', 'open', 'password', 'logins'].indexOf(newMode) < 0) throw userError_('Unknown access mode.');
    return Db.withLock(function () {
      if (newMode !== 'off') {
        var a = opts.approval || {};
        var have = Settings.get('approval_name') && Settings.get('approval_reference');
        if (!have || a.name) {
          if (!a.name || !a.designation || !a.reference || !a.date) {
            throw userError_('Police access stays OFF until an authorised police department official approves it. ' +
              'Enter the official\'s name, designation, approval reference and date.');
          }
          Settings.set('approval_name', a.name);
          Settings.set('approval_designation', a.designation);
          Settings.set('approval_reference', a.reference);
          Settings.set('approval_date', normDate_(a.date));
          Audit.log(admin, 'access_approval_recorded', a.reference, a.name + ', ' + a.designation + ', ' + a.date);
        }
      }
      if (newMode === 'password') {
        if (opts.sharedPassword) {
          Auth.validatePassword(opts.sharedPassword);
          Settings.set('police_password_hash', Auth.makeHash(opts.sharedPassword));
        } else if (!Settings.get('police_password_hash')) {
          throw userError_('Set the shared police password.');
        }
      }
      var old = mode();
      Settings.set('police_access', newMode);
      Audit.log(admin, 'police_access_changed', newMode, 'from ' + old);
      return newMode;
    });
  }

  return { mode: mode, police: police, staff: staff, sharedLogin: sharedLogin, setMode: setMode };
})();

/** Append-only activity log. */
var Audit = {
  log: function (user, action, target, details) {
    try {
      Db.insert('Audit', {
        at: nowIso_(),
        userId: user && user.id ? user.id : '',
        username: user ? (user.username || user.label || '') : '',
        role: user ? (user.role || user.kind || '') : '',
        action: action, target: target || '', details: details || ''
      });
    } catch (e) {
      console.error('Audit write failed: ' + e.message);
    }
  }
};

// ===== Setup.gs =====
/**
 * ReportHub – one-time setup. Run from the script editor, signed in as the TEAM Gmail.
 *
 *   setup()            creates the Drive folders, the "ReportHub Data" sheet and the Super Admin login.
 *                      The Execution log shows the Super Admin's temporary password ONCE.
 *   shareWithAdmin()   shares the ReportHub folder with the Admin Gmail (Editor), for backups and maintenance.
 *   installTriggers()  schedules the nightly maintenance check (22:30 IST).
 */

function setup() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(APP.DATA_SHEET_PROP)) {
    throw new Error('ReportHub is already set up. To start again, delete the script property ' +
      APP.DATA_SHEET_PROP + ' (Project Settings › Script properties) and run setup() again.');
  }
  var me = Session.getEffectiveUser().getEmail();

  // 1. Folders
  var root = getOrCreateChildFolder_(DriveApp.getRootFolder(), 'ReportHub');
  var team = getOrCreateChildFolder_(root, 'TEAM REPORTS');
  var published = getOrCreateChildFolder_(root, 'PUBLISHED (app-managed, do not edit)');
  var archive = getOrCreateChildFolder_(root, 'ARCHIVE');
  var system = getOrCreateChildFolder_(root, 'SYSTEM (app-managed, do not edit)');

  // 2. Data spreadsheet with one tab per table, all cells plain text.
  var ss = SpreadsheetApp.create('ReportHub Data');
  DriveApp.getFileById(ss.getId()).moveTo(system);
  Object.keys(SCHEMA).forEach(function (name, i) {
    var sh = i === 0 ? ss.getSheets()[0].setName(name) : ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), Math.max(SCHEMA[name].length, 2)).setNumberFormat('@');
    sh.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  props.setProperty(APP.DATA_SHEET_PROP, ss.getId());
  Db.resetCache();

  // 3. Settings
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { Settings.set(k, DEFAULT_SETTINGS[k]); });
  Settings.set('root_id', root.getId());
  Settings.set('team_reports_id', team.getId());
  Settings.set('published_id', published.getId());
  Settings.set('archive_id', archive.getId());
  Settings.set('system_id', system.getId());
  Settings.set('team_gmail', me);

  // 4. Super Admin login (temporary password, must be changed at first sign-in)
  var temp = Auth.tempPassword();
  Db.insert('Users', {
    id: newId_(), username: 'admin', displayName: 'Super Admin', role: 'super_admin', employeeId: '',
    passHash: Auth.makeHash(temp), mustChange: 'yes', status: 'active', failed: 0, createdAt: nowIso_()
  });
  Audit.log({ username: 'setup', role: 'system' }, 'setup', 'ReportHub', 'installed by ' + me);

  Logger.log('ReportHub is set up.');
  Logger.log('Folders: ' + root.getUrl());
  Logger.log('Data sheet: ' + ss.getUrl());
  Logger.log('Super Admin username: admin');
  Logger.log('Temporary password (shown only now): ' + temp);
  Logger.log('Next: Deploy › New deployment › Web app (Execute as: Me, Who has access: Anyone).');
}

/** Shares the whole ReportHub folder with the Admin Gmail as Editor (needed for the backup job). */
function shareWithAdmin() {
  var root = DriveApp.getFolderById(Settings.get('root_id'));
  var email = Settings.get('admin_email');
  root.addEditor(email);
  Audit.log({ username: 'setup', role: 'system' }, 'shared_with_admin', email, 'Editor on ReportHub folder');
  Logger.log('Shared ' + root.getName() + ' with ' + email + '.');
  Logger.log('ReportHub folder ID (paste into the backup project): ' + root.getId());
  Logger.log('ReportHub Data sheet ID (paste into the backup project): ' +
    PropertiesService.getScriptProperties().getProperty(APP.DATA_SHEET_PROP));
}

/** Schedules nightly maintenance at about 22:30 India time. Safe to run more than once. */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'nightlyMaintenance') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('nightlyMaintenance').timeBased().everyDays(1).atHour(22).nearMinute(30)
    .inTimezone(APP.TZ).create();
  Logger.log('Nightly maintenance scheduled for about 22:30 IST.');
}

function getOrCreateChildFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

// ===== Employees.gs =====
/**
 * ReportHub – employees and their folders.
 * Adding an employee creates:
 *   TEAM REPORTS/EMP-0x Name/{Daily Reports, Weekly Reports, Word Documents, Official Letters/{Received, Issued}}
 *   PUBLISHED/EMP-0x Name/(same)
 * and a ReportHub login with a temporary password.
 */

var Employees = (function () {

  function list(includeInactive) {
    return Db.all('Employees')
      .filter(function (e) { return includeInactive || e.status === 'active'; })
      .sort(function (a, b) { return Number(a.sortOrder || 0) - Number(b.sortOrder || 0) || a.code.localeCompare(b.code); });
  }

  function get(id) {
    var e = Db.get('Employees', 'id', id);
    if (!e) throw userError_('Employee not found.');
    return e;
  }

  function folders(e) {
    try { return JSON.parse(e.foldersJson || '{}'); } catch (err) { return {}; }
  }

  function nextCode() {
    var max = 0;
    Db.all('Employees').forEach(function (e) {
      var n = Number(String(e.code).replace(/\D/g, ''));
      if (n > max) max = n;
    });
    return 'EMP-' + ('0' + (max + 1)).slice(-2);
  }

  function folderName(e) { return cleanName_(e.code + ' ' + e.name); }

  /** Creates any missing category folders under a root, returns {categoryKey: folderId}. */
  function ensureCategoryFolders(rootFolder) {
    var map = {};
    categoryList_().forEach(function (c) {
      var f = rootFolder;
      c.folder.forEach(function (part) { f = getOrCreateChildFolder_(f, part); });
      map[c.key] = f.getId();
    });
    return map;
  }

  function create(admin, data) {
    var name = cleanName_(data.name);
    if (!name) throw userError_('Enter the employee\'s name.');
    var username = String(data.username || '').trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,30}$/.test(username)) throw userError_('Username: 3–30 letters, numbers, dot, dash or underscore.');

    return Db.withLock(function () {
      if (Db.get('Users', 'username', username)) throw userError_('That username is already taken.');
      var code = data.code ? cleanName_(data.code).toUpperCase() : nextCode();
      if (Db.get('Employees', 'code', code)) throw userError_('Employee code ' + code + ' already exists.');

      var e = {
        id: newId_(), code: code, name: name, designation: cleanName_(data.designation), status: 'active',
        dailyWorkbookId: '', dateCell: cleanName_(data.dateCell || '').toUpperCase(),
        joinedOn: data.joinedOn ? normDate_(data.joinedOn) : '', leftOn: '',
        sortOrder: String(Db.all('Employees').length + 1), createdAt: nowIso_()
      };
      var working = getOrCreateChildFolder_(DriveApp.getFolderById(Settings.get('team_reports_id')), folderName(e));
      var published = getOrCreateChildFolder_(DriveApp.getFolderById(Settings.get('published_id')), folderName(e));
      e.workingFolderId = working.getId();
      e.publishedFolderId = published.getId();
      e.foldersJson = JSON.stringify({ working: ensureCategoryFolders(working), published: ensureCategoryFolders(published) });
      Db.insert('Employees', e);

      var temp = Auth.tempPassword();
      var role = data.role === 'super_admin' ? 'super_admin' : 'employee';
      Db.insert('Users', {
        id: newId_(), username: username, displayName: name, role: role, employeeId: e.id,
        passHash: Auth.makeHash(temp), mustChange: 'yes', status: 'active', failed: 0, createdAt: nowIso_()
      });
      Audit.log(admin, 'employee_added', code + ' ' + name, 'login ' + username + ' (' + role + '), folders created');
      return { employee: e, username: username, tempPassword: temp };
    });
  }

  function update(admin, id, data) {
    return Db.withLock(function () {
      var e = get(id);
      var patch = {};
      if (data.name !== undefined) patch.name = cleanName_(data.name) || e.name;
      if (data.designation !== undefined) patch.designation = cleanName_(data.designation);
      if (data.dateCell !== undefined) {
        var dc = cleanName_(data.dateCell).toUpperCase();
        if (dc && !/^[A-F][1-8]$/.test(dc)) throw userError_('Date cell must be within A1:F8, for example D2.');
        patch.dateCell = dc;
      }
      if (data.sortOrder !== undefined) patch.sortOrder = String(Number(data.sortOrder) || 0);
      var updated = Db.update('Employees', 'id', id, patch);
      if (patch.name && patch.name !== e.name) {
        var n = folderName(updated);
        DriveApp.getFolderById(e.workingFolderId).setName(n);
        DriveApp.getFolderById(e.publishedFolderId).setName(n);
        var u = Db.find('Users', function (x) { return x.employeeId === id; })[0];
        if (u) Db.update('Users', 'id', u.id, { displayName: patch.name });
      }
      Audit.log(admin, 'employee_updated', e.code, JSON.stringify(patch));
      return updated;
    });
  }

  /**
   * Deactivates: blocks the login, ends sessions, moves the working folder to ARCHIVE.
   * Published reports stay visible to police.
   */
  function deactivate(admin, id) {
    return Db.withLock(function () {
      var e = get(id);
      if (e.status !== 'active') throw userError_('Already inactive.');
      Db.update('Employees', 'id', id, { status: 'inactive', leftOn: todayIst_() });
      Db.find('Users', function (u) { return u.employeeId === id; }).forEach(function (u) {
        Db.update('Users', 'id', u.id, { status: 'inactive' });
        Auth.endSessionsFor(u.id);
      });
      DriveApp.getFolderById(e.workingFolderId).moveTo(DriveApp.getFolderById(Settings.get('archive_id')));
      Audit.log(admin, 'employee_deactivated', e.code + ' ' + e.name, 'working folder moved to ARCHIVE');
      return { reminder: 'Change the team Gmail password and sign the remaining laptops in again, because ' +
        e.name + ' knows the current one.' };
    });
  }

  function reactivate(admin, id) {
    return Db.withLock(function () {
      var e = get(id);
      Db.update('Employees', 'id', id, { status: 'active', leftOn: '' });
      Db.find('Users', function (u) { return u.employeeId === id; }).forEach(function (u) {
        Db.update('Users', 'id', u.id, { status: 'active', failed: 0, lockedUntil: '' });
      });
      DriveApp.getFolderById(e.workingFolderId).moveTo(DriveApp.getFolderById(Settings.get('team_reports_id')));
      Audit.log(admin, 'employee_reactivated', e.code, '');
      return true;
    });
  }

  /** Adds a document category for every employee (creates the folders). */
  function addCategory(admin, label) {
    label = cleanName_(label);
    if (!label) throw userError_('Enter a category name.');
    return Db.withLock(function () {
      var extra = JSON.parse(Settings.get('extra_categories') || '[]');
      if (categoryList_().some(function (c) { return c.label.toLowerCase() === label.toLowerCase(); })) {
        throw userError_('That category already exists.');
      }
      var key = 'x_' + label.toLowerCase().replace(/[^a-z0-9]+/g, '_').slice(0, 30);
      extra.push({ key: key, label: label });
      Settings.set('extra_categories', JSON.stringify(extra));
      list(true).forEach(function (e) {
        var f = folders(e);
        f.working[key] = getOrCreateChildFolder_(DriveApp.getFolderById(e.workingFolderId), label).getId();
        f.published[key] = getOrCreateChildFolder_(DriveApp.getFolderById(e.publishedFolderId), label).getId();
        Db.update('Employees', 'id', e.id, { foldersJson: JSON.stringify(f) });
      });
      Audit.log(admin, 'category_added', label, key);
      return key;
    });
  }

  function forUser(user) {
    if (!user.employeeId) throw userError_('Your login is not linked to an employee.');
    var e = get(user.employeeId);
    if (e.status !== 'active') throw userError_('Your employee record is inactive.');
    return e;
  }

  return { list: list, get: get, folders: folders, create: create, update: update, deactivate: deactivate,
           reactivate: reactivate, addCategory: addCategory, forUser: forUser, folderName: folderName };
})();

// ===== XlsxExtract.gs =====
/**
 * ReportHub – XlsxExtract
 * -----------------------
 * Pure JavaScript (no Google services), so the same file runs in Apps Script and
 * in our offline tests.
 *
 * Works directly on the parts inside an .xlsx package (an .xlsx file is a ZIP of
 * XML files). To extract one worksheet we REMOVE every other worksheet from the
 * package and leave the chosen sheet's XML, styles, shared strings, theme and
 * printer settings exactly as Excel wrote them. Nothing is converted or re-rendered,
 * so formatting, formulas, merged cells, column widths, row heights, print area,
 * print titles, margins, headers and footers are preserved.
 *
 * "parts" is a plain object: { 'xl/workbook.xml': {text: '...'}, 'xl/printerSettings/x.bin': {bin: <any>} }
 * Only parts ending in .xml or .rels carry text; anything else is passed through untouched.
 */

var XlsxExtract = (function () {

  var REL_WORKSHEET = '/relationships/worksheet';
  var REL_CALCCHAIN = '/relationships/calcChain';

  // ---------------------------------------------------------------- helpers

  function decodeXml(s) {
    return String(s)
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(Number(n)); })
      .replace(/&#x([0-9a-f]+);/gi, function (_, n) { return String.fromCharCode(parseInt(n, 16)); })
      .replace(/&amp;/g, '&');
  }

  function attr(tag, name) {
    var m = tag.match(new RegExp('\\s' + name.replace(/[:]/g, '\\:') + '="([^"]*)"'));
    return m ? m[1] : null;
  }

  function text(parts, path) {
    var p = parts[path];
    if (!p) return null;
    if (typeof p.text !== 'string') throw new Error('Part is not text: ' + path);
    return p.text;
  }

  /** Resolves a relationship Target against the folder of the part that owns the .rels file. */
  function resolveTarget(ownerPath, target) {
    if (target.charAt(0) === '/') return target.slice(1);
    var base = ownerPath.split('/');
    base.pop();
    target.split('/').forEach(function (seg) {
      if (seg === '..') base.pop();
      else if (seg !== '.' && seg !== '') base.push(seg);
    });
    return base.join('/');
  }

  function relsPathFor(partPath) {
    var i = partPath.lastIndexOf('/');
    return partPath.slice(0, i + 1) + '_rels/' + partPath.slice(i + 1) + '.rels';
  }

  /** Returns [{id, type, target, mode, raw, path}] for a part's .rels file. */
  function readRels(parts, ownerPath) {
    var xml = text(parts, relsPathFor(ownerPath));
    if (!xml) return [];
    var out = [];
    var re = /<Relationship\b[^>]*?\/>/g, m;
    while ((m = re.exec(xml))) {
      var raw = m[0];
      var mode = attr(raw, 'TargetMode');
      var target = decodeXml(attr(raw, 'Target') || '');
      out.push({
        id: attr(raw, 'Id'), type: attr(raw, 'Type') || '', target: target, mode: mode, raw: raw,
        path: mode === 'External' ? null : resolveTarget(ownerPath, target)
      });
    }
    return out;
  }

  /** All internal parts reachable from startPath through .rels files (startPath included). */
  function reachable(parts, startPath, seen) {
    seen = seen || {};
    if (seen[startPath] || !parts[startPath]) return seen;
    seen[startPath] = true;
    if (parts[relsPathFor(startPath)]) seen[relsPathFor(startPath)] = true;
    readRels(parts, startPath).forEach(function (r) {
      if (r.path) reachable(parts, r.path, seen);
    });
    return seen;
  }

  // ---------------------------------------------------------------- reading

  /** Lists worksheets in tab order: [{index, name, rawName, rId, sheetId, state, path, rawTag}] */
  function listSheets(parts) {
    var wb = text(parts, 'xl/workbook.xml');
    if (!wb) throw new Error('Not an .xlsx workbook (xl/workbook.xml missing). Old .xls files are not supported.');
    var rels = readRels(parts, 'xl/workbook.xml');
    var byId = {};
    rels.forEach(function (r) { byId[r.id] = r; });
    var sheetsXml = (wb.match(/<sheets>([\s\S]*?)<\/sheets>/) || [])[1] || '';
    var out = [], re = /<sheet\b[^>]*?\/>/g, m, i = 0;
    while ((m = re.exec(sheetsXml))) {
      var tag = m[0];
      var rId = attr(tag, 'r:id');
      var rel = byId[rId];
      out.push({
        index: i++, rawName: attr(tag, 'name'), name: decodeXml(attr(tag, 'name')),
        rId: rId, sheetId: attr(tag, 'sheetId'), state: attr(tag, 'state') || 'visible',
        path: rel ? rel.path : null, isWorksheet: !!(rel && rel.type.indexOf(REL_WORKSHEET) >= 0),
        rawTag: tag
      });
    }
    return out;
  }

  function sharedStrings(parts) {
    var xml = text(parts, 'xl/sharedStrings.xml');
    if (!xml) return [];
    var out = [], re = /<si>([\s\S]*?)<\/si>/g, m;
    while ((m = re.exec(xml))) {
      // Ignore phonetic runs; join every <t> in the item.
      var body = m[1].replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
      var t = '', tr = /<t\b[^>]*>([\s\S]*?)<\/t>/g, tm;
      while ((tm = tr.exec(body))) t += tm[1];
      out.push(decodeXml(t));
    }
    return out;
  }

  /**
   * Reads cells from the first `maxRow` rows of a sheet.
   * Returns { 'A1': {text, number} } where number is set for numeric cells.
   */
  function readTopCells(parts, sheetPath, sst, maxRow) {
    var xml = text(parts, sheetPath) || '';
    var start = xml.indexOf('<sheetData');
    if (start < 0) return {};
    var end = xml.indexOf('</sheetData>', start);
    var cut = xml.search(new RegExp('<row\\b[^>]*\\sr="' + (maxRow + 1) + '"'));
    var data = xml.slice(start, cut > start ? cut : (end > 0 ? end : xml.length));
    var cells = {}, re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
    while ((m = re.exec(data))) {
      var a = ' ' + m[1], body = m[2] || '';
      var ref = attr(a, 'r');
      if (!ref) continue;
      var row = Number(ref.replace(/^[A-Z]+/, ''));
      if (row > maxRow) continue;
      var t = attr(a, 't');
      var v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
      var cell = { text: '', number: null };
      if (t === 's' && v != null) cell.text = sst[Number(v)] || '';
      else if (t === 'inlineStr') {
        var s = '', tr = /<t\b[^>]*>([\s\S]*?)<\/t>/g, tm;
        while ((tm = tr.exec(body))) s += tm[1];
        cell.text = decodeXml(s);
      } else if (t === 'str' || t === 'e' || t === 'b') cell.text = v != null ? decodeXml(v) : '';
      else if (v != null) { cell.number = Number(v); cell.text = v; }
      cells[ref] = cell;
    }
    return cells;
  }

  function isDate1904(parts) {
    return /<workbookPr\b[^>]*\sdate1904="(1|true)"/.test(text(parts, 'xl/workbook.xml') || '');
  }

  // ---------------------------------------------------------------- dates

  function pad2(n) { return ('0' + Number(n)).slice(-2); }
  function norm(d, m, y) { return pad2(d) + '-' + pad2(m) + '-' + y; }

  function serialToDate(serial, date1904) {
    var base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    var d = new Date(base + Math.round(serial) * 86400000);
    return norm(d.getUTCDate(), d.getUTCMonth() + 1, d.getUTCFullYear());
  }

  /** "30-11-2026 ", "22-102026", "1-09-2026" → "dd-mm-yyyy" */
  function parseNameDate(name) {
    var m = String(name).trim().match(/^(\d{1,2})-(\d{2})-?(\d{4})/);
    return m ? norm(m[1], m[2], m[3]) : null;
  }

  function parseDateText(s) {
    var m = String(s || '').match(/(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/);
    return m ? norm(m[1], m[2], m[3]) : null;
  }

  function colLetter(i) { return String.fromCharCode(65 + i); }

  /**
   * Works out the layout and the report date(s) of one sheet.
   * Returns {layout, nameDate, cellDate, period, effectiveDate, issues[]}
   */
  function describeSheet(parts, sheet, sst, date1904, dateCellOverride) {
    var cells = sheet.path ? readTopCells(parts, sheet.path, sst, 8) : {};
    var get = function (ref) { return cells[ref] || { text: '', number: null }; };
    var a1 = get('A1').text;
    var info = { layout: 'other', nameDate: parseNameDate(sheet.name), cellDate: null, period: null, effectiveDate: null, issues: [] };

    if (dateCellOverride) {
      var c = get(dateCellOverride);
      info.layout = 'custom';
      info.cellDate = c.number != null && c.number > 20000 ? serialToDate(c.number, date1904) : parseDateText(c.text);
    } else if (/WEEKLY REPORT/i.test(a1)) {
      info.layout = 'weekly';
      for (var r = 1; r <= 8; r++) {
        var pm = get('A' + r).text.match(/(\d{1,2}-\d{1,2}-\d{4})\s*to\s*(\d{1,2}-\d{1,2}-\d{4})/i);
        if (pm) { info.period = parseDateText(pm[1]) + ' to ' + parseDateText(pm[2]); break; }
      }
    } else if (/DAILY HEALTHINESS REPORT/i.test(a1)) {
      info.layout = 'daily-current';
      info.cellDate = parseDateText(get('D2').text);
    } else {
      info.layout = 'daily-legacy';
      outer:
      for (var rr = 1; rr <= 8; rr++) {
        for (var cc = 0; cc < 5; cc++) {
          if (/^\s*date\s*:?\s*$/i.test(get(colLetter(cc) + rr).text)) {
            var nx = get(colLetter(cc + 1) + rr);
            info.cellDate = nx.number != null && nx.number > 20000 ? serialToDate(nx.number, date1904) : parseDateText(nx.text);
            if (info.cellDate) break outer;
          }
        }
      }
    }

    if (info.layout === 'weekly') {
      info.effectiveDate = info.period;
      if (!info.period) info.issues.push('Reporting period not found in column A');
      return info;
    }
    info.effectiveDate = info.cellDate || info.nameDate;
    if (info.cellDate && info.nameDate && info.cellDate !== info.nameDate) {
      info.issues.push('Sheet name says ' + info.nameDate + ' but the Date cell says ' + info.cellDate);
    }
    if (!info.effectiveDate) info.issues.push('No date found');
    if (sheet.name !== sheet.name.trim()) info.issues.push('Sheet name has trailing spaces');
    if (/\(\d+\)\s*$/.test(sheet.name.trim())) info.issues.push('Looks like an Excel copy "(n)"');
    if (/^weekly report$/i.test(sheet.name.trim())) info.issues.push('Named "Weekly Report" but contains a daily report');
    if (sheet.state !== 'visible') info.issues.push('Sheet is ' + sheet.state);
    return info;
  }

  /** Reads every sheet's description and marks sheets that share a date. */
  function describeWorkbook(parts, dateCellOverride) {
    var sst = sharedStrings(parts);
    var d1904 = isDate1904(parts);
    var sheets = listSheets(parts);
    sheets.forEach(function (s) {
      s.info = s.isWorksheet ? describeSheet(parts, s, sst, d1904, dateCellOverride)
        : { layout: 'not-a-worksheet', issues: ['Chart sheet or other non-worksheet'], effectiveDate: null };
    });
    var byDate = {};
    sheets.forEach(function (s) {
      if (s.info.effectiveDate && s.info.layout !== 'weekly') (byDate[s.info.effectiveDate] = byDate[s.info.effectiveDate] || []).push(s);
    });
    Object.keys(byDate).forEach(function (d) {
      var g = byDate[d];
      if (g.length > 1) g.forEach(function (s) {
        s.info.issues.push('Same date as: ' + g.filter(function (o) { return o !== s; }).map(function (o) { return '"' + o.name + '"'; }).join(', '));
      });
    });
    var kind = (sheets.length <= 2 && sheets.some(function (s) { return s.info.layout === 'weekly'; })) ? 'weekly' : 'daily';
    return { kind: kind, sheets: sheets };
  }

  /** Sheets matching a date by either the name or the Date cell. */
  function findSheetsForDate(described, ddmmyyyy) {
    return described.sheets.filter(function (s) {
      return s.isWorksheet && s.info.layout !== 'weekly' &&
        (s.info.effectiveDate === ddmmyyyy || s.info.nameDate === ddmmyyyy || s.info.cellDate === ddmmyyyy);
    });
  }

  // ---------------------------------------------------------------- extraction

  /**
   * Returns a NEW parts object containing only the sheet at `keepIndex`.
   * The input parts object is not modified.
   */
  function extractSheet(parts, keepIndex) {
    var sheets = listSheets(parts);
    var keep = sheets[keepIndex];
    if (!keep) throw new Error('Sheet index out of range: ' + keepIndex);
    if (!keep.isWorksheet || !keep.path) throw new Error('"' + keep.name + '" is not a normal worksheet.');
    var removed = sheets.filter(function (s) { return s.index !== keepIndex; });

    // Parts that must stay: everything reachable from the package root except removed sheets.
    var keepSet = reachable(parts, keep.path, {});
    var globals = {};
    readRels(parts, 'xl/workbook.xml').forEach(function (r) {
      var isRemovedSheet = removed.some(function (s) { return s.rId === r.id; });
      if (r.path && !isRemovedSheet && r.type.indexOf(REL_CALCCHAIN) < 0 && r.path !== keep.path) reachable(parts, r.path, globals);
    });

    var drop = {};
    removed.forEach(function (s) {
      if (!s.path) return;
      var r = reachable(parts, s.path, {});
      Object.keys(r).forEach(function (p) { if (!keepSet[p] && !globals[p]) drop[p] = true; });
    });
    // calcChain lists cells of every sheet; Excel rebuilds it when missing.
    readRels(parts, 'xl/workbook.xml').forEach(function (r) {
      if (r.type.indexOf(REL_CALCCHAIN) >= 0 && r.path) { drop[r.path] = true; }
    });

    var out = {};
    Object.keys(parts).forEach(function (p) { if (!drop[p]) out[p] = parts[p]; });

    // workbook.xml
    var wb = text(parts, 'xl/workbook.xml');
    var keptTag = keep.rawTag.replace(/\sstate="[^"]*"/, '');
    wb = wb.replace(/<sheets>[\s\S]*?<\/sheets>/, '<sheets>' + keptTag + '</sheets>');
    wb = wb.replace(/(<workbookView\b[^>]*?)\sactiveTab="\d+"/, '$1 activeTab="0"')
           .replace(/(<workbookView\b[^>]*?)\sfirstSheet="\d+"/, '$1 firstSheet="0"');
    var removedNames = removed.map(function (s) { return s.name; });
    wb = wb.replace(/<definedNames>([\s\S]*?)<\/definedNames>/, function (_, inner) {
      var kept = [];
      var re = /<definedName\b([^>]*)>([\s\S]*?)<\/definedName>|<definedName\b[^>]*\/>/g, m;
      while ((m = re.exec(inner))) {
        if (!m[1] && m[1] !== '') continue;            // self-closing: drop
        var a = ' ' + m[1], body = m[2];
        var local = attr(a, 'localSheetId');
        if (local !== null) {
          if (Number(local) !== keepIndex) continue;
          kept.push('<definedName' + m[1].replace(/localSheetId="\d+"/, 'localSheetId="0"') + '>' + body + '</definedName>');
        } else {
          var formula = decodeXml(body);
          var refsRemoved = removedNames.some(function (n) {
            return formula.indexOf("'" + n.replace(/'/g, "''") + "'!") >= 0 || formula.indexOf(n + '!') >= 0;
          });
          if (!refsRemoved && formula.indexOf('#REF!') < 0) kept.push(m[0]);
        }
      }
      return kept.length ? '<definedNames>' + kept.join('') + '</definedNames>' : '';
    });
    out['xl/workbook.xml'] = { text: wb };

    // workbook.xml.rels
    var wbRelsPath = relsPathFor('xl/workbook.xml');
    var dropIds = {};
    removed.forEach(function (s) { dropIds[s.rId] = true; });
    var wbRels = text(parts, wbRelsPath).replace(/<Relationship\b[^>]*?\/>/g, function (tag) {
      var id = attr(tag, 'Id'), type = attr(tag, 'Type') || '';
      return (dropIds[id] || type.indexOf(REL_CALCCHAIN) >= 0) ? '' : tag;
    });
    out[wbRelsPath] = { text: wbRels };

    // [Content_Types].xml
    var ct = text(parts, '[Content_Types].xml').replace(/<Override\b[^>]*?\/>/g, function (tag) {
      var pn = (attr(tag, 'PartName') || '').replace(/^\//, '');
      return drop[pn] ? '' : tag;
    });
    out['[Content_Types].xml'] = { text: ct };

    // docProps/app.xml: sheet list summary
    if (parts['docProps/app.xml']) {
      var app = text(parts, 'docProps/app.xml')
        .replace(/<HeadingPairs>[\s\S]*?<\/HeadingPairs>/,
          '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>')
        .replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/,
          '<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>' + keep.rawName + '</vt:lpstr></vt:vector></TitlesOfParts>');
      out['docProps/app.xml'] = { text: app };
    }

    // The kept sheet: only mark it as the selected tab. Everything else stays byte-for-byte.
    var sheetXml = text(parts, keep.path);
    var newSheetXml = /<sheetView\b[^>]*\stabSelected="/.test(sheetXml)
      ? sheetXml.replace(/(<sheetView\b[^>]*\s)tabSelected="[^"]*"/, '$1tabSelected="1"')
      : sheetXml.replace(/<sheetView\b/, '<sheetView tabSelected="1"');
    out[keep.path] = { text: newSheetXml };

    // Formulas pointing at other sheets would break once those sheets are gone.
    var crossRefs = [];
    var fr = /<f\b[^>]*>([\s\S]*?)<\/f>/g, fm;
    while ((fm = fr.exec(sheetXml))) {
      var f = decodeXml(fm[1]);
      if (removedNames.some(function (n) { return f.indexOf("'" + n.replace(/'/g, "''") + "'!") >= 0 || f.indexOf(n + '!') >= 0; })) crossRefs.push(f);
    }

    return {
      parts: out,
      report: {
        keptSheet: keep.name,
        removedSheets: removed.length,
        droppedParts: Object.keys(drop).length,
        crossSheetFormulas: crossRefs,
        sheetXmlChanged: newSheetXml !== sheetXml ? 'tabSelected flag only' : 'none'
      }
    };
  }

  /**
   * Checks an extracted package against the original:
   * the kept sheet, styles, theme, shared strings and printer settings must be identical.
   */
  function verifyExtraction(original, extracted, keepIndex) {
    var problems = [];
    var origSheet = listSheets(original)[keepIndex];
    var newSheets = listSheets(extracted);
    if (newSheets.length !== 1) problems.push('Expected 1 sheet, found ' + newSheets.length);
    var ns = newSheets[0];
    if (ns && ns.name !== origSheet.name) problems.push('Sheet name changed');
    if (ns && ns.path) {
      var a = text(original, origSheet.path).replace(/\stabSelected="[^"]*"/, '');
      var b = text(extracted, ns.path).replace(/\stabSelected="[^"]*"/, '');
      if (a !== b) problems.push('Worksheet XML differs from the original');
    }
    ['xl/styles.xml', 'xl/theme/theme1.xml', 'xl/sharedStrings.xml'].forEach(function (p) {
      if (original[p] && (!extracted[p] || extracted[p].text !== original[p].text)) problems.push(p + ' differs');
    });
    readRels(original, origSheet.path).forEach(function (r) {
      if (r.path && !extracted[r.path]) problems.push('Missing linked part ' + r.path);
    });
    var localNames = (text(original, 'xl/workbook.xml').match(new RegExp('<definedName\\b[^>]*localSheetId="' + keepIndex + '"[^>]*>', 'g')) || []).length;
    var newNames = (text(extracted, 'xl/workbook.xml').match(/<definedName\b[^>]*localSheetId="0"[^>]*>/g) || []).length;
    if (localNames !== newNames) problems.push('Print area / print titles count changed (' + localNames + ' → ' + newNames + ')');
    return { ok: problems.length === 0, problems: problems, printNamesKept: newNames };
  }

  /** First rows of a sheet as plain text (A..F), for showing employees a preview at Publish. */
  function previewSheet(parts, index, maxRow, sst) {
    var sheet = listSheets(parts)[index];
    if (!sheet || !sheet.path) return [];
    var cells = readTopCells(parts, sheet.path, sst || sharedStrings(parts), maxRow || 8);
    var rows = [];
    for (var r = 1; r <= (maxRow || 8); r++) {
      var row = [];
      for (var c = 0; c < 6; c++) {
        var cell = cells[colLetter(c) + r];
        row.push(cell ? String(cell.text).slice(0, 120) : '');
      }
      rows.push(row);
    }
    return rows;
  }

  return {
    sharedStrings: sharedStrings,
    previewSheet: previewSheet,
    listSheets: listSheets,
    describeWorkbook: describeWorkbook,
    findSheetsForDate: findSheetsForDate,
    extractSheet: extractSheet,
    verifyExtraction: verifyExtraction,
    parseNameDate: parseNameDate
  };
})();

if (typeof module !== 'undefined') module.exports = XlsxExtract;

// ===== Publish.gs =====
/**
 * ReportHub – publishing. The only way a file becomes visible to police.
 * Original files are only READ. Published copies go to PUBLISHED/<employee>/...
 */

var Publish = (function () {

  var ALLOWED = {
    daily: ['xlsx'],
    weekly: ['xlsx', 'xls'],
    doc: ['docx', 'doc', 'xlsx', 'xls', 'pdf']
  };

  function ext(name) { var m = String(name).match(/\.([a-z0-9]+)$/i); return m ? m[1].toLowerCase() : ''; }

  function fingerprint(fileId) {
    var f = Drive.Files.get(fileId, { fields: 'id,name,size,modifiedTime,md5Checksum,trashed,mimeType' });
    if (f.trashed) throw userError_('That file is in the Drive Trash.');
    return { id: f.id, name: f.name, size: Number(f.size || 0), modified: f.modifiedTime, md5: f.md5Checksum || '', mime: f.mimeType };
  }

  /** Throws unless the file sits directly in one of this employee's working category folders. */
  function assertMine(emp, fileId, categoryKey) {
    var allowed = Employees.folders(emp).working || {};
    var wanted = categoryKey ? [allowed[categoryKey]] : Object.keys(allowed).map(function (k) { return allowed[k]; });
    var parents = DriveApp.getFileById(fileId).getParents();
    while (parents.hasNext()) {
      if (wanted.indexOf(parents.next().getId()) >= 0) return true;
    }
    throw userError_('That file is not in your ' + (categoryKey ? categoryByKey_(categoryKey).label : 'working') + ' folder.');
  }

  /** Files directly inside one of my working category folders. */
  function listMyFiles(user, categoryKey) {
    var emp = Employees.forUser(user);
    var folderId = (Employees.folders(emp).working || {})[categoryKey];
    if (!folderId) throw userError_('Folder for ' + categoryKey + ' not found.');
    var out = [], it = DriveApp.getFolderById(folderId).getFiles();
    while (it.hasNext()) {
      var f = it.next();
      if (/^~\$/.test(f.getName()) || f.isTrashed()) continue;
      out.push({ id: f.getId(), name: f.getName(), modified: f.getLastUpdated().toISOString(),
                 modifiedText: fmtDateTime_(f.getLastUpdated()), size: f.getSize() });
    }
    out.sort(function (a, b) { return b.modified.localeCompare(a.modified); });
    return { files: out, registeredWorkbookId: emp.dailyWorkbookId };
  }

  /** Conflict copies made by Drive for Desktop, e.g. "name (1).xlsx", changed in the last 24 h. */
  function conflictCopies(fileId) {
    var file = DriveApp.getFileById(fileId);
    var base = file.getName().replace(/\.[^.]+$/, '');
    var parent = file.getParents().next();
    var since = Date.now() - APP.CONFLICT_WINDOW_HOURS * 3600000;
    var out = [], it = parent.getFiles();
    while (it.hasNext()) {
      var f = it.next();
      if (f.getId() === fileId || f.isTrashed()) continue;
      var n = f.getName();
      var looksLikeCopy = n.indexOf(base + ' (') === 0 || /conflict/i.test(n);
      if (looksLikeCopy && f.getLastUpdated().getTime() > since) out.push(n);
    }
    return out;
  }

  function readPackage(blob) {
    var parts = {};
    var zipBlob = blob.copyBlob().setContentType('application/zip');
    Utilities.unzip(zipBlob).forEach(function (b) {
      var n = b.getName();
      if (!n || /\/$/.test(n)) return;
      parts[n] = /\.(xml|rels)$/i.test(n) ? { text: b.getDataAsString('UTF-8') } : { bin: b };
    });
    return parts;
  }

  function writePackage(parts, fileName) {
    var names = Object.keys(parts).sort(function (a, b) {
      return (a === '[Content_Types].xml' ? -1 : 0) - (b === '[Content_Types].xml' ? -1 : 0);
    });
    var blobs = names.map(function (n) {
      var p = parts[n];
      if (typeof p.text === 'string') {
        return Utilities.newBlob('').setDataFromString(p.text, 'UTF-8').setName(n).setContentType('application/xml');
      }
      return p.bin.copyBlob().setName(n);
    });
    return Utilities.zip(blobs, fileName).setContentType(APP.XLSX_MIME);
  }

  /** Step 1 of a daily publish: what Drive has, and the sheets inside. */
  function inspectWorkbook(user, fileId) {
    var emp = Employees.forUser(user);
    assertMine(emp, fileId, 'daily');
    var fp = fingerprint(fileId);
    if (ext(fp.name) !== 'xlsx') throw userError_('Daily reports must be .xlsx workbooks. Open the file in Excel and use Save As › Excel Workbook (.xlsx).');
    var parts = readPackage(DriveApp.getFileById(fileId).getBlob());
    var described = XlsxExtract.describeWorkbook(parts, emp.dateCell || null);
    var sst = XlsxExtract.sharedStrings(parts);
    var sheets = described.sheets.map(function (s) {
      return {
        index: s.index, name: s.name, layout: s.info.layout, nameDate: s.info.nameDate || '',
        cellDate: s.info.cellDate || '', date: s.info.effectiveDate || '', issues: s.info.issues,
        preview: s.isWorksheet ? XlsxExtract.previewSheet(parts, s.index, 8, sst) : []
      };
    });
    return {
      file: { id: fp.id, name: fp.name, size: fp.size, modified: fp.modified, modifiedText: fmtDateTime_(new Date(fp.modified)) },
      kind: described.kind, sheets: sheets, conflicts: conflictCopies(fileId), today: todayIst_(), reportDate: Status.context().reportDate
    };
  }

  function nextVersion(empId, category, matcher) {
    var prev = Db.find('Publications', function (p) {
      return p.employeeId === empId && p.category === category && matcher(p);
    });
    var v = 0;
    prev.forEach(function (p) { v = Math.max(v, Number(p.version || 0)); });
    return { version: v + 1, previous: prev.filter(function (p) { return p.status === 'live'; }) };
  }

  function monthFolder(parentId, ddmmyyyy) {
    var p = ddmmyyyy.split('-');
    return getOrCreateChildFolder_(DriveApp.getFolderById(parentId), p[2] + '-' + p[1]);
  }

  function requireFresh(args, fp) {
    if (!args.confirmSaved) throw userError_('Tick "The save time shown matches my last Ctrl+S" before publishing.');
    if (args.seenModified && args.seenModified !== fp.modified) {
      throw userError_('The file changed in Drive after you checked it (now saved at ' +
        fmtDateTime_(new Date(fp.modified)) + '). Click "Check file" again.');
    }
  }

  /** Step 2 of a daily publish. */
  function publishDaily(user, args) {
    var emp = Employees.forUser(user);
    assertMine(emp, args.fileId, 'daily');
    var date = normDate_(args.reportDate);
    return Db.withLock(function () {
      var fp = fingerprint(args.fileId);
      requireFresh(args, fp);
      var original = DriveApp.getFileById(args.fileId).getBlob();
      var parts = readPackage(original);
      var described = XlsxExtract.describeWorkbook(parts, emp.dateCell || null);
      var sheet = described.sheets[Number(args.sheetIndex)];
      if (!sheet || !sheet.isWorksheet || sheet.info.layout === 'weekly') throw userError_('Choose a daily report sheet.');
      if (sheet.name !== args.sheetName) throw userError_('The workbook changed since you checked it. Click "Check file" again.');

      var info = sheet.info;
      var matchesDate = info.nameDate === date || info.cellDate === date || info.effectiveDate === date;
      if (!matchesDate) {
        throw userError_('Sheet "' + sheet.name.trim() + '" is not for ' + date + ' (name says ' + (info.nameDate || '—') +
          ', Date cell says ' + (info.cellDate || '—') + '). Choose the right sheet or date.');
      }
      var notes = [];
      if (info.nameDate && info.cellDate && info.nameDate !== info.cellDate) {
        if (!args.mismatchConfirmed) {
          throw userError_('MISMATCH: The sheet name says ' + info.nameDate + ' but the Date cell says ' + info.cellDate +
            '. Confirm which date this report is for.');
        }
        notes.push('Employee confirmed date ' + date + ' (name ' + info.nameDate + ', Date cell ' + info.cellDate + ')');
      }
      var same = XlsxExtract.findSheetsForDate(described, date);
      if (same.length > 1) notes.push('Chosen from ' + same.length + ' sheets for this date: "' + sheet.name.trim() + '"');

      var result = XlsxExtract.extractSheet(parts, sheet.index);
      var check = XlsxExtract.verifyExtraction(parts, result.parts, sheet.index);
      if (!check.ok) throw new Error('Extraction check failed: ' + check.problems.join('; '));
      var warnings = [];
      if (result.report.crossSheetFormulas.length) {
        warnings.push('This sheet has formulas that refer to other sheets; they cannot calculate in the one-date file: ' +
          result.report.crossSheetFormulas.slice(0, 3).join(' | '));
      }

      var ver = nextVersion(emp.id, 'daily', function (p) { return p.reportDate === date; });
      var pubFolders = Employees.folders(emp).published;
      var fileName = cleanName_(emp.code + ' Daily Report ' + date + ' v' + ver.version) + '.xlsx';
      var out = monthFolder(pubFolders.daily, date).createFile(writePackage(result.parts, fileName));

      // Complete workbook: keep ONE latest published copy per employee, byte-for-byte.
      var wbName = cleanName_(emp.code + ' Daily Workbook (latest published)') + '.xlsx';
      var wbId = emp.publishedWorkbookId;
      var wbExists = false;
      if (wbId) { try { wbExists = !DriveApp.getFileById(wbId).isTrashed(); } catch (e) { wbExists = false; } }
      if (wbExists) {
        Drive.Files.update({ name: wbName }, wbId, original.copyBlob());
      } else {
        wbId = DriveApp.getFolderById(pubFolders.daily).createFile(original.copyBlob().setName(wbName)).getId();
      }

      ver.previous.forEach(function (p) { Db.update('Publications', 'id', p.id, { status: 'superseded' }); });
      var pub = {
        id: newId_(), employeeId: emp.id, category: 'daily', reportDate: date, version: ver.version,
        sourceFileId: fp.id, sourceName: fp.name, sourceModified: fp.modified, sourceSize: fp.size,
        sheetName: sheet.name, note: notes.join('; '), fileId: out.getId(), fileName: fileName,
        publishedBy: user.username, publishedAt: nowIso_(), status: 'live'
      };
      Db.insert('Publications', pub);
      var empPatch = { publishedWorkbookId: wbId, publishedWorkbookAt: nowIso_() };
      if (!emp.dailyWorkbookId) empPatch.dailyWorkbookId = fp.id;
      Db.update('Employees', 'id', emp.id, empPatch);
      Audit.log(user, ver.version > 1 ? 'republish' : 'publish', 'daily ' + date + ' ' + emp.code,
        'sheet "' + sheet.name + '" v' + ver.version + (notes.length ? '; ' + notes.join('; ') : ''));
      return { version: ver.version, date: date, sheet: sheet.name, warnings: warnings, notes: notes,
               publishedAt: fmtDateTime_(new Date()) };
    });
  }

  function hasMacros(blob) {
    try {
      return Utilities.unzip(blob.copyBlob().setContentType('application/zip')).some(function (b) {
        return /vbaProject\.bin$/i.test(b.getName());
      });
    } catch (e) { return false; }
  }

  /** Checks the file really is the type its name says (first bytes), and has no macros. */
  function validateFile(file, allowed) {
    var e = ext(file.getName());
    if (allowed.indexOf(e) < 0) throw userError_('Allowed file types here: ' + allowed.join(', ') + '.');
    var blob = file.getBlob();
    var b = blob.getBytes();
    var sig = function (arr) { return arr.every(function (v, i) { return ((b[i] + 256) % 256) === v; }); };
    var zip = sig([0x50, 0x4B, 0x03, 0x04]), ole = sig([0xD0, 0xCF, 0x11, 0xE0]), pdf = sig([0x25, 0x50, 0x44, 0x46]);
    var ok = (e === 'xlsx' || e === 'docx') ? zip : (e === 'xls' || e === 'doc') ? ole : e === 'pdf' ? pdf : false;
    if (!ok) throw userError_('"' + file.getName() + '" is not a valid .' + e + ' file.');
    if (zip && hasMacros(blob)) throw userError_('Files containing macros cannot be published.');
    if (file.getSize() > 25 * 1024 * 1024) throw userError_('Files larger than 25 MB cannot be published.');
  }

  function publishWeekly(user, args) {
    var emp = Employees.forUser(user);
    assertMine(emp, args.fileId, 'weekly');
    var start = normDate_(args.periodStart);
    if (weekday_(start) !== 1) throw userError_('A reporting week starts on a Monday.');
    var end = addDays_(start, 5);
    return Db.withLock(function () {
      var fp = fingerprint(args.fileId);
      requireFresh(args, fp);
      var file = DriveApp.getFileById(args.fileId);
      validateFile(file, ALLOWED.weekly);
      var note = '';
      if (ext(fp.name) === 'xlsx') {
        var d = XlsxExtract.describeWorkbook(readPackage(file.getBlob()));
        var w = d.sheets.filter(function (s) { return s.info.layout === 'weekly'; })[0];
        var found = w && w.info.period ? w.info.period.split(' to ')[0] : '';
        if (found && found !== start && !args.mismatchConfirmed) {
          throw userError_('MISMATCH: The workbook says the period starts ' + found + ', but you chose ' + start + '. Confirm the week.');
        }
        if (found && found !== start) note = 'Employee confirmed week ' + start + ' (workbook says ' + found + ')';
      }
      var ver = nextVersion(emp.id, 'weekly', function (p) { return p.periodStart === start; });
      var name = cleanName_(emp.code + ' Weekly Report ' + start + ' to ' + end + ' v' + ver.version) + '.' + ext(fp.name);
      var copy = file.makeCopy(name, DriveApp.getFolderById(Employees.folders(emp).published.weekly));
      ver.previous.forEach(function (p) { Db.update('Publications', 'id', p.id, { status: 'superseded' }); });
      Db.insert('Publications', {
        id: newId_(), employeeId: emp.id, category: 'weekly', periodStart: start, periodEnd: end, version: ver.version,
        sourceFileId: fp.id, sourceName: fp.name, sourceModified: fp.modified, sourceSize: fp.size, note: note,
        fileId: copy.getId(), fileName: name, publishedBy: user.username, publishedAt: nowIso_(), status: 'live'
      });
      Audit.log(user, ver.version > 1 ? 'republish' : 'publish', 'weekly ' + start + ' ' + emp.code, 'v' + ver.version);
      return { version: ver.version, periodStart: start, periodEnd: end, publishedAt: fmtDateTime_(new Date()) };
    });
  }

  /** Word documents, letters and any extra categories. */
  function publishDocument(user, args) {
    var emp = Employees.forUser(user);
    var cat = categoryByKey_(args.category);
    if (cat.key === 'daily' || cat.key === 'weekly') throw userError_('Use the daily or weekly publish screen.');
    assertMine(emp, args.fileId, cat.key);
    var title = plainText_(args.title, 150);
    if (!title) throw userError_('Enter a title.');
    var date = normDate_(args.date);
    return Db.withLock(function () {
      var fp = fingerprint(args.fileId);
      requireFresh(args, fp);
      var file = DriveApp.getFileById(args.fileId);
      validateFile(file, ALLOWED.doc);
      var ver = nextVersion(emp.id, cat.key, function (p) { return p.sourceFileId === fp.id; });
      var name = cleanName_(emp.code + ' ' + date + ' ' + title + ' v' + ver.version).slice(0, 150) + '.' + ext(fp.name);
      var copy = file.makeCopy(name, DriveApp.getFolderById(Employees.folders(emp).published[cat.key]));
      ver.previous.forEach(function (p) { Db.update('Publications', 'id', p.id, { status: 'superseded' }); });
      Db.insert('Publications', {
        id: newId_(), employeeId: emp.id, category: cat.key, reportDate: date, title: title,
        reference: plainText_(args.reference, 100), version: ver.version, sourceFileId: fp.id, sourceName: fp.name,
        sourceModified: fp.modified, sourceSize: fp.size, fileId: copy.getId(), fileName: name,
        publishedBy: user.username, publishedAt: nowIso_(), status: 'live'
      });
      Audit.log(user, ver.version > 1 ? 'republish' : 'publish', cat.label + ' ' + emp.code, title + ' v' + ver.version);
      return { version: ver.version, title: title, publishedAt: fmtDateTime_(new Date()) };
    });
  }

  /** Hides a published version from police. The file and record are kept. */
  function withdraw(admin, pubId, reason) {
    if (!cleanName_(reason)) throw userError_('Give a reason for withdrawing.');
    return Db.withLock(function () {
      var p = Db.get('Publications', 'id', pubId);
      if (!p) throw userError_('Publication not found.');
      if (p.status === 'withdrawn') throw userError_('Already withdrawn.');
      Db.update('Publications', 'id', pubId, { status: 'withdrawn', withdrawnBy: admin.username, withdrawnAt: nowIso_(), withdrawReason: cleanName_(reason) });
      Audit.log(admin, 'withdraw', p.category + ' ' + (p.reportDate || p.periodStart || p.title), reason);
      return true;
    });
  }

  function registerWorkbook(user, fileId) {
    var emp = Employees.forUser(user);
    assertMine(emp, fileId, 'daily');
    return Db.withLock(function () {
      Db.update('Employees', 'id', emp.id, { dailyWorkbookId: fileId });
      Audit.log(user, 'workbook_registered', emp.code, DriveApp.getFileById(fileId).getName());
      return true;
    });
  }

  return { listMyFiles: listMyFiles, inspectWorkbook: inspectWorkbook, publishDaily: publishDaily,
           publishWeekly: publishWeekly, publishDocument: publishDocument, withdraw: withdraw,
           registerWorkbook: registerWorkbook, readPackage: readPackage };
})();

// ===== Portal.gs =====
/**
 * ReportHub – submission statuses and the police portal's server functions.
 * Every portal function calls Access.police() before reading anything.
 */

var Status = (function () {

  var LABELS = {
    published: 'Published', pending: 'Pending', not_submitted: 'Not submitted', missing: 'Missing',
    leave: 'Leave', holiday: 'Holiday', not_required: 'Not a working day', future: '—'
  };

  function context() {
    var holidays = Db.all('Holidays');
    var c = {
      today: todayIst_(),
      nowMin: nowMinutesIst_(),
      cutoffMin: hhmmToMinutes_(Settings.get('daily_cutoff')),
      workingDays: String(Settings.get('working_days') || '1,2,3,4,5,6').split(',').map(Number),
      dueDays: Number(Settings.get('weekly_due_days_after_monday') || 7),
      holidays: holidays
    };
    c.reportDate = prevWorkingDay(c, c.today);
    return c;
  }

  /** Next / previous working day by the team calendar (skips non-working days and holidays). */
  function nextWorkingDay(ctx, date) {
    var d = date;
    for (var i = 0; i < 31; i++) { d = addDays_(d, 1); if (dayType(ctx, null, d) === 'working') return d; }
    return addDays_(date, 1);
  }
  function prevWorkingDay(ctx, date) {
    var d = date;
    for (var i = 0; i < 31; i++) { d = addDays_(d, -1); if (dayType(ctx, null, d) === 'working') return d; }
    return addDays_(date, -1);
  }

  /** A daily report for a date is due at the cut-off time on the next working day. */
  function dailyDue(ctx, date) {
    var due = nextWorkingDay(ctx, date);
    var cmp = dateKey_(ctx.today) - dateKey_(due);
    return { date: due, overdue: cmp > 0 || (cmp === 0 && ctx.nowMin >= ctx.cutoffMin) };
  }

  function employedOn(emp, date) {
    var k = dateKey_(date);
    if (emp.joinedOn && dateKey_(emp.joinedOn) > k) return false;
    if (emp.leftOn && dateKey_(emp.leftOn) < k) return false;
    return true;
  }

  function dayType(ctx, emp, date) {
    var h = ctx.holidays;
    if (h.some(function (x) { return x.type === 'holiday' && x.date === date; })) return 'holiday';
    if (emp && h.some(function (x) { return x.type === 'leave' && x.date === date && x.employeeId === emp.id; })) return 'leave';
    var wd = weekday_(date);
    var working = ctx.workingDays.indexOf(wd) >= 0 ||
      h.some(function (x) { return x.type === 'working_sunday' && x.date === date; });
    return working ? 'working' : 'not_required';
  }

  /** emp, date, live publication (or null), workbookChangedToday (bool or null if unknown). */
  function daily(ctx, emp, date, pub, changedToday) {
    var code;
    if (pub) code = 'published';
    else {
      var t = dayType(ctx, emp, date);
      if (t !== 'working') code = t;
      else {
        var cmp = dateKey_(date) - dateKey_(ctx.today);
        if (cmp > 0) code = 'future';
        else if (dailyDue(ctx, date).overdue) code = 'missing';
        else code = changedToday ? 'pending' : 'not_submitted';
      }
    }
    return { code: code, label: LABELS[code] };
  }

  function weekly(ctx, monday, pub, changedThisWeek) {
    var code;
    if (pub) code = 'published';
    else if (dateKey_(monday) > dateKey_(ctx.today)) code = 'future';
    else {
      var due = addDays_(monday, ctx.dueDays);
      var dueCmp = dateKey_(ctx.today) - dateKey_(due);
      var overdue = dueCmp > 0 || (dueCmp === 0 && ctx.nowMin >= ctx.cutoffMin);
      code = overdue ? 'missing' : (changedThisWeek ? 'pending' : 'not_submitted');
    }
    return { code: code, label: LABELS[code] };
  }

  return { context: context, daily: daily, weekly: weekly, employedOn: employedOn, dayType: dayType, LABELS: LABELS,
           nextWorkingDay: nextWorkingDay, prevWorkingDay: prevWorkingDay, dailyDue: dailyDue };
})();

var Portal = (function () {

  function visibleEmployeesFor(dateFrom, dateTo) {
    return Employees.list(true).filter(function (e) {
      if (e.status === 'active') return true;
      // Former employees appear for dates when they were employed.
      return !e.leftOn || dateKey_(e.leftOn) >= dateKey_(dateFrom);
    }).filter(function (e) { return !dateTo || !e.joinedOn || dateKey_(e.joinedOn) <= dateKey_(dateTo); });
  }

  function livePubs(pred) {
    return Db.find('Publications', function (p) { return p.status === 'live' && pred(p); });
  }

  function pubSummary(p) {
    if (!p) return null;
    return { id: p.id, version: p.version, sheetName: p.sheetName, publishedAt: fmtDateTime_(new Date(p.publishedAt)),
             note: p.note, title: p.title, reference: p.reference, date: p.reportDate,
             periodStart: p.periodStart, periodEnd: p.periodEnd, fileName: p.fileName };
  }

  function changedSince(fileOrFolderId, isFolder, sinceMs) {
    if (!fileOrFolderId) return false;
    try {
      if (!isFolder) return DriveApp.getFileById(fileOrFolderId).getLastUpdated().getTime() >= sinceMs;
      var it = DriveApp.getFolderById(fileOrFolderId).getFiles();
      while (it.hasNext()) if (it.next().getLastUpdated().getTime() >= sinceMs) return true;
    } catch (e) { /* file gone: treat as unchanged */ }
    return false;
  }

  function msOf(ddmmyyyy) {
    var p = ddmmyyyy.split('-').map(Number);
    return Date.UTC(p[2], p[1] - 1, p[0]) - 330 * 60000;
  }

  function init() {
    var ctx = Status.context();
    return {
      title: Settings.get('portal_title'), today: ctx.today, reportDate: ctx.reportDate, mode: Access.mode(),
      employees: Employees.list(true).map(function (e) {
        return { id: e.id, code: e.code, name: e.name, designation: e.designation, active: e.status === 'active',
                 hasWorkbook: !!e.publishedWorkbookId, workbookAt: e.publishedWorkbookAt ? fmtDateTime_(new Date(e.publishedWorkbookAt)) : '' };
      }),
      categories: categoryList_().map(function (c) { return { key: c.key, label: c.label }; }),
      cutoff: Settings.get('daily_cutoff')
    };
  }

  /** One row per employee for a date: status, publication, complete-workbook availability. */
  function day(date) {
    date = normDate_(date);
    var ctx = Status.context();
    var due = Status.dailyDue(ctx, date);
    var open = dateKey_(date) <= dateKey_(ctx.today) && !due.overdue;   // still within its deadline
    var since = msOf(date);
    return {
      date: date, due: due.date + ' ' + Settings.get('daily_cutoff'), weekday: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][weekday_(date)],
      dayType: Status.dayType(ctx, null, date),
      rows: visibleEmployeesFor(date, date).filter(function (e) { return Status.employedOn(e, date); }).map(function (e) {
        var pub = livePubs(function (p) { return p.employeeId === e.id && p.category === 'daily' && p.reportDate === date; })[0] || null;
        var changed = open && !pub ? changedSince(e.dailyWorkbookId, false, since) : false;
        return { employeeId: e.id, code: e.code, name: e.name, active: e.status === 'active',
                 status: Status.daily(ctx, e, date, pub, changed), pub: pubSummary(pub), hasWorkbook: !!e.publishedWorkbookId };
      })
    };
  }

  function week(anyDate) {
    var monday = mondayOf_(normDate_(anyDate));
    var saturday = addDays_(monday, 5);
    var ctx = Status.context();
    return {
      monday: monday, saturday: saturday, due: addDays_(monday, ctx.dueDays) + ' ' + Settings.get('daily_cutoff'),
      rows: visibleEmployeesFor(monday, saturday).map(function (e) {
        var pub = livePubs(function (p) { return p.employeeId === e.id && p.category === 'weekly' && p.periodStart === monday; })[0] || null;
        var weeklyFolder = (Employees.folders(e).working || {}).weekly;
        var changed = !pub && dateKey_(monday) <= dateKey_(ctx.today) ? changedSince(weeklyFolder, true, msOf(monday)) : false;
        return { employeeId: e.id, code: e.code, name: e.name, active: e.status === 'active',
                 status: Status.weekly(ctx, monday, pub, changed), pub: pubSummary(pub) };
      })
    };
  }

  /** Published documents with filters: category, employeeId, from, to (dd-mm-yyyy), q (text). */
  function list(f) {
    f = f || {};
    var from = f.from ? dateKey_(normDate_(f.from)) : 0;
    var to = f.to ? dateKey_(normDate_(f.to)) : 99999999;
    var q = String(f.q || '').toLowerCase();
    var emps = {};
    Employees.list(true).forEach(function (e) { emps[e.id] = e; });
    var cats = {};
    categoryList_().forEach(function (c) { cats[c.key] = c.label; });
    return livePubs(function (p) {
      if (f.category && p.category !== f.category) return false;
      if (f.employeeId && p.employeeId !== f.employeeId) return false;
      var k = dateKey_(p.reportDate || p.periodStart);
      if (k < from || k > to) return false;
      if (q) {
        var e = emps[p.employeeId] || {};
        var hay = [p.title, p.reference, p.fileName, e.name, e.code, p.reportDate, p.periodStart].join(' ').toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    }).map(function (p) {
      var e = emps[p.employeeId] || {};
      var s = pubSummary(p);
      s.category = p.category; s.categoryLabel = cats[p.category] || p.category;
      s.employeeId = p.employeeId; s.code = e.code; s.name = e.name;
      s.sortKey = dateKey_(p.reportDate || p.periodStart) * 10000 + Number(p.version || 0);
      return s;
    }).sort(function (a, b) { return b.sortKey - a.sortKey; }).slice(0, 500);
  }

  function downloadName(e, p) {
    var who = cleanName_(e.code + ' ' + e.name);
    var x = (String(p.fileName).match(/\.([a-z0-9]+)$/i) || [, 'xlsx'])[1];
    if (p.category === 'daily') return who + ' - Daily Report ' + p.reportDate + '.' + x;
    if (p.category === 'weekly') return who + ' - Weekly Report ' + p.periodStart + ' to ' + p.periodEnd + '.' + x;
    return who + ' - ' + cleanName_(p.title).slice(0, 80) + ' (' + p.reportDate + ').' + x;
  }

  /** Returns one file as base64. what = {pubId} or {workbookOf: employeeId}. */
  function download(who, what) {
    var fileId, name, target;
    if (what.pubId) {
      var p = Db.get('Publications', 'id', what.pubId);
      if (!p || p.status === 'withdrawn') throw userError_('This document is not available.');
      var e = Employees.get(p.employeeId);
      fileId = p.fileId; name = downloadName(e, p);
      target = p.category + ' ' + (p.reportDate || p.periodStart) + ' ' + e.code + ' v' + p.version;
    } else if (what.workbookOf) {
      var emp = Employees.get(what.workbookOf);
      if (!emp.publishedWorkbookId) throw userError_('No complete workbook has been published for ' + emp.name + ' yet.');
      fileId = emp.publishedWorkbookId;
      name = cleanName_(emp.code + ' ' + emp.name) + ' - Daily Workbook (complete, published ' +
        fmtDate_(new Date(emp.publishedWorkbookAt)) + ').xlsx';
      target = 'complete workbook ' + emp.code;
    } else {
      throw userError_('Nothing to download.');
    }
    var file = DriveApp.getFileById(fileId);
    if (file.isTrashed()) throw userError_('The published file is missing. The admin has been told.');
    var blob = file.getBlob();
    Audit.log(who.user || who, 'download', target, name);
    return { name: name, mime: blob.getContentType() || 'application/octet-stream',
             data: Utilities.base64Encode(blob.getBytes()), size: file.getSize() };
  }

  function logBulk(who, info) {
    Audit.log(who.user || who, 'bulk_zip', String(info.title || '').slice(0, 100),
      'included ' + (info.included || 0) + ', missing ' + (info.missing || 0) + (info.missingNames ? ': ' + info.missingNames : ''));
    return true;
  }

  return { init: init, day: day, week: week, list: list, download: download, logBulk: logBulk };
})();

// ===== Admin.gs =====
/**
 * ReportHub – Admin panel and employee dashboard server functions.
 */

var Admin = (function () {

  function dashboard() {
    var ctx = Status.context();
    var today = Portal.day(ctx.reportDate);
    var wk = Portal.week(ctx.today);
    var emps = Employees.list(true);
    var pubs = Db.all('Publications');
    var labels = {};
    categoryList_().forEach(function (c) { labels[c.key] = c.label; });
    var recent = pubs.slice().sort(function (a, b) { return b.publishedAt.localeCompare(a.publishedAt); }).slice(0, 10)
      .map(function (p) {
        var e = Db.get('Employees', 'id', p.employeeId) || {};
        return { code: e.code, name: e.name, category: labels[p.category] || p.category, date: p.reportDate || p.periodStart, title: p.title,
                 version: p.version, status: p.status, at: fmtDateTime_(new Date(p.publishedAt)), by: p.publishedBy };
      });
    var count = function (rows, code) { return rows.filter(function (r) { return r.status.code === code; }).length; };
    var storage = 0;
    try { storage = DriveApp.getStorageUsed(); } catch (e) { storage = 0; }
    return {
      totalEmployees: emps.length,
      activeEmployees: emps.filter(function (e) { return e.status === 'active'; }).length,
      today: { date: today.date, due: today.due, dayType: today.dayType, published: count(today.rows, 'published'),
               expected: today.rows.filter(function (r) { return ['published', 'pending', 'not_submitted', 'missing'].indexOf(r.status.code) >= 0; }).length,
               missing: today.rows.filter(function (r) { return r.status.code === 'missing'; }).map(function (r) { return r.code + ' ' + r.name; }),
               pending: today.rows.filter(function (r) { return r.status.code === 'pending' || r.status.code === 'not_submitted'; }).map(function (r) { return r.code + ' ' + r.name; }) },
      week: { monday: wk.monday, saturday: wk.saturday, published: count(wk.rows, 'published'), total: wk.rows.length,
              missing: wk.rows.filter(function (r) { return r.status.code === 'missing'; }).map(function (r) { return r.code + ' ' + r.name; }) },
      recent: recent,
      storageMb: Math.round(storage / 1048576),
      policeAccess: Access.mode(),
      backup: { lastRun: Settings.get('backup_last_run'), status: Settings.get('backup_last_status'),
                sizeMb: Settings.get('backup_size_mb'), retentionDays: Settings.get('backup_retention_days') },
      maintenance: { lastRun: Settings.get('maintenance_last_run'), status: Settings.get('maintenance_last_status') }
    };
  }

  function employees() {
    var users = Db.all('Users');
    return Employees.list(true).map(function (e) {
      var u = users.filter(function (x) { return x.employeeId === e.id; })[0] || {};
      return { id: e.id, code: e.code, name: e.name, designation: e.designation, status: e.status,
               username: u.username || '', role: u.role || '', dateCell: e.dateCell, joinedOn: e.joinedOn, leftOn: e.leftOn,
               folderUrl: 'https://drive.google.com/drive/folders/' + e.workingFolderId, sortOrder: e.sortOrder };
    });
  }

  function users() {
    return Db.all('Users').map(function (u) {
      return { id: u.id, username: u.username, displayName: u.displayName, role: u.role, status: u.status,
               employeeId: u.employeeId, lastLogin: u.lastLogin ? fmtDateTime_(new Date(u.lastLogin)) : '',
               locked: !!(u.lockedUntil && new Date(u.lockedUntil) > new Date()) };
    });
  }

  /** Creates a login that is not tied to an employee: a second admin or a Police Viewer. */
  function createUser(admin, data) {
    var username = String(data.username || '').trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,30}$/.test(username)) throw userError_('Username: 3–30 letters, numbers, dot, dash or underscore.');
    var role = data.role === 'super_admin' ? 'super_admin' : data.role === 'police' ? 'police' : null;
    if (!role) throw userError_('Choose Super Admin or Police Viewer.');
    return Db.withLock(function () {
      if (Db.get('Users', 'username', username)) throw userError_('That username is already taken.');
      var temp = Auth.tempPassword();
      Db.insert('Users', { id: newId_(), username: username, displayName: cleanName_(data.displayName) || username,
        role: role, employeeId: '', passHash: Auth.makeHash(temp), mustChange: 'yes', status: 'active', failed: 0, createdAt: nowIso_() });
      Audit.log(admin, 'user_added', username, role);
      return { username: username, tempPassword: temp };
    });
  }

  function resetPassword(admin, userId) {
    return Db.withLock(function () {
      var u = Db.get('Users', 'id', userId);
      if (!u) throw userError_('User not found.');
      var temp = Auth.tempPassword();
      Db.update('Users', 'id', userId, { passHash: Auth.makeHash(temp), mustChange: 'yes', failed: 0, lockedUntil: '' });
      Auth.endSessionsFor(userId);
      Audit.log(admin, 'password_reset_by_admin', u.username, '');
      return { username: u.username, tempPassword: temp };
    });
  }

  function setUserStatus(admin, userId, active) {
    return Db.withLock(function () {
      var u = Db.get('Users', 'id', userId);
      if (!u) throw userError_('User not found.');
      if (u.id === admin.id && !active) throw userError_('You cannot deactivate your own account.');
      if (!active && u.role === 'super_admin') {
        var others = Db.find('Users', function (x) { return x.role === 'super_admin' && x.status === 'active' && x.id !== u.id; });
        if (!others.length) throw userError_('At least one active Super Admin is required.');
      }
      Db.update('Users', 'id', userId, { status: active ? 'active' : 'inactive' });
      if (!active) Auth.endSessionsFor(userId);
      Audit.log(admin, active ? 'user_activated' : 'user_deactivated', u.username, '');
      return true;
    });
  }

  var EDITABLE = ['portal_title', 'admin_email', 'daily_cutoff', 'weekly_due_days_after_monday', 'working_days',
                  'session_hours', 'idle_minutes', 'backup_retention_days'];

  function settings() {
    var out = {};
    EDITABLE.concat(['police_access', 'approval_name', 'approval_designation', 'approval_reference', 'approval_date'])
      .forEach(function (k) { out[k] = Settings.get(k); });
    out.categories = categoryList_().map(function (c) { return { key: c.key, label: c.label, extra: !!c.extra }; });
    out.webAppUrl = ScriptApp.getService().getUrl();
    return out;
  }

  function saveSettings(admin, data) {
    return Db.withLock(function () {
      var changed = [];
      EDITABLE.forEach(function (k) {
        if (data[k] === undefined) return;
        var v = String(data[k]).trim();
        if (k === 'daily_cutoff' && !/^([01]\d|2[0-3]):[0-5]\d$/.test(v)) throw userError_('Cut-off time must be HH:MM, e.g. 13:00.');
        if (k === 'backup_retention_days' && ['30', '90', '180', '365', '0'].indexOf(v) < 0) throw userError_('Retention must be 30, 90, 180, 365 days, or 0 for keep everything.');
        if ((k === 'session_hours' || k === 'idle_minutes' || k === 'weekly_due_days_after_monday') && !(Number(v) > 0)) throw userError_(k + ' must be a positive number.');
        if (k === 'working_days' && !/^[0-6](,[0-6])*$/.test(v)) throw userError_('Working days must look like 1,2,3,4,5,6.');
        if (k === 'admin_email' && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v)) throw userError_('Enter a valid email address.');
        if (Settings.get(k) !== v) { Settings.set(k, v); changed.push(k + '=' + v); }
      });
      if (changed.length) Audit.log(admin, 'settings_changed', changed.length + ' setting(s)', changed.join('; '));
      return settings();
    });
  }

  function holidays() {
    return Db.all('Holidays').slice().sort(function (a, b) { return dateKey_(b.date) - dateKey_(a.date); });
  }

  function addHoliday(admin, data) {
    var type = ['holiday', 'leave', 'working_sunday'].indexOf(data.type) >= 0 ? data.type : null;
    if (!type) throw userError_('Choose holiday, leave or working Sunday.');
    var date = normDate_(data.date);
    if (type === 'working_sunday' && weekday_(date) !== 0) throw userError_(date + ' is not a Sunday.');
    if (type === 'leave' && !data.employeeId) throw userError_('Choose the employee on leave.');
    return Db.withLock(function () {
      var row = { id: newId_(), date: date, type: type, employeeId: type === 'leave' ? data.employeeId : '', label: cleanName_(data.label) };
      Db.insert('Holidays', row);
      Audit.log(admin, 'calendar_added', type + ' ' + date, row.label);
      return row;
    });
  }

  function removeHoliday(admin, id) {
    return Db.withLock(function () {
      var h = Db.get('Holidays', 'id', id);
      Db.remove('Holidays', 'id', id);
      Audit.log(admin, 'calendar_removed', h ? h.type + ' ' + h.date : id, '');
      return true;
    });
  }

  function publications(f) {
    f = f || {};
    var labels = {};
    categoryList_().forEach(function (c) { labels[c.key] = c.label; });
    var emps = {};
    Employees.list(true).forEach(function (e) { emps[e.id] = e; });
    return Db.all('Publications').filter(function (p) {
      return (!f.employeeId || p.employeeId === f.employeeId) && (!f.category || p.category === f.category) &&
             (!f.status || p.status === f.status);
    }).map(function (p) {
      var e = emps[p.employeeId] || {};
      return { id: p.id, code: e.code, name: e.name, category: labels[p.category] || p.category, date: p.reportDate || p.periodStart,
               title: p.title, version: p.version, status: p.status, sheetName: p.sheetName, note: p.note,
               publishedAt: fmtDateTime_(new Date(p.publishedAt)), publishedBy: p.publishedBy,
               withdrawReason: p.withdrawReason, sortAt: p.publishedAt };
    }).sort(function (a, b) { return b.sortAt.localeCompare(a.sortAt); }).slice(0, 1000);
  }

  function audit(f) {
    f = f || {};
    var from = f.from ? dateKey_(normDate_(f.from)) : 0;
    var to = f.to ? dateKey_(normDate_(f.to)) : 99999999;
    var q = String(f.q || '').toLowerCase();
    return Db.all('Audit').filter(function (a) {
      var k = dateKey_(fmtDate_(new Date(a.at)));
      if (k < from || k > to) return false;
      if (f.action && a.action !== f.action) return false;
      if (q && [a.username, a.action, a.target, a.details].join(' ').toLowerCase().indexOf(q) < 0) return false;
      return true;
    }).map(function (a) {
      return { at: fmtDateTime_(new Date(a.at)), username: a.username, role: a.role, action: a.action, target: a.target, details: a.details, sortAt: a.at };
    }).sort(function (a, b) { return b.sortAt.localeCompare(a.sortAt); }).slice(0, 2000);
  }

  return { dashboard: dashboard, employees: employees, users: users, createUser: createUser,
           resetPassword: resetPassword, setUserStatus: setUserStatus, settings: settings, saveSettings: saveSettings,
           holidays: holidays, addHoliday: addHoliday, removeHoliday: removeHoliday, publications: publications, audit: audit };
})();

/** Employee's own dashboard: this month's daily statuses, this week's weekly status, my publications. */
function employeeDashboard_(user) {
  var emp = Employees.forUser(user);
  var ctx = Status.context();
  var p = ctx.today.split('-');
  var first = '01-' + p[1] + '-' + p[2];
  var pubs = Db.find('Publications', function (x) { return x.employeeId === emp.id; });
  var days = [];
  for (var d = first; d.split('-')[1] === p[1]; d = addDays_(d, 1)) {
    if (dateKey_(d) > dateKey_(ctx.today)) break;
    var pub = pubs.filter(function (x) { return x.category === 'daily' && x.status === 'live' && x.reportDate === d; })[0] || null;
    var st = Status.daily(ctx, emp, d, pub, null);
    days.push({ date: d, status: st, version: pub ? pub.version : '' });
  }
  var wk = Portal.week(ctx.today).rows.filter(function (r) { return r.employeeId === emp.id; })[0];
  var cats = {};
  categoryList_().forEach(function (c) { cats[c.key] = c.label; });
  var mine = pubs.slice().sort(function (a, b) { return b.publishedAt.localeCompare(a.publishedAt); }).slice(0, 50).map(function (x) {
    return { category: cats[x.category] || x.category, date: x.reportDate || (x.periodStart + ' to ' + x.periodEnd), title: x.title,
             version: x.version, status: x.status, at: fmtDateTime_(new Date(x.publishedAt)), sheetName: x.sheetName, note: x.note };
  });
  var workbook = null;
  if (emp.dailyWorkbookId) {
    try {
      var f = DriveApp.getFileById(emp.dailyWorkbookId);
      workbook = { id: f.getId(), name: f.getName(), savedAt: fmtDateTime_(f.getLastUpdated()) };
    } catch (e) { workbook = null; }
  }
  return {
    employee: { code: emp.code, name: emp.name, designation: emp.designation,
                folderPath: 'G:\\My Drive\\ReportHub\\TEAM REPORTS\\' + Employees.folderName(emp) },
    today: ctx.today, reportDate: ctx.reportDate, reportDue: Status.dailyDue(ctx, ctx.reportDate).date, cutoff: Settings.get('daily_cutoff'), days: days, week: wk || null, publications: mine, workbook: workbook,
    categories: categoryList_().map(function (c) { return { key: c.key, label: c.label }; })
  };
}

// ===== Maintenance.gs =====
/**
 * ReportHub – nightly maintenance (team Gmail). Scheduled by installTriggers().
 *  1. Every live published file must still exist.
 *  2. Nothing under the ReportHub folder may be shared publicly or with anyone except the two Gmails.
 *  3. Expired sessions are removed.
 * Problems are emailed to the admin Gmail and shown on the Admin dashboard.
 */

function nightlyMaintenance() {
  var problems = [];
  var started = new Date();

  // 1. Published files present
  var missing = [];
  Db.all('Publications').forEach(function (p) {
    if (p.status === 'withdrawn') return;
    try {
      if (DriveApp.getFileById(p.fileId).isTrashed()) missing.push(p);
    } catch (e) { missing.push(p); }
  });
  if (missing.length) {
    problems.push(missing.length + ' published file(s) missing: ' + missing.slice(0, 10).map(function (p) {
      return p.fileName;
    }).join(', ') + '. Restore them from Trash or run restoreMissingPublished() in the backup project.');
  }

  // 2. Sharing check
  var allowed = [String(Settings.get('admin_email')).toLowerCase(), String(Settings.get('team_gmail')).toLowerCase()];
  var fixed = [];
  walkFolder_(DriveApp.getFolderById(Settings.get('root_id')), function (item, isFolder) {
    var access;
    try { access = item.getSharingAccess(); } catch (e) { return; }
    if (access !== DriveApp.Access.PRIVATE) {
      item.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
      fixed.push(item.getName() + ' (was ' + access + ')');
    }
    if (isFolder) {
      item.getEditors().concat(item.getViewers()).forEach(function (u) {
        var em = String(u.getEmail()).toLowerCase();
        if (em && allowed.indexOf(em) < 0) {
          problems.push('Folder "' + item.getName() + '" is also shared with ' + em + '. Remove that sharing in Drive if it is not intended.');
        }
      });
    }
  });
  if (fixed.length) problems.push('Public sharing removed from: ' + fixed.slice(0, 20).join(', '));

  // 3. Expired sessions
  Db.withLock(function () {
    var now = Date.now();
    Db.find('Sessions', function (s) { return new Date(s.expiresAt).getTime() < now; }).forEach(function (s) {
      Db.remove('Sessions', 'tokenHash', s.tokenHash);
    });
  });

  var status = problems.length ? 'ATTENTION: ' + problems.join(' | ') : 'OK';
  Db.withLock(function () {
    Settings.set('maintenance_last_run', fmtDateTime_(started));
    Settings.set('maintenance_last_status', status.slice(0, 1000));
  });
  Audit.log({ username: 'system', role: 'system' }, 'maintenance', problems.length ? 'issues' : 'ok', status.slice(0, 500));
  if (problems.length) {
    MailApp.sendEmail(Settings.get('admin_email'), 'ReportHub: nightly check needs attention',
      'The nightly ReportHub check found:\n\n- ' + problems.join('\n- ') + '\n\nOpen the Admin panel for details.');
  }
  return status;
}

function walkFolder_(folder, fn) {
  fn(folder, true);
  var files = folder.getFiles();
  while (files.hasNext()) fn(files.next(), false);
  var subs = folder.getFolders();
  while (subs.hasNext()) walkFolder_(subs.next(), fn);
}

// ===== Web.gs =====
/**
 * ReportHub – web entry point and the single API used by the page.
 * The page calls google.script.run.api(action, token, args) and gets {ok, data} or {ok:false, error, code}.
 */

function doGet(e) {
  var p = (e && e.parameter) || {};
  var t = HtmlService.createTemplateFromFile('Index');
  t.page = ['staff', 'reset'].indexOf(p.page) >= 0 ? p.page : 'portal';
  t.baseUrl = ScriptApp.getService().getUrl();
  t.resetToken = p.page === 'reset' ? String(p.t || '').replace(/[^a-zA-Z0-9]/g, '') : '';
  var title = 'ReportHub';
  try { title = Settings.get('portal_title') || title; } catch (err) { /* not set up yet */ }
  return t.evaluate()
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

var ROLES = {
  ADMIN: ['super_admin'],
  STAFF: ['super_admin', 'employee'],
  ANY: ['super_admin', 'employee', 'police']
};

/**
 * Every action declares who may call it:
 *   public  – anyone (sign-in, closed-portal check)
 *   police  – passes Access.police() (respects the ON/OFF switch and mode)
 *   staff   – signed-in employee or admin
 *   admin   – signed-in Super Admin
 */
var ACTIONS = {
  // ---- public
  'portal.init': { who: 'public', fn: function (u, a, token) {
      var mode = Access.mode();
      if (mode === 'off') return { closed: true, title: Settings.get('portal_title') };
      try { Access.police(token); } catch (e) {
        if (e.message === 'POLICE_LOGIN_REQUIRED') return { loginRequired: mode, title: Settings.get('portal_title') };
        throw e;
      }
      return Portal.init();
    } },
  'police.sharedLogin': { who: 'public', fn: function (u, a) { return { token: Access.sharedLogin(a.password) }; } },
  'auth.login': { who: 'public', fn: function (u, a) { return Auth.login(a.username, a.password, a.roles || null); } },
  'auth.requestReset': { who: 'public', fn: function (u, a) { return Auth.requestAdminReset(a.username); } },
  'auth.completeReset': { who: 'public', fn: function (u, a) { return Auth.completeReset(a.token, a.password); } },

  // ---- police
  'portal.day': { who: 'police', fn: function (w, a) { return Portal.day(a.date); } },
  'portal.week': { who: 'police', fn: function (w, a) { return Portal.week(a.date); } },
  'portal.list': { who: 'police', fn: function (w, a) { return Portal.list(a); } },
  'portal.download': { who: 'police', fn: function (w, a) { return Portal.download(w, a); } },
  'portal.logBulk': { who: 'police', fn: function (w, a) { return Portal.logBulk(w, a); } },

  // ---- any signed-in user
  'auth.me': { who: 'any', fn: function (u) { return Auth.publicUser(u); } },
  'auth.logout': { who: 'any', fn: function (u, a, token) { Auth.logout(token); return true; } },
  'auth.changePassword': { who: 'any', fn: function (u, a) { return Auth.changePassword(u, a.oldPassword, a.newPassword); } },

  // ---- employees (and admins who are also employees)
  'emp.dashboard': { who: 'staff', fn: function (u) { return employeeDashboard_(u); } },
  'emp.files': { who: 'staff', fn: function (u, a) { return Publish.listMyFiles(u, a.category); } },
  'emp.inspect': { who: 'staff', fn: function (u, a) { return Publish.inspectWorkbook(u, a.fileId); } },
  'emp.publishDaily': { who: 'staff', fn: function (u, a) { return Publish.publishDaily(u, a); } },
  'emp.publishWeekly': { who: 'staff', fn: function (u, a) { return Publish.publishWeekly(u, a); } },
  'emp.publishDocument': { who: 'staff', fn: function (u, a) { return Publish.publishDocument(u, a); } },
  'emp.registerWorkbook': { who: 'staff', fn: function (u, a) { return Publish.registerWorkbook(u, a.fileId); } },

  // ---- admin
  'admin.dashboard': { who: 'admin', fn: function () { return Admin.dashboard(); } },
  'admin.employees': { who: 'admin', fn: function () { return Admin.employees(); } },
  'admin.addEmployee': { who: 'admin', fn: function (u, a) { return Employees.create(u, a); } },
  'admin.updateEmployee': { who: 'admin', fn: function (u, a) { return Employees.update(u, a.id, a); } },
  'admin.deactivateEmployee': { who: 'admin', fn: function (u, a) { return Employees.deactivate(u, a.id); } },
  'admin.reactivateEmployee': { who: 'admin', fn: function (u, a) { return Employees.reactivate(u, a.id); } },
  'admin.addCategory': { who: 'admin', fn: function (u, a) { return Employees.addCategory(u, a.label); } },
  'admin.users': { who: 'admin', fn: function () { return Admin.users(); } },
  'admin.createUser': { who: 'admin', fn: function (u, a) { return Admin.createUser(u, a); } },
  'admin.resetPassword': { who: 'admin', fn: function (u, a) { return Admin.resetPassword(u, a.userId); } },
  'admin.setUserStatus': { who: 'admin', fn: function (u, a) { return Admin.setUserStatus(u, a.userId, !!a.active); } },
  'admin.settings': { who: 'admin', fn: function () { return Admin.settings(); } },
  'admin.saveSettings': { who: 'admin', fn: function (u, a) { return Admin.saveSettings(u, a); } },
  'admin.setPoliceAccess': { who: 'admin', fn: function (u, a) { return Access.setMode(u, a.mode, a); } },
  'admin.holidays': { who: 'admin', fn: function () { return Admin.holidays(); } },
  'admin.addHoliday': { who: 'admin', fn: function (u, a) { return Admin.addHoliday(u, a); } },
  'admin.removeHoliday': { who: 'admin', fn: function (u, a) { return Admin.removeHoliday(u, a.id); } },
  'admin.publications': { who: 'admin', fn: function (u, a) { return Admin.publications(a); } },
  'admin.withdraw': { who: 'admin', fn: function (u, a) { return Publish.withdraw(u, a.id, a.reason); } },
  'admin.audit': { who: 'admin', fn: function (u, a) { return Admin.audit(a); } },
  'admin.runMaintenance': { who: 'admin', fn: function () { return nightlyMaintenance(); } }
};

function api(action, token, args) {
  try {
    var def = ACTIONS[action];
    if (!def) throw userError_('Unknown action.');
    args = args || {};
    var who = null;
    if (def.who === 'police') who = Access.police(token);
    else if (def.who === 'any') who = Access.staff(token, ROLES.ANY);
    else if (def.who === 'staff') who = Access.staff(token, ROLES.STAFF);
    else if (def.who === 'admin') who = Access.staff(token, ROLES.ADMIN);
    return { ok: true, data: def.fn(who, args, token) };
  } catch (e) {
    var known = ['PORTAL_CLOSED', 'SESSION_EXPIRED', 'POLICE_LOGIN_REQUIRED'];
    if (known.indexOf(e.message) >= 0) return { ok: false, code: e.message, error: e.message };
    if (e.userFacing) {
      var m = /^MISMATCH: /.test(e.message);
      return { ok: false, code: m ? 'MISMATCH' : 'USER', error: e.message.replace(/^MISMATCH: /, '') };
    }
    console.error(action + ': ' + (e.stack || e.message));
    return { ok: false, code: 'SERVER', error: 'Something went wrong (' + e.message + '). Please try again; if it repeats, tell the admin.' };
  }
}
