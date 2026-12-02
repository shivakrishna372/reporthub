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
