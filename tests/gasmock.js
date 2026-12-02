// In-memory stand-ins for the Google Apps Script services ReportHub uses.
// Good enough to run the real server code end to end in Node; not a full emulation.
const crypto = require('crypto');
const AdmZip = require('/home/claude/tools/node_modules/adm-zip');

function createGas(opts = {}) {
  const state = { now: opts.now || Date.now(), mails: [], idc: 0, props: {}, cache: {}, triggers: [] };
  const RealDate = Date;
  class FakeDate extends RealDate {
    constructor(...a) { if (a.length === 0) super(state.now); else super(...a); }
    static now() { return state.now; }
  }
  const toBuf = (x) => Buffer.isBuffer(x) ? x : typeof x === 'string' ? Buffer.from(x, 'utf8') : Buffer.from(Array.from(x).map(v => v & 255));
  const signed = (buf) => Array.from(buf).map(v => (v > 127 ? v - 256 : v));

  class Blob {
    constructor(bytes, ct, name) { this.bytes = toBuf(bytes || ''); this.ct = ct || ''; this.name = name || ''; }
    getName() { return this.name; } setName(n) { this.name = n; return this; }
    getContentType() { return this.ct; } setContentType(c) { this.ct = c; return this; }
    getDataAsString() { return this.bytes.toString('utf8'); }
    setDataFromString(s) { this.bytes = Buffer.from(s, 'utf8'); return this; }
    copyBlob() { return new Blob(Buffer.from(this.bytes), this.ct, this.name); }
    getBytes() { return signed(this.bytes); }
  }
  const iter = (arr) => { let i = 0; return { hasNext: () => i < arr.length, next: () => arr[i++] }; };

  const items = {};   // id -> node
  function newNode(kind, name, parent) {
    const id = (kind === 'folder' ? 'fo' : 'fi') + (++state.idc);
    const n = { id, kind, name, parents: parent ? [parent.id] : [], trashed: false, bytes: Buffer.alloc(0), mime: '',
      updated: state.now, created: state.now, sharing: 'PRIVATE', editors: [] };
    items[id] = n; return n;
  }
  function wrap(n) { return n.kind === 'folder' ? folderApi(n) : fileApi(n); }
  function children(n, kind) { return Object.values(items).filter(x => x.kind === kind && x.parents.includes(n.id) && !x.trashed).map(wrap); }
  function folderApi(n) {
    return {
      _n: n, getId: () => n.id, getName: () => n.name, setName: (v) => { n.name = v; return folderApi(n); },
      getUrl: () => 'https://drive.google.com/drive/folders/' + n.id,
      getFoldersByName: (name) => iter(children(n, 'folder').filter(f => f.getName() === name)),
      getFolders: () => iter(children(n, 'folder')), getFiles: () => iter(children(n, 'file')),
      createFolder: (name) => folderApi(newNode('folder', name, n)),
      createFile: (blob) => { const f = newNode('file', blob.getName(), n); f.bytes = Buffer.from(blob.bytes); f.mime = blob.getContentType(); return fileApi(f); },
      moveTo: (dest) => { n.parents = [dest.getId()]; return folderApi(n); },
      addEditor: (e) => { n.editors.push(e); return folderApi(n); },
      getEditors: () => n.editors.map(e => ({ getEmail: () => e })), getViewers: () => [],
      getSharingAccess: () => n.sharing, setSharing: (a) => { n.sharing = a; return folderApi(n); },
      isTrashed: () => n.trashed, getParents: () => iter(n.parents.map(p => folderApi(items[p]))),
      setTrashed: (t) => { n.trashed = t; return folderApi(n); },
      searchFiles: (q) => { const m = q.match(/title = "(.*)" and/); const name = m ? m[1].replace(/\\"/g, '"') : '';
        const out = []; const rec = (fid) => Object.values(items).forEach(x => { if (x.parents.includes(fid) && !x.trashed) { if (x.kind === 'file' && x.name === name) out.push(fileApi(x)); if (x.kind === 'folder') rec(x.id); } });
        rec(n.id); return iter(out); }
    };
  }
  function fileApi(n) {
    return {
      _n: n, getId: () => n.id, getName: () => n.name, setName: (v) => { n.name = v; return fileApi(n); },
      getBlob: () => new Blob(Buffer.from(n.bytes), n.mime, n.name), getSize: () => n.bytes.length,
      getLastUpdated: () => new RealDate(n.updated), isTrashed: () => n.trashed, setTrashed: (t) => { n.trashed = t; return fileApi(n); },
      makeCopy: (name, folder) => { const c = newNode('file', name, folder._n); c.bytes = Buffer.from(n.bytes); c.mime = n.mime; return fileApi(c); },
      moveTo: (dest) => { n.parents = [dest.getId()]; return fileApi(n); },
      getParents: () => iter(n.parents.map(p => folderApi(items[p]))),
      getSharingAccess: () => n.sharing, setSharing: (a) => { n.sharing = a; return fileApi(n); },
      getUrl: () => 'https://drive.google.com/file/d/' + n.id,
      getDateCreated: () => new RealDate(n.created || n.updated)
    };
  }
  const root = newNode('folder', 'My Drive', null);

  // ---------------- Sheets
  const sheetsById = {};
  function makeSheet(name) {
    // Like real Sheets: a cell that is not formatted as plain text ('@') turns "13:00" into a time and "7" into a number.
    const sh = { name, rows: [], frozen: 0, text: {} };
    const parse = (idx, v) => {
      v = String(v);
      if (sh.text[idx]) return v;
      let m = v.match(/^(\d{1,2}):(\d{2})$/);
      if (m) return new RealDate(Date.UTC(1899, 11, 30, Number(m[1]), Number(m[2])) - 330 * 60000);
      if (/^\d+$/.test(v) && v.length < 10 && !/^0\d/.test(v)) return Number(v);
      return v;
    };
    const api = {
      _sh: sh, getName: () => sh.name, setName: (v) => { sh.name = v; return api; }, getMaxRows: () => 1000,
      setFrozenRows: (n) => { sh.frozen = n; }, getLastRow: () => sh.rows.length,
      appendRow: (r) => { const idx = sh.rows.length; sh.rows.push(r.map(v => parse(-1, v))); return api; },
      getDataRange: () => ({ getValues: () => sh.rows.map(r => r.slice()) }),
      deleteRow: (i) => { sh.rows.splice(i - 1, 1); return api; },
      getRange: (r, c, nr, nc) => ({
        setNumberFormat: (f) => { for (let i = 0; i < (nr || 1); i++) sh.text[r - 1 + i] = f === '@'; return {}; },
        setValue: (v) => { while (sh.rows.length < r) sh.rows.push([]); sh.rows[r - 1][c - 1] = parse(r - 1, v); },
        setFontWeight: () => ({}),
        setValues: (vals) => { vals.forEach((row, i) => { const idx = r - 1 + i; while (sh.rows.length <= idx) sh.rows.push([]); row.forEach((v, j) => { sh.rows[idx][c - 1 + j] = parse(idx, v); }); }); return { setFontWeight: () => ({}) }; },
        getValues: () => { const out = []; for (let i = 0; i < nr; i++) { const row = sh.rows[r - 1 + i] || []; const o = []; for (let j = 0; j < nc; j++) o.push(row[c - 1 + j] ?? ''); out.push(o); } return out; }
      })
    };
    return api;
  }
  function makeSpreadsheet(name) {
    const file = newNode('file', name, root); file.mime = 'application/vnd.google-apps.spreadsheet';
    const ss = { id: file.id, sheets: [makeSheet('Sheet1')] };
    const api = {
      getId: () => ss.id, getUrl: () => 'https://docs.google.com/spreadsheets/d/' + ss.id, getSheets: () => ss.sheets,
      insertSheet: (n) => { const s = makeSheet(n); ss.sheets.push(s); return s; },
      getSheetByName: (n) => ss.sheets.find(s => s.getName() === n) || null, _ss: ss
    };
    sheetsById[ss.id] = api; return api;
  }

  const fmt = (d, tz, pattern) => {
    const t = new RealDate(d.getTime() + 330 * 60000);
    const p = (n) => String(n).padStart(2, '0');
    return pattern.replace('yyyy', t.getUTCFullYear()).replace('MM', p(t.getUTCMonth() + 1)).replace('dd', p(t.getUTCDate()))
      .replace('HH', p(t.getUTCHours())).replace('mm', p(t.getUTCMinutes()));
  };

  const gas = {
    Date: FakeDate, console: { log() {}, error: (m) => state.lastError = m, warn() {} }, Logger: { log: (m) => (state.log = (state.log || []).concat(String(m))) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => state.props[k] || null, setProperty: (k, v) => { state.props[k] = v; }, deleteProperty: k => delete state.props[k] }) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'reporthubteam@gmail.com' }) },
    DriveApp: {
      getRootFolder: () => folderApi(root),
      getFolderById: (id) => { if (!items[id] || items[id].kind !== 'folder') throw new Error('No folder ' + id); return folderApi(items[id]); },
      getFileById: (id) => { if (!items[id] || items[id].kind !== 'file') throw new Error('No item with the given ID could be found'); return fileApi(items[id]); },
      getStorageUsed: () => Object.values(items).reduce((s, n) => s + n.bytes.length, 0),
      Access: { PRIVATE: 'PRIVATE', ANYONE_WITH_LINK: 'ANYONE_WITH_LINK', ANYONE: 'ANYONE' }, Permission: { NONE: 'NONE', VIEW: 'VIEW' }
    },
    Drive: { Files: {
      get: (id) => { const n = items[id]; if (!n) throw new Error('File not found: ' + id);
        return { id, name: n.name, size: String(n.bytes.length), modifiedTime: new RealDate(n.updated).toISOString(),
          md5Checksum: crypto.createHash('md5').update(n.bytes).digest('hex'), trashed: n.trashed, mimeType: n.mime }; },
      update: (res, id, blob) => { const n = items[id]; if (res && res.name) n.name = res.name; if (blob) { n.bytes = Buffer.from(blob.bytes); } n.updated = state.now; return { id }; }
    } },
    SpreadsheetApp: { create: (n) => makeSpreadsheet(n), openById: (id) => { if (!sheetsById[id]) throw new Error('No spreadsheet'); return sheetsById[id]; } },
    Utilities: {
      getUuid: () => crypto.randomUUID(),
      newBlob: (d, ct, n) => new Blob(d, ct, n),
      base64Encode: (b) => toBuf(b).toString('base64'),
      base64EncodeWebSafe: (b) => toBuf(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      computeHmacSha256Signature: (v, k) => signed(crypto.createHmac('sha256', toBuf(k)).update(toBuf(v)).digest()),
      computeDigest: (alg, v) => signed(crypto.createHash('sha256').update(toBuf(v)).digest()),
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      formatDate: fmt,
      unzip: (blob) => { if (blob.getContentType() !== 'application/zip') throw new Error('Invalid argument: ContentType. Should be of type: application/zip');
        return new AdmZip(blob.bytes).getEntries().filter(e => !e.isDirectory).map(e => new Blob(e.getData(), '', e.entryName)); },
      zip: (blobs, name) => { const z = new AdmZip(); blobs.forEach(b => z.addFile(b.getName(), b.bytes)); return new Blob(z.toBuffer(), 'application/zip', name); },
      sleep: () => {}
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    CacheService: { getScriptCache: () => ({ get: k => state.cache[k] || null, put: (k, v) => { state.cache[k] = v; } }) },
    MailApp: { sendEmail: (to, subject, body) => state.mails.push({ to, subject, body }) },
    ScriptApp: { getService: () => ({ getUrl: () => 'https://script.google.com/macros/s/TEST/exec' }), getProjectTriggers: () => state.triggers,
      deleteTrigger: () => {}, newTrigger: (h) => { const ch = { timeBased: () => ch, everyDays: () => ch, atHour: () => ch, nearMinute: () => ch, inTimezone: () => ch, create: () => state.triggers.push(h) }; return ch; } },
    HtmlService: {}
  };
  return { gas, state, items, Blob, folderApi, fileApi, root,
    // test helpers
    putFile(folderId, name, bytes, mime) { const f = newNode('file', name, items[folderId]); f.bytes = Buffer.from(bytes); f.mime = mime || ''; return f.id; },
    touch(id) { items[id].updated = state.now; },
    setNow(ms) { state.now = ms; },
    sheets: sheetsById };
}
module.exports = { createGas };
