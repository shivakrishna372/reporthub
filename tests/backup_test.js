// Runs the backup project against data produced by the app, in the same in-memory Drive.
const fs = require('fs'), path = require('path'), vm = require('vm');
const { createGas } = require('./gasmock');
const IST = (y, m, d, hh, mm) => Date.UTC(y, m - 1, d, hh, mm) - 330 * 60000;
const env = createGas({ now: IST(2026, 12, 1, 14, 0) });
const app = vm.createContext(Object.assign({}, env.gas));
fs.readdirSync('app').filter(f => f.endsWith('.gs')).sort().forEach(f => vm.runInContext(fs.readFileSync('app/' + f, 'utf8'), app));
const api = (a, t, x) => { app.Db.resetCache(); return app.api(a, t, x); };
const must = r => { if (!r.ok) throw new Error(JSON.stringify(r)); return r.data; };
app.setup();
const temp = env.state.log.find(l => l.startsWith('Temporary password')).split(': ')[1];
const at = must(api('auth.login', null, { username: 'admin', password: temp })).token;
must(api('auth.changePassword', at, { oldPassword: temp, newPassword: 'Admin2026pass' }));
const e = must(api('admin.addEmployee', at, { name: 'Gande Shiva Krishna', username: 'shiva' }));
const st = must(api('auth.login', null, { username: 'shiva', password: e.tempPassword })).token;
must(api('auth.changePassword', st, { oldPassword: e.tempPassword, newPassword: 'Report2026x' }));
const f = JSON.parse(e.employee.foldersJson);
const id = env.putFile(f.working.daily, 'Daily_Report_Gande_Shiva_Krishna.xlsx', fs.readFileSync(process.argv[2]), app.APP.XLSX_MIME);
const insp = must(api('emp.inspect', st, { fileId: id }));
const s = insp.sheets.find(x => x.name.trim() === '30-11-2026');
must(api('emp.publishDaily', st, { fileId: id, sheetIndex: s.index, sheetName: s.name, reportDate: '30-11-2026', seenModified: insp.file.modified, confirmSaved: true }));

// Backup project in the "admin" account (same in-memory Drive for this test)
let code = fs.readFileSync('backup/Backup.gs', 'utf8')
  .replace('PASTE_REPORTHUB_FOLDER_ID_HERE', app.Settings.get('root_id'))
  .replace('PASTE_REPORTHUB_DATA_SHEET_ID_HERE', env.state.props.REPORTHUB_DATA_SHEET_ID);
const bk = vm.createContext(Object.assign({}, env.gas, { Session: { getEffectiveUser: () => ({ getEmail: () => 'gandeshivakrishna@gmail.com' }) } }));
vm.runInContext(code, bk);
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : (fail++, console.log('FAIL', m)); };
let st1 = bk.nightlyBackup();
ok(/^OK – \d+ file/.test(st1), 'first backup ok: ' + st1);
const names = Object.values(env.items).filter(n => n.kind === 'file' && !n.trashed).map(n => n.name);
ok(names.filter(n => n === 'Daily_Report_Gande_Shiva_Krishna.xlsx').length === 2, 'working workbook copied');
ok(names.filter(n => n === 'ReportHub Data').length === 2, 'data sheet copied');
app.Db.resetCache();
ok(app.Settings.get('backup_last_status').startsWith('OK'), 'status written back to ReportHub Data');
// next night: nothing changed except the data sheet
env.setNow(IST(2026, 12, 2, 23, 0));
let st2 = bk.nightlyBackup();
ok(/OK – 1 file/.test(st2), 'second night copies only the data sheet: ' + st2);
// retention: 400 days later with 365-day retention -> old folders trashed
env.setNow(IST(2028, 1, 10, 23, 0));
let st3 = bk.nightlyBackup();
ok(/old backup day\(s\) removed/.test(st3), 'retention removes old days: ' + st3);
// restore: delete a published file, then restore
const pubFile = app.Db.all('Publications')[0];
env.items[pubFile.fileId].trashed = true;
const backupsRoot = Object.values(env.items).find(n => n.kind === 'folder' && n.name === 'ReportHub Backups');
// make sure a recent backup exists that contains it (backups older than retention were trashed above, so re-run with since=0)
env.state.props.LAST_BACKUP_MS = '0';
env.items[pubFile.fileId].trashed = false; bk.nightlyBackup(); env.items[pubFile.fileId].trashed = true;
const msg = bk.restoreMissingPublished();
ok(/Restored 1 file/.test(msg), 'restore missing published file: ' + msg);
app.Db.resetCache();
const newId = app.Db.all('Publications')[0].fileId;
ok(newId !== pubFile.fileId && !env.items[newId].trashed, 'publication now points at the restored copy');
console.log('BACKUP RESULT: ' + pass + ' passed, ' + fail + ' failed');
