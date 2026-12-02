// End-to-end test of the ReportHub server code with the real workbooks.
// Usage: node tests/e2e.js <app dir> <daily.xlsx> <weekly.xlsx> <out dir>
const fs = require('fs'), path = require('path'), vm = require('vm'), crypto = require('crypto');
const AdmZip = require('/home/claude/tools/node_modules/adm-zip');
const { createGas } = require('./gasmock');
const [appDir, dailyPath, weeklyPath, outDir] = process.argv.slice(2);
fs.mkdirSync(outDir, { recursive: true });

// 1 Dec 2026, 14:00 IST (a Tuesday)
const IST = (y, m, d, hh, mm) => Date.UTC(y, m - 1, d, hh, mm) - 330 * 60000;
const env = createGas({ now: IST(2026, 12, 1, 14, 0) });
const ctx = vm.createContext(Object.assign({}, env.gas));
fs.readdirSync(appDir).filter(f => f.endsWith('.gs')).sort().forEach(f => vm.runInContext(fs.readFileSync(path.join(appDir, f), 'utf8'), ctx, { filename: f }));

let pass = 0, fail = 0;
const ok = (cond, msg, extra) => { if (cond) { pass++; } else { fail++; console.log('  FAIL:', msg, extra !== undefined ? JSON.stringify(extra).slice(0, 400) : ''); } };
const api = (action, token, args) => { ctx.Db.resetCache(); return ctx.api(action, token, args); };
const must = (r, msg) => { ok(r.ok, msg, r); return r.data; };
const section = (s) => console.log('\n# ' + s);

section('Setup');
ctx.setup();
const tempLine = env.state.log.find(l => l.startsWith('Temporary password'));
const adminTemp = tempLine.split(': ')[1];
ok(adminTemp && adminTemp.length === 10, 'temporary admin password generated');
let r = api('auth.login', null, { username: 'admin', password: adminTemp });
let adminToken = must(r, 'admin login with temp password').token;
ok(r.data.user.mustChange === true, 'admin must change password at first sign-in');
ok(!api('auth.changePassword', adminToken, { oldPassword: adminTemp, newPassword: 'short' }).ok, 'weak password rejected');
must(api('auth.changePassword', adminToken, { oldPassword: adminTemp, newPassword: 'Admin2026pass' }), 'admin changes password');
ok(!api('auth.login', null, { username: 'admin', password: adminTemp }).ok, 'old temp password no longer works');

section('Employees (5, then a 6th)');
const people = [['Gande Shiva Krishna', 'shiva', 'Server Administrator- L1'], ['Employee Two', 'emp2', 'Engineer'],
  ['Employee Three', 'emp3', 'Engineer'], ['Employee Four', 'emp4', 'Engineer'], ['Employee Five', 'emp5', 'Engineer']];
const emp = {};
people.forEach(([name, user, des]) => {
  const d = must(api('admin.addEmployee', adminToken, { name, username: user, designation: des }), 'add ' + name);
  emp[user] = d;
});
ok(emp.shiva.employee.code === 'EMP-01' && emp.emp5.employee.code === 'EMP-05', 'codes EMP-01..EMP-05 assigned');
const f1 = JSON.parse(emp.shiva.employee.foldersJson);
ok(Object.keys(f1.working).length === 5 && Object.keys(f1.published).length === 5, 'working + published category folders created');
ok(ctx.DriveApp.getFolderById(f1.working.letters_received).getName() === 'Received', 'Official Letters/Received folder');
ok(!api('admin.addEmployee', adminToken, { name: 'Dup', username: 'shiva' }).ok, 'duplicate username rejected');

const loginEmp = (u) => {
  const t = must(api('auth.login', null, { username: u, password: emp[u].tempPassword }), 'login ' + u).token;
  must(api('auth.changePassword', t, { oldPassword: emp[u].tempPassword, newPassword: 'Report2026x' }), u + ' sets password');
  return t;
};
const shiva = loginEmp('shiva');
ok(!api('admin.dashboard', shiva, {}).ok, 'employee cannot open admin functions');

section('Daily publish with real workbook');
const dailyBytes = fs.readFileSync(dailyPath);
const dailyId = env.putFile(f1.working.daily, 'Daily_Report_Gande_Shiva_Krishna.xlsx', dailyBytes, ctx.APP.XLSX_MIME);
const files = must(api('emp.files', shiva, { category: 'daily' }), 'list my daily files');
ok(files.files.length === 1 && files.files[0].id === dailyId, 'workbook listed');
const insp = must(api('emp.inspect', shiva, { fileId: dailyId }), 'inspect workbook');
ok(insp.sheets.length === 62 && insp.kind === 'daily', '62 sheets, daily kind');
const byName = (n) => insp.sheets.find(s => s.name.trim() === n);
const s30 = byName('30-11-2026');
ok(s30 && s30.preview[1][3].indexOf('30-11-2026') >= 0, 'preview shows Date cell');
const pubArgs = (s, date, extra) => Object.assign({ fileId: dailyId, sheetIndex: s.index, sheetName: s.name, reportDate: date, seenModified: insp.file.modified, confirmSaved: true }, extra || {});

ok(api('emp.publishDaily', shiva, Object.assign(pubArgs(s30, '30-11-2026'), { confirmSaved: false })).ok === false, 'publish blocked without save-time confirmation');
r = api('emp.publishDaily', shiva, pubArgs(s30, '30-11-2026'));
must(r, 'publish 30-11-2026');
ok(r.data.version === 1, 'version 1');
r = api('emp.publishDaily', shiva, pubArgs(byName('28-11-2026'), '30-11-2026'));
ok(!r.ok && /not for 30-11-2026/.test(r.error), 'wrong sheet for date blocked', r);
const s20 = byName('20-11-2026');
r = api('emp.publishDaily', shiva, pubArgs(s20, '20-11-2026'));
ok(!r.ok && r.code === 'MISMATCH', 'date mismatch (20-11 vs 19-11) needs confirmation', r);
r = api('emp.publishDaily', shiva, pubArgs(s20, '20-11-2026', { mismatchConfirmed: true }));
must(r, 'publish 20-11 after confirming'); ok(r.data.notes.join(' ').indexOf('confirmed') >= 0, 'confirmation recorded');
const s17 = insp.sheets.filter(s => s.nameDate === '17-11-2026');
ok(s17.length === 2, 'two sheets for 17-11');
r = api('emp.publishDaily', shiva, pubArgs(s17.find(s => !/\(2\)/.test(s.name)), '17-11-2026'));
must(r, 'publish 17-11 (chosen sheet)'); ok(/Chosen from 2 sheets/.test(r.data.notes.join(' ')), 'duplicate choice recorded');
r = api('emp.publishDaily', shiva, pubArgs(byName('16-10-2026'), '16-10-2026'));
must(r, 'publish older-layout 16-10');

// Workbook saved again after checking -> stale check
env.setNow(env.state.now + 60000); env.touch(dailyId);
r = api('emp.publishDaily', shiva, pubArgs(s30, '30-11-2026'));
ok(!r.ok && /changed in Drive after you checked/.test(r.error), 'stale check detects a newer save', r);
const insp2 = must(api('emp.inspect', shiva, { fileId: dailyId }), 're-inspect');
r = api('emp.publishDaily', shiva, Object.assign(pubArgs(s30, '30-11-2026'), { seenModified: insp2.file.modified }));
must(r, 're-publish 30-11'); ok(r.data.version === 2, 'version 2 on re-publish');

// Conflict copy
const confId = env.putFile(f1.working.daily, 'Daily_Report_Gande_Shiva_Krishna (1).xlsx', dailyBytes);
ok(must(api('emp.inspect', shiva, { fileId: dailyId }), 'inspect with conflict').conflicts.length === 1, 'Drive conflict copy reported');
env.items[confId].trashed = true;

section('Police access switch');
r = api('portal.init', null, {});
ok(r.ok && r.data.closed === true, 'portal closed by default');
ok(api('portal.day', null, { date: '30-11-2026' }).code === 'PORTAL_CLOSED', 'listing refused while OFF');
ok(api('portal.download', null, { workbookOf: emp.shiva.employee.id }).code === 'PORTAL_CLOSED', 'download refused while OFF');
r = api('admin.setPoliceAccess', adminToken, { mode: 'open' });
ok(!r.ok && /approves it/.test(r.error), 'cannot switch ON without recorded approval', r);
must(api('admin.setPoliceAccess', adminToken, { mode: 'open', approval: { name: 'Test Officer', designation: 'DSP (IT)', reference: 'TEST/001', date: '01-12-2026' } }), 'switch ON with approval');
const init = must(api('portal.init', null, {}), 'portal init when open');
ok(init.employees.length === 5, '5 employees shown');

section('Statuses');
let day = must(api('portal.day', null, { date: '30-11-2026' }), 'day grid 30-11');
const row = (d, code) => d.rows.find(x => x.code === code);
ok(row(day, 'EMP-01').status.code === 'published' && row(day, 'EMP-01').pub.version === '2', 'EMP-01 published v2');
ok(row(day, 'EMP-02').status.code === 'missing', 'EMP-02 missing (past working day)');
ok(day.rows.length === 5, 'nobody left out of the grid');
day = must(api('portal.day', null, { date: '29-11-2026' }), 'Sunday grid');
ok(day.rows.every(x => x.status.code === 'not_required'), 'Sunday not a working day');
must(api('admin.addHoliday', adminToken, { type: 'working_sunday', date: '29-11-2026' }), 'mark Sunday working');
day = must(api('portal.day', null, { date: '29-11-2026' }), 'Sunday grid again');
ok(day.rows.every(x => x.status.code === 'missing'), 'working Sunday counts as Missing');
day = must(api('portal.day', null, { date: '01-12-2026' }), 'today grid 14:00');
ok(row(day, 'EMP-01').status.code === 'not_submitted' || row(day, 'EMP-01').status.code === 'pending', 'today before cut-off: not missing');
ok(row(day, 'EMP-02').status.code === 'not_submitted', 'EMP-02 not submitted before 19:00');
env.setNow(IST(2026, 12, 1, 15, 0)); env.touch(dailyId);
day = must(api('portal.day', null, { date: '01-12-2026' }), 'today after save');
ok(row(day, 'EMP-01').status.code === 'pending', 'EMP-01 pending after saving today');
env.setNow(IST(2026, 12, 1, 19, 5));
day = must(api('portal.day', null, { date: '01-12-2026' }), 'today evening');
ok(row(day, 'EMP-02').status.code === 'not_submitted', 'same evening: not missing (due next working day)');
ok(day.due === '02-12-2026 13:00', 'due 13:00 next working day', day.due);
env.setNow(IST(2026, 12, 2, 12, 55));
ok(must(api('portal.init', null, {}), 'init').reportDate === '01-12-2026', 'portal opens on previous working day');
day = must(api('portal.day', null, { date: '01-12-2026' }), 'next day 12:55');
ok(row(day, 'EMP-02').status.code === 'not_submitted', 'not missing before 13:00 next day');
env.setNow(IST(2026, 12, 2, 13, 5));
day = must(api('portal.day', null, { date: '01-12-2026' }), 'next day 13:05');
ok(row(day, 'EMP-02').status.code === 'missing', 'missing after 13:00 next working day');
env.setNow(IST(2026, 12, 7, 12, 30));
day = must(api('portal.day', null, { date: '05-12-2026' }), 'Saturday seen Monday 12:30');
ok(day.due === '07-12-2026 13:00' && row(day, 'EMP-02').status.code === 'not_submitted', 'Saturday due Monday 13:00', day.due);
ok(must(api('portal.init', null, {}), 'init Monday').reportDate === '05-12-2026', 'Monday: portal opens on Saturday');
env.setNow(IST(2026, 12, 7, 13, 1));
day = must(api('portal.day', null, { date: '05-12-2026' }), 'Saturday seen Monday 13:01');
ok(row(day, 'EMP-02').status.code === 'missing', 'Saturday missing after Monday 13:00');
env.setNow(IST(2026, 12, 2, 14, 0));
ok(api('admin.dashboard', adminToken, {}).code === 'SESSION_EXPIRED', 'admin session ends after 30 idle minutes');
adminToken = must(api('auth.login', null, { username: 'admin', password: 'Admin2026pass' }), 'admin signs in again').token;
must(api('admin.addHoliday', adminToken, { type: 'leave', date: '01-12-2026', employeeId: emp.emp3.employee.id }), 'leave for EMP-03');
day = must(api('portal.day', null, { date: '01-12-2026' }), 'today with leave');
ok(row(day, 'EMP-03').status.code === 'leave', 'leave shown, not missing');
env.setNow(IST(2026, 12, 1, 14, 0));
adminToken = must(api('auth.login', null, { username: 'admin', password: 'Admin2026pass' }), 'admin signs in (clock reset)').token;
const shivaT = must(api('auth.login', null, { username: 'shiva', password: 'Report2026x' }), 'shiva signs in (clock reset)').token;

section('Downloads');
const dl30 = must(api('portal.download', null, { pubId: row(must(api('portal.day', null, { date: '30-11-2026' }), 'grid'), 'EMP-01').pub.id }), 'download 30-11 one date');
ok(/EMP-01 Gande Shiva Krishna - Daily Report 30-11-2026\.xlsx/.test(dl30.name), 'clean download name', dl30.name);
fs.writeFileSync(path.join(outDir, 'dl_30-11.xlsx'), Buffer.from(dl30.data, 'base64'));
const dl20 = must(api('portal.download', null, { pubId: row(must(api('portal.day', null, { date: '20-11-2026' }), 'grid'), 'EMP-01').pub.id }), 'download 20-11');
fs.writeFileSync(path.join(outDir, 'dl_20-11.xlsx'), Buffer.from(dl20.data, 'base64'));
const wb = must(api('portal.download', null, { workbookOf: emp.shiva.employee.id }), 'download complete workbook');
const md5 = (b) => crypto.createHash('md5').update(b).digest('hex');
ok(md5(Buffer.from(wb.data, 'base64')) === md5(env.items[dailyId].bytes), 'complete workbook identical to latest saved original');
ok(api('portal.download', null, { workbookOf: emp.emp2.employee.id }).ok === false, 'no workbook yet for EMP-02 -> clear error');
must(api('portal.logBulk', null, { title: 'Daily 30-11-2026', included: 1, missing: 4, missingNames: 'EMP-02, EMP-03' }), 'bulk ZIP logged');

section('Weekly');
const fw = f1.working.weekly;
const weeklyId = env.putFile(fw, 'WEEKLY_REPORT_SHIVA_KRISHNA_23-28_NOV_2026.xlsx', fs.readFileSync(weeklyPath), ctx.APP.XLSX_MIME);
const wfp = ctx.Drive.Files.get(weeklyId).modifiedTime;
ok(!api('emp.publishWeekly', shivaT, { fileId: weeklyId, periodStart: '24-11-2026', seenModified: wfp, confirmSaved: true }).ok, 'week must start on Monday');
r = api('emp.publishWeekly', shivaT, { fileId: weeklyId, periodStart: '30-11-2026', seenModified: wfp, confirmSaved: true });
ok(!r.ok && r.code === 'MISMATCH', 'weekly period mismatch caught', r);
r = api('emp.publishWeekly', shivaT, { fileId: weeklyId, periodStart: '23-11-2026', seenModified: wfp, confirmSaved: true });
must(r, 'publish weekly 23-11 to 28-11'); ok(r.data.periodEnd === '28-11-2026', 'period ends Saturday');
let wk = must(api('portal.week', null, { date: '25-11-2026' }), 'week grid');
ok(row(wk, 'EMP-01').status.code === 'published' && row(wk, 'EMP-02').status.code === 'missing', 'weekly statuses (due Monday 19:00 passed)');
const wdl = must(api('portal.download', null, { pubId: row(wk, 'EMP-01').pub.id }), 'download weekly');
ok(md5(Buffer.from(wdl.data, 'base64')) === md5(fs.readFileSync(weeklyPath)), 'weekly download byte-identical');
wk = must(api('portal.week', null, { date: '01-12-2026' }), 'current week');
ok(row(wk, 'EMP-02').status.code === 'not_submitted', 'current week not yet due');

section('Word documents and letters');
const z = new AdmZip(); z.addFile('[Content_Types].xml', Buffer.from('<Types/>')); z.addFile('word/document.xml', Buffer.from('<w:document/>'));
const docId = env.putFile(f1.working.letters_received, 'Letter from SP office.docx', z.toBuffer());
const fakeId = env.putFile(f1.working.word, 'not really.docx', Buffer.from('hello'));
const zm = new AdmZip(); zm.addFile('[Content_Types].xml', Buffer.from('<Types/>')); zm.addFile('word/vbaProject.bin', Buffer.from('x'));
const macroId = env.putFile(f1.working.word, 'macro.docx', zm.toBuffer());
const dmod = (id) => ctx.Drive.Files.get(id).modifiedTime;
must(api('emp.publishDocument', shivaT, { fileId: docId, category: 'letters_received', title: 'Letter from SP office', date: '28-11-2026', reference: 'SP/123/2026', seenModified: dmod(docId), confirmSaved: true }), 'publish received letter');
ok(!api('emp.publishDocument', shivaT, { fileId: fakeId, category: 'word', title: 'x', date: '28-11-2026', seenModified: dmod(fakeId), confirmSaved: true }).ok, 'fake .docx rejected');
ok(!api('emp.publishDocument', shivaT, { fileId: macroId, category: 'word', title: 'x', date: '28-11-2026', seenModified: dmod(macroId), confirmSaved: true }).ok, 'macro file rejected');
ok(!api('emp.publishDocument', shivaT, { fileId: docId, category: 'word', title: 'x', date: '28-11-2026', seenModified: dmod(docId), confirmSaved: true }).ok, 'file from another category folder rejected');
const lst = must(api('portal.list', null, { category: 'letters_received' }), 'list letters');
ok(lst.length === 1 && lst[0].reference === 'SP/123/2026', 'letter listed with reference');
ok(must(api('portal.list', null, { q: 'sp/123' }), 'search').length === 1, 'search by reference');
ok(must(api('portal.list', null, { category: 'daily', from: '01-11-2026', to: '30-11-2026' }), 'date filter').length === 3, 'date range filter (3 daily in Nov)');

section('Other employees cannot touch my files');
const emp2 = loginEmp('emp2');
ok(!api('emp.inspect', emp2, { fileId: dailyId }).ok, 'EMP-02 cannot inspect EMP-01 workbook');

section('Withdraw, sixth employee, deactivation');
const pubs = must(api('admin.publications', adminToken, { category: 'daily' }), 'admin publication list');
const v2 = pubs.find(p => p.date === '30-11-2026' && p.version === '2');
ok(!api('admin.withdraw', adminToken, { id: v2.id, reason: '' }).ok, 'withdraw needs a reason');
must(api('admin.withdraw', adminToken, { id: v2.id, reason: 'Wrong sheet' }), 'withdraw 30-11 v2');
ok(api('portal.download', null, { pubId: v2.id }).ok === false, 'withdrawn file not downloadable');
const six = must(api('admin.addEmployee', adminToken, { name: 'Employee Six', username: 'emp6', designation: 'Engineer' }), 'add sixth employee');
ok(six.employee.code === 'EMP-06', 'EMP-06 created without code changes');
ok(must(api('portal.init', null, {}), 'init').employees.length === 6, 'portal shows 6');
const deact = must(api('admin.deactivateEmployee', adminToken, { id: emp.emp2.employee.id }), 'deactivate EMP-02');
ok(/team Gmail password/.test(deact.reminder), 'reminder to change team Gmail password');
ok(api('emp.dashboard', emp2, {}).code === 'SESSION_EXPIRED', 'EMP-02 session ended');
ok(!api('auth.login', null, { username: 'emp2', password: 'Report2026x' }).ok, 'EMP-02 cannot sign in');
const arch = ctx.DriveApp.getFolderById(emp.emp2.employee.workingFolderId).getParents().next().getName();
ok(arch === 'ARCHIVE', 'working folder moved to ARCHIVE');
day = must(api('portal.day', null, { date: '30-11-2026' }), 'grid after deactivation');
ok(!!row(day, 'EMP-02'), 'former employee still in historical grid');

section('Security');
for (let i = 0; i < 5; i++) api('auth.login', null, { username: 'emp3', password: 'wrong' + i });
r = api('auth.login', null, { username: 'emp3', password: emp.emp3.tempPassword });
ok(!r.ok && /Too many failed attempts/.test(r.error), 'lockout after 5 wrong passwords', r);
must(api('auth.requestReset', null, { username: 'admin' }), 'admin reset request');
const mail = env.state.mails.find(m => /password reset/i.test(m.subject));
ok(mail && mail.to === 'gandeshivakrishna@gmail.com', 'reset email goes to admin Gmail');
const tok = mail.body.match(/t=([a-f0-9]+)/)[1];
must(api('auth.completeReset', null, { token: tok, password: 'NewAdmin2026' }), 'reset via link');
ok(!api('auth.completeReset', null, { token: tok, password: 'Another2026' }).ok, 'reset link works only once');
ok(api('admin.dashboard', adminToken, {}).code === 'SESSION_EXPIRED', 'old admin session ended after reset');
const admin2 = must(api('auth.login', null, { username: 'admin', password: 'NewAdmin2026' }), 'admin login with new password').token;
ok(must(api('auth.requestReset', null, { username: 'shiva' }), 'reset for non-admin') === true && env.state.mails.length === 1, 'no email for non-admin (nothing revealed)');
ok(!api('admin.saveSettings', admin2, { daily_cutoff: '7pm' }).ok, 'bad cut-off rejected');
ok(!api('admin.saveSettings', admin2, { backup_retention_days: '45' }).ok, 'bad retention rejected');
must(api('admin.saveSettings', admin2, { backup_retention_days: '180' }), 'retention changed to 180');
must(api('admin.saveSettings', admin2, { daily_cutoff: '13:00' }), 'deadline saved');
ctx.Db.resetCache();
ok(ctx.Settings.get('daily_cutoff') === '13:00', 'deadline reads back as text 13:00', ctx.Settings.get('daily_cutoff'));
ok(ctx.Settings.get('backup_retention_days') === '180', 'number setting reads back as text');
{ // a cell Sheets had already turned into a time (as happened on the live sheet) still reads as 13:00
  const sh = ctx.Db.spreadsheet().getSheetByName('Settings')._sh;
  const r = sh.rows.findIndex(x => x[0] === 'daily_cutoff');
  sh.rows[r][1] = new Date(Date.UTC(1899, 11, 30, 13, 0) - 330 * 60000);
  ctx.Db.resetCache();
  ok(ctx.Settings.get('daily_cutoff') === '13:00', 'damaged time cell reads back as 13:00', ctx.Settings.get('daily_cutoff'));
}

section('Police modes');
must(api('admin.setPoliceAccess', admin2, { mode: 'password', sharedPassword: 'Police2026x' }), 'switch to shared password (approval already recorded)');
r = api('portal.init', null, {});
ok(r.ok && r.data.loginRequired === 'password', 'portal asks for password');
ok(api('portal.day', null, { date: '30-11-2026' }).code === 'POLICE_LOGIN_REQUIRED', 'no data without password');
ok(!api('police.sharedLogin', null, { password: 'nope' }).ok, 'wrong shared password');
const ptok = must(api('police.sharedLogin', null, { password: 'Police2026x' }), 'shared password login').token;
must(api('portal.day', ptok, { date: '30-11-2026' }), 'data with shared password');
must(api('admin.setPoliceAccess', admin2, { mode: 'logins' }), 'switch to individual logins');
const pv = must(api('admin.createUser', admin2, { username: 'inspector1', role: 'police', displayName: 'Inspector One' }), 'create police viewer');
const pvt = must(api('auth.login', null, { username: 'inspector1', password: pv.tempPassword }), 'police login').token;
must(api('portal.day', pvt, { date: '30-11-2026' }), 'police viewer sees data');
const shiva2 = must(api('auth.login', null, { username: 'shiva', password: 'Report2026x' }), 'shiva login').token;
ok(api('portal.day', shiva2, { date: '30-11-2026' }).code === 'POLICE_LOGIN_REQUIRED', 'employee token is not a police login');
ok(!api('emp.dashboard', pvt, {}).ok, 'police viewer cannot use employee functions');
must(api('admin.setPoliceAccess', admin2, { mode: 'off' }), 'switch OFF');
ok(api('portal.day', pvt, { date: '30-11-2026' }).code === 'PORTAL_CLOSED', 'OFF blocks even signed-in police');

section('Dashboards and maintenance');
const dash = must(api('admin.dashboard', admin2, {}), 'admin dashboard');
ok(dash.totalEmployees === 6 && dash.activeEmployees === 5, 'employee counts', dash);
const ed = must(api('emp.dashboard', shiva2, {}), 'employee dashboard');
ok(ed.days.length === 1 && ed.publications.length >= 5, 'employee dashboard data', { days: ed.days.length, pubs: ed.publications.length });
const somePub = env.items[ctx.Db.all('Publications')[0].fileId];
somePub.sharing = 'ANYONE_WITH_LINK';
const status = ctx.nightlyMaintenance();
ok(somePub.sharing === 'PRIVATE', 'maintenance removed public sharing');
ok(/Public sharing removed/.test(status), 'maintenance reported it');
env.items[ctx.Db.all('Publications')[1].fileId].trashed = true;
ok(/missing/.test(ctx.nightlyMaintenance()), 'maintenance reports a missing published file');
const auditRows = must(api('admin.audit', admin2, {}), 'audit');
['publish', 'republish', 'download', 'bulk_zip', 'police_access_changed', 'withdraw', 'employee_deactivated', 'login_failed', 'maintenance']
  .forEach(a => ok(auditRows.some(x => x.action === a), 'audit has ' + a));

console.log('\nRESULT: ' + pass + ' passed, ' + fail + ' failed');
process.exit(fail ? 1 : 0);
