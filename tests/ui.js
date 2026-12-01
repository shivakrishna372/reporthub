// Browser test: the real page (Index/Styles/App) in headless Chrome, wired to the real server code
// running on the in-memory Google stand-ins. Usage: node tests/ui.js <app dir> <daily.xlsx> <weekly.xlsx> <out dir>
const fs = require('fs'), path = require('path'), vm = require('vm');
const { chromium } = require('/home/claude/tools/node_modules/playwright-core');
const { createGas } = require('./gasmock');
const [appDir, dailyPath, weeklyPath, outDir] = process.argv.slice(2);
fs.mkdirSync(outDir, { recursive: true });

const IST = (y, m, d, hh, mm) => Date.UTC(y, m - 1, d, hh, mm) - 330 * 60000;
const env = createGas({ now: IST(2026, 12, 1, 14, 0) });
const ctx = vm.createContext(Object.assign({}, env.gas));
fs.readdirSync(appDir).filter(f => f.endsWith('.gs')).sort().forEach(f => vm.runInContext(fs.readFileSync(path.join(appDir, f), 'utf8'), ctx));
const api = (a, t, x) => { ctx.Db.resetCache(); return ctx.api(a, t, x); };
const must = (r) => { if (!r.ok) throw new Error(JSON.stringify(r)); return r.data; };

// ---- data: setup, 5 employees, Shiva publishes a few reports
ctx.setup();
const adminTemp = env.state.log.find(l => l.startsWith('Temporary password')).split(': ')[1];
let at = must(api('auth.login', null, { username: 'admin', password: adminTemp })).token;
must(api('auth.changePassword', at, { oldPassword: adminTemp, newPassword: 'Admin2026pass' }));
const emps = {};
[['Gande Shiva Krishna', 'shiva', 'Server Administrator- L1', 'super_admin'], ['Employee Two', 'emp2', 'Engineer'], ['Employee Three', 'emp3', 'Engineer'],
 ['Employee Four', 'emp4', 'Engineer'], ['Employee Five', 'emp5', 'Engineer']].forEach(([n, u, d, r]) => { emps[u] = must(api('admin.addEmployee', at, { name: n, username: u, designation: d, role: r })); });
const st = must(api('auth.login', null, { username: 'shiva', password: emps.shiva.tempPassword })).token;
must(api('auth.changePassword', st, { oldPassword: emps.shiva.tempPassword, newPassword: 'Report2026x' }));
const f1 = JSON.parse(emps.shiva.employee.foldersJson);
const dailyId = env.putFile(f1.working.daily, 'Daily_Report_Gande_Shiva_Krishna.xlsx', fs.readFileSync(dailyPath), ctx.APP.XLSX_MIME);
const insp = must(api('emp.inspect', st, { fileId: dailyId }));
const pub = (name, date, extra) => { const s = insp.sheets.find(x => x.name.trim() === name);
  must(api('emp.publishDaily', st, Object.assign({ fileId: dailyId, sheetIndex: s.index, sheetName: s.name, reportDate: date, seenModified: insp.file.modified, confirmSaved: true }, extra || {}))); };
pub('30-11-2026', '30-11-2026'); pub('28-11-2026', '28-11-2026');
const st2 = must(api('auth.login', null, { username: 'emp2', password: emps.emp2.tempPassword })).token;
must(api('auth.changePassword', st2, { oldPassword: emps.emp2.tempPassword, newPassword: 'Report2026x' }));
const f2 = JSON.parse(emps.emp2.employee.foldersJson);
const d2 = env.putFile(f2.working.daily, 'Daily_Report_Employee_Two.xlsx', fs.readFileSync(dailyPath), ctx.APP.XLSX_MIME);
const i2 = must(api('emp.inspect', st2, { fileId: d2 }));
const s2 = i2.sheets.find(x => x.name.trim() === '30-11-2026');
must(api('emp.publishDaily', st2, { fileId: d2, sheetIndex: s2.index, sheetName: s2.name, reportDate: '30-11-2026', seenModified: i2.file.modified, confirmSaved: true }));
const wid = env.putFile(f1.working.weekly, 'WEEKLY_REPORT_SHIVA_KRISHNA_23-28_NOV_2026.xlsx', fs.readFileSync(weeklyPath), ctx.APP.XLSX_MIME);
must(api('emp.publishWeekly', st, { fileId: wid, periodStart: '23-11-2026', seenModified: ctx.Drive.Files.get(wid).modifiedTime, confirmSaved: true }));
const AdmZip = require('/home/claude/tools/node_modules/adm-zip');
const z = new AdmZip(); z.addFile('[Content_Types].xml', Buffer.from('<Types/>'));
const lid = env.putFile(f1.working.letters_issued, 'Letter to DCP.docx', z.toBuffer());
must(api('emp.publishDocument', st, { fileId: lid, category: 'letters_issued', title: 'Letter to DCP – server room access', date: '27-11-2026', reference: 'RH/IT/045/2026', seenModified: ctx.Drive.Files.get(lid).modifiedTime, confirmSaved: true }));

// ---- page
function pageHtml(page) {
  let html = fs.readFileSync(path.join(appDir, 'Index.html'), 'utf8');
  html = html.replace("<?!= include('Styles'); ?>", fs.readFileSync(path.join(appDir, 'Styles.html'), 'utf8'))
             .replace("<?!= include('App'); ?>", fs.readFileSync(path.join(appDir, 'App.html'), 'utf8'))
             .replace('<?= page ?>', JSON.stringify(page)).replace('<?= resetToken ?>', '""').replace('<?= baseUrl ?>', '"https://script.google.com/macros/s/TEST/exec"');
  const stub = `<script>window.google={script:{run:(function(){function R(s,f){this.s=s;this.f=f;}
    R.prototype.withSuccessHandler=function(fn){return new R(fn,this.f)};R.prototype.withFailureHandler=function(fn){return new R(this.s,fn)};
    R.prototype.api=function(a,t,x){var self=this;window.rhApi(a,t,x).then(function(r){self.s&&self.s(r)},function(e){self.f&&self.f(e)})};
    return new R();})(),url:{getLocation:function(cb){cb({parameter:{}})}}}};</script>`;
  return html.replace('<head>', '<head>' + stub);
}

(async () => {
  const browser = await chromium.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'] });
  const context = await browser.newContext({ viewport: { width: 1280, height: 860 }, acceptDownloads: true });
  await context.exposeFunction('rhApi', (a, t, x) => api(a, t, x));
  const page = await context.newPage();
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  const shot = async (name) => { await page.waitForTimeout(250); await page.screenshot({ path: path.join(outDir, name + '.png'), fullPage: true }); };
  const results = [];
  const check = (c, m) => { results.push((c ? 'PASS ' : 'FAIL ') + m); };

  // 1. Portal closed
  await page.setContent(pageHtml('portal')); await page.waitForSelector('h1');
  check((await page.textContent('h1')) === 'Portal closed', 'portal shows closed while access is OFF');
  await shot('01_portal_closed');

  // 2. Open with approval -> daily grid
  must(api('admin.setPoliceAccess', at, { mode: 'open', approval: { name: 'Test Officer', designation: 'DSP (IT)', reference: 'TEST/001', date: '01-12-2026' } }));
  await page.setContent(pageHtml('portal')); await page.waitForSelector('#dd');
  await page.fill('#dd', '2026-11-30'); await page.dispatchEvent('#dd', 'change');
  await page.waitForSelector('#dsum');
  const sum = await page.textContent('#dsum');
  check(/2 report\(s\)/.test(sum), 'daily grid: 2 reports selected for 30-11 (' + sum.trim().slice(0, 80) + ')');
  await shot('02_police_daily_30-11');

  // 3. Bulk ZIP for the date, with one unpublished employee selected
  await page.check('#dall');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#dzip')]);
  const zipPath = path.join(outDir, 'bulk_daily_30-11.zip'); await dl.saveAs(zipPath);
  await page.waitForFunction(() => /Done/.test(document.getElementById('dprog').textContent));
  check(dl.suggestedFilename() === 'Daily_Reports_30-11-2026.zip', 'ZIP file name');
  check(/not included/.test(await page.textContent('#dprog')), 'progress line says some not included');
  await shot('03_police_daily_zip_done');

  // 4. Single download
  const [one] = await Promise.all([page.waitForEvent('download'), page.click('[data-dl]')]);
  await one.saveAs(path.join(outDir, 'single.xlsx'));
  check(/Daily Report 30-11-2026\.xlsx$/.test(one.suggestedFilename()), 'single download name: ' + one.suggestedFilename());

  // 5. Weekly tab
  await page.click('[data-tab=weekly]'); await page.fill('#wd', '2026-11-25'); await page.dispatchEvent('#wd', 'change');
  await page.waitForSelector('#wsum'); await shot('04_police_weekly');
  check(/1 report/.test(await page.textContent('#wsum')), 'weekly grid shows 1 report');

  // 6. Documents tab
  await page.click('[data-tab=docs]'); await page.selectOption('#fc', ''); await page.click('#fgo');
  await page.waitForSelector('#lsum'); await shot('05_police_documents');
  check(/document\(s\) found/.test(await page.textContent('#lsum')), 'documents list');

  // 7. Mobile view
  await page.setViewportSize({ width: 390, height: 844 });
  await page.click('[data-tab=daily]'); await page.waitForSelector('#dsum'); await shot('06_police_mobile');
  await page.setViewportSize({ width: 1280, height: 860 });

  // 8. Staff: Shiva (employee + admin)
  await page.setContent(pageHtml('staff')); await page.waitForSelector('#su');
  await page.fill('#su', 'shiva'); await page.fill('#sp', 'Report2026x'); await page.click('#slogin');
  await page.waitForSelector('[data-go=pubDaily]'); await shot('07_employee_dashboard');
  check(true, 'employee dashboard loads');

  // 9. Publish daily: 20-11 mismatch flow
  await page.click('[data-go=pubDaily]'); await page.waitForSelector('#pfile'); await page.click('#pcheck');
  await page.waitForSelector('#pdate'); await page.fill('#pdate', '2026-11-20'); await page.dispatchEvent('#pdate', 'change');
  await page.waitForSelector('#pmm'); await shot('08_publish_daily_mismatch');
  await page.check('#psaved'); await page.click('#pgo');
  await page.waitForSelector('#presult .notice'); check(/Confirm which date/.test(await page.textContent('#presult')), 'mismatch blocks until confirmed');
  await page.check('#pmm'); await page.click('#pgo');
  await page.waitForSelector('#pdone'); await shot('09_publish_daily_done');
  check(/Published Daily Report 20-11-2026/.test(await page.textContent('#pbody')), 'publish after confirmation');

  // 10. Duplicate date 17-11
  await page.click('#pdone'); await page.click('[data-go=pubDaily]'); await page.waitForSelector('#pfile'); await page.click('#pcheck');
  await page.waitForSelector('#pdate'); await page.fill('#pdate', '2026-11-17'); await page.dispatchEvent('#pdate', 'change');
  await page.waitForSelector('input[name=psheet]');
  check((await page.$$('input[name=psheet]')).length === 2, 'two sheets offered for 17-11');
  await shot('10_publish_daily_duplicate');

  // 11. Admin views
  for (const [k, n] of [['dash', '11_admin_dashboard'], ['emps', '12_admin_employees'], ['access', '13_admin_police_access'], ['settings', '14_admin_settings'], ['audit', '15_admin_activity']]) {
    await page.click('[data-nav=' + k + ']'); await page.waitForTimeout(400); await shot(n);
  }
  // add employee through UI
  await page.click('[data-nav=emps]'); await page.waitForSelector('#en');
  await page.fill('#en', 'Employee Six'); await page.fill('#eu', 'emp6'); await page.fill('#ed', 'Engineer'); await page.click('#eadd');
  await page.waitForSelector('#emsg .notice.ok'); check(/EMP-06/.test(await page.textContent('#emsg')), 'sixth employee added from the Admin panel');
  await shot('16_admin_added_sixth');

  check(errors.length === 0, 'no browser errors' + (errors.length ? ': ' + errors.join(' | ') : ''));
  await browser.close();
  console.log(results.join('\n'));
  console.log('\nUI RESULT: ' + results.filter(r => r.startsWith('PASS')).length + ' passed, ' + results.filter(r => r.startsWith('FAIL')).length + ' failed');
})().catch(e => { console.error(e); process.exit(1); });
