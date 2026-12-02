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
