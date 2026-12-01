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
