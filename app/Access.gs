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
