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
