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
