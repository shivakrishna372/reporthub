/**
 * ReportHub – nightly maintenance (team Gmail). Scheduled by installTriggers().
 *  1. Every live published file must still exist.
 *  2. Nothing under the ReportHub folder may be shared publicly or with anyone except the two Gmails.
 *  3. Expired sessions are removed.
 * Problems are emailed to the admin Gmail and shown on the Admin dashboard.
 */

function nightlyMaintenance() {
  var problems = [];
  var started = new Date();

  // 1. Published files present
  var missing = [];
  Db.all('Publications').forEach(function (p) {
    if (p.status === 'withdrawn') return;
    try {
      if (DriveApp.getFileById(p.fileId).isTrashed()) missing.push(p);
    } catch (e) { missing.push(p); }
  });
  if (missing.length) {
    problems.push(missing.length + ' published file(s) missing: ' + missing.slice(0, 10).map(function (p) {
      return p.fileName;
    }).join(', ') + '. Restore them from Trash or run restoreMissingPublished() in the backup project.');
  }

  // 2. Sharing check
  var allowed = [String(Settings.get('admin_email')).toLowerCase(), String(Settings.get('team_gmail')).toLowerCase()];
  var fixed = [];
  walkFolder_(DriveApp.getFolderById(Settings.get('root_id')), function (item, isFolder) {
    var access;
    try { access = item.getSharingAccess(); } catch (e) { return; }
    if (access !== DriveApp.Access.PRIVATE) {
      item.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
      fixed.push(item.getName() + ' (was ' + access + ')');
    }
    if (isFolder) {
      item.getEditors().concat(item.getViewers()).forEach(function (u) {
        var em = String(u.getEmail()).toLowerCase();
        if (em && allowed.indexOf(em) < 0) {
          problems.push('Folder "' + item.getName() + '" is also shared with ' + em + '. Remove that sharing in Drive if it is not intended.');
        }
      });
    }
  });
  if (fixed.length) problems.push('Public sharing removed from: ' + fixed.slice(0, 20).join(', '));

  // 3. Expired sessions
  Db.withLock(function () {
    var now = Date.now();
    Db.find('Sessions', function (s) { return new Date(s.expiresAt).getTime() < now; }).forEach(function (s) {
      Db.remove('Sessions', 'tokenHash', s.tokenHash);
    });
  });

  var status = problems.length ? 'ATTENTION: ' + problems.join(' | ') : 'OK';
  Db.withLock(function () {
    Settings.set('maintenance_last_run', fmtDateTime_(started));
    Settings.set('maintenance_last_status', status.slice(0, 1000));
  });
  Audit.log({ username: 'system', role: 'system' }, 'maintenance', problems.length ? 'issues' : 'ok', status.slice(0, 500));
  if (problems.length) {
    MailApp.sendEmail(Settings.get('admin_email'), 'ReportHub: nightly check needs attention',
      'The nightly ReportHub check found:\n\n- ' + problems.join('\n- ') + '\n\nOpen the Admin panel for details.');
  }
  return status;
}

function walkFolder_(folder, fn) {
  fn(folder, true);
  var files = folder.getFiles();
  while (files.hasNext()) fn(files.next(), false);
  var subs = folder.getFolders();
  while (subs.hasNext()) walkFolder_(subs.next(), fn);
}
