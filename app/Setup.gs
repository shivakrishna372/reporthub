/**
 * ReportHub – one-time setup. Run from the script editor, signed in as the TEAM Gmail.
 *
 *   setup()            creates the Drive folders, the "ReportHub Data" sheet and the Super Admin login.
 *                      The Execution log shows the Super Admin's temporary password ONCE.
 *   shareWithAdmin()   shares the ReportHub folder with the Admin Gmail (Editor), for backups and maintenance.
 *   installTriggers()  schedules the nightly maintenance check (22:30 IST).
 */

function setup() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(APP.DATA_SHEET_PROP)) {
    throw new Error('ReportHub is already set up. To start again, delete the script property ' +
      APP.DATA_SHEET_PROP + ' (Project Settings › Script properties) and run setup() again.');
  }
  var me = Session.getEffectiveUser().getEmail();

  // 1. Folders
  var root = getOrCreateChildFolder_(DriveApp.getRootFolder(), 'ReportHub');
  var team = getOrCreateChildFolder_(root, 'TEAM REPORTS');
  var published = getOrCreateChildFolder_(root, 'PUBLISHED (app-managed, do not edit)');
  var archive = getOrCreateChildFolder_(root, 'ARCHIVE');
  var system = getOrCreateChildFolder_(root, 'SYSTEM (app-managed, do not edit)');

  // 2. Data spreadsheet with one tab per table, all cells plain text.
  var ss = SpreadsheetApp.create('ReportHub Data');
  DriveApp.getFileById(ss.getId()).moveTo(system);
  Object.keys(SCHEMA).forEach(function (name, i) {
    var sh = i === 0 ? ss.getSheets()[0].setName(name) : ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), Math.max(SCHEMA[name].length, 2)).setNumberFormat('@');
    sh.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  props.setProperty(APP.DATA_SHEET_PROP, ss.getId());
  Db.resetCache();

  // 3. Settings
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { Settings.set(k, DEFAULT_SETTINGS[k]); });
  Settings.set('root_id', root.getId());
  Settings.set('team_reports_id', team.getId());
  Settings.set('published_id', published.getId());
  Settings.set('archive_id', archive.getId());
  Settings.set('system_id', system.getId());
  Settings.set('team_gmail', me);

  // 4. Super Admin login (temporary password, must be changed at first sign-in)
  var temp = Auth.tempPassword();
  Db.insert('Users', {
    id: newId_(), username: 'admin', displayName: 'Super Admin', role: 'super_admin', employeeId: '',
    passHash: Auth.makeHash(temp), mustChange: 'yes', status: 'active', failed: 0, createdAt: nowIso_()
  });
  Audit.log({ username: 'setup', role: 'system' }, 'setup', 'ReportHub', 'installed by ' + me);

  Logger.log('ReportHub is set up.');
  Logger.log('Folders: ' + root.getUrl());
  Logger.log('Data sheet: ' + ss.getUrl());
  Logger.log('Super Admin username: admin');
  Logger.log('Temporary password (shown only now): ' + temp);
  Logger.log('Next: Deploy › New deployment › Web app (Execute as: Me, Who has access: Anyone).');
}

/** Shares the whole ReportHub folder with the Admin Gmail as Editor (needed for the backup job). */
function shareWithAdmin() {
  var root = DriveApp.getFolderById(Settings.get('root_id'));
  var email = Settings.get('admin_email');
  root.addEditor(email);
  Audit.log({ username: 'setup', role: 'system' }, 'shared_with_admin', email, 'Editor on ReportHub folder');
  Logger.log('Shared ' + root.getName() + ' with ' + email + '.');
  Logger.log('ReportHub folder ID (paste into the backup project): ' + root.getId());
  Logger.log('ReportHub Data sheet ID (paste into the backup project): ' +
    PropertiesService.getScriptProperties().getProperty(APP.DATA_SHEET_PROP));
}

/** Schedules nightly maintenance at about 22:30 India time. Safe to run more than once. */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'nightlyMaintenance') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('nightlyMaintenance').timeBased().everyDays(1).atHour(22).nearMinute(30)
    .inTimezone(APP.TZ).create();
  Logger.log('Nightly maintenance scheduled for about 22:30 IST.');
}

function getOrCreateChildFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
