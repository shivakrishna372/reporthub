/**
 * ReportHub – nightly backup. Runs in the ADMIN Gmail (gandeshivakrishna@gmail.com), NOT the team Gmail.
 *
 * Copies are made by and owned by the Admin Gmail, so nothing done on a team laptop can delete them.
 *
 * One-time setup (see the setup guide):
 *   1. Paste the two IDs below (shareWithAdmin() in the team project prints them).
 *   2. Run nightlyBackup() once by hand and allow access.
 *   3. Run installBackupTrigger().
 *
 * Other functions:
 *   restoreMissingPublished()  copies back any published file that has gone missing, from the newest backup.
 */

var ROOT_FOLDER_ID = 'PASTE_REPORTHUB_FOLDER_ID_HERE';
var DATA_SHEET_ID = 'PASTE_REPORTHUB_DATA_SHEET_ID_HERE';

var BACKUP_ROOT_NAME = 'ReportHub Backups';
var TZ = 'Asia/Kolkata';
var TIME_BUDGET_MS = 5 * 60 * 1000;     // stay under Apps Script's 6-minute limit
var COPY_FOLDERS = ['TEAM REPORTS', 'PUBLISHED (app-managed, do not edit)', 'SYSTEM (app-managed, do not edit)'];

function nightlyBackup() {
  var started = Date.now();
  var props = PropertiesService.getScriptProperties();
  var since = Number(props.getProperty('LAST_BACKUP_MS') || 0);   // 0 = first run: copy everything
  var root = DriveApp.getFolderById(ROOT_FOLDER_ID);
  var backups = getOrCreate_(DriveApp.getRootFolder(), BACKUP_ROOT_NAME);
  var tonight = getOrCreate_(backups, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
  var copied = 0, bytes = 0, partial = false, errors = [];

  COPY_FOLDERS.forEach(function (name) {
    if (partial) return;
    var it = root.getFoldersByName(name);
    if (!it.hasNext()) return;
    walk_(it.next(), getOrCreate_(tonight, name), function (file, destFolder) {
      if (Date.now() - started > TIME_BUDGET_MS) { partial = true; return false; }
      var isDataSheet = file.getId() === DATA_SHEET_ID;
      if (!isDataSheet && file.getLastUpdated().getTime() <= since) return true;
      try {
        file.makeCopy(file.getName(), destFolder);
        copied++; bytes += file.getSize();
      } catch (e) { errors.push(file.getName() + ': ' + e.message); }
      return true;
    });
  });

  var retention = Number(readSetting_('backup_retention_days') || 365);
  var removed = retention > 0 ? applyRetention_(backups, retention) : 0;
  var sizeMb = Math.round(folderSize_(backups) / 1048576);

  var status;
  if (partial) status = 'PARTIAL – time limit reached after ' + copied + ' file(s); the rest will be copied tomorrow';
  else status = 'OK – ' + copied + ' file(s) copied' + (removed ? ', ' + removed + ' old backup day(s) removed' : '');
  if (errors.length) status = 'ERRORS – ' + errors.length + ' file(s) failed: ' + errors.slice(0, 5).join('; ');
  if (!partial && !errors.length) props.setProperty('LAST_BACKUP_MS', String(started));

  writeSetting_('backup_last_run', Utilities.formatDate(new Date(), TZ, 'dd-MM-yyyy HH:mm'));
  writeSetting_('backup_last_status', status.slice(0, 500));
  writeSetting_('backup_size_mb', String(sizeMb));
  if (errors.length || partial) {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'ReportHub backup: ' + status.split(' – ')[0], status);
  }
  Logger.log(status + ' · backup size ' + sizeMb + ' MB');
  return status;
}

/** Copies back any live/superseded published file that no longer exists, from the newest backup copy. */
function restoreMissingPublished() {
  var ss = SpreadsheetApp.openById(DATA_SHEET_ID);
  var sh = ss.getSheetByName('Publications');
  var values = sh.getDataRange().getValues();
  var head = values[0];
  var col = function (n) { return head.indexOf(n); };
  var backups = getOrCreate_(DriveApp.getRootFolder(), BACKUP_ROOT_NAME);
  var restoredFolder = getOrCreate_(getOrCreate_(DriveApp.getFolderById(ROOT_FOLDER_ID), 'PUBLISHED (app-managed, do not edit)'), 'RESTORED');
  var restored = [], notFound = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (row[col('status')] === 'withdrawn') continue;
    var fileId = String(row[col('fileId')]), name = String(row[col('fileName')]);
    var ok = false;
    try { ok = !DriveApp.getFileById(fileId).isTrashed(); } catch (e) { ok = false; }
    if (ok) continue;
    var newest = null;
    var hits = backups.searchFiles('title = "' + name.replace(/"/g, '\\"') + '" and trashed = false');
    while (hits.hasNext()) {
      var h = hits.next();
      if (!newest || h.getDateCreated() > newest.getDateCreated()) newest = h;
    }
    if (!newest) { notFound.push(name); continue; }
    var copy = newest.makeCopy(name, restoredFolder);
    sh.getRange(r + 1, col('fileId') + 1).setValue(copy.getId());
    restored.push(name);
  }
  var msg = 'Restored ' + restored.length + ' file(s)' + (notFound.length ? '; no backup found for: ' + notFound.join(', ') : '');
  Logger.log(msg);
  return msg;
}

/** Schedules nightlyBackup() for about 23:00 India time. */
function installBackupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'nightlyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('nightlyBackup').timeBased().everyDays(1).atHour(23).inTimezone(TZ).create();
  Logger.log('Nightly backup scheduled for about 23:00 IST.');
}

// ------------------------------------------------------------------ helpers

function walk_(src, dest, fn) {
  var files = src.getFiles();
  while (files.hasNext()) { if (fn(files.next(), dest) === false) return false; }
  var subs = src.getFolders();
  while (subs.hasNext()) {
    var s = subs.next();
    if (s.getName() === 'RESTORED') continue;
    if (walk_(s, getOrCreate_(dest, s.getName()), fn) === false) return false;
  }
  return true;
}

/** Moves backup day-folders older than `days` to the Trash. Monthly snapshots are not special-cased. */
function applyRetention_(backups, days) {
  var cutoff = Date.now() - days * 86400000, removed = 0;
  var it = backups.getFolders();
  while (it.hasNext()) {
    var f = it.next();
    var m = f.getName().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) continue;
    if (Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) < cutoff) { f.setTrashed(true); removed++; }
  }
  return removed;
}

function folderSize_(folder) {
  var total = 0, files = folder.getFiles();
  while (files.hasNext()) total += files.next().getSize();
  var subs = folder.getFolders();
  while (subs.hasNext()) total += folderSize_(subs.next());
  return total;
}

function getOrCreate_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function readSetting_(key) {
  var sh = SpreadsheetApp.openById(DATA_SHEET_ID).getSheetByName('Settings');
  var v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === key) return String(v[i][1]);
  return '';
}

function writeSetting_(key, value) {
  var sh = SpreadsheetApp.openById(DATA_SHEET_ID).getSheetByName('Settings');
  var v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === key) { sh.getRange(i + 1, 2).setValue(value); return; }
  }
  sh.appendRow([key, value]);
}
