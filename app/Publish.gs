/**
 * ReportHub – publishing. The only way a file becomes visible to police.
 * Original files are only READ. Published copies go to PUBLISHED/<employee>/...
 */

var Publish = (function () {

  var ALLOWED = {
    daily: ['xlsx'],
    weekly: ['xlsx', 'xls'],
    doc: ['docx', 'doc', 'xlsx', 'xls', 'pdf']
  };

  function ext(name) { var m = String(name).match(/\.([a-z0-9]+)$/i); return m ? m[1].toLowerCase() : ''; }

  function fingerprint(fileId) {
    var f = Drive.Files.get(fileId, { fields: 'id,name,size,modifiedTime,md5Checksum,trashed,mimeType' });
    if (f.trashed) throw userError_('That file is in the Drive Trash.');
    return { id: f.id, name: f.name, size: Number(f.size || 0), modified: f.modifiedTime, md5: f.md5Checksum || '', mime: f.mimeType };
  }

  /** Throws unless the file sits directly in one of this employee's working category folders. */
  function assertMine(emp, fileId, categoryKey) {
    var allowed = Employees.folders(emp).working || {};
    var wanted = categoryKey ? [allowed[categoryKey]] : Object.keys(allowed).map(function (k) { return allowed[k]; });
    var parents = DriveApp.getFileById(fileId).getParents();
    while (parents.hasNext()) {
      if (wanted.indexOf(parents.next().getId()) >= 0) return true;
    }
    throw userError_('That file is not in your ' + (categoryKey ? categoryByKey_(categoryKey).label : 'working') + ' folder.');
  }

  /** Files directly inside one of my working category folders. */
  function listMyFiles(user, categoryKey) {
    var emp = Employees.forUser(user);
    var folderId = (Employees.folders(emp).working || {})[categoryKey];
    if (!folderId) throw userError_('Folder for ' + categoryKey + ' not found.');
    var out = [], it = DriveApp.getFolderById(folderId).getFiles();
    while (it.hasNext()) {
      var f = it.next();
      if (/^~\$/.test(f.getName()) || f.isTrashed()) continue;
      out.push({ id: f.getId(), name: f.getName(), modified: f.getLastUpdated().toISOString(),
                 modifiedText: fmtDateTime_(f.getLastUpdated()), size: f.getSize() });
    }
    out.sort(function (a, b) { return b.modified.localeCompare(a.modified); });
    return { files: out, registeredWorkbookId: emp.dailyWorkbookId };
  }

  /** Conflict copies made by Drive for Desktop, e.g. "name (1).xlsx", changed in the last 24 h. */
  function conflictCopies(fileId) {
    var file = DriveApp.getFileById(fileId);
    var base = file.getName().replace(/\.[^.]+$/, '');
    var parent = file.getParents().next();
    var since = Date.now() - APP.CONFLICT_WINDOW_HOURS * 3600000;
    var out = [], it = parent.getFiles();
    while (it.hasNext()) {
      var f = it.next();
      if (f.getId() === fileId || f.isTrashed()) continue;
      var n = f.getName();
      var looksLikeCopy = n.indexOf(base + ' (') === 0 || /conflict/i.test(n);
      if (looksLikeCopy && f.getLastUpdated().getTime() > since) out.push(n);
    }
    return out;
  }

  function readPackage(blob) {
    var parts = {};
    var zipBlob = blob.copyBlob().setContentType('application/zip');
    Utilities.unzip(zipBlob).forEach(function (b) {
      var n = b.getName();
      if (!n || /\/$/.test(n)) return;
      parts[n] = /\.(xml|rels)$/i.test(n) ? { text: b.getDataAsString('UTF-8') } : { bin: b };
    });
    return parts;
  }

  function writePackage(parts, fileName) {
    var names = Object.keys(parts).sort(function (a, b) {
      return (a === '[Content_Types].xml' ? -1 : 0) - (b === '[Content_Types].xml' ? -1 : 0);
    });
    var blobs = names.map(function (n) {
      var p = parts[n];
      if (typeof p.text === 'string') {
        return Utilities.newBlob('').setDataFromString(p.text, 'UTF-8').setName(n).setContentType('application/xml');
      }
      return p.bin.copyBlob().setName(n);
    });
    return Utilities.zip(blobs, fileName).setContentType(APP.XLSX_MIME);
  }

  /** Step 1 of a daily publish: what Drive has, and the sheets inside. */
  function inspectWorkbook(user, fileId) {
    var emp = Employees.forUser(user);
    assertMine(emp, fileId, 'daily');
    var fp = fingerprint(fileId);
    if (ext(fp.name) !== 'xlsx') throw userError_('Daily reports must be .xlsx workbooks. Open the file in Excel and use Save As › Excel Workbook (.xlsx).');
    var parts = readPackage(DriveApp.getFileById(fileId).getBlob());
    var described = XlsxExtract.describeWorkbook(parts, emp.dateCell || null);
    var sst = XlsxExtract.sharedStrings(parts);
    var sheets = described.sheets.map(function (s) {
      return {
        index: s.index, name: s.name, layout: s.info.layout, nameDate: s.info.nameDate || '',
        cellDate: s.info.cellDate || '', date: s.info.effectiveDate || '', issues: s.info.issues,
        preview: s.isWorksheet ? XlsxExtract.previewSheet(parts, s.index, 8, sst) : []
      };
    });
    return {
      file: { id: fp.id, name: fp.name, size: fp.size, modified: fp.modified, modifiedText: fmtDateTime_(new Date(fp.modified)) },
      kind: described.kind, sheets: sheets, conflicts: conflictCopies(fileId), today: todayIst_(), reportDate: Status.context().reportDate
    };
  }

  function nextVersion(empId, category, matcher) {
    var prev = Db.find('Publications', function (p) {
      return p.employeeId === empId && p.category === category && matcher(p);
    });
    var v = 0;
    prev.forEach(function (p) { v = Math.max(v, Number(p.version || 0)); });
    return { version: v + 1, previous: prev.filter(function (p) { return p.status === 'live'; }) };
  }

  function monthFolder(parentId, ddmmyyyy) {
    var p = ddmmyyyy.split('-');
    return getOrCreateChildFolder_(DriveApp.getFolderById(parentId), p[2] + '-' + p[1]);
  }

  function requireFresh(args, fp) {
    if (!args.confirmSaved) throw userError_('Tick "The save time shown matches my last Ctrl+S" before publishing.');
    if (args.seenModified && args.seenModified !== fp.modified) {
      throw userError_('The file changed in Drive after you checked it (now saved at ' +
        fmtDateTime_(new Date(fp.modified)) + '). Click "Check file" again.');
    }
  }

  /** Step 2 of a daily publish. */
  function publishDaily(user, args) {
    var emp = Employees.forUser(user);
    assertMine(emp, args.fileId, 'daily');
    var date = normDate_(args.reportDate);
    return Db.withLock(function () {
      var fp = fingerprint(args.fileId);
      requireFresh(args, fp);
      var original = DriveApp.getFileById(args.fileId).getBlob();
      var parts = readPackage(original);
      var described = XlsxExtract.describeWorkbook(parts, emp.dateCell || null);
      var sheet = described.sheets[Number(args.sheetIndex)];
      if (!sheet || !sheet.isWorksheet || sheet.info.layout === 'weekly') throw userError_('Choose a daily report sheet.');
      if (sheet.name !== args.sheetName) throw userError_('The workbook changed since you checked it. Click "Check file" again.');

      var info = sheet.info;
      var matchesDate = info.nameDate === date || info.cellDate === date || info.effectiveDate === date;
      if (!matchesDate) {
        throw userError_('Sheet "' + sheet.name.trim() + '" is not for ' + date + ' (name says ' + (info.nameDate || '—') +
          ', Date cell says ' + (info.cellDate || '—') + '). Choose the right sheet or date.');
      }
      var notes = [];
      if (info.nameDate && info.cellDate && info.nameDate !== info.cellDate) {
        if (!args.mismatchConfirmed) {
          throw userError_('MISMATCH: The sheet name says ' + info.nameDate + ' but the Date cell says ' + info.cellDate +
            '. Confirm which date this report is for.');
        }
        notes.push('Employee confirmed date ' + date + ' (name ' + info.nameDate + ', Date cell ' + info.cellDate + ')');
      }
      var same = XlsxExtract.findSheetsForDate(described, date);
      if (same.length > 1) notes.push('Chosen from ' + same.length + ' sheets for this date: "' + sheet.name.trim() + '"');

      var result = XlsxExtract.extractSheet(parts, sheet.index);
      var check = XlsxExtract.verifyExtraction(parts, result.parts, sheet.index);
      if (!check.ok) throw new Error('Extraction check failed: ' + check.problems.join('; '));
      var warnings = [];
      if (result.report.crossSheetFormulas.length) {
        warnings.push('This sheet has formulas that refer to other sheets; they cannot calculate in the one-date file: ' +
          result.report.crossSheetFormulas.slice(0, 3).join(' | '));
      }

      var ver = nextVersion(emp.id, 'daily', function (p) { return p.reportDate === date; });
      var pubFolders = Employees.folders(emp).published;
      var fileName = cleanName_(emp.code + ' Daily Report ' + date + ' v' + ver.version) + '.xlsx';
      var out = monthFolder(pubFolders.daily, date).createFile(writePackage(result.parts, fileName));

      // Complete workbook: keep ONE latest published copy per employee, byte-for-byte.
      var wbName = cleanName_(emp.code + ' Daily Workbook (latest published)') + '.xlsx';
      var wbId = emp.publishedWorkbookId;
      var wbExists = false;
      if (wbId) { try { wbExists = !DriveApp.getFileById(wbId).isTrashed(); } catch (e) { wbExists = false; } }
      if (wbExists) {
        Drive.Files.update({ name: wbName }, wbId, original.copyBlob());
      } else {
        wbId = DriveApp.getFolderById(pubFolders.daily).createFile(original.copyBlob().setName(wbName)).getId();
      }

      ver.previous.forEach(function (p) { Db.update('Publications', 'id', p.id, { status: 'superseded' }); });
      var pub = {
        id: newId_(), employeeId: emp.id, category: 'daily', reportDate: date, version: ver.version,
        sourceFileId: fp.id, sourceName: fp.name, sourceModified: fp.modified, sourceSize: fp.size,
        sheetName: sheet.name, note: notes.join('; '), fileId: out.getId(), fileName: fileName,
        publishedBy: user.username, publishedAt: nowIso_(), status: 'live'
      };
      Db.insert('Publications', pub);
      var empPatch = { publishedWorkbookId: wbId, publishedWorkbookAt: nowIso_() };
      if (!emp.dailyWorkbookId) empPatch.dailyWorkbookId = fp.id;
      Db.update('Employees', 'id', emp.id, empPatch);
      Audit.log(user, ver.version > 1 ? 'republish' : 'publish', 'daily ' + date + ' ' + emp.code,
        'sheet "' + sheet.name + '" v' + ver.version + (notes.length ? '; ' + notes.join('; ') : ''));
      return { version: ver.version, date: date, sheet: sheet.name, warnings: warnings, notes: notes,
               publishedAt: fmtDateTime_(new Date()) };
    });
  }

  function hasMacros(blob) {
    try {
      return Utilities.unzip(blob.copyBlob().setContentType('application/zip')).some(function (b) {
        return /vbaProject\.bin$/i.test(b.getName());
      });
    } catch (e) { return false; }
  }

  /** Checks the file really is the type its name says (first bytes), and has no macros. */
  function validateFile(file, allowed) {
    var e = ext(file.getName());
    if (allowed.indexOf(e) < 0) throw userError_('Allowed file types here: ' + allowed.join(', ') + '.');
    var blob = file.getBlob();
    var b = blob.getBytes();
    var sig = function (arr) { return arr.every(function (v, i) { return ((b[i] + 256) % 256) === v; }); };
    var zip = sig([0x50, 0x4B, 0x03, 0x04]), ole = sig([0xD0, 0xCF, 0x11, 0xE0]), pdf = sig([0x25, 0x50, 0x44, 0x46]);
    var ok = (e === 'xlsx' || e === 'docx') ? zip : (e === 'xls' || e === 'doc') ? ole : e === 'pdf' ? pdf : false;
    if (!ok) throw userError_('"' + file.getName() + '" is not a valid .' + e + ' file.');
    if (zip && hasMacros(blob)) throw userError_('Files containing macros cannot be published.');
    if (file.getSize() > 25 * 1024 * 1024) throw userError_('Files larger than 25 MB cannot be published.');
  }

  function publishWeekly(user, args) {
    var emp = Employees.forUser(user);
    assertMine(emp, args.fileId, 'weekly');
    var start = normDate_(args.periodStart);
    if (weekday_(start) !== 1) throw userError_('A reporting week starts on a Monday.');
    var end = addDays_(start, 5);
    return Db.withLock(function () {
      var fp = fingerprint(args.fileId);
      requireFresh(args, fp);
      var file = DriveApp.getFileById(args.fileId);
      validateFile(file, ALLOWED.weekly);
      var note = '';
      if (ext(fp.name) === 'xlsx') {
        var d = XlsxExtract.describeWorkbook(readPackage(file.getBlob()));
        var w = d.sheets.filter(function (s) { return s.info.layout === 'weekly'; })[0];
        var found = w && w.info.period ? w.info.period.split(' to ')[0] : '';
        if (found && found !== start && !args.mismatchConfirmed) {
          throw userError_('MISMATCH: The workbook says the period starts ' + found + ', but you chose ' + start + '. Confirm the week.');
        }
        if (found && found !== start) note = 'Employee confirmed week ' + start + ' (workbook says ' + found + ')';
      }
      var ver = nextVersion(emp.id, 'weekly', function (p) { return p.periodStart === start; });
      var name = cleanName_(emp.code + ' Weekly Report ' + start + ' to ' + end + ' v' + ver.version) + '.' + ext(fp.name);
      var copy = file.makeCopy(name, DriveApp.getFolderById(Employees.folders(emp).published.weekly));
      ver.previous.forEach(function (p) { Db.update('Publications', 'id', p.id, { status: 'superseded' }); });
      Db.insert('Publications', {
        id: newId_(), employeeId: emp.id, category: 'weekly', periodStart: start, periodEnd: end, version: ver.version,
        sourceFileId: fp.id, sourceName: fp.name, sourceModified: fp.modified, sourceSize: fp.size, note: note,
        fileId: copy.getId(), fileName: name, publishedBy: user.username, publishedAt: nowIso_(), status: 'live'
      });
      Audit.log(user, ver.version > 1 ? 'republish' : 'publish', 'weekly ' + start + ' ' + emp.code, 'v' + ver.version);
      return { version: ver.version, periodStart: start, periodEnd: end, publishedAt: fmtDateTime_(new Date()) };
    });
  }

  /** Word documents, letters and any extra categories. */
  function publishDocument(user, args) {
    var emp = Employees.forUser(user);
    var cat = categoryByKey_(args.category);
    if (cat.key === 'daily' || cat.key === 'weekly') throw userError_('Use the daily or weekly publish screen.');
    assertMine(emp, args.fileId, cat.key);
    var title = plainText_(args.title, 150);
    if (!title) throw userError_('Enter a title.');
    var date = normDate_(args.date);
    return Db.withLock(function () {
      var fp = fingerprint(args.fileId);
      requireFresh(args, fp);
      var file = DriveApp.getFileById(args.fileId);
      validateFile(file, ALLOWED.doc);
      var ver = nextVersion(emp.id, cat.key, function (p) { return p.sourceFileId === fp.id; });
      var name = cleanName_(emp.code + ' ' + date + ' ' + title + ' v' + ver.version).slice(0, 150) + '.' + ext(fp.name);
      var copy = file.makeCopy(name, DriveApp.getFolderById(Employees.folders(emp).published[cat.key]));
      ver.previous.forEach(function (p) { Db.update('Publications', 'id', p.id, { status: 'superseded' }); });
      Db.insert('Publications', {
        id: newId_(), employeeId: emp.id, category: cat.key, reportDate: date, title: title,
        reference: plainText_(args.reference, 100), version: ver.version, sourceFileId: fp.id, sourceName: fp.name,
        sourceModified: fp.modified, sourceSize: fp.size, fileId: copy.getId(), fileName: name,
        publishedBy: user.username, publishedAt: nowIso_(), status: 'live'
      });
      Audit.log(user, ver.version > 1 ? 'republish' : 'publish', cat.label + ' ' + emp.code, title + ' v' + ver.version);
      return { version: ver.version, title: title, publishedAt: fmtDateTime_(new Date()) };
    });
  }

  /** Hides a published version from police. The file and record are kept. */
  function withdraw(admin, pubId, reason) {
    if (!cleanName_(reason)) throw userError_('Give a reason for withdrawing.');
    return Db.withLock(function () {
      var p = Db.get('Publications', 'id', pubId);
      if (!p) throw userError_('Publication not found.');
      if (p.status === 'withdrawn') throw userError_('Already withdrawn.');
      Db.update('Publications', 'id', pubId, { status: 'withdrawn', withdrawnBy: admin.username, withdrawnAt: nowIso_(), withdrawReason: cleanName_(reason) });
      Audit.log(admin, 'withdraw', p.category + ' ' + (p.reportDate || p.periodStart || p.title), reason);
      return true;
    });
  }

  function registerWorkbook(user, fileId) {
    var emp = Employees.forUser(user);
    assertMine(emp, fileId, 'daily');
    return Db.withLock(function () {
      Db.update('Employees', 'id', emp.id, { dailyWorkbookId: fileId });
      Audit.log(user, 'workbook_registered', emp.code, DriveApp.getFileById(fileId).getName());
      return true;
    });
  }

  return { listMyFiles: listMyFiles, inspectWorkbook: inspectWorkbook, publishDaily: publishDaily,
           publishWeekly: publishWeekly, publishDocument: publishDocument, withdraw: withdraw,
           registerWorkbook: registerWorkbook, readPackage: readPackage };
})();
