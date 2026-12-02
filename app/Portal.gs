/**
 * ReportHub – submission statuses and the police portal's server functions.
 * Every portal function calls Access.police() before reading anything.
 */

var Status = (function () {

  var LABELS = {
    published: 'Published', pending: 'Pending', not_submitted: 'Not submitted', missing: 'Missing',
    leave: 'Leave', holiday: 'Holiday', not_required: 'Not a working day', future: '—'
  };

  function context() {
    var holidays = Db.all('Holidays');
    var c = {
      today: todayIst_(),
      nowMin: nowMinutesIst_(),
      cutoffMin: hhmmToMinutes_(Settings.get('daily_cutoff')),
      workingDays: String(Settings.get('working_days') || '1,2,3,4,5,6').split(',').map(Number),
      dueDays: Number(Settings.get('weekly_due_days_after_monday') || 7),
      holidays: holidays
    };
    c.reportDate = prevWorkingDay(c, c.today);
    return c;
  }

  /** Next / previous working day by the team calendar (skips non-working days and holidays). */
  function nextWorkingDay(ctx, date) {
    var d = date;
    for (var i = 0; i < 31; i++) { d = addDays_(d, 1); if (dayType(ctx, null, d) === 'working') return d; }
    return addDays_(date, 1);
  }
  function prevWorkingDay(ctx, date) {
    var d = date;
    for (var i = 0; i < 31; i++) { d = addDays_(d, -1); if (dayType(ctx, null, d) === 'working') return d; }
    return addDays_(date, -1);
  }

  /** A daily report for a date is due at the cut-off time on the next working day. */
  function dailyDue(ctx, date) {
    var due = nextWorkingDay(ctx, date);
    var cmp = dateKey_(ctx.today) - dateKey_(due);
    return { date: due, overdue: cmp > 0 || (cmp === 0 && ctx.nowMin >= ctx.cutoffMin) };
  }

  function employedOn(emp, date) {
    var k = dateKey_(date);
    if (emp.joinedOn && dateKey_(emp.joinedOn) > k) return false;
    if (emp.leftOn && dateKey_(emp.leftOn) < k) return false;
    return true;
  }

  function dayType(ctx, emp, date) {
    var h = ctx.holidays;
    if (h.some(function (x) { return x.type === 'holiday' && x.date === date; })) return 'holiday';
    if (emp && h.some(function (x) { return x.type === 'leave' && x.date === date && x.employeeId === emp.id; })) return 'leave';
    var wd = weekday_(date);
    var working = ctx.workingDays.indexOf(wd) >= 0 ||
      h.some(function (x) { return x.type === 'working_sunday' && x.date === date; });
    return working ? 'working' : 'not_required';
  }

  /** emp, date, live publication (or null), workbookChangedToday (bool or null if unknown). */
  function daily(ctx, emp, date, pub, changedToday) {
    var code;
    if (pub) code = 'published';
    else {
      var t = dayType(ctx, emp, date);
      if (t !== 'working') code = t;
      else {
        var cmp = dateKey_(date) - dateKey_(ctx.today);
        if (cmp > 0) code = 'future';
        else if (dailyDue(ctx, date).overdue) code = 'missing';
        else code = changedToday ? 'pending' : 'not_submitted';
      }
    }
    return { code: code, label: LABELS[code] };
  }

  function weekly(ctx, monday, pub, changedThisWeek) {
    var code;
    if (pub) code = 'published';
    else if (dateKey_(monday) > dateKey_(ctx.today)) code = 'future';
    else {
      var due = addDays_(monday, ctx.dueDays);
      var dueCmp = dateKey_(ctx.today) - dateKey_(due);
      var overdue = dueCmp > 0 || (dueCmp === 0 && ctx.nowMin >= ctx.cutoffMin);
      code = overdue ? 'missing' : (changedThisWeek ? 'pending' : 'not_submitted');
    }
    return { code: code, label: LABELS[code] };
  }

  return { context: context, daily: daily, weekly: weekly, employedOn: employedOn, dayType: dayType, LABELS: LABELS,
           nextWorkingDay: nextWorkingDay, prevWorkingDay: prevWorkingDay, dailyDue: dailyDue };
})();

var Portal = (function () {

  function visibleEmployeesFor(dateFrom, dateTo) {
    return Employees.list(true).filter(function (e) {
      if (e.status === 'active') return true;
      // Former employees appear for dates when they were employed.
      return !e.leftOn || dateKey_(e.leftOn) >= dateKey_(dateFrom);
    }).filter(function (e) { return !dateTo || !e.joinedOn || dateKey_(e.joinedOn) <= dateKey_(dateTo); });
  }

  function livePubs(pred) {
    return Db.find('Publications', function (p) { return p.status === 'live' && pred(p); });
  }

  function pubSummary(p) {
    if (!p) return null;
    return { id: p.id, version: p.version, sheetName: p.sheetName, publishedAt: fmtDateTime_(new Date(p.publishedAt)),
             note: p.note, title: p.title, reference: p.reference, date: p.reportDate,
             periodStart: p.periodStart, periodEnd: p.periodEnd, fileName: p.fileName };
  }

  function changedSince(fileOrFolderId, isFolder, sinceMs) {
    if (!fileOrFolderId) return false;
    try {
      if (!isFolder) return DriveApp.getFileById(fileOrFolderId).getLastUpdated().getTime() >= sinceMs;
      var it = DriveApp.getFolderById(fileOrFolderId).getFiles();
      while (it.hasNext()) if (it.next().getLastUpdated().getTime() >= sinceMs) return true;
    } catch (e) { /* file gone: treat as unchanged */ }
    return false;
  }

  function msOf(ddmmyyyy) {
    var p = ddmmyyyy.split('-').map(Number);
    return Date.UTC(p[2], p[1] - 1, p[0]) - 330 * 60000;
  }

  function init() {
    var ctx = Status.context();
    return {
      title: Settings.get('portal_title'), today: ctx.today, reportDate: ctx.reportDate, mode: Access.mode(),
      employees: Employees.list(true).map(function (e) {
        return { id: e.id, code: e.code, name: e.name, designation: e.designation, active: e.status === 'active',
                 hasWorkbook: !!e.publishedWorkbookId, workbookAt: e.publishedWorkbookAt ? fmtDateTime_(new Date(e.publishedWorkbookAt)) : '' };
      }),
      categories: categoryList_().map(function (c) { return { key: c.key, label: c.label }; }),
      cutoff: Settings.get('daily_cutoff')
    };
  }

  /** One row per employee for a date: status, publication, complete-workbook availability. */
  function day(date) {
    date = normDate_(date);
    var ctx = Status.context();
    var due = Status.dailyDue(ctx, date);
    var open = dateKey_(date) <= dateKey_(ctx.today) && !due.overdue;   // still within its deadline
    var since = msOf(date);
    return {
      date: date, due: due.date + ' ' + Settings.get('daily_cutoff'), weekday: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][weekday_(date)],
      dayType: Status.dayType(ctx, null, date),
      rows: visibleEmployeesFor(date, date).filter(function (e) { return Status.employedOn(e, date); }).map(function (e) {
        var pub = livePubs(function (p) { return p.employeeId === e.id && p.category === 'daily' && p.reportDate === date; })[0] || null;
        var changed = open && !pub ? changedSince(e.dailyWorkbookId, false, since) : false;
        return { employeeId: e.id, code: e.code, name: e.name, active: e.status === 'active',
                 status: Status.daily(ctx, e, date, pub, changed), pub: pubSummary(pub), hasWorkbook: !!e.publishedWorkbookId };
      })
    };
  }

  function week(anyDate) {
    var monday = mondayOf_(normDate_(anyDate));
    var saturday = addDays_(monday, 5);
    var ctx = Status.context();
    return {
      monday: monday, saturday: saturday, due: addDays_(monday, ctx.dueDays) + ' ' + Settings.get('daily_cutoff'),
      rows: visibleEmployeesFor(monday, saturday).map(function (e) {
        var pub = livePubs(function (p) { return p.employeeId === e.id && p.category === 'weekly' && p.periodStart === monday; })[0] || null;
        var weeklyFolder = (Employees.folders(e).working || {}).weekly;
        var changed = !pub && dateKey_(monday) <= dateKey_(ctx.today) ? changedSince(weeklyFolder, true, msOf(monday)) : false;
        return { employeeId: e.id, code: e.code, name: e.name, active: e.status === 'active',
                 status: Status.weekly(ctx, monday, pub, changed), pub: pubSummary(pub) };
      })
    };
  }

  /** Published documents with filters: category, employeeId, from, to (dd-mm-yyyy), q (text). */
  function list(f) {
    f = f || {};
    var from = f.from ? dateKey_(normDate_(f.from)) : 0;
    var to = f.to ? dateKey_(normDate_(f.to)) : 99999999;
    var q = String(f.q || '').toLowerCase();
    var emps = {};
    Employees.list(true).forEach(function (e) { emps[e.id] = e; });
    var cats = {};
    categoryList_().forEach(function (c) { cats[c.key] = c.label; });
    return livePubs(function (p) {
      if (f.category && p.category !== f.category) return false;
      if (f.employeeId && p.employeeId !== f.employeeId) return false;
      var k = dateKey_(p.reportDate || p.periodStart);
      if (k < from || k > to) return false;
      if (q) {
        var e = emps[p.employeeId] || {};
        var hay = [p.title, p.reference, p.fileName, e.name, e.code, p.reportDate, p.periodStart].join(' ').toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    }).map(function (p) {
      var e = emps[p.employeeId] || {};
      var s = pubSummary(p);
      s.category = p.category; s.categoryLabel = cats[p.category] || p.category;
      s.employeeId = p.employeeId; s.code = e.code; s.name = e.name;
      s.sortKey = dateKey_(p.reportDate || p.periodStart) * 10000 + Number(p.version || 0);
      return s;
    }).sort(function (a, b) { return b.sortKey - a.sortKey; }).slice(0, 500);
  }

  function downloadName(e, p) {
    var who = cleanName_(e.code + ' ' + e.name);
    var x = (String(p.fileName).match(/\.([a-z0-9]+)$/i) || [, 'xlsx'])[1];
    if (p.category === 'daily') return who + ' - Daily Report ' + p.reportDate + '.' + x;
    if (p.category === 'weekly') return who + ' - Weekly Report ' + p.periodStart + ' to ' + p.periodEnd + '.' + x;
    return who + ' - ' + cleanName_(p.title).slice(0, 80) + ' (' + p.reportDate + ').' + x;
  }

  /** Returns one file as base64. what = {pubId} or {workbookOf: employeeId}. */
  function download(who, what) {
    var fileId, name, target;
    if (what.pubId) {
      var p = Db.get('Publications', 'id', what.pubId);
      if (!p || p.status === 'withdrawn') throw userError_('This document is not available.');
      var e = Employees.get(p.employeeId);
      fileId = p.fileId; name = downloadName(e, p);
      target = p.category + ' ' + (p.reportDate || p.periodStart) + ' ' + e.code + ' v' + p.version;
    } else if (what.workbookOf) {
      var emp = Employees.get(what.workbookOf);
      if (!emp.publishedWorkbookId) throw userError_('No complete workbook has been published for ' + emp.name + ' yet.');
      fileId = emp.publishedWorkbookId;
      name = cleanName_(emp.code + ' ' + emp.name) + ' - Daily Workbook (complete, published ' +
        fmtDate_(new Date(emp.publishedWorkbookAt)) + ').xlsx';
      target = 'complete workbook ' + emp.code;
    } else {
      throw userError_('Nothing to download.');
    }
    var file = DriveApp.getFileById(fileId);
    if (file.isTrashed()) throw userError_('The published file is missing. The admin has been told.');
    var blob = file.getBlob();
    Audit.log(who.user || who, 'download', target, name);
    return { name: name, mime: blob.getContentType() || 'application/octet-stream',
             data: Utilities.base64Encode(blob.getBytes()), size: file.getSize() };
  }

  function logBulk(who, info) {
    Audit.log(who.user || who, 'bulk_zip', String(info.title || '').slice(0, 100),
      'included ' + (info.included || 0) + ', missing ' + (info.missing || 0) + (info.missingNames ? ': ' + info.missingNames : ''));
    return true;
  }

  return { init: init, day: day, week: week, list: list, download: download, logBulk: logBulk };
})();
