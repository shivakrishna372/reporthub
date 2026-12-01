/**
 * ReportHub – configuration and constants.
 * Runs as the team Gmail (reporthubteam@gmail.com), deployed as a web app.
 */

var APP = {
  NAME: 'ReportHub',
  TZ: 'Asia/Kolkata',
  DATA_SHEET_PROP: 'REPORTHUB_DATA_SHEET_ID',
  PASSWORD_ITERATIONS: 3000,
  LOCKOUT_ATTEMPTS: 5,
  LOCKOUT_MINUTES: 15,
  RESET_LINK_MINUTES: 30,
  CONFLICT_WINDOW_HOURS: 24,
  XLSX_MIME: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
};

/** Built-in document categories. Folder names are what employees see on the G: drive. */
var CATEGORIES = [
  { key: 'daily',            label: 'Daily Reports',     folder: ['Daily Reports'] },
  { key: 'weekly',           label: 'Weekly Reports',    folder: ['Weekly Reports'] },
  { key: 'word',             label: 'Word Documents',    folder: ['Word Documents'] },
  { key: 'letters_received', label: 'Letters – Received', folder: ['Official Letters', 'Received'] },
  { key: 'letters_issued',   label: 'Letters – Issued',   folder: ['Official Letters', 'Issued'] }
];

/** Default settings written at setup. The admin can change them in the Admin panel. */
var DEFAULT_SETTINGS = {
  portal_title: 'ReportHub – Team Reports',
  admin_email: 'gandeshivakrishna@gmail.com',
  police_access: 'off',               // off | open | password | logins
  police_password_hash: '',
  approval_name: '', approval_designation: '', approval_reference: '', approval_date: '',
  daily_cutoff: '19:00',
  weekly_due_days_after_monday: '7',  // due on the following Monday at the cut-off time
  working_days: '1,2,3,4,5,6',        // Mon..Sat (0 = Sunday)
  session_hours: '8',
  idle_minutes: '30',
  backup_retention_days: '365',
  backup_last_run: '', backup_last_status: '', backup_size_mb: '',
  maintenance_last_run: '', maintenance_last_status: '',
  extra_categories: '[]',             // [{key,label}] added by the admin
  root_id: '', team_reports_id: '', published_id: '', archive_id: '', system_id: ''
};

/** Column layout of each tab in the "ReportHub Data" spreadsheet. */
var SCHEMA = {
  Settings: ['key', 'value'],
  Users: ['id', 'username', 'displayName', 'role', 'employeeId', 'passHash', 'mustChange', 'status',
          'failed', 'lockedUntil', 'resetHash', 'resetExpires', 'createdAt', 'lastLogin'],
  Employees: ['id', 'code', 'name', 'designation', 'status', 'dailyWorkbookId', 'dateCell',
              'workingFolderId', 'publishedFolderId', 'foldersJson', 'publishedWorkbookId',
              'publishedWorkbookAt', 'joinedOn', 'leftOn', 'sortOrder', 'createdAt'],
  Publications: ['id', 'employeeId', 'category', 'reportDate', 'periodStart', 'periodEnd', 'title',
                 'reference', 'version', 'sourceFileId', 'sourceName', 'sourceModified', 'sourceSize',
                 'sheetName', 'note', 'fileId', 'fileName', 'publishedBy', 'publishedAt', 'status',
                 'withdrawnBy', 'withdrawnAt', 'withdrawReason'],
  Sessions: ['tokenHash', 'userId', 'role', 'createdAt', 'expiresAt', 'lastSeen'],
  Holidays: ['id', 'date', 'type', 'employeeId', 'label'],   // type: holiday | leave | working_sunday
  Audit: ['at', 'userId', 'username', 'role', 'action', 'target', 'details']
};

function categoryList_() {
  var extra = [];
  try { extra = JSON.parse(Settings.get('extra_categories') || '[]'); } catch (e) { extra = []; }
  return CATEGORIES.concat(extra.map(function (c) {
    return { key: c.key, label: c.label, folder: [c.label], extra: true };
  }));
}

function categoryByKey_(key) {
  var c = categoryList_().filter(function (x) { return x.key === key; })[0];
  if (!c) throw userError_('Unknown category: ' + key);
  return c;
}
