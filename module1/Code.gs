/**
 * ReportHub – Module 1: Worksheet Extraction Test
 * -----------------------------------------------
 * Tests two things on our REAL workbooks, without converting anything:
 *   1. Date-wise extraction: one date's worksheet saved as its own Excel workbook,
 *      keeping formatting, formulas, layout and print settings exactly as Excel wrote them.
 *   2. Preservation: the original files are never changed, and the "complete workbook"
 *      copy police download is byte-for-byte identical to the original.
 *
 * How extraction works: an .xlsx file is a ZIP of XML parts. XlsxExtract.gs removes every
 * other worksheet from the package and keeps the chosen sheet's XML, styles, theme,
 * shared text and printer settings untouched. No Google Sheets conversion is used.
 *
 * Run as the team Gmail (reporthubteam@gmail.com) at script.google.com.
 *   1. setupTestFolders()    – once
 *   2. runExtractionTest()   – after copying the workbooks into the "input" folder
 */

// ============================== SETTINGS ==================================

const CONFIG = {
  ROOT_FOLDER_NAME: 'ReportHub Extraction Test',

  // Daily dates to extract (dd-mm-yyyy). Leave [] to extract only the newest date.
  // Chosen to cover: the latest sheet, a sheet with 5 summary rows, a sheet whose
  // Date cell disagrees with its name, a date that exists twice, and an older layout.
  DAILY_TEST_DATES: ['30-11-2026', '28-11-2026', '20-11-2026', '17-11-2026', '16-10-2026'],

  TIMEZONE: 'Asia/Kolkata'
};

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// ============================== ENTRY POINTS ==============================

/** Run once. Creates the test folders in My Drive and logs their links. */
function setupTestFolders() {
  const root = getOrCreateFolder_(DriveApp.getRootFolder(), CONFIG.ROOT_FOLDER_NAME);
  const input = getOrCreateFolder_(root, 'input');
  const output = getOrCreateFolder_(root, 'output');
  Logger.log('Ready. Copy the daily and weekly workbooks into:\n  ' + input.getUrl());
  Logger.log('Results will appear in:\n  ' + output.getUrl());
}

/** Extracts the test dates, copies complete workbooks, checks originals, writes a report. */
function runExtractionTest() {
  const started = new Date();
  const root = getOrCreateFolder_(DriveApp.getRootFolder(), CONFIG.ROOT_FOLDER_NAME);
  const input = getOrCreateFolder_(root, 'input');
  const outputRoot = getOrCreateFolder_(root, 'output');
  const runFolder = outputRoot.createFolder('Run ' + fmtDateTime_(started));

  const files = listExcelFiles_(input);
  if (files.length === 0) {
    throw new Error('No .xlsx files found in "' + CONFIG.ROOT_FOLDER_NAME + '/input". Copy the workbooks there first.');
  }

  const notes = [], sheetRows = [], extractRows = [], originalRows = [];

  files.forEach(function (file) {
    const name = file.getName();
    if (!/\.xlsx$/i.test(name)) {
      notes.push(name + ': old .xls format. It can be shared whole, but single-date extraction needs .xlsx.');
      return;
    }
    const before = driveFingerprint_(file.getId());
    const t0 = Date.now();

    // Read the package (read-only).
    const parts = readPackage_(file.getBlob());
    const described = XlsxExtract.describeWorkbook(parts);
    notes.push(name + ' → ' + described.kind.toUpperCase() + ' workbook with ' + described.sheets.length +
      ' sheet(s); read in ' + ((Date.now() - t0) / 1000).toFixed(1) + ' s.');

    described.sheets.forEach(function (s) {
      sheetRows.push([name, s.name, s.info.layout, s.info.nameDate || '', s.info.cellDate || s.info.period || '',
        s.info.effectiveDate || '', s.info.issues.join('; ')]);
    });

    // 1. Complete workbook: an exact copy, as police would download it.
    const copy = file.makeCopy('COMPLETE - ' + name, runFolder);
    const copyPrint = driveFingerprint_(copy.getId());

    // 2. Date-wise extraction (daily workbooks only; weekly reports are shared whole).
    if (described.kind === 'daily') {
      const dates = CONFIG.DAILY_TEST_DATES.length ? CONFIG.DAILY_TEST_DATES : [newestDate_(described)];
      dates.forEach(function (date) {
        const matches = XlsxExtract.findSheetsForDate(described, date);
        if (matches.length === 0) {
          extractRows.push([name, date, '(no sheet found)', 'NOT FOUND', '', '', '', '', '', '']);
          return;
        }
        matches.forEach(function (sheet) {
          extractRows.push(extractOne_(parts, name, date, sheet, matches.length, runFolder));
        });
      });
    }

    // 3. The original must be unchanged.
    const after = driveFingerprint_(file.getId());
    originalRows.push([
      name, before.md5, after.md5,
      before.md5 === after.md5 && before.modifiedTime === after.modifiedTime ? 'YES – unchanged' : 'NO – CHANGED',
      copyPrint.md5,
      copyPrint.md5 === before.md5 ? 'YES – identical' : 'NO – differs',
      before.size
    ]);
  });

  const reportUrl = writeReport_(runFolder, started, notes, sheetRows, extractRows, originalRows);
  Logger.log('Done in ' + Math.round((Date.now() - started.getTime()) / 1000) + ' s.');
  Logger.log('Report: ' + reportUrl);
  Logger.log('Files:  ' + runFolder.getUrl());
}

// ============================== EXTRACTION ================================

function extractOne_(parts, workbookName, date, sheet, matchCount, folder) {
  const row = [workbookName, date, sheet.name, '', '', '', '', '', '', ''];
  try {
    const result = XlsxExtract.extractSheet(parts, sheet.index);
    const check = XlsxExtract.verifyExtraction(parts, result.parts, sheet.index);
    const fileName = 'DAILY ' + date + ' [' + sheet.name.trim() + '] - ' + stem_(workbookName) + '.xlsx';
    const out = folder.createFile(writePackage_(result.parts, fileName));

    const remarks = [];
    if (matchCount > 1) remarks.push('Date has ' + matchCount + ' sheets – employee must choose at Publish');
    if (sheet.info.issues.length) remarks.push(sheet.info.issues.join('; '));
    if (result.report.crossSheetFormulas.length) {
      remarks.push('Formulas referring to other sheets: ' + result.report.crossSheetFormulas.slice(0, 3).join(' | '));
    }
    row[3] = check.ok ? 'OK' : 'CHECK FAILED';
    row[4] = check.ok ? 'Sheet XML, styles, theme, text and print settings identical to original'
      : check.problems.join('; ');
    row[5] = out.getUrl();
    row[6] = Math.round(out.getSize() / 1024) + ' KB';
    row[7] = remarks.join(' | ');
  } catch (e) {
    row[3] = 'FAILED';
    row[4] = e.message;
  }
  return row;  // columns 9–10 are left for the reviewer
}

/** Unzips an .xlsx blob into {path: {text}|{bin}}. XML/.rels parts are read as UTF-8 text. */
function readPackage_(blob) {
  const parts = {};
  // Utilities.unzip only accepts blobs labelled as ZIP; an .xlsx is a ZIP, so relabel a copy.
  const zipBlob = blob.copyBlob().setContentType('application/zip');
  Utilities.unzip(zipBlob).forEach(function (b) {
    const n = b.getName();
    if (!n || /\/$/.test(n)) return;
    parts[n] = /\.(xml|rels)$/i.test(n) ? { text: b.getDataAsString('UTF-8') } : { bin: b };
  });
  return parts;
}

/** Zips parts back into an .xlsx blob. */
function writePackage_(parts, fileName) {
  const names = Object.keys(parts).sort(function (a, b) {
    return (a === '[Content_Types].xml' ? -1 : 0) - (b === '[Content_Types].xml' ? -1 : 0);
  });
  const blobs = names.map(function (n) {
    const p = parts[n];
    if (typeof p.text === 'string') {
      return Utilities.newBlob('').setDataFromString(p.text, 'UTF-8').setName(n).setContentType('application/xml');
    }
    return p.bin.copyBlob().setName(n);
  });
  return Utilities.zip(blobs, fileName).setContentType(XLSX_MIME);
}

// ============================== REPORT ====================================

function writeReport_(folder, started, notes, sheetRows, extractRows, originalRows) {
  const ss = SpreadsheetApp.create('Extraction Test Report ' + fmtDateTime_(started));
  DriveApp.getFileById(ss.getId()).moveTo(folder);

  const summary = ss.getSheets()[0].setName('Summary');
  const lines = [
    ['ReportHub – Module 1: worksheet extraction test'],
    ['Run started: ' + fmtDateTime_(started)],
    [''],
    ['WHAT TO CHECK'],
    ['1. "Originals" tab: every original must say "YES – unchanged", and every complete copy "YES – identical".'],
    ['2. "Extractions" tab: open each extracted .xlsx in Microsoft Excel next to the same sheet in the original workbook.'],
    ['   Compare: fonts, borders, merged cells, column widths, row heights, wrapped text, and File > Print preview'],
    ['   (paper size, landscape, fit to page, header rows repeated, footer "Page x of y").'],
    ['   Then fill "Matches original in Excel?" (Yes / No) and "Notes".'],
    ['3. Excel must open each file WITHOUT a "We found a problem with some content" repair message.'],
    [''],
    ['Run notes:']
  ].concat(notes.map(function (n) { return ['• ' + n]; }));
  summary.getRange(1, 1, lines.length, 1).setValues(lines);
  summary.getRange('A1').setFontSize(14).setFontWeight('bold');
  summary.setColumnWidth(1, 950);

  addTable_(ss, 'Extractions',
    ['Workbook', 'Date requested', 'Sheet extracted', 'Result', 'Automatic check', 'Extracted file', 'Size', 'Remarks',
      'Matches original in Excel?', 'Notes'], extractRows);
  addTable_(ss, 'Originals',
    ['Original file', 'MD5 before run', 'MD5 after run', 'Original unchanged?', 'MD5 of complete copy', 'Complete copy identical?', 'Size (bytes)'],
    originalRows);
  addTable_(ss, 'Sheets found',
    ['Workbook', 'Sheet name', 'Layout', 'Date from name', 'Date from cell / period', 'Date used', 'Issues'], sheetRows);
  return ss.getUrl();
}

function addTable_(ss, title, header, rows) {
  const sh = ss.insertSheet(title);
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  sh.setFrozenRows(1);
  return sh;
}

// ============================== UTILITIES =================================

function driveFingerprint_(fileId) {
  const f = Drive.Files.get(fileId, { fields: 'md5Checksum,size,modifiedTime' });
  return { md5: f.md5Checksum || '', size: f.size || '', modifiedTime: f.modifiedTime || '' };
}

function newestDate_(described) {
  const key = function (d) { const p = String(d).split('-'); return Number(p[2] + p[1] + p[0]) || 0; };
  const dated = described.sheets.filter(function (s) { return s.info.effectiveDate && s.info.layout !== 'weekly'; });
  dated.sort(function (a, b) { return key(b.info.effectiveDate) - key(a.info.effectiveDate); });
  return dated.length ? dated[0].info.effectiveDate : '';
}

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function listExcelFiles_(folder) {
  const out = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (/\.(xlsx|xls)$/i.test(f.getName()) && !/^~\$/.test(f.getName())) out.push(f);
  }
  return out;
}

function stem_(fileName) {
  return fileName.replace(/\.(xlsx|xls)$/i, '').replace(/[^\w\- ]+/g, '').trim().slice(0, 60);
}

function fmtDateTime_(d) {
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd HH.mm');
}
