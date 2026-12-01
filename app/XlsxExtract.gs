/**
 * ReportHub – XlsxExtract
 * -----------------------
 * Pure JavaScript (no Google services), so the same file runs in Apps Script and
 * in our offline tests.
 *
 * Works directly on the parts inside an .xlsx package (an .xlsx file is a ZIP of
 * XML files). To extract one worksheet we REMOVE every other worksheet from the
 * package and leave the chosen sheet's XML, styles, shared strings, theme and
 * printer settings exactly as Excel wrote them. Nothing is converted or re-rendered,
 * so formatting, formulas, merged cells, column widths, row heights, print area,
 * print titles, margins, headers and footers are preserved.
 *
 * "parts" is a plain object: { 'xl/workbook.xml': {text: '...'}, 'xl/printerSettings/x.bin': {bin: <any>} }
 * Only parts ending in .xml or .rels carry text; anything else is passed through untouched.
 */

var XlsxExtract = (function () {

  var REL_WORKSHEET = '/relationships/worksheet';
  var REL_CALCCHAIN = '/relationships/calcChain';

  // ---------------------------------------------------------------- helpers

  function decodeXml(s) {
    return String(s)
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(Number(n)); })
      .replace(/&#x([0-9a-f]+);/gi, function (_, n) { return String.fromCharCode(parseInt(n, 16)); })
      .replace(/&amp;/g, '&');
  }

  function attr(tag, name) {
    var m = tag.match(new RegExp('\\s' + name.replace(/[:]/g, '\\:') + '="([^"]*)"'));
    return m ? m[1] : null;
  }

  function text(parts, path) {
    var p = parts[path];
    if (!p) return null;
    if (typeof p.text !== 'string') throw new Error('Part is not text: ' + path);
    return p.text;
  }

  /** Resolves a relationship Target against the folder of the part that owns the .rels file. */
  function resolveTarget(ownerPath, target) {
    if (target.charAt(0) === '/') return target.slice(1);
    var base = ownerPath.split('/');
    base.pop();
    target.split('/').forEach(function (seg) {
      if (seg === '..') base.pop();
      else if (seg !== '.' && seg !== '') base.push(seg);
    });
    return base.join('/');
  }

  function relsPathFor(partPath) {
    var i = partPath.lastIndexOf('/');
    return partPath.slice(0, i + 1) + '_rels/' + partPath.slice(i + 1) + '.rels';
  }

  /** Returns [{id, type, target, mode, raw, path}] for a part's .rels file. */
  function readRels(parts, ownerPath) {
    var xml = text(parts, relsPathFor(ownerPath));
    if (!xml) return [];
    var out = [];
    var re = /<Relationship\b[^>]*?\/>/g, m;
    while ((m = re.exec(xml))) {
      var raw = m[0];
      var mode = attr(raw, 'TargetMode');
      var target = decodeXml(attr(raw, 'Target') || '');
      out.push({
        id: attr(raw, 'Id'), type: attr(raw, 'Type') || '', target: target, mode: mode, raw: raw,
        path: mode === 'External' ? null : resolveTarget(ownerPath, target)
      });
    }
    return out;
  }

  /** All internal parts reachable from startPath through .rels files (startPath included). */
  function reachable(parts, startPath, seen) {
    seen = seen || {};
    if (seen[startPath] || !parts[startPath]) return seen;
    seen[startPath] = true;
    if (parts[relsPathFor(startPath)]) seen[relsPathFor(startPath)] = true;
    readRels(parts, startPath).forEach(function (r) {
      if (r.path) reachable(parts, r.path, seen);
    });
    return seen;
  }

  // ---------------------------------------------------------------- reading

  /** Lists worksheets in tab order: [{index, name, rawName, rId, sheetId, state, path, rawTag}] */
  function listSheets(parts) {
    var wb = text(parts, 'xl/workbook.xml');
    if (!wb) throw new Error('Not an .xlsx workbook (xl/workbook.xml missing). Old .xls files are not supported.');
    var rels = readRels(parts, 'xl/workbook.xml');
    var byId = {};
    rels.forEach(function (r) { byId[r.id] = r; });
    var sheetsXml = (wb.match(/<sheets>([\s\S]*?)<\/sheets>/) || [])[1] || '';
    var out = [], re = /<sheet\b[^>]*?\/>/g, m, i = 0;
    while ((m = re.exec(sheetsXml))) {
      var tag = m[0];
      var rId = attr(tag, 'r:id');
      var rel = byId[rId];
      out.push({
        index: i++, rawName: attr(tag, 'name'), name: decodeXml(attr(tag, 'name')),
        rId: rId, sheetId: attr(tag, 'sheetId'), state: attr(tag, 'state') || 'visible',
        path: rel ? rel.path : null, isWorksheet: !!(rel && rel.type.indexOf(REL_WORKSHEET) >= 0),
        rawTag: tag
      });
    }
    return out;
  }

  function sharedStrings(parts) {
    var xml = text(parts, 'xl/sharedStrings.xml');
    if (!xml) return [];
    var out = [], re = /<si>([\s\S]*?)<\/si>/g, m;
    while ((m = re.exec(xml))) {
      // Ignore phonetic runs; join every <t> in the item.
      var body = m[1].replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
      var t = '', tr = /<t\b[^>]*>([\s\S]*?)<\/t>/g, tm;
      while ((tm = tr.exec(body))) t += tm[1];
      out.push(decodeXml(t));
    }
    return out;
  }

  /**
   * Reads cells from the first `maxRow` rows of a sheet.
   * Returns { 'A1': {text, number} } where number is set for numeric cells.
   */
  function readTopCells(parts, sheetPath, sst, maxRow) {
    var xml = text(parts, sheetPath) || '';
    var start = xml.indexOf('<sheetData');
    if (start < 0) return {};
    var end = xml.indexOf('</sheetData>', start);
    var cut = xml.search(new RegExp('<row\\b[^>]*\\sr="' + (maxRow + 1) + '"'));
    var data = xml.slice(start, cut > start ? cut : (end > 0 ? end : xml.length));
    var cells = {}, re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
    while ((m = re.exec(data))) {
      var a = ' ' + m[1], body = m[2] || '';
      var ref = attr(a, 'r');
      if (!ref) continue;
      var row = Number(ref.replace(/^[A-Z]+/, ''));
      if (row > maxRow) continue;
      var t = attr(a, 't');
      var v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
      var cell = { text: '', number: null };
      if (t === 's' && v != null) cell.text = sst[Number(v)] || '';
      else if (t === 'inlineStr') {
        var s = '', tr = /<t\b[^>]*>([\s\S]*?)<\/t>/g, tm;
        while ((tm = tr.exec(body))) s += tm[1];
        cell.text = decodeXml(s);
      } else if (t === 'str' || t === 'e' || t === 'b') cell.text = v != null ? decodeXml(v) : '';
      else if (v != null) { cell.number = Number(v); cell.text = v; }
      cells[ref] = cell;
    }
    return cells;
  }

  function isDate1904(parts) {
    return /<workbookPr\b[^>]*\sdate1904="(1|true)"/.test(text(parts, 'xl/workbook.xml') || '');
  }

  // ---------------------------------------------------------------- dates

  function pad2(n) { return ('0' + Number(n)).slice(-2); }
  function norm(d, m, y) { return pad2(d) + '-' + pad2(m) + '-' + y; }

  function serialToDate(serial, date1904) {
    var base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    var d = new Date(base + Math.round(serial) * 86400000);
    return norm(d.getUTCDate(), d.getUTCMonth() + 1, d.getUTCFullYear());
  }

  /** "30-11-2026 ", "22-102026", "1-09-2026" → "dd-mm-yyyy" */
  function parseNameDate(name) {
    var m = String(name).trim().match(/^(\d{1,2})-(\d{2})-?(\d{4})/);
    return m ? norm(m[1], m[2], m[3]) : null;
  }

  function parseDateText(s) {
    var m = String(s || '').match(/(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/);
    return m ? norm(m[1], m[2], m[3]) : null;
  }

  function colLetter(i) { return String.fromCharCode(65 + i); }

  /**
   * Works out the layout and the report date(s) of one sheet.
   * Returns {layout, nameDate, cellDate, period, effectiveDate, issues[]}
   */
  function describeSheet(parts, sheet, sst, date1904, dateCellOverride) {
    var cells = sheet.path ? readTopCells(parts, sheet.path, sst, 8) : {};
    var get = function (ref) { return cells[ref] || { text: '', number: null }; };
    var a1 = get('A1').text;
    var info = { layout: 'other', nameDate: parseNameDate(sheet.name), cellDate: null, period: null, effectiveDate: null, issues: [] };

    if (dateCellOverride) {
      var c = get(dateCellOverride);
      info.layout = 'custom';
      info.cellDate = c.number != null && c.number > 20000 ? serialToDate(c.number, date1904) : parseDateText(c.text);
    } else if (/WEEKLY REPORT/i.test(a1)) {
      info.layout = 'weekly';
      for (var r = 1; r <= 8; r++) {
        var pm = get('A' + r).text.match(/(\d{1,2}-\d{1,2}-\d{4})\s*to\s*(\d{1,2}-\d{1,2}-\d{4})/i);
        if (pm) { info.period = parseDateText(pm[1]) + ' to ' + parseDateText(pm[2]); break; }
      }
    } else if (/DAILY HEALTHINESS REPORT/i.test(a1)) {
      info.layout = 'daily-current';
      info.cellDate = parseDateText(get('D2').text);
    } else {
      info.layout = 'daily-legacy';
      outer:
      for (var rr = 1; rr <= 8; rr++) {
        for (var cc = 0; cc < 5; cc++) {
          if (/^\s*date\s*:?\s*$/i.test(get(colLetter(cc) + rr).text)) {
            var nx = get(colLetter(cc + 1) + rr);
            info.cellDate = nx.number != null && nx.number > 20000 ? serialToDate(nx.number, date1904) : parseDateText(nx.text);
            if (info.cellDate) break outer;
          }
        }
      }
    }

    if (info.layout === 'weekly') {
      info.effectiveDate = info.period;
      if (!info.period) info.issues.push('Reporting period not found in column A');
      return info;
    }
    info.effectiveDate = info.cellDate || info.nameDate;
    if (info.cellDate && info.nameDate && info.cellDate !== info.nameDate) {
      info.issues.push('Sheet name says ' + info.nameDate + ' but the Date cell says ' + info.cellDate);
    }
    if (!info.effectiveDate) info.issues.push('No date found');
    if (sheet.name !== sheet.name.trim()) info.issues.push('Sheet name has trailing spaces');
    if (/\(\d+\)\s*$/.test(sheet.name.trim())) info.issues.push('Looks like an Excel copy "(n)"');
    if (/^weekly report$/i.test(sheet.name.trim())) info.issues.push('Named "Weekly Report" but contains a daily report');
    if (sheet.state !== 'visible') info.issues.push('Sheet is ' + sheet.state);
    return info;
  }

  /** Reads every sheet's description and marks sheets that share a date. */
  function describeWorkbook(parts, dateCellOverride) {
    var sst = sharedStrings(parts);
    var d1904 = isDate1904(parts);
    var sheets = listSheets(parts);
    sheets.forEach(function (s) {
      s.info = s.isWorksheet ? describeSheet(parts, s, sst, d1904, dateCellOverride)
        : { layout: 'not-a-worksheet', issues: ['Chart sheet or other non-worksheet'], effectiveDate: null };
    });
    var byDate = {};
    sheets.forEach(function (s) {
      if (s.info.effectiveDate && s.info.layout !== 'weekly') (byDate[s.info.effectiveDate] = byDate[s.info.effectiveDate] || []).push(s);
    });
    Object.keys(byDate).forEach(function (d) {
      var g = byDate[d];
      if (g.length > 1) g.forEach(function (s) {
        s.info.issues.push('Same date as: ' + g.filter(function (o) { return o !== s; }).map(function (o) { return '"' + o.name + '"'; }).join(', '));
      });
    });
    var kind = (sheets.length <= 2 && sheets.some(function (s) { return s.info.layout === 'weekly'; })) ? 'weekly' : 'daily';
    return { kind: kind, sheets: sheets };
  }

  /** Sheets matching a date by either the name or the Date cell. */
  function findSheetsForDate(described, ddmmyyyy) {
    return described.sheets.filter(function (s) {
      return s.isWorksheet && s.info.layout !== 'weekly' &&
        (s.info.effectiveDate === ddmmyyyy || s.info.nameDate === ddmmyyyy || s.info.cellDate === ddmmyyyy);
    });
  }

  // ---------------------------------------------------------------- extraction

  /**
   * Returns a NEW parts object containing only the sheet at `keepIndex`.
   * The input parts object is not modified.
   */
  function extractSheet(parts, keepIndex) {
    var sheets = listSheets(parts);
    var keep = sheets[keepIndex];
    if (!keep) throw new Error('Sheet index out of range: ' + keepIndex);
    if (!keep.isWorksheet || !keep.path) throw new Error('"' + keep.name + '" is not a normal worksheet.');
    var removed = sheets.filter(function (s) { return s.index !== keepIndex; });

    // Parts that must stay: everything reachable from the package root except removed sheets.
    var keepSet = reachable(parts, keep.path, {});
    var globals = {};
    readRels(parts, 'xl/workbook.xml').forEach(function (r) {
      var isRemovedSheet = removed.some(function (s) { return s.rId === r.id; });
      if (r.path && !isRemovedSheet && r.type.indexOf(REL_CALCCHAIN) < 0 && r.path !== keep.path) reachable(parts, r.path, globals);
    });

    var drop = {};
    removed.forEach(function (s) {
      if (!s.path) return;
      var r = reachable(parts, s.path, {});
      Object.keys(r).forEach(function (p) { if (!keepSet[p] && !globals[p]) drop[p] = true; });
    });
    // calcChain lists cells of every sheet; Excel rebuilds it when missing.
    readRels(parts, 'xl/workbook.xml').forEach(function (r) {
      if (r.type.indexOf(REL_CALCCHAIN) >= 0 && r.path) { drop[r.path] = true; }
    });

    var out = {};
    Object.keys(parts).forEach(function (p) { if (!drop[p]) out[p] = parts[p]; });

    // workbook.xml
    var wb = text(parts, 'xl/workbook.xml');
    var keptTag = keep.rawTag.replace(/\sstate="[^"]*"/, '');
    wb = wb.replace(/<sheets>[\s\S]*?<\/sheets>/, '<sheets>' + keptTag + '</sheets>');
    wb = wb.replace(/(<workbookView\b[^>]*?)\sactiveTab="\d+"/, '$1 activeTab="0"')
           .replace(/(<workbookView\b[^>]*?)\sfirstSheet="\d+"/, '$1 firstSheet="0"');
    var removedNames = removed.map(function (s) { return s.name; });
    wb = wb.replace(/<definedNames>([\s\S]*?)<\/definedNames>/, function (_, inner) {
      var kept = [];
      var re = /<definedName\b([^>]*)>([\s\S]*?)<\/definedName>|<definedName\b[^>]*\/>/g, m;
      while ((m = re.exec(inner))) {
        if (!m[1] && m[1] !== '') continue;            // self-closing: drop
        var a = ' ' + m[1], body = m[2];
        var local = attr(a, 'localSheetId');
        if (local !== null) {
          if (Number(local) !== keepIndex) continue;
          kept.push('<definedName' + m[1].replace(/localSheetId="\d+"/, 'localSheetId="0"') + '>' + body + '</definedName>');
        } else {
          var formula = decodeXml(body);
          var refsRemoved = removedNames.some(function (n) {
            return formula.indexOf("'" + n.replace(/'/g, "''") + "'!") >= 0 || formula.indexOf(n + '!') >= 0;
          });
          if (!refsRemoved && formula.indexOf('#REF!') < 0) kept.push(m[0]);
        }
      }
      return kept.length ? '<definedNames>' + kept.join('') + '</definedNames>' : '';
    });
    out['xl/workbook.xml'] = { text: wb };

    // workbook.xml.rels
    var wbRelsPath = relsPathFor('xl/workbook.xml');
    var dropIds = {};
    removed.forEach(function (s) { dropIds[s.rId] = true; });
    var wbRels = text(parts, wbRelsPath).replace(/<Relationship\b[^>]*?\/>/g, function (tag) {
      var id = attr(tag, 'Id'), type = attr(tag, 'Type') || '';
      return (dropIds[id] || type.indexOf(REL_CALCCHAIN) >= 0) ? '' : tag;
    });
    out[wbRelsPath] = { text: wbRels };

    // [Content_Types].xml
    var ct = text(parts, '[Content_Types].xml').replace(/<Override\b[^>]*?\/>/g, function (tag) {
      var pn = (attr(tag, 'PartName') || '').replace(/^\//, '');
      return drop[pn] ? '' : tag;
    });
    out['[Content_Types].xml'] = { text: ct };

    // docProps/app.xml: sheet list summary
    if (parts['docProps/app.xml']) {
      var app = text(parts, 'docProps/app.xml')
        .replace(/<HeadingPairs>[\s\S]*?<\/HeadingPairs>/,
          '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>')
        .replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/,
          '<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>' + keep.rawName + '</vt:lpstr></vt:vector></TitlesOfParts>');
      out['docProps/app.xml'] = { text: app };
    }

    // The kept sheet: only mark it as the selected tab. Everything else stays byte-for-byte.
    var sheetXml = text(parts, keep.path);
    var newSheetXml = /<sheetView\b[^>]*\stabSelected="/.test(sheetXml)
      ? sheetXml.replace(/(<sheetView\b[^>]*\s)tabSelected="[^"]*"/, '$1tabSelected="1"')
      : sheetXml.replace(/<sheetView\b/, '<sheetView tabSelected="1"');
    out[keep.path] = { text: newSheetXml };

    // Formulas pointing at other sheets would break once those sheets are gone.
    var crossRefs = [];
    var fr = /<f\b[^>]*>([\s\S]*?)<\/f>/g, fm;
    while ((fm = fr.exec(sheetXml))) {
      var f = decodeXml(fm[1]);
      if (removedNames.some(function (n) { return f.indexOf("'" + n.replace(/'/g, "''") + "'!") >= 0 || f.indexOf(n + '!') >= 0; })) crossRefs.push(f);
    }

    return {
      parts: out,
      report: {
        keptSheet: keep.name,
        removedSheets: removed.length,
        droppedParts: Object.keys(drop).length,
        crossSheetFormulas: crossRefs,
        sheetXmlChanged: newSheetXml !== sheetXml ? 'tabSelected flag only' : 'none'
      }
    };
  }

  /**
   * Checks an extracted package against the original:
   * the kept sheet, styles, theme, shared strings and printer settings must be identical.
   */
  function verifyExtraction(original, extracted, keepIndex) {
    var problems = [];
    var origSheet = listSheets(original)[keepIndex];
    var newSheets = listSheets(extracted);
    if (newSheets.length !== 1) problems.push('Expected 1 sheet, found ' + newSheets.length);
    var ns = newSheets[0];
    if (ns && ns.name !== origSheet.name) problems.push('Sheet name changed');
    if (ns && ns.path) {
      var a = text(original, origSheet.path).replace(/\stabSelected="[^"]*"/, '');
      var b = text(extracted, ns.path).replace(/\stabSelected="[^"]*"/, '');
      if (a !== b) problems.push('Worksheet XML differs from the original');
    }
    ['xl/styles.xml', 'xl/theme/theme1.xml', 'xl/sharedStrings.xml'].forEach(function (p) {
      if (original[p] && (!extracted[p] || extracted[p].text !== original[p].text)) problems.push(p + ' differs');
    });
    readRels(original, origSheet.path).forEach(function (r) {
      if (r.path && !extracted[r.path]) problems.push('Missing linked part ' + r.path);
    });
    var localNames = (text(original, 'xl/workbook.xml').match(new RegExp('<definedName\\b[^>]*localSheetId="' + keepIndex + '"[^>]*>', 'g')) || []).length;
    var newNames = (text(extracted, 'xl/workbook.xml').match(/<definedName\b[^>]*localSheetId="0"[^>]*>/g) || []).length;
    if (localNames !== newNames) problems.push('Print area / print titles count changed (' + localNames + ' → ' + newNames + ')');
    return { ok: problems.length === 0, problems: problems, printNamesKept: newNames };
  }

  /** First rows of a sheet as plain text (A..F), for showing employees a preview at Publish. */
  function previewSheet(parts, index, maxRow, sst) {
    var sheet = listSheets(parts)[index];
    if (!sheet || !sheet.path) return [];
    var cells = readTopCells(parts, sheet.path, sst || sharedStrings(parts), maxRow || 8);
    var rows = [];
    for (var r = 1; r <= (maxRow || 8); r++) {
      var row = [];
      for (var c = 0; c < 6; c++) {
        var cell = cells[colLetter(c) + r];
        row.push(cell ? String(cell.text).slice(0, 120) : '');
      }
      rows.push(row);
    }
    return rows;
  }

  return {
    sharedStrings: sharedStrings,
    previewSheet: previewSheet,
    listSheets: listSheets,
    describeWorkbook: describeWorkbook,
    findSheetsForDate: findSheetsForDate,
    extractSheet: extractSheet,
    verifyExtraction: verifyExtraction,
    parseNameDate: parseNameDate
  };
})();

if (typeof module !== 'undefined') module.exports = XlsxExtract;
