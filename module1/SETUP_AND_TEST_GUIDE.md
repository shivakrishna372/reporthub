# ReportHub – Module 1: Worksheet Extraction Test

**Goal:** prove two things on our real files before building the portal:

1. One date's worksheet can be saved as its own Excel workbook with formatting, formulas, layout and print settings unchanged.
2. Original files are never changed, and the "complete workbook" police download is byte-for-byte identical to the original.

**No PDF and no conversion.** The script works directly inside the .xlsx file. It removes the other sheets and keeps the chosen sheet exactly as Excel saved it.

**Time needed:** about 15 minutes to set up, 2 minutes to run, and 15 minutes to compare in Excel.

| File | What it is |
| --- | --- |
| `Code.gs` | Test runner: folders, report, original-file checks |
| `XlsxExtract.gs` | The extraction engine; the portal will reuse it |
| `appsscript.json` | Script settings (India time zone, Drive access) |
| `SAMPLE - DAILY 30-11-2026 ….xlsx` | One extracted sheet, made offline with the same engine. Open it in Excel now for a quick first check |

---

## Already tested offline (before sending)

| Test | Result |
| --- | --- |
| Extract every one of the 62 sheets in the daily workbook | 62 of 62 extracted; built-in check passed for all |
| Independent comparison of each extracted sheet with the original (cell values, fonts, borders, fills, alignment, merged cells, column widths, row heights, print area, print titles rows 1–6, paper size, orientation, fit-to-page, margins, footer, frozen panes, gridlines) | 0 differences in 62 sheets |
| Formulas (test workbook) | `=SUM(A1:A2)` and `=A1+1` kept exactly. A formula pointing at another sheet is kept and flagged, because that sheet is not in the extracted file |
| Files open in another spreadsheet program (LibreOffice) | Opened without errors |
| Original and complete copy fingerprints (MD5) | Original unchanged; complete copy identical |

**Still to confirm by you:** that **Microsoft Excel** opens the extracted files without a repair message and that print preview matches. That cannot be tested here, and it is the purpose of Part D.

---

## Part A – Set up the script (once)

1. In Chrome, use the profile signed in as **reporthubteam@gmail.com**. Check the avatar at top right.
2. Go to **script.google.com** → **New project**. Rename it **ReportHub – Extraction Test**.
   - If you already created "ReportHub – Conversion Test" from the earlier version, delete that project. It is no longer needed.
3. Click the **gear icon (Project Settings)** → tick **"Show 'appsscript.json' manifest file in editor"**.
4. Click the **< > Editor** icon:
   - **appsscript.json**: replace everything with our `appsscript.json`.
   - **Code.gs**: replace everything with our `Code.gs`.
   - Click **+** next to Files → **Script** → name it **XlsxExtract**, then replace its contents with our `XlsxExtract.gs`.
   - Press **Ctrl+S**.
5. Check that **Services** on the left lists **Drive**. If not: **+** → **Drive API** → **v3** → **Add**.

## Part B – Create the test folders

1. Choose **setupTestFolders** in the toolbar and click **Run**.
2. First-time permission: **Review permissions** → choose **reporthubteam@gmail.com** → "Google hasn't verified this app" → **Advanced** → **Go to ReportHub – Extraction Test (unsafe)** → **Allow**. This is normal for your own script.
3. The Execution log shows links to the `input` and `output` folders.

## Part C – Run the test

1. On a team laptop, open the Google Drive (G:) drive → `My Drive` → `ReportHub Extraction Test` → `input`.
2. **Copy** (do not move) the two workbooks into it:
   - `Daily_Report_Gande_Shiva_Krishna.xlsx`
   - `WEEKLY_REPORT_SHIVA_KRISHNA_23-28_NOV_2026.xlsx`
3. Wait for the Drive icon in the taskbar to finish syncing.
4. In the script editor, choose **runExtractionTest** → **Run**. It takes well under a minute.
5. The Execution log shows a **Report** link and a **Files** link.

**Dates extracted by default:**
- **30-11-2026**: the latest sheet.
- **28-11-2026**: 5 summary rows.
- **20-11-2026**: the Date cell says 19-11.
- **17-11-2026**: exists twice, so both sheets are extracted.
- **16-10-2026**: the older layout.

The weekly workbook is copied whole, not split. To test other dates, edit `DAILY_TEST_DATES` at the top of `Code.gs`.

## Part D – Check in Excel

Open the **Extraction Test Report** and check each tab.

**"Originals" tab.** Both files must show:
- "Original unchanged?" → **YES – unchanged**
- "Complete copy identical?" → **YES – identical**

**"Extractions" tab.** For each row, download the extracted file, open it in **Microsoft Excel**, and open the same sheet in the original workbook:

- [ ] Excel opens it **without** "We found a problem with some content…"
- [ ] Only one sheet, with the same sheet name
- [ ] Fonts (Bookman Old Style), sizes, bold, borders: same
- [ ] Merged cells (title rows, chassis IP blocks): same
- [ ] Column widths and row heights: same
- [ ] Wrapped text: same
- [ ] **File → Print preview**: A4 landscape, fit to one page wide, rows 1–6 repeated on page 2, footer "Daily Healthiness Report / Page x of y": same as the original sheet
- [ ] Frozen panes and gridlines setting: same

Fill **"Matches original in Excel?"** (Yes / No) and **Notes** for each row.

**"Sheets found" tab.** This lists every sheet with the date from its name and from its Date cell, plus any problems: "(2)" copies, name/date mismatches (20-11, 21-11, 8-11, 21-09, 24-09, the "-09-" October sheets, 13-04), and the "Weekly Report" sheet that holds a daily report. The portal will show these warnings at Publish time.

## Part E – Send me

1. The **Extraction Test Report** with the review columns filled (File → Download → Microsoft Excel).
2. A screenshot of any repair message or anything that looks different in Excel.
3. Any error from the Execution log.

If everything matches, Module 1 is complete and we move to Module 2 (setup, folders, logins).

## If something goes wrong

| Message | What to do |
| --- | --- |
| `XlsxExtract is not defined` | Part A step 4: add the XlsxExtract script file |
| `Drive is not defined` | Part A step 5: add the Drive API v3 service |
| `No .xlsx files found…` | Copy the workbooks into `input` and wait for sync |
| Excel shows a repair message | Send the screenshot and the file name; do not save the repaired file |
