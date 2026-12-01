# ReportHub

Team reporting and document portal for a five-person team (and more later), built on Google Apps Script and Google Drive at zero recurring cost. Employees keep working in Excel and Word; police get one permanent link.

| Folder | What |
| --- | --- |
| `dist/` | **Paste-ready files** for the two Apps Script projects (built by `build.sh`) |
| `app/` | Portal source: server code (`*.gs`) and page (`Index`, `Styles`, `App`) |
| `backup/` | Nightly backup project for the Admin Gmail |
| `module1/` | Module 1 worksheet extraction test (passed in Microsoft Excel on 01-12-2026) |
| `tests/` | Offline tests with stand-ins for Google services: server end-to-end, browser (headless Chrome), backup |

Start with **DEPLOYMENT_GUIDE.md**. Day-to-day use: **USER_GUIDE.md**.

Report files (Excel, Word) and credentials are never stored in this repository (`.gitignore`).

## Tests

```
node tests/e2e.js app <daily.xlsx> <weekly.xlsx> /tmp/out      # 161 server checks
node tests/ui.js app <daily.xlsx> <weekly.xlsx> /tmp/out-ui    # 13 browser checks + screenshots
node tests/backup_test.js <daily.xlsx>                         # 8 backup checks
```
