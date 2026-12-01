# ReportHub – Deployment Guide

About **45 minutes**, done once. You need:

- **Team Gmail:** reporthubteam@gmail.com, which runs the portal.
- **Admin Gmail:** gandeshivakrishna@gmail.com, which runs the backups.

The files to paste are in two folders:

| Folder | Paste into | Files |
| --- | --- | --- |
| `dist/team-project/` | Apps Script project in the **team Gmail** | `ReportHub.gs`, `Index.html`, `Styles.html`, `App.html`, `appsscript.json` |
| `dist/admin-backup-project/` | Apps Script project in the **Admin Gmail** | `Backup.gs`, `appsscript.json` |

Before every step, check which Google account is shown at the top right of Chrome. Most mistakes come from the wrong account.

---

## Part 1 – Create the portal (team Gmail)

1. In Chrome, signed in as **reporthubteam@gmail.com**, open **script.google.com** → **New project**. Rename it **ReportHub**.
2. Click the **gear icon (Project Settings)** and tick **Show "appsscript.json" manifest file in editor**.
3. Back in the **Editor** (`< >`):
   - Click `Code.gs` → rename it to **ReportHub** (⋮ › Rename). Replace its contents with `ReportHub.gs`.
   - Click `appsscript.json` and replace its contents with ours.
   - Click **+** › **HTML**, name it **Index** (not Index.html), and paste `Index.html`.
   - Repeat for **Styles** and **App**.
   - Press **Ctrl+S**.
4. Check that **Services** on the left shows **Drive**. If not: **+** › Drive API › v3 › Add.
5. Choose the function **setup** in the toolbar → **Run**.
   - Google asks for permission → choose **reporthubteam@gmail.com** → "Google hasn't verified this app" → **Advanced** → **Go to ReportHub (unsafe)** → **Allow**. This is normal for your own script.
   - The **Execution log** shows the folder link, the data-sheet link, **username `admin`** and a **temporary password**. Copy the password now; it is shown only once.
6. Run **shareWithAdmin**. It shares the ReportHub folder with gandeshivakrishna@gmail.com and prints **two IDs**. Copy both for Part 3.
7. Run **installTriggers**. It schedules the nightly check at about 22:30 IST.

## Part 2 – Publish the permanent link

1. Click **Deploy** › **New deployment** › gear › **Web app**.
2. Set:
   - Description: `ReportHub`
   - **Execute as: Me (reporthubteam@gmail.com)**
   - **Who has access: Anyone**
3. Click **Deploy** and copy the **Web app URL** (it ends in `/exec`). **This is the permanent link.**

**Why "Anyone"?** Police never sign in to Google, and the page itself decides who sees what. Police access is **OFF** after installation, so the link shows only "Portal closed" until you switch it on (Part 6).

**Updating the code later without changing the link:** **Deploy** › **Manage deployments** › pencil › **Version: New version** › **Deploy**. Never use "New deployment" again; that makes a different link.

## Part 3 – Backups (Admin Gmail)

1. In Chrome, signed in as **gandeshivakrishna@gmail.com**, open **script.google.com** → **New project**. Name it **ReportHub Backup**.
2. Show the manifest (gear › tick the box), then paste `Backup.gs` into `Code.gs` and our `appsscript.json` into `appsscript.json`.
3. At the top of `Code.gs`, paste the two IDs from Part 1 step 6:
   ```
   var ROOT_FOLDER_ID = '…';
   var DATA_SHEET_ID = '…';
   ```
4. Run **nightlyBackup** once and allow access. The first run copies everything. The log ends with "OK – N file(s) copied".
5. Run **installBackupTrigger**. Backups now run at about 23:00 IST into **My Drive › ReportHub Backups** of the Admin Gmail.

## Part 4 – First sign-in and the team

1. Open the `/exec` link and add `?page=staff` to the end of the address (or click **staff sign-in** at the bottom).
2. Sign in as **admin** with the temporary password, then choose your own password: at least 8 characters, with letters and numbers.
3. Go to **Employees** › **Add employee** for each of the five people:
   - **Gande Shiva Krishna**, username e.g. `shiva`, role **Super Admin (also an employee)**. This lets you publish your own reports and manage the portal with one login.
   - The other four, with role **Employee**.
   - Each time, a **temporary password** is shown once. Give it to the person directly. They choose their own at first sign-in.
   - The folders are created automatically in `ReportHub › TEAM REPORTS › EMP-0x Name`.
4. **Settings & calendar:** check the cut-off time (19:00), working days (1,2,3,4,5,6 = Monday to Saturday), backup retention (1 year), and add holidays.

## Part 5 – Each laptop (once)

1. Install **Google Drive for Desktop** and sign in with **reporthubteam@gmail.com**. On shared laptops, one sign-in serves everyone.
2. Open `G:\My Drive\ReportHub\TEAM REPORTS`, right-click → **Offline access › Available offline**.
3. Each person moves their current daily workbook into **their own** `Daily Reports` folder **once**. From then on, always open it from the G: drive, not from Desktop or Downloads.
4. Bookmark the `/exec` link (staff page: add `?page=staff`).

## Part 6 – Police access (only after approval)

Police access stays **OFF** until an authorised police department official approves it in writing.

1. **Admin › Police access** → read the warning.
2. Enter the official's **name, designation, approval reference and date**.
3. Choose a mode:

| Mode | When to use it |
| --- | --- |
| Open link | Approval explicitly allows anyone with the link |
| Shared password | One password for the police team |
| Individual police logins | Each officer gets a Police Viewer account (create them in **Users**); best record of who downloaded what |

4. **Save**, then give the police team the `/exec` link. To close the portal at any time, choose **Off** and save. This takes effect on their next click.

## Part 7 – Acceptance test (about 20 minutes)

Tick each item on the real system:

- [ ] Police link shows "Portal closed" while access is Off
- [ ] Shiva publishes today's daily report; the confirmation shows version 1
- [ ] Publishing 20-11-2026 asks to confirm the date mismatch (name 20-11, Date cell 19-11)
- [ ] Publishing 17-11-2026 offers two sheets to choose from
- [ ] Police (after approval) download **This date (.xlsx)**; Excel opens it with no repair message and print preview matches
- [ ] Police download **Complete workbook**; it opens with all sheets
- [ ] Daily ZIP for a date includes `MANIFEST.txt` listing missing employees
- [ ] Weekly report published and downloaded as the complete workbook
- [ ] A letter published with a reference number, then found by searching that number
- [ ] Add a sixth test employee; folders appear in Drive; then deactivate them
- [ ] Withdraw a test publication; police can no longer download it
- [ ] Switch police access Off; downloads stop
- [ ] Next morning: Admin dashboard shows last backup "OK" and the nightly check "OK"
- [ ] Downloads work in the browsers police actually use (desktop and phone)

## Where things are

| What | Where |
| --- | --- |
| Working files | Team Drive › ReportHub › TEAM REPORTS › EMP-0x Name |
| Files police download | Team Drive › ReportHub › PUBLISHED (do not edit) |
| Data (users, publications, activity log) | Team Drive › ReportHub › SYSTEM › ReportHub Data |
| Former employees' working folders | Team Drive › ReportHub › ARCHIVE |
| Backups | Admin Drive › ReportHub Backups › one folder per night |
| Code and history | GitHub `shivakrishna372/reporthub` (once access is granted) |

## If something goes wrong

| Problem | Fix |
| --- | --- |
| "ReportHub is not set up yet" | Run `setup()` in the team project |
| Forgot the admin password | Staff sign-in › type `admin` › "Admin: forgot password?". A link is emailed to the Admin Gmail and works for 30 minutes |
| An employee is locked out | Wait 15 minutes, or Admin › Users › Reset password |
| Someone leaves | Admin › Employees › Deactivate, then **change the team Gmail password** and sign the laptops in again |
| A published file was deleted | Restore it from the team Drive Trash, or run `restoreMissingPublished()` in the backup project |
| Nightly check email says "public sharing removed" | Someone shared a file; the check already made it private again. Find out who and why |
| Downloads do not start in a browser | Try Chrome or Edge on a desktop; tell me the browser and device |
