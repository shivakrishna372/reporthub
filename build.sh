#!/bin/sh
# Builds dist/: the files to paste into the two Apps Script projects.
set -e
cd "$(dirname "$0")"
rm -rf dist && mkdir -p dist/team-project dist/admin-backup-project
ORDER="Config Db Auth Access Setup Employees XlsxExtract Publish Portal Admin Maintenance Web"
{
  echo "/**"
  echo " * ReportHub – server code (built from app/*.gs by build.sh on $(date -u +%Y-%m-%d))."
  echo " * Paste this whole file into ReportHub.gs in the TEAM Gmail's Apps Script project."
  echo " */"
  for f in $ORDER; do echo; echo "// ===== $f.gs ====="; cat "app/$f.gs"; done
} > dist/team-project/ReportHub.gs
cp app/Index.html app/Styles.html app/App.html app/appsscript.json dist/team-project/
cp backup/Backup.gs backup/appsscript.json dist/admin-backup-project/
ls -la dist/*
