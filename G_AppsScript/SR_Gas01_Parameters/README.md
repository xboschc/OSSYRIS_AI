1) Update code in Google scripts
2) Update links to Google drive files in .gs.
3) Deploy and capture new url.
4) New embeddement in Google sites with url.
5) Publish Google site.

# SR parameters form for Google Sites (Apps Script) — public site, form behind two passwords

Online version of the SR parameters form: edits sheet **OSSYRIS** of the master workbook converted
to Google Sheets, and the reviewers file **OSSYRIS_AI_0a_Management.csv** in Google Drive.

**Access:** the Google Site is public (anyone, with or without a Google account). The form
inside it shows only a password box; no data is sent before a valid password:
- **reading password** (`READ_CODE`): everything visible, read-only (reviewers' emails shown as •••
  unless `SHOW_EMAILS_TO_READERS: true` in `Code.gs`);
- **editing password** (`EDIT_CODE`): read and save.
Passwords are checked by the server, never sent to the page; after 8 wrong passwords, access is
blocked for 15 minutes. The app runs as YOU (the owner): the Sheet and the CSV need not be shared.

## Set-up (once)
1. **Convert the workbook**: in Google Drive open `..._v24.xlsx` → *File → Save as Google Sheets*.
   Copy the ID of the new Sheet (the long code in its URL between `/d/` and `/edit`).
2. **CSV ID**: right-click `OSSYRIS_AI_0a_Management.csv` → *Share → Copy link*; the ID is the code
   between `/d/` and `/view`. Leave it as a CSV file (do not convert it).
3. **Create the script**: https://script.google.com → *New project*, name it "SR parameters".
   - Replace the content of `Code.gs` with this folder's `Code.gs`; paste the two IDs in `CONFIG`.
   - *＋ → HTML*, name it `Index`, paste this folder's `Index.html`.
   - *Project settings (⚙) → tick "Show appsscript.json manifest file"*, then replace the content of
     `appsscript.json` (in the editor) with this folder's file.
4. **Passwords**: *Project settings (⚙) → Script properties → Add script property* twice:
   `READ_CODE` = reading password, `EDIT_CODE` = editing password (different, 10+ characters).
   To change them later, edit them here (takes effect immediately, no new deployment needed).
5. **Deploy**: *Deploy → New deployment → ⚙ Web app* → Execute as: **Me**; Who has access:
   **Anyone** → *Deploy* → accept the permissions (Sheets, Drive) → copy the URL ending in `/exec`.
6. **Google Sites**: *Insert → Embed → By URL* → paste the `/exec` URL → *Whole page* → *Insert*.
   Then *Publish* → *Manage* → Viewers: **Anyone** (public on the web) → *Publish*.
7. Give the reading password to those who should consult the form and the editing password only to
   those who should change it, privately (not on the site).

## After changing the code
*Deploy → Manage deployments → ✏️ → Version: New version → Deploy* (the URL stays the same).

## If "Anyone" is not offered
A Google Workspace administrator (e.g. of swisstph.ch) can block public sites and anonymous web
apps; ask them, or deploy with a personal Google account that owns copies of the two files.

## Notes
- Edits are anonymous (anyone with the editing password); Last_modified records only the time.
- KoboToolbox still needs an .xlsx: *File → Download → Microsoft Excel* from the Google Sheet.
- `CELL("filename")` (Version row) does not work in Google Sheets.
- Each reviewers save keeps a dated copy of the CSV in folder `SR_parameters_backups` next to it.
- The local app (`OSSYRIS_parameters_app.py`) works on the local files; the two are not synced.
