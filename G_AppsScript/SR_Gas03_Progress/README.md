# KoboToolbox → Google Sheet receiver with live chart

Every submission of the KoboToolbox form is sent automatically (KoboToolbox *REST Service*) to an
Apps Script web app, which appends selected fields to a Google Sheet. The Sheet's charts and a
live dashboard page (refreshes every 30 s, embeddable in Google Sites) show the submissions as
they arrive.

## Set-up (once)
1. **Receiver sheet**: in Google Drive create a new, empty Google Sheet, e.g.
   "OSSYRIS_AI submissions". Copy its ID (between `/d/` and `/edit` in its URL).
2. **Script**: https://script.google.com → *New project* ("OSSYRIS submissions receiver"):
   - `Code.gs` ← this folder's `Code.gs`; in `CONFIG` paste the Sheet ID (`SHEET_ID`) and,
     optionally, the ID of `OSSYRIS_AI_0a_Management.csv` (`MGMT_CSV_ID`, adds Name and Team).
     Adjust `FIELDS` (the form's field *names*, from column `name` of sheet survey).
   - *＋ → HTML*, name it `Dashboard`, paste `Dashboard.html`.
   - *⚙ Project settings → Show "appsscript.json"* → replace its content with this folder's file.
3. **Token**: *⚙ Project settings → Script properties → Add*: `RECEIVER_TOKEN` = a long random
   text (e.g. 30 letters and digits). It keeps others from writing into your sheet.
4. **Run `setup` once**: select function `setup` in the toolbar → *Run* → accept the permissions.
   The Sheet gets tabs *Submissions* and *Summary* (formulas and two charts).
5. **Deploy**: *Deploy → New deployment → Web app* → Execute as **Me**, access **Anyone** →
   *Deploy*. Copy the URL ending in `/exec`.
6. **KoboToolbox**: open the project → *Settings → REST Services → Register a new service*:
   - Service name: `Google Sheet`
   - Endpoint URL: `<the /exec URL>?token=<RECEIVER_TOKEN>`
   - Type: **JSON**; Security: none (the token protects it); leave "Select fields" empty, or
     select only the fields listed in `FIELDS` (plus nothing else is needed).
   - *Register*. Submit a test form: a row appears in *Submissions* within seconds.
7. **Google Sites (optional)**: *Insert → Embed → By URL* → the `/exec` URL (without token) →
   *Whole page*. The dashboard redraws itself every 30 seconds.
   Alternatively *Insert → Charts* → the receiver Sheet → a chart of tab *Summary*.

## Alternative: fetch every minute (no REST Service, no public web app)
Use this if KoboToolbox cannot reach the web app (e.g. your Google Workspace does not allow
"Anyone" access). The script asks KoboToolbox for new submissions every minute.
1. In KoboToolbox: *Account settings → Security → API key* → copy it. Copy the project ID from the
   project's address (`…/#/forms/`**`aBcD1234…`**`/summary`).
2. In `Code.gs` → `CONFIG`: `KOBO_SERVER` (e.g. `https://kf.kobotoolbox.org` or
   `https://eu.kobotoolbox.org`) and `ASSET_UID` (the project ID). Save.
3. *⚙ Project settings → Script properties → Add*: `KOBO_TOKEN` = the API key.
4. Run `setup` (if not done), then run **`startFetching`** once and accept the permissions.
   It fetches everything submitted so far and then every minute (see *Triggers*, ⏰ in the left bar).
5. Delete the REST Service in KoboToolbox (otherwise both run; duplicates are skipped anyway).
   `stopFetching` stops the minute-by-minute fetching.

## Notes
- Only submissions made after step 6 are sent; older ones can be added by hand (copy from a
  KoboToolbox export into *Submissions*) or ask for a back-fill script.
- KoboToolbox retries failed sends; duplicates (same `_uuid`) are skipped.
- In *REST Services* KoboToolbox shows a log per submission; if it shows a failure but the row
  arrived, it is a harmless effect of Google's redirect after the POST.
- `SHOW_REVIEWERS: false` hides the per-reviewer chart (names) on the public dashboard.
- After changing the code: *Deploy → Manage deployments → ✏️ → New version → Deploy*.
