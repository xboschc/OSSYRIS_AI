# References status (web app)

A page that shows `OS_AI_0b_References` (CSV in Google Drive, or the CSV converted to a Google Sheet):

- columns **IDN, Author_Year, Collection, Title, Round1, Round2** (`CONFIG.COLUMNS` in `Code.gs`);
- grouped by **Collection**: click a group heading to expand / collapse it (also *Expand all* /
  *Collapse all*); the heading shows the number of rows, or "shown of total" while filtering;
- **sort**: click a column heading (▲ ascending, ▼ descending, third click = original order);
  sorting is done within each group;
- **filter**: the box under each heading (contains, not case-sensitive), plus a search box over all
  columns and the abstracts; *Clear filters and sorting* resets everything;
- **Abstract**: the link at the end of each row opens the abstract in a pop-up (Esc or Close).

The file is read every time the page is opened or reloaded: replacing the CSV in Drive is enough.

## Set-up (once)
1. https://script.google.com → *New project* ("OSSYRIS references status"):
   - `Code.gs` ← this folder's `Code.gs`. Optionally put the file's ID in `CONFIG.FILE_ID`
     (from its Drive URL); if empty, the most recent file named `OS_AI_0b_References.csv` (or
     `OS_AI_0b_References`) is used.
   - *＋ → HTML*, name it `Table`, paste `Table.html`.
   - *⚙ Project settings → Show "appsscript.json"* → replace its content with this folder's file.
2. Select function `test` → *Run* → accept the permissions. The log shows the file found, the
   number of rows and any missing columns.
3. *Deploy → New deployment → Web app* → Execute as **Me**; access **Anyone with a Google
   account** (or *Only myself* / your organisation) → *Deploy*. Open the `/exec` URL.
4. Google Sites (optional): *Insert → Embed → By URL* → the `/exec` URL → *Whole page*.

## Notes
- Columns not in the file are shown empty, with a warning above the table.
- After changing the code: *Deploy → Manage deployments → ✏️ → New version → Deploy*.
- If Drive converted the CSV into a Google Sheet, the first sheet (tab) is read.
