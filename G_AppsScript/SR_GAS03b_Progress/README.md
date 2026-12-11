# Systematic review progress (web app) — Google version of `9a_SR_progress2.R`

A page with the same "funnel" bars as `R/33_OSSYRIS_AI/1_Code/9a_SR_progress2.R`, drawn in the
browser (SVG) from the same data: workbook **SR_progress**, sheet `SR_progress`, columns `Code`,
`Label`, `Graph_level`, `Colour` and one pair `Value_YYYYMMDD` / `Proportion_YYYYMMDD` per snapshot.

- One bar per stage: relevance screening, inclusion (full text), data extraction.
- The **area** of each block is proportional to `Proportion`; reviewer items (`_A`, `_B`) are half
  height; the final block of each stage (Relevant, Included, Data extracted) has a golden outline
  and is "zoomed" into the next bar.
- Labels inside a block when they fit, otherwise in a box above (A / joint) or below (B).
- **Snapshot** menu (top right): any `Value_YYYYMMDD` date; default the most recent.
- Hover a block to see its label and value.
- The file is re-read at most every 10 minutes (`CACHE_MINUTES`), and immediately when it changes.

## Set-up (once)
1. Put `SR_progress.xlsx` in Google Drive (keep it as .xlsx, or let Drive convert it to a Google
   Sheet: both work). To update it later without changing its ID: right-click > *File information
   > Manage versions > Upload new version* (or from R: `fGDrive_update()`).
2. https://script.google.com → *New project* ("OSSYRIS SR progress"):
   - `Code.gs` ← this folder's `Code.gs`;
   - *＋ → HTML*, name it `Chart`, paste `Chart.html`;
   - *⚙ Project settings → Show "appsscript.json"* → replace its content with this folder's file
     (it also enables the advanced service **Drive**, needed to read an .xlsx).
3. Optional: *⚙ Project settings → Script properties*: `FILE_ID` = the file's ID (from its URL).
   Without it, the most recent file named `SR_progress` / `SR_progress.xlsx` is used.
4. Select `test` → *Run* → accept the permissions; the log shows the file and the snapshots found.
5. *Deploy → New deployment → Web app* → Execute as **Me**, access **Anyone** → *Deploy*.
6. Google Sites: *Insert → Embed → By URL* → the `/exec` URL → *Whole page*; size the box.

## Notes
- New snapshot = add a `Value_YYYYMMDD` / `Proportion_YYYYMMDD` pair in the workbook and replace the
  file in Drive: the page shows it without code changes or redeploying.
- Stage names are in `Chart.html` (`STAGE`); sizes and spacing in `G`.
- After changing the code: *Deploy → Manage deployments → ✏️ → New version → Deploy*.
