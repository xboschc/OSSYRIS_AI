/**
 * OSSYRIS · References status (Claude 09/12/2026)
 *
 * Web app that shows OS_AI_0b_References (CSV or Google Sheet in Drive) as a table:
 * - only the columns in CONFIG.COLUMNS;
 * - grouped by CONFIG.GROUP_BY, each group can be expanded / collapsed, its heading shows the
 *   number of rows (shown / total when a filter is active);
 * - every column can be sorted (click its heading) and filtered (box under its heading);
 * - a link in each row pops up the abstract (CONFIG.ABSTRACT).
 * The file is read every time the page is opened, so it always shows the current version.
 *
 * Set-up: see README.md.
 */
const CONFIG = {
  FILE_ID: '1Ih-wf70jv4vPVWengARCPuBh7fRutwaVXAaCrFXs83o',                                   // ID of the file in Drive (in its URL); empty = search by FILE_NAMES
  FILE_NAMES: ['OS_AI_0b_References.csv', 'OS_AI_0b_References'],  // CSV, or CSV converted to Google Sheet
  COLUMNS: ['IDN', 'Author_Year', 'Collection', 'Title', 'Round1', 'Round2'],
  GROUP_BY: 'Collection',
  ABSTRACT: 'Abstract',
  TITLE: 'OSSYRIS · References status'
};

// Script properties override CONFIG: a property with the same name as a CONFIG key (e.g. SHEET_ID)
// replaces its value, so IDs can be changed in Project settings > Script properties, without
// editing the code or redeploying. Values that are lists/true/false/numbers are written as JSON.
(function () {
  let p = {};
  try { p = PropertiesService.getScriptProperties().getProperties(); } catch (e) { return; }
  Object.keys(CONFIG).forEach(function (k) {
    if (p[k] === undefined || p[k] === '') return;
    if (typeof CONFIG[k] === 'string') { CONFIG[k] = p[k].trim(); return; }
    try { CONFIG[k] = JSON.parse(p[k]); } catch (e) { console.log('Script property ' + k + ' is not valid JSON: ignored'); }
  });
})();


function doGet() {
  const t = HtmlService.createTemplateFromFile('Table');
  t.title = CONFIG.TITLE;
  return t.evaluate()
    .setTitle(CONFIG.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);   // allows embedding in Google Sites
}

/** Called by the page: returns {columns, groupBy, rows: [[...values], abstract], missing, file, updated}. */
function getData() {
  const file = findFile_();
  const values = readValues_(file);
  if (values.length < 1) throw new Error('The file "' + file.getName() + '" is empty.');
  const header = values[0].map(function (h) { return String(h).trim(); });
  const idx = function (name) { return header.indexOf(name); };

  const missing = CONFIG.COLUMNS.concat([CONFIG.ABSTRACT]).filter(function (c) { return idx(c) < 0; });
  const iCols = CONFIG.COLUMNS.map(idx);
  const iAbs = idx(CONFIG.ABSTRACT);
  const rows = values.slice(1)
    .filter(function (r) { return r.some(function (v) { return String(v).trim() !== ''; }); })
    .map(function (r) {
      return {
        v: iCols.map(function (i) { return i < 0 ? '' : String(r[i]); }),
        a: iAbs < 0 ? '' : String(r[iAbs])
      };
    });
  return {
    columns: CONFIG.COLUMNS,
    groupBy: CONFIG.COLUMNS.indexOf(CONFIG.GROUP_BY),
    rows: rows,
    missing: missing,
    file: file.getName(),
    updated: Utilities.formatDate(file.getLastUpdated(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')
  };
}

function findFile_() {
  if (CONFIG.FILE_ID) return DriveApp.getFileById(CONFIG.FILE_ID);
  let best = null;                               // the most recent file among all names (CSV or Sheet)
  CONFIG.FILE_NAMES.forEach(function (name) {
    const it = DriveApp.getFilesByName(name);
    while (it.hasNext()) {
      const f = it.next();
      if (!f.isTrashed() && (!best || f.getLastUpdated() > best.getLastUpdated())) best = f;
    }
  });
  if (best) return best;
  throw new Error('File not found in Drive: ' + CONFIG.FILE_NAMES.join(' / ') + '. Set CONFIG.FILE_ID.');
}

function readValues_(file) {
  if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
    return SpreadsheetApp.openById(file.getId()).getSheets()[0].getDataRange().getDisplayValues();
  }
  let text = file.getBlob().getDataAsString('UTF-8');
  if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);   // BOM
  return Utilities.parseCsv(text);
}

/** Run once from the editor to check that the file is found and the columns exist (see Executions log). */
function test() {
  const d = getData();
  console.log('File: ' + d.file + ' (updated ' + d.updated + '), rows: ' + d.rows.length +
              (d.missing.length ? ', MISSING columns: ' + d.missing.join(', ') : ', all columns found'));
}
