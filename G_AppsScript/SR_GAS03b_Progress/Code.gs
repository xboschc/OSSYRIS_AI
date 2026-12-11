/**
 * OSSYRIS · Systematic review progress (funnel bars) — Google version of R/33_OSSYRIS_AI/1_Code/9a_SR_progress2.R
 * (Claude 10/12/2026)
 *
 * Same data source as the R script: workbook SR_progress (sheet "SR_progress"), columns Code, Label,
 * Graph_level, Colour and one pair Value_YYYYMMDD / Proportion_YYYYMMDD per snapshot.
 * The file can be in Drive as a Google Sheet or as the .xlsx itself (converted on the fly, needs the
 * advanced service Drive, enabled by appsscript.json). The page (Chart.html) draws the chart as SVG;
 * a menu selects the snapshot (default: the most recent one).
 *
 * Set-up: see README.md.
 */
const CONFIG = {
  FILE_ID: '',                                     // ID of SR_progress in Drive (in its URL); empty = search by FILE_NAMES
  FILE_NAMES: ['SR_progress', 'SR_progress.xlsx'], // Google Sheet or Excel file
  SHEET: 'SR_progress',                            // tab with the data
  TITLE: 'Systematic review progress',
  CACHE_MINUTES: 10                                // the data is re-read at most every N minutes
};

// Script properties override CONFIG: a property with the same name as a CONFIG key (e.g. FILE_ID)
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
  const t = HtmlService.createTemplateFromFile('Chart');
  t.title = CONFIG.TITLE;
  return t.evaluate()
    .setTitle(CONFIG.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);   // allows embedding in Google Sites
}

/** Called by the page: {dates, rows: [{code, label, level, colour, v: {date: value}, p: {date: proportion}}], file, modified, read}.
 *  force = true (button "Refresh") reads the file again, ignoring the cache. */
function getData(force) {
  const f = findFile_();
  const key = 'srp_' + f.id + '_' + f.version + '_' + f.modifiedTime;   // changes with every edit of the file
  const cache = CacheService.getScriptCache();
  const hit = force ? null : cache.get(key);
  if (hit) return JSON.parse(hit);

  const values = readValues_(f);
  const head = values[0].map(function (h) { return String(h).trim(); });
  const col = function (n) { return head.indexOf(n); };
  ['Code', 'Label', 'Graph_level', 'Colour'].forEach(function (n) {
    if (col(n) < 0) throw new Error('Column "' + n + '" not found in ' + f.name);
  });
  const dates = head.map(function (h) { const m = /^Value_(\d{8})$/.exec(h); return m ? m[1] : null; })
                    .filter(Boolean).sort();
  if (!dates.length) throw new Error('No Value_YYYYMMDD columns in ' + f.name);

  const num = function (x) { return x === '' || x === null || isNaN(Number(x)) ? null : Number(x); };
  const rows = values.slice(1).filter(function (r) { return String(r[col('Code')]).trim() !== ''; }).map(function (r) {
    const o = { code: String(r[col('Code')]).trim(), label: String(r[col('Label')]).trim(),
                level: num(r[col('Graph_level')]), colour: String(r[col('Colour')] || '').trim(), v: {}, p: {} };
    dates.forEach(function (d) {
      o.v[d] = num(r[col('Value_' + d)]);
      o.p[d] = col('Proportion_' + d) < 0 ? null : num(r[col('Proportion_' + d)]);
    });
    return o;
  });
  const tz = Session.getScriptTimeZone();
  const out = { title: CONFIG.TITLE, dates: dates, rows: rows, file: f.name,
                modified: Utilities.formatDate(new Date(f.modifiedTime), tz, 'dd.MM.yyyy HH:mm:ss'),
                read: Utilities.formatDate(new Date(), tz, 'dd.MM.yyyy HH:mm:ss') };
  try { cache.put(key, JSON.stringify(out), CONFIG.CACHE_MINUTES * 60); } catch (e) { /* too large: no cache */ }
  return out;
}

/** The data file, with fresh metadata from the Drive API: {id, name, mimeType, modifiedTime, version}. */
function findFile_() {
  const fields = 'id,name,mimeType,modifiedTime,version,trashed';
  if (CONFIG.FILE_ID) return Drive.Files.get(CONFIG.FILE_ID, { fields: fields, supportsAllDrives: true });
  const q = '(' + CONFIG.FILE_NAMES.map(function (n) { return "name = '" + n.replace(/'/g, "\\'") + "'"; }).join(' or ') + ') and trashed = false';
  const res = Drive.Files.list({ q: q, orderBy: 'modifiedTime desc', pageSize: 1, fields: 'files(' + fields + ')',
                                 supportsAllDrives: true, includeItemsFromAllDrives: true });
  if (res.files && res.files.length) return res.files[0];                // the most recent (Sheet or .xlsx)
  throw new Error('File not found in Drive: ' + CONFIG.FILE_NAMES.join(' / ') + '. Set FILE_ID.');
}

/** Values of the data tab. A Google Sheet is read directly; an .xlsx is converted by Drive itself
 *  (copy of the stored file as a Google Sheet, formulas recalculated), read, and the copy deleted. */
function readValues_(f) {
  let id = f.id, tmp = null;
  if (f.mimeType !== MimeType.GOOGLE_SHEETS) {
    tmp = Drive.Files.copy({ name: 'tmp_' + f.name, mimeType: MimeType.GOOGLE_SHEETS }, f.id, { supportsAllDrives: true });
    id = tmp.id;
  }
  try {
    const book = SpreadsheetApp.openById(id);
    const sh = book.getSheetByName(CONFIG.SHEET) || book.getSheets()[0];
    return sh.getDataRange().getValues();
  } finally {
    if (tmp) Drive.Files.remove(tmp.id, { supportsAllDrives: true });
  }
}

/** Run once from the editor to check the file and the snapshots found (see Execution log). */
function test() {
  const d = getData(true);
  const r = d.rows.filter(function (x) { return x.code !== 'TOT'; })[0];
  console.log('File: ' + d.file + ' | modified ' + d.modified + ' | read ' + d.read + ' | rows: ' + d.rows.length +
              ' | dates: ' + d.dates.join(', ') + ' | first row ' + (r ? r.code + ' = ' + JSON.stringify(r.v) : '-'));
}
