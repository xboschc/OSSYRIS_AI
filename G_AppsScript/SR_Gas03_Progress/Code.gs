/**
 * KoboToolbox -> Google Sheet receiver, with a live dashboard.
 *
 * KoboToolbox (Project > Settings > REST Services) POSTs every new submission as JSON to this
 * web app: <web app URL>?token=<RECEIVER_TOKEN>. The receiver keeps the fields listed in
 * CONFIG.FIELDS (+ submission metadata), adds the reviewer's Name and Team from the Management
 * CSV, skips duplicates (same _uuid) and appends one row to sheet "Submissions".
 * Sheet "Summary" (formulas, created by setup()) counts submissions per day / cumulative /
 * per reviewer; its charts update as rows arrive. doGet() serves a live dashboard (refreshes
 * every 30 s) that can be embedded in Google Sites.
 *
 * Set-up: see README.md (run setup() once, set script property RECEIVER_TOKEN, deploy).
 * 1C1mqOH4eUduwGbXgNQeeMFaWlX6UlimyOPqVHnDVWS4
 */
const CONFIG = {
  SHEET_ID: '1C1mqOH4eUduwGbXgNQeeMFaWlX6UlimyOPqVHnDVWS4',   // a new, empty Google Sheet
  MGMT_CSV_ID: '',          // optional: ID of OSSYRIS_AI_0a_Management.csv (adds Name and Team)
  FIELDS: ['UserID', 'name_IDN', 'SQN'],                        // form fields to keep
  USER_FIELD: 'UserID',     // form field matching column "User" of the Management CSV
  TIMEZONE: 'Europe/Zurich',
  DASHBOARD_TITLE: 'OSSYRIS · data extraction submissions',
  // fetching from KoboToolbox (alternative to the REST Service):
  KOBO_SERVER: 'https://kf.kobotoolbox.org',   // or https://eu.kobotoolbox.org, or your own server
  ASSET_UID: 'aY9eY3uQQsSWAwZS4QCb3a',      // the code after /forms/ in the project's URL
  SHOW_REVIEWERS: true      // false: the public dashboard shows totals only (no names)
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

const SUBMISSIONS = 'Submissions', SUMMARY = 'Summary';
const META = ['_id', '_uuid', '_submission_time', '_submitted_by', '_xform_id_string'];

function header_() {
  return ['Received', 'Submitted'].concat(CONFIG.FIELDS, ['Name', 'Team'], META);
}

// ------------------------------------------------------------------ receiving
function doPost(e) {
  const token = PropertiesService.getScriptProperties().getProperty('RECEIVER_TOKEN');
  if (!token) { console.log('Refused: script property RECEIVER_TOKEN is not set'); return text_('forbidden'); }
  const got = e && e.parameter ? e.parameter.token : undefined;
  if (got !== token) {
    console.log('Refused: token in the URL does not match RECEIVER_TOKEN (URL token: ' +
      (got === undefined ? 'none' : got.length + ' characters, starts "' + String(got).slice(0, 3) + '…"') +
      '; property: ' + token.length + ' characters, starts "' + token.slice(0, 3) + '…")');
    return text_('forbidden');
  }
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { console.log('Refused: not JSON'); return text_('bad json'); }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const result = addSubmission_(data);
    console.log('Submission ' + (data._id || '?') + ': ' + result);
    return text_(result);
  } finally {
    lock.releaseLock();
  }
}

/** Appends one Kobo submission (JSON object) to sheet Submissions. Returns ok / duplicate / error. */
function addSubmission_(data, sh) {
  // Kobo names grouped fields "group/field": index every key also by its last part
  const flat = {};
  Object.keys(data).forEach(function (k) {
    const v = Array.isArray(data[k]) ? JSON.stringify(data[k]) : data[k];
    flat[k] = v;
    const short = k.split('/').pop();
    if (!(short in flat)) flat[short] = v;
  });
  sh = sh || SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(SUBMISSIONS);
  if (!sh) return 'run setup() first';
  const uuid = String(flat._uuid || '');
  if (uuid && sh.createTextFinder(uuid).matchEntireCell(true).findNext()) return 'duplicate';
  const who = reviewer_(flat[CONFIG.USER_FIELD]);
  const submitted = flat._submission_time ? new Date(String(flat._submission_time).replace(/(\.\d+)?$/, 'Z')) : new Date();
  const row = [new Date(), submitted]
    .concat(CONFIG.FIELDS.map(function (f) { return flat[f] === undefined ? '' : flat[f]; }))
    .concat([who.Name || '', who.Team || ''])
    .concat(META.map(function (m) { return flat[m] === undefined ? '' : flat[m]; }));
  sh.appendRow(row);
  return 'ok';
}

// ------------------------------------------------------------------ fetching (alternative)
// Instead of KoboToolbox sending each submission (REST Service, needs a public web app), the
// script fetches new submissions from the KoboToolbox API every minute. Needs CONFIG.KOBO_SERVER,
// CONFIG.ASSET_UID and the script property KOBO_TOKEN (KoboToolbox: Account settings >
// Security > API key). Start it once with startFetching(); stop it with stopFetching().
function fetchFromKobo() {
  const token = koboToken_();
  if (!token) throw new Error('Script property KOBO_TOKEN missing (KoboToolbox API key).');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;                         // a previous run is still busy
  try {
    const sh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(SUBMISSIONS);
    if (!sh) throw new Error('Run setup() first.');
    const props = PropertiesService.getScriptProperties();
    let lastId = Number(props.getProperty('LAST_KOBO_ID') || 0);
    let added = 0, more = true;
    while (more) {
      const q = encodeURIComponent(JSON.stringify({ _id: { $gt: lastId } }));
      const url = CONFIG.KOBO_SERVER.replace(/\/$/, '') + '/api/v2/assets/' + CONFIG.ASSET_UID +
        '/data/?format=json&limit=500&sort=' + encodeURIComponent('{"_id":1}') + '&query=' + q;
      const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Token ' + token },
                                           muteHttpExceptions: true });
      if (res.getResponseCode() !== 200)
        throw new Error('KoboToolbox answered ' + res.getResponseCode() + ' for ' + url.split('/data/')[0] +
          '/data/ (check CONFIG.KOBO_SERVER and CONFIG.ASSET_UID): ' + res.getContentText().slice(0, 200));
      const results = JSON.parse(res.getContentText()).results || [];
      results.forEach(function (s) {
        if (addSubmission_(s, sh) === 'ok') added++;
        lastId = Math.max(lastId, Number(s._id) || 0);
      });
      props.setProperty('LAST_KOBO_ID', String(lastId));
      more = results.length === 500;
    }
    return added + ' new submission(s)';
  } finally {
    lock.releaseLock();
  }
}

/** Run once: fetch every minute from now on (also fetches everything submitted so far). */
/** The KoboToolbox API key without spaces, quotes or a leading "Token". */
function koboToken_() {
  return String(PropertiesService.getScriptProperties().getProperty('KOBO_TOKEN') || '')
    .replace(/^\s*["']?\s*(Token\s+)?/i, '').replace(/\s*["']?\s*$/, '');
}

/** Run by hand to check KOBO_TOKEN and KOBO_SERVER (the key itself is never shown). */
function checkKoboToken() {
  const raw = PropertiesService.getScriptProperties().getProperty('KOBO_TOKEN');
  if (!raw) { console.log('KOBO_TOKEN is not set (Project settings > Script properties).'); return; }
  const t = koboToken_();
  console.log('Stored: ' + raw.length + ' characters; used: ' + t.length + ' characters' +
    (raw.length !== t.length ? ' (spaces/quotes/"Token" removed)' : '') + '; starts "' + t.slice(0, 4) +
    '…", ends "…' + t.slice(-4) + '"; ' + (/^[0-9a-f]{40}$/.test(t) ? 'looks like a KoboToolbox key (40 hex characters).'
      : 'does NOT look like a KoboToolbox key (expected 40 characters 0-9 a-f).'));
  const res = UrlFetchApp.fetch(CONFIG.KOBO_SERVER.replace(/\/$/, '') + '/api/v2/assets/?limit=1',
    { headers: { Authorization: 'Token ' + t }, muteHttpExceptions: true });
  console.log(CONFIG.KOBO_SERVER + ' answered ' + res.getResponseCode() + (res.getResponseCode() === 200
    ? ': the key is valid on this server.' : ': ' + res.getContentText().slice(0, 150) +
      ' -> the key is not valid on this server (other server kf/eu? old or wrong key?).'));
}

function startFetching() {
  stopFetching();
  ScriptApp.newTrigger('fetchFromKobo').timeBased().everyMinutes(1).create();
  return fetchFromKobo();
}

function stopFetching() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'fetchFromKobo') ScriptApp.deleteTrigger(t);
  });
}

function text_(s) { return ContentService.createTextOutput(s); }

/** Name and Team of a reviewer from the Management CSV (cached 10 minutes). */
function reviewer_(user) {
  if (!CONFIG.MGMT_CSV_ID || !user) return {};
  const cache = CacheService.getScriptCache();
  let map = cache.get('mgmt');
  if (!map) {
    const rows = Utilities.parseCsv(DriveApp.getFileById(CONFIG.MGMT_CSV_ID).getBlob()
      .getDataAsString('UTF-8').replace(/^﻿/, ''));
    const h = rows[0], m = {};
    rows.slice(1).forEach(function (r) {
      const o = {}; h.forEach(function (c, i) { o[c] = r[i]; });
      if (o.User) m[o.User] = { Name: o.Name || '', Team: o.Team || '' };
    });
    map = JSON.stringify(m);
    cache.put('mgmt', map, 600);
  }
  return JSON.parse(map)[user] || {};
}

// ------------------------------------------------------------------ set-up (run once)
function setup() {
  const book = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  let sh = book.getSheetByName(SUBMISSIONS) || book.insertSheet(SUBMISSIONS);
  if (sh.getLastRow() === 0) {
    sh.appendRow(header_());
    sh.getRange(1, 1, 1, header_().length).setFontWeight('bold').setBackground('#40E0D0');
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  const nameCol = String.fromCharCode(65 + header_().indexOf('Name'));   // e.g. F
  let su = book.getSheetByName(SUMMARY) || book.insertSheet(SUMMARY);
  su.clear();
  su.getCharts().forEach(function (c) { su.removeChart(c); });
  su.getRange('A1').setFormula('=QUERY(' + SUBMISSIONS + '!B2:B, "select toDate(B), count(B) where B is not null ' +
    'group by toDate(B) label toDate(B) \'Date\', count(B) \'Per day\'", 0)');
  su.getRange('C1').setValue('Cumulative');
  su.getRange('C2').setFormula('=ARRAYFORMULA(IF(A2:A="",,SUMIF(ROW(B2:B),"<="&ROW(B2:B),B2:B)))');
  su.getRange('E1').setFormula('=QUERY(' + SUBMISSIONS + '!A2:' + nameCol + ', "select ' + nameCol +
    ', count(A) where A is not null group by ' + nameCol + ' order by count(A) desc label ' + nameCol +
    ' \'Reviewer\', count(A) \'Submissions\'", 0)');
  su.getRange('A:A').setNumberFormat('yyyy-mm-dd');
  su.getRange('A1:F1').setFontWeight('bold');
  su.insertChart(su.newChart().asComboChart()
    .addRange(su.getRange('A1:C400'))
    .setOption('title', 'Submissions per day and cumulative')
    .setOption('series', { 0: { type: 'bars', color: '#9FC5E8' }, 1: { type: 'line', color: '#1F5F4A', lineWidth: 3, targetAxisIndex: 1 } })
    .setOption('vAxes', { 0: { title: 'Per day' }, 1: { title: 'Cumulative' } })
    .setOption('legend', { position: 'bottom' })
    .setPosition(1, 8, 0, 0).build());
  su.insertChart(su.newChart().asBarChart()
    .addRange(su.getRange('E1:F100'))
    .setOption('title', 'Submissions per reviewer')
    .setOption('colors', ['#1B5E72']).setOption('legend', { position: 'none' })
    .setPosition(22, 8, 0, 0).build());
  return 'Set-up done: sheets ' + SUBMISSIONS + ' and ' + SUMMARY + ' ready.';
}

// ------------------------------------------------------------------ live dashboard
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Dashboard').setTitle(CONFIG.DASHBOARD_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Counts for the dashboard: per day (with cumulative) and per reviewer. */
function getCounts() {
  const sh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(SUBMISSIONS);
  const n = sh ? sh.getLastRow() - 1 : 0;
  const out = { title: CONFIG.DASHBOARD_TITLE, total: Math.max(n, 0), days: [], reviewers: [],
                updated: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd.MM.yyyy HH:mm:ss') };
  if (n <= 0) return out;
  const h = header_();
  const vals = sh.getRange(2, 1, n, h.length).getValues();
  const iSub = h.indexOf('Submitted'), iName = h.indexOf('Name'), iUser = h.indexOf(CONFIG.USER_FIELD);
  const perDay = {}, perRev = {};
  vals.forEach(function (r) {
    const d = r[iSub] instanceof Date ? r[iSub] : new Date(r[iSub]);
    const day = Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    perDay[day] = (perDay[day] || 0) + 1;
    const who = r[iName] || (iUser >= 0 ? r[iUser] : '') || '(unknown)';
    perRev[who] = (perRev[who] || 0) + 1;
  });
  let cum = 0;
  out.days = Object.keys(perDay).sort().map(function (d) { cum += perDay[d]; return [d, perDay[d], cum]; });
  if (CONFIG.SHOW_REVIEWERS)
    out.reviewers = Object.keys(perRev).map(function (k) { return [k, perRev[k]]; })
      .sort(function (a, b) { return b[1] - a[1]; });
  return out;
}
