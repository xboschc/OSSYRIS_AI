/**
 * SR parameters form - Google Apps Script web app (for embedding in Google Sites).
 *
 * Data (in Google Drive):
 *   - the master workbook converted to Google Sheets, sheet "OSSYRIS" (one row per parameter;
 *     columns found by header name: ID, Section, Parameter, Value, Type, Options, Access,
 *     Comment, Last_modified; Sections_AI is ignored);
 *   - the KoboToolbox pulldata file <project>_0a_Management.csv (reviewers), kept as a CSV file.
 * PUBLIC SITE, FORM BEHIND TWO PASSWORDS: the web app runs as its OWNER and anyone can open the
 * page (no Google account needed), but no data is sent until a password is given:
 *   READ_CODE -> everything visible, read-only (emails masked unless SHOW_EMAILS_TO_READERS);
 *   EDIT_CODE -> read and save.
 * Both are stored in Project settings > Script properties (never in this file).
 * After MAX_FAILS wrong passwords, access is blocked for LOCK_MINUTES.
 *
 * Set the two IDs below (the long code in each file's URL), then Deploy > New deployment > Web app.
 */
const CONFIG = {
  SHEET_ID: '1fP-yEAwOJ1BSdTVgM8cCVTQ7R836-FeJb8CN4cZNGlM',      // converted ..._v24 workbook
  PARAM_SHEET: 'OSSYRIS',
  CSV_ID: '1JYJ68ZQebE8xelOUgHNOlgpjB2u8T4dXJmJlMq14sFM',
  BACKUP_FOLDER: 'SR_parameters_backups',                  // created next to the CSV
  TIMEZONE: 'Europe/Zurich',
  MAX_FAILS: 8,                                             // wrong passwords before blocking
  LOCK_MINUTES: 15,
  SHOW_EMAILS_TO_READERS: false                             // true: readers also see the emails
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


// ------------------------------------------------------------------ passwords
function same_(a, b) {                                      // comparison in constant time
  a = String(a || ''); b = String(b || '');
  let diff = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0 && b !== '';
}

/** {ok, level: 'edit' | 'read'} or {ok: false, error}. Wrong passwords count towards the block. */
function access_(code) {
  const props = PropertiesService.getScriptProperties();
  const edit = props.getProperty('EDIT_CODE'), read = props.getProperty('READ_CODE');
  if (!edit || !read) return { ok: false, error: 'The form is not configured (script properties ' +
    'READ_CODE and EDIT_CODE are needed).' };
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= CONFIG.MAX_FAILS) return { ok: false, error: 'Too many wrong passwords: access is ' +
    'blocked for ' + CONFIG.LOCK_MINUTES + ' minutes.' };
  if (same_(code, edit)) return { ok: true, level: 'edit' };
  if (same_(code, read)) return { ok: true, level: 'read' };
  cache.put('fails', String(fails + 1), CONFIG.LOCK_MINUTES * 60);
  return { ok: false, error: 'Wrong password.' };
}

/** Called by the page when the user enters a password. */
function checkCode(code) { return access_(code); }

const REQUIRED = ['ID', 'Section', 'Parameter', 'Value', 'Type', 'Options', 'Access', 'Comment',
                  'Last_modified'];
const ACCESS = ['editable', 'read-only', 'hidden'];
const REV = {
  labels: { SQN_REL_start: 'Relevance start', SQN_REL_end: 'Relevance end',
            SQN_INC_start: 'Inclusion start', SQN_INC_end: 'Inclusion end',
            SQN_DATA_start: 'Data extraction start', SQN_DATA_end: 'Data extraction end',
            Type: 'Access' },
  pairs: [['SQN_REL_start', 'SQN_REL_end'], ['SQN_INC_start', 'SQN_INC_end'],
          ['SQN_DATA_start', 'SQN_DATA_end']],
  choices: { Team: ['A', 'B', 'Coordination'], Role: ['Reviewer', 'Coordinator'],
             Type: ['shown', 'hidden'] }
};

// ------------------------------------------------------------------ page
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SR parameters')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);   // embeddable in Google Sites
}

function stamp_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyyMMdd_HHmm');
}

// ------------------------------------------------------------------ parameters
function book_() { return SpreadsheetApp.openById(CONFIG.SHEET_ID); }

function paramSheet_() {
  const sh = book_().getSheetByName(CONFIG.PARAM_SHEET);
  if (!sh) throw new Error('Sheet "' + CONFIG.PARAM_SHEET + '" not found in the Google Sheet.');
  return sh;
}

function headerMap_(header) {
  const pos = {};
  header.forEach(function (h, i) { h = String(h).trim(); if (h) pos[h] = i; });
  const missing = REQUIRED.filter(function (c) { return !(c in pos); });
  if (missing.length) throw new Error('Sheet OSSYRIS lacks column(s): ' + missing.join(', '));
  return pos;
}

function readParams_() {
  const rng = paramSheet_().getDataRange();
  const vals = rng.getDisplayValues();          // as shown in the sheet (formula results)
  const forms = rng.getFormulas();
  const pos = headerMap_(vals[0]);
  const params = [];
  for (let r = 1; r < vals.length; r++) {
    const v = vals[r];
    if (!String(v[pos.ID]).trim()) continue;
    let access = String(v[pos.Access]).trim().toLowerCase();
    if (ACCESS.indexOf(access) < 0) access = 'editable';
    params.push({
      id: String(v[pos.ID]).trim(), section: v[pos.Section], parameter: v[pos.Parameter],
      value: v[pos.Value], type: String(v[pos.Type] || 'text').trim(), options: v[pos.Options],
      access: access, comment: v[pos.Comment], lastModified: v[pos.Last_modified],
      formula: forms[r][pos.Value] || ''
    });
  }
  return params;
}

/** Everything the page needs. Without a valid code the reviewers' emails are masked. */
function getData(code) {
  const csv = DriveApp.getFileById(CONFIG.CSV_ID);
  const auth = access_(code);
  if (!auth.ok) return auth;                               // no data without a password
  const canEdit = auth.level === 'edit';
  const reviewers = readReviewers_();
  if (!canEdit && !CONFIG.SHOW_EMAILS_TO_READERS)
    reviewers.rows.forEach(function (r) { if (r.Email) r.Email = '•••'; });
  return {
    params: readParams_(),
    reviewers: reviewers,
    sheetName: book_().getName(),
    csvName: csv.getName(),
    ok: true,
    canEdit: canEdit
  };
}

/**
 * changes: [{id, base, value}] (base = value shown when the user started editing).
 * Refuses everything if a value was changed by someone else meanwhile.
 */
function saveParams(changes, code) {
  const auth = access_(code);
  if (!auth.ok) return auth;
  if (auth.level !== 'edit') return { ok: false, error: 'Saving needs the editing password.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = paramSheet_();
    const rng = sh.getDataRange();
    const vals = rng.getDisplayValues();
    const forms = rng.getFormulas();
    const pos = headerMap_(vals[0]);
    const rowOf = {};
    for (let r = 1; r < vals.length; r++) rowOf[String(vals[r][pos.ID]).trim()] = r;
    const conflicts = [], problems = [];
    changes.forEach(function (c) {
      const r = rowOf[c.id];
      if (r === undefined) { conflicts.push(c.id + ' (no longer exists)'); return; }
      const now = vals[r][pos.Value];
      const access = String(vals[r][pos.Access]).trim().toLowerCase();
      if (access !== 'editable' && access !== '' || forms[r][pos.Value]) problems.push(c.id + ' is not editable');
      if (now !== c.base && now !== c.value) conflicts.push(c.id);
      if (String(vals[r][pos.Type]).trim() === 'number' && String(c.value).trim() !== '' &&
          isNaN(Number(String(c.value).replace(',', '.')))) problems.push(c.id + ': not a number');
    });
    if (conflicts.length) return { ok: false, error: 'Changed by someone else meanwhile: ' +
      conflicts.join(', ') + '. Nothing was saved; reload to see the current values.' };
    if (problems.length) return { ok: false, error: problems.join('; ') + '. Nothing was saved.' };

    const ts = stamp_();
    changes.forEach(function (c) {
      const row = rowOf[c.id] + 1;
      const cell = sh.getRange(row, pos.Value + 1);
      const isNum = String(vals[rowOf[c.id]][pos.Type]).trim() === 'number' && String(c.value).trim() !== '';
      if (isNum) cell.setNumberFormat('General').setValue(Number(String(c.value).replace(',', '.')));
      else cell.setNumberFormat('@').setValue(String(c.value));
      sh.getRange(row, pos.Last_modified + 1).setNumberFormat('@').setValue(ts);
    });
    SpreadsheetApp.flush();
    return { ok: true, message: 'Saved ' + changes.length + ' change(s).', data: getData(code) };
  } finally {
    lock.releaseLock();
  }
}

// ------------------------------------------------------------------ reviewers (CSV)
function readReviewers_() {
  const text = DriveApp.getFileById(CONFIG.CSV_ID).getBlob().getDataAsString('UTF-8')
    .replace(/^﻿/, '');
  const rows = Utilities.parseCsv(text);
  const fileCols = (rows[0] || []).map(function (c) { return String(c).trim(); });
  const cols = fileCols.slice();
  if (cols.indexOf('Email') < 0) {                         // Email added after Name
    const i = cols.indexOf('Name');
    cols.splice(i >= 0 ? i + 1 : cols.length, 0, 'Email');
  }
  const recs = rows.slice(1)
    .filter(function (r) { return r.some(function (x) { return String(x).trim() !== ''; }); })
    .map(function (r) {
      const o = {};
      cols.forEach(function (c) {
        const i = fileCols.indexOf(c);
        o[c] = i >= 0 && r[i] !== undefined ? String(r[i]).trim() : '';
      });
      return o;
    });
  const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text));
  return { cols: cols, rows: recs, hash: hash, labels: REV.labels, choices: REV.choices };
}

function checkReviewers_(rows) {
  const problems = [], seen = {};
  rows.forEach(function (r, i) {
    const who = r.User || r.Name || ('row ' + (i + 1));
    if (!r.User) problems.push('row ' + (i + 1) + ': User missing');
    else if (seen[r.User]) problems.push('User repeated: ' + r.User);
    seen[r.User] = true;
    Object.keys(REV.choices).forEach(function (c) {
      if (r[c] && REV.choices[c].indexOf(r[c]) < 0)
        problems.push(who + ': ' + (REV.labels[c] || c) + ' must be ' + REV.choices[c].join(' / '));
    });
    if (r.Email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(r.Email)) problems.push(who + ': invalid email');
    REV.pairs.forEach(function (p) {
      const a = String(r[p[0]] || '').trim(), b = String(r[p[1]] || '').trim();
      [[p[0], a], [p[1], b]].forEach(function (x) {
        if (x[1] && !/^\d+$/.test(x[1])) problems.push(who + ': ' + REV.labels[x[0]] + ' must be a whole number');
      });
      if (/^\d+$/.test(a) && /^\d+$/.test(b) && Number(a) > Number(b))
        problems.push(who + ': ' + REV.labels[p[0]] + ' is after ' + REV.labels[p[1]]);
    });
  });
  return problems;
}

function csvCell_(v) {
  v = v === undefined || v === null ? '' : String(v);
  return /[",\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
}

/** rows: all reviewers (hidden ones included), cols: column order, hash: version read. */
function saveReviewers(rows, cols, hash, code) {
  const auth = access_(code);
  if (!auth.ok) return auth;
  if (auth.level !== 'edit') return { ok: false, error: 'Saving needs the editing password.' };
  if (rows.some(function (r) { return r.Email === '•••'; }))
    return { ok: false, error: 'Log out and in again with the editing password, then edit again.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const current = readReviewers_();
    if (current.hash !== hash) return { ok: false, error: 'The reviewers file was changed ' +
      'elsewhere meanwhile. Nothing was saved; reload to see the current list.' };
    const problems = checkReviewers_(rows);
    if (problems.length) return { ok: false, error: 'Reviewers not saved: ' + problems.join('; ') };

    const file = DriveApp.getFileById(CONFIG.CSV_ID);
    const parents = file.getParents();
    const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
    const found = parent.getFoldersByName(CONFIG.BACKUP_FOLDER);
    const backups = found.hasNext() ? found.next() : parent.createFolder(CONFIG.BACKUP_FOLDER);
    file.makeCopy(file.getName().replace(/\.csv$/i, '') + '_' + stamp_() + '.csv', backups);

    const lines = [cols].concat(rows.map(function (r) { return cols.map(function (c) { return r[c]; }); }));
    file.setContent(lines.map(function (l) { return l.map(csvCell_).join(','); }).join('\r\n') + '\r\n');
    return { ok: true, message: 'Saved ' + rows.filter(function (r) { return r.Type !== 'hidden'; }).length +
      ' reviewer(s).', reviewers: readReviewers_() };
  } finally {
    lock.releaseLock();
  }
}
