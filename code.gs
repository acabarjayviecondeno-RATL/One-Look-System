/**
 * PHOTO CHECK (FREE) - ONE LOOK TARKIE
 * Uses the Google Gemini API (free tier) to check the photo links in V-Y.
 * Remarks are written to AE-AH:
 *   OK | WRONG: <reason> | REVIEW (unsure): <reason> | NO PHOTO | NOT CHECKED: <reason>
 *
 * SETUP: Extensions > Apps Script > paste this as Code.gs, add an HTML file named "Dashboard" > Save > refresh the sheet.
 *   Menu "Photo Check": Open Dashboard -> tab "API Monitor" -> paste 3 keys -> Save -> Test 3 APIs -> Start
 *
 * 3 API KEYS IN PARALLEL: each key checks a different row at the same time.
 *   Gemini limits are PER PROJECT, not per key. Create each key in a DIFFERENT Google project to get 3x quota.
 *
 * One request per ROW (all photos of the row together) to save free quota.
 * Rows whose AE-AH already have values are skipped, so it is safe to re-run.
 * Start / Resume turns on AUTO mode: it runs by itself every 5 minutes (even with the sheet closed)
 * and processes any row with empty AE-AH, including rows you add later. Use Stop to turn it off.
 * NOTE: S3 links expire after 24 hours. Re-export from Tarkie if expired.
 *
 * DRIVE AUTO-SYNC (new): drop the Tarkie export (.xlsx / .csv) into the Google Drive folder (DRIVE_FOLDER_ID).
 * Every 5 minutes the script reads new files and appends rows to the Submissions sheet (A:AD).
 * A row is added ONLY if its Submission ID (col A) is not in the sheet yet, so duplicates are impossible
 * (re-uploading the same file, overlapping date ranges, or the same ID twice in one file are all skipped).
 * Photo Check then picks the new rows up automatically.
 * EXTRA SETUP (one time): Extensions > Apps Script > Services (+) > "Drive API" (v3) > Add.
 */

var SHEET_NAME = 'Submissions';
var FIRST_ROW = 4;
var SRC_FIRST_COL = 22;      // V (V:Y)
var DST_FIRST_COL = 31;      // AE (AE:AH)
var MODEL = 'gemini-3.1-flash-lite';   // if 404, try another model ID from aistudio.google.com
var SECONDS_BETWEEN_CALLS = 4.5;  // per key (about 13 requests per minute each)
var MAX_KEYS = 3;

// --- Drive auto-sync settings ---
var DRIVE_FOLDER_ID = '1ujkYUrmhPMBysdDkMIjJRsO1FmXWPi-o';   // "ONE LOOK" folder
var SYNC_COLS = 30;          // A:AD = the 30 columns of the Tarkie export
var KEY_COL = 1;             // A = Submission ID (unique key)
var TIME_BUDGET_MS = 3 * 60 * 1000;   // leaves the sheet about 2 minutes of rest in every 5
var WRITE_EVERY_MS = 60 * 1000;       // write results to the sheet in bulk, not row by row
var DAILY_EVERY_MS = 60 * 60 * 1000;  // rebuild Non-Compliance at most once an hour

var FIELDS = [
  { key: 'whole_body', title: 'WHOLE BODY',
    rule: 'One person standing, FULL body clearly visible from head to feet (shoes included). ' +
          'WRONG if it is only half-body/close-up, head or feet are cut off, no person, or it is a screenshot/other object.' },
  { key: 'shoes', title: 'SHOES',
    rule: 'BLACK ADIDAS SAMBA shoes. Samba look: black upper, white 3-stripes on the side, Adidas logo/trefoil, ' +
          'low-profile with gum/tan sole. WRONG if another brand/model (Nike, Stan Smith, Superstar, Gazelle, Campus, etc.), ' +
          'another color, slippers/other footwear, or no shoes visible.' },
  { key: 'selfie', title: 'SELFIE',
    rule: 'Selfie of one person with the face clearly visible. ' +
          'WRONG if no face, face covered, too blurry/dark, or not a selfie.' },
  { key: 'fingernails', title: 'FINGERNAILS (RIGHT AND LEFT)',
    rule: 'Fingernails must be CLEAN and NEAT (trimmed/short, no dirt under the nails, not damaged). ' +
          'Nails must be visible. Usually 2 photos (right and left): WRONG if any photo shows dirty, long or untidy nails, ' +
          'dirt under the nails, or if the photo is not of nails.' }
];

/* ---------------- MENU ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Photo Check')
    .addItem('Open Dashboard', 'openDashboard')
    .addSeparator()
    .addItem('1. Set API Keys (3)', 'setApiKey')
    .addItem('2. Test (3 rows)', 'testThree')
    .addItem('3. Start / Resume', 'startAuto')
    .addItem('Retry "NOT CHECKED" rows', 'retryFailed')
    .addItem('Clear ALL remarks (AE-AH)', 'clearAll')
    .addItem('Speed up sheet (run once)', 'speedUp')
    .addItem('Update ACH% (AI-AK)', 'addAch')
    .addItem('Create / Refresh Summary sheet', 'createSummary')
    .addItem('Create / Refresh Daily Non-Compliance', 'createDailyNonCompliance')
    .addItem('Diagnose API (why limit?)', 'diagnose')
    .addItem('Sync Drive folder now', 'syncDriveNow')
    .addItem('Re-scan ALL Drive files (safe, no duplicates)', 'resetSyncHistory')
    .addItem('Stop', 'stopAll')
    .addItem('Status', 'showStatus')
    .addItem('Export to Excel', 'openExportDialog')
    .addToUi();
}

function setApiKey() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Gemini API Keys', 'Paste up to 3 keys, separated by comma or space:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var keys = r.getResponseText().split(/[\s,;]+/).filter(String);
  if (!keys.length) return;
  storeKeys_(keys.slice(0, MAX_KEYS));
  ui.alert(Math.min(keys.length, MAX_KEYS) + ' API key(s) saved.');
}

/**
 * AI = ACH%, AJ = BRANDSHOP, AK = BRANDSHOP TYPE, written as plain VALUES.
 * Whole-column ARRAYFORMULAs recalculated on every write and made the sheet slow.
 */
function fillCalc_() {
  var s = getSheet_();
  var rowsMax = s.getMaxRows() - FIRST_ROW + 1;
  var data = s.getRange(FIRST_ROW, 1, rowsMax, DST_FIRST_COL + 3).getValues();   // A:AH
  var n = data.length;
  while (n && String(data[n - 1][KEY_COL - 1]).trim() === '') n--;

  var out = data.slice(0, n).map(function (r) {
    if (String(r[KEY_COL - 1]).trim() === '') return ['', '', ''];
    var res = r.slice(DST_FIRST_COL - 1, DST_FIRST_COL + 3);                     // AE:AH
    var ach = res[0] === '' ? '' : res.filter(function (x) { return x === 'OK'; }).length / 4;
    var u = String(r[7]).trim().toUpperCase();                                   // H = Location
    var type = /^SES([^A-Z0-9]|$)/.test(u) ? 'SES' : /^SPS([^A-Z0-9]|$)/.test(u) ? 'SPS' : /_SEK_/.test(u) ? 'SEK' : '';
    return [ach, type ? 'YES' : 'NO', type];
  });

  var col = DST_FIRST_COL + 4;                                                   // AI
  var all = s.getRange(FIRST_ROW, col, rowsMax, 3);
  var old = all.getValues();
  var blank = old.slice(n).every(function (r) { return r.join('') === ''; });
  if (!s.getRange(FIRST_ROW, col).getFormula() && !s.getRange(FIRST_ROW, col + 1).getFormula() &&
      blank && JSON.stringify(old.slice(0, n)) === JSON.stringify(out)) return;   // nothing changed

  all.clearContent();                                                            // also removes the old formulas
  if (!s.getRange(3, col + 1).getValue()) s.getRange(3, col + 1, 1, 2).setValues([['BRANDSHOP', 'BRANDSHOP TYPE']]);
  if (n) {
    s.getRange(FIRST_ROW, col, n, 3).setValues(out);
    s.getRange(FIRST_ROW, col, n, 1).setNumberFormat('0%');
  }
  SpreadsheetApp.flush();
}

/** run once from the menu: removes the heavy formulas */
function speedUp() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { SpreadsheetApp.getActive().toast('A check is running. Try again in a few minutes.'); return; }
  try {
    fillCalc_();
    refreshSummary_();
    var s = getSheet_();
    s.getRange(FIRST_ROW, SRC_FIRST_COL, s.getMaxRows() - FIRST_ROW + 1, 4)
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);                        // long photo links
  } finally { lock.releaseLock(); }
  SpreadsheetApp.getUi().alert('Done. Reload the sheet.');
}

function refreshSummary_() {
  try {
    if (SpreadsheetApp.getActive().getSheetByName('Summary')) createSummary(true);
  } catch (e) {
    Logger.log('Summary: ' + e.message);
  }
}

function addAch() {
  fillCalc_();
  SpreadsheetApp.getUi().alert('ACH% updated in column AI.');
}

/** One tiny request per key to see what Google answers (no photos) */
function diagnose() {
  SpreadsheetApp.getUi().alert('Model: ' + MODEL + '\n\n' + testApiKeys().keys.map(function (k) {
    return k.label + ' (' + k.masked + '): ' + (k.ok ? 'WORKING' : 'NOT WORKING') + '\n' + k.msg;
  }).join('\n\n'));
}

function testThree() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) { SpreadsheetApp.getActive().toast('A check is already running.', 'Photo Check', 8); return; }
  try {
    var r = runBatches_(3);
    SpreadsheetApp.getActive().toast(r.msg, 'Photo Check', 10);
  } finally { lock.releaseLock(); }
}

/** clears AE-AH of rows that failed (English or the old Tagalog wording) so they get re-checked */
function retryFailed() {
  var s = getSheet_();
  var n = s.getLastRow() - FIRST_ROW + 1;
  var rng = s.getRange(FIRST_ROW, DST_FIRST_COL, n, 4);
  var v = rng.getValues(), cnt = 0;
  for (var i = 0; i < n; i++) {
    var t = v[i].join('|');
    if (t.indexOf('NOT CHECKED') >= 0 || t.indexOf('HINDI NA-CHECK') >= 0) { v[i] = ['', '', '', '']; cnt++; }
  }
  rng.setValues(v);
  fillCalc_();
  SpreadsheetApp.getUi().alert(cnt + ' rows cleared. Click "3. Start / Resume".');
}

function clearAll() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('Clear ALL remarks in AE-AH?', 'Everything will be re-checked from the start.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var s = getSheet_();
  var n = s.getLastRow() - FIRST_ROW + 1;
  s.getRange(FIRST_ROW, DST_FIRST_COL, n, 4).clearContent();
  fillCalc_();
}

/** installs a permanent trigger: every 5 minutes it checks for rows with empty AE-AH and processes them */
function startAuto() {
  installTriggers_();
  SpreadsheetApp.getActive().toast('Auto mode ON. Drive sync + photo check run every 5 minutes. You can close the sheet.', 'Photo Check', 15);
  syncDrive();
  runCheck();
}

function installTriggers_() {
  stopAuto();
  PropertiesService.getScriptProperties().deleteProperty('PAUSE_UNTIL');
  clearCooldowns_();
  ScriptApp.newTrigger('runCheck').timeBased().everyMinutes(5).create();
  startSync_();
}

function stopAuto() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runCheck') ScriptApp.deleteTrigger(t);
  });
}

function stopAll() { stopAuto(); stopSync_(); SpreadsheetApp.getActive().toast('Photo check + Drive sync are OFF.', 'Photo Check', 8); }

function showStatus() {
  var s = getSheet_();
  var n = s.getLastRow() - FIRST_ROW + 1;
  var d = s.getRange(FIRST_ROW, DST_FIRST_COL, n, 1).getValues().filter(function (x) { return x[0] !== ''; }).length;
  var props = PropertiesService.getScriptProperties();
  var until = parseInt(props.getProperty('PAUSE_UNTIL') || '0', 10);
  var auto = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'runCheck'; });
  SpreadsheetApp.getUi().alert(
    'Done: ' + d + ' / ' + n + ' rows\n' +
    'Auto mode: ' + (auto ? 'ON' : 'OFF') + '\n' +
    (Date.now() < until ? 'PAUSED (free limit) until ' + Utilities.formatDate(new Date(until), 'Asia/Manila', 'HH:mm') + ' Manila\n' : '') +
    'Drive sync: ' + (ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'syncDrive'; }) ? 'ON' : 'OFF') + '\n' +
    'Last sync: ' + (props.getProperty('SYNC_MSG') || '-') + '\n' +
    'Last run: ' + (props.getProperty('LAST_MSG') || '-'));
}

/* ---------------- MAIN ---------------- */
function runCheck() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;            // another run is still going
  try {
    fillCalc_();                              // picks up manual edits in AE-AH
    var props = PropertiesService.getScriptProperties();
    var until = parseInt(props.getProperty('PAUSE_UNTIL') || '0', 10);
    if (Date.now() < until) return;           // paused because the free quota was reached
    var r = runBatches_(Infinity);
    props.setProperty('LAST_MSG', Utilities.formatDate(new Date(), 'Asia/Manila', 'MMM d HH:mm') + ' (Manila) - ' + r.status + ': ' + r.msg);
    if (r.status === 'quota') {
      props.setProperty('PAUSE_UNTIL', String(r.retryAt || Date.now() + 60 * 60 * 1000));
      try { SpreadsheetApp.getActive().toast(r.msg, 'Photo Check PAUSED', 30); } catch (e) {}
    }
    if (r.status === 'error') {
      stopAuto();                              // e.g. wrong key / wrong model: stop and report
      try { SpreadsheetApp.getActive().toast(r.msg, 'Photo Check STOPPED', 60); } catch (e) {}
    }
    if (Date.now() - parseInt(props.getProperty('DAILY_AT') || '0', 10) >= DAILY_EVERY_MS) {
      refreshDailyNonCompliance_();
      refreshSummary_();
      props.setProperty('DAILY_AT', String(Date.now()));
    }
    Logger.log(r.msg);
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- API KEYS ---------------- */
function getKeys_() {
  var p = PropertiesService.getScriptProperties();
  var list = [];
  try { list = JSON.parse(p.getProperty('GEMINI_API_KEYS') || '[]'); } catch (e) {}
  if (!list.length && p.getProperty('GEMINI_API_KEY')) list = [p.getProperty('GEMINI_API_KEY')];  // old single key
  return list.slice(0, MAX_KEYS);
}

function storeKeys_(keys) {
  var p = PropertiesService.getScriptProperties();
  p.setProperty('GEMINI_API_KEYS', JSON.stringify(keys));
  p.deleteProperty('GEMINI_API_KEY');
  p.deleteProperty('KEY_STATS');
  p.deleteProperty('PAUSE_UNTIL');
}

/** Gemini daily quotas reset at midnight Pacific time */
function quotaDay_() { return Utilities.formatDate(new Date(), 'America/Los_Angeles', 'yyyy-MM-dd'); }

function loadStats_(n) {
  var st = [];
  try { st = JSON.parse(PropertiesService.getScriptProperties().getProperty('KEY_STATS') || '[]'); } catch (e) {}
  var day = quotaDay_();
  for (var i = 0; i < n; i++) {
    if (!st[i]) st[i] = { day: day, done: 0, errors: 0, state: 'NOT TESTED', msg: '', at: 0, until: 0 };
    if (st[i].day !== day) { st[i].day = day; st[i].done = 0; st[i].errors = 0; }
  }
  return st.slice(0, n);
}

function saveStats_(st) { PropertiesService.getScriptProperties().setProperty('KEY_STATS', JSON.stringify(st)); }

function clearCooldowns_() {
  var st = loadStats_(getKeys_().length);
  st.forEach(function (s) { s.until = 0; });
  saveStats_(st);
}

function setState_(s, state, msg) { s.state = state; s.msg = String(msg || '').substring(0, 250); s.at = Date.now(); }

/* ---------------- PARALLEL ENGINE ---------------- */
function geminiRequest_(parts, key) {
  return {
    url: 'https://generativelanguage.googleapis.com/v1beta/models/' + MODEL + ':generateContent',
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ parts: parts }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0 } })
  };
}

/** returns {status:'done'|'more'|'quota'|'error', msg, retryAt} */
function runBatches_(maxRows) {
  try { return checkRows_(maxRows); }
  finally { flushRows_(); fillCalc_(); }    // never leave finished rows unwritten
}

function checkRows_(maxRows) {
  var start = Date.now();
  var keys = getKeys_();
  if (!keys.length) throw new Error('No API key. Photo Check > 1. Set API Keys');

  var sheet = getSheet_();
  var n = sheet.getLastRow() - FIRST_ROW + 1;
  if (n < 1) return { status: 'done', msg: 'No rows.' };
  var src = sheet.getRange(FIRST_ROW, SRC_FIRST_COL, n, 4).getValues();
  var dst = sheet.getRange(FIRST_ROW, DST_FIRST_COL, n, 4).getValues();
  var ids = sheet.getRange(FIRST_ROW, KEY_COL, n, 1).getValues();

  var queue = [];
  for (var i = 0; i < n && queue.length < maxRows; i++) {
    if (dst[i].join('') === '' && String(ids[i][0]).trim() !== '') queue.push(i);
  }

  var stats = loadStats_(keys.length);
  var dead = {}, lastCall = [], tries = {}, done = 0, netFails = 0;

  while (queue.length) {
    if (Date.now() - start > TIME_BUDGET_MS) return { status: 'more', msg: 'Done this run: ' + done + ' rows.' };

    var alive = keys.map(function (k, x) { return x; }).filter(function (x) { return !dead[x]; });
    if (!alive.length) return { status: 'error', msg: 'No working API key. ' + stats.map(function (s, x) { return 'API ' + (x + 1) + ': ' + s.msg; }).join(' | ') };
    var ready = alive.filter(function (x) { return (stats[x].until || 0) <= Date.now(); });
    if (!ready.length) {
      var next = Math.min.apply(null, alive.map(function (x) { return stats[x].until; }));
      if (next - Date.now() > 60000) {
        return { status: 'quota', retryAt: next, msg: 'All API keys reached the free limit. Done this run: ' + done +
          ' rows. Retry at ' + Utilities.formatDate(new Date(next), 'Asia/Manila', 'HH:mm') + ' Manila.' };
      }
      Utilities.sleep(Math.max(1000, next - Date.now()));
      continue;
    }

    // one row per ready key; keep each key under its per-minute limit
    var wait = Math.max.apply(null, ready.map(function (x) { return SECONDS_BETWEEN_CALLS * 1000 - (Date.now() - (lastCall[x] || 0)); }));
    if (wait > 0) Utilities.sleep(wait);

    var jobs = [];
    ready.forEach(function (x) { if (queue.length) jobs.push({ k: x, i: queue.shift() }); });
    prepareJobs_(jobs, src);

    var send = [];
    jobs.forEach(function (j) {
      if (j.out) { writeRow_(sheet, j.i, j.out); done++; return; }
      send.push(j);
    });
    if (!send.length) continue;

    var responses;
    try {
      send.forEach(function (j) { lastCall[j.k] = Date.now(); });
      responses = UrlFetchApp.fetchAll(send.map(function (j) { return geminiRequest_(j.parts, keys[j.k]); }));
    } catch (e) {
      send.forEach(function (j) { queue.push(j.i); setState_(stats[j.k], 'BUSY', e.message); stats[j.k].errors++; });
      saveStats_(stats);
      if (++netFails >= 3) return { status: 'more', msg: 'Network problem: ' + e.message };
      Utilities.sleep(5000);
      continue;
    }

    for (var r = 0; r < send.length; r++) {
      var j = send[r], s = stats[j.k], code = responses[r].getResponseCode(), text = responses[r].getContentText();
      if (code === 200) {
        writeRow_(sheet, j.i, remarks_(j, parseAi_(text)));
        done++; s.done++; s.until = 0;
        setState_(s, 'WORKING', 'Last row checked: ' + (FIRST_ROW + j.i));
        continue;
      }
      s.errors++;
      var why = apiMessage_(text);
      if (code === 429) {
        var m = text.match(/"retryDelay":\s*"(\d+)/);
        var secs = m ? parseInt(m[1], 10) : 30;
        if (/PerDay|per day/i.test(text) || secs > 60) secs = 60 * 60;
        s.until = Date.now() + (secs + 2) * 1000;
        setState_(s, 'LIMIT', why);
        queue.unshift(j.i);                                  // another key will take this row
      } else if (code === 401 || code === 403 || /API[ _]key/i.test(why)) {
        dead[j.k] = true;
        setState_(s, 'INVALID KEY', 'HTTP ' + code + ': ' + why);
        queue.unshift(j.i);
      } else if (code === 404) {
        setState_(s, 'ERROR', why);
        saveStats_(stats);
        return { status: 'error', msg: 'Model not found: ' + MODEL + '. ' + why };
      } else if (code === 400) {                             // problem with this row's photos, not the key
        writeRow_(sheet, j.i, remarks_(j, { _err: 'API 400: ' + why.substring(0, 80) }));
        done++;
      } else {
        s.until = Date.now() + 10000;
        setState_(s, 'BUSY', 'HTTP ' + code + ': ' + why);
        tries[j.i] = (tries[j.i] || 0) + 1;
        if (tries[j.i] < 3) queue.push(j.i);                 // else leave blank for the next run
      }
    }
    saveStats_(stats);
    if (Date.now() - lastWrite_ >= WRITE_EVERY_MS) flushRows_();
  }
  saveStats_(stats);
  return { status: 'done',
           msg: maxRows === Infinity ? 'ALL ROWS DONE!' : 'Test done: ' + done + ' rows. Check AE-AH.' };
}

var pending_ = [], pendingSheet_ = null, lastWrite_ = Date.now();

function writeRow_(sheet, i, out) { pendingSheet_ = sheet; pending_.push({ i: i, out: out }); }

/** writes the waiting rows, one setValues per block of neighbouring rows */
function flushRows_() {
  lastWrite_ = Date.now();
  if (!pending_.length) return;
  pending_.sort(function (a, b) { return a.i - b.i; });
  var from = 0;
  for (var x = 1; x <= pending_.length; x++) {
    if (x < pending_.length && pending_[x].i === pending_[x - 1].i + 1) continue;
    var block = pending_.slice(from, x).map(function (p) { return p.out; });
    pendingSheet_.getRange(FIRST_ROW + pending_[from].i, DST_FIRST_COL, block.length, 4).setValues(block);
    from = x;
  }
  pending_ = [];
  SpreadsheetApp.flush();
}

/** downloads the photos of all jobs at once, then sets job.parts (needs AI) or job.out (nothing to send) */
function prepareJobs_(jobs, src) {
  var flat = [];
  jobs.forEach(function (j) {
    j.urls = FIELDS.map(function (f, c) { return String(src[j.i][c] || '').match(/https?:\/\/[^\s,]+/g) || []; });
    j.fail = {};
    j.urls.forEach(function (us, c) { us.forEach(function (u) { flat.push({ j: j, c: c, url: u }); }); });
  });
  var req = function (it) { return { url: it.url, muteHttpExceptions: true }; };
  var dl = [];
  if (flat.length) {
    try { dl = UrlFetchApp.fetchAll(flat.map(req)); }
    catch (e) {                                              // one bad link must not stop the others
      dl = flat.map(function (it) { try { return UrlFetchApp.fetchAll([req(it)])[0]; } catch (e2) { return null; } });
    }
  }
  jobs.forEach(function (j) {
    var parts = [{ text:
      'You are a QA checker for photo submissions from merchandisers. Below are photos labeled per field. ' +
      'Check each field against its requirement.' }];
    var asked = [];
    FIELDS.forEach(function (f, c) {
      var chunk = [];
      flat.forEach(function (it, k) {
        if (it.j !== j || it.c !== c) return;
        var resp = dl[k];
        if (!resp || resp.getResponseCode() !== 200) {
          j.fail[c] = 'Cannot download photo' + (resp ? ' (HTTP ' + resp.getResponseCode() + ')' : '') + ' - file missing or link expired';
          return;
        }
        var mt = (resp.getHeaders()['Content-Type'] || 'image/webp').split(';')[0];
        if (['image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif'].indexOf(mt) < 0) mt = 'image/webp';
        chunk.push({ inline_data: { mime_type: mt, data: Utilities.base64Encode(resp.getContent()) } });
      });
      if (chunk.length && !j.fail[c]) {
        parts.push({ text: '\n=== FIELD "' + f.key + '" (' + f.title + ') - ' + chunk.length + ' photo(s). Requirement: ' + f.rule });
        parts = parts.concat(chunk);
        asked.push('"' + f.key + '"');
      }
    });
    if (!asked.length) { j.out = remarks_(j, {}); return; }
    parts.push({ text:
      '\nReply with ONLY a JSON object with these keys: ' + asked.join(', ') +
      '. Each value: {"ok": true/false, "reason": "short reason in English, max 15 words", "unsure": true/false}. ' +
      'ok=true only if ALL photos of that field pass. unsure=true if you are not sure (blurry, odd angle).' });
    j.parts = parts;
  });
}

function remarks_(j, ai) {
  return FIELDS.map(function (f, c) {
    if (!j.urls[c].length) return 'NO PHOTO';
    if (j.fail[c]) return 'NOT CHECKED: ' + j.fail[c];
    if (ai._err) return 'NOT CHECKED: ' + ai._err;
    var d = ai[f.key];
    if (!d) return 'NOT CHECKED: AI returned no answer for this field';
    if (!d.ok) return 'WRONG: ' + String(d.reason || '').substring(0, 120);
    if (d.unsure) return 'REVIEW (unsure): ' + String(d.reason || '').substring(0, 120);
    return 'OK';
  });
}

function parseAi_(text) {
  try {
    var body = JSON.parse(text);
    if (body.promptFeedback && body.promptFeedback.blockReason) return { _err: 'Blocked by Google (' + body.promptFeedback.blockReason + ') - check manually' };
    var cand = body.candidates && body.candidates[0];
    if (!cand || !cand.content || !cand.content.parts) return { _err: 'Empty AI response (' + (cand && cand.finishReason || 'empty') + ') - check manually' };
    var txt = cand.content.parts.map(function (p) { return p.text || ''; }).join('').replace(/```json|```/g, '').trim();
    var j;
    try { j = JSON.parse(txt); } catch (e) { j = JSON.parse(txt.match(/\{[\s\S]*\}/)[0]); }
    if (Array.isArray(j)) j = j[0];
    return j || { _err: 'Empty AI response' };
  } catch (e) {
    return { _err: 'Unreadable AI response - check manually' };
  }
}

function apiMessage_(text) {
  try { return String(JSON.parse(text).error.message); } catch (e) { return String(text).substring(0, 200); }
}

function getSheet_() {
  var s = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!s) throw new Error('Sheet "' + SHEET_NAME + '" not found');
  return s;
}


/* ---------------- SUMMARY SHEET ---------------- */
/** Creates (or rebuilds) a "Summary" sheet, then keeps VALUES only. Auto check rebuilds it at most once an hour. */
function createSummary(quiet) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Summary');
  if (sh) { sh.clear(); sh.getBandings().forEach(function (b) { b.remove(); }); }
  else sh = ss.insertSheet('Summary');
  var S = "'" + SHEET_NAME + "'!";
  var dark = '#000000', white = '#ffffff';
  fillCalc_();
  var BS = S + 'AJ4:AJ';                                         // brandshop flag column (YES / NO)
  var NP = '"NO PHOTO"';
  var flag = function (c) { return '--(' + S + c + '4:' + c + '=' + NP + ')'; };
  var anyNp = '((' + S + 'AE4:AE=' + NP + ')+(' + S + 'AF4:AF=' + NP + ')+(' + S + 'AG4:AG=' + NP + ')+(' + S + 'AH4:AH=' + NP + '))';

  // Title
  sh.getRange('A1').setValue('PHOTO VALIDATION SUMMARY').setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setValue('Brandshop stores only (Location starts with SES / SPS or contains _SEK_)').setFontStyle('italic');

  // Overall
  sh.getRange('A3:B3').setValues([['OVERALL', '']]).setBackground(dark).setFontColor(white).setFontWeight('bold');
  sh.getRange('A4:A9').setValues([
    ['Total submissions (rows)'], ['Rows checked'], ['Rows pending'],
    ['Average ACH% (checked rows)'], ['Rows with 100% ACH (4/4 OK)'], ['Rows with 0% ACH']]);
  sh.getRange('B4:B9').setFormulas([
    ['=COUNTIFS(' + S + 'A4:A,"<>",' + BS + ',"YES")'],
    ['=COUNTIFS(' + S + 'AE4:AE,"<>",' + BS + ',"YES")'],
    ['=B4-B5'],
    ['=IFERROR(AVERAGEIFS(' + S + 'AI4:AI,' + BS + ',"YES"),0)'],
    ['=COUNTIFS(' + S + 'AI4:AI,1,' + BS + ',"YES")'],
    ['=COUNTIFS(' + S + 'AI4:AI,0,' + BS + ',"YES")']
  ]);
  sh.getRange('B7').setNumberFormat('0.0%');

  // Per field
  var hdr = ['FIELD', 'OK', 'WRONG', 'REVIEW (unsure)', 'NO PHOTO', 'NOT CHECKED', 'TOTAL', 'OK %'];
  sh.getRange('A11:H11').setValues([hdr]).setBackground(dark).setFontColor(white).setFontWeight('bold');
  var cols = ['AE', 'AF', 'AG', 'AH'], names = ['Whole Body', 'Shoes (Black Adidas Samba)', 'Selfie', 'Fingernails (Right and Left)'];
  var rows = cols.map(function (c, i) {
    var r = 12 + i, rng = S + c + '4:' + c;
    return [
      '=COUNTIFS(' + rng + ',"OK",' + BS + ',"YES")',
      '=COUNTIFS(' + rng + ',"WRONG*",' + BS + ',"YES")',
      '=COUNTIFS(' + rng + ',"REVIEW*",' + BS + ',"YES")',
      '=COUNTIFS(' + rng + ',"NO PHOTO",' + BS + ',"YES")',
      '=COUNTIFS(' + rng + ',"NOT CHECKED*",' + BS + ',"YES")',
      '=SUM(B' + r + ':F' + r + ')',
      '=IFERROR(B' + r + '/G' + r + ',0)'];
  });
  sh.getRange('A12:A15').setValues(names.map(function (x) { return [x]; }));
  sh.getRange('B12:H15').setFormulas(rows);
  sh.getRange('A16').setValue('TOTAL');
  sh.getRange('B16:H16').setFormulas([[
    '=SUM(B12:B15)', '=SUM(C12:C15)', '=SUM(D12:D15)', '=SUM(E12:E15)', '=SUM(F12:F15)', '=SUM(G12:G15)',
    '=IFERROR(B16/G16,0)']]);
  sh.getRange('A16:H16').setFontWeight('bold').setBorder(true, null, null, null, null, null);
  sh.getRange('H12:H16').setNumberFormat('0.0%');

  // BRANDSHOP TYPE table: SES / SPS / SEK
  var TY = S + 'AK4:AK';
  var typeCond = function (r) { return TY + '=$A' + r; };
  var uq = function (col, cond) { return '=IFERROR(COUNTA(UNIQUE(FILTER(' + S + col + '4:' + col + ',' + cond + ',' + S + col + '4:' + col + '<>""))),0)'; };
  sh.getRange('A18').setValue('BRANDSHOP TYPE SUMMARY (SES / SPS / SEK)').setFontWeight('bold');
  sh.getRange('A19:H19').setValues([['TYPE', 'Rows', 'Rows Checked', 'Avg ACH%', 'Unique HC', 'HC with NO PHOTO', 'Unique Stores', 'Stores with NO PHOTO']])
    .setBackground(dark).setFontColor(white).setFontWeight('bold');
  sh.getRange('A20:A22').setValues([['SES'], ['SPS'], ['SEK']]);
  var trows = [20, 21, 22].map(function (r) {
    return [
      '=COUNTIFS(' + TY + ',$A' + r + ')',
      '=COUNTIFS(' + TY + ',$A' + r + ',' + S + 'AE4:AE,"<>")',
      '=IFERROR(AVERAGEIFS(' + S + 'AI4:AI,' + TY + ',$A' + r + '),0)',
      uq('E', typeCond(r)),
      uq('E', typeCond(r) + ',' + anyNp + '>0'),
      uq('H', typeCond(r)),
      uq('H', typeCond(r) + ',' + anyNp + '>0')];
  });
  sh.getRange('B20:H22').setFormulas(trows);
  sh.getRange('A23').setValue('ALL BRANDSHOP');
  sh.getRange('B23:H23').setFormulas([[
    '=SUM(B20:B22)', '=SUM(C20:C22)',
    '=IFERROR(AVERAGEIFS(' + S + 'AI4:AI,' + BS + ',"YES"),0)',
    uq('E', BS + '="YES"'), uq('E', BS + '="YES",' + anyNp + '>0'),
    uq('H', BS + '="YES"'), uq('H', BS + '="YES",' + anyNp + '>0')]]);
  sh.getRange('A23:H23').setFontWeight('bold').setBorder(true, null, null, null, null, null);
  sh.getRange('B20:H23').setNumberFormat('0');
  sh.getRange('D20:D23').setNumberFormat('0.0%');

  // NO PHOTO = report submitted but no photo -> who is not complying (directly below the FIELD table)
  sh.getRange('A25').setFormula('="NO PHOTO - SUBMITTED A REPORT BUT NO PHOTO ("&TEXT(SUM(ARRAYFORMULA(--((' + anyNp + '>0)*(' + BS + '="YES")))),"#,##0")&" rows) - NOT COMPLYING"');
  sh.getRange('A25').setFontWeight('bold');
  sh.getRange('A26').setFormula(
    '=IFERROR(QUERY(ARRAYFORMULA({' + S + 'D4:D,' + S + 'G4:G,' + flag('AE') + ',' + flag('AF') + ',' + flag('AG') + ',' + flag('AH') + ',' + anyNp + ',' + BS + ',' + S + 'H4:H}),' +
    '"select Col1, sum(Col3), sum(Col4), sum(Col5), sum(Col6), sum(Col7), Col2, Col9 where Col1 is not null and Col7 > 0 and Col8 = \'YES\' group by Col1, Col2, Col9 order by sum(Col7) desc, Col1 asc ' +
    'label Col1 \'Submitted By\', sum(Col3) \'Whole Body\', sum(Col4) \'Shoes\', sum(Col5) \'Selfie\', sum(Col6) \'Fingernails\', sum(Col7) \'Total NO PHOTO\', Col2 \'Org Node\', Col9 \'Brandshop\'",0),"No NO PHOTO rows")');
  sh.getRange('A26:H26').setBackground(dark).setFontColor(white).setFontWeight('bold');
  sh.getRange('B26:F').setNumberFormat('0');      // plain counts (never %)

  // UNIQUE HEADCOUNT of people with NO PHOTO (unique by Employee Number), to the right of OVERALL
  var EN = S + 'E4:E';
  var hc = function (cond) { return '=IFERROR(COUNTA(UNIQUE(FILTER(' + EN + ',' + (cond ? cond + ',' : '') + BS + '="YES",' + EN + '<>""))),0)'; };
  sh.getRange('D3:H3').setValues([['UNIQUE HEADCOUNT (by Employee No.)', '', '', 'HC', '%']]).setBackground(dark).setFontColor(white).setFontWeight('bold');
  sh.getRange('D4:D5').setValues([['Total HC (submitted)'], ['HC with NO PHOTO (any field)']]);
  sh.getRange('G4:G5').setFormulas([[hc('')], [hc(anyNp + '>0')]]);
  sh.getRange('H5').setFormula('=IFERROR(G5/$G$4,0)');
  sh.getRange('G4:G5').setNumberFormat('0');
  sh.getRange('H4:H5').setNumberFormat('0.0%');
  sh.getRange('D5:H5').setFontWeight('bold');

  // Per person (with brandshop) / per org node (live QUERY tables) - to the right of the NO PHOTO table
  sh.getRange('J25').setValue('BY SUBMITTED BY').setFontWeight('bold');
  sh.getRange('O25').setValue('BY ORG NODE NAME').setFontWeight('bold');
  sh.getRange('J26').setFormula('=IFERROR(QUERY(' + S + 'A3:AJ,"select D, H, count(D), avg(AI) where AE is not null and D is not null and AJ = \'YES\' group by D, H order by avg(AI) asc label D \'Submitted By\', H \'Brandshop\', count(D) \'Rows Checked\', avg(AI) \'Avg ACH%\'",1),"No data yet")');
  sh.getRange('O26').setFormula('=IFERROR(QUERY(' + S + 'A3:AJ,"select G, count(G), avg(AI) where AE is not null and G is not null and AJ = \'YES\' group by G order by avg(AI) asc label G \'Org Node\', count(G) \'Rows Checked\', avg(AI) \'Avg ACH%\'",1),"No data yet")');
  sh.getRange('M26:M').setNumberFormat('0.0%');
  sh.getRange('Q26:Q').setNumberFormat('0.0%');
  sh.getRange('J26:M26').setBackground(dark).setFontColor(white).setFontWeight('bold');
  sh.getRange('O26:Q26').setBackground(dark).setFontColor(white).setFontWeight('bold');

  sh.setColumnWidth(1, 260);
  sh.setColumnWidths(2, 7, 120);
  sh.setColumnWidth(7, 200);     // G: Org Node (NO PHOTO table)
  sh.setColumnWidth(8, 380);     // H: Brandshop (NO PHOTO table)
  sh.setColumnWidth(9, 30);      // I: spacer
  sh.setColumnWidth(10, 220);    // J: Submitted By
  sh.setColumnWidth(11, 380);    // K: Brandshop
  sh.setColumnWidths(12, 2, 110);
  sh.setColumnWidth(14, 30);     // N: spacer
  sh.setColumnWidth(15, 200);    // O: Org Node
  sh.setColumnWidths(16, 2, 110);
  // center every column that holds numbers (headers included)
  ['B4:B9', 'G3:H5', 'B11:H16', 'B19:H23', 'B26:F', 'L26:M', 'P26:Q'].forEach(function (r) {
    sh.getRange(r).setHorizontalAlignment('center');
  });
  sh.setHiddenGridlines(true);
  sh.setFrozenRows(1);
  SpreadsheetApp.flush();
  var all = sh.getDataRange();
  all.setValues(all.getValues());                    // formulas -> values, no more live recalculation
  if (quiet === true) return;
  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert('Summary sheet created. It refreshes every hour while auto check is ON.');
}

/* ---------------- DRIVE AUTO-SYNC ---------------- */
function startSync_() {
  stopSync_();
  ScriptApp.newTrigger('syncDrive').timeBased().everyMinutes(5).create();
}

function stopSync_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncDrive') ScriptApp.deleteTrigger(t);
  });
}

function syncDriveNow() {
  var r = syncDrive();
  SpreadsheetApp.getActive().toast(r || 'Sync finished.', 'Drive Sync', 15);
}

/** forget which files were processed. Safe: duplicates are still blocked by Submission ID. */
function resetSyncHistory() {
  PropertiesService.getScriptProperties().deleteProperty('SYNC_DONE');
  syncDriveNow();
}

/** Reads every new .xlsx/.csv in the Drive folder and appends rows whose Submission ID is not in the sheet yet. */
function syncDrive() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) return 'Another sync is running.';
  var props = PropertiesService.getScriptProperties();
  var msg;
  try {
    var done = {};
    try { done = JSON.parse(props.getProperty('SYNC_DONE') || '{}'); } catch (e) { done = {}; }

    var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
    var todo = [];
    var it = folder.getFiles();
    while (it.hasNext()) {
      var f = it.next();
      var mt = f.getMimeType(), nm = f.getName().toLowerCase();
      var ok = mt === MimeType.MICROSOFT_EXCEL || nm.slice(-5) === '.xlsx' || mt === MimeType.CSV || nm.slice(-4) === '.csv';
      if (!ok || nm.indexOf('~$') === 0) continue;
      var stamp = f.getId() + ':' + f.getLastUpdated().getTime();
      if (done[stamp]) continue;
      todo.push({ file: f, stamp: stamp, t: f.getLastUpdated().getTime() });
    }
    if (!todo.length) {
      msg = 'No new files.';
    } else {
      todo.sort(function (a, b) { return a.t - b.t; });
      var sheet = getSheet_();
      var parts = [];
      todo.forEach(function (x) {
        try {
          var res = importFile_(sheet, x.file);
          parts.push(x.file.getName() + ': +' + res.added + ' new, ' + res.skipped + ' already in sheet' +
                     (res.error ? ' (' + res.error + ')' : ''));
          done[x.stamp] = 1;                                   // processed (also when rejected for a wrong format)
        } catch (e) {
          parts.push(x.file.getName() + ': ERROR ' + e.message + ' (will retry)');
        }
      });
      msg = parts.join(' | ');
      var keys = Object.keys(done);
      if (keys.length > 500) keys.slice(0, keys.length - 500).forEach(function (k) { delete done[k]; });
      props.setProperty('SYNC_DONE', JSON.stringify(done));
    }
  } catch (e) {
    msg = 'ERROR: ' + e.message;
  } finally {
    lock.releaseLock();
  }
  props.setProperty('SYNC_MSG', Utilities.formatDate(new Date(), 'Asia/Manila', 'MMM d HH:mm') + ' (Manila) - ' + msg);
  Logger.log(msg);
  return msg;
}

/** converts the file to a temporary Google Sheet, appends the new rows to A:AD, deletes the temp copy */
function importFile_(sheet, file) {
  var tmp = Drive.Files.create(
    { name: 'tmp_sync_' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS },
    file.getBlob(), { supportsAllDrives: true });
  var values;
  try {
    var ss = SpreadsheetApp.openById(tmp.id);
    var src = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    values = src.getDataRange().getValues();
  } finally {
    try { DriveApp.getFileById(tmp.id).setTrashed(true); } catch (e) {}
  }
  if (!values.length) return { added: 0, skipped: 0, error: 'empty file' };

  var h = values[0].map(function (x) { return String(x).trim(); });
  if (h[KEY_COL - 1] !== 'Submission ID' || h.length < SYNC_COLS || String(h[SRC_FIRST_COL - 1]).indexOf('photo URLs') < 0) {
    return { added: 0, skipped: 0, error: 'NOT imported: header does not look like the Tarkie export' };
  }

  // existing Submission IDs (read from column A only, so the AI% array formula never gets in the way)
  var maxR = sheet.getMaxRows();
  var colA = sheet.getRange(FIRST_ROW, KEY_COL, maxR - FIRST_ROW + 1, 1).getValues();
  var seen = {}, lastIdx = -1;
  for (var i = 0; i < colA.length; i++) {
    var k = String(colA[i][0]).trim();
    if (k !== '') { seen[k] = 1; lastIdx = i; }
  }

  var fresh = [], skipped = 0;
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var id = String(row[KEY_COL - 1]).trim();
    if (id === '') continue;
    if (seen[id]) { skipped++; continue; }
    seen[id] = 1;                                              // also blocks the same ID twice inside one file
    fresh.push(row.slice(0, SYNC_COLS));
  }
  if (fresh.length) {
    var start = FIRST_ROW + lastIdx + 1;
    var need = start + fresh.length - 1 - maxR;
    if (need > 0) sheet.insertRowsAfter(maxR, need);
    sheet.getRange(start, 1, fresh.length, SYNC_COLS).setValues(fresh);   // A:AD only; AE:AH are never touched
    fillCalc_();
  }
  return { added: fresh.length, skipped: skipped };
}


/**
 * ONE LOOK - WALANG SUBMISSION (per promoter, per day)
 * Target = mga promoter sa "Target Promoters" tab.
 * 1 = walang submission sa araw na iyon | RD = rest day | blank = may submission (o hindi pa expected)
 * WEEKENDER = Sabado at Linggo lang expected. Hanggang sa araw BAGO ang pinakahuling submission date
 * (at hindi lalampas sa kahapon) para hindi mabilang ang kulang pang export.
 */
var DAILY_SHEET = 'Non-Compliance';
var TARGET_SHEET = 'Target Promoters';
var WEEKENDER_DAYS = [6, 0];                 // 6 = Saturday, 0 = Sunday

function createDailyNonCompliance() {
  buildDaily_(true);
  SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName(DAILY_SHEET));
}

function refreshDailyNonCompliance_() {
  try {
    if (SpreadsheetApp.getActive().getSheetByName(DAILY_SHEET)) buildDaily_(false);
  } catch (e) {
    Logger.log('Daily summary: ' + e.message);
  }
}

/** petsa ayon sa NAKIKITA sa cell (walang time zone conversion) */
function dayKey_(text) {
  var s = String(text).trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  return '';
}

function buildDaily_(force) {
  var ss = SpreadsheetApp.getActive();
  var tgt = ss.getSheetByName(TARGET_SHEET);
  if (!tgt) throw new Error('Walang "' + TARGET_SHEET + '" tab. I-import muna ang Target_Promoters.xlsx.');

  var src = getSheet_();
  var n = src.getLastRow() - FIRST_ROW + 1;
  var data = n > 0 ? src.getRange(FIRST_ROW, 1, n, 10).getDisplayValues() : [];    // A:J
  var sent = {}, first = '', last = '';
  data.forEach(function (r) {
    var day = dayKey_(r[9]), emp = String(r[4]).trim().toUpperCase();        // J, E
    if (!day) {
      if (String(r[0]).trim() !== '') throw new Error('Hindi mabasa ang Submitted At: "' + r[9] + '"');
      return;
    }
    if (!first || day < first) first = day;
    if (day > last) last = day;
    if (emp) sent[emp + '|' + day] = true;
  });

  var today = Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd');
  var end = last < today ? last : today;                                     // hindi kasama ang end
  var dates = [];
  if (first) {
    for (var t = new Date(first + 'T12:00:00Z'); ; t = new Date(t.getTime() + 86400000)) {
      var key = t.toISOString().slice(0, 10);
      if (key >= end) break;
      dates.push({ key: key, dow: t.getUTCDay(), label: ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][t.getUTCMonth()] + ' ' + t.getUTCDate() });
    }
  }

  var names = ['sunday','monday','tuesday','wednesday','thursday','friday','saturday'];
  var list = [];
  tgt.getDataRange().getDisplayValues().slice(1).forEach(function (r) {             // AMI, NAME, SITE, CATEGORY, REST DAY, DATE HIRED
    var emp = String(r[0]).trim().toUpperCase();
    if (!emp) return;
    var weekender = String(r[3]).toUpperCase().indexOf('WEEKENDER') >= 0;
    var rest = String(r[4]).trim().toLowerCase();
    var hired = dayKey_(r[5]), total = 0;
    var cells = dates.map(function (d) {
      if (sent[emp + '|' + d.key] || (hired && d.key < hired)) return '';
      if (weekender && WEEKENDER_DAYS.indexOf(d.dow) < 0) return '';
      if (rest === names[d.dow]) return 'RD';
      total++;
      return 1;
    });
    if (total) list.push({ name: String(r[1]), cells: cells, total: total });
  });
  list.sort(function (a, b) { return b.total - a.total || a.name.localeCompare(b.name); });

  var header = ['PROMOTER'].concat(dates.map(function (d) { return d.label; }), ['TOTAL DAYS']);
  var rows = list.map(function (p) { return [p.name].concat(p.cells, [p.total]); });
  var totals = ['TOTAL WALANG SUBMISSION'].concat(dates.map(function (d, i) {
    return list.filter(function (p) { return p.cells[i] === 1; }).length;
  }), ['']);
  var table = [header].concat(rows, [totals]);

  var props = PropertiesService.getScriptProperties();
  var print = Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5, JSON.stringify(table), Utilities.Charset.UTF_8));
  var sh = ss.getSheetByName(DAILY_SHEET);
  if (!force && sh && props.getProperty('DAILY_PRINT') === print) return;
  if (!sh) sh = ss.insertSheet(DAILY_SHEET);
  sh.clear();

  var w = header.length, h = table.length;
  if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
  if (sh.getMaxRows() < h + 1) sh.insertRowsAfter(sh.getMaxRows(), h + 1 - sh.getMaxRows());

  sh.getRange(1, 1).setValue('ONE LOOK NON-COMPLIANCE (NO SUBMISSION)').setFontWeight('bold').setFontSize(14);
  sh.getRange(2, 1, 1, w).setNumberFormat('@');
  sh.getRange(2, 1, h, w).setValues(table).setBorder(true, true, true, true, true, true);
  sh.getRange(2, 1, 1, w).setBackground('#000000').setFontColor('#ffffff').setFontWeight('bold');
  sh.getRange(h + 1, 1, 1, w).setFontWeight('bold');
  sh.getRange(2, 2, h, w - 1).setHorizontalAlignment('center');
  sh.setColumnWidth(1, 260);
  if (w > 2) sh.setColumnWidths(2, w - 2, 60);
  sh.setColumnWidth(w, 100);
  sh.setFrozenRows(2);
  sh.setFrozenColumns(1);
  props.setProperty('DAILY_PRINT', print);
}


/**
 * EXPORT TO EXCEL (.xlsx) - ONE LOOK
 * Values only (walang formulas) para hindi masira sa Excel ang QUERY / ARRAYFORMULA / REGEXMATCH.
 * Hindi binabago ang original sheets. Temporary copy lang ang ginagawa, tapos tina-trash.
 */
function openExportDialog() {
  var html =
    '<div style="font-family:Arial,sans-serif;font-size:14px">' +
    '<p id="msg">Ginagawa ang Excel file, sandali lang...</p>' +
    '</div>' +
    '<script>' +
    'function done(r){' +
    ' var bin=atob(r.data),bytes=new Uint8Array(bin.length);' +
    ' for(var i=0;i<bin.length;i++)bytes[i]=bin.charCodeAt(i);' +
    ' var blob=new Blob([bytes],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});' +
    ' var a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=r.name;' +
    ' a.textContent="I-click dito kung hindi kusang nag-download";' +
    ' var msg=document.getElementById("msg");msg.textContent="";msg.appendChild(a);a.click();' +
    '}' +
    'function fail(e){' +
    ' document.getElementById("msg").textContent="Error: "+e.message;' +
    '}' +
    'google.script.run.withSuccessHandler(done).withFailureHandler(fail).buildExport();' +
    '</script>';

  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(340).setHeight(120), 'Export to Excel');
}

/** returns {name, data: base64 ng .xlsx} */
function buildExport() {
  var ss = SpreadsheetApp.getActive();
  var fileName = 'ONE_LOOK_' + Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd_HHmm') + '.xlsx';
  var tmp = SpreadsheetApp.create('tmp_export_' + fileName);
  try {
    var blank = tmp.getSheets()[0].setName('_blank_tmp');
    ss.getSheets().forEach(function (src) {                // LAHAT ng tabs, parehong pagkakasunod-sunod
      var copy = src.copyTo(tmp).setName(src.getName());   // dala ang formatting at column widths
      var range = src.getDataRange();
      copy.getRange(range.getA1Notation()).setValues(range.getValues());   // palitan ang formulas ng values
      copy.getDrawings().forEach(function (d) { d.remove(); });            // huwag isama ang button
      if (src.isSheetHidden()) copy.hideSheet();
    });
    tmp.deleteSheet(blank);
    SpreadsheetApp.flush();

    var rs = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx', {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (rs.getResponseCode() !== 200) throw new Error('Export failed (HTTP ' + rs.getResponseCode() + ')');
    return { name: fileName, data: Utilities.base64Encode(rs.getContent()) };
  } finally {
    DriveApp.getFileById(tmp.getId()).setTrashed(true);
  }
}


/* ---------------- DASHBOARD ---------------- */
function openDashboard() {
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutputFromFile('Dashboard').setWidth(1200).setHeight(720), 'ONE LOOK Dashboard');
}

/* ---------------- API for the HTML hosted outside Apps Script (VS Code) ---------------- */
/** NO PASSWORD: anyone who has the web app URL can see the dashboard data. Keep the URL private. */
function doGet() {
  return ContentService.createTextOutput('ONE LOOK API is running.');
}

/** POST {fn} -> {ok, data}. API keys cannot be read or changed through here. */
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    var api = { getDashboardData: getDashboardData, getApiStatus: getApiStatus, testApiKeys: testApiKeys,
                dashStart: dashStart, dashStop: dashStop, dashRunNow: dashRunNow, logOpen: logOpen,
                getNonCompliance: getNonCompliance };
    out = api.hasOwnProperty(q.fn) ? { ok: true, data: api[q.fn](q.fn === 'logOpen' ? q.arg : undefined) } : { ok: false, error: 'Unknown request.' };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** compact rows for the dashboard; all filtering and totals happen in the browser */
function getDashboardData() {
  var sheet = getSheet_();
  var n = sheet.getLastRow() - FIRST_ROW + 1;
  var v = n > 0 ? sheet.getRange(FIRST_ROW, 1, n, DST_FIRST_COL + 3).getDisplayValues() : [];
  var rows = [];
  v.forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    var store = String(r[7]).trim(), u = store.toUpperCase();
    var type = /^SES([^A-Z0-9]|$)/.test(u) ? 'SES' : /^SPS([^A-Z0-9]|$)/.test(u) ? 'SPS' : /_SEK_/.test(u) ? 'SEK' : '';
    var res = r.slice(DST_FIRST_COL - 1, DST_FIRST_COL + 3);
    var links = res.map(function (x, c) {                    // photo links only for rows that need a look
      if (!/^(WRONG|REVIEW)/.test(x)) return [];
      return String(r[SRC_FIRST_COL - 1 + c]).match(/https?:\/\/[^\s,]+/g) || [];
    });
    rows.push({ row: FIRST_ROW + i, day: dayKey_(r[9]), emp: r[4], name: r[3], org: r[6], store: store, type: type, res: res, links: links });
  });
  return { rows: rows, fields: FIELDS.map(function (f) { return f.title; }),
           at: Utilities.formatDate(new Date(), 'Asia/Manila', 'MMM d, HH:mm') };
}

/** never sends the full key back to the browser */
function getApiStatus() {
  var keys = getKeys_(), st = loadStats_(keys.length), p = PropertiesService.getScriptProperties();
  var time = function (t) { return t ? Utilities.formatDate(new Date(t), 'Asia/Manila', 'MMM d HH:mm:ss') : ''; };
  var triggers = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  return {
    model: MODEL,
    auto: triggers.indexOf('runCheck') >= 0,
    sync: triggers.indexOf('syncDrive') >= 0,
    lastRun: p.getProperty('LAST_MSG') || '',
    keys: keys.map(function (k, i) {
      var s = st[i];
      return { label: 'API ' + (i + 1), masked: '....' + k.slice(-4), state: s.state, msg: s.msg, done: s.done,
               errors: s.errors, at: time(s.at), pausedUntil: s.until > Date.now() ? time(s.until) : '' };
    })
  };
}

/** blank boxes keep the key that is already saved in that slot */
function saveApiKeys(input) {
  var old = getKeys_(), out = [];
  for (var i = 0; i < MAX_KEYS; i++) {
    var k = String(input[i] || '').trim() || old[i] || '';
    if (k && out.indexOf(k) < 0) out.push(k);
  }
  storeKeys_(out);
  return getApiStatus();
}

/** sends one tiny request per key, all at the same time (uses 1 request of quota per key) */
function testApiKeys() {
  var keys = getKeys_();
  if (!keys.length) return { keys: [] };
  var st = loadStats_(keys.length);
  var t0 = Date.now();
  var rs = UrlFetchApp.fetchAll(keys.map(function (k) { return geminiRequest_([{ text: 'Reply with {"ok":true}' }], k); }));
  var ms = Date.now() - t0;
  var result = rs.map(function (r, i) {
    var code = r.getResponseCode(), ok = code === 200;
    var msg = ok ? 'Replied OK (all keys tested together in ' + ms + ' ms)' : 'HTTP ' + code + ': ' + apiMessage_(r.getContentText());
    var state = ok ? 'WORKING' : code === 429 ? 'LIMIT' : (code === 401 || code === 403 || /API[ _]key/i.test(msg)) ? 'INVALID KEY' : 'ERROR';
    setState_(st[i], state, msg);
    st[i].until = 0;
    return { label: 'API ' + (i + 1), masked: '....' + keys[i].slice(-4), ok: ok, msg: msg.substring(0, 250) };
  });
  saveStats_(st);
  if (result.some(function (x) { return x.ok; })) PropertiesService.getScriptProperties().deleteProperty('PAUSE_UNTIL');
  return { keys: result };
}

/** saves who opened the dashboard, in the "Log" tab */
function logOpen(nick) {
  nick = String(nick || '').replace(/^[=+\-@\s]+/, '').substring(0, 20);   // never a formula
  if (!nick) return false;
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Log');
  if (!sh) {
    sh = ss.insertSheet('Log', ss.getNumSheets());
    sh.appendRow(['Date / Time (Manila)', 'Nickname']);
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 2, 180);
  }
  sh.appendRow([Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd HH:mm:ss'), nick]);
  return true;
}

/** the "Non-Compliance" tab as shown: header row, promoters, totals row */
function getNonCompliance() {
  var sh = SpreadsheetApp.getActive().getSheetByName(DAILY_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues();
}

function dashStart() { installTriggers_(); return getApiStatus(); }
function dashStop() { stopAuto(); stopSync_(); return getApiStatus(); }
function dashRunNow() { syncDrive(); runCheck(); return getApiStatus(); }

function checkSheet() {
  SpreadsheetApp.getActive().getSheets().forEach(function (s) {
    var f = 0;
    s.getDataRange().getFormulas().forEach(function (r) {
      r.forEach(function (x) { if (x) f++; });
    });
    Logger.log(s.getName() + ' | grid ' + s.getMaxRows() + ' x ' + s.getMaxColumns() +
      ' | last row ' + s.getLastRow() + ' | formulas ' + f +
      ' | conditional formats ' + s.getConditionalFormatRules().length);
  });
}

function fixNow() {
  stopAuto();
  stopSync_();
  var sh = SpreadsheetApp.getActive().getSheetByName('Summary');
  var r = sh.getDataRange();
  r.setValues(r.getValues());
  Logger.log('Summary: tapos');
  fillCalc_();
  Logger.log('Submissions: tapos');
}