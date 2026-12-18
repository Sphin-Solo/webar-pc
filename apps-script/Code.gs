/**
 * WebAR PC Hardware Learning - response collector (Google Apps Script)
 *
 * Saves one row per participant to the "Responses" sheet of the Google Sheet this script is attached to.
 * Setup: Extensions > Apps Script in a new Google Sheet, paste this file, run setup() once,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone) and copy the /exec URL
 * into CONFIG.SUBMIT_URL in index.html.
 */
const RESPONSES = 'Responses';
const CODEBOOK = 'Codebook';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    const flat = body.flat || {};
    if (!flat.pid) return out_({ ok: false, error: 'missing pid' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(RESPONSES) || ss.insertSheet(RESPONSES);

    // Header row: add any new column names (the page decides the columns; order is kept)
    let header = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].filter(String) : [];
    const keys = Object.keys(flat).concat(['received', 'raw_json']);
    const missing = keys.filter(function (k) { return header.indexOf(k) < 0; });
    if (missing.length) {
      sh.getRange(1, header.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
      header = header.concat(missing);
      sh.setFrozenRows(1);
    }

    // Ignore a record that was already saved (the page may resend after a weak connection)
    const pidCol = header.indexOf('pid') + 1;
    if (sh.getLastRow() > 1) {
      const hit = sh.getRange(2, pidCol, sh.getLastRow() - 1, 1).createTextFinder(String(flat.pid)).matchEntireCell(true).findNext();
      if (hit) return out_({ ok: true, duplicate: true });
    }

    const row = header.map(function (h) {
      if (h === 'received') return new Date();
      if (h === 'raw_json') return JSON.stringify(body.raw || {}).slice(0, 49000);
      const v = flat[h];
      if (v === undefined || v === null) return '';
      if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v; // never let text run as a formula
      return v;
    });
    sh.appendRow(row);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return out_({ ok: true, message: 'The WebAR study saving address is working.' });
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor: creates the sheets and the codebook, and asks for permission. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(RESPONSES)) ss.insertSheet(RESPONSES);
  const cb = ss.getSheetByName(CODEBOOK) || ss.insertSheet(CODEBOOK);
  cb.clear();
  const rows = [['Variable', 'Meaning', 'Values']];
  const add = function (v, m, vals) { rows.push([v, m, vals]); };
  add('pid', 'Anonymous participant code', 'Text, e.g. P4k2x9q');
  add('dev', 'Developer test record (exclude from analysis)', '1 = test, 0 = participant');
  add('phase', 'Data collection phase (link opened with ?pilot or not)', 'pilot / main');
  add('started / finished', 'Start and end time (Malaysia time, UTC+8)', 'YYYY-MM-DD hh:mm:ss +08:00');
  add('total_sec', 'Total time from consent to the end', 'Seconds');
  add('about_skipped', 'Participant pressed Skip this section on Section A (details left blank)', '1 = skipped, 0 = filled in');
  add('name', 'Full name (confidential; remove before sharing data)', 'Text');
  add('matric', 'Matric number (confidential; remove before sharing data)', 'Text, upper case');
  add('email', 'Email address (confidential; remove before sharing data)', 'Text, lower case');
  add('university', 'University', 'UMK, or the name typed by the participant');
  add('faculty', 'Faculty', 'UMK faculty from the list, or typed by the participant');
  add('year_of_study', 'Year of study', '1-4');
  add('device', 'Phone type (self-reported)', 'Android / iPhone / Other');
  add('prior_ar', 'Prior AR use', 'Never / 1 to 3 times / Often');
  add('built_pc', 'Has opened up or built a desktop computer', 'Yes / No');
  add('order', 'Order of the two formats', '2D-AR or AR-2D');
  add('form_2d / form_ar', 'Quiz form taken after each format', 'A or B');
  [['twod_', '2D pictures'], ['ar_', 'AR model']].forEach(function (p) {
    const f = p[0], n = p[1];
    add(f + 'pos', 'Position of the ' + n + ' stage', '1 = first, 2 = second');
    add(f + 'study_sec', 'Time spent studying the ' + n, 'Seconds');
    add(f + 'skipped', 'Stage skipped (developer mode only)', '1 / 0');
    add(f + 'score', 'Comprehension score after the ' + n + ' (7 items)', '0-7');
    add(f + 'layout', 'Layout subscore: positions readable from one labelled view (items 1-2; control)', '0-2');
    add(f + 'threed', '3D understanding subscore: viewpoint and spatial reasoning items (items 3-7)', '0-5');
    ['icl1', 'icl2', 'ecl1', 'ecl2', 'ecl3', 'gcl1', 'gcl2'].forEach(function (k) {
      add(f + k, 'Cognitive load item ' + k.toUpperCase() + ' (Klepsch & Seufert, 2020) for the ' + n, '1 = completely wrong ... 7 = absolutely right');
    });
    add(f + 'icl', 'Intrinsic cognitive load, mean of ICL1-2', '1-7');
    add(f + 'ecl', 'Extraneous cognitive load, mean of ECL1-3', '1-7');
    add(f + 'gcl', 'Germane cognitive load, mean of GCL1-2', '1-7');
    for (let i = 1; i <= 8; i++) add(f + 'ueq' + i, 'UEQ-S item ' + i + ' (Schrepp et al., 2023) for the ' + n, '-3 (negative word) ... +3 (positive word)');
    add(f + 'ueq_prag', 'UEQ-S pragmatic quality, mean of items 1-4', '-3 to +3');
    add(f + 'ueq_hed', 'UEQ-S hedonic quality, mean of items 5-8', '-3 to +3');
    add(f + 'ueq_all', 'UEQ-S overall, mean of items 1-8', '-3 to +3');
    add(f + 'parts_opened', 'Number of component descriptions opened', '0-11');
  });
  add('A1 ... A7, B1 ... B7', 'Each quiz item answered correctly (Form A and Form B)', '1 = correct, 0 = wrong');
  add('ar_mode', 'How the AR stage ran', 'webxr = full AR, fallback = 3D viewer');
  add('ar_reason', 'Why the AR stage used the fallback', 'Text');
  add('ar_placement', 'Where the AR model was placed', 'surface / floating');
  add('ar_place_sec', 'Seconds from AR start until the model was placed', 'Seconds');
  add('ar_hittest_error', 'Surface detection error, if any', 'Text');
  add('preference', 'Overall, which helped you learn more?', 'The AR model / The 2D pictures / No difference');
  add('comment', 'Optional comment', 'Text');
  add('ua', 'Browser and phone model reported by the browser', 'Text');
  add('received', 'Time the record reached the sheet', 'Date-time');
  add('raw_json', 'Complete record, including each answer chosen', 'JSON');
  cb.getRange(1, 1, rows.length, 3).setValues(rows);
  cb.getRange(1, 1, 1, 3).setFontWeight('bold');
  cb.setFrozenRows(1);
  cb.autoResizeColumns(1, 3);
  Logger.log('Codebook written to the spreadsheet "' + ss.getName() + '": ' + ss.getUrl() + ' (tabs: ' + ss.getSheets().map(function (x) { return x.getName(); }).join(', ') + ')');
}
