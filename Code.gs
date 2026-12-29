/**
 * Medlog Voice Collection - backend (Google Apps Script, bound to the Google Sheet)
 * Saves each recording as an audio file in a Drive folder (one subfolder per specialty)
 * and logs it in this Sheet.
 * Setup: run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone).
 */

const FOLDER_NAME = 'Medlog Speech Dataset';
const MAX_AUDIO_BYTES = 25 * 1024 * 1024; // enough for a 6-minute recording on any phone

const SHEET_PARTICIPANTS = 'Participants';
const SHEET_RECORDINGS = 'Recordings';
const SHEET_FEEDBACK = 'Feedback';

const HEADERS = {
  Participants: ['participant_id', 'timestamp', 'name', 'role', 'specialty', 'gender',
                 'age_group', 'region', 'consent'],
  Recordings: ['timestamp', 'participant_id', 'specialty', 'role', 'gender', 'age_group',
               'region', 'file_name', 'file_url', 'duration_sec', 'size_bytes',
               'example_viewed', 'transcription', 'notes'],
  Feedback: ['timestamp', 'participant_id', 'comment']
};

/* Creates the tabs and the Drive folder. Safe to run again: existing tabs are
   rearranged to the current columns, keeping their data by column name. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    migrate_(sh, HEADERS[name]);
  });
  ['Sheet1', 'ورقة1'].forEach(function (n) {
    const d = ss.getSheetByName(n);
    if (d && d.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(d);
  });

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER_ID')) {
    props.setProperty('FOLDER_ID', DriveApp.createFolder(FOLDER_NAME).getId());
  }
  if (!props.getProperty('NEXT_ID')) props.setProperty('NEXT_ID', '1');
  Logger.log('Setup done. Folder id: ' + props.getProperty('FOLDER_ID') +
             ', next participant id: ' + props.getProperty('NEXT_ID'));
}

function migrate_(sh, headers) {
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  let rows = [];
  if (lastRow >= 1 && lastCol >= 1) {
    const values = sh.getRange(1, 1, lastRow, lastCol).getValues();
    const old = values[0].map(String);
    rows = values.slice(1).map(function (r) {
      return headers.map(function (h) { const i = old.indexOf(h); return i >= 0 ? r[i] : ''; });
    });
  }
  sh.clearContents();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sh.setFrozenRows(1);
  if (sh.getMaxColumns() > headers.length) {
    sh.deleteColumns(headers.length + 1, sh.getMaxColumns() - headers.length);
  }
}

function doGet() {
  return json_({ ok: true, service: 'Medlog Voice Collection' });
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'participant') return json_(saveParticipant_(b));
    if (b.action === 'recording') return json_(saveRecording_(b));
    if (b.action === 'feedback') return json_(saveFeedback_(b));
    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, n) { return String(v || '').slice(0, n || 80); }

// Participant ids are plain sequential numbers: 1, 2, 3, ...
// (ids from the first test version, such as P261229142234567, are still accepted)
function validPid_(pid) { return /^(\d{1,7}|P\d{15})$/.test(String(pid || '')); }

function saveParticipant_(b) {
  if (b.consent !== true) return { ok: false, error: 'no_consent' };
  let id;
  withLock_(function () {
    const props = PropertiesService.getScriptProperties();
    id = String(Number(props.getProperty('NEXT_ID') || '1'));
    props.setProperty('NEXT_ID', String(Number(id) + 1));
    SpreadsheetApp.getActive().getSheetByName(SHEET_PARTICIPANTS).appendRow([
      id, new Date(), clean_(b.name), clean_(b.role), clean_(b.specialty), clean_(b.gender),
      clean_(b.age_group), clean_(b.region), true
    ]);
  });
  return { ok: true, participant_id: id };
}

function saveRecording_(b) {
  const pid = String(b.participant_id || '');
  if (!validPid_(pid)) return { ok: false, error: 'bad_participant' };

  const mime = String(b.mime_type || '').split(';')[0];
  const ext = { 'audio/webm': 'webm', 'audio/mp4': 'm4a', 'audio/x-m4a': 'm4a', 'audio/aac': 'aac',
                'audio/ogg': 'ogg', 'audio/wav': 'wav', 'audio/mpeg': 'mp3' }[mime];
  if (!ext) return { ok: false, error: 'bad_mime' };

  const bytes = Utilities.base64Decode(String(b.audio_base64 || ''));
  if (bytes.length < 1000 || bytes.length > MAX_AUDIO_BYTES) return { ok: false, error: 'bad_size' };

  // Medlog Speech Dataset / <specialty> / <specialty>_<role>_<gender>_<age>_<region>_P<id>_<time>.<ext>
  const tag = function (v) { return String(v || 'unknown').replace(/[^A-Za-z0-9_+-]/g, '').slice(0, 30) || 'unknown'; };
  const part = function (v) { return v.replace(/_/g, '-').replace(/\+/g, 'plus'); };
  const info = {
    specialty: tag(b.specialty), role: tag(b.role), gender: tag(b.gender),
    age_group: tag(b.age_group), region: tag(b.region)
  };
  const stamp = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyyMMdd-HHmmss');
  const label = /^\d+$/.test(pid) ? 'P' + ('000' + pid).slice(-4) : pid;
  const name = [info.specialty, info.role, info.gender, info.age_group, info.region].map(part)
    .concat([label, stamp]).join('_') + '.' + ext;
  const file = subfolder_(part(info.specialty)).createFile(Utilities.newBlob(bytes, mime, name));

  const dur = Math.max(0, Math.min(600, Number(b.duration_sec) || 0));
  const example = String(b.scenario_id || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 30);
  withLock_(function () {
    SpreadsheetApp.getActive().getSheetByName(SHEET_RECORDINGS).appendRow([
      new Date(), pid, info.specialty, info.role, info.gender, info.age_group, info.region,
      name, file.getUrl(), Math.round(dur * 10) / 10, bytes.length, example, '', ''
    ]);
  });
  return { ok: true };
}

function saveFeedback_(b) {
  if (!validPid_(b.participant_id)) return { ok: false, error: 'bad_participant' };
  const text = String(b.comment || '').trim().slice(0, 2000);
  if (!text) return { ok: false, error: 'empty' };
  withLock_(function () {
    SpreadsheetApp.getActive().getSheetByName(SHEET_FEEDBACK).appendRow([new Date(), String(b.participant_id), text]);
  });
  return { ok: true };
}

// One subfolder per specialty inside the main folder, created on first use
function subfolder_(name) {
  const root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  const it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { fn(); } finally { lock.releaseLock(); }
}
