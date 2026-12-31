/**
 * Flow bridge v2.2 — Google Apps Script (Google Sheets backend)
 * App  <->  this script  <->  Google Sheet "Flow Data" (one tab per list)
 *                         +-> Google Calendar "Flow"
 *                         +-> Google Drive "Flow" folder (daily JSON backups)
 *
 * Setup: paste this file, run setup() once, then Deploy → Web app
 * (Execute as: Me · Who has access: Anyone). No other settings needed.
 * Optional script property SHEET_ID: use an existing spreadsheet instead of creating one.
 *
 * You can edit the sheet directly: change a cell and the row's "Updated" stamp is
 * refreshed automatically, so every device picks up your edit. Add rows with a blank ID
 * and one is filled in for you. Don't rename the header row.
 *
 * v2.2.0: subjects keep Type / Icon / Hours per Week, study log keeps Note,
 *         synced settings are stored in pieces so they can grow past 8.5 KB.
 * v2.4.0: Health & Life lists (Meals, Exercise, Body, Fasts, Money, Journal), task Cost (RM);
 *         pull reports the bridge version so the app can tell you to update.
 * v2.3.1: sign-in lasts 180 days from last use (was 30 days from sign-in); refused sessions are logged.
 * v2.3.0: optional Google sign-in. Add script property CLIENT_ID (an OAuth web client ID)
 *         and only emails listed on the "Members" tab can use the app; the app key stops working.
 */

var VERSION = '2.4.0';
var MEMBERS_TAB = 'Members', SESSION_DAYS = 180;   // sliding: each day the app is used pushes this out again
var BACKUPS_TO_KEEP = 30;
var MAX_LOG_ROWS = 5000;

/* ------------------------------------------------------------------ schema */
// app field : [column header, type]   types: text · date · datetime · time · number · bool
var SCHEMA = {
  tasks: { tab: 'Tasks', fields: {
    title: ['Task', 'text'], date: ['Date', 'date'], time: ['Time', 'time'], dur: ['Duration (min)', 'number'],
    done: ['Done', 'bool'], doneAt: ['Done At', 'datetime'], prio: ['Priority', 'text'], area: ['Area', 'text'],
    repeat: ['Repeat', 'text'], spawned: ['Repeat Spawned', 'bool'], paper: ['Paper ID', 'text'],
    cal: ['Google Calendar', 'bool'], eid: ['Event ID', 'text'], top: ['Top 3', 'bool'], notes: ['Notes', 'text'],
    cost: ['Cost (RM)', 'number'] } },
  papers: { tab: 'ACCA Papers', fields: {
    code: ['Code', 'text'], title: ['Paper', 'text'], exam: ['Exam Date', 'date'], target: ['Target Hours', 'number'],
    status: ['Status', 'text'], score: ['Score', 'number'],
    kind: ['Type', 'text'], icon: ['Icon', 'text'], weekly: ['Hours per Week', 'number'] } },
  topics: { tab: 'ACCA Topics', fields: {
    title: ['Topic', 'text'], paper: ['Paper ID', 'text'], conf: ['Confidence (0-3)', 'number'], order: ['Order', 'number'] } },
  sessions: { tab: 'Study Log', fields: {
    date: ['Date', 'date'], title: ['Session', 'text'], paper: ['Paper ID', 'text'], topic: ['Topic ID', 'text'],
    mins: ['Minutes', 'number'], kind: ['Kind', 'text'], note: ['Note', 'text'] } },
  closeItems: { tab: 'Close Checklist', fields: {
    wd: ['WD', 'number'], title: ['Task', 'text'], cat: ['Category', 'text'], entity: ['Entity / Owner', 'text'],
    order: ['Order', 'number'], active: ['Active', 'bool'] } },
  closeLog: { tab: 'Close Log', fields: {
    period: ['Period', 'text'], title: ['Item', 'text'], item: ['Item ID', 'text'], done: ['Done', 'bool'],
    doneAt: ['Done At', 'datetime'], note: ['Note', 'text'] } },
  habits: { tab: 'Habits', fields: {
    icon: ['Icon', 'text'], title: ['Habit', 'text'], target: ['Days per Week', 'number'], color: ['Color', 'text'],
    order: ['Order', 'number'], archived: ['Archived', 'bool'] } },
  habitLog: { tab: 'Habit Log', fields: {
    date: ['Date', 'date'], title: ['Entry', 'text'], habit: ['Habit ID', 'text'], done: ['Done', 'bool'] } },
  meals: { tab: 'Meals', fields: {
    date: ['Date', 'date'], title: ['Food', 'text'], slot: ['Meal (b/l/d/s)', 'text'], kcal: ['Calories', 'number'],
    p: ['Protein (g)', 'number'], c: ['Carbs (g)', 'number'], f: ['Fat (g)', 'number'] } },
  workouts: { tab: 'Exercise', fields: {
    date: ['Date', 'date'], title: ['Activity', 'text'], src: ['Source (manual/gym/watch)', 'text'], mins: ['Minutes', 'number'],
    kcal: ['Calories', 'number'], watch: ['Also on Watch', 'bool'], sets: ['Sets (reps x kg)', 'text'],
    steps: ['Steps', 'number'], sleep: ['Sleep (h)', 'number'], at: ['Synced At', 'number'] } },
  body: { tab: 'Body', fields: {
    date: ['Date', 'date'], weight: ['Weight (kg)', 'number'], waist: ['Waist (cm)', 'number'], chest: ['Chest (cm)', 'number'],
    arm: ['Arm (cm)', 'number'], hip: ['Hip (cm)', 'number'] } },
  fasts: { tab: 'Fasts', fields: {
    start: ['Start', 'datetime'], end: ['End', 'datetime'], plan: ['Plan', 'text'] } },
  money: { tab: 'Money', fields: {
    date: ['Date', 'date'], title: ['Note', 'text'], amt: ['Amount (RM)', 'number'], cat: ['Category', 'text'], pot: ['Savings Pot ID', 'text'] } },
  journal: { tab: 'Journal', fields: {
    date: ['Date', 'date'], mood: ['Mood (1-5)', 'number'], grat: ['Grateful For', 'text'], note: ['Notes', 'text'] } }
};
var LOG_TAB = '_Log', DEL_TAB = '_Deleted';

/* ------------------------------------------------------------------ entry points */
function doGet() {
  return json_({ ok: true, app: 'Flow bridge', version: VERSION, note: 'Use POST from the Flow app.' });
}

function doPost(e) {
  var action = '?';
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('Empty request');
    if (e.postData.contents.length > 2000000) throw new Error('Request too large');
    var body = JSON.parse(e.postData.contents);
    action = String(body.action || '');
    rateLimit_();
    if (action === 'auth') return json_({ ok: true, clientId: props_().getProperty('CLIENT_ID') || '', version: VERSION });
    if (action === 'signin') return json_(signin_(body.idToken));
    checkKey_(body.key);
    var device = String(body.device || 'device').slice(0, 40);
    var out;
    switch (action) {
      case 'ping':      out = ping_(); break;
      case 'diag':      out = diag_(); break;
      case 'pull':      out = pull_(body); break;
      case 'push':      out = withLock_(function () { return push_(body.changes || []); }); break;
      case 'prefs':     out = withLock_(function () { return setPrefs_(body.prefs); }); break;
      case 'calendars': out = listCalendars_(); break;
      case 'closeCal':  out = withLock_(function () { return closeCalendar_(body.events || [], body.period); }); break;
      case 'backup':    out = { ok: true, file: makeBackup_('manual · ' + device) }; break;
      case 'backups':   out = listBackups_(); break;
      case 'backupGet': out = getBackup_(body.fileId); break;
      case 'log':       out = clientLog_(body.entries || [], device); break;
      default: throw new Error('Unknown action: ' + action);
    }
    return json_(out);
  } catch (err) {
    var msg = String(err && err.message || err);
    if (!/Wrong app key|Too many|Signed out|Not a member/.test(msg)) logRow_('error', 'server:' + action, msg, err && err.stack, 'bridge');
    return json_({ ok: false, error: msg });
  }
}

/* ------------------------------------------------------------------ setup (run from editor) */
function setup() {
  var p = props_();
  var folder = flowFolder_();
  var ss = book_();
  Object.keys(SCHEMA).forEach(function (col) { var sh = ensureTab_(ss, col); tidyTab_(sh); Logger.log('✓ Tab ' + SCHEMA[col].tab); });
  ensureSystemTabs_(ss);
  if (!ss.getSheetByName(MEMBERS_TAB)) {
    var m = ss.insertSheet(MEMBERS_TAB); m.appendRow(['Email']); m.appendRow([Session.getEffectiveUser().getEmail()]);
    m.setFrozenRows(1); m.getRange('1:1').setFontWeight('bold');
  }
  var s1 = ss.getSheetByName('Sheet1'); if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);

  if (!p.getProperty('APP_KEY')) p.setProperty('APP_KEY', newKey_());
  var cal = flowCalendar_();

  // triggers: daily backup + stamp rows you edit by hand
  var handlers = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  if (handlers.indexOf('dailyBackup') < 0) ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(2).create();
  if (handlers.indexOf('onSheetEdit') < 0) ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create();

  logRow_('info', 'setup', 'Setup completed (v' + VERSION + ')', '', 'bridge');
  Logger.log('✓ Sheet:    ' + ss.getUrl());
  Logger.log('✓ Folder:   ' + folder.getUrl());
  Logger.log('✓ Calendar: ' + cal.getName());
  Logger.log('✓ Daily backup about 2am (' + Session.getScriptTimeZone() + ')');
  Logger.log('──────────────────────────────────');
  Logger.log(p.getProperty('CLIENT_ID') ? '✓ Google sign-in on — only emails on the Members tab can use Flow'
    : 'APP_KEY: ' + p.getProperty('APP_KEY') + '   (or add script property CLIENT_ID to use Google sign-in)');
  Logger.log('Now: Deploy → New deployment → Web app (Execute as: Me · Who has access: Anyone)');
}

/** Run if you think the key leaked. Every device then needs the new key. */
function rotateKey() {
  props_().setProperty('APP_KEY', newKey_());
  logRow_('warn', 'security', 'App key rotated', '', 'bridge');
  Logger.log('New APP_KEY: ' + props_().getProperty('APP_KEY'));
}

/** Time-driven trigger target. */
function dailyBackup() {
  try { makeBackup_('daily'); pruneSystemTabs_(); pruneSessions_(); }
  catch (e) { logRow_('error', 'backup', 'Daily backup failed: ' + e.message, e.stack, 'bridge'); throw e; }
}

/** Installable onEdit trigger: when you edit the sheet by hand, refresh "Updated" (and fill a blank ID). */
function onSheetEdit(e) {
  try {
    var sh = e.range.getSheet(), name = sh.getName(), col = null;
    Object.keys(SCHEMA).forEach(function (c) { if (SCHEMA[c].tab === name) col = c; });
    if (!col) return;
    var r0 = Math.max(2, e.range.getRow()), r1 = e.range.getLastRow();
    if (r1 < r0) return;
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    var idC = head.indexOf('ID') + 1, upC = head.indexOf('Updated') + 1;
    if (!idC || !upC) return;
    var n = r1 - r0 + 1, ids = sh.getRange(r0, idC, n, 1).getValues(), stamp = [], now = Date.now();
    for (var i = 0; i < n; i++) {
      var rowVals = sh.getRange(r0 + i, 1, 1, head.length).getValues()[0];
      var blank = rowVals.every(function (v, k) { return k === idC - 1 || k === upC - 1 || v === '' || v === false; });
      if (!ids[i][0] && !blank) ids[i][0] = 's' + Utilities.getUuid().replace(/-/g, '').slice(0, 14);
      stamp.push([blank ? '' : now]);
    }
    sh.getRange(r0, idC, n, 1).setValues(ids);
    sh.getRange(r0, upC, n, 1).setValues(stamp);
  } catch (err) { logRow_('warn', 'sheet-edit', err.message, '', 'bridge'); }
}

/* ------------------------------------------------------------------ actions */
function ping_() {
  var ready = !!props_().getProperty('SHEET_ID');
  return { ok: true, version: VERSION, setup: ready, tz: Session.getScriptTimeZone(), serverTime: Date.now() };
}

function diag_() {
  var checks = [];
  function check(name, fn) {
    try { var d = fn(); checks.push({ name: name, ok: true, detail: d || '' }); }
    catch (e) { checks.push({ name: name, ok: false, detail: String(e.message || e) }); }
  }
  var ss = null;
  check('Google Sheet', function () { ss = book_(); return ss.getName(); });
  Object.keys(SCHEMA).forEach(function (col) {
    check('Tab · ' + SCHEMA[col].tab, function () {
      var sh = ss && ss.getSheetByName(SCHEMA[col].tab);
      if (!sh) throw new Error('Missing — run setup()');
      var head = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
      var miss = headersFor_(col).filter(function (h) { return head.indexOf(h) < 0; });
      if (miss.length) throw new Error('Missing column ' + miss.join(', ') + ' — run setup()');
      return Math.max(0, lastIdRow_(sh) - 1) + ' rows';
    });
  });
  check('Synced settings', function () { return Math.round(JSON.stringify(getPrefs_()).length / 1024 * 10) / 10 + ' KB'; });
  check('Google Calendar', function () { return flowCalendar_().getName(); });
  check('Backup folder', function () { var f = flowFolder_(); return f.getName(); });
  check('Triggers', function () {
    var h = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
    var miss = ['dailyBackup', 'onSheetEdit'].filter(function (x) { return h.indexOf(x) < 0; });
    if (miss.length) throw new Error('Missing ' + miss.join(', ') + ' — run setup()');
    return 'daily backup + sheet edits';
  });
  return { ok: true, checks: checks, version: VERSION, tz: Session.getScriptTimeZone() };
}

function pull_(body) {
  var ss = requireBook_();
  var since = Number(body.since || 0);
  var full = !!body.full || !since;
  var cutoff = full ? 0 : since - 180000;
  var data = {};
  Object.keys(SCHEMA).forEach(function (col) {
    data[col] = readTab_(ss, col).filter(function (r) { return full || (r.updated || 0) >= cutoff; });
  });
  var out = { ok: true, version: VERSION, full: full, data: data, tombstones: tombstonesSince_(full ? 0 : cutoff), serverTime: Date.now() };
  var prefs = getPrefs_();
  if (!body.prefsUpdated || prefs.updated > body.prefsUpdated) out.prefs = prefs;
  if (body.calFrom && body.calTo) {
    try { out.events = calendarEvents_(Number(body.calFrom), Number(body.calTo), prefs.calendars); }
    catch (e) { out.calendarError = e.message; logRow_('warn', 'calendar', 'Could not read events: ' + e.message, '', 'bridge'); }
  }
  return out;
}

function push_(changes) {
  var ss = requireBook_();
  var results = [];
  var byCol = {};
  changes.slice(0, 60).forEach(function (ch, i) {
    if (!SCHEMA[ch.col]) { results[i] = { ok: false, col: ch.col, error: 'Unknown list ' + ch.col }; return; }
    (byCol[ch.col] = byCol[ch.col] || []).push({ i: i, ch: ch });
  });

  Object.keys(byCol).forEach(function (col) {
    var sh = ensureTab_(ss, col);
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    var last = lastIdRow_(sh);
    var ids = last > 1 ? sh.getRange(2, head.indexOf('ID') + 1, last - 1, 1).getValues() : [];
    var rowOf = {};
    ids.forEach(function (r, k) { if (r[0] !== '' && !rowOf[r[0]]) rowOf[String(r[0])] = k + 2; });
    var appends = [], deletes = [];

    byCol[col].forEach(function (it) {
      var res = { col: col, id: it.ch.rec && it.ch.rec.id };
      try {
        var rec = sanitize_(col, it.ch.rec);
        if (col === 'tasks') {
          try { rec.eid = syncTaskEvent_(rec); res.eid = rec.eid || ''; }
          catch (ce) { res.calError = ce.message; logRow_('warn', 'calendar', 'Task "' + rec.title + '": ' + ce.message, '', 'bridge'); }
        }
        var row = rowOf[rec.id];
        if (rec.deleted) {
          if (row) deletes.push(row);
          addTombstone_(col, rec.id);
          res.deleted = true;
        } else if (row) {
          var cur = sh.getRange(row, 1, 1, head.length).getValues()[0];
          sh.getRange(row, 1, 1, head.length).setValues([toRow_(col, rec, head, cur)]);
          res.pid = 'sheet';
        } else {
          appends.push(toRow_(col, rec, head, null));
          rowOf[rec.id] = -1;
          res.pid = 'sheet';
        }
        res.ok = true;
      } catch (e) {
        res.ok = false; res.error = String(e.message || e);
        logRow_('error', 'push:' + col, res.error, JSON.stringify(it.ch.rec || {}).slice(0, 500), 'bridge');
      }
      results[it.i] = res;
    });

    if (appends.length) {
      var start = lastIdRow_(sh) + 1;
      if (start + appends.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), appends.length + 50);
      boolCols_(col, head).forEach(function (c) { sh.getRange(start, c, appends.length, 1).insertCheckboxes(); });
      sh.getRange(start, 1, appends.length, head.length).setValues(appends);
    }
    deletes.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  });
  SpreadsheetApp.flush();
  return { ok: true, results: results, serverTime: Date.now() };
}

/* ------------------------------------------------------------------ sheet helpers */
function book_() {
  var p = props_();
  var id = p.getProperty('SHEET_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Flow Data');
    var file = DriveApp.getFileById(ss.getId());
    flowFolder_().addFile(file);
    try { DriveApp.getRootFolder().removeFile(file); } catch (e) {}
    p.setProperty('SHEET_ID', ss.getId());
  }
  return ss;
}
function requireBook_() {
  if (!props_().getProperty('SHEET_ID')) throw new Error('Connected, but run setup() in the Apps Script editor first');
  return book_();
}

function headersFor_(col) {
  var f = SCHEMA[col].fields;
  return ['ID', 'Updated'].concat(Object.keys(f).map(function (k) { return f[k][0]; }));
}

function ensureTab_(ss, col) {
  var name = SCHEMA[col].tab;
  var sh = ss.getSheetByName(name);
  var want = headersFor_(col);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, want.length).setValues([want]).setFontWeight('bold').setBackground('#111214').setFontColor('#f3f3f4');
    sh.setFrozenRows(1);
    formatColumns_(sh, col, want);
    return sh;
  }
  var head = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  var missing = want.filter(function (h) { return head.indexOf(h) < 0; });
  if (missing.length) {
    if (head.length + missing.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), head.length + missing.length - sh.getMaxColumns());
    sh.getRange(1, head.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
    formatColumns_(sh, col, head.concat(missing));
  }
  return sh;
}

function formatColumns_(sh, col, head) {
  var f = SCHEMA[col].fields, rows = Math.max(sh.getMaxRows() - 1, 1);
  head.forEach(function (h, k) {
    if (h === 'ID') { sh.getRange(2, k + 1, rows, 1).setNumberFormat('@'); return; }
    if (h === 'Updated') { sh.getRange(2, k + 1, rows, 1).setNumberFormat('0'); return; }
    Object.keys(f).forEach(function (key) {
      if (f[key][0] !== h) return;
      var t = f[key][1], rg = sh.getRange(2, k + 1, rows, 1);
      if (t === 'text' || t === 'date' || t === 'datetime' || t === 'time') rg.setNumberFormat('@'); // keep as typed text
    });
  });
}

/** Last row that holds a record (has an ID). Blank checkbox rows don't count. */
function lastIdRow_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return 1;
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var c = head.indexOf('ID') + 1;
  if (!c) return last;
  var ids = sh.getRange(2, c, last - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) if (ids[i][0] !== '' && ids[i][0] !== null) return i + 2;
  return 1;
}

function boolCols_(col, head) {
  var f = SCHEMA[col].fields, out = [];
  Object.keys(f).forEach(function (k) { if (f[k][1] === 'bool') { var i = head.indexOf(f[k][0]); if (i >= 0) out.push(i + 1); } });
  return out;
}

/** Clear empty rows below the data (e.g. pre-filled unticked checkboxes from v2.1.0). */
function tidyTab_(sh) {
  var lastId = lastIdRow_(sh), lastRow = sh.getLastRow(), cols = Math.max(1, sh.getLastColumn());
  if (lastRow > lastId) {
    var rg = sh.getRange(lastId + 1, 1, sh.getMaxRows() - lastId, cols);
    rg.clearDataValidations();
    rg.clearContent();
  }
}

function readTab_(ss, col) {
  var sh = ss.getSheetByName(SCHEMA[col].tab);
  if (!sh || sh.getLastRow() < 2) return [];
  var vals = sh.getDataRange().getValues();
  var head = vals[0], f = SCHEMA[col].fields, tz = Session.getScriptTimeZone();
  var idx = {}; head.forEach(function (h, k) { idx[h] = k; });
  var out = [];
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var id = String(row[idx.ID] || '');
    if (!id) continue;
    var rec = { id: id, updated: Number(row[idx.Updated]) || 0, _pid: 'sheet' };
    Object.keys(f).forEach(function (key) {
      var k = idx[f[key][0]]; if (k === undefined) return;
      rec[key] = fromCell_(row[k], f[key][1], tz);
    });
    out.push(rec);
  }
  return out;
}

function fromCell_(v, t, tz) {
  if (t === 'bool') return v === true || String(v).toUpperCase() === 'TRUE';
  if (t === 'number') return v === '' || v === null ? null : (isNaN(Number(v)) ? null : Number(v));
  if (v instanceof Date) {
    if (t === 'date') return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
    if (t === 'time') return Utilities.formatDate(v, tz, 'HH:mm');
    return Utilities.formatDate(v, tz, "yyyy-MM-dd'T'HH:mm:ssXXX");
  }
  return v === null || v === undefined ? '' : String(v);
}

function toRow_(col, rec, head, current) {
  var f = SCHEMA[col].fields, byHead = { ID: rec.id, Updated: rec.updated };
  Object.keys(f).forEach(function (key) {
    if (rec[key] === undefined) return;
    var v = rec[key], t = f[key][1];
    if (t === 'bool') v = !!v;
    else if (t === 'number') v = (v === null || v === '' || isNaN(Number(v))) ? '' : Number(v);
    else v = v === null ? '' : String(v).slice(0, 5000);
    byHead[f[key][0]] = v;
  });
  return head.map(function (h, k) {
    if (byHead.hasOwnProperty(h)) return byHead[h];
    return current ? current[k] : '';           // keep any extra columns you added yourself
  });
}

function sanitize_(col, rec) {
  if (!rec || typeof rec !== 'object') throw new Error('Bad record');
  if (!rec.id || String(rec.id).length > 80) throw new Error('Bad record id');
  var out = { id: String(rec.id), updated: Number(rec.updated) || Date.now(), deleted: !!rec.deleted, _start: Number(rec._start) || 0 };
  var f = SCHEMA[col].fields;
  Object.keys(f).forEach(function (key) {
    var v = rec[key];
    if (v === undefined) return;
    var t = f[key][1];
    if ((t === 'date' || t === 'datetime') && v && !/^\d{4}-\d{2}-\d{2}([T ][\d:.+\-Z]+)?$/.test(String(v))) v = '';
    if (t === 'time' && v && !/^\d{2}:\d{2}$/.test(String(v))) v = '';
    out[key] = v;
  });
  return out;
}

/* ------------------------------------------------------------------ Google Calendar */
function flowCalendar_() {
  var p = props_();
  var id = p.getProperty('CAL_ID');
  var cal = id ? CalendarApp.getCalendarById(id) : null;
  if (!cal) {
    var found = CalendarApp.getCalendarsByName('Flow');
    cal = found.length ? found[0] : CalendarApp.createCalendar('Flow', { color: CalendarApp.Color.TEAL, summary: 'Tasks, study blocks and month-end close from the Flow app' });
    p.setProperty('CAL_ID', cal.getId());
  }
  return cal;
}

function parseYmd_(s) { var m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; }

function syncTaskEvent_(rec) {
  var ev = null;
  if (rec.eid) { try { ev = CalendarApp.getEventById(rec.eid); } catch (e) { ev = null; } }
  var want = !rec.deleted && rec.cal && rec.date;
  if (!want) { if (ev) ev.deleteEvent(); return ''; }

  var cal = flowCalendar_();
  var title = (rec.done ? '✓ ' : '') + (rec.area === 'ACCA' ? '📚 ' : '') + str_(rec.title || 'Task', 200);
  var desc = (rec.notes ? rec.notes + '\n\n' : '') + 'From Flow · ' + (rec.area || 'Task') + (rec.prio ? ' · ' + rec.prio + ' priority' : '');
  var day = parseYmd_(rec.date);
  var timed = !!rec.time;
  var start, end;
  if (timed) {
    start = rec._start ? new Date(rec._start) : new Date(day.getFullYear(), day.getMonth(), day.getDate(), +rec.time.slice(0, 2), +rec.time.slice(3, 5));
    end = new Date(start.getTime() + Math.max(5, Number(rec.dur) || 30) * 60000);
  }
  if (ev && ev.isAllDayEvent() === timed) { ev.deleteEvent(); ev = null; }
  if (ev) {
    ev.setTitle(title); ev.setDescription(desc);
    if (timed) ev.setTime(start, end); else ev.setAllDayDate(day);
  } else {
    ev = timed ? cal.createEvent(title, start, end, { description: desc }) : cal.createAllDayEvent(title, day, { description: desc });
    ev.setTag('flowId', rec.id);
  }
  return ev.getId();
}

function calendarEvents_(from, to, ids) {
  var flowId = flowCalendar_().getId();
  var list = (ids && ids.length) ? ids.slice() : [CalendarApp.getDefaultCalendar().getId(), flowId];
  if (list.indexOf(flowId) < 0) list.push(flowId);
  var out = [];
  var tz = Session.getScriptTimeZone();
  list.slice(0, 15).forEach(function (cid) {
    var cal = CalendarApp.getCalendarById(cid);
    if (!cal) return;
    cal.getEvents(new Date(from), new Date(to)).slice(0, 400).forEach(function (ev) {
      var allDay = ev.isAllDayEvent();
      out.push({
        id: ev.getId(), cal: cid, calName: cal.getName(), color: cal.getColor(), flow: cid === flowId,
        title: ev.getTitle(), allDay: allDay, loc: ev.getLocation() || '',
        start: ev.getStartTime().getTime(), end: ev.getEndTime().getTime(),
        date: allDay ? Utilities.formatDate(ev.getAllDayStartDate(), tz, 'yyyy-MM-dd') : '',
        flowId: ev.getTag('flowId') || '', updated: ev.getLastUpdated().getTime()
      });
    });
  });
  return out;
}

function listCalendars_() {
  var flowId = flowCalendar_().getId();
  var def = CalendarApp.getDefaultCalendar().getId();
  return { ok: true, calendars: CalendarApp.getAllCalendars().map(function (c) {
    return { id: c.getId(), name: c.getName(), color: c.getColor(), flow: c.getId() === flowId, primary: c.getId() === def };
  }) };
}

function closeCalendar_(events, period) {
  var cal = flowCalendar_();
  var p = props_();
  var map = JSON.parse(p.getProperty('CLOSECAL') || '{}');
  var n = 0;
  events.slice(0, 80).forEach(function (e) {
    var key = str_(e.key, 120);
    var day = parseYmd_(e.date);
    if (!day) return;
    var title = '🧾 ' + str_(e.title, 180);
    var ev = null;
    if (map[key]) { try { ev = CalendarApp.getEventById(map[key]); } catch (x) { ev = null; } }
    if (e.remove) { if (ev) ev.deleteEvent(); delete map[key]; return; }
    if (ev) { ev.setTitle(title); ev.setAllDayDate(day); ev.setDescription(str_(e.desc || '', 1000)); }
    else { ev = cal.createAllDayEvent(title, day, { description: str_(e.desc || '', 1000) }); ev.setTag('flowClose', key); }
    map[key] = ev.getId(); n++;
  });
  var cutoff = Utilities.formatDate(new Date(Date.now() - 430 * 864e5), Session.getScriptTimeZone(), 'yyyy-MM');
  Object.keys(map).forEach(function (k) { if (k.slice(0, 7) < cutoff) delete map[k]; });
  p.setProperty('CLOSECAL', JSON.stringify(map));
  return { ok: true, count: n, period: period };
}

/* ------------------------------------------------------------------ prefs (synced settings) */
// Stored in pieces (PREFS_0, PREFS_1 …) because one script property holds only 9 KB.
// Classes, timer settings and weekly reviews all live here.
var PREFS_CHUNK = 2800;   // chars per piece (stays under 9 KB even for emoji / non-Latin text)
function getPrefs_() {
  var p = props_(), n = Number(p.getProperty('PREFS_N') || 0), s = '';
  if (n) { for (var i = 0; i < n; i++) s += p.getProperty('PREFS_' + i) || ''; }
  else s = p.getProperty('PREFS') || '';                 // older single-property format
  try { return s ? JSON.parse(s) : { updated: 0 }; } catch (e) { return { updated: 0 }; }
}
function setPrefs_(prefs) {
  if (!prefs || typeof prefs !== 'object') throw new Error('Bad prefs');
  var s = JSON.stringify(prefs);
  if (s.length > 200000) throw new Error('Settings too large to sync');
  var cur = getPrefs_();
  if ((prefs.updated || 0) >= (cur.updated || 0)) {
    var p = props_(), old = Number(p.getProperty('PREFS_N') || 0), n = 0, at = 0;
    while (at < s.length) {
      var end = Math.min(at + PREFS_CHUNK, s.length);
      if (end < s.length && /[\uD800-\uDBFF]/.test(s.charAt(end - 1))) end--;   // don't split an emoji
      p.setProperty('PREFS_' + n++, s.slice(at, end)); at = end;
    }
    for (var j = n; j < old; j++) p.deleteProperty('PREFS_' + j);
    p.setProperty('PREFS_N', String(n));
    p.deleteProperty('PREFS');
  }
  return { ok: true, prefs: getPrefs_() };
}

/* ------------------------------------------------------------------ Drive: folder + backups */
function flowFolder_() {
  var p = props_();
  var id = p.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var it = DriveApp.getFoldersByName('Flow');
  var f = it.hasNext() ? it.next() : DriveApp.createFolder('Flow');
  p.setProperty('FOLDER_ID', f.getId());
  return f;
}
function backupFolder_() {
  var parent = flowFolder_();
  var it = parent.getFoldersByName('Backups');
  return it.hasNext() ? it.next() : parent.createFolder('Backups');
}

function makeBackup_(reason) {
  var ss = requireBook_();
  var data = {};
  Object.keys(SCHEMA).forEach(function (col) { data[col] = readTab_(ss, col); });
  var count = Object.keys(data).reduce(function (n, c) { return n + data[c].length; }, 0);
  var tz = Session.getScriptTimeZone();
  var name = 'flow-backup-' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd-HHmm') + '.json';
  var folder = backupFolder_();
  var file = folder.createFile(name, JSON.stringify({ app: 'Flow', version: 2, created: new Date().toISOString(), reason: reason, prefs: getPrefs_(), data: data }), 'application/json');
  var files = [], it = folder.getFiles();
  while (it.hasNext()) { var f = it.next(); if (/^flow-backup-.*\.json$/.test(f.getName())) files.push(f); }
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(BACKUPS_TO_KEEP).forEach(function (f) { f.setTrashed(true); });
  logRow_('info', 'backup', 'Backup saved: ' + name + ' (' + count + ' records, ' + reason + ')', '', 'bridge');
  return { id: file.getId(), name: name, records: count };
}

function listBackups_() {
  var files = [], it = backupFolder_().getFiles();
  while (it.hasNext()) {
    var f = it.next();
    if (/^flow-backup-.*\.json$/.test(f.getName())) files.push({ id: f.getId(), name: f.getName(), size: f.getSize(), created: f.getDateCreated().getTime() });
  }
  files.sort(function (a, b) { return b.created - a.created; });
  return { ok: true, backups: files.slice(0, BACKUPS_TO_KEEP), folderUrl: backupFolder_().getUrl() };
}

function getBackup_(fileId) {
  var f = DriveApp.getFileById(String(fileId || ''));
  var parents = f.getParents(), folderId = backupFolder_().getId(), inFolder = false;
  while (parents.hasNext()) if (parents.next().getId() === folderId) inFolder = true;
  if (!inFolder) throw new Error('That file is not in the Flow/Backups folder');
  return { ok: true, backup: JSON.parse(f.getBlob().getDataAsString()) };
}

/* ------------------------------------------------------------------ logs + tombstones (tabs _Log, _Deleted) */
function ensureSystemTabs_(ss) {
  var log = ss.getSheetByName(LOG_TAB) || ss.insertSheet(LOG_TAB);
  if (log.getLastRow() === 0) { log.appendRow(['Time', 'Source', 'Level', 'Area', 'Message', 'Detail']); log.setFrozenRows(1); log.getRange('1:1').setFontWeight('bold'); }
  var del = ss.getSheetByName(DEL_TAB) || ss.insertSheet(DEL_TAB);
  if (del.getLastRow() === 0) { del.appendRow(['Time (ms)', 'List', 'ID', 'When']); del.setFrozenRows(1); del.getRange('1:1').setFontWeight('bold'); }
  return { log: log, del: del };
}

function logRow_(level, area, message, detail, source) {
  try {
    if (!props_().getProperty('SHEET_ID')) return;
    ensureSystemTabs_(book_()).log.appendRow([new Date(), str_(source || '', 60), level, str_(area, 60), str_(message, 1000), str_(detail || '', 2000)]);
  } catch (e) { console.error('log failed', e); }
}

function clientLog_(entries, device) {
  var rows = entries.slice(0, 100).map(function (e) {
    return [new Date(Number(e.t) || Date.now()), device, str_(e.level, 10), str_(e.area, 60), str_(e.msg, 1000), str_(e.detail || '', 2000)];
  });
  if (rows.length) {
    var sh = ensureSystemTabs_(requireBook_()).log;
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
  }
  return { ok: true, saved: rows.length };
}

function addTombstone_(col, id) { ensureSystemTabs_(book_()).del.appendRow([Date.now(), col, id, new Date()]); }

function tombstonesSince_(since) {
  var sh = ensureSystemTabs_(book_()).del;
  var n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, 3).getValues()
    .filter(function (r) { return Number(r[0]) >= since; })
    .map(function (r) { return { t: Number(r[0]), col: r[1], id: String(r[2]) }; });
}

function pruneSystemTabs_() {
  var t = ensureSystemTabs_(book_());
  if (t.log.getLastRow() > MAX_LOG_ROWS) t.log.deleteRows(2, t.log.getLastRow() - MAX_LOG_ROWS);
  var n = t.del.getLastRow() - 1;
  if (n > 0) {
    var cutoff = Date.now() - 120 * 864e5, vals = t.del.getRange(2, 1, n, 1).getValues(), old = 0;
    while (old < vals.length && Number(vals[old][0]) < cutoff) old++;
    if (old) t.del.deleteRows(2, old);
  }
}

/* ------------------------------------------------------------------ security helpers */
function checkKey_(key) {
  var cache = CacheService.getScriptCache();
  var bad = Number(cache.get('badkeys') || 0);
  if (bad >= 10) throw new Error('Too many wrong keys. Locked for 10 minutes.');
  if (props_().getProperty('CLIENT_ID')) {   // sign-in mode: key is a session from signin_()
    var sk = 'sess_' + digest_(String(key || '')), s = key && JSON.parse(props_().getProperty(sk) || 'null');
    var why = !s ? 'unknown session' : s.exp < Date.now() ? 'session expired' : !isMember_(s.email) ? 'not on Members' : '';
    if (why) {
      if (!s) cache.put('badkeys', String(bad + 1), 600);
      logRow_('warn', 'security', 'Signed out ' + (s ? s.email : '') + ': ' + why, '', 'bridge');
      throw new Error('Signed out — sign in with Google again');
    }
    var full = Date.now() + SESSION_DAYS * 864e5;
    if (full - s.exp > 864e5) { s.exp = full; props_().setProperty(sk, JSON.stringify(s)); }   // renew at most once a day
    return;
  }
  var real = props_().getProperty('APP_KEY');
  if (!real) throw new Error('Connected, but run setup() in the Apps Script editor first');
  if (!key || digest_(String(key)) !== digest_(real)) {
    cache.put('badkeys', String(bad + 1), 600);
    throw new Error('Wrong app key');
  }
}

/* ------------------------------------------------------------------ Google sign-in + Members */
function signin_(idToken) {
  var clientId = props_().getProperty('CLIENT_ID');
  if (!clientId) throw new Error('Google sign-in is off — add script property CLIENT_ID');
  if (!idToken) throw new Error('Missing Google token');
  var res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken), { muteHttpExceptions: true });
  var t = res.getResponseCode() === 200 ? JSON.parse(res.getContentText()) : {};
  var ok = t.aud === clientId && String(t.email_verified) === 'true' && Number(t.exp) * 1000 > Date.now() &&
    (t.iss === 'accounts.google.com' || t.iss === 'https://accounts.google.com');
  if (!ok) throw new Error('Google sign-in could not be verified');
  var email = String(t.email).toLowerCase();
  if (!isMember_(email)) { logRow_('warn', 'security', 'Sign-in refused (not a member): ' + email, '', 'bridge'); throw new Error('Not a member: ' + email + ' — ask the owner to add you to the Members tab'); }
  var session = newKey_();
  props_().setProperty('sess_' + digest_(session), JSON.stringify({ email: email, exp: Date.now() + SESSION_DAYS * 864e5 }));
  logRow_('info', 'security', 'Signed in: ' + email, '', 'bridge');
  return { ok: true, session: session, email: email };
}

function members_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('members');
  if (hit) return JSON.parse(hit);
  var sh = book_().getSheetByName(MEMBERS_TAB), list = [];
  if (sh && sh.getLastRow() > 1) list = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim().toLowerCase(); }).filter(String);
  cache.put('members', JSON.stringify(list), 120);   // removals take effect within 2 minutes
  return list;
}
function isMember_(email) { return members_().indexOf(String(email).toLowerCase()) >= 0; }

function pruneSessions_() {
  var p = props_(), all = p.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('sess_') === 0 && JSON.parse(all[k]).exp < Date.now()) p.deleteProperty(k); });
}

function rateLimit_() {
  var cache = CacheService.getScriptCache();
  var k = 'rl' + Math.floor(Date.now() / 60000);
  var n = Number(cache.get(k) || 0) + 1;
  cache.put(k, String(n), 120);
  if (n > 150) throw new Error('Too many requests this minute. Slow down.');
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('Another device is syncing. Try again in a moment.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function digest_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function newKey_() { return 'flow_' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function str_(v, n) { return String(v === null || v === undefined ? '' : v).slice(0, n); }
function props_() { return PropertiesService.getScriptProperties(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
