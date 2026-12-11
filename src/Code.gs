/**
 * Field Team Maintenance Tracker
 * Google Apps Script web app bound to a Google Sheet.
 *
 * Sheet tabs (created by setupTracker):
 *   One tab per team (Potholes, Catchpits, Pond cleaning). Each has:
 *   - at the top, the workers on that tracker (Name, Access, PIN). Someone on two
 *     trackers is listed on both. Staff access on any tab = can see every tracker.
 *   - below, that team's jobs plus a row for every photo taken (Entry = "Photo").
 */

var CONFIG = {
  TASKS_SHEET: 'Tasks',
  LOG_SHEET: 'Log',
  WORKERS_SHEET: 'Workers',
  PHOTOS_SHEET: 'Photos',
  QUICK_PHOTO_FOLDER: 'Quick photos',
  NEAREST_JOB_MAX_M: 300, // a quick photo is tagged with the nearest job within this distance
  PHOTO_FOLDER_NAME: 'Field Tracker Photos',
  THUMB_SIZE: 300, // px width of preview images in the sheet
  MAX_PHOTOS: 1,   // photos per update. Set to e.g. 5 to allow several.
  SITE_GPS_MAX_ACCURACY: 150, // metres; a rougher GPS fix won't be used to set a site's location
  STATUSES: ['Not started', 'In progress', 'Complete'],
  // Each team gets its own tracker: a jobs tab named after the team and a "<team> photos" tab.
  // A worker only sees and updates their own team's tracker; "All" sees everything.
  // More can be added from the sheet: Field Tracker > Add a team tracker.
  TEAMS: ['Potholes', 'Catchpits', 'Pond cleaning']
};

var TASK_HEADERS = [
  'Updated by', 'Last updated', 'Time', 'Site address', 'GPS accuracy (m)', 'Comment',
  'Photo', 'View photo', 'Site map', 'Entry', 'Task', 'Status', 'Task ID', 'Site name',
  'Notes', 'Site latitude', 'Site longitude', 'Worker map', 'Worker latitude',
  'Worker longitude', 'Team', 'Created from'
];
/** Old job column names, renamed in v15. */
var RENAMED_HEADERS = { 'Photo preview': 'Photo', 'Latest photo': 'View photo' };

var LOG_HEADERS = [
  'Timestamp', 'Task ID', 'Task', 'Worker', 'Team', 'Status', 'Note',
  'Latitude', 'Longitude', 'Street address', 'GPS accuracy (m)', 'Map', 'Photo link', 'Photo preview',
  'Received at', 'Update ID'
];

var WORKER_HEADERS = ['Name', 'Access', 'PIN (optional)'];
var WORKERS_TITLE = 'WORKERS ON THIS TRACKER', JOBS_TITLE = 'JOBS AND PHOTOS', WORKER_SLOTS = 10;
// Access on the Workers tab: staff see and update every team's tracker; contractors
// only their own team's. Blank means contractor (blank Team or "All" still sees everything).
var ACCESS_STAFF = 'Staff (all teams)', ACCESS_CONTRACTOR = 'Contractor (own team only)';

var PHOTO_HEADERS = [
  'Taken at', 'Worker', 'Team', 'Latitude', 'Longitude', 'Street address', 'GPS accuracy (m)', 'Map',
  'Nearest job', 'Distance to job (m)', 'Photo link', 'Photo preview', 'Received at', 'Update ID'
];

/* ------------------------------------------------------------------ */
/* Sheet menu and one-time setup                                       */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Field Tracker')
    .addItem('Set up sheets', 'setupTracker')
    .addItem('Show app link', 'showAppLink')
    .addItem('Fill in street addresses', 'backfillAddresses')
    .addItem('Add a team tracker…', 'addTeamTracker')
    .addItem('Fix photo links', 'fixPhotoLinks')
    .addItem('Wrap text in all sheets', 'wrapAllSheets')
    .addItem('Put newest entries first (once)', 'putNewestFirst')
    .addSeparator()
    .addItem('Set up team sheets (for sharing)', 'setupTeamSheets')
    .addItem('Update team sheets now', 'syncTeamSheets')
    .addItem('List team sheet links', 'showTeamSheetLinks')
    .addItem('Make team sheets view-only now', 'enforceTeamSheetViewers')
    .addSeparator()
    .addItem('Check photo storage now', 'refreshStorage')
    .addToUi();
}

function setupTracker() {
  var ss = SpreadsheetApp.getActive();
  teams_().forEach(function (t) { setupTeam_(ss, t); });
  getPhotoFolder_();
  backfillAddresses();
  try {
    SpreadsheetApp.getUi().alert(
      'Field Tracker is set up.\n\nAdd each tracker\'s workers at the top of its tab. ' +
      'App link: Field Tracker > Show app link.');
  } catch (e) {
    // Run from the script editor: no dialog available, that's fine.
  }
}

/** All team names: the built-in list plus any added from the menu. */
function teams_() {
  var extra = [];
  try { extra = JSON.parse(PropertiesService.getScriptProperties().getProperty('EXTRA_TEAMS') || '[]'); } catch (e) {}
  var seen = {}, out = [];
  CONFIG.TEAMS.concat(extra).forEach(function (t) {
    t = String(t || '').trim();
    if (t && !seen[t.toLowerCase()]) { seen[t.toLowerCase()] = 1; out.push(t); }
  });
  return out;
}

function photoSheetName_(team) { return team + ' photos'; }

/** Creates (or tidies) a team's jobs tab and photos tab. */
function setupTeam_(ss, team) {
  var sh = ss.getSheetByName(team) || ss.insertSheet(team);
  var hr = headerRow_(sh);
  var blockRows = WORKER_SLOTS + 4; // title, headers, slots, blank, jobs title
  if (String(sh.getRange(1, 1).getValue()) !== WORKERS_TITLE) {
    // Make room at the top for the workers list, keeping any jobs below.
    if (sh.getLastRow() > 0) sh.insertRowsBefore(1, blockRows);
    sh.getRange(1, 1).setValue(WORKERS_TITLE);
    sh.getRange(1, 2).setValue('Add the people who work on this tracker. Someone on two trackers goes on both tabs.');
    sh.getRange(2, 1, 1, WORKER_HEADERS.length).setValues([WORKER_HEADERS]);
    sh.getRange(blockRows, 1).setValue(JOBS_TITLE);
    if (!String(sh.getRange(blockRows + 1, 1).getValue())) {
      sh.getRange(blockRows + 1, 1, 1, TASK_HEADERS.length).setValues([TASK_HEADERS]);
    }
    sh.getRange(1, 1, 2, 3).setFontWeight('bold');
    sh.getRange(1, 1, 1, 8).setBackground('#d2e3fc');
    sh.getRange(2, 1, 1, 3).setBackground('#e8f0fe');
    sh.getRange(3, 1, WORKER_SLOTS, 3).setBackground('#f8fbff');
    sh.getRange(blockRows, 1, 1, 8).setBackground('#d2e3fc').setFontWeight('bold');
    sh.setFrozenRows(0);
  }
  hr = headerRow_(sh);
  // Add any missing job columns.
  var have = sh.getRange(hr, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  TASK_HEADERS.forEach(function (h) {
    if (have.indexOf(h) === -1) { have.push(h); sh.getRange(hr, have.length).setValue(h); }
  });
  sh.getRange(hr, 1, 1, have.length).setFontWeight('bold').setBackground('#e8eef7');

  var access = SpreadsheetApp.newDataValidation()
    .requireValueInList([ACCESS_STAFF, ACCESS_CONTRACTOR], true).setAllowInvalid(false).build();
  var wb = workerBlock_(sh);
  if (wb) sh.getRange(wb.first, 2, Math.max(1, wb.last - wb.first + 1), 1).setDataValidation(access);
  var statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.STATUSES, true).setAllowInvalid(false).build();
  var sc = headerCol_(sh, 'Status');
  sh.getRange(hr + 1, sc, sh.getMaxRows() - hr, 1).setDataValidation(statusRule);
  addStatusColours_(sh, sc);
  var below = sh.getMaxRows() - hr;
  var lu = headerCol_(sh, 'Last updated'), tc = headerCol_(sh, 'Time');
  if (below > 0 && lu > 0) sh.getRange(hr + 1, lu, below, 1).setNumberFormat('d mmm yyyy');
  if (below > 0 && tc > 0) sh.getRange(hr + 1, tc, below, 1).setNumberFormat('hh:mm');
  wrapSheet_(sh);
  return sh;
}

/* Wrap text everywhere ---------------------------------------------- */
// Edward (2026-12-08): every cell in the main tracker and the team copy sheets wraps text.
// Whole-sheet wrap also covers rows typed in by hand; new rows written by the app and every
// copy sync set it again. Photo cells (=IMAGE) still fit the picture in the cell.

/** Turns on wrap text for every cell of one tab. */
function wrapSheet_(sh) {
  var rows = sh.getMaxRows(), cols = sh.getMaxColumns();
  if (rows > 0 && cols > 0) sh.getRange(1, 1, rows, cols).setWrap(true);
}

/** Menu: wrap text on every tab of the main tracker and every team copy sheet. */
function wrapAllSheets() {
  SpreadsheetApp.getActive().getSheets().forEach(wrapSheet_);
  var ids = teamSheetIds_(), done = [];
  Object.keys(ids).forEach(function (team) {
    try {
      SpreadsheetApp.openById(ids[team]).getSheets().forEach(wrapSheet_);
      done.push(team);
    } catch (e) { /* missing or no access: skip */ }
  });
  return done;
}

/** Row number of the jobs table's header row (the row under "JOBS AND PHOTOS"), or 1. */
function headerRow_(sh) {
  var n = Math.min(sh.getLastRow(), 200);
  if (n < 1) return 1;
  var a = sh.getRange(1, 1, n, 1).getValues();
  for (var i = 0; i < n; i++) if (String(a[i][0]).trim() === JOBS_TITLE) return i + 2;
  for (var j = 0; j < n; j++) if (String(a[j][0]).trim() === 'Task ID') return j + 1;
  return 1;
}

/**
 * One-off (v15): put the job columns on every team tab into TASK_HEADERS order,
 * renaming old column names. Values, formulas and photos move with their column.
 */
function reorderJobColumns() {
  var ss = SpreadsheetApp.getActive();
  teams_().forEach(function (team) {
    var sh = ss.getSheetByName(team);
    if (!sh) return;
    var hr = headerRow_(sh);
    var lastCol = Math.max(1, sh.getLastColumn());
    var lastRow = Math.max(hr, sh.getLastRow());
    var rng = sh.getRange(hr, 1, lastRow - hr + 1, lastCol);
    var vals = rng.getValues(), forms = rng.getFormulas();
    var old = vals[0].map(function (h) { h = String(h).trim(); return RENAMED_HEADERS[h] || h; });
    var order = TASK_HEADERS.slice();
    old.forEach(function (h) { if (h && order.indexOf(h) === -1) order.push(h); }); // keep extra columns at the end
    var out = vals.map(function (r, i) {
      if (i === 0) return order.slice();
      return order.map(function (h) {
        var c = old.indexOf(h);
        if (c === -1 && h === 'Time') c = old.indexOf('Last updated');
        if (c === -1) return '';
        return forms[i][c] ? forms[i][c] : r[c];
      });
    });
    var width = Math.max(order.length, lastCol);
    if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
    var below = sh.getMaxRows() - hr;
    if (below > 0) sh.getRange(hr + 1, 1, below, width).clearDataValidations();
    sh.clearConditionalFormatRules();
    sh.getRange(hr, 1, out.length, width).clearContent();
    sh.getRange(hr, 1, out.length, order.length).setValues(out);
    setupTeam_(ss, team);
  });
}

/** Rows holding the workers list on a tracker tab: { first, last } (inclusive), or null. */
function workerBlock_(sh) {
  var n = Math.min(sh.getLastRow(), 200);
  if (n < 2) return null;
  var a = sh.getRange(1, 1, n, 1).getValues().map(function (r) { return String(r[0]).trim(); });
  var top = a.indexOf('Name'), end = a.indexOf(JOBS_TITLE);
  if (top === -1) return null;
  if (end === -1) end = headerRow_(sh) - 1;
  return { first: top + 2, last: end };   // rows after "Name" up to the row before the jobs title
}

/** Everyone listed at the top of the tracker tabs, merged by name. */
function readWorkers_() {
  var ss = SpreadsheetApp.getActive(), byName = {}, order = [];
  teams_().forEach(function (team) {
    var sh = ss.getSheetByName(team);
    if (!sh) return;
    var wb = workerBlock_(sh);
    if (!wb || wb.last < wb.first) return;
    var hdr = sh.getRange(wb.first - 1, 1, 1, 3).getValues()[0].map(String);
    sh.getRange(wb.first, 1, wb.last - wb.first + 1, 3).getValues().forEach(function (v) {
      var r = {}; hdr.forEach(function (h, i) { r[h] = v[i]; });
      var name = String(r['Name'] || '').trim();
      if (!name) return;
      var key = name.toLowerCase();
      if (!byName[key]) { byName[key] = { name: name, teams: [], staff: false, pins: [] }; order.push(key); }
      var w = byName[key];
      if (w.teams.indexOf(team) === -1) w.teams.push(team);
      if (/^staff/i.test(String(r['Access'] || '').trim())) w.staff = true;
      var pin = String(r['PIN (optional)'] || '').trim();
      if (pin && w.pins.indexOf(pin) === -1) w.pins.push(pin);
    });
  });
  return order.map(function (k) { return byName[k]; });
}

/** Menu: adds another team with its own tracker tabs. */
function addTeamTracker() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('Add a team tracker', 'Team name (for example "Kerb repairs"):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var name = res.getResponseText().trim();
  if (!name || /^(all|tasks|log|photos|workers)$/i.test(name)) return ui.alert('Please use a different name.');
  var props = PropertiesService.getScriptProperties();
  var extra = JSON.parse(props.getProperty('EXTRA_TEAMS') || '[]');
  if (teams_().map(function (t) { return t.toLowerCase(); }).indexOf(name.toLowerCase()) === -1) {
    extra.push(name);
    props.setProperty('EXTRA_TEAMS', JSON.stringify(extra));
  }
  setupTracker();
  ui.alert('Added "' + name + '". Add its workers at the top of the new "' + name + '" tab.');
}

/** The team's own jobs tab name, or '' if the team has none. */
function teamSheet_(team) {
  team = String(team || '').trim().toLowerCase();
  var hit = teams_().filter(function (t) { return t.toLowerCase() === team; })[0];
  return hit && SpreadsheetApp.getActive().getSheetByName(hit) ? hit : '';
}

/**
 * Every job this worker may see, across the team tabs and the general Tasks tab.
 * Each item: { sheet, rowNum, row, headers, team }.
 */
/** "Catchpit cleaning, Pond cleaning" -> ['Catchpit cleaning', 'Pond cleaning'] (a person can be on several teams). */
function parseTeams_(s) {
  return String(s || '').split(/[,;\n]/).map(function (t) { return t.trim(); })
    .filter(function (t) { return t && t.toLowerCase() !== 'all'; });
}

/** The worker's matching team name for `team` if they may use it, else ''. */
function allowedTeam_(worker, team) {
  team = String(team || '').trim();
  if (!team) return '';
  if (worker.allTeams) return teamSheet_(team) || team;
  var mine = parseTeams_(worker.team);
  for (var i = 0; i < mine.length; i++) if (mine[i].toLowerCase() === team.toLowerCase()) return teamSheet_(mine[i]) || mine[i];
  return '';
}

function visibleTasks_(worker) {
  var all = worker.allTeams || worker.team === 'All';
  var own = {};
  parseTeams_(worker.team).forEach(function (t) { own[t.toLowerCase()] = 1; });
  var ss = SpreadsheetApp.getActive();
  var sheets = [CONFIG.TASKS_SHEET].concat(teams_()).filter(function (n) { return !!ss.getSheetByName(n); });
  var out = [];
  sheets.forEach(function (name) {
    var isTeamTab = name !== CONFIG.TASKS_SHEET;
    if (!all && isTeamTab && !own[name.toLowerCase()]) return;
    var table = readTable_(name);
    table.rows.forEach(function (r, i) {
      if (r['Task ID'] === '' || String(r['Entry']) === 'Photo') return;
      var team = isTeamTab ? name : String(r['Team']);
      if (!all && !isTeamTab && !own[team.trim().toLowerCase()]) return;
      out.push({ sheet: name, rowNum: table.firstRow + i, row: r, headers: table.headers, team: team });
    });
  });
  return out;
}

function showAppLink() {
  var url = ScriptApp.getService().getUrl();
  var html = url
    ? '<p>Send this link to your field teams:</p><p><a href="' + url + '" target="_blank">' + url + '</a></p>'
    : '<p>The app has not been deployed yet. Use Deploy &gt; New deployment &gt; Web app.</p>';
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput('<div style="font-family:sans-serif">' + html + '</div>').setWidth(520).setHeight(160),
    'Field Tracker app link');
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  var existing = sh.getLastColumn() > 0
    ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String)
    : [];
  if (existing.filter(String).length === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    // Add any missing column next to the one it follows in the list (e.g. "Street address"
    // right after "Longitude"), keeping the user's own columns and data in place.
    headers.forEach(function (h, i) {
      if (existing.indexOf(h) !== -1) return;
      var prev = -1;
      for (var j = i - 1; j >= 0 && prev === -1; j--) prev = existing.indexOf(headers[j]);
      if (prev === -1) {
        sh.getRange(1, existing.length + 1).setValue(h);
        existing.push(h);
      } else {
        sh.insertColumnAfter(prev + 1);
        sh.getRange(1, prev + 2).setValue(h);
        existing.splice(prev + 1, 0, h);
      }
    });
  }
  sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#e8eef7');
  sh.setFrozenRows(1);
  return sh;
}

function addStatusColours_(sh, col) {
  var range = sh.getRange(2, col, sh.getMaxRows() - 1, 1);
  var rules = sh.getConditionalFormatRules().filter(function (r) {
    return r.getRanges().every(function (rg) { return rg.getColumn() !== col; });
  });
  [['Not started', '#f1f3f4'], ['In progress', '#fef7e0'], ['Complete', '#e6f4ea']].forEach(function (p) {
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(p[0]).setBackground(p[1]).setRanges([range]).build());
  });
  sh.setConditionalFormatRules(rules);
}

function getPhotoFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('PHOTO_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* recreate below */ }
  }
  var folder = DriveApp.createFolder(CONFIG.PHOTO_FOLDER_NAME);
  props.setProperty('PHOTO_FOLDER_ID', folder.getId());
  return folder;
}

/* ------------------------------------------------------------------ */
/* Web app                                                             */
/* ------------------------------------------------------------------ */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Field Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * API for the installable (offline) version of the app hosted outside Google.
 * It POSTs {fn, args} as plain text and gets {ok, result} or {ok:false, error} back.
 */
function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    var api = {
      getWorkers: getWorkers, login: login, getTasks: getTasks, uploadPhoto: uploadPhoto,
      createTask: createTask, submitPhoto: submitPhoto, submitUpdate: submitUpdate, submitComment: submitComment,
      lookupAddress: lookupAddress
    };
    if (!api.hasOwnProperty(req.fn)) throw new Error('Unknown action');
    out = { ok: true, result: api[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Returns worker names and teams for the login screen (PINs are never sent). */
function getWorkers() {
  return readWorkers_().map(function (w) {
    return { name: w.name, team: w.teams.join(', '), hasPin: w.pins.length > 0 };
  });
}

function login(name, pin) {
  var w = findWorker_(name);
  if (!w) throw new Error('Unknown worker: ' + name);
  if (w.pins.length && w.pins.indexOf(String(pin || '').trim()) === -1) throw new Error('Wrong PIN');
  var team = w.teams.join(', ');
  return {
    name: w.name, team: team, maxPhotos: CONFIG.MAX_PHOTOS, teams: teams_(),
    myTeams: w.teams.slice(), allTeams: w.staff
  };
}

/** Tasks for a team (or all tasks if the team is blank / "All"). */
function getTasks(name, pin) {
  var worker = login(name, pin);
  return visibleTasks_(worker).map(function (v) {
      var r = v.row;
      return {
        id: String(r['Task ID']),
        task: String(r['Task']),
        site: String(r['Site name']),
        lat: toNum_(r['Site latitude']),
        lng: toNum_(r['Site longitude']),
        team: v.team,
        status: String(r['Status'] || 'Not started'),
        lastUpdated: r['Last updated'] instanceof Date
          ? Utilities.formatDate(r['Last updated'], Session.getScriptTimeZone(), 'd MMM HH:mm') : String(r['Last updated'] || ''),
        updatedBy: String(r['Updated by'] || ''),
        notes: String(r['Notes'] || ''),
        address: String(r['Site address'] || '')
      };
    });
}

/**
 * Saves one photo to Drive. Called once per photo so large batches don't
 * hit request size limits. Returns the Drive file id.
 */
function uploadPhoto(name, pin, taskId, dataUrl, photoKey, capturedAt) {
  var worker = login(name, pin);
  var match = /^data:(image\/[a-z]+);base64,(.+)$/.exec(dataUrl);
  if (!match) throw new Error('Not an image');
  var when = validDate_(capturedAt) || new Date();
  var stamp = Utilities.formatDate(when, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  var key = String(photoKey || Utilities.getUuid()).replace(/[^\w-]/g, '');
  var fileName = (taskId || 'PHOTO') + '_' + stamp + '_' + worker.name.replace(/\W+/g, '') + '_' + key + '.jpg';

  var folder = getTaskFolder_(taskId || CONFIG.QUICK_PHOTO_FOLDER);
  // If a retry after a dropped connection sends the same photo again, reuse the first copy.
  var existing = folder.getFilesByName(fileName);
  if (existing.hasNext()) return existing.next().getId();

  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(match[2]), match[1], fileName));
  try {
    // Needed so the link opens for anyone and =IMAGE() previews render in the sheet.
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    // Some Google Workspace domains block public links; the link still works for signed-in users.
  }
  return file.getId();
}

/**
 * Creates a new task from the phone (the site's location is filled in by the
 * update that follows, from the worker's GPS). t = { updateId, task, site, team }.
 * Safe to retry: the same updateId always returns the same Task ID.
 */
function createTask(name, pin, t) {
  var worker = login(name, pin);
  var title = String(t.task || '').trim();
  if (!title) throw new Error('Job name is required');
  var syncAfter = '';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive();
    // Task IDs are unique across all trackers.
    var maxNum = 0;
    var all = visibleTasks_({ team: 'All' });
    for (var i = 0; i < all.length; i++) {
      var r = all[i].row;
      if (t.updateId && String(r['Created from']) === String(t.updateId)) return String(r['Task ID']);
      var m = /^T-(\d+)$/.exec(String(r['Task ID']));
      if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
    }
    var id = 'T-' + ('00' + (maxNum + 1)).slice(-3);
    // Staff (and "All") pick any team for a new job; a contractor picks one of their own teams.
    var team = targetTeam_(worker, t.team);
    var sh = ss.getSheetByName(team);
    var table = readTable_(sh.getName());
    var values = {
      'Task ID': id, 'Entry': 'Job', 'Task': title, 'Site name': String(t.site || '').trim(), 'Team': team,
      'Status': 'Not started', 'Created from': t.updateId || '',
      'Notes': Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd MMM HH:mm') + ' ' + worker.name + ': added from phone'
    };
    appendByHeader_(sh, values);
    syncAfter = team;
    return id;
  } finally {
    lock.releaseLock();
    if (syncAfter) syncTeamSheetSafe_(syncAfter);
  }
}

/**
 * One-tap photo entry: the photo (already uploaded with uploadPhoto), where it
 * was taken and when. u = { updateId, photoId, lat, lng, accuracy, capturedAt }.
 * Written to the Photos tab, tagged with the nearest job if one is close by.
 */
function submitPhoto(name, pin, u) {
  var worker = login(name, pin);
  if (!u.photoId) throw new Error('Missing photo');
  var syncAfter = '';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive();
    // The photo becomes a row on the chosen team's tab (one of the worker's own teams).
    var team = targetTeam_(worker, u.team);
    var sh = ss.getSheetByName(team);
    if (u.updateId && alreadyLogged_(sh, 'Created from', u.updateId)) return { ok: true, duplicate: true };
    var received = new Date();
    var taken = validDate_(u.capturedAt) || received;
    var hasGps = u.lat != null && u.lng != null;

    var nearest = '', nearestM = '';
    if (hasGps) {
      var best = Infinity;
      visibleTasks_(worker).forEach(function (v) {
        if (v.sheet !== team) return;
        var r = v.row;
        var lat = toNum_(r['Site latitude']), lng = toNum_(r['Site longitude']);
        if (lat === null || lng === null) return;
        var d = distanceM_(u.lat, u.lng, lat, lng);
        if (d < best) { best = d; nearest = String(r['Task ID']) + ' ' + String(r['Task']); }
      });
      if (best <= CONFIG.NEAREST_JOB_MAX_M) nearestM = Math.round(best); else nearest = '';
    }
    addPhotoRow_(sh, team, worker, u.photoId, taken, u,
      nearest ? 'Near ' + nearest + ' (' + nearestM + ' m)' : '', u.updateId || '');
    syncAfter = team;
    return { ok: true, nearest: nearest };
  } finally {
    lock.releaseLock();
    if (syncAfter) syncTeamSheetSafe_(syncAfter);
  }
}

/** Max length of an on-site comment. */
var COMMENT_MAX = 144;
function cleanComment_(c) { return String(c || '').replace(/\s+/g, ' ').trim().slice(0, COMMENT_MAX); }

/**
 * A comment on its own (no photo): a "Comment" row on the chosen team's tab with
 * who, when and where. u = { updateId, comment, lat, lng, accuracy, capturedAt, team }.
 */
function submitComment(name, pin, u) {
  var worker = login(name, pin);
  var comment = cleanComment_(u.comment);
  if (!comment) throw new Error('Comment is empty');
  var syncAfter = '';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var team = targetTeam_(worker, u.team);
    var sh = SpreadsheetApp.getActive().getSheetByName(team);
    ensureCol_(sh, 'Comment');
    if (u.updateId && alreadyLogged_(sh, 'Created from', u.updateId)) return { ok: true, duplicate: true };
    var hasGps = u.lat != null && u.lng != null;
    var row = appendByHeader_(sh, {
      'Entry': 'Comment', 'Task': 'Comment', 'Team': team, 'Comment': comment,
      'Last updated': validDate_(u.capturedAt) || new Date(), 'Updated by': worker.name,
      'Time': validDate_(u.capturedAt) || new Date(),
      'Site latitude': hasGps ? u.lat : '', 'Site longitude': hasGps ? u.lng : '',
      'Site address': hasGps ? addressFor_(u.lat, u.lng) : '',
      'GPS accuracy (m)': hasGps && u.accuracy != null ? Math.round(u.accuracy) : '',
      'Created from': u.updateId || ''
    });
    if (hasGps) row.setFormula('Site map', mapFormula_(u.lat, u.lng));
    syncAfter = team;
    return { ok: true };
  } finally {
    lock.releaseLock();
    if (syncAfter) syncTeamSheetSafe_(syncAfter);
  }
}

/** The tracker tab a worker's new job or photo goes to: the requested team if they're on it, else their first. */
function targetTeam_(worker, requested) {
  var team = allowedTeam_(worker, requested);
  if (!teamSheet_(team)) team = teamSheet_(parseTeams_(worker.team)[0] || '');
  if (!team && worker.allTeams) team = teams_().filter(function (t) { return !!teamSheet_(t); })[0] || '';
  if (!team) throw new Error('You are not assigned to a tracker yet. Ask your supervisor to set your team.');
  return team;
}

/** One "Photo" row on a team tab: when, who, where (with street address) and the photo. */
function addPhotoRow_(sh, team, worker, photoId, taken, u, note, key) {
  var hasGps = u.lat != null && u.lng != null;
  var comment = cleanComment_(u.comment);
  if (comment) ensureCol_(sh, 'Comment');
  var row = appendByHeader_(sh, {
    'Comment': comment,
    'Entry': 'Photo', 'Task': note ? 'Photo · ' + note.replace(/^Near /, 'near ') : 'Photo', 'Team': team,
    'Last updated': taken, 'Time': taken, 'Updated by': worker.name,
    'Site latitude': hasGps ? u.lat : '', 'Site longitude': hasGps ? u.lng : '',
    'Site address': hasGps ? addressFor_(u.lat, u.lng) : '',
    'GPS accuracy (m)': hasGps && u.accuracy != null ? Math.round(u.accuracy) : '',
    'Created from': key
  });
  if (hasGps) row.setFormula('Site map', mapFormula_(u.lat, u.lng));
  row.setFormula('View photo', linkFormula_(photoId, 'View photo'));
  row.setFormula('Photo', imageFormula_(photoId));
  sh.setRowHeight(row.row, 90);
}

function distanceM_(lat1, lng1, lat2, lng2) {
  var R = 6371000, k = Math.PI / 180;
  var dLat = (lat2 - lat1) * k, dLng = (lng2 - lng1) * k;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(lat1 * k) * Math.cos(lat2 * k) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return 2 * R * Math.asin(Math.sqrt(a));
}

function getTaskFolder_(taskId) {
  var root = getPhotoFolder_();
  var safe = String(taskId).replace(/[\\/:*?"<>|]/g, '_');
  var it = root.getFoldersByName(safe);
  return it.hasNext() ? it.next() : root.createFolder(safe);
}

/**
 * Records a status update.
 * u = { updateId, taskId, status, note, lat, lng, accuracy, capturedAt, photoIds: [] }
 * capturedAt is when the worker pressed Save, which can be hours before an
 * offline update reaches the server.
 */
function submitUpdate(name, pin, u) {
  var worker = login(name, pin);
  if (CONFIG.STATUSES.indexOf(u.status) === -1) throw new Error('Invalid status');

  var syncAfter = '';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive();
    // Only jobs on the worker's own tracker can be updated.
    var hit = visibleTasks_(worker).filter(function (v) { return String(v.row['Task ID']) === String(u.taskId); })[0];
    if (!hit) throw new Error('Task not found for your team: ' + u.taskId);
    var tasks = ss.getSheetByName(hit.sheet);
    var table = { headers: hit.headers, rows: [hit.row] };
    var idx = 0;
    var log = ss.getSheetByName(CONFIG.LOG_SHEET);   // optional history tab
    if (u.updateId && seenUpdate_(u.updateId)) return { ok: true, duplicate: true };

    var rowNum = hit.rowNum;
    var col = function (h) { return table.headers.indexOf(h) + 1; };
    var received = new Date();
    var now = validDate_(u.capturedAt) || received;
    // A late-arriving offline update must not overwrite a newer one already in the row.
    var prevUpdated = table.rows[idx]['Last updated'];
    var isLatest = !(prevUpdated instanceof Date) || prevUpdated.getTime() <= now.getTime();
    var hasGps = u.lat != null && u.lng != null;
    var photoIds = u.photoIds || [];
    var note = String(u.note || '').trim();

    // --- Update the task row with the latest state ---
    var set = function (h, v) { if (col(h) > 0) tasks.getRange(rowNum, col(h)).setValue(v); };
    var setF = function (h, f) { if (col(h) > 0) tasks.getRange(rowNum, col(h)).setFormula(f); };
    if (isLatest) {
      set('Status', u.status);
      set('Last updated', now);
      set('Time', now);
      set('Updated by', worker.name);
    }
    // The site's location comes from the phone: filled from the first good GPS fix,
    // or moved to the worker's position when they tick "Set site location to here".
    var siteEmpty = toNum_(table.rows[idx]['Site latitude']) === null || toNum_(table.rows[idx]['Site longitude']) === null;
    var goodFix = hasGps && (u.accuracy == null || u.accuracy <= CONFIG.SITE_GPS_MAX_ACCURACY);
    if (hasGps && (u.setSite || (siteEmpty && goodFix))) {
      set('Site latitude', u.lat);
      set('Site longitude', u.lng);
      set('Site address', addressFor_(u.lat, u.lng));
      setF('Site map', mapFormula_(u.lat, u.lng));
    }
    if (isLatest && hasGps) {
      set('Worker latitude', u.lat);
      set('Worker longitude', u.lng);
      set('GPS accuracy (m)', u.accuracy != null ? Math.round(u.accuracy) : '');
      setF('Worker map', mapFormula_(u.lat, u.lng));
    }
    if (note) {
      var stamp = Utilities.formatDate(now, Session.getScriptTimeZone(), 'd MMM HH:mm');
      var prev = String(table.rows[idx]['Notes'] || '');
      set('Notes', (prev ? prev + '\n' : '') + stamp + ' ' + worker.name + ': ' + note);
    }
    if (isLatest && photoIds.length) {
      var last = photoIds[photoIds.length - 1];
      setF('View photo', linkFormula_(last, photoIds.length > 1 ? 'View photo (' + photoIds.length + ' new)' : 'View photo'));
      setF('Photo', imageFormula_(last));
      tasks.setRowHeight(rowNum, 90);
    }

    // --- Each photo also gets its own row on the team's tab ---
    photoIds.forEach(function (pid, n) {
      addPhotoRow_(tasks, hit.sheet, worker, pid, now, u,
        u.taskId + ' ' + table.rows[idx]['Task'] + (n === 0 && note ? ': ' + note : ''), (u.updateId || '') + '-' + n);
    });

    // --- Optional Log tab (full history), if one exists ---
    if (log) {
      var entries = photoIds.length ? photoIds : [null];
      var address = hasGps ? addressFor_(u.lat, u.lng) : '';
      entries.forEach(function (pid, n) {
        var row = appendByHeader_(log, {
          'Timestamp': now, 'Task ID': u.taskId, 'Task': table.rows[idx]['Task'], 'Worker': worker.name,
          'Team': hit.team || worker.team, 'Status': u.status, 'Note': n === 0 ? note : '',
          'Latitude': hasGps ? u.lat : '', 'Longitude': hasGps ? u.lng : '', 'Street address': address,
          'GPS accuracy (m)': hasGps && u.accuracy != null ? Math.round(u.accuracy) : '',
          'Received at': received, 'Update ID': u.updateId || ''
        });
        if (hasGps) row.setFormula('Map', mapFormula_(u.lat, u.lng));
        if (pid) {
          row.setFormula('Photo link', linkFormula_(pid, 'View photo'));
          row.setFormula('Photo preview', imageFormula_(pid));
          log.setRowHeight(row.row, 90);
        }
      });
    }
    if (u.updateId) markUpdate_(u.updateId);
    syncAfter = hit.sheet;
    return { ok: true, time: Utilities.formatDate(now, Session.getScriptTimeZone(), 'd MMM HH:mm') };
  } finally {
    lock.releaseLock();
    if (syncAfter) syncTeamSheetSafe_(syncAfter);
  }
}

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

function readTable_(sheetName) {
  var sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sh) throw new Error('Missing sheet "' + sheetName + '". Run Field Tracker > Set up sheets.');
  var hr = headerRow_(sh);
  var values = sh.getDataRange().getValues().slice(hr - 1);
  var headers = values.shift().map(function (h) { return String(h).trim(); });
  var rows = values.map(function (v) {
    var o = {};
    headers.forEach(function (h, i) { o[h] = v[i]; });
    return o;
  });
  return { headers: headers, rows: rows, firstRow: hr + 1 };
}

function findWorker_(name) {
  var key = String(name || '').trim().toLowerCase();
  return readWorkers_().filter(function (w) { return w.name.toLowerCase() === key; })[0] || null;
}

function validDate_(ms) {
  var n = Number(ms);
  if (!n) return null;
  var d = new Date(n);
  // Ignore clock values far in the future (wrong phone clock).
  return isNaN(d.getTime()) || d.getTime() > Date.now() + 10 * 60 * 1000 ? null : d;
}

function alreadyLogged_(sh, header, updateId) {
  var col = headerCol_(sh, header), hr = headerRow_(sh);
  var last = sh.getLastRow();
  if (last <= hr || col < 1) return false;
  return sh.getRange(hr + 1, col, last - hr, 1).createTextFinder(String(updateId)).matchEntireCell(true).findNext() !== null;
}

/** Remembers recent update IDs so a resent offline update isn't applied twice. */
function seenUpdate_(id) {
  var list = JSON.parse(PropertiesService.getScriptProperties().getProperty('SEEN_UPDATES') || '[]');
  return list.indexOf(String(id)) !== -1;
}
function markUpdate_(id) {
  var props = PropertiesService.getScriptProperties();
  var list = JSON.parse(props.getProperty('SEEN_UPDATES') || '[]');
  list.push(String(id));
  props.setProperty('SEEN_UPDATES', JSON.stringify(list.slice(-400)));
}

/** Adds a column to a tab's jobs table if it's missing (e.g. "Comment" on older tabs). */
function ensureCol_(sh, header) {
  if (headerCol_(sh, header)) return;
  sh.getRange(headerRow_(sh), sh.getLastColumn() + 1).setValue(header).setFontWeight('bold').setBackground('#e8eef7');
}

/** Column number (1-based) of a header in the jobs table's header row, or 0 if missing. */
function headerCol_(sh, header) {
  var lastCol = sh.getLastColumn();
  if (lastCol < 1) return 0;
  return sh.getRange(headerRow_(sh), 1, 1, lastCol).getValues()[0].map(String).indexOf(header) + 1;
}

/**
 * Adds a row by column name, so it works whatever order the columns are in.
 * Edward (2026-12-10): newest entries go at the top, straight under the header row,
 * so the last capture is listed first and the first capture last.
 */
function appendByHeader_(sh, values) {
  var hr = headerRow_(sh);
  var headers = sh.getRange(hr, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var r = insertTopRow_(sh, hr);
  sh.getRange(r, 1, 1, headers.length)
    .setValues([headers.map(function (h) { return values.hasOwnProperty(h) ? values[h] : ''; })]);
  return {
    row: r,
    setFormula: function (h, f) { var c = headers.indexOf(h) + 1; if (c > 0) sh.getRange(r, c).setFormula(f); }
  };
}

/**
 * Inserts an empty row straight under the header row and returns its number.
 * A new row would copy the header's bold/blue look, so it takes the format
 * (number formats, dropdowns) of the entry it now sits above instead.
 */
function insertTopRow_(sh, hr) {
  var r = hr + 1, cols = sh.getMaxColumns();
  var hadData = sh.getLastRow() > hr;
  sh.insertRowAfter(hr);
  var row = sh.getRange(r, 1, 1, cols);
  if (hadData) {
    sh.getRange(r + 1, 1, 1, cols).copyTo(row, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(r + 1, 1, 1, cols).copyTo(row, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  } else {
    row.setFontWeight('normal').setBackground(null);
  }
  row.setWrap(true);
  sh.setRowHeight(r, 21);
  return r;
}

/**
 * One-off (2026-12-10): flips the rows already on every team tab (and the Log tab
 * if there is one) so the newest entry is at the top. Before this change rows were
 * added at the bottom, so the old order was oldest first. Each tab is flipped only
 * once (remembered in script property NEWEST_FIRST_DONE), so running it again is safe.
 */
function putNewestFirst() {
  var ss = SpreadsheetApp.getActive(), props = PropertiesService.getScriptProperties();
  var done = [];
  try { done = JSON.parse(props.getProperty('NEWEST_FIRST_DONE') || '[]'); } catch (e) { done = []; }
  var flipped = [];
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    teams_().concat([CONFIG.LOG_SHEET]).forEach(function (name) {
      var sh = ss.getSheetByName(name);
      if (!sh || done.indexOf(name) !== -1) return;
      var hr = headerRow_(sh), last = sh.getLastRow();
      if (last - hr >= 2) {
        var lastCol = Math.max(1, sh.getLastColumn());
        var rng = sh.getRange(hr + 1, 1, last - hr, lastCol);
        var vals = rng.getValues(), forms = rng.getFormulas();
        var rows = vals.map(function (r, i) {
          return r.map(function (v, c) {
            if (forms[i][c]) return forms[i][c];
            return (typeof v === 'string' && v.charAt(0) === '=') ? "'" + v : v;
          });
        }).reverse();
        rng.setValues(rows);
        // Photo rows are 90 px tall to show the picture; the rest go back to normal height.
        var pc = headerCol_(sh, 'Photo') || headerCol_(sh, 'Photo preview');
        var pics = pc ? sh.getRange(hr + 1, pc, last - hr, 1).getFormulas() : [];
        sh.setRowHeights(hr + 1, last - hr, 21);
        for (var i = 0; i < pics.length; i++) if (pics[i][0]) sh.setRowHeight(hr + 1 + i, 90);
      }
      done.push(name);
      flipped.push(name);
    });
    props.setProperty('NEWEST_FIRST_DONE', JSON.stringify(done));
  } finally {
    lock.releaseLock();
  }
  flipped.forEach(function (t) { if (t !== CONFIG.LOG_SHEET) syncTeamSheetSafe_(t); });
  return flipped;
}

/** Street address for a GPS position (Google Maps), cached so repeat spots cost nothing. */
/** Street address for the photo stamp on the phone ('' if none found). */
function lookupAddress(name, pin, lat, lng) {
  login(name, pin);
  return addressFor_(lat, lng);
}

function addressFor_(lat, lng) {
  lat = toNum_(lat); lng = toNum_(lng);
  if (lat === null || lng === null) return '';
  var key = 'addr:' + lat.toFixed(5) + ',' + lng.toFixed(5);
  var cache = CacheService.getScriptCache();
  var hit = cache.get(key);
  if (hit !== null) return hit;
  var address = '';
  try {
    var res = Maps.newGeocoder().setLanguage('en').reverseGeocode(lat, lng);
    if (res && res.status === 'OK' && res.results && res.results.length) address = res.results[0].formatted_address;
  } catch (e) {
    // Lookup failed (quota or network): leave blank; "Fill in street addresses" retries later.
  }
  if (address) cache.put(key, address, 21600);
  return address;
}

/**
 * Fills in blank street addresses for rows that have coordinates, on the Tasks,
 * Log and Photos tabs. Run from the Field Tracker menu; safe to run again.
 */
function backfillAddresses() {
  var ss = SpreadsheetApp.getActive(), filled = 0, limit = 300;
  var list = [[CONFIG.TASKS_SHEET, 'Site latitude', 'Site longitude', 'Site address'],
   [CONFIG.LOG_SHEET, 'Latitude', 'Longitude', 'Street address'],
   [CONFIG.PHOTOS_SHEET, 'Latitude', 'Longitude', 'Street address']];
  teams_().forEach(function (t) {
    list.push([t, 'Site latitude', 'Site longitude', 'Site address']);
  });
  list.forEach(function (t) {
    var sh = ss.getSheetByName(t[0]);
    if (!sh) return;
    var hr = headerRow_(sh);
    if (sh.getLastRow() <= hr) return;
    var cLat = headerCol_(sh, t[1]), cLng = headerCol_(sh, t[2]), cAddr = headerCol_(sh, t[3]);
    if (!cLat || !cLng || !cAddr) return;
    var n = sh.getLastRow() - hr;
    var lat = sh.getRange(hr + 1, cLat, n, 1).getValues(), lng = sh.getRange(hr + 1, cLng, n, 1).getValues();
    var addr = sh.getRange(hr + 1, cAddr, n, 1).getValues(), changed = false;
    for (var i = 0; i < n && filled < limit; i++) {
      if (String(addr[i][0]).trim() || toNum_(lat[i][0]) === null || toNum_(lng[i][0]) === null) continue;
      var a = addressFor_(lat[i][0], lng[i][0]);
      if (a) { addr[i][0] = a; filled++; changed = true; }
    }
    if (changed) sh.getRange(hr + 1, cAddr, n, 1).setValues(addr);
  });
  return filled;
}

function toNum_(v) {
  var n = parseFloat(v);
  return isNaN(n) ? null : n;
}

function mapFormula_(lat, lng) {
  return '=HYPERLINK("https://www.google.com/maps?q=' + Number(lat) + ',' + Number(lng) + '","Open map")';
}

// Opens the photo itself (full size). Drive's /file/d/.../view page failed to open in
// some browsers (Chrome "ERR_FAILED"), so links point straight at the image instead.
function linkFormula_(fileId, label) {
  return '=HYPERLINK("' + photoUrl_(fileId) + '","' + label + '")';
}

function photoUrl_(fileId) {
  return 'https://lh3.googleusercontent.com/d/' + fileId;
}

/** Menu: rewrite older "View photo" links (drive.google.com/file/d/…/view) to the direct photo link. */
function fixPhotoLinks() {
  var ss = SpreadsheetApp.getActive(), fixed = 0;
  var re = /https:\/\/drive\.google\.com\/file\/d\/([\w-]+)\/view[^"]*/g;
  teams_().forEach(function (team) {
    var sh = ss.getSheetByName(team);
    if (!sh || sh.getLastRow() < 1) return;
    var rng = sh.getRange(1, 1, sh.getLastRow(), Math.max(1, sh.getLastColumn()));
    var forms = rng.getFormulas();
    for (var r = 0; r < forms.length; r++) {
      for (var c = 0; c < forms[r].length; c++) {
        var f = forms[r][c];
        if (!f || f.indexOf('drive.google.com/file/d/') === -1) continue;
        sh.getRange(r + 1, c + 1).setFormula(f.replace(re, function (m, id) { return photoUrl_(id); }));
        fixed++;
      }
    }
  });
  try { syncTeamSheets(); } catch (e) {}
  try { SpreadsheetApp.getUi().alert('Photo links fixed: ' + fixed); } catch (e) {}
  return fixed;
}

function imageFormula_(fileId) {
  return '=IMAGE("https://drive.google.com/thumbnail?id=' + fileId + '&sz=w' + CONFIG.THUMB_SIZE + '")';
}

/* ------------------------------------------------------------------ */
/* Team sheets: one separate spreadsheet per team, for sharing          */
/* ------------------------------------------------------------------ */
// Each team gets its own spreadsheet ("<Team> - Field Tracker") in the same Drive
// folder as this sheet. It holds a read-only copy of that team's jobs, photos and
// comments (no workers list, no PINs) and is refreshed straight after every change, so it can be
// shared with a contractor without showing them the other teams.

var TEAM_SHEET_SKIP = ['Created from'];

function teamSheetIds_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('TEAM_SHEETS') || '{}'); }
  catch (e) { return {}; }
}

function saveTeamSheetIds_(ids) {
  PropertiesService.getScriptProperties().setProperty('TEAM_SHEETS', JSON.stringify(ids));
}

/** The team's own spreadsheet, created in this sheet's folder if it doesn't exist yet. */
function teamSheetFile_(team, ids) {
  if (ids[team]) {
    try {
      var f = DriveApp.getFileById(ids[team]);
      if (!f.isTrashed()) return SpreadsheetApp.openById(ids[team]);
    } catch (e) { /* deleted: make a new one */ }
  }
  var ss = SpreadsheetApp.getActive();
  var copy = SpreadsheetApp.create(team + ' - Field Tracker');
  var file = DriveApp.getFileById(copy.getId());
  var parents = DriveApp.getFileById(ss.getId()).getParents();
  if (parents.hasNext()) file.moveTo(parents.next());
  copy.getSheets()[0].setName(team);
  ids[team] = copy.getId();
  saveTeamSheetIds_(ids);
  try { lockTeamSheet_(file); } catch (e) {}
  return copy;
}

/** Menu: create the team sheets, keep them updated straight away, and list the links. */
function setupTeamSheets() {
  var ids = teamSheetIds_();
  teams_().forEach(function (team) {
    if (SpreadsheetApp.getActive().getSheetByName(team)) teamSheetFile_(team, ids);
  });
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var h = t.getHandlerFunction();
    if (h === 'syncTeamSheets' || h === 'onTrackerEdit' || h === 'enforceTeamSheetViewers') ScriptApp.deleteTrigger(t);
  });
  // Contractors only ever view the team sheets: anyone given Editor or Commenter is set back to Viewer.
  ScriptApp.newTrigger('enforceTeamSheetViewers').timeBased().everyMinutes(10).create();
  enforceTeamSheetViewers();
  // Copies are updated straight away after every upload and every edit to a team tab.
  // The hourly run is only a safety net (e.g. a row deleted, or a copy that failed).
  ScriptApp.newTrigger('onTrackerEdit').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
  ScriptApp.newTrigger('syncTeamSheets').timeBased().everyHours(1).create();
  PropertiesService.getScriptProperties().deleteProperty('TEAM_SHEET_HASH');
  syncTeamSheets();
  showTeamSheetLinks();
}

/* Team sheets are view-only for everyone except the owner ------------------ */
// Google's "Request access" screen lets a contractor ask for Viewer, Commenter or Editor
// and owners can't hide those choices. So every 10 minutes (and when a team sheet is made)
// anyone with Editor or Commenter on a team sheet is changed to Viewer, link sharing is
// kept at view-only, and editors can't change sharing. The main tracker is not touched.

/** Menu / editor: install the 10-minute check (if missing) and run it now. */
function setupViewerOnly() {
  var has = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'enforceTeamSheetViewers';
  });
  if (!has) ScriptApp.newTrigger('enforceTeamSheetViewers').timeBased().everyMinutes(10).create();
  return enforceTeamSheetViewers();
}

/** Sets every non-owner on every team sheet to Viewer. Returns a list of what changed. */
function enforceTeamSheetViewers() {
  var ids = teamSheetIds_(), changed = [];
  Object.keys(ids).forEach(function (team) {
    try {
      var f = DriveApp.getFileById(ids[team]);
      if (f.isTrashed()) return;
      lockTeamSheet_(f).forEach(function (c) { changed.push(team + ': ' + c); });
    } catch (e) { changed.push(team + ': error ' + e.message); }
  });
  if (changed.length) console.log('Team sheets set to view-only: ' + changed.join('; '));
  try {
    if (SpreadsheetApp.getUi()) SpreadsheetApp.getUi().alert(changed.length
      ? 'Changed to Viewer:\n' + changed.join('\n') : 'All team sheets are already view-only.');
  } catch (e) { /* timed trigger: no dialog */ }
  return changed;
}

function lockTeamSheet_(file) {
  var changed = [];
  var owner = '';
  try { owner = (file.getOwner().getEmail() || '').toLowerCase(); } catch (e) { return changed; }
  if (!owner) return changed;   // can't tell who the owner is: change nothing
  // The script runs as the owner, so the owner is the only person kept as editor.
  var keep = function (email) { email = (email || '').toLowerCase(); return !email || email === owner; };
  if (file.isShareableByEditors()) { file.setShareableByEditors(false); changed.push('editors can no longer share'); }
  file.getEditors().forEach(function (u) {
    var email = u.getEmail();
    if (keep(email)) return;
    file.removeEditor(email);
    file.addViewer(email);
    changed.push(email + ' Editor -> Viewer');
  });
  file.getViewers().forEach(function (u) {   // includes commenters
    var email = u.getEmail();
    if (keep(email) || file.getAccess(email) !== DriveApp.Permission.COMMENT) return;
    file.removeCommenter(email);
    file.addViewer(email);
    changed.push(email + ' Commenter -> Viewer');
  });
  var access = file.getSharingAccess(), perm = file.getSharingPermission();
  if (access !== DriveApp.Access.PRIVATE &&
      (perm === DriveApp.Permission.EDIT || perm === DriveApp.Permission.COMMENT)) {
    file.setSharing(access, DriveApp.Permission.VIEW);
    changed.push('link sharing -> view only');
  }
  return changed;
}

/** Copies each team tab's jobs table into that team's own spreadsheet (skips unchanged teams). */
function syncTeamSheets(onlyTeam) {
  var only = typeof onlyTeam === 'string' ? onlyTeam : '';   // the timed trigger passes an event object
  var ss = SpreadsheetApp.getActive(), ids = teamSheetIds_();
  var props = PropertiesService.getScriptProperties();
  var hashes = {};
  try { hashes = JSON.parse(props.getProperty('TEAM_SHEET_HASH') || '{}'); } catch (e) { hashes = {}; }
  Object.keys(ids).forEach(function (team) {
    if (only && team !== only) return;
    var src = ss.getSheetByName(team);
    if (!src) return;
    var hr = headerRow_(src);
    var lastRow = Math.max(hr, src.getLastRow()), lastCol = Math.max(1, src.getLastColumn());
    var rng = src.getRange(hr, 1, lastRow - hr + 1, lastCol);
    var vals = rng.getValues(), forms = rng.getFormulas();
    var keep = [];
    vals[0].forEach(function (h, c) {
      h = String(h).trim();
      if (h && TEAM_SHEET_SKIP.indexOf(h) === -1) keep.push(c);
    });
    var rows = vals.map(function (r, i) {
      return keep.map(function (c) {
        if (forms[i][c]) return forms[i][c];
        var v = r[c];
        return (typeof v === 'string' && v.charAt(0) === '=') ? "'" + v : v;
      });
    }).filter(function (r, i) {
      return i === 0 || r.some(function (v) { return v !== '' && v !== null; });
    });
    var hash = Utilities.base64Encode(Utilities.computeDigest(
      Utilities.DigestAlgorithm.MD5, JSON.stringify(rows)));
    if (hashes[team] === hash) return;

    var copy;
    try { copy = teamSheetFile_(team, ids); } catch (e) { return; }
    var sh = copy.getSheets()[0];
    if (sh.getName() !== team) sh.setName(team);
    var width = rows[0].length;
    if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
    if (sh.getMaxRows() < rows.length + 2) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 2 - sh.getMaxRows());
    sh.clearContents();
    sh.getRange(1, 1).setValue(team + ' - jobs, photos and comments');
    sh.getRange(1, 2).setValue('Copied from the main tracker as soon as anything changes. Changes made here are overwritten.');
    sh.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#d2e3fc');
    sh.getRange(2, 1, rows.length, width).setValues(rows);
    sh.getRange(2, 1, 1, width).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(2);
    var lu = rows[0].indexOf('Last updated');
    if (lu !== -1 && rows.length > 1) sh.getRange(3, lu + 1, rows.length - 1, 1).setNumberFormat('d mmm yyyy');
    var tm = rows[0].indexOf('Time');
    if (tm !== -1 && rows.length > 1) sh.getRange(3, tm + 1, rows.length - 1, 1).setNumberFormat('hh:mm');
    var pc = rows[0].indexOf('Photo');
    if (pc !== -1) sh.setColumnWidth(pc + 1, 160);
    if (rows.length > 1) sh.setRowHeights(3, rows.length - 1, pc !== -1 ? 90 : 21);
    wrapSheet_(sh);
    hashes[team] = hash;
  });
  // Re-read before saving, so two teams syncing at once don't undo each other's entry.
  var latest = {};
  try { latest = JSON.parse(props.getProperty('TEAM_SHEET_HASH') || '{}'); } catch (e) { latest = {}; }
  Object.keys(hashes).forEach(function (t) { if (!only || t === only) latest[t] = hashes[t]; });
  props.setProperty('TEAM_SHEET_HASH', JSON.stringify(latest));
}

/** Updates one team's copy right after a change; never lets a copy problem fail the upload. */
function syncTeamSheetSafe_(team) {
  try { syncTeamSheets(team); } catch (e) { /* the hourly run catches up */ }
}

/** Installed edit trigger: a hand edit on a team tab updates that team's copy straight away. */
function onTrackerEdit(e) {
  if (!e || !e.range) return;
  var name = e.range.getSheet().getName();
  if (teamSheetIds_()[name]) syncTeamSheetSafe_(name);
}

/** Menu: shows each team sheet's link. */
function showTeamSheetLinks() {
  var ids = teamSheetIds_();
  var lines = Object.keys(ids).map(function (t) {
    return t + ': https://docs.google.com/spreadsheets/d/' + ids[t] + '/edit';
  });
  var msg = lines.length ? lines.join('\n') : 'No team sheets yet. Use Field Tracker > Set up team sheets.';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert('Team sheets', msg + '\n\nShare each one (Viewer) with that team only.', SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (e) { /* run from the editor */ }
}

/* ------------------------------------------------------------------ */
/* Storage tab: how much space the photos take and how much is left    */
/* ------------------------------------------------------------------ */
// The "Storage" tab (last tab of the main tracker) shows how many photos are in the
// "Field Tracker Photos" Drive folder, their total size, and the Google account's used
// and free space (shared with Gmail and Google Photos). It is refreshed every morning by
// a daily trigger and from the menu Field Tracker > Check photo storage now.

var STORAGE_SHEET = 'Storage';

/** Bytes as "512 KB", "3.4 MB", "1.25 GB". */
function formatBytes_(b) {
  b = Number(b) || 0;
  if (b >= 1024 * 1024 * 1024) return (b / (1024 * 1024 * 1024)).toFixed(2) + ' GB';
  if (b >= 1024 * 1024) return (b / (1024 * 1024)).toFixed(1) + ' MB';
  return Math.round(b / 1024) + ' KB';
}

/** Counts files and bytes in a folder and all its subfolders. */
function folderUsage_(folder) {
  var n = 0, bytes = 0, files = folder.getFiles();
  while (files.hasNext()) { n++; bytes += files.next().getSize(); }
  var subs = folder.getFolders();
  while (subs.hasNext()) {
    var u = folderUsage_(subs.next());
    n += u.count; bytes += u.bytes;
  }
  return { count: n, bytes: bytes };
}

/** Menu and daily trigger: recount the photos and rewrite the Storage tab. */
function refreshStorage() {
  var ss = SpreadsheetApp.getActive() || SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('MAIN_SHEET_ID'));
  ensureStorageTrigger_();
  var photos = folderUsage_(getPhotoFolder_());
  var used = DriveApp.getStorageUsed(), limit = DriveApp.getStorageLimit();
  var free = limit > 0 ? Math.max(limit - used, 0) : 0;
  var avg = photos.count ? photos.bytes / photos.count : 0;
  var pct = function (a, b) { return b > 0 ? a / b : ''; };

  var sh = ss.getSheetByName(STORAGE_SHEET) || ss.insertSheet(STORAGE_SHEET, ss.getSheets().length);
  sh.clear();
  var rows = [
    ['PHOTO STORAGE', ''],
    ['Last checked', new Date()],
    ['', ''],
    ['Field Tracker photos', ''],
    ['Photos stored', photos.count],
    ['Total size of photos', formatBytes_(photos.bytes)],
    ['Average photo size', photos.count ? formatBytes_(avg) : '-'],
    ['Share of your used space', pct(photos.bytes, used)],
    ['', ''],
    ['Your Google account storage (Drive, Gmail and Google Photos together)', ''],
    ['Used', formatBytes_(used)],
    ['Total', limit > 0 ? formatBytes_(limit) : 'Unlimited'],
    ['Free', limit > 0 ? formatBytes_(free) : 'Unlimited'],
    ['Percent used', pct(used, limit)],
    ['About how many more photos fit', limit > 0 && avg ? Math.floor(free / avg) : '-'],
    ['', ''],
    ['Updated every morning, or now from Field Tracker > Check photo storage now. ' +
     'Full details: https://one.google.com/storage', '']
  ];
  sh.getRange(1, 1, rows.length, 2).setValues(rows).setWrap(true).setVerticalAlignment('middle');
  sh.setColumnWidth(1, 330); sh.setColumnWidth(2, 170);
  sh.getRange(1, 1).setFontSize(14).setFontWeight('bold');
  [4, 10].forEach(function (r) { sh.getRange(r, 1, 1, 2).merge().setFontWeight('bold').setBackground('#e8f0fe'); });
  sh.getRange(17, 1, 1, 2).merge().setFontColor('#5f6368').setFontStyle('italic');
  sh.getRange(2, 2).setNumberFormat('d mmm yyyy hh:mm');
  sh.getRange(5, 2).setNumberFormat('#,##0');
  sh.getRange(15, 2).setNumberFormat('#,##0');
  sh.getRange(8, 2).setNumberFormat('0.0%');
  sh.getRange(14, 2).setNumberFormat('0.0%');
  sh.getRange(2, 2, 14, 1).setHorizontalAlignment('right');
  // Percent used turns amber from 80% and red from 95%.
  var cell = sh.getRange(14, 2), p = Number(pct(used, limit)) || 0;
  cell.setBackground(p >= 0.95 ? '#fce8e6' : p >= 0.8 ? '#fef7e0' : '#e6f4ea');
  return { photos: photos.count, photoBytes: photos.bytes, used: used, limit: limit };
}

/** Installs the daily 6 am refresh once. */
function ensureStorageTrigger_() {
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'refreshStorage'; });
  if (!has) ScriptApp.newTrigger('refreshStorage').timeBased().everyDays(1).atHour(6).create();
  var ss = SpreadsheetApp.getActive();
  if (ss) PropertiesService.getScriptProperties().setProperty('MAIN_SHEET_ID', ss.getId());
}
