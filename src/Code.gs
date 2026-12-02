/**
 * Field Team Maintenance Tracker
 * Google Apps Script web app bound to a Google Sheet.
 *
 * Sheet tabs (created by setupTracker):
 *   Tasks   - one row per task. You fill Task ID..Team, the app fills the rest.
 *   Log     - one row per update / photo (full history).
 *   Workers - names (and optional PINs) that can log in.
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
  STATUSES: ['Not started', 'In progress', 'Complete']
};

var TASK_HEADERS = [
  'Task ID', 'Task', 'Site name', 'Site latitude', 'Site longitude', 'Site address', 'Team',
  'Status', 'Last updated', 'Updated by', 'Worker latitude', 'Worker longitude',
  'GPS accuracy (m)', 'Worker map', 'Notes', 'Latest photo', 'Photo preview',
  'Site map', 'Created from'
];

var LOG_HEADERS = [
  'Timestamp', 'Task ID', 'Task', 'Worker', 'Team', 'Status', 'Note',
  'Latitude', 'Longitude', 'Street address', 'GPS accuracy (m)', 'Map', 'Photo link', 'Photo preview',
  'Received at', 'Update ID'
];

var WORKER_HEADERS = ['Name', 'Team', 'PIN (optional)'];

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
    .addToUi();
}

function setupTracker() {
  var ss = SpreadsheetApp.getActive();

  var tasks = ensureSheet_(ss, CONFIG.TASKS_SHEET, TASK_HEADERS);
  if (tasks.getLastRow() < 2) {
    [['T-001', 'Replace street light', 'Main Rd & 5th Ave', 'Team A'],
     ['T-002', 'Fix water leak', 'Green Point Park', 'Team A'],
     ['T-003', 'Clear storm drain', 'Long St 120', 'Team B']].forEach(function (v) {
      appendByHeader_(tasks, { 'Task ID': v[0], 'Task': v[1], 'Site name': v[2], 'Team': v[3], 'Status': 'Not started' });
    });
  }
  var statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.STATUSES, true).setAllowInvalid(false).build();
  tasks.getRange(2, headerCol_(tasks, 'Status'), tasks.getMaxRows() - 1, 1)
    .setDataValidation(statusRule);
  addStatusColours_(tasks, headerCol_(tasks, 'Status'));

  var log = ensureSheet_(ss, CONFIG.LOG_SHEET, LOG_HEADERS);
  ensureSheet_(ss, CONFIG.PHOTOS_SHEET, PHOTO_HEADERS);
  addStatusColours_(log, headerCol_(log, 'Status'));

  var workers = ensureSheet_(ss, CONFIG.WORKERS_SHEET, WORKER_HEADERS);
  if (workers.getLastRow() < 2) {
    workers.getRange(2, 1, 3, 3).setValues([
      ['Sipho', 'Team A', ''],
      ['Anele', 'Team A', ''],
      ['Johan', 'Team B', '']
    ]);
  }

  getPhotoFolder_();
  backfillAddresses();
  try {
    SpreadsheetApp.getUi().alert(
      'Field Tracker is set up.\n\nNext: Deploy > New deployment > Web app ' +
      '(Execute as: Me, Who has access: Anyone). See SETUP.md for details.');
  } catch (e) {
    // Run from the script editor: no dialog available, that's fine.
  }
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
      createTask: createTask, submitPhoto: submitPhoto, submitUpdate: submitUpdate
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
  return readTable_(CONFIG.WORKERS_SHEET).rows.map(function (r) {
    return { name: String(r['Name']), team: String(r['Team']), hasPin: String(r['PIN (optional)'] || '') !== '' };
  }).filter(function (w) { return w.name; });
}

function login(name, pin) {
  var w = findWorker_(name);
  if (!w) throw new Error('Unknown worker: ' + name);
  var expected = String(w['PIN (optional)'] || '');
  if (expected && String(pin || '') !== expected) throw new Error('Wrong PIN');
  return { name: String(w['Name']), team: String(w['Team']), maxPhotos: CONFIG.MAX_PHOTOS };
}

/** Tasks for a team (or all tasks if the team is blank / "All"). */
function getTasks(name, pin) {
  var worker = login(name, pin);
  var team = worker.team;
  return readTable_(CONFIG.TASKS_SHEET).rows
    .filter(function (r) { return r['Task ID'] !== ''; })
    .filter(function (r) { return !team || team === 'All' || String(r['Team']) === team; })
    .map(function (r) {
      return {
        id: String(r['Task ID']),
        task: String(r['Task']),
        site: String(r['Site name']),
        lat: toNum_(r['Site latitude']),
        lng: toNum_(r['Site longitude']),
        team: String(r['Team']),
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
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive();
    var sh = ensureSheet_(ss, CONFIG.TASKS_SHEET, TASK_HEADERS);
    var table = readTable_(CONFIG.TASKS_SHEET);
    var maxNum = 0;
    for (var i = 0; i < table.rows.length; i++) {
      var r = table.rows[i];
      if (t.updateId && String(r['Created from']) === String(t.updateId)) return String(r['Task ID']);
      var m = /^T-(\d+)$/.exec(String(r['Task ID']));
      if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
    }
    var id = 'T-' + ('00' + (maxNum + 1)).slice(-3);
    var team = worker.team && worker.team !== 'All' ? worker.team : String(t.team || '').trim();
    var values = {
      'Task ID': id, 'Task': title, 'Site name': String(t.site || '').trim(), 'Team': team,
      'Status': 'Not started', 'Created from': t.updateId || '',
      'Notes': Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd MMM HH:mm') + ' ' + worker.name + ': added from phone'
    };
    sh.appendRow(table.headers.map(function (h) { return values.hasOwnProperty(h) ? values[h] : ''; }));
    return id;
  } finally {
    lock.releaseLock();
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
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive();
    var sh = ensureSheet_(ss, CONFIG.PHOTOS_SHEET, PHOTO_HEADERS);
    if (u.updateId && alreadyLogged_(sh, PHOTO_HEADERS, u.updateId)) return { ok: true, duplicate: true };
    var received = new Date();
    var taken = validDate_(u.capturedAt) || received;
    var hasGps = u.lat != null && u.lng != null;

    var nearest = '', nearestM = '';
    if (hasGps) {
      var best = Infinity;
      readTable_(CONFIG.TASKS_SHEET).rows.forEach(function (r) {
        var lat = toNum_(r['Site latitude']), lng = toNum_(r['Site longitude']);
        if (lat === null || lng === null || r['Task ID'] === '') return;
        var d = distanceM_(u.lat, u.lng, lat, lng);
        if (d < best) { best = d; nearest = String(r['Task ID']) + ' ' + String(r['Task']); }
      });
      if (best <= CONFIG.NEAREST_JOB_MAX_M) nearestM = Math.round(best); else nearest = '';
    }

    var row = appendByHeader_(sh, {
      'Taken at': taken, 'Worker': worker.name, 'Team': worker.team,
      'Latitude': hasGps ? u.lat : '', 'Longitude': hasGps ? u.lng : '',
      'Street address': hasGps ? addressFor_(u.lat, u.lng) : '',
      'GPS accuracy (m)': hasGps && u.accuracy != null ? Math.round(u.accuracy) : '',
      'Nearest job': nearest, 'Distance to job (m)': nearestM,
      'Received at': received, 'Update ID': u.updateId || ''
    });
    if (hasGps) row.setFormula('Map', mapFormula_(u.lat, u.lng));
    row.setFormula('Photo link', linkFormula_(u.photoId, 'View photo'));
    row.setFormula('Photo preview', imageFormula_(u.photoId));
    sh.setRowHeight(row.row, 90);
    return { ok: true, nearest: nearest };
  } finally {
    lock.releaseLock();
  }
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

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive();
    var tasks = ss.getSheetByName(CONFIG.TASKS_SHEET);
    var table = readTable_(CONFIG.TASKS_SHEET);
    var idx = -1;
    for (var i = 0; i < table.rows.length; i++) {
      if (String(table.rows[i]['Task ID']) === String(u.taskId)) { idx = i; break; }
    }
    if (idx === -1) throw new Error('Task not found: ' + u.taskId);
    var log = ss.getSheetByName(CONFIG.LOG_SHEET);
    if (u.updateId && alreadyLogged_(log, LOG_HEADERS, u.updateId)) return { ok: true, duplicate: true };

    var rowNum = idx + 2;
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
      setF('Latest photo', linkFormula_(last, photoIds.length > 1 ? 'View photo (' + photoIds.length + ' new)' : 'View photo'));
      setF('Photo preview', imageFormula_(last));
      tasks.setRowHeight(rowNum, 90);
    }

    // --- Append to the log: one row per photo, or one row if no photos ---
    var entries = photoIds.length ? photoIds : [null];
    var address = hasGps ? addressFor_(u.lat, u.lng) : '';
    entries.forEach(function (pid, n) {
      var row = appendByHeader_(log, {
        'Timestamp': now, 'Task ID': u.taskId, 'Task': table.rows[idx]['Task'], 'Worker': worker.name,
        'Team': worker.team, 'Status': u.status, 'Note': n === 0 ? note : '',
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
    return { ok: true, time: Utilities.formatDate(now, Session.getScriptTimeZone(), 'd MMM HH:mm') };
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

function readTable_(sheetName) {
  var sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sh) throw new Error('Missing sheet "' + sheetName + '". Run Field Tracker > Set up sheets.');
  var values = sh.getDataRange().getValues();
  var headers = values.shift().map(function (h) { return String(h).trim(); });
  var rows = values.map(function (v) {
    var o = {};
    headers.forEach(function (h, i) { o[h] = v[i]; });
    return o;
  });
  return { headers: headers, rows: rows };
}

function findWorker_(name) {
  var rows = readTable_(CONFIG.WORKERS_SHEET).rows;
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i]['Name']).trim().toLowerCase() === String(name).trim().toLowerCase()) return rows[i];
  }
  return null;
}

function validDate_(ms) {
  var n = Number(ms);
  if (!n) return null;
  var d = new Date(n);
  // Ignore clock values far in the future (wrong phone clock).
  return isNaN(d.getTime()) || d.getTime() > Date.now() + 10 * 60 * 1000 ? null : d;
}

function alreadyLogged_(log, headers, updateId) {
  var col = headerCol_(log, 'Update ID');
  var last = log.getLastRow();
  if (last < 2 || col < 1) return false;
  return log.getRange(2, col, last - 1, 1).createTextFinder(String(updateId)).matchEntireCell(true).findNext() !== null;
}

/** Column number (1-based) of a header in the sheet's first row, or 0 if missing. */
function headerCol_(sh, header) {
  var lastCol = sh.getLastColumn();
  if (lastCol < 1) return 0;
  return sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String).indexOf(header) + 1;
}

/** Appends a row by column name, so it works whatever order the columns are in. */
function appendByHeader_(sh, values) {
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  sh.appendRow(headers.map(function (h) { return values.hasOwnProperty(h) ? values[h] : ''; }));
  var r = sh.getLastRow();
  return {
    row: r,
    setFormula: function (h, f) { var c = headers.indexOf(h) + 1; if (c > 0) sh.getRange(r, c).setFormula(f); }
  };
}

/** Street address for a GPS position (Google Maps), cached so repeat spots cost nothing. */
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
  [[CONFIG.TASKS_SHEET, 'Site latitude', 'Site longitude', 'Site address'],
   [CONFIG.LOG_SHEET, 'Latitude', 'Longitude', 'Street address'],
   [CONFIG.PHOTOS_SHEET, 'Latitude', 'Longitude', 'Street address']].forEach(function (t) {
    var sh = ss.getSheetByName(t[0]);
    if (!sh || sh.getLastRow() < 2) return;
    var cLat = headerCol_(sh, t[1]), cLng = headerCol_(sh, t[2]), cAddr = headerCol_(sh, t[3]);
    if (!cLat || !cLng || !cAddr) return;
    var n = sh.getLastRow() - 1;
    var lat = sh.getRange(2, cLat, n, 1).getValues(), lng = sh.getRange(2, cLng, n, 1).getValues();
    var addr = sh.getRange(2, cAddr, n, 1).getValues(), changed = false;
    for (var i = 0; i < n && filled < limit; i++) {
      if (String(addr[i][0]).trim() || toNum_(lat[i][0]) === null || toNum_(lng[i][0]) === null) continue;
      var a = addressFor_(lat[i][0], lng[i][0]);
      if (a) { addr[i][0] = a; filled++; changed = true; }
    }
    if (changed) sh.getRange(2, cAddr, n, 1).setValues(addr);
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

function linkFormula_(fileId, label) {
  return '=HYPERLINK("https://drive.google.com/file/d/' + fileId + '/view","' + label + '")';
}

function imageFormula_(fileId) {
  return '=IMAGE("https://drive.google.com/thumbnail?id=' + fileId + '&sz=w' + CONFIG.THUMB_SIZE + '")';
}
