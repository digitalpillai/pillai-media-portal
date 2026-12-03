/**
 * Data.gs — reading and writing the database spreadsheet.
 * Users and locations are cached for a few minutes so logins and uploads stay fast.
 */

var CACHE_TTL = 300; // seconds

function db_() {
  var id = getProp_(PROP.SPREADSHEET_ID);
  if (!id) throw new Error('The portal is not set up yet. Run setup() in the Apps Script editor.');
  return SpreadsheetApp.openById(id);
}

function invalidateCaches_() {
  CacheService.getScriptCache().removeAll(['users_v1', 'locations_v1']);
}

function readTable_(sheetName, cols) {
  var sh = db_().getSheetByName(sheetName);
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, cols.length).getValues();
  return values.map(function (row, i) {
    var o = { _row: i + 2 };
    cols.forEach(function (c, j) { o[c] = row[j]; });
    return o;
  });
}

function truthy_(v) {
  if (v === true) return true;
  var s = String(v).trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === 'y' || s === '1';
}

/* ---------------- Users ---------------- */

function getUsers_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('users_v1');
  if (hit) return JSON.parse(hit);
  var users = readTable_(SHEETS.USERS, USER_COLS).filter(function (u) { return String(u.LoginID).trim(); })
    .map(function (u) {
      return {
        row: u._row,
        loginId: String(u.LoginID).trim().toLowerCase(),
        name: String(u.Name || ''),
        phone: String(u.Phone || ''),
        email: String(u.Email || ''),
        role: String(u.Role || 'uploader').trim().toLowerCase(),
        locations: String(u.Locations || '').split(',').map(function (s) { return s.trim(); }).filter(String),
        active: truthy_(u.Active),
        hash: String(u.PasswordHash || ''),
        salt: String(u.Salt || ''),
        mustChange: truthy_(u.MustChangePassword),
        lastLogin: u.LastLogin ? new Date(u.LastLogin).toISOString() : ''
      };
    });
  try { cache.put('users_v1', JSON.stringify(users), CACHE_TTL); } catch (e) { /* too large to cache — fine */ }
  return users;
}

function findUser_(loginId) {
  loginId = String(loginId || '').trim().toLowerCase();
  var users = getUsers_();
  for (var i = 0; i < users.length; i++) if (users[i].loginId === loginId) return users[i];
  return null;
}

function updateUserCells_(loginId, changes) {
  var u = findUser_(loginId);
  if (!u) throw new Error('User not found: ' + loginId);
  var sh = db_().getSheetByName(SHEETS.USERS);
  Object.keys(changes).forEach(function (col) {
    var idx = USER_COLS.indexOf(col);
    if (idx < 0) throw new Error('Unknown column ' + col);
    sh.getRange(u.row, idx + 1).setValue(changes[col]);
  });
  invalidateCaches_();
}

/* ---------------- Locations ---------------- */

function getLocations_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('locations_v1');
  if (hit) return JSON.parse(hit);
  var locs = readTable_(SHEETS.LOCATIONS, LOCATION_COLS).filter(function (l) { return String(l.LocationID).trim(); })
    .map(function (l) {
      return {
        row: l._row,
        id: String(l.LocationID).trim(),
        name: String(l.Name),
        city: String(l.City || ''),
        channel: String(l.Channel || ''),
        type: String(l.Type || ''),
        active: truthy_(l.Active),
        address: String(l.Address || '')
      };
    });
  locs.sort(function (a, b) { return a.name.localeCompare(b.name); });
  cache.put('locations_v1', JSON.stringify(locs), CACHE_TTL);
  return locs;
}

function findLocation_(id) {
  var locs = getLocations_();
  for (var i = 0; i < locs.length; i++) if (locs[i].id === id) return locs[i];
  return null;
}

/** Locations a user may upload to / see reports for. */
function userLocations_(user) {
  var all = getLocations_().filter(function (l) { return l.active; });
  if (user.role === 'admin' || user.locations.indexOf('ALL') >= 0) return all;
  return all.filter(function (l) { return user.locations.indexOf(l.id) >= 0; });
}

/* ---------------- Upload log ----------------
 *
 * Every upload is one row in the log for its activity year. Each year has its own
 * spreadsheet ("Pillai Media Portal — Upload log 2027"), so no file ever gets near
 * Google's 10-million-cell limit. (Installs from before this change keep using their
 * Uploads_YYYY tab inside the database for that year.)
 *
 * Rows are always appended in upload-time order, and an activity date is never later
 * than its upload date. Readers use a binary search on UploadedAt to jump straight to
 * the rows they need instead of reading the whole year.
 */

var LOG_MEMO_ = {};

function logSheet_(year, create) {
  if (LOG_MEMO_[year]) return LOG_MEMO_[year];
  var legacy = db_().getSheetByName(SHEETS.UPLOADS_PREFIX + year);
  if (legacy) return (LOG_MEMO_[year] = legacy);
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(PROP.LOG_PREFIX + year);
  if (!id) {
    if (!create) return null;
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      id = props.getProperty(PROP.LOG_PREFIX + year);
      if (!id) {
        var ss = SpreadsheetApp.create('Pillai Media Portal — Upload log ' + year);
        id = ss.getId();
        ensureSheet_(ss, SHEETS.UPLOADS_LOG_TAB, UPLOAD_COLS);
        var s1 = ss.getSheetByName('Sheet1');
        if (s1) ss.deleteSheet(s1);
        try { DriveApp.getFileById(id).moveTo(DriveApp.getFolderById(getProp_(PROP.ROOT_FOLDER_ID))); } catch (e) {}
        props.setProperty(PROP.LOG_PREFIX + year, id);
      }
    } finally {
      lock.releaseLock();
    }
  }
  var sh = SpreadsheetApp.openById(id).getSheetByName(SHEETS.UPLOADS_LOG_TAB);
  return (LOG_MEMO_[year] = sh);
}

function appendUploadRow_(rec) {
  var year = Number(String(rec.ActivityDate).slice(0, 4)) || new Date().getFullYear();
  var sh = logSheet_(year, true);
  var row = UPLOAD_COLS.map(function (c) { return rec[c] === undefined ? '' : rec[c]; });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
}

function rawRecord_(r, year, row) {
  var up = r[1] instanceof Date ? r[1] : new Date(r[1]);
  return {
    id: String(r[0]),
    uploadedAt: isNaN(up) ? '' : up.toISOString(),
    uploadDay: isNaN(up) ? '' : Utilities.formatDate(up, APP.TIMEZONE, 'yyyy-MM-dd'),
    date: normDate_(r[2]),
    locationId: String(r[3]),
    locationName: String(r[4]),
    city: String(r[5]),
    category: String(r[6]),
    mediaType: String(r[7]),
    fileName: String(r[8]),
    sizeMB: Number(r[9]) || 0,
    loginId: String(r[11]),
    employee: String(r[12]),
    description: String(r[13]),
    fileId: String(r[14]),
    url: String(r[15]),
    n: 1,
    _year: year,
    _row: row
  };
}

/**
 * Raw upload rows uploaded in [startInstant, endInstant) from the log sheets of years
 * y1..y2 (endInstant may be null = up to now). Deleted rows are skipped.
 */
function readRawWindow_(startInstant, endInstant, y1, y2) {
  var out = [];
  for (var y = y1; y <= y2; y++) {
    var sh = logSheet_(y, false);
    if (!sh) continue;
    var last = sh.getLastRow();
    if (last < 2) continue;
    var start = firstRowAtOrAfter_(sh, 2, startInstant.getTime(), last, instantOf_);
    var stop = endInstant ? firstRowAtOrAfter_(sh, 2, endInstant.getTime(), last, instantOf_) - 1 : last;
    if (start > stop) continue;
    var values = sh.getRange(start, 1, stop - start + 1, UPLOAD_COLS.length).getValues();
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][16]) === 'Deleted') continue;
      out.push(rawRecord_(values[i], y, start + i));
    }
  }
  return out;
}

/**
 * Individual uploads whose ActivityDate is in [from, to] (yyyy-MM-dd, inclusive).
 * opts.byUploaded: filter on the upload date instead.
 * opts.uploadedFrom: ignore rows uploaded before that day (yyyy-MM-dd).
 */
function readUploads_(from, to, opts) {
  opts = opts || {};
  var startDay = from;
  if (opts.uploadedFrom && opts.uploadedFrom > startDay) startDay = opts.uploadedFrom;
  var y1 = Number(from.slice(0, 4)) - (opts.byUploaded ? 1 : 0);
  var y2 = Number(to.slice(0, 4));
  var end = opts.byUploaded ? istMidnight_(addDaysStr_(to, 1)) : null;
  return readRawWindow_(istMidnight_(startDay), end, y1, y2).filter(function (r) {
    var key = opts.byUploaded ? r.uploadDay : r.date;
    return key >= from && key <= to;
  });
}

/**
 * Upload COUNTS for activity dates in [from, to], for the dashboard and reports.
 * Days up to the last nightly summary come from the small Summary tab; anything
 * uploaded after that comes from the raw log. Each record has n (a count) and sizeMB.
 */
function readCounts_(from, to) {
  var through = getProp_(PROP.SUMMARIZED_THROUGH);
  var out = [];
  if (through && through >= from) {
    var sh = db_().getSheetByName(SHEETS.SUMMARY);
    var last = sh ? sh.getLastRow() : 0;
    if (last >= 2) {
      var start = firstRowAtOrAfter_(sh, 1, from, last, normDate_);
      if (start <= last) {
        var vals = sh.getRange(start, 1, last - start + 1, SUMMARY_COLS.length).getValues();
        for (var i = 0; i < vals.length; i++) {
          var v = vals[i], d = normDate_(v[1]);
          if (d < from || d > to) continue;
          out.push({ date: d, locationId: String(v[2]), locationName: String(v[3]), loginId: String(v[4]),
                     employee: String(v[5]), category: String(v[6]), mediaType: String(v[7]),
                     n: Number(v[8]) || 0, sizeMB: Number(v[9]) || 0 });
        }
      }
    }
  }
  var rawFrom = through ? addDaysStr_(through, 1) : from;
  return out.concat(readUploads_(from, to, { uploadedFrom: rawFrom }));
}

/* ---------------- Nightly summary ----------------
 * buildDailySummary() runs every night at about 1 am (installed by setup()).
 * It adds up each finished upload day into the Summary tab: one row per
 * activity date + location + employee + category + photo/video.
 */

function summarySheet_() {
  return ensureSheet_(db_(), SHEETS.SUMMARY, SUMMARY_COLS);
}

function buildDailySummary(budgetMs) {
  // When run by the nightly trigger the first argument is an event object, not a number.
  var budget = typeof budgetMs === 'number' ? budgetMs : 240000;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    var started = Date.now();
    var props = PropertiesService.getScriptProperties();
    var yesterday = addDaysStr_(todayStr_(), -1);
    var done = props.getProperty(PROP.SUMMARIZED_THROUGH);
    if (!done) {
      var first = firstUploadDay_();
      done = first ? addDaysStr_(first, -1) : yesterday;
      props.setProperty(PROP.SUMMARIZED_THROUGH, done);
    }
    var sh = summarySheet_();
    while (done < yesterday && Date.now() - started < budget) {
      var day = addDaysStr_(done, 1);
      var y = Number(day.slice(0, 4));
      var raw = readRawWindow_(istMidnight_(day), istMidnight_(addDaysStr_(day, 1)), y - 1, y);
      var rows = summarizeRaw_(raw, day);
      if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, SUMMARY_COLS.length).setValues(rows);
      props.setProperty(PROP.SUMMARIZED_THROUGH, day);
      done = day;
    }
  } finally {
    lock.releaseLock();
  }
}

/** Pure: raw rows of one upload day → Summary rows. */
function summarizeRaw_(raw, day) {
  var agg = {}, order = [];
  raw.forEach(function (r) {
    var k = [r.date, r.locationId, r.loginId, r.category, r.mediaType].join('|');
    if (!agg[k]) { agg[k] = [day, r.date, r.locationId, r.locationName, r.loginId, r.employee, r.category, r.mediaType, 0, 0]; order.push(k); }
    agg[k][8] += 1;
    agg[k][9] = Math.round((agg[k][9] + r.sizeMB) * 100) / 100;
  });
  return order.map(function (k) { return agg[k]; });
}

function firstUploadDay_() {
  var best = '';
  var y0 = new Date().getFullYear();
  for (var y = y0 - 3; y <= y0 + 1; y++) {
    var sh = logSheet_(y, false);
    if (!sh || sh.getLastRow() < 2) continue;
    var v = sh.getRange(2, 2).getValue();
    var d = Utilities.formatDate(v instanceof Date ? v : new Date(v), APP.TIMEZONE, 'yyyy-MM-dd');
    if (!best || d < best) best = d;
  }
  return best;
}

/** Called when an upload is deleted, so the nightly totals stay correct. */
function unsummarize_(rec) {
  var through = getProp_(PROP.SUMMARIZED_THROUGH);
  if (!through || rec.uploadDay > through) return; // not summarised yet: the raw row is simply skipped
  var sh = summarySheet_();
  sh.appendRow([rec.uploadDay, rec.date, rec.locationId, rec.locationName, rec.loginId, rec.employee,
                rec.category, rec.mediaType, -1, -rec.sizeMB]);
}

/* ---------------- small helpers ---------------- */

/** yyyy-MM-dd → the Date at 00:00 India time. */
function istMidnight_(dateStr) {
  return new Date(dateStr + 'T00:00:00+05:30');
}

function addDaysStr_(d, n) {
  return new Date(Date.parse(d + 'T00:00:00Z') + n * 86400000).toISOString().slice(0, 10);
}

function instantOf_(v) {
  var t = v instanceof Date ? v.getTime() : Date.parse(v);
  return isNaN(t) ? -Infinity : t;
}

/** Binary search: first row (≥2) whose column value, mapped by keyFn, is ≥ target. */
function firstRowAtOrAfter_(sh, col, target, last, keyFn) {
  var lo = 2, hi = last + 1;
  while (lo < hi) {
    var mid = Math.floor((lo + hi) / 2);
    var k = keyFn(sh.getRange(mid, col).getValue());
    if (k < target) lo = mid + 1; else hi = mid;
  }
  return lo;
}

/** Sheets may turn "2026-11-26" into a Date — normalise back to yyyy-MM-dd. */
function normDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, APP.TIMEZONE, 'yyyy-MM-dd');
  return String(v).slice(0, 10);
}

function audit_(loginId, action, details) {
  try {
    var sh = db_().getSheetByName(SHEETS.AUDIT);
    if (sh) sh.appendRow([new Date(), loginId, action, details || '']);
  } catch (e) { /* never block the user over an audit line */ }
}

function todayStr_() {
  return Utilities.formatDate(new Date(), APP.TIMEZONE, 'yyyy-MM-dd');
}
