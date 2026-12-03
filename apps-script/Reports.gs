/**
 * Reports.gs — the showroom dashboard and the employee report.
 * Managers see their own locations; admins see everything.
 */

var MAX_REPORT_DAYS = 400;

function checkRange_(from, to) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) throw new Error('Choose valid dates.');
  if (from > to) throw new Error('"From" date must be before "To" date.');
  if (daysBetween_(from, to) > MAX_REPORT_DAYS) throw new Error('Choose a range of at most ' + MAX_REPORT_DAYS + ' days.');
}

function scopeLocations_(user, locationId) {
  var locs = userLocations_(user);
  if (locationId) locs = locs.filter(function (l) { return l.id === locationId; });
  return locs;
}

/* ---------------- pure helpers (no Google services) ---------------- */

function listDates_(from, to) {
  var out = [], t = Date.parse(from + 'T00:00:00Z'), end = Date.parse(to + 'T00:00:00Z');
  for (; t <= end; t += 86400000) out.push(new Date(t).toISOString().slice(0, 10));
  return out;
}

var MONTHS_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function shortDate_(d) { return Number(d.slice(8, 10)) + ' ' + MONTHS_[Number(d.slice(5, 7)) - 1]; }

/** Period bucket for a date: day, ISO week (Mon–Sun) or calendar month. */
function periodOf_(dateStr, period) {
  if (period === 'month') {
    return { key: dateStr.slice(0, 7), label: MONTHS_[Number(dateStr.slice(5, 7)) - 1] + ' ' + dateStr.slice(0, 4) };
  }
  if (period === 'week') {
    var d = new Date(dateStr + 'T00:00:00Z');
    var dow = (d.getUTCDay() + 6) % 7;               // Mon = 0
    var mon = new Date(d.getTime() - dow * 86400000);
    var sun = new Date(mon.getTime() + 6 * 86400000);
    // ISO week number
    var th = new Date(mon.getTime() + 3 * 86400000);
    var wk = 1 + Math.floor((th.getTime() - Date.UTC(th.getUTCFullYear(), 0, 1)) / 86400000 / 7);
    var ms = mon.toISOString().slice(0, 10), ss = sun.toISOString().slice(0, 10);
    return { key: th.getUTCFullYear() + '-W' + (wk < 10 ? '0' : '') + wk,
             label: 'Wk ' + wk + ' (' + shortDate_(ms) + ' – ' + shortDate_(ss) + ')' };
  }
  return { key: dateStr, label: shortDate_(dateStr) + ' ' + dateStr.slice(0, 4) };
}

function listPeriods_(from, to, period) {
  var seen = {}, out = [];
  listDates_(from, to).forEach(function (d) {
    var p = periodOf_(d, period);
    if (!seen[p.key]) { seen[p.key] = 1; out.push(p); }
  });
  return out;
}

/**
 * Showroom (outlet) dashboard: photos and videos per outlet, per day / week / month.
 * rows: count records {date, locationId, loginId, category, mediaType, n, sizeMB}
 */
function aggregateDashboard_(rows, locs, categories, from, to, period) {
  period = period || 'day';
  var catLabels = categories.map(function (c) { return c.label; });
  var periods = listPeriods_(from, to, period);
  var keyOf = {};
  listDates_(from, to).forEach(function (d) { keyOf[d] = periodOf_(d, period).key; });
  function emptyCells() { var c = {}; periods.forEach(function (p) { c[p.key] = { p: 0, v: 0 }; }); return c; }

  var byLoc = {};
  locs.forEach(function (l) {
    var cats = {}; catLabels.forEach(function (c) { cats[c] = 0; });
    byLoc[l.id] = { id: l.id, name: l.name, city: l.city, photos: 0, videos: 0, total: 0, sizeMB: 0,
                    cats: cats, cells: emptyCells(), emp: {} };
  });
  var totals = { photos: 0, videos: 0, total: 0, sizeMB: 0 };
  var catTotals = {}; catLabels.forEach(function (c) { catTotals[c] = 0; });
  var periodTotals = emptyCells();
  var empAll = {};

  rows.forEach(function (r) {
    var b = byLoc[r.locationId];
    var k = keyOf[r.date];
    if (!b || !k) return; // outside this person's locations or the range
    var n = r.n == null ? 1 : r.n;
    var isVideo = r.mediaType === 'Video';
    b[isVideo ? 'videos' : 'photos'] += n; b.total += n; b.sizeMB += r.sizeMB;
    b.cats[r.category] = (b.cats[r.category] || 0) + n;
    b.cells[k][isVideo ? 'v' : 'p'] += n;
    b.emp[r.loginId] = (b.emp[r.loginId] || 0) + n;
    totals[isVideo ? 'videos' : 'photos'] += n; totals.total += n; totals.sizeMB += r.sizeMB;
    catTotals[r.category] = (catTotals[r.category] || 0) + n;
    periodTotals[k][isVideo ? 'v' : 'p'] += n;
    empAll[r.loginId] = (empAll[r.loginId] || 0) + n;
  });

  function countPos(o) { return Object.keys(o).filter(function (k) { return o[k] > 0; }).length; }
  var list = Object.keys(byLoc).map(function (k) {
    var b = byLoc[k];
    b.employees = countPos(b.emp); delete b.emp;
    b.sizeMB = Math.round(b.sizeMB);
    return b;
  });
  list.sort(function (a, b) { return b.total - a.total || a.name.localeCompare(b.name); });
  totals.sizeMB = Math.round(totals.sizeMB);

  return {
    from: from, to: to, period: period, periods: periods, categories: catLabels,
    locations: list,
    totals: totals, catTotals: catTotals, periodTotals: periodTotals,
    activeLocations: list.filter(function (b) { return b.total > 0; }).length,
    idleLocations: list.filter(function (b) { return b.total <= 0; }).map(function (b) { return b.name; }),
    activeEmployees: countPos(empAll)
  };
}

/**
 * Employee report: uploads per person per day / week / month.
 * users: [{loginId,name,locations:[ids],role,active}] — people in scope who uploaded nothing
 * are still listed (with zeros) so gaps are visible.
 */
function aggregateEmployees_(rows, users, locs, from, to, period) {
  var periods = listPeriods_(from, to, period);
  var locIds = {}; locs.forEach(function (l) { locIds[l.id] = l.name; });
  var people = {};

  function person(loginId, name) {
    if (!people[loginId]) {
      var cells = {};
      periods.forEach(function (p) { cells[p.key] = { p: 0, v: 0 }; });
      people[loginId] = { loginId: loginId, name: name || loginId, cells: cells, photos: 0, videos: 0,
                          total: 0, locations: {}, lastUpload: '' };
    }
    return people[loginId];
  }

  users.forEach(function (u) {
    if (!u.active || u.role === 'admin') return;
    var inScope = u.locations.indexOf('ALL') >= 0 || u.locations.some(function (id) { return locIds[id]; });
    if (inScope) {
      var p = person(u.loginId, u.name);
      u.locations.forEach(function (id) { if (locIds[id]) p.locations[locIds[id]] = 1; });
    }
  });

  rows.forEach(function (r) {
    if (!locIds[r.locationId]) return;
    var p = person(r.loginId, r.employee);
    var k = periodOf_(r.date, period).key;
    if (!p.cells[k]) return;
    var n = r.n == null ? 1 : r.n;
    var v = r.mediaType === 'Video';
    p.cells[k][v ? 'v' : 'p'] += n;
    p[v ? 'videos' : 'photos'] += n; p.total += n;
    p.locations[r.locationName] = 1;
    if (n > 0 && r.date > p.lastUpload) p.lastUpload = r.date;
  });

  var list = Object.keys(people).map(function (k) {
    var p = people[k]; p.locations = Object.keys(p.locations).sort(); return p;
  });
  list.sort(function (a, b) { return b.total - a.total || a.name.localeCompare(b.name); });

  var colTotals = {};
  periods.forEach(function (pd) {
    colTotals[pd.key] = { p: 0, v: 0 };
    list.forEach(function (p) { colTotals[pd.key].p += p.cells[pd.key].p; colTotals[pd.key].v += p.cells[pd.key].v; });
  });

  return { from: from, to: to, period: period, periods: periods, employees: list, colTotals: colTotals,
           zeroUploaders: list.filter(function (p) { return p.total <= 0; }).length };
}

/* ---------------- public API ---------------- */

function cleanPeriod_(p) { return ['day', 'week', 'month'].indexOf(p) >= 0 ? p : 'day'; }

function checkPeriodRange_(from, to, period) {
  checkRange_(from, to);
  if (period === 'day' && daysBetween_(from, to) > 62) {
    throw new Error('For a day-wise report choose at most 62 days, or switch to week-wise / month-wise.');
  }
}

function apiDashboard(token, q) {
  var user = requireUser_(token, ['manager', 'admin']);
  q = q || {};
  var period = cleanPeriod_(q.period);
  var from = q.from || todayStr_(), to = q.to || from;
  checkPeriodRange_(from, to, period);
  var locs = scopeLocations_(user, q.locationId);
  return aggregateDashboard_(readCounts_(from, to), locs, APP.CATEGORIES, from, to, period);
}

function apiEmployeeReport(token, q) {
  var user = requireUser_(token, ['manager', 'admin']);
  q = q || {};
  var from = q.from, to = q.to, period = cleanPeriod_(q.period);
  checkPeriodRange_(from, to, period);
  var locs = scopeLocations_(user, q.locationId);
  return aggregateEmployees_(readCounts_(from, to), getUsers_(), locs, from, to, period);
}

/** Individual uploads with Drive links, for checking and correcting (max 31 days at a time). */
function apiUploadsLog(token, q) {
  var user = requireUser_(token, ['manager', 'admin']);
  q = q || {};
  var from = q.from || todayStr_(), to = q.to || from;
  checkRange_(from, to);
  if (daysBetween_(from, to) > 31) throw new Error('For the list of individual uploads choose at most 31 days.');
  var locIds = {}; scopeLocations_(user, q.locationId).forEach(function (l) { locIds[l.id] = 1; });
  var rows = readUploads_(from, to).filter(function (r) {
    return locIds[r.locationId] &&
      (!q.category || r.category === q.category) &&
      (!q.loginId || r.loginId === String(q.loginId).toLowerCase()) &&
      (!q.mediaType || r.mediaType === q.mediaType);
  });
  rows.sort(function (a, b) { return a.uploadedAt < b.uploadedAt ? 1 : -1; });
  var total = rows.length;
  var limit = q.forExport ? 50000 : 1000;
  return {
    total: total,
    items: rows.slice(0, limit).map(function (r) {
      return { ref: r._year + ':' + r._row + ':' + r.id, uploadedAt: r.uploadedAt, date: r.date,
               location: r.locationName, category: r.category, mediaType: r.mediaType,
               fileName: r.fileName, sizeMB: r.sizeMB, loginId: r.loginId, employee: r.employee,
               description: r.description, url: r.url, fileId: r.fileId };
    })
  };
}
