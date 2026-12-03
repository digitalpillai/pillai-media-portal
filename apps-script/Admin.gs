/**
 * Admin.gs — managing logins and locations from inside the portal.
 * Admin only (managers can view reports but cannot change users).
 */

function publicUser_(u) {
  return { loginId: u.loginId, name: u.name, phone: u.phone, email: u.email, role: u.role,
           locations: u.locations, active: u.active, mustChange: u.mustChange, lastLogin: u.lastLogin };
}

function apiAdminData(token) {
  requireUser_(token, ['admin']);
  return {
    users: getUsers_().map(publicUser_).sort(function (a, b) { return a.name.localeCompare(b.name); }),
    locations: getLocations_().map(function (l) {
      return { id: l.id, name: l.name, city: l.city, channel: l.channel, type: l.type, active: l.active, address: l.address };
    }),
    roles: APP.ROLES
  };
}

function cleanLoginId_(s) {
  var id = String(s || '').trim().toLowerCase();
  if (!/^[a-z0-9][a-z0-9._-]{2,30}$/.test(id)) {
    throw new Error('Login ID "' + s + '" must be 3–31 letters/numbers (dots, dashes and underscores allowed), no spaces.');
  }
  return id;
}

function cleanLocations_(list) {
  var valid = {};
  getLocations_().forEach(function (l) { valid[l.id] = 1; });
  var arr = (Array.isArray(list) ? list : String(list || '').split(/[,;\s]+/))
    .map(function (s) { return String(s).trim().toUpperCase(); }).filter(String);
  if (arr.indexOf('ALL') >= 0) return ['ALL'];
  arr.forEach(function (id) { if (!valid[id]) throw new Error('Unknown location ID: ' + id); });
  return arr;
}

/**
 * Create or update one user.
 * u: {loginId, name, phone, email, role, locations:[ids]|'ALL', active, isNew}
 * Returns { tempPassword } for new users.
 */
function apiSaveUser(token, u) {
  var admin = requireUser_(token, ['admin']);
  var r = saveUser_(u);
  audit_(admin.loginId, u.isNew ? 'USER_CREATED' : 'USER_UPDATED', r.loginId);
  return r;
}

function saveUser_(u) {
  var loginId = cleanLoginId_(u.loginId);
  var name = String(u.name || '').trim();
  if (!name) throw new Error('Enter a name for ' + loginId + '.');
  var role = String(u.role || 'uploader').toLowerCase();
  if (APP.ROLES.indexOf(role) < 0) throw new Error('Unknown role: ' + role);
  var locs = role === 'admin' ? ['ALL'] : cleanLocations_(u.locations);
  if (!locs.length) throw new Error('Assign at least one location to ' + loginId + '.');

  var existing = findUser_(loginId);
  var sh = db_().getSheetByName(SHEETS.USERS);
  if (u.isNew) {
    if (existing) throw new Error('Login ID "' + loginId + '" already exists.');
    var temp = generateTempPassword_();
    var salt = Utilities.getUuid();
    sh.appendRow([loginId, name, String(u.phone || ''), String(u.email || ''), role, locs.join(','), true,
                  hashPassword_(temp, salt), salt, true, new Date(), '']);
    invalidateCaches_();
    return { loginId: loginId, name: name, tempPassword: temp };
  }
  if (!existing) throw new Error('User not found: ' + loginId);
  if (existing.loginId === 'admin' && (role !== 'admin' || u.active === false)) {
    throw new Error('The main "admin" login cannot be disabled or demoted.');
  }
  updateUserCells_(loginId, {
    Name: name, Phone: String(u.phone || ''), Email: String(u.email || ''), Role: role,
    Locations: locs.join(','), Active: u.active !== false
  });
  return { loginId: loginId, name: name };
}

/**
 * Add many users at once. Each line: loginId, name, phone, role, locationIDs (separated by space or ;)
 * Example: ravi.tnj, Ravi Kumar, 9876543210, uploader, L24 L25
 */
function apiBulkAddUsers(token, text) {
  var admin = requireUser_(token, ['admin']);
  var lines = String(text || '').split(/\r?\n/).map(function (l) { return l.trim(); }).filter(String);
  if (!lines.length) throw new Error('Paste at least one line.');
  if (lines.length > 300) throw new Error('Add at most 300 users at a time.');
  var created = [], errors = [];
  lines.forEach(function (line, i) {
    var p = line.split(',').map(function (s) { return s.trim(); });
    if (i === 0 && /login/i.test(p[0])) return; // header row
    try {
      created.push(saveUser_({ isNew: true, loginId: p[0], name: p[1], phone: p[2], role: p[3] || 'uploader',
                               locations: (p[4] || '').split(/[\s;|]+/) }));
    } catch (e) {
      errors.push('Line ' + (i + 1) + ': ' + e.message);
    }
  });
  audit_(admin.loginId, 'BULK_USERS', created.length + ' created, ' + errors.length + ' errors');
  return { created: created, errors: errors };
}

function apiResetPassword(token, loginId) {
  var admin = requireUser_(token, ['admin']);
  var u = findUser_(loginId);
  if (!u) throw new Error('User not found.');
  var temp = generateTempPassword_();
  setPasswordFor_(u.loginId, temp, true);
  CacheService.getScriptCache().remove('fail_' + u.loginId);
  audit_(admin.loginId, 'PASSWORD_RESET', u.loginId);
  return { loginId: u.loginId, name: u.name, tempPassword: temp };
}

/** l: {id, name, city, channel, type, active, address, isNew} */
function apiSaveLocation(token, l) {
  var admin = requireUser_(token, ['admin']);
  var name = String(l.name || '').trim();
  if (!name) throw new Error('Enter the location name.');
  var sh = db_().getSheetByName(SHEETS.LOCATIONS);
  var locs = getLocations_();
  if (l.isNew) {
    var max = 0;
    locs.forEach(function (x) { var n = Number(String(x.id).replace(/\D/g, '')); if (n > max) max = n; });
    var id = 'L' + (max + 1 < 10 ? '0' : '') + (max + 1);
    sh.appendRow([id, name, String(l.city || ''), String(l.channel || ''), String(l.type || ''), true, String(l.address || '')]);
    invalidateCaches_();
    audit_(admin.loginId, 'LOCATION_CREATED', id + ' ' + name);
    return { id: id };
  }
  var cur = findLocation_(l.id);
  if (!cur) throw new Error('Location not found.');
  sh.getRange(cur.row, 2, 1, 6).setValues([[name, String(l.city || ''), String(l.channel || ''),
                                            String(l.type || ''), l.active !== false, String(l.address || '')]]);
  invalidateCaches_();
  audit_(admin.loginId, 'LOCATION_UPDATED', cur.id + ' ' + name);
  // Note: existing Drive folders keep their old name; new uploads go to a folder with the new name.
  return { id: cur.id };
}

/**
 * Removes a wrong upload: the file goes to Drive trash (restorable for 30 days)
 * and the log line is marked Deleted so it no longer counts in reports.
 */
function apiDeleteUpload(token, ref) {
  var admin = requireUser_(token, ['admin']);
  var parts = String(ref).split(':');
  var sh = logSheet_(Number(parts[0]), false);
  var row = Number(parts[1]);
  if (!sh || !(row >= 2)) throw new Error('Upload not found.');
  var vals = sh.getRange(row, 1, 1, UPLOAD_COLS.length).getValues()[0];
  if (String(vals[0]) !== parts[2]) throw new Error('Upload not found — refresh and try again.');
  if (String(vals[16]) === 'Deleted') return true;
  try { DriveApp.getFileById(String(vals[14])).setTrashed(true); } catch (e) { /* already gone */ }
  sh.getRange(row, UPLOAD_COLS.indexOf('Status') + 1).setValue('Deleted');
  unsummarize_(rawRecord_(vals, Number(parts[0]), row));
  audit_(admin.loginId, 'UPLOAD_DELETED', vals[8]);
  return true;
}
