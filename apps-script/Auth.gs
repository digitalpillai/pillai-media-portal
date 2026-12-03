/**
 * Auth.gs — login IDs, passwords and signed session tokens.
 *
 * Passwords are never stored: only a salted, repeatedly-hashed fingerprint.
 * A successful login returns a token signed with a secret only this script knows;
 * every later call sends the token back and is checked here.
 */

var HASH_ROUNDS = 300;

function hashPassword_(password, salt) {
  var h = salt + '|' + password;
  var bytes = null;
  for (var i = 0; i < HASH_ROUNDS; i++) {
    bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
      bytes ? Utilities.base64Encode(bytes) + h : h, Utilities.Charset.UTF_8);
  }
  return Utilities.base64Encode(bytes);
}

function constantTimeEquals_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

/** Easy-to-read temporary password, e.g. "Kite-4827-Moon". */
function generateTempPassword_() {
  var words = ['Kite', 'Moon', 'Rose', 'Lake', 'Star', 'Tree', 'Wave', 'Bell', 'Leaf', 'Rain',
               'Sun', 'Hill', 'Ruby', 'Jade', 'Gold', 'Blue', 'Lime', 'Teal', 'Pine', 'Mint'];
  function pick() { return words[Math.floor(Math.random() * words.length)]; }
  var n = String(1000 + Math.floor(Math.random() * 9000));
  return pick() + '-' + n + '-' + pick();
}

function setPasswordFor_(loginId, password, mustChange) {
  var salt = Utilities.getUuid();
  updateUserCells_(loginId, {
    PasswordHash: hashPassword_(password, salt),
    Salt: salt,
    MustChangePassword: !!mustChange
  });
}

/* ---------------- tokens ---------------- */

function b64url_(s) {
  return Utilities.base64EncodeWebSafe(s, Utilities.Charset.UTF_8).replace(/=+$/, '');
}

function sign_(payload) {
  var secret = getProp_(PROP.TOKEN_SECRET);
  if (!secret) throw new Error('The portal is not set up yet. Run setup() in the Apps Script editor.');
  var sig = Utilities.computeHmacSha256Signature(payload, secret, Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '');
}

function issueToken_(user) {
  var payload = b64url_(JSON.stringify({
    u: user.loginId,
    r: user.role,
    // Tie the token to the current password: changing/resetting it logs out old sessions.
    p: user.hash.slice(0, 10),
    e: Date.now() + APP.SESSION_HOURS * 3600 * 1000
  }));
  return payload + '.' + sign_(payload);
}

/** Validates a token and returns the live user record, or throws. */
function requireUser_(token, roles) {
  if (!token || String(token).indexOf('.') < 0) throw new Error('SESSION_EXPIRED');
  var parts = String(token).split('.');
  if (!constantTimeEquals_(sign_(parts[0]), parts[1])) throw new Error('SESSION_EXPIRED');
  var data;
  try {
    var padded = parts[0] + '==='.slice((parts[0].length + 3) % 4);
    data = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(padded)).getDataAsString());
  } catch (e) { throw new Error('SESSION_EXPIRED'); }
  if (!data.e || Date.now() > data.e) throw new Error('SESSION_EXPIRED');
  var user = findUser_(data.u);
  if (!user || !user.active || user.hash.slice(0, 10) !== data.p) throw new Error('SESSION_EXPIRED');
  if (roles && roles.indexOf(user.role) < 0) throw new Error('You do not have access to this section.');
  return user;
}

/* ---------------- public API (called from the browser) ---------------- */

function apiLogin(loginId, password) {
  loginId = String(loginId || '').trim().toLowerCase();
  password = String(password || '');
  if (!loginId || !password) throw new Error('Enter your login ID and password.');

  var cache = CacheService.getScriptCache();
  var failKey = 'fail_' + loginId;
  var fails = Number(cache.get(failKey) || 0);
  if (fails >= APP.MAX_FAILED_LOGINS) {
    throw new Error('Too many wrong attempts. Please wait 15 minutes or ask the admin to reset your password.');
  }

  var user = findUser_(loginId);
  var ok = user && user.active && user.salt && constantTimeEquals_(hashPassword_(password, user.salt), user.hash);
  if (!ok) {
    cache.put(failKey, String(fails + 1), 15 * 60);
    audit_(loginId, 'LOGIN_FAILED', '');
    throw new Error(user && !user.active ? 'This login has been disabled. Contact the admin.'
                                         : 'Login ID or password is incorrect.');
  }
  cache.remove(failKey);
  try { updateUserCells_(loginId, { LastLogin: new Date() }); } catch (e) {}
  return sessionPayload_(user);
}

function sessionPayload_(user) {
  return {
    token: issueToken_(user),
    mustChange: user.mustChange,
    user: { loginId: user.loginId, name: user.name, role: user.role },
    locations: userLocations_(user).map(function (l) { return { id: l.id, name: l.name, city: l.city }; }),
    categories: APP.CATEGORIES,
    today: todayStr_(),
    limits: {
      maxFileBytes: APP.MAX_FILE_BYTES,
      maxFiles: APP.MAX_FILES_PER_BATCH,
      chunkBytes: APP.CHUNK_BYTES,
      maxBackdateDays: user.role === 'admin' ? 3650 : APP.MAX_BACKDATE_DAYS,
      minPassword: APP.MIN_PASSWORD_LENGTH,
      extensions: APP.ALLOWED_EXTENSIONS
    },
    appName: APP.NAME
  };
}

/** Re-opens a saved session (e.g. after refreshing the page). */
function apiResume(token) {
  var user = requireUser_(token);
  var p = sessionPayload_(user);
  p.token = token; // keep the original expiry
  return p;
}

function apiChangePassword(token, currentPassword, newPassword) {
  var user = requireUser_(token);
  if (!constantTimeEquals_(hashPassword_(String(currentPassword || ''), user.salt), user.hash)) {
    throw new Error('Your current password is not correct.');
  }
  newPassword = String(newPassword || '');
  if (newPassword.length < APP.MIN_PASSWORD_LENGTH) {
    throw new Error('New password must be at least ' + APP.MIN_PASSWORD_LENGTH + ' characters.');
  }
  if (!/[A-Za-z]/.test(newPassword) || !/[0-9]/.test(newPassword)) {
    throw new Error('New password must contain both letters and numbers.');
  }
  if (newPassword === currentPassword) throw new Error('Choose a password different from the current one.');
  setPasswordFor_(user.loginId, newPassword, false);
  audit_(user.loginId, 'PASSWORD_CHANGED', '');
  return sessionPayload_(findUser_(user.loginId));
}
