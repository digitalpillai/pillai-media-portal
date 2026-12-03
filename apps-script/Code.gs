/**
 * Code.gs — the portal's API.
 *
 * The portal's web pages are hosted on GitHub Pages. They talk to this script by sending
 * small JSON messages (HTTP POST) to its Web app address. This script checks the login,
 * saves files into Google Drive, keeps the upload log in Google Sheets and builds reports.
 *
 * Deploy: Deploy ▸ New deployment ▸ Web app
 *   Execute as:      Me (the Google account that owns this script — its Drive stores the files)
 *   Who has access:  Anyone
 * Staff never sign in to Google; they use the portal logins created by the admin.
 */

/**
 * The only functions the web pages may call. Looked up by name when a request arrives
 * (Apps Script runs each file in turn, so they cannot be referenced here directly).
 */
var API_ACTIONS = ['apiLogin', 'apiResume', 'apiChangePassword', 'apiStartUpload', 'apiUploadChunk',
                   'apiUploadStatus', 'apiMyRecent', 'apiDashboard', 'apiEmployeeReport', 'apiUploadsLog',
                   'apiAdminData', 'apiSaveUser', 'apiBulkAddUsers', 'apiResetPassword', 'apiSaveLocation',
                   'apiDeleteUpload'];

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fn = API_ACTIONS.indexOf(req.action) >= 0 ? globalThis[req.action] : null;
    if (typeof fn !== 'function') throw new Error('Unknown request.');
    var args = Array.isArray(req.args) ? req.args : [];
    out = { ok: true, data: fn.apply(null, args) };
  } catch (err) {
    var msg = String(err && err.message || err);
    if (!/SESSION_EXPIRED|UPLOAD_EXPIRED|^DRIVE_/.test(msg)) console.warn(msg);
    out = { ok: false, error: msg };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Opening the Web app address in a browser just confirms the API is running. */
function doGet() {
  var ready = !!getProp_(PROP.SPREADSHEET_ID);
  return ContentService.createTextOutput(JSON.stringify({
    app: APP.NAME,
    status: ready ? 'running' : 'not set up — run setup() in the Apps Script editor',
    time: new Date().toISOString()
  })).setMimeType(ContentService.MimeType.JSON);
}
