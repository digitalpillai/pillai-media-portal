/**
 * Upload.gs — sends files straight into Google Drive in 4 MB pieces.
 *
 * Why pieces: phones on 4G drop connections. Each piece is acknowledged by Drive,
 * so a dropped connection only re-sends one piece, and videos of any length
 * (up to APP.MAX_FILE_BYTES) get through.
 *
 * Folder layout in Drive:
 *   Pillai Media Uploads / <Location> / <Category> / <YYYY-MM> / <file>
 * File names carry everything needed to find them later in Drive search:
 *   2026-11-26_L24_DELIVERY_ravi_153012_IMG_1234.jpg
 */

var DRIVE_UPLOAD_URL = 'https://www.googleapis.com/upload/drive/v3/files' +
                       '?uploadType=resumable&supportsAllDrives=true&fields=id,name,mimeType,size';

function extOf_(name) {
  var m = /\.([A-Za-z0-9]+)$/.exec(String(name || ''));
  return m ? m[1].toLowerCase() : '';
}

function mediaTypeOf_(mime, name) {
  mime = String(mime || '').toLowerCase();
  if (mime.indexOf('video/') === 0) return 'Video';
  if (mime.indexOf('image/') === 0) return 'Photo';
  var ext = extOf_(name);
  return ['mp4', 'mov', 'm4v', '3gp', 'avi', 'mkv', 'webm'].indexOf(ext) >= 0 ? 'Video' : 'Photo';
}

function safeName_(s, max) {
  return String(s || '').replace(/[\\\/:*?"<>|#%\r\n\t]+/g, '_').replace(/\s+/g, '_').slice(0, max || 80);
}

function daysBetween_(a, b) {
  return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400000);
}

/** Finds or creates a child folder, safely when many people upload at once. */
function childFolder_(parentId, name) {
  var cache = CacheService.getScriptCache();
  var key = 'fld_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5, parentId + '/' + name, Utilities.Charset.UTF_8));
  var hit = cache.get(key);
  if (hit) return hit;

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    hit = cache.get(key);
    if (hit) return hit;
    var parent = DriveApp.getFolderById(parentId);
    var it = parent.getFoldersByName(name);
    var id = it.hasNext() ? it.next().getId() : parent.createFolder(name).getId();
    cache.put(key, id, 21600);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function targetFolder_(location, category, dateStr) {
  var root = getProp_(PROP.ROOT_FOLDER_ID);
  var f1 = childFolder_(root, safeName_(location.name, 120).replace(/_/g, ' '));
  var f2 = childFolder_(f1, category.label);
  return childFolder_(f2, dateStr.slice(0, 7));
}

/**
 * Step 1 — the browser asks to start a file. We check everything, then open a
 * Drive "resumable upload session" and remember it under a short upload ID.
 */
function apiStartUpload(token, meta) {
  var user = requireUser_(token);
  meta = meta || {};

  var loc = findLocation_(meta.locationId);
  var allowed = userLocations_(user).some(function (l) { return l.id === meta.locationId; });
  if (!loc || !loc.active || !allowed) throw new Error('You are not assigned to this location.');

  var cat = categoryByCode_(meta.category);
  if (!cat) throw new Error('Choose a category.');

  var date = String(meta.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Choose a valid date.');
  var today = todayStr_();
  var diff = daysBetween_(date, today);
  if (diff < 0) throw new Error('The date cannot be in the future.');
  if (user.role !== 'admin' && diff > APP.MAX_BACKDATE_DAYS) {
    throw new Error('The date can be at most ' + APP.MAX_BACKDATE_DAYS + ' days back.');
  }

  var size = Number(meta.size);
  if (!(size > 0)) throw new Error('This file is empty.');
  if (size > APP.MAX_FILE_BYTES) {
    throw new Error('File is larger than ' + Math.round(APP.MAX_FILE_BYTES / 1048576) + ' MB.');
  }
  var mime = String(meta.mimeType || '').toLowerCase();
  var ext = extOf_(meta.fileName);
  var mimeOk = APP.ALLOWED_MIME_PREFIXES.some(function (p) { return mime.indexOf(p) === 0; });
  if (!mimeOk && APP.ALLOWED_EXTENSIONS.indexOf(ext) < 0) {
    throw new Error('Only photos and videos can be uploaded.');
  }
  if (!mime) mime = 'application/octet-stream';

  var description = String(meta.description || '').slice(0, 300);
  var stamp = Utilities.formatDate(new Date(), APP.TIMEZONE, 'HHmmss');
  var base = String(meta.fileName || 'file').replace(/\.[^.]+$/, '');
  var name = [date, loc.id, cat.code, user.loginId, stamp, safeName_(base, 60)].join('_') + (ext ? '.' + ext : '');

  var folderId = targetFolder_(loc, cat, date);

  var res = UrlFetchApp.fetch(DRIVE_UPLOAD_URL, {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Upload-Content-Type': mime,
      'X-Upload-Content-Length': String(size)
    },
    payload: JSON.stringify({
      name: name,
      parents: [folderId],
      mimeType: mime,
      description: [cat.label, loc.name, date, 'Uploaded by ' + user.name + ' (' + user.loginId + ')', description]
                   .filter(String).join(' | ')
    }),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  var headers = res.getAllHeaders();
  var session = headers.Location || headers.location;
  if (code !== 200 || !session) {
    throw new Error('Google Drive did not accept the upload (' + code + '). Please try again.');
  }

  var uploadId = Utilities.getUuid();
  var rec = {
    session: session, size: size, loginId: user.loginId, employee: user.name,
    locationId: loc.id, locationName: loc.name, city: loc.city,
    category: cat.label, mediaType: mediaTypeOf_(mime, meta.fileName),
    fileName: name, originalName: String(meta.fileName || ''), mime: mime,
    date: date, description: description
  };
  CacheService.getScriptCache().put('up_' + uploadId, JSON.stringify(rec), 21600);
  return { uploadId: uploadId, chunkBytes: APP.CHUNK_BYTES };
}

function getUploadRec_(user, uploadId) {
  var hit = CacheService.getScriptCache().get('up_' + uploadId);
  if (!hit) throw new Error('UPLOAD_EXPIRED');
  var rec = JSON.parse(hit);
  if (rec.loginId !== user.loginId) throw new Error('UPLOAD_EXPIRED');
  return rec;
}

/**
 * Step 2 — the browser sends one piece (base64) starting at byte `offset`.
 * Returns { done:false, next } or { done:true, fileId, url }.
 */
function apiUploadChunk(token, uploadId, offset, b64) {
  var user = requireUser_(token);
  var rec = getUploadRec_(user, uploadId);
  var bytes = Utilities.base64Decode(b64);
  offset = Number(offset);
  var end = offset + bytes.length - 1;
  if (end >= rec.size) throw new Error('Piece is past the end of the file.');

  var res = UrlFetchApp.fetch(rec.session, {
    method: 'put',
    contentType: rec.mime,
    headers: { 'Content-Range': 'bytes ' + offset + '-' + end + '/' + rec.size },
    payload: bytes,
    muteHttpExceptions: true,
    followRedirects: false
  });
  return handleDriveResponse_(uploadId, rec, res);
}

/** Asks Drive how much of a file it already has (used to recover after a dropped connection). */
function apiUploadStatus(token, uploadId) {
  var user = requireUser_(token);
  var rec = getUploadRec_(user, uploadId);
  var res = UrlFetchApp.fetch(rec.session, {
    method: 'put',
    headers: { 'Content-Range': 'bytes */' + rec.size },
    muteHttpExceptions: true,
    followRedirects: false
  });
  return handleDriveResponse_(uploadId, rec, res);
}

function handleDriveResponse_(uploadId, rec, res) {
  var code = res.getResponseCode();
  if (code === 308) {
    var h = res.getAllHeaders();
    var range = h.Range || h.range || '';
    var m = /bytes=0-(\d+)/.exec(range);
    return { done: false, next: m ? Number(m[1]) + 1 : 0 };
  }
  if (code === 200 || code === 201) {
    var file = JSON.parse(res.getContentText());
    return finalizeUpload_(uploadId, rec, file.id);
  }
  if (code === 404 || code === 410) throw new Error('UPLOAD_EXPIRED');
  throw new Error('DRIVE_' + code);
}

function finalizeUpload_(uploadId, rec, fileId) {
  var cache = CacheService.getScriptCache();
  var url = 'https://drive.google.com/file/d/' + fileId + '/view';
  if (cache.get('done_' + uploadId)) return { done: true, fileId: fileId, url: url };
  cache.put('done_' + uploadId, '1', 21600);

  appendUploadRow_({
    UploadID: uploadId,
    UploadedAt: new Date(),
    ActivityDate: rec.date,
    LocationID: rec.locationId,
    LocationName: rec.locationName,
    City: rec.city,
    Category: rec.category,
    MediaType: rec.mediaType,
    FileName: rec.fileName,
    SizeMB: Math.round(rec.size / 1048576 * 100) / 100,
    MimeType: rec.mime,
    LoginID: rec.loginId,
    EmployeeName: rec.employee,
    Description: rec.description,
    DriveFileID: fileId,
    DriveURL: url,
    Status: 'OK'
  });
  return { done: true, fileId: fileId, url: url };
}

/** The signed-in person's own recent uploads (last 7 days), newest first. */
function apiMyRecent(token) {
  var user = requireUser_(token);
  var to = todayStr_();
  var from = Utilities.formatDate(new Date(Date.now() - 6 * 86400000), APP.TIMEZONE, 'yyyy-MM-dd');
  var rows = readUploads_(from, to, { byUploaded: true }).filter(function (r) { return r.loginId === user.loginId; });
  rows.sort(function (a, b) { return a.uploadedAt < b.uploadedAt ? 1 : -1; });
  var today = rows.filter(function (r) { return r.uploadedAt && fmtIst_(r.uploadedAt) === to; });
  return {
    todayPhotos: today.filter(function (r) { return r.mediaType === 'Photo'; }).length,
    todayVideos: today.filter(function (r) { return r.mediaType === 'Video'; }).length,
    items: rows.slice(0, 60).map(function (r) {
      return { date: r.date, location: r.locationName, category: r.category, mediaType: r.mediaType,
               fileName: r.fileName, url: r.url, uploadedAt: r.uploadedAt };
    })
  };
}

function fmtIst_(iso) {
  return Utilities.formatDate(new Date(iso), APP.TIMEZONE, 'yyyy-MM-dd');
}
