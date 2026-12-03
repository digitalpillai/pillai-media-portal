/**
 * Migrate.gs — move the portal from a personal Gmail account to the official Workspace account.
 *
 * Use this ONLY in the NEW project (owned by digital.marketing@pillaimotors.in), after:
 *   1. the pillaimotors.in admin has turned on sharing with outside accounts,
 *   2. the personal Gmail account has shared its "Pillai Media Uploads" folder with
 *      digital.marketing@pillaimotors.in as Editor,
 *   3. setup() has been run in this new project (and it is NOT yet deployed to staff).
 *
 * What it does
 *   • Copies every uploaded photo/video into this account's own "Pillai Media Uploads",
 *     into the same Location / Category / Month folders (Google does not allow a personal
 *     account to hand ownership to a company account, so files are copied).
 *   • Then (at cut-over) imports logins (same passwords), locations and the full upload
 *     history with links pointing to the new copies, and rebuilds the report totals.
 *   • Nothing in the personal account is changed or deleted.
 *
 * How to run (from the Apps Script editor, function list ▸ Run)
 *   migrationStartCopy()   — copy files while the old portal is still in use. Runs in
 *                            5-minute rounds and keeps going by itself until done.
 *   migrationStatus()      — shows progress in the Execution log.
 *   migrationFinish()      — at cut-over, after the old portal is switched off: copies the
 *                            last few files and imports all data. Then deploy this project.
 */

// Paste the ID of the shared "Pillai Media Uploads" folder from the personal account
// (open the folder from "Shared with me"; the ID is the long code after /folders/ in the address bar).
var OLD_FOLDER_ID = '';

var MIG = {
  PHASE: 'MIG_PHASE',            // 'copy' | 'finish'
  RUNNING: 'MIG_RUNNING',        // time a round started (stops two rounds overlapping)
  CURSOR: 'MIG_CUR_',            // MIG_CUR_2026 = last row of the old 2026 log already handled
  IMPORTED: 'MIG_IMPORTED',      // set once the final import is done
  IMP_TABLES: 'MIG_IMP_TABLES',  // logins + locations imported
  IMP_CUR: 'MIG_IMP_',           // MIG_IMP_2026 = last old row of 2026 already imported
  SHEET: 'Migration',            // tab in the NEW database: old file ID → new file ID
  COLS: ['OldFileID', 'NewFileID', 'Year', 'Row', 'CopiedAt'],
  ROUND_MS: 270000,              // stop a round after 4½ minutes (Google's limit is 6)
  DB_NAME: 'Pillai Media Portal — Database'
};

/* ======================= what you run ======================= */

function migrationStartCopy() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(MIG.IMPORTED)) { Logger.log('Migration already finished on ' + props.getProperty(MIG.IMPORTED) + '.'); return; }
  checkMigrationReady_();
  props.setProperty(MIG.PHASE, 'copy');
  migrateWorker();
}

function migrationFinish() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(MIG.IMPORTED)) { Logger.log('Migration already finished on ' + props.getProperty(MIG.IMPORTED) + '.'); return; }
  checkMigrationReady_();
  props.setProperty(MIG.PHASE, 'finish');
  migrateWorker();
}

function migrationStatus() {
  var src = oldSources_();
  var map = loadMigrationMap_();
  var total = 0, deleted = 0, copied = 0, missing = 0;
  src.years.forEach(function (y) {
    var sh = src.sheet(y), last = sh.getLastRow();
    if (last < 2) return;
    sh.getRange(2, 1, last - 1, UPLOAD_COLS.length).getValues().forEach(function (r) {
      if (String(r[16]) === 'Deleted') { deleted++; return; }
      total++;
      var m = map[String(r[14])];
      if (m === 'MISSING') missing++; else if (m) copied++;
    });
  });
  var props = PropertiesService.getScriptProperties();
  Logger.log('Old portal uploads: ' + total + ' (+ ' + deleted + ' deleted, not copied)\n' +
             'Copied so far:      ' + copied + '\n' +
             'Not found in Drive: ' + missing + '\n' +
             'Still to copy:      ' + (total - copied - missing) + '\n' +
             'Phase: ' + (props.getProperty(MIG.PHASE) || 'not started') +
             (props.getProperty(MIG.IMPORTED) ? '\nFINISHED on ' + props.getProperty(MIG.IMPORTED) : ''));
  return { total: total, copied: copied, missing: missing, remaining: total - copied - missing,
           finished: !!props.getProperty(MIG.IMPORTED) };
}

/* ======================= the work ======================= */

/** One round of work. Also the handler of the automatic "continue in 1 minute" trigger. */
function migrateWorker() {
  var props = PropertiesService.getScriptProperties();
  var running = Number(props.getProperty(MIG.RUNNING) || 0);
  if (running && Date.now() - running < 8 * 60000) { Logger.log('Another round is still running. Try again in a few minutes.'); return; }
  props.setProperty(MIG.RUNNING, String(Date.now()));
  clearMigrationTriggers_();
  try {
    var started = Date.now();
    var done = copyRound_(started);
    if (done !== true) {
      var wait = done === 'wait' ? 30 : 1;
      ScriptApp.newTrigger('migrateWorker').timeBased().after(wait * 60 * 1000).create();
      Logger.log('Round finished — more files to copy. The next round starts by itself in about ' + wait + ' minute' + (wait > 1 ? 's' : '') + '.');
      migrationStatus();
      return;
    }
    if (props.getProperty(MIG.PHASE) === 'finish') {
      if (Date.now() - started > 60000 || !importRound_(started)) {
        ScriptApp.newTrigger('migrateWorker').timeBased().after(60 * 1000).create();
        Logger.log('Import in progress — the next round starts by itself in about a minute.');
      }
    } else {
      Logger.log('All files uploaded so far are copied. At cut-over, switch off the old portal and run migrationFinish().');
      migrationStatus();
    }
  } finally {
    props.deleteProperty(MIG.RUNNING);
  }
}

/** Copies files listed in the old upload logs. Returns true when all are copied, false when out of time, 'wait' after a Google error. */
function copyRound_(started) {
  var props = PropertiesService.getScriptProperties();
  var src = oldSources_();
  var map = loadMigrationMap_();
  var migSheet = migrationSheet_();
  var newRoot = getProp_(PROP.ROOT_FOLDER_ID);
  var pending = [];

  function flush(year, row) {
    if (pending.length) {
      migSheet.getRange(migSheet.getLastRow() + 1, 1, pending.length, MIG.COLS.length).setValues(pending);
      pending = [];
    }
    if (year) props.setProperty(MIG.CURSOR + year, String(row));
  }

  for (var yi = 0; yi < src.years.length; yi++) {
    var y = src.years[yi];
    var sh = src.sheet(y);
    var last = sh.getLastRow();
    var cur = Number(props.getProperty(MIG.CURSOR + y) || 1);
    if (cur >= last) continue;
    var values = sh.getRange(cur + 1, 1, last - cur, UPLOAD_COLS.length).getValues();
    for (var i = 0; i < values.length; i++) {
      var row = cur + 1 + i, r = values[i];
      if (Date.now() - started > MIG.ROUND_MS) { flush(y, row - 1); return false; }
      if (String(r[16]) === 'Deleted') continue;
      var oldId = String(r[14]);
      if (!oldId || map[oldId]) continue;
      var newId = 'MISSING';
      try {
        var f = DriveApp.getFileById(oldId);
        var folder = migrationFolder_(newRoot, String(r[4]), String(r[6]), normDate_(r[2]).slice(0, 7));
        newId = f.makeCopy(f.getName(), DriveApp.getFolderById(folder)).getId();
      } catch (e) {
        if (!/not found|no item with the given id|does not exist/i.test(e.message)) {
          // Daily copy limit, a busy Google server or a sharing problem: keep this file for later.
          flush(y, row - 1);
          Logger.log('Paused at ' + r[8] + ': ' + e.message + '\nWill try again in 30 minutes by itself.');
          return 'wait';
        }
        Logger.log('File no longer exists in the personal Drive, row kept without a copy: ' + r[8]);
      }
      map[oldId] = newId;
      pending.push([oldId, newId, y, row, new Date()]);
      if (pending.length >= 25) flush(y, row);
    }
    flush(y, last);
  }
  flush();
  return true;
}

function migrationFolder_(rootId, locationName, categoryLabel, ym) {
  var f1 = childFolder_(rootId, safeName_(locationName, 120).replace(/_/g, ' '));
  var f2 = childFolder_(f1, categoryLabel);
  return childFolder_(f2, ym);
}

/**
 * Final step, in rounds: logins, locations, upload history (with new links), report totals.
 * Returns true when finished.
 */
function importRound_(started) {
  var props = PropertiesService.getScriptProperties();
  var src = oldSources_();
  var map = loadMigrationMap_();
  var oldDb = SpreadsheetApp.openById(src.dbId);
  var newDb = db_();

  // The new portal must not have taken uploads of its own (that would break the order of the log).
  src.years.forEach(function (y) {
    var mine = logSheet_(y, false);
    if (mine && mine.getLastRow() > 1 && !props.getProperty(MIG.IMP_CUR + y)) {
      throw new Error('The new upload log for ' + y + ' already has rows that did not come from the migration. ' +
                      'Import stopped so nothing is mixed up. The new portal must not be used before migrationFinish() completes.');
    }
  });

  // 1. Logins (same login IDs and passwords) and locations.
  if (!props.getProperty(MIG.IMP_TABLES)) {
    copyTable_(oldDb.getSheetByName(SHEETS.USERS), newDb.getSheetByName(SHEETS.USERS), USER_COLS.length);
    copyTable_(oldDb.getSheetByName(SHEETS.LOCATIONS), newDb.getSheetByName(SHEETS.LOCATIONS), LOCATION_COLS.length);
    invalidateCaches_();
    props.setProperty(MIG.IMP_TABLES, '1');
  }

  // 2. Upload history, year by year, in the original order, pointing at the new copies.
  for (var yi = 0; yi < src.years.length; yi++) {
    var y = src.years[yi];
    var sh = src.sheet(y), last = sh.getLastRow();
    var cur = Number(props.getProperty(MIG.IMP_CUR + y) || 1);
    while (cur < last) {
      if (Date.now() - started > MIG.ROUND_MS) return false;
      var n = Math.min(2000, last - cur);
      var rows = [];
      sh.getRange(cur + 1, 1, n, UPLOAD_COLS.length).getValues().forEach(function (r) {
        var oldId = String(r[14]), newId = map[oldId];
        if (String(r[16]) === 'Deleted') {
          // deleted in the old portal after its file was copied: bin the copy
          if (newId && newId !== 'MISSING') { try { DriveApp.getFileById(newId).setTrashed(true); } catch (e) {} }
          return;
        }
        var out = r.slice(0, UPLOAD_COLS.length);
        if (newId && newId !== 'MISSING') {
          out[14] = newId;
          out[15] = 'https://drive.google.com/file/d/' + newId + '/view';
        } // else: keep the row so counts stay right; its link still points at the old account
        rows.push(out);
      });
      if (rows.length) {
        var target = logSheet_(y, true);
        target.getRange(target.getLastRow() + 1, 1, rows.length, UPLOAD_COLS.length).setValues(rows);
      }
      cur += n;
      props.setProperty(MIG.IMP_CUR + y, String(cur));
    }
  }

  // 3. Report totals: restart the nightly summary from the imported history.
  var sum = newDb.getSheetByName(SHEETS.SUMMARY);
  if (sum && sum.getLastRow() > 1) sum.getRange(2, 1, sum.getLastRow() - 1, SUMMARY_COLS.length).clearContent();
  props.deleteProperty(PROP.SUMMARIZED_THROUGH);
  props.setProperty(MIG.IMPORTED, todayStr_());
  clearMigrationTriggers_();
  var left = MIG.ROUND_MS - (Date.now() - started);
  if (left > 60000) buildDailySummary(left - 30000); // whatever is left continues tonight; reports are right either way

  var st = migrationStatus();
  audit_('migration', 'MIGRATION_IMPORTED', st.total + ' uploads, ' + st.missing + ' missing files');
  Logger.log('MIGRATION FINISHED.\n' +
             'Logins imported:  ' + Math.max(0, newDb.getSheetByName(SHEETS.USERS).getLastRow() - 1) + ' (same passwords; everyone signs in once more)\n' +
             'Uploads imported: ' + st.total + (st.missing ? '\nFiles not found:  ' + st.missing + ' (rows kept; their links point to the old account)' : '') + '\n' +
             'Next: Deploy ▸ New deployment (Web app, Execute as Me, Anyone) and put the new address in employee-login.html.');
  return true;
}

/* ======================= helpers ======================= */

function checkMigrationReady_() {
  if (!OLD_FOLDER_ID) throw new Error('Paste the shared folder ID into OLD_FOLDER_ID at the top of Migrate.gs first.');
  if (!getProp_(PROP.SPREADSHEET_ID) || !getProp_(PROP.ROOT_FOLDER_ID)) throw new Error('Run setup() in this project first.');
  if (OLD_FOLDER_ID === getProp_(PROP.ROOT_FOLDER_ID)) throw new Error('OLD_FOLDER_ID is this project\'s own folder. Use the folder shared from the personal account.');
  oldSources_();
}

/** Finds the old database and upload logs inside the shared folder. */
function oldSources_() {
  var folder;
  try { folder = DriveApp.getFolderById(OLD_FOLDER_ID); }
  catch (e) { throw new Error('Cannot open the shared folder. Check OLD_FOLDER_ID and that it is shared with this account as Editor.'); }
  var dbId = null, logIds = {};
  var it = folder.getFiles();
  while (it.hasNext()) {
    var f = it.next(), n = f.getName();
    if (n === MIG.DB_NAME) dbId = f.getId();
    var m = /Upload log (\d{4})$/.exec(n);
    if (m) logIds[m[1]] = f.getId();
  }
  if (!dbId) throw new Error('"' + MIG.DB_NAME + '" was not found in the shared folder.');
  var oldDb = SpreadsheetApp.openById(dbId);
  var years = {};
  Object.keys(logIds).forEach(function (y) { years[y] = 1; });
  oldDb.getSheets().forEach(function (s) {
    var m = /^Uploads_(\d{4})$/.exec(s.getName());
    if (m) years[m[1]] = 1;
  });
  var memo = {};
  return {
    dbId: dbId,
    years: Object.keys(years).map(Number).sort(),
    sheet: function (y) {
      if (memo[y]) return memo[y];
      var s = logIds[y] ? SpreadsheetApp.openById(logIds[y]).getSheetByName(SHEETS.UPLOADS_LOG_TAB)
                        : oldDb.getSheetByName(SHEETS.UPLOADS_PREFIX + y);
      return (memo[y] = s);
    }
  };
}

function migrationSheet_() {
  return ensureSheet_(db_(), MIG.SHEET, MIG.COLS);
}

function loadMigrationMap_() {
  var sh = migrationSheet_(), last = sh.getLastRow(), map = {};
  if (last < 2) return map;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) { map[String(r[0])] = String(r[1]); });
  return map;
}

/** Replaces all data rows of `to` with the data rows of `from` (headers stay). */
function copyTable_(from, to, ncols) {
  var last = from.getLastRow();
  if (to.getLastRow() > 1) to.getRange(2, 1, to.getLastRow() - 1, ncols).clearContent();
  if (last < 2) return;
  to.getRange(2, 1, last - 1, ncols).setValues(from.getRange(2, 1, last - 1, ncols).getValues());
}

function clearMigrationTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'migrateWorker') ScriptApp.deleteTrigger(t);
  });
}
