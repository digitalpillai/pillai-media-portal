/**
 * Setup.gs — run setup() ONCE from the Apps Script editor.
 *
 * Run it in the Google account whose Drive should store the photos and videos.
 * It creates:
 *   • a Google Sheet "Pillai Media Portal — Database" (logins, locations, report totals)
 *   • a Drive folder "Pillai Media Uploads" where every file lands
 *   • the 35 branches from pillaiandsons.in + a Corporate / Head Office entry
 *   • an admin login:  admin  with a temporary password shown in the log
 *
 * Optional: to keep files in a Shared Drive (recommended — files then belong to
 * the company, not to one mailbox), create a folder in the Shared Drive first and
 * paste its ID into SHARED_FOLDER_ID below before running setup().
 */

var SHARED_FOLDER_ID = '';   // e.g. '1AbCdEfGh...'  — leave blank to create in My Drive

var SEED_LOCATIONS = [
  // [ID, Name, City, Channel, Type, Address]
  ['L01', 'Ariyalur – ARENA (Jayankondam Road)', 'Ariyalur', 'ARENA', 'Sales', '1/1, Jayankondam Road, MIN Nagar, Ariyalur 621704'],
  ['L02', 'Ariyalur – NEXA (Sendurai Highway)', 'Ariyalur', 'NEXA', 'Sales', 'No 149-4B1, Kurubanchavadi, Sendurai Highway, Ariyalur 621704'],
  ['L03', 'Chennai – True Value (Perungudi)', 'Chennai', 'True Value', 'Pre-owned', 'Plot 19-2, Electronic Industrial Estate, OMR, Perungudi, Chennai 600096'],
  ['L04', 'Chennai – NEXA (OMR, Perungudi)', 'Chennai', 'NEXA', 'Sales', '74, Old Mahabalipuram Road, Thirumalai Nagar Annexe, Perungudi, Chennai 600096'],
  ['L05', 'Chennai – NEXA Service', 'Chennai', 'NEXA', 'Service', 'Chennai'],
  ['L06', 'Jayankondam – ARENA (Karuppaiya Nagar)', 'Jayankondam', 'ARENA', 'Sales', 'Karuppaiya Nagar, Jayankondam'],
  ['L07', 'Kumbakonam – ARENA (Malik Nagar)', 'Kumbakonam', 'ARENA', 'Sales', 'Malik Nagar, Kumbakonam'],
  ['L08', 'Kumbakonam – ARENA (Malik Nagar) 2', 'Kumbakonam', 'ARENA', 'Sales', 'Malik Nagar, Kumbakonam'],
  ['L09', 'Kumbakonam – NEXA (Koranattu Karuppur)', 'Kumbakonam', 'NEXA', 'Sales', 'Koranattu Karuppur, Kumbakonam'],
  ['L10', 'Kumbakonam – Service', 'Kumbakonam', 'ARENA', 'Service', 'Kumbakonam'],
  ['L11', 'Manapparai – ARENA (Bypass Road)', 'Manapparai', 'ARENA', 'Sales', 'Bypass Road, Manapparai'],
  ['L12', 'Mannargudi – ARENA (Third Street)', 'Mannargudi', 'ARENA', 'Sales', 'Third Street, Mannargudi'],
  ['L13', 'Mannargudi – Service', 'Mannargudi', 'ARENA', 'Service', 'Mannargudi'],
  ['L14', 'Mayiladuthurai – ARENA (Sirkazhi Road)', 'Mayiladuthurai', 'ARENA', 'Sales', 'Sirkazhi Road, Mayiladuthurai'],
  ['L15', 'Mayiladuthurai – ARENA (Kuthalam)', 'Mayiladuthurai', 'ARENA', 'Sales', 'Kuthalam, Mayiladuthurai'],
  ['L16', 'Mayiladuthurai – NEXA (Vellalagaram)', 'Mayiladuthurai', 'NEXA', 'Sales', 'Vellalagaram, Mayiladuthurai'],
  ['L17', 'Nagapattinam – ARENA (Municipal Office Road)', 'Nagapattinam', 'ARENA', 'Sales', 'Municipal Office Road, Nagapattinam'],
  ['L18', 'Pattukkottai – ARENA (Thanjavur Road)', 'Pattukkottai', 'ARENA', 'Sales', 'Thanjavur Road, Pattukkottai'],
  ['L19', 'Pattukkottai – ARENA (Thanjavur Road) 2', 'Pattukkottai', 'ARENA', 'Sales', 'Thanjavur Road, Pattukkottai'],
  ['L20', 'Pattukkottai – NEXA', 'Pattukkottai', 'NEXA', 'Sales', 'Pattukkottai'],
  ['L21', 'Perambalur – NEXA', 'Perambalur', 'NEXA', 'Sales', 'Perambalur'],
  ['L22', 'Pudukkottai – NEXA', 'Pudukkottai', 'NEXA', 'Sales', 'Pudukkottai'],
  ['L23', 'Sirkali – ARENA (Thadalan Kamarajapuram)', 'Sirkali', 'ARENA', 'Sales', 'Thadalan Kamarajapuram, Sirkali'],
  ['L24', 'Thanjavur – ARENA (AMC Road)', 'Thanjavur', 'ARENA', 'Sales', 'AMC Road, Thanjavur'],
  ['L25', 'Thanjavur – NEXA (Trichy Main Road)', 'Thanjavur', 'NEXA', 'Sales', 'Trichy Main Road, Thanjavur'],
  ['L26', 'Thanjavur – Commercial', 'Thanjavur', 'Commercial', 'Sales', 'Thanjavur'],
  ['L27', 'Thanjavur – Service', 'Thanjavur', 'ARENA', 'Service', 'Thanjavur'],
  ['L28', 'Thiruvarur – ARENA (Needamangalam)', 'Thiruvarur', 'ARENA', 'Sales', 'Needamangalam, Thiruvarur'],
  ['L29', 'Thiruvarur – NEXA', 'Thiruvarur', 'NEXA', 'Sales', 'Thiruvarur'],
  ['L30', 'Thiruvarur – Sales & Service', 'Thiruvarur', 'ARENA', 'Service', 'Thiruvarur'],
  ['L31', 'Thiruvarur – Service', 'Thiruvarur', 'ARENA', 'Service', 'Thiruvarur'],
  ['L32', 'Trichy – ARENA (Chennai Bypass Road)', 'Trichy', 'ARENA', 'Sales', 'Chennai Bypass Road, Tiruchirappalli'],
  ['L33', 'Trichy – NEXA (Karur Bypass Road)', 'Trichy', 'NEXA', 'Sales', 'Karur Bypass Road, Tiruchirappalli'],
  ['L34', 'Trichy – NEXA Service', 'Trichy', 'NEXA', 'Service', 'Tiruchirappalli'],
  ['L35', 'Udayarpalayam – ARENA', 'Udayarpalayam', 'ARENA', 'Sales', 'Udayarpalayam Central, Udayarpalayam'],
  ['L36', 'Corporate / Head Office', 'Thanjavur', 'Corporate', 'Office', '31-A, Medical College Road, Thanjavur 613007']
];

function setup() {
  var props = PropertiesService.getScriptProperties();

  // 1. Token secret for signing logins.
  if (!props.getProperty(PROP.TOKEN_SECRET)) {
    props.setProperty(PROP.TOKEN_SECRET, Utilities.getUuid() + Utilities.getUuid());
  }

  // 2. Drive folder.
  var folderId = props.getProperty(PROP.ROOT_FOLDER_ID);
  if (!folderId) {
    var root;
    if (SHARED_FOLDER_ID) {
      root = DriveApp.getFolderById(SHARED_FOLDER_ID);
    } else {
      root = DriveApp.createFolder('Pillai Media Uploads');
    }
    folderId = root.getId();
    props.setProperty(PROP.ROOT_FOLDER_ID, folderId);
  }

  // 3. Database spreadsheet.
  var ssId = props.getProperty(PROP.SPREADSHEET_ID);
  var ss;
  if (!ssId) {
    ss = SpreadsheetApp.create('Pillai Media Portal — Database');
    ssId = ss.getId();
    props.setProperty(PROP.SPREADSHEET_ID, ssId);
    // Keep the database next to the uploads folder.
    try { DriveApp.getFileById(ssId).moveTo(DriveApp.getFolderById(folderId)); } catch (e) {}
  } else {
    ss = SpreadsheetApp.openById(ssId);
  }

  var users = ensureSheet_(ss, SHEETS.USERS, USER_COLS);
  var locs = ensureSheet_(ss, SHEETS.LOCATIONS, LOCATION_COLS);
  ensureSheet_(ss, SHEETS.AUDIT, AUDIT_COLS);
  ensureSheet_(ss, SHEETS.SUMMARY, SUMMARY_COLS);

  var first = ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);

  // 4. Locations.
  if (locs.getLastRow() < 2) {
    var rows = SEED_LOCATIONS.map(function (r) { return [r[0], r[1], r[2], r[3], r[4], true, r[5]]; });
    locs.getRange(2, 1, rows.length, LOCATION_COLS.length).setValues(rows);
  }

  // 5. First admin.
  var msg = '';
  if (users.getLastRow() < 2) {
    var temp = generateTempPassword_();
    var salt = Utilities.getUuid();
    users.appendRow(['admin', 'Digital Marketing', '', Session.getEffectiveUser().getEmail(), 'admin', 'ALL', true,
                     hashPassword_(temp, salt), salt, true, new Date(), '']);
    msg = '\n\nAdmin login ID: admin\nTemporary password: ' + temp +
          '\n(You will be asked to change it on first login.)';
  }

  // Protect the password columns from casual viewing by anyone the sheet is shared with.
  users.hideColumns(USER_COLS.indexOf('PasswordHash') + 1, 2);

  invalidateCaches_();

  // 6. This year's upload log, the nightly summary job, and a first summary run.
  logSheet_(new Date().getFullYear(), true);
  installTriggers_();
  buildDailySummary();

  Logger.log('Setup complete.\nDatabase: ' + ss.getUrl() +
             '\nUploads folder: https://drive.google.com/drive/folders/' + folderId + msg +
             '\n\nNext: Deploy ▸ New deployment ▸ Web app (Execute as: Me, Who has access: Anyone), ' +
             'then paste the /exec address into assets/js/config.js in the GitHub repository.');
}

function ensureSheet_(ss, name, cols) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#14161A').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Installs the nightly summary job once (about 1 am India time). */
function installTriggers_() {
  var exists = ScriptApp.getProjectTriggers().some(function (tr) {
    return tr.getHandlerFunction() === 'buildDailySummary';
  });
  if (!exists) {
    ScriptApp.newTrigger('buildDailySummary').timeBased().atHour(1).everyDays(1).create();
  }
}

/**
 * Emergency helper: run from the editor to reset the admin password if it is lost.
 * The new temporary password is written to the execution log.
 */
function resetAdminPassword() {
  var temp = generateTempPassword_();
  setPasswordFor_('admin', temp, true);
  Logger.log('New temporary password for admin: ' + temp);
}
