/**
 * Pillai & Sons — Employee Media Upload Portal
 * Config.gs — everything you might want to change lives here.
 */

var APP = {
  NAME: 'Pillai & Sons Media Portal',
  COMPANY: 'Pillai & Sons Motor Company',
  TIMEZONE: 'Asia/Kolkata',

  // Upload categories. "code" is used in file names, "label" is shown to staff.
  // You can add more later — keep codes short, unique and in CAPITALS.
  CATEGORIES: [
    { code: 'DELIVERY',    label: 'Vehicle Delivery Photos',      icon: '🚗' },
    { code: 'TESTIMONIAL', label: 'Customer Video Testimonials',  icon: '🎤' },
    { code: 'SHOWROOM',    label: 'Showroom Photos & Videos',     icon: '🏢' },
    { code: 'EVENT',       label: 'Event Photos & Videos',        icon: '🎉' },
    { code: 'ATL',         label: 'ATL Activities',               icon: '📣' },
    { code: 'BTL',         label: 'BTL Activities',               icon: '🎯' },
    { code: 'EXPO',        label: 'Expo Activities',              icon: '🎪' }
  ],

  // Largest single file accepted (bytes). 2 GB covers long 4K phone videos.
  MAX_FILE_BYTES: 2 * 1024 * 1024 * 1024,

  // Most files a person can pick in one go.
  MAX_FILES_PER_BATCH: 50,

  // Each upload is sent in pieces of this size. Must be a multiple of 256 KB.
  // 4 MB works well on 4G; a dropped connection only re-sends one piece.
  CHUNK_BYTES: 4 * 1024 * 1024,

  // How far back staff may set the activity date (days). Admins are not limited.
  MAX_BACKDATE_DAYS: 45,

  // Login session length (hours).
  SESSION_HOURS: 12,

  // Lock a login ID for 15 minutes after this many wrong passwords.
  MAX_FAILED_LOGINS: 5,

  // Password rules for staff-chosen passwords.
  MIN_PASSWORD_LENGTH: 8,

  // Accepted file types.
  ALLOWED_MIME_PREFIXES: ['image/', 'video/'],
  ALLOWED_EXTENSIONS: ['jpg', 'jpeg', 'png', 'heic', 'heif', 'webp', 'gif',
                       'mp4', 'mov', 'm4v', '3gp', 'avi', 'mkv', 'webm'],

  ROLES: ['uploader', 'manager', 'admin']
};

/** Script Properties keys written by setup(). */
var PROP = {
  SPREADSHEET_ID: 'SPREADSHEET_ID',
  ROOT_FOLDER_ID: 'ROOT_FOLDER_ID',
  TOKEN_SECRET: 'TOKEN_SECRET',
  SUMMARIZED_THROUGH: 'SUMMARIZED_THROUGH',  // last upload day already added to the Summary tab
  LOG_PREFIX: 'LOG_'                         // LOG_2027 = ID of that year's upload-log spreadsheet
};

/** Sheet names and column layouts. Do not reorder columns once live. */
var SHEETS = {
  USERS: 'Users',
  LOCATIONS: 'Locations',
  UPLOADS_PREFIX: 'Uploads_',   // older installs: one tab per year inside the database
  UPLOADS_LOG_TAB: 'Uploads',   // tab name inside each yearly upload-log spreadsheet
  SUMMARY: 'Summary',           // daily totals, filled every night
  AUDIT: 'Audit'
};

var USER_COLS = ['LoginID', 'Name', 'Phone', 'Email', 'Role', 'Locations', 'Active',
                 'PasswordHash', 'Salt', 'MustChangePassword', 'CreatedAt', 'LastLogin'];

var LOCATION_COLS = ['LocationID', 'Name', 'City', 'Channel', 'Type', 'Active', 'Address'];

var UPLOAD_COLS = ['UploadID', 'UploadedAt', 'ActivityDate', 'LocationID', 'LocationName', 'City',
                   'Category', 'MediaType', 'FileName', 'SizeMB', 'MimeType',
                   'LoginID', 'EmployeeName', 'Description', 'DriveFileID', 'DriveURL', 'Status'];

var AUDIT_COLS = ['At', 'LoginID', 'Action', 'Details'];

var SUMMARY_COLS = ['UploadDay', 'ActivityDate', 'LocationID', 'LocationName', 'LoginID', 'EmployeeName',
                    'Category', 'MediaType', 'Count', 'SizeMB'];

function getProp_(key) {
  return PropertiesService.getScriptProperties().getProperty(key);
}

function categoryByCode_(code) {
  for (var i = 0; i < APP.CATEGORIES.length; i++) {
    if (APP.CATEGORIES[i].code === code) return APP.CATEGORIES[i];
  }
  return null;
}
