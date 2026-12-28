/**
 * Config.gs — Konfigurasi & Helper Modul Kegiatan, Peserta, dan Dokumentasi
 * Portal Event Kampus — AMIK Taruna Probolinggo ("Green Campus - Great Future")
 *
 * CATATAN KONFIGURASI:
 * Simpan KGT_SHEET_ID dan KGT_DRIVE_FOLDER_ID di Script Properties:
 *   File -> Project Properties -> Script Properties (atau jalankan kgtSetupScriptProperties).
 * JANGAN menaruh ID Spreadsheet atau Folder Drive di file HTML/frontend.
 */

var PROP_KEYS = {
  SHEET_ID: 'KGT_SHEET_ID',
  DRIVE_FOLDER_ID: 'KGT_DRIVE_FOLDER_ID'
};
var KGT_PROP_KEYS = PROP_KEYS;

var KGT_SHEETS = {
  KEGIATAN: 'Kegiatan',
  PESERTA: 'PesertaKegiatan',
  DOKUMENTASI: 'Dokumentasi',
  LOG: 'LogAktivitas',
  MAHASISWA: 'Mahasiswa',
  DOSEN: 'Dosen',
  USERS: 'Users',
  SETTINGS: 'Settings'
};

/**
 * Helper sekali jalan dari GAS Editor untuk mengisi ScriptProperties.
 * @param {string} sheetId ID Spreadsheet DB_PRODI_SI
 * @param {string} driveFolderId ID Folder Google Drive untuk dokumentasi & laporan
 */
function kgtSetupScriptProperties(sheetId, driveFolderId) {
  var props = PropertiesService.getScriptProperties();
  if (sheetId) props.setProperty(KGT_PROP_KEYS.SHEET_ID, String(sheetId).trim());
  if (driveFolderId) props.setProperty(KGT_PROP_KEYS.DRIVE_FOLDER_ID, String(driveFolderId).trim());
  return props.getProperties();
}

/**
 * Membuka Spreadsheet DB_PRODI_SI menggunakan ScriptProperties KGT_SHEET_ID.
 * Fallback ke getActiveSpreadsheet() jika script terikat langsung ke sheet.
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function kgtOpenSpreadsheet() {
  var props = PropertiesService.getScriptProperties();
  var sheetId = props.getProperty(KGT_PROP_KEYS.SHEET_ID);
  if (sheetId && String(sheetId).trim() !== '') {
    return SpreadsheetApp.openById(String(sheetId).trim());
  }
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }
  throw new Error(
    'Script Property "' + KGT_PROP_KEYS.SHEET_ID + '" belum diatur. ' +
    'Silakan atur di Project Settings -> Script Properties.'
  );
}

/**
 * Membuka Folder Google Drive menggunakan ScriptProperties KGT_DRIVE_FOLDER_ID.
 * @return {GoogleAppsScript.Drive.Folder}
 */
function kgtGetSystemStatus() {
  var props = PropertiesService.getScriptProperties();
  var sheetId = String(props.getProperty(KGT_PROP_KEYS.SHEET_ID) || '').trim();
  var folderId = String(props.getProperty(KGT_PROP_KEYS.DRIVE_FOLDER_ID) || '').trim();
  var status = {
    success: true,
    sheetIdConfigured: !!sheetId,
    driveFolderConfigured: !!folderId,
    spreadsheetName: '',
    missingSheets: []
  };

  try {
    var ss = kgtOpenSpreadsheet();
    status.spreadsheetName = ss.getName();
    var existing = ss.getSheets().map(function (sheet) { return sheet.getName(); });
    ['Kegiatan', 'PesertaKegiatan', 'Dokumentasi'].forEach(function (requiredName) {
      var found = existing.some(function (name) {
        return kgtNormalizeHeader_(name) === kgtNormalizeHeader_(requiredName);
      });
      if (!found) status.missingSheets.push(requiredName);
    });
  } catch (err) {
    status.success = false;
    status.error = err.message || String(err);
  }

  return status;
}

function kgtOpenDriveFolder() {
  var props = PropertiesService.getScriptProperties();
  var folderId = props.getProperty(KGT_PROP_KEYS.DRIVE_FOLDER_ID);
  if (!folderId || String(folderId).trim() === '') {
    throw new Error(
      'Script Property "' + KGT_PROP_KEYS.DRIVE_FOLDER_ID + '" belum diatur. ' +
      'Silakan atur di Project Settings -> Script Properties.'
    );
  }
  return DriveApp.getFolderById(kgtExtractDriveFileId(folderId));
}

/**
 * Mengekstrak Google Drive File ID / Folder ID dari URL Drive atau string ID mentah.
 * Mendukung format:
 *   - https://drive.google.com/file/d/<ID>/view...
 *   - https://drive.google.com/drive/folders/<ID>...
 *   - https://drive.google.com/open?id=<ID>
 *   - https://drive.google.com/uc?id=<ID>
 *   - <ID> langsung
 * @param {string} input
 * @return {string}
 */
function kgtExtractDriveFileId(input) {
  if (!input) return '';
  var raw = String(input).trim();
  if (!raw) return '';

  var matchFile = raw.match(/\/d\/([a-zA-Z0-9_-]{10,})/);
  if (matchFile && matchFile[1]) return matchFile[1];

  var matchFolder = raw.match(/\/folders\/([a-zA-Z0-9_-]{10,})/);
  if (matchFolder && matchFolder[1]) return matchFolder[1];

  var matchQuery = raw.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (matchQuery && matchQuery[1]) return matchQuery[1];

  return raw;
}

/**
 * Membungkus operasi tulis dengan LockService.getScriptLock() agar aman dari race condition.
 * @param {Function} fn Callback yang dieksekusi di dalam lock
 * @return {*}
 */
function kgtWithLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Normalisasi nama header kolom (case-insensitive, abaikan spasi & underscore).
 * Contoh: "IDkegiatan", "IDKegiatan", "Nama Kegiatan" -> "idkegiatan", "namakegiatan"
 * @param {string} name
 * @return {string}
 */
function kgtNormalizeHeader_(name) {
  return String(name || '')
    .trim()
    .toLowerCase()
    .replace(/[\s_]+/g, '');
}

/**
 * Membangun peta header { normalizedName: columnIndex0Based } dari baris header sheet.
 * @param {Array} headerRow
 * @return {Object}
 */
function kgtBuildHeaderMap_(headerRow) {
  var map = {};
  for (var i = 0; i < headerRow.length; i++) {
    var norm = kgtNormalizeHeader_(headerRow[i]);
    if (norm && map[norm] === undefined) {
      map[norm] = i;
    }
  }
  return map;
}

/**
 * Mencari indeks kolom (0-based) berdasarkan daftar alias nama kolom (case-insensitive).
 * @param {Object} headerMap
 * @param {string|string[]} candidates
 * @return {number} Indeks kolom 0-based, atau -1 jika tidak ditemukan
 */
function kgtFindColIndex_(headerMap, candidates) {
  var list = Array.isArray(candidates) ? candidates : [candidates];
  for (var i = 0; i < list.length; i++) {
    var norm = kgtNormalizeHeader_(list[i]);
    if (headerMap[norm] !== undefined) {
      return headerMap[norm];
    }
  }
  return -1;
}

/**
 * Mengambil nilai sel berdasarkan daftar alias kolom.
 * @param {Array} row
 * @param {Object} headerMap
 * @param {string|string[]} candidates
 * @return {*}
 */
function kgtGetCell_(row, headerMap, candidates) {
  var idx = kgtFindColIndex_(headerMap, candidates);
  if (idx === -1) return '';
  return row[idx];
}

/**
 * Mengisi nilai sel ke dalam array baris berdasarkan daftar alias kolom.
 * @param {Array} row
 * @param {Object} headerMap
 * @param {string|string[]} candidates
 * @param {*} value
 */
function kgtSetCell_(row, headerMap, candidates, value) {
  var idx = kgtFindColIndex_(headerMap, candidates);
  if (idx !== -1) {
    row[idx] = value;
  }
}

/**
 * Mengonversi nilai tanggal dari Google Sheets (Date object atau string) ke format YYYY-MM-DD.
 * @param {*} val
 * @return {string}
 */
function kgtFormatDateYMD_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  var str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.substring(0, 10);
  }
  return str;
}

/**
 * Mengonversi timestamp ke string yyyy-MM-dd HH:mm:ss.
 * @param {Date=} date
 * @return {string}
 */
function kgtNowTimestamp_(date) {
  var d = date || new Date();
  var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Mendapatkan worksheet berdasarkan nama (case-insensitive fallback).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function kgtGetSheet_(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (sheet) return sheet;

  var target = kgtNormalizeHeader_(sheetName);
  var all = ss.getSheets();
  for (var i = 0; i < all.length; i++) {
    if (kgtNormalizeHeader_(all[i].getName()) === target) {
      return all[i];
    }
  }
  throw new Error('Worksheet "' + sheetName + '" tidak ditemukan di DB_PRODI_SI.');
}

/**
 * Mencatat aktivitas ke worksheet LogAktivitas dengan Modul = 'Kegiatan'.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Object=} userContext
 * @param {string} aksi
 * @param {string} detail
 */
function kgtAppendLog_(ss, userContext, aksi, detail) {
  try {
    var logSheet = kgtGetSheet_(ss, KGT_SHEETS.LOG);
    var lastCol = Math.max(logSheet.getLastColumn(), 8);
    var headerRow = logSheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var headerMap = kgtBuildHeaderMap_(headerRow);

    var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    var now = new Date();
    var idLog = 'LOG-' + Utilities.formatDate(now, tz, 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random() * 90 + 10);
    var waktu = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');

    var user = userContext || {};
    var row = new Array(headerRow.length);
    for (var i = 0; i < row.length; i++) row[i] = '';

    kgtSetCell_(row, headerMap, ['IDLog'], idLog);
    kgtSetCell_(row, headerMap, ['Waktu'], waktu);
    kgtSetCell_(row, headerMap, ['UserID'], user.userId || 'SYSTEM');
    kgtSetCell_(row, headerMap, ['Username'], user.username || 'Admin Prodi');
    kgtSetCell_(row, headerMap, ['Role'], user.role || 'Kaprodi');
    kgtSetCell_(row, headerMap, ['Modul'], 'Kegiatan');
    kgtSetCell_(row, headerMap, ['Aksi'], aksi);
    kgtSetCell_(row, headerMap, ['Detail'], detail);

    logSheet.appendRow(row);
  } catch (e) {
    Logger.log('kgtAppendLog_ warning: ' + e.message);
  }
}
