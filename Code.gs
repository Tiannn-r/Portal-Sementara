/**
 * Portal Project Apps Script — Entry Point & Setup
 */

var SHEET_NAME = 'Projects';
var PROP_SPREADSHEET_ID = 'PORTAL_SPREADSHEET_ID';
var PROP_ADMIN_PASSWORD = 'PORTAL_ADMIN_PASSWORD';
var DEFAULT_ADMIN_PASSWORD = 'admin123';
var PROJECT_HEADERS = [
  'id',
  'nama',
  'deskripsi',
  'kategori',
  'status',
  'url_webapp',
  'url_script',
  'url_sheet',
  'catatan',
  'dibuat',
  'diubah'
];

/**
 * Mengambil Spreadsheet aktif (jika terikat ke Google Sheet) atau
 * fallback ke Spreadsheet tersimpan di ScriptProperties untuk project standalone.
 * @param {boolean} createIfMissing
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getSpreadsheet_(createIfMissing) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    return ss;
  }

  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty(PROP_SPREADSHEET_ID);
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {
      // Spreadsheet lama tidak dapat diakses; lanjutkan ke pembuatan baru jika diizinkan.
    }
  }

  if (createIfMissing) {
    var created = SpreadsheetApp.create('Portal Project Apps Script - Database');
    props.setProperty(PROP_SPREADSHEET_ID, created.getId());
    return created;
  }

  throw new Error('Spreadsheet aktif tidak ditemukan. Jalankan fungsi setup() di editor Apps Script atau buat script dari Google Sheet (Extensions > Apps Script).');
}

/**
 * Menyiapkan sheet "Projects" beserta header secara idempoten.
 * Dapat dijalankan manual dari editor Apps Script sebelum deploy.
 */
function setup() {
  var ss = getSpreadsheet_(true);

  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  var lastCol = sheet.getLastColumn();
  var isRowOneEmpty = true;

  if (lastCol > 0 && sheet.getLastRow() > 0) {
    var firstRowValues = sheet.getRange(1, 1, 1, Math.max(lastCol, PROJECT_HEADERS.length)).getValues()[0];
    isRowOneEmpty = firstRowValues.every(function (cell) {
      return String(cell).trim() === '';
    });
  }

  if (isRowOneEmpty) {
    var headerRange = sheet.getRange(1, 1, 1, PROJECT_HEADERS.length);
    headerRange.setValues([PROJECT_HEADERS]);
    headerRange.setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  getConfiguredAdminPassword_();

  return sheet;
}

/**
 * Mengatur atau mengganti password untuk menambah project baru.
 * Jalankan dari editor Apps Script atau ubah properti PORTAL_ADMIN_PASSWORD di Script Properties.
 * @param {string} newPassword
 * @return {boolean}
 */
function setAdminPassword(newPassword) {
  var pwd = String(newPassword || '').trim();
  if (!pwd) {
    throw new Error('Password baru tidak boleh kosong.');
  }
  PropertiesService.getScriptProperties().setProperty(PROP_ADMIN_PASSWORD, pwd);
  return true;
}

/**
 * Mengambil password admin tersimpan, menginisialisasi default jika belum ada.
 * @return {string}
 */
function getConfiguredAdminPassword_() {
  var props = PropertiesService.getScriptProperties();
  var saved = props.getProperty(PROP_ADMIN_PASSWORD);
  if (!saved) {
    props.setProperty(PROP_ADMIN_PASSWORD, DEFAULT_ADMIN_PASSWORD);
    return DEFAULT_ADMIN_PASSWORD;
  }
  return saved;
}

/**
 * Menyajikan halaman utama Web App.
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Portal Project Apps Script')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Menyertakan konten file HTML parsial (Style / Script) ke dalam template.
 * @param {string} filename
 * @return {string}
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
