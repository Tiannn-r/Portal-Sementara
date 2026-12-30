/**
 * Portal Project Apps Script — Entry Point & Setup
 */

var SHEET_NAME = 'Projects';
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
 * Menyiapkan sheet "Projects" beserta header secara idempoten.
 * Dapat dijalankan manual dari editor Apps Script sebelum deploy.
 */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat ke Google Sheet.');
  }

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

  return sheet;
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
