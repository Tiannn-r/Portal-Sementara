/**
 * Portal Project Apps Script — Service CRUD & Validasi
 */

var ALLOWED_STATUSES = ['Ide', 'Dikerjakan', 'Aktif', 'Arsip'];
var LOCK_TIMEOUT_MS = 10000;

/**
 * Mengambil seluruh daftar project, diurutkan berdasarkan terakhir diubah (terbaru di atas).
 * Semua tanggal dikonversi ke string ISO 8601 agar aman diserialisasi oleh google.script.run.
 * @return {Array<Object>}
 */
function getProjects() {
  var sheet = getOrInitProjectsSheet_();

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }

  var values = sheet.getRange(2, 1, lastRow - 1, PROJECT_HEADERS.length).getValues();
  var projects = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var id = toTrimmedString_(row[0]);
    var nama = toTrimmedString_(row[1]);

    if (!id && !nama) {
      continue;
    }

    projects.push(rowToProjectObject_(row));
  }

  projects.sort(function (a, b) {
    var timeA = a.diubah ? Date.parse(a.diubah) : 0;
    var timeB = b.diubah ? Date.parse(b.diubah) : 0;
    if (isNaN(timeA)) timeA = 0;
    if (isNaN(timeB)) timeB = 0;
    return timeB - timeA;
  });

  return projects;
}

/**
 * Memverifikasi password sebelum mengizinkan penambahan project baru.
 * @param {string} password
 * @return {boolean}
 */
function verifyAdminPassword(password) {
  var input = toTrimmedString_(password);
  var expected = getConfiguredAdminPassword_();
  if (!input || input !== expected) {
    throw new Error('Password salah.');
  }
  return true;
}

/**
 * Menyimpan project baru atau memperbarui project yang sudah ada.
 * @param {Object} data
 * @param {string=} password Wajib untuk penambahan project baru
 * @return {Object} Project tersimpan dengan timestamp ISO 8601
 */
function saveProject(data, password) {
  var cleanData = validate(data);
  if (!cleanData.id) {
    verifyAdminPassword(password);
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);

  try {
    var sheet = getOrInitProjectsSheet_();
    var now = new Date();
    var nowIso = now.toISOString();

    if (!cleanData.id) {
      var newId = Utilities.getUuid();
      var newRow = [
        newId,
        cleanData.nama,
        cleanData.deskripsi,
        cleanData.kategori,
        cleanData.status,
        cleanData.url_webapp,
        cleanData.url_script,
        cleanData.url_sheet,
        cleanData.catatan,
        now,
        now
      ];

      sheet.appendRow(newRow);

      return {
        id: newId,
        nama: cleanData.nama,
        deskripsi: cleanData.deskripsi,
        kategori: cleanData.kategori,
        status: cleanData.status,
        url_webapp: cleanData.url_webapp,
        url_script: cleanData.url_script,
        url_sheet: cleanData.url_sheet,
        catatan: cleanData.catatan,
        dibuat: nowIso,
        diubah: nowIso
      };
    }

    var rowInfo = findRowById_(sheet, cleanData.id);
    if (!rowInfo) {
      throw new Error('Project dengan ID "' + cleanData.id + '" tidak ditemukan.');
    }

    var existingDibuat = rowInfo.values[9];
    var dibuatValue = existingDibuat instanceof Date || String(existingDibuat).trim() !== ''
      ? existingDibuat
      : now;
    var dibuatIso = toIsoString_(dibuatValue) || nowIso;

    var updatedRow = [
      cleanData.id,
      cleanData.nama,
      cleanData.deskripsi,
      cleanData.kategori,
      cleanData.status,
      cleanData.url_webapp,
      cleanData.url_script,
      cleanData.url_sheet,
      cleanData.catatan,
      dibuatValue,
      now
    ];

    sheet.getRange(rowInfo.rowNumber, 1, 1, PROJECT_HEADERS.length).setValues([updatedRow]);

    return {
      id: cleanData.id,
      nama: cleanData.nama,
      deskripsi: cleanData.deskripsi,
      kategori: cleanData.kategori,
      status: cleanData.status,
      url_webapp: cleanData.url_webapp,
      url_script: cleanData.url_script,
      url_sheet: cleanData.url_sheet,
      catatan: cleanData.catatan,
      dibuat: dibuatIso,
      diubah: nowIso
    };
  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Menghapus project berdasarkan ID.
 * @param {string} id
 * @return {boolean}
 */
function deleteProject(id) {
  var targetId = toTrimmedString_(id);
  if (!targetId) {
    throw new Error('ID project tidak valid.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);

  try {
    var sheet = getOrInitProjectsSheet_();
    var rowInfo = findRowById_(sheet, targetId);
    if (!rowInfo) {
      throw new Error('Project dengan ID "' + targetId + '" tidak ditemukan.');
    }

    sheet.deleteRow(rowInfo.rowNumber);
    return true;
  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Memvalidasi dan menormalisasi payload project sebelum disimpan.
 * @param {Object} data
 * @return {Object} Data yang sudah di-trim dan tervalidasi
 */
function validate(data) {
  if (!data || typeof data !== 'object') {
    throw new Error('Data project tidak valid.');
  }

  var nama = toTrimmedString_(data.nama);
  if (!nama) {
    throw new Error('Nama project wajib diisi.');
  }

  var status = toTrimmedString_(data.status);
  if (ALLOWED_STATUSES.indexOf(status) === -1) {
    throw new Error('Status tidak valid. Pilihan yang diperbolehkan: ' + ALLOWED_STATUSES.join(', ') + '.');
  }

  var urlWebapp = validateOptionalHttpsUrl_(data.url_webapp, 'URL Web App');
  var urlScript = validateOptionalHttpsUrl_(data.url_script, 'URL Script Editor');
  var urlSheet = validateOptionalHttpsUrl_(data.url_sheet, 'URL Spreadsheet');

  return {
    id: toTrimmedString_(data.id),
    nama: nama,
    deskripsi: toTrimmedString_(data.deskripsi),
    kategori: toTrimmedString_(data.kategori),
    status: status,
    url_webapp: urlWebapp,
    url_script: urlScript,
    url_sheet: urlSheet,
    catatan: toTrimmedString_(data.catatan)
  };
}

/**
 * Memvalidasi URL opsional: jika diisi, wajib diawali "https://".
 * @param {*} rawUrl
 * @param {string} label
 * @return {string}
 */
function validateOptionalHttpsUrl_(rawUrl, label) {
  var url = toTrimmedString_(rawUrl);
  if (!url) {
    return '';
  }

  if (url.indexOf('https://') !== 0 || url.length <= 8 || /\s/.test(url)) {
    throw new Error(label + ' tidak valid. Jika diisi, URL harus diawali https:// tanpa spasi.');
  }

  return url;
}

/**
 * Mengambil sheet Projects atau membuatnya jika belum tersedia.
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrInitProjectsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    return setup();
  }
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = setup();
  }
  return sheet;
}

/**
 * Mencari baris project berdasarkan kolom id (kolom 1).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} targetId
 * @return {{rowNumber: number, values: Array}|null}
 */
function findRowById_(sheet, targetId) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return null;
  }

  var values = sheet.getRange(2, 1, lastRow - 1, PROJECT_HEADERS.length).getValues();
  for (var i = 0; i < values.length; i++) {
    if (toTrimmedString_(values[i][0]) === targetId) {
      return {
        rowNumber: i + 2,
        values: values[i]
      };
    }
  }

  return null;
}

/**
 * Mengonversi array baris Sheet menjadi objek project yang aman diserialisasi.
 * @param {Array} row
 * @return {Object}
 */
function rowToProjectObject_(row) {
  return {
    id: toTrimmedString_(row[0]),
    nama: toTrimmedString_(row[1]),
    deskripsi: toTrimmedString_(row[2]),
    kategori: toTrimmedString_(row[3]),
    status: toTrimmedString_(row[4]),
    url_webapp: toTrimmedString_(row[5]),
    url_script: toTrimmedString_(row[6]),
    url_sheet: toTrimmedString_(row[7]),
    catatan: toTrimmedString_(row[8]),
    dibuat: toIsoString_(row[9]),
    diubah: toIsoString_(row[10])
  };
}

/**
 * Mengonversi nilai Date atau string tanggal ke string ISO 8601.
 * @param {*} value
 * @return {string}
 */
function toIsoString_(value) {
  if (value === null || value === undefined || value === '') {
    return '';
  }

  if (value instanceof Date) {
    return isNaN(value.getTime()) ? '' : value.toISOString();
  }

  var parsed = new Date(value);
  return isNaN(parsed.getTime()) ? '' : parsed.toISOString();
}

/**
 * Mengonversi nilai menjadi string yang di-trim dengan aman.
 * @param {*} value
 * @return {string}
 */
function toTrimmedString_(value) {
  if (value === null || value === undefined) {
    return '';
  }
  return String(value).trim();
}
