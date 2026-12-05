/**
 * Portal Absensi Siswa & Bimbingan Konseling (SiAbsen & BK) - SMA Pancasila
 * Backend Google Apps Script (Bound Script ke Google Sheets)
 */

var UPLOAD_FOLDER_NAME = 'SiAbsenBK_Uploads';
var MAX_FILE_BYTES = 1048576; // 1 MB
var APP_TIMEZONE = 'Asia/Jakarta';

var SHEET_CONFIG = {
  DataSiswa: {
    headers: ['NIS', 'Nama', 'Kelas', 'JK', 'KontakWali'],
    textCols: [1, 5]
  },
  Absensi: {
    headers: ['ID', 'Tanggal', 'NIS', 'Nama', 'Kelas', 'Status', 'Keterangan', 'TahunAjaran'],
    textCols: [1, 2, 3, 8]
  },
  BimbinganKonseling: {
    headers: [
      'ID', 'Tanggal', 'NIS', 'Nama', 'Kelas', 'Kategori', 'Uraian',
      'TindakLanjut', 'Status', 'GuruBK', 'LampiranNama', 'LampiranTipe',
      'LampiranUrl', 'TahunAjaran'
    ],
    textCols: [1, 2, 3, 13, 14]
  },
  PengaturanProfil: {
    headers: ['Kunci', 'Nilai'],
    textCols: [1, 2]
  },
  TahunAjaran: {
    headers: ['ID', 'Nama', 'Semester', 'TanggalMulai', 'TanggalSelesai', 'Aktif'],
    textCols: [1, 2, 4, 5]
  },
  LogAktivitas: {
    headers: ['ID', 'Waktu', 'Modul', 'Aksi', 'Detail'],
    textCols: [1, 2]
  }
};

var DEFAULT_PROFIL = {
  logoInisial: 'BK',
  logoUrl: '',
  namaAplikasi: 'SiAbsen & BK',
  namaSekolah: 'SMA Pancasila',
  npsn: '20532190',
  kepalaSekolah: 'Drs. Hendra Wijaya, M.Pd',
  guruBkDefault: 'Dra. Ratna Dewi, M.Pd',
  alamatSekolah: 'Jl. Nusantara Raya No. 45, Surabaya, Jawa Timur'
};

/**
 * Entry point Web App Google Apps Script.
 */
function doGet(e) {
  try {
    var profil = readProfilMap_();
    var title = (profil.namaAplikasi || 'SiAbsen & BK') + ' - ' + (profil.namaSekolah || 'SMA Pancasila');
    return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle(title)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    Logger.log('doGet error: ' + err.message);
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:24px;"><h3>Terjadi kesalahan memuat aplikasi</h3><p>' +
      String(err.message) + '</p></div>'
    );
  }
}

/**
 * Menyiapkan seluruh 6 sheet, header terformat, frozen row, format teks, data default, dan folder Drive (idempotent).
 */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Script harus terikat (bound) pada file Google Sheets.');
  }

  var names = Object.keys(SHEET_CONFIG);
  for (var i = 0; i < names.length; i++) {
    var name = names[i];
    var cfg = SHEET_CONFIG[name];
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }

    var headerRange = sheet.getRange(1, 1, 1, cfg.headers.length);
    var existingHeader = headerRange.getValues()[0];
    var isEmptyHeader = String(existingHeader[0] || '').trim() === '';
    if (isEmptyHeader) {
      headerRange.setValues([cfg.headers]);
    }
    headerRange
      .setFontWeight('bold')
      .setBackground('#1e3a5f')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);

    var maxRows = Math.max(sheet.getMaxRows(), 50);
    for (var c = 0; c < cfg.textCols.length; c++) {
      sheet.getRange(2, cfg.textCols[c], maxRows - 1, 1).setNumberFormat('@');
    }
  }

  // Isi default PengaturanProfil jika masih kosong
  var shProfil = ss.getSheetByName('PengaturanProfil');
  if (shProfil.getLastRow() < 2) {
    var keys = Object.keys(DEFAULT_PROFIL);
    var profRows = [];
    for (var p = 0; p < keys.length; p++) {
      profRows.push([keys[p], DEFAULT_PROFIL[keys[p]]]);
    }
    shProfil.getRange(2, 1, profRows.length, 2).setNumberFormat('@').setValues(profRows);
  }

  // Isi default 1 TahunAjaran aktif jika masih kosong
  var shTa = ss.getSheetByName('TahunAjaran');
  if (shTa.getLastRow() < 2) {
    var taRow = [['TA-20262027-GANJIL', '2026/2027', 'Ganjil', '2026-07-13', '2026-12-19', 'YA']];
    shTa.getRange(2, 1, 1, 6).setNumberFormat('@').setValues(taRow);
  }

  getUploadFolder_();
  logActivity_('Sistem', 'SETUP', 'Inisialisasi struktur database dan folder Drive selesai.');
  Logger.log('setupSheets selesai.');
  return { status: 'OK' };
}

/**
 * Helper mengambil sheet tertentu dan memastikan sudah tersedia.
 */
function getSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan.');
  }
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    setupSheets();
    sheet = ss.getSheetByName(name);
  }
  return sheet;
}

/**
 * Helper konversi nilai sel (termasuk Date) menjadi string aman untuk dikirim ke frontend.
 */
function cellToStr_(val, isDateOnly) {
  if (val === null || val === undefined) {
    return '';
  }
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, APP_TIMEZONE, isDateOnly ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
  }
  return String(val).trim();
}

/**
 * Helper mengambil tanggal hari ini (yyyy-MM-dd).
 */
function todayStr_() {
  return Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy-MM-dd');
}

/**
 * Helper mencatat 1 baris audit ke sheet LogAktivitas.
 */
function logActivity_(modul, aksi, detail) {
  try {
    var sheet = getSheet_('LogAktivitas');
    var now = new Date();
    var id = 'LOG-' + Utilities.formatDate(now, APP_TIMEZONE, 'yyyyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
    var waktu = Utilities.formatDate(now, APP_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    var row = [id, waktu, String(modul || ''), String(aksi || ''), String(detail || '')];
    var nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, 5).setNumberFormat('@').setValues([row]);
  } catch (err) {
    Logger.log('logActivity_ warning: ' + err.message);
  }
}

/**
 * Mencatat aktivitas pengiriman notifikasi WhatsApp ke Kontak Wali dari frontend.
 */
function logWhatsappNotification(payload) {
  if (!payload || !payload.nis) {
    throw new Error('Data notifikasi WhatsApp tidak lengkap.');
  }
  var detail = 'Kirim WA ke wali ' + String(payload.nama || '') + ' (NIS: ' + String(payload.nis) +
    ', ' + String(payload.kelas || '') + ') - Status ' + String(payload.status || '') +
    ' tgl ' + String(payload.tanggal || '') + ' ke ' + String(payload.phone || '');
  logActivity_('WhatsApp', 'KIRIM_NOTIF_ABSENSI', detail);
  return { ok: true };
}

/**
 * Helper mengambil atau membuat folder Google Drive khusus SiAbsenBK_Uploads.
 */
function getUploadFolder_() {
  var folders = DriveApp.getFoldersByName(UPLOAD_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(UPLOAD_FOLDER_NAME);
}

/**
 * Helper ekstrak ID file Google Drive dari URL.
 */
function extractDriveId_(url) {
  if (!url) {
    return '';
  }
  var str = String(url);
  var m1 = str.match(/\/d\/([a-zA-Z0-9_-]{10,})/);
  if (m1 && m1[1]) {
    return m1[1];
  }
  var m2 = str.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (m2 && m2[1]) {
    return m2[1];
  }
  return '';
}

/**
 * Helper memindahkan file Google Drive lama ke trash.
 */
function trashDriveFileByUrl_(url) {
  try {
    var fileId = extractDriveId_(url);
    if (fileId) {
      DriveApp.getFileById(fileId).setTrashed(true);
    }
  } catch (err) {
    Logger.log('trashDriveFileByUrl_ warning: ' + err.message);
  }
}

/**
 * Helper validasi dan unggah file Base64 ke Google Drive (maksimal 1 MB).
 */
function saveBase64ToDrive_(fileObj, allowedMimes, prefix) {
  if (!fileObj || !fileObj.base64 || !fileObj.mimeType) {
    throw new Error('Data file unggahan tidak lengkap.');
  }
  if (allowedMimes.indexOf(fileObj.mimeType) === -1) {
    throw new Error('Format file tidak didukung: ' + fileObj.mimeType);
  }

  var rawBase64 = String(fileObj.base64);
  var commaIdx = rawBase64.indexOf(',');
  if (commaIdx !== -1) {
    rawBase64 = rawBase64.substring(commaIdx + 1);
  }
  var bytes = Utilities.base64Decode(rawBase64);
  if (bytes.length > MAX_FILE_BYTES) {
    throw new Error('Ukuran file melebihi batas maksimal 1 MB.');
  }

  var safeName = (prefix || 'FILE') + '_' + new Date().getTime() + '_' + String(fileObj.name || 'upload').replace(/[^a-zA-Z0-9._-]/g, '_');
  var blob = Utilities.newBlob(bytes, fileObj.mimeType, safeName);
  var folder = getUploadFolder_();
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  var fileId = file.getId();
  var url = fileObj.mimeType === 'application/pdf'
    ? ('https://drive.google.com/file/d/' + fileId + '/view')
    : ('https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200');

  return {
    id: fileId,
    name: String(fileObj.name || safeName),
    mimeType: fileObj.mimeType,
    url: url
  };
}

/**
 * Helper membaca sheet PengaturanProfil menjadi objek key-value.
 */
function readProfilMap_() {
  var profil = {};
  var defKeys = Object.keys(DEFAULT_PROFIL);
  for (var i = 0; i < defKeys.length; i++) {
    profil[defKeys[i]] = DEFAULT_PROFIL[defKeys[i]];
  }
  var sheet = getSheet_('PengaturanProfil');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return profil;
  }
  var values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (var r = 0; r < values.length; r++) {
    var k = cellToStr_(values[r][0], false);
    if (k) {
      profil[k] = cellToStr_(values[r][1], false);
    }
  }
  return profil;
}

/**
 * Helper menyimpan objek profil ke sheet PengaturanProfil.
 */
function writeProfilMap_(profilObj) {
  var sheet = getSheet_('PengaturanProfil');
  var keys = Object.keys(DEFAULT_PROFIL);
  var rows = [];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    rows.push([k, String(profilObj[k] !== undefined ? profilObj[k] : DEFAULT_PROFIL[k])]);
  }
  replaceSheetRows_('PengaturanProfil', rows, 2);
}

/**
 * Helper mengganti seluruh isi baris data di sebuah sheet (di bawah header).
 */
function replaceSheetRows_(sheetName, rows, numCols) {
  var sheet = getSheet_(sheetName);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, numCols).clearContent();
  }
  if (rows && rows.length > 0) {
    sheet.getRange(2, 1, rows.length, numCols).setNumberFormat('@').setValues(rows);
  }
}

/**
 * Helper membaca daftar Tahun Ajaran.
 */
function readTahunAjaranList_() {
  var sheet = getSheet_('TahunAjaran');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }
  var values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var id = cellToStr_(values[i][0], false);
    if (!id) { continue; }
    list.push({
      id: id,
      nama: cellToStr_(values[i][1], false),
      semester: cellToStr_(values[i][2], false),
      tanggalMulai: cellToStr_(values[i][3], true),
      tanggalSelesai: cellToStr_(values[i][4], true),
      aktif: cellToStr_(values[i][5], false).toUpperCase() === 'YA' ? 'YA' : 'TIDAK'
    });
  }
  return list;
}

/**
 * Helper mendapatkan label Tahun Ajaran yang sedang aktif.
 */
function getActiveTahunAjaranLabel_() {
  var list = readTahunAjaranList_();
  for (var i = 0; i < list.length; i++) {
    if (list[i].aktif === 'YA') {
      return list[i].nama + ' ' + list[i].semester;
    }
  }
  return list.length > 0 ? (list[0].nama + ' ' + list[0].semester) : '2026/2027 Ganjil';
}

/**
 * Helper membaca seluruh DataSiswa.
 */
function readSiswaList_() {
  var sheet = getSheet_('DataSiswa');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }
  var values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var nis = cellToStr_(values[i][0], false);
    if (!nis) { continue; }
    list.push({
      nis: nis,
      nama: cellToStr_(values[i][1], false),
      kelas: cellToStr_(values[i][2], false),
      jk: cellToStr_(values[i][3], false).toUpperCase(),
      kontakWali: cellToStr_(values[i][4], false)
    });
  }
  list.sort(function(a, b) {
    if (a.kelas !== b.kelas) { return a.kelas.localeCompare(b.kelas); }
    return a.nama.localeCompare(b.nama);
  });
  return list;
}

/**
 * Helper membaca seluruh Absensi.
 */
function readAbsensiList_() {
  var sheet = getSheet_('Absensi');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }
  var values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var id = cellToStr_(values[i][0], false);
    if (!id) { continue; }
    list.push({
      id: id,
      tanggal: cellToStr_(values[i][1], true),
      nis: cellToStr_(values[i][2], false),
      nama: cellToStr_(values[i][3], false),
      kelas: cellToStr_(values[i][4], false),
      status: cellToStr_(values[i][5], false),
      keterangan: cellToStr_(values[i][6], false),
      tahunAjaran: cellToStr_(values[i][7], false)
    });
  }
  list.sort(function(a, b) {
    if (a.tanggal !== b.tanggal) { return b.tanggal.localeCompare(a.tanggal); }
    if (a.kelas !== b.kelas) { return a.kelas.localeCompare(b.kelas); }
    return a.nama.localeCompare(b.nama);
  });
  return list;
}

/**
 * Helper membaca seluruh BimbinganKonseling.
 */
function readBkList_() {
  var sheet = getSheet_('BimbinganKonseling');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }
  var values = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var id = cellToStr_(values[i][0], false);
    if (!id) { continue; }
    list.push({
      id: id,
      tanggal: cellToStr_(values[i][1], true),
      nis: cellToStr_(values[i][2], false),
      nama: cellToStr_(values[i][3], false),
      kelas: cellToStr_(values[i][4], false),
      kategori: cellToStr_(values[i][5], false),
      uraian: cellToStr_(values[i][6], false),
      tindakLanjut: cellToStr_(values[i][7], false),
      status: cellToStr_(values[i][8], false),
      guruBk: cellToStr_(values[i][9], false),
      lampiranNama: cellToStr_(values[i][10], false),
      lampiranTipe: cellToStr_(values[i][11], false),
      lampiranUrl: cellToStr_(values[i][12], false),
      tahunAjaran: cellToStr_(values[i][13], false)
    });
  }
  list.sort(function(a, b) {
    if (a.tanggal !== b.tanggal) { return b.tanggal.localeCompare(a.tanggal); }
    return b.id.localeCompare(a.id);
  });
  return list;
}

/**
 * Mengambil seluruh data aplikasi secara real-time langsung dari Google Sheets.
 */
function getInitialData() {
  return {
    today: todayStr_(),
    profil: readProfilMap_(),
    tahunAjaran: readTahunAjaranList_(),
    siswa: readSiswaList_(),
    absensi: readAbsensiList_(),
    bk: readBkList_()
  };
}

/* ==================== CRUD DATA SISWA ==================== */

/**
 * Menambah atau memperbarui 1 data siswa dengan validasi NIS unik.
 */
function saveSiswa(payload) {
  if (!payload) { throw new Error('Data siswa kosong.'); }
  var originalNis = String(payload.originalNis || '').trim();
  var nis = String(payload.nis || '').trim();
  var nama = String(payload.nama || '').trim();
  var kelas = String(payload.kelas || '').trim();
  var jk = String(payload.jk || '').trim().toUpperCase();
  var kontakWali = String(payload.kontakWali || '').trim();

  if (!nis || !nama || !kelas) {
    throw new Error('NIS, Nama, dan Kelas wajib diisi.');
  }
  if (jk !== 'L' && jk !== 'P') {
    throw new Error('Jenis kelamin wajib L atau P.');
  }

  var sheet = getSheet_('DataSiswa');
  var lastRow = sheet.getLastRow();
  var values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 5).getValues() : [];

  var editIndex = -1;
  for (var i = 0; i < values.length; i++) {
    var rowNis = cellToStr_(values[i][0], false);
    if (originalNis && rowNis === originalNis) {
      editIndex = i;
    } else if (rowNis === nis) {
      throw new Error('NIS "' + nis + '" sudah terdaftar pada siswa lain.');
    }
  }

  var rowArr = [nis, nama, kelas, jk, kontakWali];
  if (editIndex !== -1) {
    sheet.getRange(editIndex + 2, 1, 1, 5).setNumberFormat('@').setValues([rowArr]);
    logActivity_('DataSiswa', 'EDIT', 'Update siswa NIS ' + nis + ' (' + nama + ')');
  } else {
    sheet.getRange(lastRow + 1, 1, 1, 5).setNumberFormat('@').setValues([rowArr]);
    logActivity_('DataSiswa', 'TAMBAH', 'Tambah siswa NIS ' + nis + ' (' + nama + ')');
  }
  return getInitialData();
}

/**
 * Menghapus 1 data siswa berdasarkan NIS.
 */
function deleteSiswa(nis) {
  var targetNis = String(nis || '').trim();
  if (!targetNis) { throw new Error('NIS tidak valid.'); }

  var sheet = getSheet_('DataSiswa');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { throw new Error('Data siswa kosong.'); }

  var values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  for (var i = 0; i < values.length; i++) {
    if (cellToStr_(values[i][0], false) === targetNis) {
      var nama = cellToStr_(values[i][1], false);
      sheet.deleteRow(i + 2);
      logActivity_('DataSiswa', 'HAPUS', 'Hapus siswa NIS ' + targetNis + ' (' + nama + ')');
      return getInitialData();
    }
  }
  throw new Error('Siswa dengan NIS "' + targetNis + '" tidak ditemukan.');
}

/**
 * Menghapus seluruh data siswa di sheet DataSiswa.
 */
function deleteAllSiswa() {
  var sheet = getSheet_('DataSiswa');
  var count = Math.max(0, sheet.getLastRow() - 1);
  if (count > 0) {
    sheet.getRange(2, 1, count, 5).clearContent();
  }
  logActivity_('DataSiswa', 'HAPUS_SEMUA', 'Menghapus seluruh ' + count + ' data siswa.');
  return getInitialData();
}

/**
 * Import massal (upsert berdasarkan NIS) dari file CSV siswa.
 */
function importSiswaBulk(rows) {
  if (!rows || !Array.isArray(rows) || rows.length === 0) {
    throw new Error('Tidak ada baris valid untuk diimpor.');
  }

  var existing = readSiswaList_();
  var map = {};
  for (var i = 0; i < existing.length; i++) {
    map[existing[i].nis] = existing[i];
  }

  var added = 0;
  var updated = 0;
  for (var j = 0; j < rows.length; j++) {
    var r = rows[j];
    var nis = String(r.nis || '').trim();
    var nama = String(r.nama || '').trim();
    var kelas = String(r.kelas || '').trim();
    var jk = String(r.jk || '').trim().toUpperCase();
    var kontakWali = String(r.kontakWali || '').trim();
    if (!nis || !nama || !kelas || (jk !== 'L' && jk !== 'P')) {
      continue;
    }
    if (map[nis]) {
      updated++;
    } else {
      added++;
    }
    map[nis] = { nis: nis, nama: nama, kelas: kelas, jk: jk, kontakWali: kontakWali };
  }

  var allKeys = Object.keys(map);
  var outRows = [];
  for (var k = 0; k < allKeys.length; k++) {
    var s = map[allKeys[k]];
    outRows.push([s.nis, s.nama, s.kelas, s.jk, s.kontakWali]);
  }
  replaceSheetRows_('DataSiswa', outRows, 5);
  logActivity_('DataSiswa', 'IMPORT_CSV', 'Import CSV: ' + added + ' baru, ' + updated + ' diperbarui.');

  return {
    added: added,
    updated: updated,
    data: getInitialData()
  };
}

/* ==================== ABSENSI SISWA ==================== */

/**
 * Menyimpan absensi massal harian per kelas (upsert berdasarkan ID ABS-YYYYMMDD-NIS).
 */
function saveAbsensiBatch(payload) {
  if (!payload || !payload.tanggal || !payload.kelas || !Array.isArray(payload.records) || payload.records.length === 0) {
    throw new Error('Tanggal, Kelas, dan daftar absensi siswa wajib diisi.');
  }

  var tanggal = String(payload.tanggal).trim();
  var kelas = String(payload.kelas).trim();
  var validStatuses = ['Hadir', 'Sakit', 'Izin', 'Alpa'];
  var taAktif = getActiveTahunAjaranLabel_();
  var dateCompact = tanggal.replace(/-/g, '');

  var existing = readAbsensiList_();
  var map = {};
  for (var i = 0; i < existing.length; i++) {
    map[existing[i].id] = existing[i];
  }

  for (var r = 0; r < payload.records.length; r++) {
    var rec = payload.records[r];
    var nis = String(rec.nis || '').trim();
    var status = String(rec.status || 'Hadir').trim();
    if (!nis) { continue; }
    if (validStatuses.indexOf(status) === -1) {
      throw new Error('Status absensi tidak valid untuk NIS ' + nis);
    }
    var id = 'ABS-' + dateCompact + '-' + nis;
    map[id] = {
      id: id,
      tanggal: tanggal,
      nis: nis,
      nama: String(rec.nama || '').trim(),
      kelas: String(rec.kelas || kelas).trim(),
      status: status,
      keterangan: String(rec.keterangan || '').trim(),
      tahunAjaran: taAktif
    };
  }

  var keys = Object.keys(map);
  var outRows = [];
  for (var k = 0; k < keys.length; k++) {
    var a = map[keys[k]];
    outRows.push([a.id, a.tanggal, a.nis, a.nama, a.kelas, a.status, a.keterangan, a.tahunAjaran]);
  }
  replaceSheetRows_('Absensi', outRows, 8);
  logActivity_('Absensi', 'SIMPAN_BATCH', 'Absensi ' + kelas + ' tanggal ' + tanggal + ' (' + payload.records.length + ' siswa)');
  return getInitialData();
}

/**
 * Menghapus 1 catatan absensi berdasarkan ID.
 */
function deleteAbsensi(id) {
  var targetId = String(id || '').trim();
  if (!targetId) { throw new Error('ID absensi tidak valid.'); }

  var sheet = getSheet_('Absensi');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { throw new Error('Data absensi kosong.'); }

  var values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  for (var i = 0; i < values.length; i++) {
    if (cellToStr_(values[i][0], false) === targetId) {
      sheet.deleteRow(i + 2);
      logActivity_('Absensi', 'HAPUS', 'Hapus catatan absensi ID ' + targetId);
      return getInitialData();
    }
  }
  throw new Error('Catatan absensi tidak ditemukan.');
}

/* ==================== BIMBINGAN KONSELING (BK) ==================== */

/**
 * Menyimpan (tambah/edit) sesi Bimbingan Konseling beserta unggah/hapus lampiran di Drive.
 */
function saveBK(payload) {
  if (!payload) { throw new Error('Data BK kosong.'); }
  var id = String(payload.id || '').trim();
  var tanggal = String(payload.tanggal || '').trim();
  var nis = String(payload.nis || '').trim();
  var nama = String(payload.nama || '').trim();
  var kelas = String(payload.kelas || '').trim();
  var kategori = String(payload.kategori || '').trim();
  var uraian = String(payload.uraian || '').trim();
  var tindakLanjut = String(payload.tindakLanjut || '').trim();
  var status = String(payload.status || '').trim();
  var guruBk = String(payload.guruBk || '').trim();

  if (!tanggal || !nis || !nama || !kategori || !uraian || !status || !guruBk) {
    throw new Error('Tanggal, Siswa, Kategori, Uraian, Status, dan Guru BK wajib diisi.');
  }

  var sheet = getSheet_('BimbinganKonseling');
  var lastRow = sheet.getLastRow();
  var values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 14).getValues() : [];

  var editIndex = -1;
  var oldUrl = '';
  var lampiranNama = '';
  var lampiranTipe = '';
  var lampiranUrl = '';
  var tahunAjaran = getActiveTahunAjaranLabel_();

  if (id) {
    for (var i = 0; i < values.length; i++) {
      if (cellToStr_(values[i][0], false) === id) {
        editIndex = i;
        lampiranNama = cellToStr_(values[i][10], false);
        lampiranTipe = cellToStr_(values[i][11], false);
        lampiranUrl = cellToStr_(values[i][12], false);
        oldUrl = lampiranUrl;
        tahunAjaran = cellToStr_(values[i][13], false) || tahunAjaran;
        break;
      }
    }
  }

  if (payload.removeLampiran && oldUrl) {
    trashDriveFileByUrl_(oldUrl);
    lampiranNama = '';
    lampiranTipe = '';
    lampiranUrl = '';
    oldUrl = '';
  }

  if (payload.lampiranFile) {
    var uploaded = saveBase64ToDrive_(
      payload.lampiranFile,
      ['image/jpeg', 'image/png', 'application/pdf'],
      'BK_' + nis
    );
    if (oldUrl) {
      trashDriveFileByUrl_(oldUrl);
    }
    lampiranNama = uploaded.name;
    lampiranTipe = uploaded.mimeType;
    lampiranUrl = uploaded.url;
  }

  if (editIndex === -1) {
    id = 'BK-' + Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
  }

  var rowArr = [
    id, tanggal, nis, nama, kelas, kategori, uraian, tindakLanjut,
    status, guruBk, lampiranNama, lampiranTipe, lampiranUrl, tahunAjaran
  ];

  if (editIndex !== -1) {
    sheet.getRange(editIndex + 2, 1, 1, 14).setNumberFormat('@').setValues([rowArr]);
    logActivity_('BimbinganKonseling', 'EDIT', 'Edit sesi BK ' + id + ' (' + nama + ')');
  } else {
    sheet.getRange(lastRow + 1, 1, 1, 14).setNumberFormat('@').setValues([rowArr]);
    logActivity_('BimbinganKonseling', 'TAMBAH', 'Tambah sesi BK ' + id + ' (' + nama + ')');
  }
  return getInitialData();
}

/**
 * Menghapus 1 sesi Bimbingan Konseling dan memindahkan lampiran Drive ke trash jika ada.
 */
function deleteBK(id) {
  var targetId = String(id || '').trim();
  if (!targetId) { throw new Error('ID BK tidak valid.'); }

  var sheet = getSheet_('BimbinganKonseling');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { throw new Error('Data BK kosong.'); }

  var values = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
  for (var i = 0; i < values.length; i++) {
    if (cellToStr_(values[i][0], false) === targetId) {
      var lampiranUrl = cellToStr_(values[i][12], false);
      if (lampiranUrl) {
        trashDriveFileByUrl_(lampiranUrl);
      }
      sheet.deleteRow(i + 2);
      logActivity_('BimbinganKonseling', 'HAPUS', 'Hapus sesi BK ' + targetId);
      return getInitialData();
    }
  }
  throw new Error('Catatan BK tidak ditemukan.');
}

/* ==================== PENGATURAN PROFIL & LOGO ==================== */

/**
 * Menyimpan perubahan data teks profil sekolah dan aplikasi.
 */
function saveProfil(payload) {
  if (!payload) { throw new Error('Data profil kosong.'); }
  var current = readProfilMap_();
  current.logoInisial = String(payload.logoInisial || 'BK').trim().toUpperCase().substring(0, 3) || 'BK';
  current.namaAplikasi = String(payload.namaAplikasi || '').trim();
  current.namaSekolah = String(payload.namaSekolah || '').trim();
  current.npsn = String(payload.npsn || '').trim();
  current.kepalaSekolah = String(payload.kepalaSekolah || '').trim();
  current.guruBkDefault = String(payload.guruBkDefault || '').trim();
  current.alamatSekolah = String(payload.alamatSekolah || '').trim();

  if (!current.namaAplikasi || !current.namaSekolah || !current.npsn) {
    throw new Error('Nama Aplikasi, Nama Sekolah, dan NPSN wajib diisi.');
  }

  writeProfilMap_(current);
  logActivity_('PengaturanProfil', 'UBAH_PROFIL', 'Perbarui profil sekolah: ' + current.namaSekolah);
  return getInitialData();
}

/**
 * Mengunggah foto logo profil (JPG/PNG maks 1 MB) ke Google Drive dan menyimpannya ke profil.
 */
function uploadLogoProfil(fileObj) {
  var uploaded = saveBase64ToDrive_(fileObj, ['image/jpeg', 'image/png'], 'LOGO');
  var current = readProfilMap_();
  if (current.logoUrl) {
    trashDriveFileByUrl_(current.logoUrl);
  }
  current.logoUrl = uploaded.url;
  writeProfilMap_(current);
  logActivity_('PengaturanProfil', 'UPLOAD_LOGO', 'Unggah logo baru: ' + uploaded.name);
  return getInitialData();
}

/**
 * Menghapus foto logo profil dari Drive dan kembali memakai inisial huruf.
 */
function removeLogoProfil() {
  var current = readProfilMap_();
  if (current.logoUrl) {
    trashDriveFileByUrl_(current.logoUrl);
  }
  current.logoUrl = '';
  writeProfilMap_(current);
  logActivity_('PengaturanProfil', 'HAPUS_LOGO', 'Logo foto dihapus, kembali ke inisial.');
  return getInitialData();
}

/* ==================== MANAJEMEN TAHUN AJARAN ==================== */

/**
 * Menambah atau mengedit data Tahun Ajaran.
 */
function saveTahunAjaran(payload) {
  if (!payload) { throw new Error('Data Tahun Ajaran kosong.'); }
  var id = String(payload.id || '').trim();
  var nama = String(payload.nama || '').trim();
  var semester = String(payload.semester || '').trim();
  var mulai = String(payload.tanggalMulai || '').trim();
  var selesai = String(payload.tanggalSelesai || '').trim();

  if (!nama || (semester !== 'Ganjil' && semester !== 'Genap') || !mulai || !selesai) {
    throw new Error('Nama Tahun Ajaran, Semester, Tanggal Mulai, dan Tanggal Selesai wajib diisi.');
  }

  var list = readTahunAjaranList_();
  var found = false;
  for (var i = 0; i < list.length; i++) {
    if (id && list[i].id === id) {
      list[i].nama = nama;
      list[i].semester = semester;
      list[i].tanggalMulai = mulai;
      list[i].tanggalSelesai = selesai;
      found = true;
      break;
    }
  }
  if (!found) {
    id = 'TA-' + new Date().getTime();
    list.push({
      id: id,
      nama: nama,
      semester: semester,
      tanggalMulai: mulai,
      tanggalSelesai: selesai,
      aktif: list.length === 0 ? 'YA' : 'TIDAK'
    });
  }

  var rows = [];
  for (var r = 0; r < list.length; r++) {
    rows.push([list[r].id, list[r].nama, list[r].semester, list[r].tanggalMulai, list[r].tanggalSelesai, list[r].aktif]);
  }
  replaceSheetRows_('TahunAjaran', rows, 6);
  logActivity_('TahunAjaran', found ? 'EDIT' : 'TAMBAH', nama + ' ' + semester);
  return getInitialData();
}

/**
 * Mengaktifkan tepat 1 Tahun Ajaran dan menonaktifkan lainnya.
 */
function activateTahunAjaran(id) {
  var targetId = String(id || '').trim();
  var list = readTahunAjaranList_();
  var foundLabel = '';
  for (var i = 0; i < list.length; i++) {
    if (list[i].id === targetId) {
      list[i].aktif = 'YA';
      foundLabel = list[i].nama + ' ' + list[i].semester;
    } else {
      list[i].aktif = 'TIDAK';
    }
  }
  if (!foundLabel) {
    throw new Error('Tahun Ajaran tidak ditemukan.');
  }
  var rows = [];
  for (var r = 0; r < list.length; r++) {
    rows.push([list[r].id, list[r].nama, list[r].semester, list[r].tanggalMulai, list[r].tanggalSelesai, list[r].aktif]);
  }
  replaceSheetRows_('TahunAjaran', rows, 6);
  logActivity_('TahunAjaran', 'AKTIFKAN', 'Tahun Ajaran aktif diubah ke ' + foundLabel);
  return getInitialData();
}

/**
 * Menghapus Tahun Ajaran yang sedang nonaktif.
 */
function deleteTahunAjaran(id) {
  var targetId = String(id || '').trim();
  var list = readTahunAjaranList_();
  var remaining = [];
  var deletedLabel = '';
  for (var i = 0; i < list.length; i++) {
    if (list[i].id === targetId) {
      if (list[i].aktif === 'YA') {
        throw new Error('Tahun Ajaran yang sedang aktif tidak dapat dihapus.');
      }
      deletedLabel = list[i].nama + ' ' + list[i].semester;
    } else {
      remaining.push(list[i]);
    }
  }
  if (!deletedLabel) {
    throw new Error('Tahun Ajaran tidak ditemukan.');
  }
  var rows = [];
  for (var r = 0; r < remaining.length; r++) {
    rows.push([remaining[r].id, remaining[r].nama, remaining[r].semester, remaining[r].tanggalMulai, remaining[r].tanggalSelesai, remaining[r].aktif]);
  }
  replaceSheetRows_('TahunAjaran', rows, 6);
  logActivity_('TahunAjaran', 'HAPUS', 'Hapus Tahun Ajaran ' + deletedLabel);
  return getInitialData();
}

/* ==================== BACKUP & RESTORE DATABASE ==================== */

/**
 * Mengekspor seluruh database ke 1 objek JSON terstruktur.
 */
function exportAllDatabase() {
  var data = getInitialData();
  logActivity_('Database', 'EXPORT_JSON', 'Export penuh database JSON.');
  return {
    exportedAt: Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
    version: '1.0',
    profil: data.profil,
    tahunAjaran: data.tahunAjaran,
    siswa: data.siswa,
    absensi: data.absensi,
    bk: data.bk
  };
}

/**
 * Memulihkan database dari file JSON dengan mode replace atau merge.
 */
function restoreDatabase(payload) {
  if (!payload || !payload.data) {
    throw new Error('File backup JSON tidak valid.');
  }
  var mode = payload.mode === 'replace' ? 'replace' : 'merge';
  var d = payload.data;

  var inProfil = d.profil || null;
  var inTa = Array.isArray(d.tahunAjaran) ? d.tahunAjaran : [];
  var inSiswa = Array.isArray(d.siswa) ? d.siswa : [];
  var inAbsensi = Array.isArray(d.absensi) ? d.absensi : [];
  var inBk = Array.isArray(d.bk) ? d.bk : [];

  if (inProfil) {
    var curProf = mode === 'replace' ? {} : readProfilMap_();
    var pKeys = Object.keys(DEFAULT_PROFIL);
    for (var p = 0; p < pKeys.length; p++) {
      var pk = pKeys[p];
      if (inProfil[pk] !== undefined) {
        curProf[pk] = String(inProfil[pk]);
      } else if (curProf[pk] === undefined) {
        curProf[pk] = DEFAULT_PROFIL[pk];
      }
    }
    writeProfilMap_(curProf);
  }

  if (mode === 'replace') {
    var taRows = [];
    for (var t = 0; t < inTa.length; t++) {
      taRows.push([
        String(inTa[t].id || ('TA-' + t)), String(inTa[t].nama || ''), String(inTa[t].semester || 'Ganjil'),
        String(inTa[t].tanggalMulai || ''), String(inTa[t].tanggalSelesai || ''),
        String(inTa[t].aktif || 'TIDAK').toUpperCase() === 'YA' ? 'YA' : 'TIDAK'
      ]);
    }
    if (taRows.length > 0) { replaceSheetRows_('TahunAjaran', taRows, 6); }

    var swRows = [];
    for (var s = 0; s < inSiswa.length; s++) {
      swRows.push([
        String(inSiswa[s].nis || ''), String(inSiswa[s].nama || ''), String(inSiswa[s].kelas || ''),
        String(inSiswa[s].jk || 'L').toUpperCase(), String(inSiswa[s].kontakWali || '')
      ]);
    }
    replaceSheetRows_('DataSiswa', swRows, 5);

    var abRows = [];
    for (var a = 0; a < inAbsensi.length; a++) {
      abRows.push([
        String(inAbsensi[a].id || ''), String(inAbsensi[a].tanggal || ''), String(inAbsensi[a].nis || ''),
        String(inAbsensi[a].nama || ''), String(inAbsensi[a].kelas || ''), String(inAbsensi[a].status || 'Hadir'),
        String(inAbsensi[a].keterangan || ''), String(inAbsensi[a].tahunAjaran || '')
      ]);
    }
    replaceSheetRows_('Absensi', abRows, 8);

    var bkRows = [];
    for (var b = 0; b < inBk.length; b++) {
      bkRows.push([
        String(inBk[b].id || ''), String(inBk[b].tanggal || ''), String(inBk[b].nis || ''),
        String(inBk[b].nama || ''), String(inBk[b].kelas || ''), String(inBk[b].kategori || ''),
        String(inBk[b].uraian || ''), String(inBk[b].tindakLanjut || ''), String(inBk[b].status || 'Proses'),
        String(inBk[b].guruBk || ''), String(inBk[b].lampiranNama || ''), String(inBk[b].lampiranTipe || ''),
        String(inBk[b].lampiranUrl || ''), String(inBk[b].tahunAjaran || '')
      ]);
    }
    replaceSheetRows_('BimbinganKonseling', bkRows, 14);
  } else {
    // MERGE TahunAjaran
    if (inTa.length > 0) {
      var mapTa = {};
      var curTa = readTahunAjaranList_();
      for (var t1 = 0; t1 < curTa.length; t1++) { mapTa[curTa[t1].id] = curTa[t1]; }
      for (var t2 = 0; t2 < inTa.length; t2++) {
        if (inTa[t2].id) { mapTa[inTa[t2].id] = inTa[t2]; }
      }
      var mTaRows = [];
      var tk = Object.keys(mapTa);
      for (var t3 = 0; t3 < tk.length; t3++) {
        var oTa = mapTa[tk[t3]];
        mTaRows.push([oTa.id, oTa.nama, oTa.semester, oTa.tanggalMulai, oTa.tanggalSelesai, oTa.aktif]);
      }
      replaceSheetRows_('TahunAjaran', mTaRows, 6);
    }

    // MERGE Siswa
    if (inSiswa.length > 0) {
      var mapSw = {};
      var curSw = readSiswaList_();
      for (var s1 = 0; s1 < curSw.length; s1++) { mapSw[curSw[s1].nis] = curSw[s1]; }
      for (var s2 = 0; s2 < inSiswa.length; s2++) {
        if (inSiswa[s2].nis) { mapSw[inSiswa[s2].nis] = inSiswa[s2]; }
      }
      var mSwRows = [];
      var sk = Object.keys(mapSw);
      for (var s3 = 0; s3 < sk.length; s3++) {
        var oSw = mapSw[sk[s3]];
        mSwRows.push([oSw.nis, oSw.nama, oSw.kelas, oSw.jk, oSw.kontakWali]);
      }
      replaceSheetRows_('DataSiswa', mSwRows, 5);
    }

    // MERGE Absensi
    if (inAbsensi.length > 0) {
      var mapAb = {};
      var curAb = readAbsensiList_();
      for (var a1 = 0; a1 < curAb.length; a1++) { mapAb[curAb[a1].id] = curAb[a1]; }
      for (var a2 = 0; a2 < inAbsensi.length; a2++) {
        if (inAbsensi[a2].id) { mapAb[inAbsensi[a2].id] = inAbsensi[a2]; }
      }
      var mAbRows = [];
      var ak = Object.keys(mapAb);
      for (var a3 = 0; a3 < ak.length; a3++) {
        var oAb = mapAb[ak[a3]];
        mAbRows.push([oAb.id, oAb.tanggal, oAb.nis, oAb.nama, oAb.kelas, oAb.status, oAb.keterangan, oAb.tahunAjaran]);
      }
      replaceSheetRows_('Absensi', mAbRows, 8);
    }

    // MERGE BK
    if (inBk.length > 0) {
      var mapBk = {};
      var curBk = readBkList_();
      for (var b1 = 0; b1 < curBk.length; b1++) { mapBk[curBk[b1].id] = curBk[b1]; }
      for (var b2 = 0; b2 < inBk.length; b2++) {
        if (inBk[b2].id) { mapBk[inBk[b2].id] = inBk[b2]; }
      }
      var mBkRows = [];
      var bkKeys = Object.keys(mapBk);
      for (var b3 = 0; b3 < bkKeys.length; b3++) {
        var oBk = mapBk[bkKeys[b3]];
        mBkRows.push([
          oBk.id, oBk.tanggal, oBk.nis, oBk.nama, oBk.kelas, oBk.kategori,
          oBk.uraian, oBk.tindakLanjut, oBk.status, oBk.guruBk,
          oBk.lampiranNama, oBk.lampiranTipe, oBk.lampiranUrl, oBk.tahunAjaran
        ]);
      }
      replaceSheetRows_('BimbinganKonseling', mBkRows, 14);
    }
  }

  logActivity_(
    'Database',
    'RESTORE_JSON',
    'Restore mode ' + mode.toUpperCase() + ' (Siswa: ' + inSiswa.length + ', Absensi: ' + inAbsensi.length + ', BK: ' + inBk.length + ')'
  );
  return getInitialData();
}
