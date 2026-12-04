/**
 * ============================================================================
 * PORTAL BELAJAR PAI SMA — BACKEND (Code.gs)
 * ============================================================================
 * Struktur 8 Sheet:
 * 1. Materi           6. DetailJawaban
 * 2. PaketTugas       7. Pengguna
 * 3. BankSoal         8. LogAktivitas
 * 4. Siswa
 * 5. HasilPengerjaan
 * ============================================================================
 */

var TZ = Session.getScriptTimeZone() || 'Asia/Jakarta';

var SHEET_SCHEMA = {
  Materi: [
    'ID_Materi', 'Judul', 'Kelas', 'Elemen_PAI', 'Bab',
    'Tipe_Format', 'Link_Materi', 'Deskripsi', 'Status_Aktif', 'Tanggal_Dibuat'
  ],
  PaketTugas: [
    'ID_Paket', 'Judul', 'Jenis', 'Kelas', 'Elemen_PAI',
    'Bab', 'Durasi_Menit', 'Tenggat', 'Status_Aktif', 'Acak_Soal'
  ],
  BankSoal: [
    'ID_Soal', 'ID_Paket', 'Elemen_PAI', 'Tipe', 'Pertanyaan',
    'Teks_Arab', 'Opsi_A', 'Opsi_B', 'Opsi_C', 'Opsi_D',
    'Opsi_E', 'Kunci_Jawaban', 'Pembahasan', 'Bobot_Skor'
  ],
  Siswa: [
    'NIS', 'Nama_Siswa', 'Kelas', 'Tahun_Ajaran', 'Total_Poin', 'Lencana'
  ],
  HasilPengerjaan: [
    'ID_Hasil', 'Waktu_Submit', 'NIS', 'Nama_Siswa', 'Kelas',
    'ID_Paket', 'Skor_PG', 'Skor_Uraian', 'Nilai_Akhir', 'Status_Koreksi', 'Feedback_Guru'
  ],
  DetailJawaban: [
    'ID_Hasil', 'ID_Soal', 'Jawaban_Siswa', 'Status_Benar', 'Skor_Butir'
  ],
  Pengguna: [
    'Username', 'Password', 'Nama_Guru', 'Role'
  ],
  LogAktivitas: [
    'ID_Log', 'Timestamp', 'Aktor', 'Role', 'Aksi', 'Detail'
  ]
};

/**
 * Entry point Web App Google Apps Script.
 */
function doGet(e) {
  try {
    return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Portal Belajar PAI SMA')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    Logger.log('Error doGet: ' + err.message);
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:24px;color:#b91c1c;">' +
      '<h3>Terjadi kesalahan memuat aplikasi</h3><p>' + err.message + '</p></div>'
    );
  }
}

/**
 * Alias agar tetap kompatibel jika user menjalankan setupSheets() dari editor.
 */
function setupSheets() {
  return setup();
}

/**
 * Inisialisasi seluruh 8 sheet beserta header & data contoh awal (idempoten).
 * Jalankan fungsi ini SEKALI secara manual dari Apps Script Editor sebelum deploy.
 */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Script harus terikat (bound) ke sebuah Google Spreadsheet.');
  }

  var sheetNames = Object.keys(SHEET_SCHEMA);
  for (var i = 0; i < sheetNames.length; i++) {
    var name = sheetNames[i];
    var headers = SHEET_SCHEMA[name];
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#059669')
        .setFontColor('#FFFFFF');
      sheet.setFrozenRows(1);
    }
  }

  var nowIso = formatIsoNow_();
  var futureDate = new Date();
  futureDate.setDate(futureDate.getDate() + 30);
  var tenggatIso = Utilities.formatDate(futureDate, TZ, "yyyy-MM-dd'T'23:59");

  // Seed Pengguna default jika kosong
  var shUser = ss.getSheetByName('Pengguna');
  if (shUser.getLastRow() <= 1) {
    shUser.appendRow(['guru', 'pai123', 'Guru PAI SMA', 'Guru']);
  }

  // Seed Siswa contoh jika kosong
  var shSiswa = ss.getSheetByName('Siswa');
  if (shSiswa.getLastRow() <= 1) {
    var sampleSiswa = [
      ['2026001', 'Ahmad Fauzan', 'X', '2026/2027', 120, 'Rajin Belajar,Bintang Kuis'],
      ['2026002', 'Siti Aisyah', 'X', '2026/2027', 95, 'Rajin Belajar'],
      ['2026003', 'Muhammad Rizky', 'XI', '2026/2027', 110, 'Tuntas LKPD'],
      ['2026004', 'Nadia Rahmawati', 'XII', '2026/2027', 80, 'Rajin Belajar']
    ];
    shSiswa.getRange(2, 1, sampleSiswa.length, 6).setValues(sampleSiswa);
  }

  // Seed Materi contoh multi-format jika kosong
  var shMateri = ss.getSheetByName('Materi');
  if (shMateri.getLastRow() <= 1) {
    var sampleMateri = [
      [
        'MTR-001',
        'Tadabbur Q.S. Al-Maidah Ayat 48: Kompetisi dalam Kebaikan',
        'X',
        'Al-Qur\'an Hadis',
        'Bab 1 - Meraih Kesuksesan dengan Kompetisi dalam Kebaikan',
        'YouTube',
        'https://www.youtube.com/watch?v=dQw4w9WgXcQ',
        'Video pengantar tafsir ringkas, hukum tajwid, dan penerapan fastabiqul khairat di lingkungan sekolah.',
        'Aktif',
        nowIso
      ],
      [
        'MTR-002',
        'Modul Ringkas Menjauhi Pergaulan Bebas & Zina (PDF)',
        'X',
        'Akhlak',
        'Bab 6 - Menjauhi Pergaulan Bebas dan Perbuatan Zina',
        'PDF',
        'https://www.w3.org/WAI/ER/tests/xhtml/testfiles/resources/pdf/dummy.pdf',
        'Bahan bacaan PDF tentang dalil larangan mendekati zina (Q.S. Al-Isra: 32) serta langkah preventif remaja Muslim.',
        'Aktif',
        nowIso
      ]
    ];
    shMateri.getRange(2, 1, sampleMateri.length, 10).setValues(sampleMateri);
  }

  // Seed PaketTugas contoh jika kosong
  var shPaket = ss.getSheetByName('PaketTugas');
  if (shPaket.getLastRow() <= 1) {
    var samplePaket = [
      [
        'PKT-001',
        'Kuis Bab 1: Kompetisi dalam Kebaikan & Etos Kerja',
        'Kuis',
        'X',
        'Al-Qur\'an Hadis',
        'Bab 1',
        20,
        tenggatIso,
        'Aktif',
        true
      ],
      [
        'PKT-002',
        'LKPD Analisis Dalil: Menjauhi Akhlak Madzmumah',
        'LKPD',
        'X',
        'Akhlak',
        'Bab 3',
        45,
        tenggatIso,
        'Aktif',
        false
      ]
    ];
    shPaket.getRange(2, 1, samplePaket.length, 10).setValues(samplePaket);
  }

  // Seed BankSoal contoh jika kosong
  var shSoal = ss.getSheetByName('BankSoal');
  if (shSoal.getLastRow() <= 1) {
    var sampleSoal = [
      [
        'SL-001',
        'PKT-001',
        'Al-Qur\'an Hadis',
        'PG',
        'Potongan ayat berikut memerintahkan umat Islam untuk berlomba-lomba dalam kebaikan. Apa arti dari kalimat "Fastabiqul Khairat"?',
        'فَاسْتَبِقُوا الْخَيْرَاتِ ۚ إِلَى اللَّهِ مَرْجِعُكُمْ جَمِيعًا',
        'Bekerja keras mencari rezeki halal',
        'Berlomba-lomba dalam berbuat kebaikan',
        'Saling menolong dalam kesusahan',
        'Bersabar menghadapi ujian hidup',
        'Menjaga amanah dengan jujur',
        'B',
        'Lafal "Fastabiqul Khairat" dalam Q.S. Al-Maidah ayat 48 secara bahasa bermakna berlomba-lomba dalam kebaikan.',
        40
      ],
      [
        'SL-002',
        'PKT-001',
        'Al-Qur\'an Hadis',
        'PG',
        'Dalam Q.S. At-Taubah ayat 105, siapa sajakah yang akan melihat pekerjaan/amal manusia menurut ayat tersebut?',
        'وَقُلِ اعْمَلُوا فَسَيَرَى اللَّهُ عَمَلَكُمْ وَرَسُولُهُ وَالْمُؤْمِنُونَ',
        'Allah Swt., Rasul-Nya, dan orang-orang mukmin',
        'Malaikat pencatat amal dan keluarga',
        'Pemimpin umat dan para ulama',
        'Orang tua dan guru di sekolah',
        'Seluruh penduduk bumi saja',
        'A',
        'Q.S. At-Taubah ayat 105 menegaskan bahwa Allah, Rasul-Nya, dan orang-orang mukmin akan melihat amal perbuatan kita.',
        40
      ],
      [
        'SL-003',
        'PKT-001',
        'Al-Qur\'an Hadis',
        'Uraian',
        'Berikan 2 contoh nyata penerapan semangat kompetisi dalam kebaikan (fastabiqul khairat) yang dapat kamu lakukan di kelas atau media sosial!',
        '',
        '', '', '', '', '',
        'Contoh: berbagi catatan belajar bermanfaat, aktif kegiatan sosial sekolah, menyebarkan konten positif.',
        'Penilaian melihat relevansi contoh dengan nilai Q.S. Al-Maidah: 48 dan kejelasan argumen siswa.',
        20
      ],
      [
        'SL-004',
        'PKT-002',
        'Akhlak',
        'LKPD',
        'Bacalah dalil berikut tentang larangan berbuat boros (tabdzir). Analisislah 1 kasus gaya hidup konsumtif remaja saat ini dan tuliskan solusi Islami untuk menghindarinya!',
        'إِنَّ الْمُبَذِّرِينَ كَانُوا إِخْوَانَ الشَّيَاطِينِ ۖ وَكَانَ الشَّيْطَانُ لِرَبِّهِ كَفُورًا',
        '', '', '', '', '',
        'Analisis memuat identifikasi perilaku tabdzir, kaitan dengan Q.S. Al-Isra: 27, serta langkah konkret pengendalian diri.',
        'Q.S. Al-Isra ayat 27 menegaskan bahwa pemboros adalah saudara setan. Solusi mencakup skala prioritas, syukur, dan sedekah.',
        100
      ]
    ];
    shSoal.getRange(2, 1, sampleSoal.length, 14).setValues(sampleSoal);
  }

  writeLog_('SYSTEM', 'System', 'SETUP', 'Inisialisasi 8 sheet Portal Belajar PAI SMA selesai.');
  Logger.log('Setup selesai tanpa error.');
  return { ok: true, message: 'Setup 8 sheet selesai.' };
}

/* ============================================================================
 * HELPER INTERNAL SPREADSHEET & VALIDASI
 * ============================================================================ */

function getSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet tidak ditemukan. Pastikan script bound ke Google Sheets.');
  }
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    throw new Error('Sheet "' + name + '" belum ada. Jalankan fungsi setup() terlebih dahulu di Apps Script Editor.');
  }
  return sheet;
}

function formatIsoNow_() {
  return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss");
}

function serializeCell_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, TZ, "yyyy-MM-dd'T'HH:mm");
  }
  if (val === null || val === undefined) {
    return '';
  }
  return val;
}

function readAllRows_(sheetName) {
  var sheet = getSheet_(sheetName);
  var lastRow = sheet.getLastRow();
  var headers = SHEET_SCHEMA[sheetName];
  if (lastRow <= 1) {
    return [];
  }
  var values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  var result = [];
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var isEmpty = true;
    var obj = { _rowIndex: i + 2 };
    for (var j = 0; j < headers.length; j++) {
      var v = serializeCell_(row[j]);
      if (v !== '' && v !== null) {
        isEmpty = false;
      }
      obj[headers[j]] = v;
    }
    if (!isEmpty) {
      result.push(obj);
    }
  }
  return result;
}

function genId_(prefix) {
  var rand = Math.floor(1000 + Math.random() * 9000);
  var ts = Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss');
  return prefix + '-' + ts + '-' + rand;
}

function writeLog_(aktor, role, aksi, detail) {
  try {
    var sheet = getSheet_('LogAktivitas');
    sheet.appendRow([
      genId_('LOG'),
      formatIsoNow_(),
      String(aktor || '-'),
      String(role || '-'),
      String(aksi || '-'),
      String(detail || '').substring(0, 500)
    ]);
  } catch (e) {
    Logger.log('Gagal tulis log: ' + e.message);
  }
}

function detectFormatFromUrl_(url) {
  var u = String(url || '').toLowerCase();
  if (u.indexOf('youtube.com') !== -1 || u.indexOf('youtu.be') !== -1) return 'YouTube';
  if (u.indexOf('tiktok.com') !== -1) return 'TikTok';
  if (u.indexOf('instagram.com') !== -1) return 'Instagram';
  if (u.indexOf('.pdf') !== -1) return 'PDF';
  if (u.indexOf('.doc') !== -1 || u.indexOf('.docx') !== -1) return 'Word';
  if (u.indexOf('.ppt') !== -1 || u.indexOf('.pptx') !== -1) return 'PowerPoint';
  if (u.indexOf('docs.google.com') !== -1 || u.indexOf('drive.google.com') !== -1) return 'Google Drive';
  return 'Tautan Web';
}

function parseBoolean_(val) {
  if (val === true) return true;
  var s = String(val || '').toLowerCase().trim();
  return s === 'true' || s === 'ya' || s === '1';
}

function parseDateSafe_(str) {
  if (!str) return null;
  var d = new Date(str);
  if (isNaN(d.getTime())) return null;
  return d;
}

function recalculateStudentGamification_(nis) {
  var shSiswa = getSheet_('Siswa');
  var siswaRows = readAllRows_('Siswa');
  var target = null;
  for (var i = 0; i < siswaRows.length; i++) {
    if (String(siswaRows[i].NIS).trim() === String(nis).trim()) {
      target = siswaRows[i];
      break;
    }
  }
  if (!target) return;

  var hasilRows = readAllRows_('HasilPengerjaan');
  var paketRows = readAllRows_('PaketTugas');
  var paketMap = {};
  for (var p = 0; p < paketRows.length; p++) {
    paketMap[paketRows[p].ID_Paket] = paketRows[p];
  }

  var totalPoin = 0;
  var countDone = 0;
  var countHighKuis = 0;
  var countDoneLkpd = 0;

  for (var h = 0; h < hasilRows.length; h++) {
    var row = hasilRows[h];
    if (String(row.NIS).trim() === String(nis).trim()) {
      countDone++;
      var nilai = Number(row.Nilai_Akhir) || 0;
      totalPoin += 20; // Poin partisipasi
      if (row.Status_Koreksi === 'Sudah Dinilai') {
        totalPoin += Math.round(nilai);
      }
      var pkt = paketMap[row.ID_Paket];
      if (pkt && pkt.Jenis === 'Kuis' && nilai >= 85) {
        countHighKuis++;
      }
      if (pkt && pkt.Jenis === 'LKPD' && row.Status_Koreksi === 'Sudah Dinilai' && nilai >= 75) {
        countDoneLkpd++;
      }
    }
  }

  var badges = [];
  if (countDone >= 1) badges.push('Rajin Belajar');
  if (countHighKuis >= 1) badges.push('Bintang Kuis');
  if (countDoneLkpd >= 1) badges.push('Tuntas LKPD');
  if (totalPoin >= 300) badges.push('Teladan PAI');

  shSiswa.getRange(target._rowIndex, 5, 1, 2).setValues([[totalPoin, badges.join(',')]]);
}

/* ============================================================================
 * 1. AUTENTIKASI & AKSES
 * ============================================================================ */

/**
 * Validasi masuk Siswa menggunakan Kelas, NIS, dan Nama Lengkap (tanpa password).
 */
function loginSiswa(payload) {
  if (!payload) throw new Error('Data login siswa kosong.');
  var kelas = String(payload.kelas || '').trim();
  var nis = String(payload.nis || '').trim();
  var nama = String(payload.nama || '').trim();

  if (!kelas || !nis || !nama) {
    throw new Error('Kelas, NIS, dan Nama Lengkap wajib diisi.');
  }

  var siswaList = readAllRows_('Siswa');
  var found = null;
  for (var i = 0; i < siswaList.length; i++) {
    var s = siswaList[i];
    if (String(s.NIS).trim() === nis && String(s.Kelas).trim().toUpperCase() === kelas.toUpperCase()) {
      found = s;
      break;
    }
  }

  if (!found) {
    throw new Error('Data NIS "' + nis + '" pada Kelas ' + kelas + ' tidak terdaftar. Hubungi Guru PAI.');
  }

  // Validasi kecocokan nama secara fleksibel (case-insensitive, minimal mengandung kata nama)
  var dbNama = String(found.Nama_Siswa || '').trim().toLowerCase();
  var inNama = nama.toLowerCase();
  if (dbNama !== inNama && dbNama.indexOf(inNama) === -1 && inNama.indexOf(dbNama) === -1) {
    throw new Error('Nama yang dimasukkan tidak cocok dengan NIS terdaftar (' + found.NIS + ').');
  }

  writeLog_(found.NIS + ' - ' + found.Nama_Siswa, 'Siswa', 'LOGIN_SISWA', 'Masuk kelas ' + found.Kelas);

  return {
    role: 'Siswa',
    nis: String(found.NIS),
    nama: String(found.Nama_Siswa),
    kelas: String(found.Kelas),
    tahunAjaran: String(found.Tahun_Ajaran || ''),
    totalPoin: Number(found.Total_Poin) || 0,
    lencana: String(found.Lencana || '')
  };
}

/**
 * Validasi login Guru PAI menggunakan Username & Password.
 */
function loginGuru(payload) {
  if (!payload) throw new Error('Data login guru kosong.');
  var username = String(payload.username || '').trim();
  var password = String(payload.password || '').trim();

  if (!username || !password) {
    throw new Error('Username dan Password wajib diisi.');
  }

  var users = readAllRows_('Pengguna');
  var found = null;
  for (var i = 0; i < users.length; i++) {
    if (String(users[i].Username).trim() === username && String(users[i].Password) === password) {
      found = users[i];
      break;
    }
  }

  if (!found) {
    throw new Error('Username atau Password Guru tidak valid.');
  }

  writeLog_(found.Username, found.Role || 'Guru', 'LOGIN_GURU', 'Guru masuk ke panel pengelola.');

  return {
    role: 'Guru',
    username: String(found.Username),
    nama: String(found.Nama_Guru || found.Username)
  };
}

/* ============================================================================
 * 2. FITUR SISWA (MATERI, KUIS, LKPD, PENGERJAAN, LEADERBOARD)
 * ============================================================================ */

/**
 * Mengambil seluruh data dashboard untuk Siswa tertentu.
 */
function getStudentDashboardData(nis, kelas) {
  var cleanNis = String(nis || '').trim();
  if (!cleanNis) throw new Error('NIS siswa tidak valid.');

  var siswaList = readAllRows_('Siswa');
  var currentSiswa = null;
  var leaderboard = [];

  for (var i = 0; i < siswaList.length; i++) {
    var s = siswaList[i];
    if (String(s.NIS).trim() === cleanNis) {
      currentSiswa = {
        nis: String(s.NIS),
        nama: String(s.Nama_Siswa),
        kelas: String(s.Kelas),
        tahunAjaran: String(s.Tahun_Ajaran || ''),
        totalPoin: Number(s.Total_Poin) || 0,
        lencana: String(s.Lencana || '')
      };
    }
    leaderboard.push({
      nis: String(s.NIS),
      nama: String(s.Nama_Siswa),
      kelas: String(s.Kelas),
      totalPoin: Number(s.Total_Poin) || 0,
      lencana: String(s.Lencana || '')
    });
  }

  if (!currentSiswa) {
    throw new Error('Akun siswa tidak ditemukan di database.');
  }

  leaderboard.sort(function(a, b) {
    return b.totalPoin - a.totalPoin;
  });

  // Materi aktif
  var allMateri = readAllRows_('Materi');
  var materiList = [];
  for (var m = 0; m < allMateri.length; m++) {
    if (String(allMateri[m].Status_Aktif).trim() === 'Aktif') {
      materiList.push({
        ID_Materi: String(allMateri[m].ID_Materi),
        Judul: String(allMateri[m].Judul),
        Kelas: String(allMateri[m].Kelas),
        Elemen_PAI: String(allMateri[m].Elemen_PAI),
        Bab: String(allMateri[m].Bab),
        Tipe_Format: String(allMateri[m].Tipe_Format || detectFormatFromUrl_(allMateri[m].Link_Materi)),
        Link_Materi: String(allMateri[m].Link_Materi),
        Deskripsi: String(allMateri[m].Deskripsi || ''),
        Tanggal_Dibuat: String(allMateri[m].Tanggal_Dibuat || '')
      });
    }
  }

  // Hitung jumlah soal per paket
  var allSoal = readAllRows_('BankSoal');
  var soalCountMap = {};
  for (var q = 0; q < allSoal.length; q++) {
    var pid = String(allSoal[q].ID_Paket);
    soalCountMap[pid] = (soalCountMap[pid] || 0) + 1;
  }

  // Hasil pengerjaan milik siswa
  var allHasil = readAllRows_('HasilPengerjaan');
  var myHasilList = [];
  var myHasilByPaket = {};
  for (var h = 0; h < allHasil.length; h++) {
    if (String(allHasil[h].NIS).trim() === cleanNis) {
      var hObj = {
        ID_Hasil: String(allHasil[h].ID_Hasil),
        Waktu_Submit: String(allHasil[h].Waktu_Submit),
        ID_Paket: String(allHasil[h].ID_Paket),
        Skor_PG: Number(allHasil[h].Skor_PG) || 0,
        Skor_Uraian: Number(allHasil[h].Skor_Uraian) || 0,
        Nilai_Akhir: Number(allHasil[h].Nilai_Akhir) || 0,
        Status_Koreksi: String(allHasil[h].Status_Koreksi),
        Feedback_Guru: String(allHasil[h].Feedback_Guru || '')
      };
      myHasilList.push(hObj);
      myHasilByPaket[hObj.ID_Paket] = hObj;
    }
  }

  // Paket tugas (tampilkan yang Aktif atau yang sudah pernah dikerjakan siswa)
  var allPaket = readAllRows_('PaketTugas');
  var paketList = [];
  for (var p = 0; p < allPaket.length; p++) {
    var pk = allPaket[p];
    var pid2 = String(pk.ID_Paket);
    var isAktif = String(pk.Status_Aktif).trim() === 'Aktif';
    if (isAktif || myHasilByPaket[pid2]) {
      paketList.push({
        ID_Paket: pid2,
        Judul: String(pk.Judul),
        Jenis: String(pk.Jenis),
        Kelas: String(pk.Kelas),
        Elemen_PAI: String(pk.Elemen_PAI),
        Bab: String(pk.Bab),
        Durasi_Menit: Number(pk.Durasi_Menit) || 30,
        Tenggat: String(pk.Tenggat || ''),
        Status_Aktif: String(pk.Status_Aktif),
        Acak_Soal: parseBoolean_(pk.Acak_Soal),
        Jumlah_Soal: soalCountMap[pid2] || 0,
        Hasil: myHasilByPaket[pid2] || null
      });
    }
  }

  return {
    siswa: currentSiswa,
    materiList: materiList,
    paketList: paketList,
    hasilList: myHasilList,
    leaderboard: leaderboard,
    serverTime: formatIsoNow_()
  };
}

/**
 * Memulai pengerjaan kuis / LKPD: memverifikasi status aktif, tenggat, dan mencegah pengerjaan ganda.
 */
function startPaket(nis, idPaket) {
  var cleanNis = String(nis || '').trim();
  var cleanPaket = String(idPaket || '').trim();
  if (!cleanNis || !cleanPaket) throw new Error('Parameter siswa atau paket tidak lengkap.');

  var paketList = readAllRows_('PaketTugas');
  var paket = null;
  for (var i = 0; i < paketList.length; i++) {
    if (String(paketList[i].ID_Paket) === cleanPaket) {
      paket = paketList[i];
      break;
    }
  }
  if (!paket) throw new Error('Paket tugas tidak ditemukan.');
  if (String(paket.Status_Aktif).trim() !== 'Aktif') {
    throw new Error('Paket tugas ini sedang ditutup oleh Guru PAI.');
  }

  // Cek tenggat waktu terhadap waktu server
  var tenggatDate = parseDateSafe_(paket.Tenggat);
  if (tenggatDate && new Date().getTime() > tenggatDate.getTime()) {
    throw new Error('Tenggat waktu pengerjaan paket ini telah berakhir.');
  }

  // Cek apakah siswa sudah pernah mengumpulkan
  var hasilList = readAllRows_('HasilPengerjaan');
  for (var h = 0; h < hasilList.length; h++) {
    if (String(hasilList[h].NIS).trim() === cleanNis && String(hasilList[h].ID_Paket) === cleanPaket) {
      throw new Error('Kamu sudah menyelesaikan paket ini. Silakan lihat hasilnya di tab Riwayat & Nilai.');
    }
  }

  // Ambil soal tanpa kunci jawaban dan pembahasan
  var allSoal = readAllRows_('BankSoal');
  var soalList = [];
  for (var s = 0; s < allSoal.length; s++) {
    var row = allSoal[s];
    if (String(row.ID_Paket) === cleanPaket) {
      soalList.push({
        ID_Soal: String(row.ID_Soal),
        Elemen_PAI: String(row.Elemen_PAI),
        Tipe: String(row.Tipe),
        Pertanyaan: String(row.Pertanyaan),
        Teks_Arab: String(row.Teks_Arab || ''),
        Opsi_A: String(row.Opsi_A || ''),
        Opsi_B: String(row.Opsi_B || ''),
        Opsi_C: String(row.Opsi_C || ''),
        Opsi_D: String(row.Opsi_D || ''),
        Opsi_E: String(row.Opsi_E || ''),
        Bobot_Skor: Number(row.Bobot_Skor) || 10
      });
    }
  }

  if (soalList.length === 0) {
    throw new Error('Paket ini belum memiliki butir soal. Hubungi Guru PAI.');
  }

  writeLog_(cleanNis, 'Siswa', 'MULAI_TUGAS', 'Memulai ' + paket.Jenis + ': ' + paket.Judul);

  return {
    paket: {
      ID_Paket: String(paket.ID_Paket),
      Judul: String(paket.Judul),
      Jenis: String(paket.Jenis),
      Kelas: String(paket.Kelas),
      Elemen_PAI: String(paket.Elemen_PAI),
      Bab: String(paket.Bab),
      Durasi_Menit: Number(paket.Durasi_Menit) || 30,
      Tenggat: String(paket.Tenggat || ''),
      Acak_Soal: parseBoolean_(paket.Acak_Soal)
    },
    soalList: soalList,
    serverTime: formatIsoNow_()
  };
}

/**
 * Menerima dan menilai kiriman jawaban siswa (menggunakan LockService agar bebas double-submit).
 */
function submitJawaban(payload) {
  if (!payload || !payload.nis || !payload.idPaket) {
    throw new Error('Data kiriman jawaban tidak lengkap.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var cleanNis = String(payload.nis).trim();
    var cleanPaket = String(payload.idPaket).trim();
    var answers = payload.answers || {};

    // Validasi Siswa
    var siswaRows = readAllRows_('Siswa');
    var siswa = null;
    for (var i = 0; i < siswaRows.length; i++) {
      if (String(siswaRows[i].NIS).trim() === cleanNis) {
        siswa = siswaRows[i];
        break;
      }
    }
    if (!siswa) throw new Error('Data siswa tidak ditemukan.');

    // Validasi Paket
    var paketRows = readAllRows_('PaketTugas');
    var paket = null;
    for (var p = 0; p < paketRows.length; p++) {
      if (String(paketRows[p].ID_Paket) === cleanPaket) {
        paket = paketRows[p];
        break;
      }
    }
    if (!paket) throw new Error('Paket tugas tidak ditemukan.');
    if (String(paket.Status_Aktif).trim() !== 'Aktif') {
      throw new Error('Paket sudah ditutup, jawaban tidak dapat disimpan.');
    }

    // Validasi tenggat (beri toleransi 3 menit untuk pengiriman otomatis saat waktu habis)
    var tenggatDate = parseDateSafe_(paket.Tenggat);
    if (tenggatDate && new Date().getTime() > (tenggatDate.getTime() + 180000)) {
      throw new Error('Waktu pengumpulan melewati batas tenggat yang ditentukan.');
    }

    // Cegah double-submit
    var hasilRows = readAllRows_('HasilPengerjaan');
    for (var h = 0; h < hasilRows.length; h++) {
      if (String(hasilRows[h].NIS).trim() === cleanNis && String(hasilRows[h].ID_Paket) === cleanPaket) {
        throw new Error('Jawaban kamu untuk paket ini sudah tercatat sebelumnya.');
      }
    }

    // Ambil soal & lakukan koreksi otomatis PG
    var allSoal = readAllRows_('BankSoal');
    var paketSoal = [];
    for (var s = 0; s < allSoal.length; s++) {
      if (String(allSoal[s].ID_Paket) === cleanPaket) {
        paketSoal.push(allSoal[s]);
      }
    }
    if (paketSoal.length === 0) throw new Error('Soal untuk paket ini tidak ditemukan.');

    var idHasil = genId_('HSL');
    var nowIso = formatIsoNow_();
    var skorPG = 0;
    var totalBobot = 0;
    var hasManual = false;
    var detailRowsToInsert = [];

    for (var q = 0; q < paketSoal.length; q++) {
      var soal = paketSoal[q];
      var sid = String(soal.ID_Soal);
      var bobot = Number(soal.Bobot_Skor) || 10;
      totalBobot += bobot;

      var rawAns = answers[sid] !== undefined && answers[sid] !== null ? String(answers[sid]).trim() : '';
      var statusBenar = 'Pending';
      var skorButir = 0;

      if (String(soal.Tipe) === 'PG') {
        var kunci = String(soal.Kunci_Jawaban || '').trim().toUpperCase();
        if (rawAns.toUpperCase() === kunci && kunci !== '') {
          statusBenar = 'Benar';
          skorButir = bobot;
          skorPG += bobot;
        } else {
          statusBenar = 'Salah';
          skorButir = 0;
        }
      } else {
        hasManual = true;
        statusBenar = 'Pending';
        skorButir = 0;
      }

      detailRowsToInsert.push([idHasil, sid, rawAns, statusBenar, skorButir]);
    }

    var statusKoreksi = hasManual ? 'Menunggu Koreksi' : 'Sudah Dinilai';
    var nilaiAkhir = totalBobot > 0 ? Math.round((skorPG / totalBobot) * 100) : 0;

    // Simpan ke HasilPengerjaan
    var shHasil = getSheet_('HasilPengerjaan');
    shHasil.appendRow([
      idHasil,
      nowIso,
      cleanNis,
      String(siswa.Nama_Siswa),
      String(siswa.Kelas),
      cleanPaket,
      skorPG,
      0,
      nilaiAkhir,
      statusKoreksi,
      ''
    ]);

    // Simpan batch ke DetailJawaban
    var shDetail = getSheet_('DetailJawaban');
    if (detailRowsToInsert.length > 0) {
      shDetail.getRange(shDetail.getLastRow() + 1, 1, detailRowsToInsert.length, 5).setValues(detailRowsToInsert);
    }

    // Update gamifikasi siswa
    recalculateStudentGamification_(cleanNis);
    writeLog_(cleanNis + ' - ' + siswa.Nama_Siswa, 'Siswa', 'SUBMIT_TUGAS', 'Menyelesaikan ' + paket.Judul + ' (' + statusKoreksi + ', Skor PG: ' + skorPG + ')');

    return getHasilDetail(idHasil, cleanNis);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Mengambil rincian hasil pengerjaan + pembahasan untuk review siswa & cetak PDF.
 */
function getHasilDetail(idHasil, nis) {
  var cleanId = String(idHasil || '').trim();
  if (!cleanId) throw new Error('ID Hasil tidak valid.');

  var hasilRows = readAllRows_('HasilPengerjaan');
  var hasil = null;
  for (var i = 0; i < hasilRows.length; i++) {
    if (String(hasilRows[i].ID_Hasil) === cleanId) {
      hasil = hasilRows[i];
      break;
    }
  }
  if (!hasil) throw new Error('Data hasil pengerjaan tidak ditemukan.');
  if (nis && String(hasil.NIS).trim() !== String(nis).trim()) {
    throw new Error('Akses ditolak: hasil ini bukan milik NIS kamu.');
  }

  var paketRows = readAllRows_('PaketTugas');
  var paket = null;
  for (var p = 0; p < paketRows.length; p++) {
    if (String(paketRows[p].ID_Paket) === String(hasil.ID_Paket)) {
      paket = paketRows[p];
      break;
    }
  }

  var soalRows = readAllRows_('BankSoal');
  var soalMap = {};
  for (var s = 0; s < soalRows.length; s++) {
    soalMap[String(soalRows[s].ID_Soal)] = soalRows[s];
  }

  var detailRows = readAllRows_('DetailJawaban');
  var items = [];
  var totalBobot = 0;

  for (var d = 0; d < detailRows.length; d++) {
    if (String(detailRows[d].ID_Hasil) === cleanId) {
      var sid = String(detailRows[d].ID_Soal);
      var sl = soalMap[sid] || {};
      var bobot = Number(sl.Bobot_Skor) || 10;
      totalBobot += bobot;
      items.push({
        ID_Soal: sid,
        Tipe: String(sl.Tipe || 'PG'),
        Pertanyaan: String(sl.Pertanyaan || '(Soal telah dihapus)'),
        Teks_Arab: String(sl.Teks_Arab || ''),
        Opsi_A: String(sl.Opsi_A || ''),
        Opsi_B: String(sl.Opsi_B || ''),
        Opsi_C: String(sl.Opsi_C || ''),
        Opsi_D: String(sl.Opsi_D || ''),
        Opsi_E: String(sl.Opsi_E || ''),
        Kunci_Jawaban: String(sl.Kunci_Jawaban || ''),
        Pembahasan: String(sl.Pembahasan || ''),
        Bobot_Skor: bobot,
        Jawaban_Siswa: String(detailRows[d].Jawaban_Siswa || ''),
        Status_Benar: String(detailRows[d].Status_Benar || ''),
        Skor_Butir: Number(detailRows[d].Skor_Butir) || 0
      });
    }
  }

  return {
    hasil: {
      ID_Hasil: String(hasil.ID_Hasil),
      Waktu_Submit: String(hasil.Waktu_Submit),
      NIS: String(hasil.NIS),
      Nama_Siswa: String(hasil.Nama_Siswa),
      Kelas: String(hasil.Kelas),
      ID_Paket: String(hasil.ID_Paket),
      Skor_PG: Number(hasil.Skor_PG) || 0,
      Skor_Uraian: Number(hasil.Skor_Uraian) || 0,
      Nilai_Akhir: Number(hasil.Nilai_Akhir) || 0,
      Status_Koreksi: String(hasil.Status_Koreksi),
      Feedback_Guru: String(hasil.Feedback_Guru || ''),
      Total_Bobot: totalBobot
    },
    paket: paket ? {
      ID_Paket: String(paket.ID_Paket),
      Judul: String(paket.Judul),
      Jenis: String(paket.Jenis),
      Kelas: String(paket.Kelas),
      Elemen_PAI: String(paket.Elemen_PAI),
      Bab: String(paket.Bab)
    } : { Judul: 'Paket Tidak Ditemukan', Jenis: '-', Kelas: '-', Elemen_PAI: '-', Bab: '-' },
    items: items
  };
}

/* ============================================================================
 * 3. FITUR GURU PAI (DASHBOARD, CRUD MATERI, PAKET, SOAL, KOREKSI, SISWA)
 * ============================================================================ */

/**
 * Mengambil seluruh data untuk panel Guru PAI (termasuk bahan grafik & analisis soal).
 */
function getGuruDashboardData() {
  var materiList = readAllRows_('Materi');
  var paketList = readAllRows_('PaketTugas');
  var soalList = readAllRows_('BankSoal');
  var siswaList = readAllRows_('Siswa');
  var hasilList = readAllRows_('HasilPengerjaan');
  var detailList = readAllRows_('DetailJawaban');
  var logList = readAllRows_('LogAktivitas');

  // Bersihkan _rowIndex sebelum kirim ke client
  var clean = function(arr) {
    var out = [];
    for (var i = 0; i < arr.length; i++) {
      var copy = {};
      var keys = Object.keys(arr[i]);
      for (var k = 0; k < keys.length; k++) {
        if (keys[k] !== '_rowIndex') {
          copy[keys[k]] = arr[i][keys[k]];
        }
      }
      out.push(copy);
    }
    return out;
  };

  // Urutkan log terbaru di atas (maks 100 baris terbaru agar ringan)
  var cleanedLogs = clean(logList).reverse().slice(0, 100);

  return {
    materiList: clean(materiList),
    paketList: clean(paketList),
    soalList: clean(soalList),
    siswaList: clean(siswaList),
    hasilList: clean(hasilList),
    detailList: clean(detailList),
    logList: cleanedLogs,
    serverTime: formatIsoNow_()
  };
}

/**
 * Tambah atau edit Materi Pembelajaran multi-format link.
 */
function saveMateri(payload, actor) {
  if (!payload) throw new Error('Data materi kosong.');
  var judul = String(payload.Judul || '').trim();
  var kelas = String(payload.Kelas || '').trim();
  var elemen = String(payload.Elemen_PAI || '').trim();
  var bab = String(payload.Bab || '').trim();
  var link = String(payload.Link_Materi || '').trim();
  var deskripsi = String(payload.Deskripsi || '').trim();
  var status = String(payload.Status_Aktif || 'Aktif').trim();

  if (!judul || !kelas || !elemen || !bab || !link) {
    throw new Error('Judul, Kelas, Elemen PAI, Bab, dan Link Materi wajib diisi.');
  }
  if (link.indexOf('http://') !== 0 && link.indexOf('https://') !== 0) {
    throw new Error('Link Materi harus diawali dengan http:// atau https://');
  }

  var tipeFormat = String(payload.Tipe_Format || '').trim();
  if (!tipeFormat || tipeFormat === 'Auto') {
    tipeFormat = detectFormatFromUrl_(link);
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Materi');
    var rows = readAllRows_('Materi');
    var idMateri = String(payload.ID_Materi || '').trim();

    if (idMateri) {
      var foundIdx = -1;
      var oldDate = formatIsoNow_();
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i].ID_Materi) === idMateri) {
          foundIdx = rows[i]._rowIndex;
          oldDate = rows[i].Tanggal_Dibuat || oldDate;
          break;
        }
      }
      if (foundIdx === -1) throw new Error('ID Materi tidak ditemukan untuk diedit.');
      sheet.getRange(foundIdx, 1, 1, 10).setValues([[
        idMateri, judul, kelas, elemen, bab, tipeFormat, link, deskripsi, status, oldDate
      ]]);
      writeLog_(actor || 'Guru', 'Guru', 'EDIT_MATERI', 'Mengubah materi: ' + judul + ' (' + tipeFormat + ')');
      return { ok: true, id: idMateri, message: 'Materi berhasil diperbarui.' };
    } else {
      var newId = genId_('MTR');
      sheet.appendRow([
        newId, judul, kelas, elemen, bab, tipeFormat, link, deskripsi, status, formatIsoNow_()
      ]);
      writeLog_(actor || 'Guru', 'Guru', 'TAMBAH_MATERI', 'Menambah materi: ' + judul + ' (' + tipeFormat + ')');
      return { ok: true, id: newId, message: 'Materi baru berhasil ditambahkan.' };
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus Materi berdasarkan ID_Materi.
 */
function deleteMateri(idMateri, actor) {
  var cleanId = String(idMateri || '').trim();
  if (!cleanId) throw new Error('ID Materi tidak valid.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Materi');
    var rows = readAllRows_('Materi');
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].ID_Materi) === cleanId) {
        var judul = rows[i].Judul;
        sheet.deleteRow(rows[i]._rowIndex);
        writeLog_(actor || 'Guru', 'Guru', 'HAPUS_MATERI', 'Menghapus materi: ' + judul);
        return { ok: true, message: 'Materi berhasil dihapus.' };
      }
    }
    throw new Error('Materi tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tambah atau edit PaketTugas (Kuis / LKPD).
 */
function savePaket(payload, actor) {
  if (!payload) throw new Error('Data paket kosong.');
  var judul = String(payload.Judul || '').trim();
  var jenis = String(payload.Jenis || 'Kuis').trim();
  var kelas = String(payload.Kelas || '').trim();
  var elemen = String(payload.Elemen_PAI || '').trim();
  var bab = String(payload.Bab || '').trim();
  var durasi = Number(payload.Durasi_Menit);
  var tenggat = String(payload.Tenggat || '').trim();
  var status = String(payload.Status_Aktif || 'Aktif').trim();
  var acak = parseBoolean_(payload.Acak_Soal);

  if (!judul || !kelas || !elemen || !bab) {
    throw new Error('Judul, Kelas, Elemen PAI, dan Bab wajib diisi.');
  }
  if (isNaN(durasi) || durasi < 1 || durasi > 600) {
    throw new Error('Durasi menit harus berupa angka antara 1 sampai 600.');
  }
  if (jenis !== 'Kuis' && jenis !== 'LKPD') {
    throw new Error('Jenis paket harus Kuis atau LKPD.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('PaketTugas');
    var rows = readAllRows_('PaketTugas');
    var idPaket = String(payload.ID_Paket || '').trim();

    if (idPaket) {
      var foundIdx = -1;
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i].ID_Paket) === idPaket) {
          foundIdx = rows[i]._rowIndex;
          break;
        }
      }
      if (foundIdx === -1) throw new Error('Paket tidak ditemukan untuk diedit.');
      sheet.getRange(foundIdx, 1, 1, 10).setValues([[
        idPaket, judul, jenis, kelas, elemen, bab, durasi, tenggat, status, acak
      ]]);
      writeLog_(actor || 'Guru', 'Guru', 'EDIT_PAKET', 'Mengubah paket ' + idPaket + ': ' + judul);
      return { ok: true, id: idPaket, message: 'Paket tugas berhasil diperbarui.' };
    } else {
      var newId = genId_('PKT');
      sheet.appendRow([
        newId, judul, jenis, kelas, elemen, bab, durasi, tenggat, status, acak
      ]);
      writeLog_(actor || 'Guru', 'Guru', 'TAMBAH_PAKET', 'Menambah paket ' + newId + ': ' + judul);
      return { ok: true, id: newId, message: 'Paket tugas baru berhasil dibuat.' };
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus PaketTugas dan seluruh butir soal terkait di BankSoal.
 */
function deletePaket(idPaket, actor) {
  var cleanId = String(idPaket || '').trim();
  if (!cleanId) throw new Error('ID Paket tidak valid.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var shPaket = getSheet_('PaketTugas');
    var rows = readAllRows_('PaketTugas');
    var foundRow = -1;
    var judul = '';
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].ID_Paket) === cleanId) {
        foundRow = rows[i]._rowIndex;
        judul = rows[i].Judul;
        break;
      }
    }
    if (foundRow === -1) throw new Error('Paket tidak ditemukan.');
    shPaket.deleteRow(foundRow);

    // Hapus soal terkait dari bawah ke atas agar indeks tidak bergeser
    var shSoal = getSheet_('BankSoal');
    var soalRows = readAllRows_('BankSoal');
    for (var s = soalRows.length - 1; s >= 0; s--) {
      if (String(soalRows[s].ID_Paket) === cleanId) {
        shSoal.deleteRow(soalRows[s]._rowIndex);
      }
    }

    writeLog_(actor || 'Guru', 'Guru', 'HAPUS_PAKET', 'Menghapus paket: ' + judul + ' (' + cleanId + ')');
    return { ok: true, message: 'Paket tugas dan soal terkait berhasil dihapus.' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tambah atau edit butir soal pada BankSoal.
 */
function saveSoal(payload, actor) {
  if (!payload) throw new Error('Data soal kosong.');
  var idPaket = String(payload.ID_Paket || '').trim();
  var elemen = String(payload.Elemen_PAI || '').trim();
  var tipe = String(payload.Tipe || 'PG').trim();
  var pertanyaan = String(payload.Pertanyaan || '').trim();
  var teksArab = String(payload.Teks_Arab || '').trim();
  var opsiA = String(payload.Opsi_A || '').trim();
  var opsiB = String(payload.Opsi_B || '').trim();
  var opsiC = String(payload.Opsi_C || '').trim();
  var opsiD = String(payload.Opsi_D || '').trim();
  var opsiE = String(payload.Opsi_E || '').trim();
  var kunci = String(payload.Kunci_Jawaban || '').trim();
  var pembahasan = String(payload.Pembahasan || '').trim();
  var bobot = Number(payload.Bobot_Skor);

  if (!idPaket || !elemen || !pertanyaan) {
    throw new Error('Paket Tugas, Elemen PAI, dan Pertanyaan wajib diisi.');
  }
  if (isNaN(bobot) || bobot <= 0 || bobot > 1000) {
    throw new Error('Bobot Skor harus berupa angka lebih dari 0.');
  }
  if (tipe === 'PG') {
    if (!opsiA || !opsiB) {
      throw new Error('Soal Pilihan Ganda minimal harus mengisi Opsi A dan Opsi B.');
    }
    kunci = kunci.toUpperCase();
    if (['A', 'B', 'C', 'D', 'E'].indexOf(kunci) === -1) {
      throw new Error('Kunci Jawaban soal Pilihan Ganda harus A, B, C, D, atau E.');
    }
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('BankSoal');
    var rows = readAllRows_('BankSoal');
    var idSoal = String(payload.ID_Soal || '').trim();

    if (idSoal) {
      var foundIdx = -1;
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i].ID_Soal) === idSoal) {
          foundIdx = rows[i]._rowIndex;
          break;
        }
      }
      if (foundIdx === -1) throw new Error('ID Soal tidak ditemukan.');
      sheet.getRange(foundIdx, 1, 1, 14).setValues([[
        idSoal, idPaket, elemen, tipe, pertanyaan, teksArab,
        opsiA, opsiB, opsiC, opsiD, opsiE, kunci, pembahasan, bobot
      ]]);
      writeLog_(actor || 'Guru', 'Guru', 'EDIT_SOAL', 'Mengubah soal ' + idSoal + ' pada paket ' + idPaket);
      return { ok: true, id: idSoal, message: 'Butir soal berhasil diperbarui.' };
    } else {
      var newId = genId_('SL');
      sheet.appendRow([
        newId, idPaket, elemen, tipe, pertanyaan, teksArab,
        opsiA, opsiB, opsiC, opsiD, opsiE, kunci, pembahasan, bobot
      ]);
      writeLog_(actor || 'Guru', 'Guru', 'TAMBAH_SOAL', 'Menambah soal ' + newId + ' (' + tipe + ') pada paket ' + idPaket);
      return { ok: true, id: newId, message: 'Butir soal baru berhasil ditambahkan.' };
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus butir soal dari BankSoal.
 */
function deleteSoal(idSoal, actor) {
  var cleanId = String(idSoal || '').trim();
  if (!cleanId) throw new Error('ID Soal tidak valid.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('BankSoal');
    var rows = readAllRows_('BankSoal');
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].ID_Soal) === cleanId) {
        sheet.deleteRow(rows[i]._rowIndex);
        writeLog_(actor || 'Guru', 'Guru', 'HAPUS_SOAL', 'Menghapus soal ' + cleanId);
        return { ok: true, message: 'Butir soal berhasil dihapus.' };
      }
    }
    throw new Error('Soal tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Mengambil rincian jawaban siswa untuk halaman koreksi Guru PAI.
 */
function getSubmissionForGrading(idHasil) {
  return getHasilDetail(idHasil, null);
}

/**
 * Menyimpan nilai koreksi Uraian/LKPD dan Feedback Guru dengan validasi ketat terhadap Bobot_Skor.
 */
function saveKoreksi(payload, actor) {
  if (!payload || !payload.idHasil) throw new Error('ID Hasil tidak lengkap.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var idHasil = String(payload.idHasil).trim();
    var scores = payload.scores || [];
    var feedback = String(payload.feedbackGuru || '').trim();

    var shHasil = getSheet_('HasilPengerjaan');
    var hasilRows = readAllRows_('HasilPengerjaan');
    var hasil = null;
    for (var i = 0; i < hasilRows.length; i++) {
      if (String(hasilRows[i].ID_Hasil) === idHasil) {
        hasil = hasilRows[i];
        break;
      }
    }
    if (!hasil) throw new Error('Data hasil pengerjaan tidak ditemukan.');

    var soalRows = readAllRows_('BankSoal');
    var soalMap = {};
    for (var s = 0; s < soalRows.length; s++) {
      soalMap[String(soalRows[s].ID_Soal)] = soalRows[s];
    }

    var scoreMap = {};
    for (var k = 0; k < scores.length; k++) {
      var item = scores[k];
      var sid = String(item.idSoal || '').trim();
      var val = Number(item.skorButir);
      var sl = soalMap[sid];
      var maxBobot = sl ? (Number(sl.Bobot_Skor) || 10) : 100;

      if (isNaN(val) || val < 0) {
        throw new Error('Skor butir soal ' + sid + ' tidak boleh bernilai negatif.');
      }
      if (val > maxBobot) {
        throw new Error('Skor butir soal ' + sid + ' (' + val + ') melebihi bobot maksimal (' + maxBobot + ').');
      }
      scoreMap[sid] = val;
    }

    var shDetail = getSheet_('DetailJawaban');
    var detailRows = readAllRows_('DetailJawaban');
    var totalSkorPG = 0;
    var totalSkorUraian = 0;
    var totalBobot = 0;

    for (var d = 0; d < detailRows.length; d++) {
      var dr = detailRows[d];
      if (String(dr.ID_Hasil) === idHasil) {
        var soalId = String(dr.ID_Soal);
        var soalObj = soalMap[soalId] || { Tipe: 'Uraian', Bobot_Skor: 10 };
        var bobot = Number(soalObj.Bobot_Skor) || 10;
        totalBobot += bobot;

        if (String(soalObj.Tipe) === 'PG') {
          totalSkorPG += Number(dr.Skor_Butir) || 0;
        } else {
          var newSkor = scoreMap[soalId] !== undefined ? scoreMap[soalId] : (Number(dr.Skor_Butir) || 0);
          totalSkorUraian += newSkor;
          shDetail.getRange(dr._rowIndex, 4, 1, 2).setValues([['Dinilai', newSkor]]);
        }
      }
    }

    var nilaiAkhir = totalBobot > 0 ? Math.round(((totalSkorPG + totalSkorUraian) / totalBobot) * 100) : 0;
    if (nilaiAkhir > 100) nilaiAkhir = 100;

    // Update HasilPengerjaan: Skor_PG (col 7), Skor_Uraian (col 8), Nilai_Akhir (col 9), Status_Koreksi (col 10), Feedback_Guru (col 11)
    shHasil.getRange(hasil._rowIndex, 7, 1, 5).setValues([[
      totalSkorPG, totalSkorUraian, nilaiAkhir, 'Sudah Dinilai', feedback
    ]]);

    // Update gamifikasi siswa
    recalculateStudentGamification_(hasil.NIS);
    writeLog_(actor || 'Guru', 'Guru', 'KOREKSI_NILAI', 'Menilai hasil ' + idHasil + ' (' + hasil.Nama_Siswa + ') -> Nilai Akhir: ' + nilaiAkhir);

    return {
      ok: true,
      nilaiAkhir: nilaiAkhir,
      message: 'Koreksi tersimpan! Nilai Akhir siswa: ' + nilaiAkhir
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tambah atau edit data Siswa (menolak duplikat NIS).
 */
function saveSiswa(payload, actor) {
  if (!payload) throw new Error('Data siswa kosong.');
  var nis = String(payload.NIS || '').trim();
  var oldNis = String(payload.oldNIS || '').trim();
  var nama = String(payload.Nama_Siswa || '').trim();
  var kelas = String(payload.Kelas || '').trim();
  var tahun = String(payload.Tahun_Ajaran || '2026/2027').trim();

  if (!nis || !nama || !kelas) {
    throw new Error('NIS, Nama Siswa, dan Kelas wajib diisi.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Siswa');
    var rows = readAllRows_('Siswa');

    if (oldNis) {
      var targetRow = null;
      for (var i = 0; i < rows.length; i++) {
        var rowNis = String(rows[i].NIS).trim();
        if (rowNis === oldNis) {
          targetRow = rows[i];
        } else if (rowNis === nis) {
          throw new Error('NIS "' + nis + '" sudah digunakan oleh siswa lain.');
        }
      }
      if (!targetRow) throw new Error('Data siswa tidak ditemukan.');
      sheet.getRange(targetRow._rowIndex, 1, 1, 4).setValues([[nis, nama, kelas, tahun]]);
      writeLog_(actor || 'Guru', 'Guru', 'EDIT_SISWA', 'Mengubah data siswa ' + nis + ' - ' + nama);
      return { ok: true, message: 'Data siswa berhasil diperbarui.' };
    } else {
      for (var j = 0; j < rows.length; j++) {
        if (String(rows[j].NIS).trim() === nis) {
          throw new Error('NIS "' + nis + '" sudah terdaftar. Duplikat NIS tidak diperbolehkan.');
        }
      }
      sheet.appendRow([nis, nama, kelas, tahun, 0, '']);
      writeLog_(actor || 'Guru', 'Guru', 'TAMBAH_SISWA', 'Menambah siswa ' + nis + ' - ' + nama + ' (' + kelas + ')');
      return { ok: true, message: 'Siswa baru berhasil ditambahkan.' };
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus data Siswa berdasarkan NIS.
 */
function deleteSiswa(nis, actor) {
  var cleanNis = String(nis || '').trim();
  if (!cleanNis) throw new Error('NIS tidak valid.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Siswa');
    var rows = readAllRows_('Siswa');
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].NIS).trim() === cleanNis) {
        var nama = rows[i].Nama_Siswa;
        sheet.deleteRow(rows[i]._rowIndex);
        writeLog_(actor || 'Guru', 'Guru', 'HAPUS_SISWA', 'Menghapus siswa ' + cleanNis + ' - ' + nama);
        return { ok: true, message: 'Data siswa berhasil dihapus.' };
      }
    }
    throw new Error('Siswa dengan NIS tersebut tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Import massal daftar siswa dengan deteksi duplikat NIS.
 */
function importSiswaMassal(rowsInput, actor) {
  if (!rowsInput || !Array.isArray(rowsInput) || rowsInput.length === 0) {
    throw new Error('Tidak ada baris data siswa untuk diimport.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_('Siswa');
    var existing = readAllRows_('Siswa');
    var existingMap = {};
    for (var i = 0; i < existing.length; i++) {
      existingMap[String(existing[i].NIS).trim()] = true;
    }

    var toInsert = [];
    var skipped = 0;
    var errors = [];

    for (var r = 0; r < rowsInput.length; r++) {
      var item = rowsInput[r];
      var nis = String(item.nis || '').trim();
      var nama = String(item.nama || '').trim();
      var kelas = String(item.kelas || '').trim().toUpperCase();
      var tahun = String(item.tahunAjaran || '2026/2027').trim();

      if (!nis || !nama || !kelas) {
        skipped++;
        errors.push('Baris ' + (r + 1) + ': Kolom NIS/Nama/Kelas tidak lengkap.');
        continue;
      }
      if (existingMap[nis]) {
        skipped++;
        errors.push('NIS ' + nis + ' (' + nama + ') dilewati karena duplikat.');
        continue;
      }

      existingMap[nis] = true;
      toInsert.push([nis, nama, kelas, tahun, 0, '']);
    }

    if (toInsert.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, toInsert.length, 6).setValues(toInsert);
    }

    writeLog_(
      actor || 'Guru',
      'Guru',
      'IMPORT_SISWA',
      'Import massal selesai: ' + toInsert.length + ' ditambahkan, ' + skipped + ' dilewati.'
    );

    return {
      ok: true,
      inserted: toInsert.length,
      skipped: skipped,
      errors: errors.slice(0, 15)
    };
  } finally {
    lock.releaseLock();
  }
}
