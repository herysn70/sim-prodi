/**
 * Membuka Google Spreadsheet target.
 * Jika CONFIG.SPREADSHEET_ID kosong, otomatis membuka spreadsheet aktif tempat skrip terpasang.
 */
function getSpreadsheet_() {
  var ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan project Apps Script dibuka dari Ekstensi -> Apps Script pada Google Sheets, atau isi CONFIG.SPREADSHEET_ID di Config.gs.');
  }
  return ss;
}

/**
 * Mengambil worksheet; lempar error jelas jika belum ada.
 */
function getSheet_(sheetName) {
  var sheet = getSpreadsheet_().getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Worksheet "' + sheetName + '" tidak ditemukan. Jalankan setupKelompok4Tabs() di editor Apps Script.');
  }
  return sheet;
}

/**
 * Serialisasi aman nilai sel agar Date tidak menjadi null di google.script.run.
 */
function serializeCell_(value) {
  if (value === null || value === undefined) return '';
  if (Object.prototype.toString.call(value) === '[object Date]') {
    if (isNaN(value.getTime())) return '';
    var hasTime = value.getHours() !== 0 || value.getMinutes() !== 0 || value.getSeconds() !== 0;
    return Utilities.formatDate(
      value,
      CONFIG.TIMEZONE,
      hasTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd'
    );
  }
  return value;
}

/**
 * Mencegah Formula Injection pada Google Sheets saat menulis teks dari input user.
 */
function sanitizeSheetValue_(value, columnName) {
  if (value === null || value === undefined) return '';
  var colLower = String(columnName || '').toLowerCase();
  if (colLower === 'password' || colLower === 'passwordhash' || colLower === 'salt') {
    return String(value);
  }
  if (typeof value === 'string' && /^[=+\-@\t\r]/.test(value)) {
    return "'" + value;
  }
  return value;
}

/**
 * Mengembalikan map header (exact & lowercase) dari baris pertama worksheet.
 */
function getHeaderInfo_(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) return { headers: [], lowerMap: {} };
  var raw = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var headers = raw.map(function (h) { return String(h || '').trim(); });
  var lowerMap = {};
  headers.forEach(function (h, idx) {
    if (h) lowerMap[h.toLowerCase()] = idx;
  });
  return { headers: headers, lowerMap: lowerMap };
}

/**
 * Mengecek apakah nama kolom tertentu tersedia di header worksheet.
 */
function hasSheetColumn_(sheetName, columnNames) {
  try {
    var sheet = getSpreadsheet_().getSheetByName(sheetName);
    if (!sheet) return false;
    var info = getHeaderInfo_(sheet);
    for (var i = 0; i < columnNames.length; i++) {
      if (info.lowerMap[String(columnNames[i]).toLowerCase()] !== undefined) return true;
    }
    return false;
  } catch (err) {
    return false;
  }
}

/**
 * Membaca seluruh isi sheet sebagai array objek ter-serialisasi.
 */
function readSheetObjects_(sheetName) {
  var sheet = getSheet_(sheetName);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol < 1) return [];

  var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headers = values[0].map(function (h) { return String(h || '').trim(); });
  var results = [];

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var isEmpty = row.every(function (cell) { return cell === '' || cell === null || cell === undefined; });
    if (isEmpty) continue;

    var obj = { __rowIndex: r + 1 };
    for (var c = 0; c < headers.length; c++) {
      var key = headers[c];
      if (!key) continue;
      obj[key] = serializeCell_(row[c]);
    }
    results.push(obj);
  }
  return results;
}

/**
 * Membaca sheet secara aman tanpa menghentikan dashboard jika tab kosong/belum ada.
 */
function readSheetObjectsSafe_(sheetName) {
  try {
    var sheet = getSpreadsheet_().getSheetByName(sheetName);
    if (!sheet) return [];
    return readSheetObjects_(sheetName);
  } catch (err) {
    Logger.log('readSheetObjectsSafe_ (' + sheetName + '): ' + err.message);
    return [];
  }
}

/**
 * Mengambil nilai field case-insensitive.
 */
function getField_(obj, key, fallback) {
  if (!obj) return fallback !== undefined ? fallback : '';
  if (Object.prototype.hasOwnProperty.call(obj, key)) return obj[key];
  var target = String(key).toLowerCase();
  var keys = Object.keys(obj);
  for (var i = 0; i < keys.length; i++) {
    if (keys[i].toLowerCase() === target) return obj[keys[i]];
  }
  return fallback !== undefined ? fallback : '';
}

/**
 * Mengambil nilai field pertama yang cocok dari beberapa kandidat nama kolom.
 */
function getFirstField_(obj, candidates, fallback) {
  for (var i = 0; i < candidates.length; i++) {
    var val = getField_(obj, candidates[i], undefined);
    if (val !== undefined && val !== null && String(val) !== '') {
      return val;
    }
  }
  return fallback !== undefined ? fallback : '';
}

/**
 * Mencari baris berdasarkan salah satu kandidat nama kolom kunci (case-insensitive).
 */
function findRowByKeys_(sheetName, keyColumns, keyValue) {
  var rows = readSheetObjects_(sheetName);
  var target = String(keyValue || '').trim().toLowerCase();
  if (!target) return null;
  var cols = Array.isArray(keyColumns) ? keyColumns : [keyColumns];

  for (var i = 0; i < rows.length; i++) {
    for (var c = 0; c < cols.length; c++) {
      var val = getField_(rows[i], cols[c], undefined);
      if (val !== undefined && String(val).trim().toLowerCase() === target) {
        return rows[i];
      }
    }
  }
  return null;
}

function findRowByKey_(sheetName, keyColumn, keyValue) {
  return findRowByKeys_(sheetName, [keyColumn], keyValue);
}

/**
 * Menambahkan 1 baris baru mengikuti urutan header worksheet aktual.
 */
function appendObject_(sheetName, dataObj) {
  var sheet = getSheet_(sheetName);
  var info = getHeaderInfo_(sheet);
  if (!info.headers.length) {
    throw new Error('Header pada worksheet "' + sheetName + '" masih kosong.');
  }

  var rowValues = info.headers.map(function (h) {
    var val = getField_(dataObj, h, '');
    return sanitizeSheetValue_(val, h);
  });
  sheet.appendRow(rowValues);
  return true;
}

/**
 * Memperbarui 1 baris berdasarkan nomor baris (__rowIndex); mengabaikan kolom yang belum ada di sheet.
 */
function updateObjectByRowIndex_(sheetName, rowIndex, patchObj) {
  var sheet = getSheet_(sheetName);
  var info = getHeaderInfo_(sheet);
  var rowValues = sheet.getRange(rowIndex, 1, 1, info.headers.length).getValues()[0];

  Object.keys(patchObj).forEach(function (k) {
    var colIdx = info.lowerMap[String(k).toLowerCase()];
    if (colIdx !== undefined) {
      rowValues[colIdx] = sanitizeSheetValue_(patchObj[k], k);
    }
  });

  sheet.getRange(rowIndex, 1, 1, info.headers.length).setValues([rowValues]);
  return true;
}

/**
 * Menghapus 1 baris berdasarkan nomor baris.
 */
function deleteRowByIndex_(sheetName, rowIndex) {
  var sheet = getSheet_(sheetName);
  sheet.deleteRow(rowIndex);
  return true;
}

/**
 * Wrapper LockService mencegah tabrakan tulis bersamaan.
 */
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function generateId_(prefix) {
  var stamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyyMMddHHmmss');
  var rand = Utilities.getUuid().replace(/-/g, '').substring(0, 4).toUpperCase();
  return prefix + '-' + stamp + '-' + rand;
}

function nowTimestamp_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function todayDate_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function normalizeSafeUrl_(url) {
  var clean = String(url || '').trim();
  if (!clean) return '';
  if (/^https?:\/\//i.test(clean)) return clean;
  throw new Error('Format tautan lampiran tidak valid. Awali dengan https:// atau http://.');
}

function logAktivitas_(actor, modul, aksi, detail) {
  try {
    var sheet = getSpreadsheet_().getSheetByName(CONFIG.SHEETS.LOG);
    if (!sheet || sheet.getLastColumn() < 1) return;
    appendObject_(CONFIG.SHEETS.LOG, {
      IDLog: generateId_('LOG'),
      Waktu: nowTimestamp_(),
      UserID: actor && actor.userId ? actor.userId : 'SYSTEM',
      Username: actor && (actor.email || actor.username) ? (actor.email || actor.username) : 'system',
      Role: actor && actor.role ? actor.role : 'System',
      Modul: String(modul || 'Portal'),
      Aksi: String(aksi || '-'),
      Detail: String(detail || '').substring(0, 400)
    });
  } catch (err) {
    Logger.log('logAktivitas_ error: ' + err.message);
  }
}

/**
 * Helper membuat header hijau rapi + seed jika tab kosong.
 */
function ensureTabWithSeed_(ss, name, headers, seedRows) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#15803D')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');
    if (seedRows.length > 0) {
      sheet.getRange(2, 1, seedRows.length, headers.length).setValues(seedRows);
    }
    return name + ': tab dibuat (' + seedRows.length + ' baris awal)';
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#15803D')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');
    if (seedRows.length > 0) {
      sheet.getRange(2, 1, seedRows.length, headers.length).setValues(seedRows);
    }
    return name + ': tadinya kosong -> header & ' + seedRows.length + ' baris awal ditambahkan';
  }
  return name + ': sudah ada (' + Math.max(0, sheet.getLastRow() - 1) + ' baris data) - tidak ditimpa';
}

/**
 * AMAN UNTUK SPREADSHEET BERSAMA DB_PRODI_SI!
 * Hanya membuat & mengisi 3 tab milik Kelompok 4 (Pengumuman, Settings, LogAktivitas).
 * Tidak menyentuh tab Users, Mahasiswa, Dosen, JenisLayanan, Pengajuan, Kegiatan, PesertaKegiatan, Dokumentasi.
 */
function setupKelompok4Tabs() {
  return withLock_(function () {
    var ss = getSpreadsheet_();
    var now = nowTimestamp_();
    var today = todayDate_();
    var report = [];

    report.push('Spreadsheet aktif: ' + ss.getName() + ' (' + ss.getId() + ')');

    report.push(ensureTabWithSeed_(
      ss,
      CONFIG.SHEETS.PENGUMUMAN,
      ['IDPengumuman', 'Judul', 'Kategori', 'Isi', 'TargetRole', 'Prioritas', 'TanggalMulai', 'TanggalSelesai', 'Lampiran', 'Status', 'CreatedBy', 'CreatedAt', 'UpdatedAt'],
      [
        ['PGM-001', 'Jadwal UAS Semester Ganjil 2026/2027', 'Akademik', 'Pelaksanaan UAS dimulai tanggal 4 Januari 2027. Seluruh mahasiswa wajib membawa kartu ujian dan menyelesaikan administrasi.', 'Semua', 'Mendesak', today, '2027-01-20', '', 'Aktif', 'SYSTEM', now, now],
        ['PGM-002', 'Pendaftaran Kuliah Tamu Cloud Computing', 'Kegiatan', 'Kuliah tamu akan diselenggarakan pada 12 Januari 2027 di Auditorium Utama. Konfirmasi kehadiran melalui admin prodi.', 'Mahasiswa', 'Penting', today, '2027-01-12', '', 'Aktif', 'SYSTEM', now, now],
        ['PGM-003', 'Batas Unggah Nilai Tugas CBL', 'Akademik', 'Kepada seluruh dosen pengampu, rekap penilaian CBL diunggah paling lambat tanggal 18 Januari 2027.', 'Dosen', 'Penting', today, '2027-01-18', '', 'Aktif', 'SYSTEM', now, now]
      ]
    ));

    report.push(ensureTabWithSeed_(
      ss,
      CONFIG.SHEETS.SETTINGS,
      ['SettingKey', 'SettingValue', 'Deskripsi', 'UpdatedBy', 'UpdatedAt'],
      [
        ['nama_prodi', 'D3 – Sistem Informasi', 'Nama resmi program studi', 'SYSTEM', now],
        ['nama_kampus', 'AMIK Taruna Probolinggo', 'Nama institusi perguruan tinggi', 'SYSTEM', now],
        ['slogan', 'Green Campus – Great Future', 'Slogan resmi kampus', 'SYSTEM', now],
        ['akreditasi', 'Baik Sekali', 'Status akreditasi program studi', 'SYSTEM', now],
        ['tahun_akademik', '2026/2027 Ganjil', 'Periode akademik berjalan', 'SYSTEM', now],
        ['visi', 'Menjadi Program Studi D3 Sistem Informasi yang unggul, inovatif, dan berwawasan lingkungan.', 'Visi program studi', 'SYSTEM', now],
        ['misi', 'Menyelenggarakan pendidikan vokasi terapan, penelitian tepat guna, serta pengabdian masyarakat berbasis teknologi informasi.', 'Misi program studi', 'SYSTEM', now],
        ['email_prodi', 'si@amiktaruna.ac.id', 'Email layanan program studi', 'SYSTEM', now],
        ['telepon_prodi', '(0335) 421-xxx', 'Nomor kontak administrasi', 'SYSTEM', now],
        ['alamat_prodi', 'Jl. Raya Leces KM 9, Probolinggo, Jawa Timur', 'Alamat kampus', 'SYSTEM', now]
      ]
    ));

    report.push(ensureTabWithSeed_(
      ss,
      CONFIG.SHEETS.LOG,
      ['IDLog', 'Waktu', 'UserID', 'Username', 'Role', 'Modul', 'Aksi', 'Detail'],
      [
        ['LOG-001', now, 'SYSTEM', 'system', 'System', 'Database', 'INIT_K4', 'Inisialisasi tab Kelompok 4 (Pengumuman, Settings, LogAktivitas)']
      ]
    ));

    var otherTabs = [
      CONFIG.SHEETS.USERS,
      CONFIG.SHEETS.MAHASISWA,
      CONFIG.SHEETS.DOSEN,
      CONFIG.SHEETS.JENIS_LAYANAN,
      CONFIG.SHEETS.PENGAJUAN,
      CONFIG.SHEETS.KEGIATAN,
      CONFIG.SHEETS.PESERTA,
      CONFIG.SHEETS.DOKUMENTASI
    ];
    otherTabs.forEach(function (tabName) {
      var sh = ss.getSheetByName(tabName);
      if (!sh) report.push(tabName + ': belum ada - tidak diubah');
      else report.push(tabName + ': ' + Math.max(0, sh.getLastRow() - 1) + ' baris data - tidak diubah');
    });

    Logger.log('=== HASIL setupKelompok4Tabs() ===\n' + report.join('\n'));
    return { ok: true, report: report };
  });
}

/**
 * KHUSUS FILE SALINAN TESTING (Salinan dari DB_PRODI_SI)!
 * Memeriksa ID spreadsheet yang benar-benar aktif agar tidak mengisi dummy ke file bersama.
 */
function setupDummyK2K3ForTesting() {
  return withLock_(function () {
    var ss = getSpreadsheet_();
    if (ss.getId() === CONFIG.SHARED_SPREADSHEET_ID) {
      throw new Error('DIBLOKIR DEMI KEAMANAN: Spreadsheet yang sedang aktif adalah file bersama DB_PRODI_SI. Jalankan fungsi ini hanya dari "Salinan dari DB_PRODI_SI".');
    }

    var mhsRows = readSheetObjectsSafe_(CONFIG.SHEETS.MAHASISWA);
    var nim1 = mhsRows[0] ? String(getField_(mhsRows[0], 'NIM', '202401001')) : '202401001';
    var nim2 = mhsRows[1] ? String(getField_(mhsRows[1], 'NIM', '202301001')) : '202301001';
    var nim3 = mhsRows[2] ? String(getField_(mhsRows[2], 'NIM', '202201001')) : '202201001';

    var report = [];
    report.push('Spreadsheet testing aktif: ' + ss.getName() + ' (' + ss.getId() + ')');
    report.push(ensureTabWithSeed_(
      ss,
      CONFIG.SHEETS.JENIS_LAYANAN,
      ['IDLayanan', 'NamaLayanan', 'Deskripsi', 'Persyaratan', 'EstimasiHari', 'Status'],
      [
        ['LYN-01', 'Surat Keterangan Aktif Kuliah', 'Keterangan status aktif mahasiswa', 'KTM & KRS terakhir', '2', 'Aktif'],
        ['LYN-02', 'Surat Pengajuan Magang', 'Pengantar awal pengajuan magang', 'Proposal magang & KHS', '3', 'Aktif'],
        ['LYN-03', 'Surat Pengantar Magang', 'Surat resmi ke instansi tujuan', 'Surat balasan / profil instansi', '3', 'Aktif'],
        ['LYN-04', 'Konsultasi Akademik', 'Penjadwalan konsultasi bersama Kaprodi/PA', 'Catatan topik konsultasi', '1', 'Aktif']
      ]
    ));
    report.push(ensureTabWithSeed_(
      ss,
      CONFIG.SHEETS.PENGAJUAN,
      ['IDPengajuan', 'TanggalPengajuan', 'NIM', 'IDLayanan', 'Keperluan', 'Lampiran', 'Status', 'Catatan', 'Verifikator', 'TanggalVerifikasi', 'DokumenHasil'],
      [
        ['PGJ-001', '2026-12-10', nim1, 'LYN-01', 'Syarat pengajuan beasiswa daerah', '', 'Disetujui', 'Berkas lengkap', 'kaprodi', '2026-12-11', ''],
        ['PGJ-002', '2026-12-15', nim1, 'LYN-02', 'Pengajuan magang di Diskominfo', '', 'Menunggu', 'Menunggu verifikasi', '', '', ''],
        ['PGJ-003', '2026-12-12', nim2, 'LYN-03', 'Magang industri semester 6', '', 'Revisi', 'Mohon lengkapi alamat instansi', 'kaprodi', '2026-12-13', ''],
        ['PGJ-004', '2026-12-16', nim3, 'LYN-04', 'Konsultasi judul tugas akhir', '', 'Disetujui', 'Silakan hadir Selasa pukul 10.00', 'kaprodi', '2026-12-17', ''],
        ['PGJ-005', '2026-12-18', nim2, 'LYN-01', 'Keperluan administrasi BPJS', '', 'Ditolak', 'Dokumen KRS belum dilampirkan', 'kaprodi', '2026-12-19', '']
      ]
    ));
    report.push(ensureTabWithSeed_(
      ss,
      CONFIG.SHEETS.KEGIATAN,
      ['IDKegiatan', 'NamaKegiatan', 'Kategori', 'Tanggal', 'Lokasi', 'PenanggungJawab', 'Deskripsi', 'JumlahPeserta', 'Dokumentasi', 'Laporan', 'Status'],
      [
        ['KGT-001', 'Seminar Nasional Sistem Informasi', 'Seminar', '2026-11-18', 'Aula AMIK Taruna', 'Kaprodi', 'Transformasi digital UMKM Probolinggo', '145', '', '', 'Terlaksana'],
        ['KGT-002', 'Workshop Google Apps Script & GitHub', 'Workshop', '2026-12-05', 'Lab Komputer 1', 'Dosen', 'Pelatihan implementasi SIM-PRODI CBL', '68', '', '', 'Terlaksana'],
        ['KGT-003', 'Kuliah Tamu Cloud Computing', 'Kuliah Tamu', '2027-01-12', 'Auditorium Utama', 'Dosen', 'Arsitektur aplikasi cloud untuk kampus', '120', '', '', 'Rencana'],
        ['KGT-004', 'Kunjungan Industri Software House', 'Kunjungan Industri', '2027-01-28', 'Surabaya', 'Kaprodi', 'Studi lapangan SDLC modern', '55', '', '', 'Rencana']
      ]
    ));
    Logger.log('=== HASIL setupDummyK2K3ForTesting() ===\n' + report.join('\n'));
    return { ok: true, report: report };
  });
}
