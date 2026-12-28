/**
 * Kegiatan.gs — Backend API Modul Kegiatan, PesertaKegiatan, & Dokumentasi
 * Portal Event Kampus — AMIK Taruna Probolinggo ("Green Campus - Great Future")
 */

var KGT_FIELD_ALIASES = {
  KEGIATAN: {
    IDKegiatan: ['IDKegiatan', 'IDkegiatan'],
    NamaKegiatan: ['NamaKegiatan', 'Nama Kegiatan'],
    Kategori: ['Kategori', 'KategoriTamu', 'KategoriEvent'],
    Tanggal: ['Tanggal'],
    Lokasi: ['Lokasi'],
    PenanggungJawab: ['PenanggungJawab'],
    Deskripsi: ['Deskripsi'],
    JumlahPeserta: ['JumlahPeserta'],
    Dokumentasi: ['Dokumentasi'],
    Laporan: ['Laporan'],
    Status: ['Status']
  },
  PESERTA: {
    IDPeserta: ['IDPeserta'],
    IDKegiatan: ['IDkegiatan', 'IDKegiatan'],
    NIM: ['NIM'],
    NamaPeserta: ['NamaPeserta'],
    Peran: ['Peran'],
    StatusHadir: ['StatusHadir'],
    WaktuCatat: ['WaktuCatat']
  },
  DOKUMENTASI: {
    IDDokumentasi: ['IDDokumentasi'],
    IDKegiatan: ['IDKegiatan', 'IDkegiatan'],
    JudulFoto: ['JudulFoto'],
    FileID: ['FileID'],
    TipeFile: ['TipeFile'],
    UploadedBy: ['UploadedBy'],
    TanggalUpload: ['TanggalUpload']
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Kegiatan')
    .setTitle('CMS Kegiatan Kampus | AMIK Taruna Probolinggo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Helper internal: membaca seluruh baris sheet menjadi array objek dengan key kanonik.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Object} aliasMap
 * @return {{headerRow: Array, headerMap: Object, items: Array}}
 */
function kgtReadRecords_(sheet, aliasMap) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) {
    return { headerRow: [], headerMap: {}, items: [] };
  }
  var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headerRow = values[0];
  var headerMap = kgtBuildHeaderMap_(headerRow);
  var items = [];

  var keys = Object.keys(aliasMap);
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var hasAnyValue = false;
    for (var c = 0; c < row.length; c++) {
      if (row[c] !== '' && row[c] !== null && row[c] !== undefined) {
        hasAnyValue = true;
        break;
      }
    }
    if (!hasAnyValue) continue;

    var obj = { _rowIndex: r + 1 };
    for (var k = 0; k < keys.length; k++) {
      var key = keys[k];
      var val = kgtGetCell_(row, headerMap, aliasMap[key]);
      if (key === 'Tanggal') {
        val = kgtFormatDateYMD_(val);
      } else if (key === 'WaktuCatat' || key === 'TanggalUpload') {
        if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
          val = Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
        } else {
          val = String(val || '').trim();
        }
      } else if (key === 'JumlahPeserta') {
        val = Number(val) || 0;
      } else {
        val = val === null || val === undefined ? '' : String(val).trim();
      }
      obj[key] = val;
    }
    items.push(obj);
  }

  return { headerRow: headerRow, headerMap: headerMap, items: items };
}

/**
 * Helper internal: menghitung statistik untuk kartu metrik & Chart.js.
 * @param {Array} kegiatanList
 * @return {Object}
 */
function kgtBuildStats_(kegiatanList) {
  var total = kegiatanList.length;
  var byStatus = { Terlaksana: 0, Rencana: 0, Batal: 0 };
  var byKategori = {};
  var byMonth = {};

  for (var i = 0; i < kegiatanList.length; i++) {
    var item = kegiatanList[i];
    var status = item.Status || 'Rencana';
    if (byStatus[status] === undefined) byStatus[status] = 0;
    byStatus[status]++;

    var kat = item.Kategori || 'Lainnya';
    if (!byKategori[kat]) byKategori[kat] = 0;
    byKategori[kat]++;

    var tgl = item.Tanggal || '';
    if (/^\d{4}-\d{2}/.test(tgl)) {
      var ym = tgl.substring(0, 7);
      if (!byMonth[ym]) byMonth[ym] = 0;
      byMonth[ym]++;
    }
  }

  // Urutkan bulan kronologis (maksimal 8 bulan terakhir/terdekat)
  var monthKeys = Object.keys(byMonth).sort();
  if (monthKeys.length > 8) {
    monthKeys = monthKeys.slice(monthKeys.length - 8);
  }
  var monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var monthlyLabels = [];
  var monthlyCounts = [];
  for (var m = 0; m < monthKeys.length; m++) {
    var parts = monthKeys[m].split('-');
    var mIdx = parseInt(parts[1], 10) - 1;
    monthlyLabels.push((monthNames[mIdx] || parts[1]) + ' ' + parts[0].slice(2));
    monthlyCounts.push(byMonth[monthKeys[m]]);
  }

  var kategoriLabels = Object.keys(byKategori);
  var kategoriCounts = [];
  for (var j = 0; j < kategoriLabels.length; j++) {
    kategoriCounts.push(byKategori[kategoriLabels[j]]);
  }

  return {
    total: total,
    terlaksana: byStatus.Terlaksana || 0,
    rencana: byStatus.Rencana || 0,
    batal: byStatus.Batal || 0,
    seminar: byKategori['Seminar'] || 0,
    kuliahTamu: byKategori['Kuliah Tamu'] || 0,
    workshop: byKategori['Workshop'] || 0,
    lingkungan: byKategori['Kegiatan Lingkungan'] || 0,
    monthlyLabels: monthlyLabels,
    monthlyCounts: monthlyCounts,
    kategoriLabels: kategoriLabels,
    kategoriCounts: kategoriCounts
  };
}

/**
 * Mengambil seluruh data awal untuk Portal & CMS dalam satu panggilan RPC.
 * @return {Object}
 */
function kgtGetBootstrapData() {
  try {
    var ss = kgtOpenSpreadsheet();
    var kgtSheet = kgtGetSheet_(ss, KGT_SHEETS.KEGIATAN);
    var pstSheet = kgtGetSheet_(ss, KGT_SHEETS.PESERTA);
    var dokSheet = kgtGetSheet_(ss, KGT_SHEETS.DOKUMENTASI);

    var kgtData = kgtReadRecords_(kgtSheet, KGT_FIELD_ALIASES.KEGIATAN);
    var pstData = kgtReadRecords_(pstSheet, KGT_FIELD_ALIASES.PESERTA);
    var dokData = kgtReadRecords_(dokSheet, KGT_FIELD_ALIASES.DOKUMENTASI);

    // Hitung jumlah peserta aktual per IDKegiatan dari PesertaKegiatan
    var pesertaCountMap = {};
    for (var p = 0; p < pstData.items.length; p++) {
      var idK = pstData.items[p].IDKegiatan;
      if (idK) {
        pesertaCountMap[idK] = (pesertaCountMap[idK] || 0) + 1;
      }
    }

    // Hitung jumlah dokumentasi per IDKegiatan
    var dokCountMap = {};
    for (var d = 0; d < dokData.items.length; d++) {
      var idKd = dokData.items[d].IDKegiatan;
      if (idKd) {
        dokCountMap[idKd] = (dokCountMap[idKd] || 0) + 1;
      }
    }

    var kegiatanList = kgtData.items.map(function (item) {
      item.JumlahPeserta = pesertaCountMap[item.IDKegiatan] || item.JumlahPeserta || 0;
      item.JumlahDokumentasi = dokCountMap[item.IDKegiatan] || 0;
      item.DokumentasiID = kgtExtractDriveFileId(item.Dokumentasi);
      item.LaporanID = kgtExtractDriveFileId(item.Laporan);
      return item;
    });

    // Urutkan terbaru ke terlama berdasarkan Tanggal
    kegiatanList.sort(function (a, b) {
      return (b.Tanggal || '').localeCompare(a.Tanggal || '');
    });

    // Lookup Mahasiswa untuk multi-select & auto-fill NIM
    var mahasiswaList = [];
    try {
      var mhsSheet = kgtGetSheet_(ss, KGT_SHEETS.MAHASISWA);
      var mhsRes = kgtReadRecords_(mhsSheet, {
        NIM: ['NIM'],
        NamaMahasiswa: ['NamaMahasiswa'],
        Angkatan: ['Angkatan'],
        Status: ['Status']
      });
      mahasiswaList = mhsRes.items.filter(function (x) {
        return !x.Status || x.Status.toLowerCase() === 'aktif';
      });
    } catch (e0) {}

    // Lookup Dosen untuk dropdown PenanggungJawab
    var dosenList = [];
    try {
      var dsnSheet = kgtGetSheet_(ss, KGT_SHEETS.DOSEN);
      var dsnRes = kgtReadRecords_(dsnSheet, {
        IDDosen: ['IDDosen', 'ID Dosen', 'IDDs'],
        NamaDosen: ['NamaDosen', 'Nama Dosen', 'Nama', 'Dosen', 'NamaLengkap'],
        Status: ['Status', 'StatusDosen', 'Status Dosen']
      });
      dosenList = dsnRes.items.filter(function (x) {
        var status = String(x.Status || '').toLowerCase().trim();
        return !!x.NamaDosen && (!status || status === 'aktif');
      }).map(function (x) {
        x.NamaDosen = String(x.NamaDosen || '').trim();
        return x;
      });
    } catch (e1) {}

    // Lookup Settings kampus
    var settings = {
      nama_kampus: 'AMIK Taruna Probolinggo',
      slogan: 'Green Campus – Great Future',
      nama_prodi: 'D3 – Sistem Informasi'
    };
    try {
      var setSheet = kgtGetSheet_(ss, KGT_SHEETS.SETTINGS);
      var setRes = kgtReadRecords_(setSheet, {
        SettingKey: ['SettingKey'],
        SettingValue: ['SettingValue']
      });
      for (var s = 0; s < setRes.items.length; s++) {
        if (setRes.items[s].SettingKey) {
          settings[setRes.items[s].SettingKey] = setRes.items[s].SettingValue;
        }
      }
    } catch (e2) {}

    // Info user aktif dari session Google atau fallback
    var activeEmail = '';
    try {
      activeEmail = Session.getActiveUser().getEmail() || '';
    } catch (e3) {}

    var currentUser = {
      userId: 'USR001',
      username: activeEmail ? activeEmail.split('@')[0] : 'Admin / Kaprodi',
      role: 'Kaprodi',
      email: activeEmail
    };

    try {
      if (activeEmail) {
        var usrSheet = kgtGetSheet_(ss, KGT_SHEETS.USERS);
        var usrRes = kgtReadRecords_(usrSheet, {
          UserID: ['UserID'],
          Nama: ['Nama'],
          Email: ['Email'],
          Role: ['Role']
        });
        for (var u = 0; u < usrRes.items.length; u++) {
          if (usrRes.items[u].Email.toLowerCase() === activeEmail.toLowerCase()) {
            currentUser = {
              userId: usrRes.items[u].UserID,
              username: usrRes.items[u].Nama,
              role: usrRes.items[u].Role,
              email: usrRes.items[u].Email
            };
            break;
          }
        }
      }
    } catch (e4) {}

    var webAppUrl = '';
    try {
      webAppUrl = ScriptApp.getService().getUrl() || '';
    } catch (e5) {}

    return {
      success: true,
      data: {
        kegiatan: kegiatanList,
        stats: kgtBuildStats_(kegiatanList),
        mahasiswa: mahasiswaList,
        dosen: dosenList,
        settings: settings,
        currentUser: currentUser,
        webAppUrl: webAppUrl
      }
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Mengambil daftar kegiatan dengan filter opsional.
 * @param {Object=} filters { search, kategori, bulan, status }
 * @return {Object}
 */
function kgtListKegiatan(filters) {
  try {
    var boot = kgtGetBootstrapData();
    if (!boot.success) return boot;

    var list = boot.data.kegiatan;
    var f = filters || {};
    var q = (f.search || '').toLowerCase().trim();
    var kat = (f.kategori || '').trim();
    var bln = (f.bulan || '').trim();
    var st = (f.status || '').trim();

    var filtered = list.filter(function (item) {
      if (kat && kat !== 'Semua' && item.Kategori !== kat) return false;
      if (st && st !== 'Semua' && item.Status !== st) return false;
      if (bln && (item.Tanggal || '').indexOf(bln) !== 0) return false;
      if (q) {
        var hay = [
          item.IDKegiatan,
          item.NamaKegiatan,
          item.Kategori,
          item.Lokasi,
          item.PenanggungJawab,
          item.Deskripsi
        ].join(' ').toLowerCase();
        if (hay.indexOf(q) === -1) return false;
      }
      return true;
    });

    return {
      success: true,
      data: {
        kegiatan: filtered,
        stats: kgtBuildStats_(list)
      }
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Mengambil detail lengkap 1 kegiatan beserta daftar PesertaKegiatan dan Dokumentasi.
 * @param {string} idKegiatan
 * @return {Object}
 */
function kgtGetKegiatanDetail(idKegiatan) {
  try {
    if (!idKegiatan) throw new Error('IDKegiatan wajib diisi.');
    var ss = kgtOpenSpreadsheet();
    var kgtSheet = kgtGetSheet_(ss, KGT_SHEETS.KEGIATAN);
    var pstSheet = kgtGetSheet_(ss, KGT_SHEETS.PESERTA);
    var dokSheet = kgtGetSheet_(ss, KGT_SHEETS.DOKUMENTASI);

    var kgtRes = kgtReadRecords_(kgtSheet, KGT_FIELD_ALIASES.KEGIATAN);
    var found = null;
    for (var i = 0; i < kgtRes.items.length; i++) {
      if (kgtRes.items[i].IDKegiatan === idKegiatan) {
        found = kgtRes.items[i];
        break;
      }
    }
    if (!found) throw new Error('Kegiatan "' + idKegiatan + '" tidak ditemukan.');

    var pstRes = kgtReadRecords_(pstSheet, KGT_FIELD_ALIASES.PESERTA);
    var peserta = pstRes.items.filter(function (p) {
      return p.IDKegiatan === idKegiatan;
    });

    var dokRes = kgtReadRecords_(dokSheet, KGT_FIELD_ALIASES.DOKUMENTASI);
    var dokumentasi = dokRes.items.filter(function (d) {
      return d.IDKegiatan === idKegiatan;
    }).map(function (d) {
      d.FileID = kgtExtractDriveFileId(d.FileID);
      return d;
    });

    found.JumlahPeserta = peserta.length;
    found.DokumentasiID = kgtExtractDriveFileId(found.Dokumentasi);
    found.LaporanID = kgtExtractDriveFileId(found.Laporan);

    return {
      success: true,
      data: {
        kegiatan: found,
        peserta: peserta,
        dokumentasi: dokumentasi
      }
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Generate IDKegiatan baru berformat KGT-YYYY-001.
 * @param {Array} existingItems
 * @param {string} tanggal
 * @return {string}
 */
function kgtNextKegiatanId_(existingItems, tanggal) {
  var year = (tanggal && /^\d{4}/.test(tanggal))
    ? tanggal.substring(0, 4)
    : String(new Date().getFullYear());
  var prefix = 'KGT-' + year + '-';
  var maxSeq = 0;

  for (var i = 0; i < existingItems.length; i++) {
    var id = existingItems[i].IDKegiatan || '';
    if (id.indexOf(prefix) === 0) {
      var num = parseInt(id.substring(prefix.length), 10);
      if (!isNaN(num) && num > maxSeq) maxSeq = num;
    }
  }
  var nextStr = String(maxSeq + 1);
  while (nextStr.length < 3) nextStr = '0' + nextStr;
  return prefix + nextStr;
}

/**
 * Simpan (Tambah / Edit) data Kegiatan. Dibungkus LockService.
 * @param {Object} payload
 * @param {Object=} userContext
 * @return {Object}
 */
function kgtSaveKegiatan(payload, userContext) {
  try {
    if (!payload || !payload.NamaKegiatan) {
      throw new Error('Nama Kegiatan wajib diisi.');
    }

    var savedId = '';
    var isCreate = false;

    kgtWithLock_(function () {
      var ss = kgtOpenSpreadsheet();
      var sheet = kgtGetSheet_(ss, KGT_SHEETS.KEGIATAN);
      var res = kgtReadRecords_(sheet, KGT_FIELD_ALIASES.KEGIATAN);
      var headerMap = res.headerMap;
      var colCount = res.headerRow.length;

      var dokId = kgtExtractDriveFileId(payload.Dokumentasi || '');
      var lapId = kgtExtractDriveFileId(payload.Laporan || '');
      var tanggal = kgtFormatDateYMD_(payload.Tanggal) || kgtFormatDateYMD_(new Date());
      var status = payload.Status || 'Rencana';

      if (payload.IDKegiatan) {
        // Update
        var target = null;
        for (var i = 0; i < res.items.length; i++) {
          if (res.items[i].IDKegiatan === payload.IDKegiatan) {
            target = res.items[i];
            break;
          }
        }
        if (!target) throw new Error('Kegiatan "' + payload.IDKegiatan + '" tidak ditemukan.');

        var rowValues = sheet.getRange(target._rowIndex, 1, 1, colCount).getValues()[0];
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.NamaKegiatan, String(payload.NamaKegiatan).trim());
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Kategori, String(payload.Kategori || 'Seminar').trim());
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Tanggal, tanggal);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Lokasi, String(payload.Lokasi || '').trim());
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.PenanggungJawab, String(payload.PenanggungJawab || '').trim());
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Deskripsi, String(payload.Deskripsi || '').trim());
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Dokumentasi, dokId);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Laporan, lapId);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Status, status);

        sheet.getRange(target._rowIndex, 1, 1, colCount).setValues([rowValues]);
        savedId = target.IDKegiatan;
        kgtSyncJumlahPeserta_(ss, savedId);
        kgtAppendLog_(ss, userContext, 'UPDATE_KEGIATAN', 'Memperbarui kegiatan ' + savedId + ': ' + payload.NamaKegiatan);
      } else {
        // Create
        isCreate = true;
        savedId = kgtNextKegiatanId_(res.items, tanggal);
        var newRow = new Array(colCount);
        for (var c = 0; c < colCount; c++) newRow[c] = '';

        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.IDKegiatan, savedId);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.NamaKegiatan, String(payload.NamaKegiatan).trim());
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Kategori, String(payload.Kategori || 'Seminar').trim());
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Tanggal, tanggal);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Lokasi, String(payload.Lokasi || '').trim());
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.PenanggungJawab, String(payload.PenanggungJawab || '').trim());
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Deskripsi, String(payload.Deskripsi || '').trim());
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.JumlahPeserta, 0);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Dokumentasi, dokId);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Laporan, lapId);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.KEGIATAN.Status, status);

        sheet.appendRow(newRow);
        kgtAppendLog_(ss, userContext, 'CREATE_KEGIATAN', 'Menambah kegiatan ' + savedId + ': ' + payload.NamaKegiatan);
      }
    });

    var boot = kgtGetBootstrapData();
    return {
      success: true,
      idKegiatan: savedId,
      isCreate: isCreate,
      data: boot.success ? boot.data : null
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Menghapus Kegiatan beserta relasi PesertaKegiatan dan Dokumentasi terkait.
 * @param {string} idKegiatan
 * @param {Object=} userContext
 * @return {Object}
 */
function kgtDeleteKegiatan(idKegiatan, userContext) {
  try {
    if (!idKegiatan) throw new Error('IDKegiatan wajib diisi.');

    kgtWithLock_(function () {
      var ss = kgtOpenSpreadsheet();
      var kgtSheet = kgtGetSheet_(ss, KGT_SHEETS.KEGIATAN);
      var kgtRes = kgtReadRecords_(kgtSheet, KGT_FIELD_ALIASES.KEGIATAN);

      var targetRow = -1;
      var nama = '';
      for (var i = 0; i < kgtRes.items.length; i++) {
        if (kgtRes.items[i].IDKegiatan === idKegiatan) {
          targetRow = kgtRes.items[i]._rowIndex;
          nama = kgtRes.items[i].NamaKegiatan;
          break;
        }
      }
      if (targetRow === -1) throw new Error('Kegiatan "' + idKegiatan + '" tidak ditemukan.');

      kgtSheet.deleteRow(targetRow);

      // Hapus relasi di PesertaKegiatan (dari bawah ke atas agar indeks tidak bergeser)
      var pstSheet = kgtGetSheet_(ss, KGT_SHEETS.PESERTA);
      var pstRes = kgtReadRecords_(pstSheet, KGT_FIELD_ALIASES.PESERTA);
      for (var p = pstRes.items.length - 1; p >= 0; p--) {
        if (pstRes.items[p].IDKegiatan === idKegiatan) {
          pstSheet.deleteRow(pstRes.items[p]._rowIndex);
        }
      }

      // Hapus relasi di Dokumentasi
      var dokSheet = kgtGetSheet_(ss, KGT_SHEETS.DOKUMENTASI);
      var dokRes = kgtReadRecords_(dokSheet, KGT_FIELD_ALIASES.DOKUMENTASI);
      for (var d = dokRes.items.length - 1; d >= 0; d--) {
        if (dokRes.items[d].IDKegiatan === idKegiatan) {
          dokSheet.deleteRow(dokRes.items[d]._rowIndex);
        }
      }

      kgtAppendLog_(ss, userContext, 'DELETE_KEGIATAN', 'Menghapus kegiatan ' + idKegiatan + ' (' + nama + ')');
    });

    var boot = kgtGetBootstrapData();
    return { success: true, data: boot.success ? boot.data : null };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Menghitung ulang JumlahPeserta dari PesertaKegiatan dan menyimpannya ke tab Kegiatan.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} idKegiatan
 * @return {number}
 */
function kgtSyncJumlahPeserta_(ss, idKegiatan) {
  var pstSheet = kgtGetSheet_(ss, KGT_SHEETS.PESERTA);
  var pstRes = kgtReadRecords_(pstSheet, KGT_FIELD_ALIASES.PESERTA);
  var count = 0;
  for (var i = 0; i < pstRes.items.length; i++) {
    if (pstRes.items[i].IDKegiatan === idKegiatan) {
      count++;
    }
  }

  var kgtSheet = kgtGetSheet_(ss, KGT_SHEETS.KEGIATAN);
  var kgtRes = kgtReadRecords_(kgtSheet, KGT_FIELD_ALIASES.KEGIATAN);
  var idxJumlah = kgtFindColIndex_(kgtRes.headerMap, KGT_FIELD_ALIASES.KEGIATAN.JumlahPeserta);
  if (idxJumlah !== -1) {
    for (var j = 0; j < kgtRes.items.length; j++) {
      if (kgtRes.items[j].IDKegiatan === idKegiatan) {
        kgtSheet.getRange(kgtRes.items[j]._rowIndex, idxJumlah + 1).setValue(count);
        break;
      }
    }
  }
  return count;
}

function kgtRequireKegiatan_(ss, idKegiatan) {
  var sheet = kgtGetSheet_(ss, KGT_SHEETS.KEGIATAN);
  var records = kgtReadRecords_(sheet, KGT_FIELD_ALIASES.KEGIATAN).items;
  for (var i = 0; i < records.length; i++) {
    if (records[i].IDKegiatan === idKegiatan) return;
  }
  throw new Error('Kegiatan "' + idKegiatan + '" tidak ditemukan.');
}

/**
 * Lookup Mahasiswa berdasarkan NIM untuk auto-fill NamaPeserta.
 * @param {string} nim
 * @return {Object}
 */
function kgtGetMahasiswaList() {
  try {
    var ss = kgtOpenSpreadsheet();
    var mhsSheet = kgtGetSheet_(ss, KGT_SHEETS.MAHASISWA);
    var mhsRes = kgtReadRecords_(mhsSheet, {
      NIM: ['NIM'],
      NamaMahasiswa: ['NamaMahasiswa', 'Nama Mahasiswa', 'Nama', 'NamaLengkap'],
      Status: ['Status', 'StatusMahasiswa', 'Status Mahasiswa']
    });

    var mahasiswa = [];
    var seen = {};
    for (var i = 0; i < mhsRes.items.length; i++) {
      var nim = String(mhsRes.items[i].NIM || '').trim();
      var nama = String(mhsRes.items[i].NamaMahasiswa || '').trim();
      var status = String(mhsRes.items[i].Status || '').toLowerCase().trim();
      if (!nim || !nama || seen[nim] || (status && status !== 'aktif')) continue;
      seen[nim] = true;
      mahasiswa.push({ NIM: nim, NamaMahasiswa: nama });
    }

    mahasiswa.sort(function (a, b) {
      return a.NamaMahasiswa.localeCompare(b.NamaMahasiswa);
    });

    return { success: true, mahasiswa: mahasiswa };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function kgtLookupMahasiswaByNIM(nim) {
  try {
    var cleanNim = String(nim || '').trim();
    if (!cleanNim) return { success: true, found: false };

    var ss = kgtOpenSpreadsheet();
    var mhsSheet = kgtGetSheet_(ss, KGT_SHEETS.MAHASISWA);
    var mhsRes = kgtReadRecords_(mhsSheet, {
      NIM: ['NIM'],
      NamaMahasiswa: ['NamaMahasiswa'],
      Status: ['Status']
    });

    for (var i = 0; i < mhsRes.items.length; i++) {
      if (mhsRes.items[i].NIM === cleanNim) {
        return {
          success: true,
          found: true,
          nim: cleanNim,
          namaMahasiswa: mhsRes.items[i].NamaMahasiswa
        };
      }
    }
    return { success: true, found: false };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Generate IDPeserta baru berformat PST-0001.
 * @param {Array} existingItems
 * @return {string}
 */
function kgtNextPesertaId_(existingItems) {
  var maxSeq = 0;
  for (var i = 0; i < existingItems.length; i++) {
    var id = existingItems[i].IDPeserta || '';
    if (id.indexOf('PST-') === 0) {
      var num = parseInt(id.substring(4), 10);
      if (!isNaN(num) && num > maxSeq) maxSeq = num;
    }
  }
  var nextStr = String(maxSeq + 1);
  while (nextStr.length < 4) nextStr = '0' + nextStr;
  return 'PST-' + nextStr;
}

/**
 * Menambah atau memperbarui data PesertaKegiatan, lalu otomatis sinkron JumlahPeserta.
 * @param {Object} payload
 * @param {Object=} userContext
 * @return {Object}
 */
function kgtSavePesertaBatch(payload, userContext) {
  try {
    if (!payload || !payload.IDKegiatan) throw new Error('IDKegiatan wajib dipilih.');
    if (!payload.Peserta || !payload.Peserta.length) throw new Error('Pilih minimal satu mahasiswa.');

    var savedIds = [];
    kgtWithLock_(function () {
      var ss = kgtOpenSpreadsheet();
      kgtRequireKegiatan_(ss, payload.IDKegiatan);
      var sheet = kgtGetSheet_(ss, KGT_SHEETS.PESERTA);
      var res = kgtReadRecords_(sheet, KGT_FIELD_ALIASES.PESERTA);
      var headerMap = res.headerMap;
      var colCount = res.headerRow.length;
      var existingNim = {};

      for (var e = 0; e < res.items.length; e++) {
        if (res.items[e].IDKegiatan === payload.IDKegiatan && String(res.items[e].NIM || '').trim()) {
          existingNim[res.items[e].NIM] = true;
        }
      }

      var peran = payload.Peran || 'Peserta';
      var statusHadir = payload.StatusHadir || 'Hadir';
      var waktuCatat = kgtNowTimestamp_();

      for (var i = 0; i < payload.Peserta.length; i++) {
        var nim = String(payload.Peserta[i].NIM || '').trim();
        var nama = String(payload.Peserta[i].NamaPeserta || '').trim();
        if (!nim || !nama || existingNim[nim]) continue;

        var newRow = new Array(colCount);
        for (var c = 0; c < colCount; c++) newRow[c] = '';
        var idPeserta = kgtNextPesertaId_(res.items.concat(savedIds.map(function (id) { return { IDPeserta: id }; })));

        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.IDPeserta, idPeserta);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.IDKegiatan, payload.IDKegiatan);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.NIM, nim);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.NamaPeserta, nama);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.Peran, peran);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.StatusHadir, statusHadir);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.WaktuCatat, waktuCatat);

        sheet.appendRow(newRow);
        existingNim[nim] = true;
        savedIds.push(idPeserta);
      }

      kgtSyncJumlahPeserta_(ss, payload.IDKegiatan);
      kgtAppendLog_(ss, userContext, 'CREATE_PESERTA_BATCH', 'Menambah ' + savedIds.length + ' peserta ke ' + payload.IDKegiatan);
    });

    var detail = kgtGetKegiatanDetail(payload.IDKegiatan);
    return {
      success: true,
      jumlahDisimpan: savedIds.length,
      data: detail.success ? detail.data : null
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function kgtSavePeserta(payload, userContext) {
  try {
    if (!payload || !payload.IDKegiatan) {
      throw new Error('IDKegiatan wajib dipilih.');
    }

    var savedId = '';
    var newCount = 0;

    kgtWithLock_(function () {
      var ss = kgtOpenSpreadsheet();
      kgtRequireKegiatan_(ss, payload.IDKegiatan);
      var sheet = kgtGetSheet_(ss, KGT_SHEETS.PESERTA);
      var res = kgtReadRecords_(sheet, KGT_FIELD_ALIASES.PESERTA);
      var headerMap = res.headerMap;
      var colCount = res.headerRow.length;

      var nim = String(payload.NIM || '').trim();
      var nama = String(payload.NamaPeserta || '').trim();

      // Auto-lookup NamaMahasiswa jika NIM diisi dan NamaPeserta kosong
      if (nim && !nama) {
        var lookup = kgtLookupMahasiswaByNIM(nim);
        if (lookup.success && lookup.found) {
          nama = lookup.namaMahasiswa;
        }
      }
      if (!nama) {
        throw new Error('Nama Peserta wajib diisi (atau gunakan NIM yang terdaftar).');
      }

      var peran = payload.Peran || 'Peserta';
      var statusHadir = payload.StatusHadir || 'Hadir';
      var waktuCatat = kgtNowTimestamp_();
      var previousEventId = '';

      if (payload.IDPeserta) {
        var target = null;
        for (var i = 0; i < res.items.length; i++) {
          if (res.items[i].IDPeserta === payload.IDPeserta) {
            target = res.items[i];
            break;
          }
        }
        if (!target) throw new Error('Peserta "' + payload.IDPeserta + '" tidak ditemukan.');
        previousEventId = target.IDKegiatan;

        var rowValues = sheet.getRange(target._rowIndex, 1, 1, colCount).getValues()[0];
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.PESERTA.IDKegiatan, payload.IDKegiatan);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.PESERTA.NIM, nim);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.PESERTA.NamaPeserta, nama);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.PESERTA.Peran, peran);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.PESERTA.StatusHadir, statusHadir);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.PESERTA.WaktuCatat, waktuCatat);

        sheet.getRange(target._rowIndex, 1, 1, colCount).setValues([rowValues]);
        savedId = target.IDPeserta;
        if (previousEventId !== payload.IDKegiatan) kgtSyncJumlahPeserta_(ss, previousEventId);
        newCount = kgtSyncJumlahPeserta_(ss, payload.IDKegiatan);
        kgtAppendLog_(ss, userContext, 'UPDATE_PESERTA', 'Update peserta ' + savedId + ' (' + nama + ') pada ' + payload.IDKegiatan);
      } else {
        savedId = kgtNextPesertaId_(res.items);
        var newRow = new Array(colCount);
        for (var c = 0; c < colCount; c++) newRow[c] = '';

        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.IDPeserta, savedId);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.IDKegiatan, payload.IDKegiatan);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.NIM, nim);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.NamaPeserta, nama);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.Peran, peran);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.StatusHadir, statusHadir);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.PESERTA.WaktuCatat, waktuCatat);

        sheet.appendRow(newRow);
        newCount = kgtSyncJumlahPeserta_(ss, payload.IDKegiatan);
        kgtAppendLog_(ss, userContext, 'CREATE_PESERTA', 'Tambah peserta ' + savedId + ' (' + nama + ') ke ' + payload.IDKegiatan);
      }
    });

    var detail = kgtGetKegiatanDetail(payload.IDKegiatan);
    return {
      success: true,
      idPeserta: savedId,
      jumlahPeserta: newCount,
      data: detail.success ? detail.data : null
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Menambah banyak peserta sekaligus (multi-select / batch) ke PesertaKegiatan.
 * Menghindari duplikasi NIM pada kegiatan yang sama dan otomatis sinkron JumlahPeserta.
 * @param {Object} payload { IDKegiatan, items: Array<{NIM, NamaPeserta, Peran, StatusHadir}> }
 * @param {Object=} userContext
 * @return {Object}
 */
function kgtSavePesertaBatch(payload, userContext) {
  try {
    if (!payload || !payload.IDKegiatan) {
      throw new Error('IDKegiatan wajib dipilih.');
    }
    var items = Array.isArray(payload.items) ? payload.items : [];
    if (!items.length) {
      throw new Error('Pilih minimal 1 peserta untuk ditambahkan.');
    }

    var addedCount = 0;
    var skippedCount = 0;
    var newCount = 0;

    kgtWithLock_(function () {
      var ss = kgtOpenSpreadsheet();
      var sheet = kgtGetSheet_(ss, KGT_SHEETS.PESERTA);
      var res = kgtReadRecords_(sheet, KGT_FIELD_ALIASES.PESERTA);
      var headerMap = res.headerMap;
      var colCount = res.headerRow.length;

      // Kumpulkan NIM yang sudah terdaftar di kegiatan ini agar tidak duplikat
      var existingNims = {};
      var maxSeq = 0;
      for (var i = 0; i < res.items.length; i++) {
        var r = res.items[i];
        if (r.IDKegiatan === payload.IDKegiatan && r.NIM) {
          existingNims[String(r.NIM).trim()] = true;
        }
        var id = r.IDPeserta || '';
        if (id.indexOf('PST-') === 0) {
          var num = parseInt(id.substring(4), 10);
          if (!isNaN(num) && num > maxSeq) maxSeq = num;
        }
      }

      var waktuCatat = kgtNowTimestamp_();
      var newRows = [];

      for (var j = 0; j < items.length; j++) {
        var it = items[j] || {};
        var nim = String(it.NIM || '').trim();
        var nama = String(it.NamaPeserta || '').trim();
        if (!nama) continue;

        if (nim && existingNims[nim]) {
          skippedCount++;
          continue;
        }
        if (nim) existingNims[nim] = true;

        maxSeq++;
        var seqStr = String(maxSeq);
        while (seqStr.length < 4) seqStr = '0' + seqStr;
        var idPeserta = 'PST-' + seqStr;

        var row = new Array(colCount);
        for (var c = 0; c < colCount; c++) row[c] = '';

        kgtSetCell_(row, headerMap, KGT_FIELD_ALIASES.PESERTA.IDPeserta, idPeserta);
        kgtSetCell_(row, headerMap, KGT_FIELD_ALIASES.PESERTA.IDKegiatan, payload.IDKegiatan);
        kgtSetCell_(row, headerMap, KGT_FIELD_ALIASES.PESERTA.NIM, nim);
        kgtSetCell_(row, headerMap, KGT_FIELD_ALIASES.PESERTA.NamaPeserta, nama);
        kgtSetCell_(row, headerMap, KGT_FIELD_ALIASES.PESERTA.Peran, it.Peran || 'Peserta');
        kgtSetCell_(row, headerMap, KGT_FIELD_ALIASES.PESERTA.StatusHadir, it.StatusHadir || 'Hadir');
        kgtSetCell_(row, headerMap, KGT_FIELD_ALIASES.PESERTA.WaktuCatat, waktuCatat);

        newRows.push(row);
        addedCount++;
      }

      if (newRows.length > 0) {
        var startRow = Math.max(sheet.getLastRow() + 1, 2);
        sheet.getRange(startRow, 1, newRows.length, colCount).setValues(newRows);
        newCount = kgtSyncJumlahPeserta_(ss, payload.IDKegiatan);
        kgtAppendLog_(
          ss,
          userContext,
          'CREATE_PESERTA_BATCH',
          'Menambah ' + addedCount + ' peserta sekaligus ke ' + payload.IDKegiatan +
          (skippedCount ? ' (' + skippedCount + ' duplikat dilewati)' : '')
        );
      } else {
        newCount = kgtSyncJumlahPeserta_(ss, payload.IDKegiatan);
      }
    });

    var detail = kgtGetKegiatanDetail(payload.IDKegiatan);
    return {
      success: true,
      addedCount: addedCount,
      skippedCount: skippedCount,
      jumlahPeserta: newCount,
      data: detail.success ? detail.data : null
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Menghapus peserta dari PesertaKegiatan dan sinkron JumlahPeserta.
 * @param {string} idPeserta
 * @param {Object=} userContext
 * @return {Object}
 */
function kgtDeletePeserta(idPeserta, userContext) {
  try {
    if (!idPeserta) throw new Error('IDPeserta wajib diisi.');

    var idKegiatan = '';
    var newCount = 0;

    kgtWithLock_(function () {
      var ss = kgtOpenSpreadsheet();
      var sheet = kgtGetSheet_(ss, KGT_SHEETS.PESERTA);
      var res = kgtReadRecords_(sheet, KGT_FIELD_ALIASES.PESERTA);

      var target = null;
      for (var i = 0; i < res.items.length; i++) {
        if (res.items[i].IDPeserta === idPeserta) {
          target = res.items[i];
          break;
        }
      }
      if (!target) throw new Error('Peserta "' + idPeserta + '" tidak ditemukan.');

      idKegiatan = target.IDKegiatan;
      sheet.deleteRow(target._rowIndex);
      newCount = kgtSyncJumlahPeserta_(ss, idKegiatan);
      kgtAppendLog_(ss, userContext, 'DELETE_PESERTA', 'Hapus peserta ' + idPeserta + ' (' + target.NamaPeserta + ') dari ' + idKegiatan);
    });

    var detail = kgtGetKegiatanDetail(idKegiatan);
    return {
      success: true,
      jumlahPeserta: newCount,
      data: detail.success ? detail.data : null
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Generate IDDokumentasi baru berformat DOK-0001.
 * @param {Array} existingItems
 * @return {string}
 */
function kgtNextDokumentasiId_(existingItems) {
  var maxSeq = 0;
  for (var i = 0; i < existingItems.length; i++) {
    var id = existingItems[i].IDDokumentasi || '';
    if (id.indexOf('DOK-') === 0) {
      var num = parseInt(id.substring(4), 10);
      if (!isNaN(num) && num > maxSeq) maxSeq = num;
    }
  }
  var nextStr = String(maxSeq + 1);
  while (nextStr.length < 4) nextStr = '0' + nextStr;
  return 'DOK-' + nextStr;
}

/**
 * Menyimpan item Dokumentasi baru ke worksheet Dokumentasi.
 * @param {Object} payload
 * @param {Object=} userContext
 * @return {Object}
 */
function kgtSaveDokumentasi(payload, userContext) {
  try {
    if (!payload || !payload.IDKegiatan) throw new Error('IDKegiatan wajib dipilih.');
    if (!payload.JudulFoto) throw new Error('Judul Dokumentasi wajib diisi.');
    if (!payload.FileID) throw new Error('FileID atau URL Google Drive wajib diisi.');

    var savedId = '';
    var extractedId = kgtExtractDriveFileId(payload.FileID);

    kgtWithLock_(function () {
      var ss = kgtOpenSpreadsheet();
      kgtRequireKegiatan_(ss, payload.IDKegiatan);
      var sheet = kgtGetSheet_(ss, KGT_SHEETS.DOKUMENTASI);
      var res = kgtReadRecords_(sheet, KGT_FIELD_ALIASES.DOKUMENTASI);
      var headerMap = res.headerMap;
      var colCount = res.headerRow.length;

      var user = userContext || {};
      if (payload.IDDokumentasi) {
        var target = null;
        for (var i = 0; i < res.items.length; i++) {
          if (res.items[i].IDDokumentasi === payload.IDDokumentasi) {
            target = res.items[i];
            break;
          }
        }
        if (!target) throw new Error('Dokumentasi "' + payload.IDDokumentasi + '" tidak ditemukan.');
        var rowValues = sheet.getRange(target._rowIndex, 1, 1, colCount).getValues()[0];
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.IDKegiatan, payload.IDKegiatan);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.JudulFoto, String(payload.JudulFoto).trim());
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.FileID, extractedId);
        kgtSetCell_(rowValues, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.TipeFile, payload.TipeFile || 'Foto');
        sheet.getRange(target._rowIndex, 1, 1, colCount).setValues([rowValues]);
        savedId = target.IDDokumentasi;
        kgtAppendLog_(ss, userContext, 'UPDATE_DOKUMENTASI', 'Memperbarui dokumentasi ' + savedId + ' (' + payload.JudulFoto + ')');
      } else {
        savedId = kgtNextDokumentasiId_(res.items);
        var newRow = new Array(colCount);
        for (var c = 0; c < colCount; c++) newRow[c] = '';
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.IDDokumentasi, savedId);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.IDKegiatan, payload.IDKegiatan);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.JudulFoto, String(payload.JudulFoto).trim());
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.FileID, extractedId);
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.TipeFile, payload.TipeFile || 'Foto');
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.UploadedBy, user.userId || 'USR001');
        kgtSetCell_(newRow, headerMap, KGT_FIELD_ALIASES.DOKUMENTASI.TanggalUpload, kgtNowTimestamp_());
        sheet.appendRow(newRow);
        kgtAppendLog_(ss, userContext, 'CREATE_DOKUMENTASI', 'Tambah dokumentasi ' + savedId + ' (' + payload.JudulFoto + ') untuk ' + payload.IDKegiatan);
      }
    });

    var detail = kgtGetKegiatanDetail(payload.IDKegiatan);
    return {
      success: true,
      idDokumentasi: savedId,
      data: detail.success ? detail.data : null
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Menghapus item Dokumentasi dari worksheet Dokumentasi.
 * @param {string} idDokumentasi
 * @param {Object=} userContext
 * @return {Object}
 */
function kgtDeleteDokumentasi(idDokumentasi, userContext) {
  try {
    if (!idDokumentasi) throw new Error('IDDokumentasi wajib diisi.');

    var idKegiatan = '';

    kgtWithLock_(function () {
      var ss = kgtOpenSpreadsheet();
      var sheet = kgtGetSheet_(ss, KGT_SHEETS.DOKUMENTASI);
      var res = kgtReadRecords_(sheet, KGT_FIELD_ALIASES.DOKUMENTASI);

      var target = null;
      for (var i = 0; i < res.items.length; i++) {
        if (res.items[i].IDDokumentasi === idDokumentasi) {
          target = res.items[i];
          break;
        }
      }
      if (!target) throw new Error('Dokumentasi "' + idDokumentasi + '" tidak ditemukan.');

      idKegiatan = target.IDKegiatan;
      sheet.deleteRow(target._rowIndex);
      kgtAppendLog_(ss, userContext, 'DELETE_DOKUMENTASI', 'Hapus dokumentasi ' + idDokumentasi + ' (' + target.JudulFoto + ')');
    });

    var detail = kgtGetKegiatanDetail(idKegiatan);
    return {
      success: true,
      data: detail.success ? detail.data : null
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Mengunggah file (poster/foto/PDF laporan) langsung ke folder Drive KGT_DRIVE_FOLDER_ID.
 * @param {string} base64Data Data file dalam base64 (tanpa prefix data:...;base64,)
 * @param {string} fileName
 * @param {string} mimeType
 * @return {Object}
 */
function kgtUploadFileToDrive(base64Data, fileName, mimeType) {
  try {
    if (!base64Data || !fileName) {
      throw new Error('Data file tidak lengkap.');
    }
    var fileId = kgtWithLock_(function () {
      var folder = kgtOpenDriveFolder();
      var bytes = Utilities.base64Decode(base64Data);
      var blob = Utilities.newBlob(bytes, mimeType || 'application/octet-stream', fileName);
      var file = folder.createFile(blob);
      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareErr) {
        Logger.log('setSharing skipped: ' + shareErr.message);
      }
      return file.getId();
    });
    return {
      success: true,
      fileId: fileId,
      url: 'https://drive.google.com/file/d/' + fileId + '/view',
      thumbnailUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w800'
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Menambahkan catatan audit ke worksheet LogAktivitas.
 * Dipanggil dari operasi tulis yang sudah berada di dalam script lock.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Object=} userContext
 * @param {string} action
 * @param {string} detail
 */
function kgtAppendLog_(ss, userContext, action, detail) {
  var sheet = kgtGetSheet_(ss, KGT_SHEETS.LOG);
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var headerMap = kgtBuildHeaderMap_(headers);
  var row = new Array(headers.length);
  for (var i = 0; i < row.length; i++) row[i] = '';

  var user = userContext || {};
  var activeEmail = '';
  try {
    activeEmail = Session.getActiveUser().getEmail() || '';
  } catch (e) {}

  kgtSetCell_(row, headerMap, ['IDLog'], 'LOG-' + Utilities.getUuid());
  kgtSetCell_(row, headerMap, ['Waktu'], kgtNowTimestamp_());
  kgtSetCell_(row, headerMap, ['UserID'], user.userId || 'USR001');
  kgtSetCell_(row, headerMap, ['Username'], user.username || activeEmail || 'Admin / Kaprodi');
  kgtSetCell_(row, headerMap, ['Role'], user.role || 'Kaprodi');
  kgtSetCell_(row, headerMap, ['Modul'], 'Kegiatan');
  kgtSetCell_(row, headerMap, ['Aksi'], action);
  kgtSetCell_(row, headerMap, ['Detail'], detail);
  sheet.appendRow(row);
}
