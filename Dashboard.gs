function readPublicSettingsMap_() {
  var rows = readSheetObjectsSafe_(CONFIG.SHEETS.SETTINGS);
  var map = {};
  rows.forEach(function (r) {
    var key = String(getField_(r, 'SettingKey', '')).trim();
    if (CONFIG.PUBLIC_SETTING_KEYS.indexOf(key) !== -1) {
      map[key] = String(getField_(r, 'SettingValue', ''));
    }
  });
  if (!map.nama_prodi) map.nama_prodi = 'D3 – Sistem Informasi';
  if (!map.nama_kampus) map.nama_kampus = 'AMIK Taruna Probolinggo';
  if (!map.slogan) map.slogan = CONFIG.APP_SLOGAN;
  return map;
}

function countByField_(rows, fieldName, fallbackLabel) {
  var counts = {};
  rows.forEach(function (r) {
    var key = String(getField_(r, fieldName, '') || fallbackLabel || 'Lainnya').trim();
    counts[key] = (counts[key] || 0) + 1;
  });
  var labels = Object.keys(counts).sort();
  return {
    labels: labels,
    values: labels.map(function (k) { return counts[k]; })
  };
}

/**
 * F28: Data portal publik (tanpa data pribadi).
 */
function getPublicPortalData() {
  try {
    var mhs = readSheetObjectsSafe_(CONFIG.SHEETS.MAHASISWA);
    var dosen = readSheetObjectsSafe_(CONFIG.SHEETS.DOSEN);
    var kegiatan = readSheetObjectsSafe_(CONFIG.SHEETS.KEGIATAN);

    return {
      ok: true,
      infoProdi: readPublicSettingsMap_(),
      stats: {
        mahasiswaAktif: mhs.filter(function (r) { return String(getField_(r, 'Status', '')).toLowerCase() === 'aktif'; }).length,
        dosenAktif: dosen.filter(function (r) { return String(getField_(r, 'Status', '')).toLowerCase() === 'aktif'; }).length,
        kegiatanTotal: kegiatan.filter(function (r) { return String(getField_(r, 'Status', '')).toLowerCase() !== 'batal'; }).length
      },
      pengumuman: getActivePublicPengumuman_(6)
    };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

/**
 * F29, F30, F31: Dashboard teragregasi berdasarkan peran & header asli DB_PRODI_SI.
 */
function getDashboardData(token) {
  try {
    var session = requireAuth_(token, []);
    var today = todayDate_();
    var mhs = readSheetObjectsSafe_(CONFIG.SHEETS.MAHASISWA);
    var dosen = readSheetObjectsSafe_(CONFIG.SHEETS.DOSEN);
    var pengajuan = readSheetObjectsSafe_(CONFIG.SHEETS.PENGAJUAN);
    var kegiatan = readSheetObjectsSafe_(CONFIG.SHEETS.KEGIATAN);
    var pengumumanRaw = readSheetObjectsSafe_(CONFIG.SHEETS.PENGUMUMAN).map(toPengumumanDto_);
    var hasDosenPA = hasSheetColumn_(CONFIG.SHEETS.MAHASISWA, ['DosenPA']);

    var jenisMap = {};
    readSheetObjectsSafe_(CONFIG.SHEETS.JENIS_LAYANAN).forEach(function (j) {
      jenisMap[String(getField_(j, 'IDLayanan', '')).trim()] = String(getField_(j, 'NamaLayanan', ''));
    });

    var pengumumanTerbaru = sortPengumumanDesc_(
      pengumumanRaw.filter(function (p) {
        if (!isPengumumanInWindow_(p, today)) return false;
        return session.role === CONFIG.ROLES.ADMIN ||
          session.role === CONFIG.ROLES.KAPRODI ||
          p.targetRole === 'Semua' ||
          p.targetRole === session.role;
      })
    ).slice(0, 5);

    var agendaTerbaru = kegiatan
      .filter(function (k) { return String(getField_(k, 'Status', '')).toLowerCase() !== 'batal'; })
      .map(function (k) {
        return {
          idKegiatan: String(getField_(k, 'IDKegiatan', '')),
          namaKegiatan: String(getField_(k, 'NamaKegiatan', '')),
          kategori: String(getField_(k, 'Kategori', '')),
          tanggal: String(getField_(k, 'Tanggal', '')).substring(0, 10),
          lokasi: String(getField_(k, 'Lokasi', '')),
          status: String(getField_(k, 'Status', ''))
        };
      })
      .sort(function (a, b) { return String(b.tanggal).localeCompare(String(a.tanggal)); })
      .slice(0, 5);

    var response = {
      ok: true,
      user: session,
      infoProdi: readPublicSettingsMap_(),
      hasDosenPAColumn: hasDosenPA,
      pengumumanTerbaru: pengumumanTerbaru,
      agendaTerbaru: agendaTerbaru,
      charts: {},
      stats: {}
    };

    if (session.role === CONFIG.ROLES.ADMIN || session.role === CONFIG.ROLES.KAPRODI) {
      var users = readSheetObjectsSafe_(CONFIG.SHEETS.USERS);
      var mhsAktifRows = mhs.filter(function (r) { return String(getField_(r, 'Status', '')).toLowerCase() === 'aktif'; });

      response.stats = {
        mahasiswaAktif: mhsAktifRows.length,
        mahasiswaTotal: mhs.length,
        dosenAktif: dosen.filter(function (r) { return String(getField_(r, 'Status', '')).toLowerCase() === 'aktif'; }).length,
        pengajuanTotal: pengajuan.length,
        pengajuanMenunggu: pengajuan.filter(function (r) {
          var st = String(getField_(r, 'Status', '')).toLowerCase();
          return st === 'menunggu' || st === 'revisi' || st === 'diproses';
        }).length,
        kegiatanTotal: kegiatan.length,
        usersAktif: users.filter(function (r) { return String(getField_(r, 'Status', '')).toLowerCase() === 'aktif'; }).length,
        pengumumanAktif: pengumumanRaw.filter(function (p) { return isPengumumanInWindow_(p, today); }).length
      };
      response.charts = {
        mahasiswaPerAngkatan: countByField_(mhsAktifRows, 'Angkatan', 'N/A'),
        statusLayanan: countByField_(pengajuan, 'Status', 'Menunggu'),
        kegiatanPerKategori: countByField_(kegiatan, 'Kategori', 'Lainnya')
      };

      if (session.role === CONFIG.ROLES.ADMIN) {
        response.recentLogs = readSheetObjectsSafe_(CONFIG.SHEETS.LOG)
          .slice(-8)
          .reverse()
          .map(function (l) {
            return {
              idLog: String(getField_(l, 'IDLog', '')),
              waktu: String(getField_(l, 'Waktu', '')),
              username: String(getField_(l, 'Username', '')),
              role: String(getField_(l, 'Role', '')),
              modul: String(getField_(l, 'Modul', '')),
              aksi: String(getField_(l, 'Aksi', '')),
              detail: String(getField_(l, 'Detail', ''))
            };
          });
      }
    } else if (session.role === CONFIG.ROLES.DOSEN) {
      var refId = String(session.refId || '').trim().toLowerCase();
      var nama = String(session.nama || '').trim().toLowerCase();
      var bimbingan = hasDosenPA
        ? mhs.filter(function (r) {
            var pa = String(getField_(r, 'DosenPA', '')).trim().toLowerCase();
            return (refId && pa === refId) || (nama && pa === nama);
          })
        : [];

      response.stats = {
        bimbinganCount: bimbingan.length,
        mahasiswaTotalProdi: mhs.length,
        kegiatanMendatang: agendaTerbaru.filter(function (a) { return a.status.toLowerCase() === 'rencana'; }).length,
        pengumumanAktif: pengumumanTerbaru.length
      };
      response.mahasiswaBimbingan = bimbingan.map(function (r) {
        return {
          nim: String(getField_(r, 'NIM', '')),
          nama: String(getFirstField_(r, ['Nama', 'NamaMahasiswa'], '')),
          angkatan: String(getField_(r, 'Angkatan', '')),
          kelas: String(getField_(r, 'Kelas', '-')),
          status: String(getField_(r, 'Status', ''))
        };
      });
      response.charts = {
        kegiatanPerKategori: countByField_(kegiatan, 'Kategori', 'Lainnya')
      };
    } else {
      var myNim = String(session.refId || '').trim().toLowerCase();
      var myPengajuan = myNim ? pengajuan.filter(function (p) {
        return String(getField_(p, 'NIM', '')).trim().toLowerCase() === myNim;
      }) : [];

      var myMapped = myPengajuan.map(function (p) {
        var idL = String(getField_(p, 'IDLayanan', '')).trim();
        return {
          idPengajuan: String(getField_(p, 'IDPengajuan', '')),
          tanggal: String(getField_(p, 'TanggalPengajuan', '')).substring(0, 10),
          layanan: jenisMap[idL] || idL,
          keperluan: String(getField_(p, 'Keperluan', '')),
          status: String(getField_(p, 'Status', '')),
          catatan: String(getField_(p, 'Catatan', ''))
        };
      }).sort(function (a, b) { return String(b.tanggal).localeCompare(String(a.tanggal)); });

      response.stats = {
        pengajuanTotal: myMapped.length,
        pengajuanDiproses: myMapped.filter(function (p) {
          var s = p.status.toLowerCase();
          return s === 'menunggu' || s === 'revisi' || s === 'diproses';
        }).length,
        pengajuanSelesai: myMapped.filter(function (p) {
          var s = p.status.toLowerCase();
          return s === 'disetujui' || s === 'selesai';
        }).length,
        agendaMendatang: kegiatan.filter(function (k) { return String(getField_(k, 'Status', '')).toLowerCase() === 'rencana'; }).length
      };
      response.pengajuanSaya = myMapped;
      response.charts = {
        statusLayananSaya: countByField_(myPengajuan, 'Status', 'Menunggu')
      };
    }

    return response;
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

/**
 * F32: Pratinjau integrasi lintas modul (read-only + RBAC server-side).
 */
function getModulePreview(token, moduleKey, subTab) {
  try {
    var session = requireAuth_(token, []);

    if (moduleKey === 'master-data') {
      if ([CONFIG.ROLES.ADMIN, CONFIG.ROLES.KAPRODI, CONFIG.ROLES.DOSEN].indexOf(session.role) === -1) {
        return { ok: false, message: 'FORBIDDEN: Ringkasan master data tidak tersedia untuk peran Mahasiswa.' };
      }
      if (subTab === 'dosen') {
        var dRows = readSheetObjectsSafe_(CONFIG.SHEETS.DOSEN);
        return {
          ok: true,
          module: 'Master Data Dosen (Kelompok 1)',
          emptyText: 'Tab Dosen belum memiliki data.',
          columns: ['ID Dosen', 'NIDN', 'Nama Dosen', 'Jabatan / Keahlian', 'Status'],
          rows: dRows.slice(0, 50).map(function (r) {
            return [
              String(getField_(r, 'IDDosen', '')),
              String(getField_(r, 'NIDN', '')),
              String(getFirstField_(r, ['Nama', 'NamaDosen'], '')),
              String(getFirstField_(r, ['Jabatan/BidangKeahlian', 'BidangKeahlian', 'Jabatan'], '-')),
              String(getField_(r, 'Status', ''))
            ];
          })
        };
      }

      var mhsRows = readSheetObjectsSafe_(CONFIG.SHEETS.MAHASISWA);
      var note = '';
      if (session.role === CONFIG.ROLES.DOSEN) {
        if (hasSheetColumn_(CONFIG.SHEETS.MAHASISWA, ['DosenPA'])) {
          var ref = String(session.refId || '').trim().toLowerCase();
          var nm = String(session.nama || '').trim().toLowerCase();
          mhsRows = mhsRows.filter(function (r) {
            var pa = String(getField_(r, 'DosenPA', '')).trim().toLowerCase();
            return (ref && pa === ref) || (nm && pa === nm);
          });
        } else {
          note = 'Kolom DosenPA belum tersedia di tab Mahasiswa (Kelompok 1), sehingga menampilkan data umum mahasiswa prodi.';
        }
      }
      return {
        ok: true,
        module: 'Master Data Mahasiswa (Kelompok 1)',
        note: note,
        emptyText: 'Tab Mahasiswa belum memiliki data.',
        columns: ['NIM', 'Nama Mahasiswa', 'Prodi', 'Angkatan', 'Kelas', 'Status'],
        rows: mhsRows.slice(0, 50).map(function (r) {
          return [
            String(getField_(r, 'NIM', '')),
            String(getFirstField_(r, ['Nama', 'NamaMahasiswa'], '')),
            String(getField_(r, 'Prodi', 'D3 SI')),
            String(getField_(r, 'Angkatan', '-')),
            String(getField_(r, 'Kelas', '-')),
            String(getField_(r, 'Status', ''))
          ];
        })
      };
    }

    if (moduleKey === 'layanan') {
      var pgjRows = readSheetObjectsSafe_(CONFIG.SHEETS.PENGAJUAN);
      if (session.role === CONFIG.ROLES.MAHASISWA) {
        var myNim = String(session.refId || '').trim().toLowerCase();
        pgjRows = myNim ? pgjRows.filter(function (r) { return String(getField_(r, 'NIM', '')).trim().toLowerCase() === myNim; }) : [];
      } else if ([CONFIG.ROLES.ADMIN, CONFIG.ROLES.KAPRODI].indexOf(session.role) === -1) {
        return { ok: false, message: 'FORBIDDEN: Data layanan hanya untuk Admin, Kaprodi, atau pemilik pengajuan.' };
      }
      return {
        ok: true,
        module: 'Layanan Akademik (Kelompok 2)',
        emptyText: 'Tab Pengajuan sudah terhubung dan masih menunggu input data dari Kelompok 2.',
        columns: ['ID', 'Tanggal', 'NIM', 'Layanan', 'Keperluan', 'Status'],
        rows: pgjRows.slice(0, 50).map(function (r) {
          return [
            String(getField_(r, 'IDPengajuan', '')),
            String(getField_(r, 'TanggalPengajuan', '')).substring(0, 10),
            String(getField_(r, 'NIM', '')),
            String(getField_(r, 'IDLayanan', '')),
            String(getField_(r, 'Keperluan', '')),
            String(getField_(r, 'Status', ''))
          ];
        })
      };
    }

    if (moduleKey === 'kegiatan') {
      var kgtRows = readSheetObjectsSafe_(CONFIG.SHEETS.KEGIATAN);
      return {
        ok: true,
        module: 'Kegiatan & Dokumentasi (Kelompok 3)',
        emptyText: 'Tab Kegiatan sudah terhubung dan masih menunggu input data dari Kelompok 3.',
        columns: ['ID', 'Nama Kegiatan', 'Kategori', 'Tanggal', 'Lokasi', 'Status'],
        rows: kgtRows.slice(0, 50).map(function (r) {
          return [
            String(getField_(r, 'IDKegiatan', '')),
            String(getField_(r, 'NamaKegiatan', '')),
            String(getField_(r, 'Kategori', '')),
            String(getField_(r, 'Tanggal', '')).substring(0, 10),
            String(getField_(r, 'Lokasi', '')),
            String(getField_(r, 'Status', ''))
          ];
        })
      };
    }

    return { ok: false, message: 'Modul tidak dikenali.' };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function getSettings(token) {
  try {
    requireAuth_(token, [CONFIG.ROLES.ADMIN, CONFIG.ROLES.KAPRODI]);
    var rows = readSheetObjectsSafe_(CONFIG.SHEETS.SETTINGS).map(function (r) {
      return {
        key: String(getField_(r, 'SettingKey', '')),
        value: String(getField_(r, 'SettingValue', '')),
        deskripsi: String(getField_(r, 'Deskripsi', '')),
        updatedBy: String(getField_(r, 'UpdatedBy', '')),
        updatedAt: String(getField_(r, 'UpdatedAt', ''))
      };
    });
    return { ok: true, data: rows };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function saveSettings(token, items) {
  try {
    var session = requireAuth_(token, [CONFIG.ROLES.ADMIN]);
    if (!Array.isArray(items) || items.length === 0) {
      return { ok: false, message: 'Tidak ada pengaturan yang dikirim.' };
    }
    return withLock_(function () {
      var ts = nowTimestamp_();
      items.forEach(function (it) {
        var key = String(it.key || '').trim();
        if (!key || CONFIG.PUBLIC_SETTING_KEYS.indexOf(key) === -1) return;
        var val = String(it.value || '').trim();
        var existing = findRowByKey_(CONFIG.SHEETS.SETTINGS, 'SettingKey', key);
        if (existing) {
          updateObjectByRowIndex_(CONFIG.SHEETS.SETTINGS, existing.__rowIndex, {
            SettingValue: val,
            UpdatedBy: session.userId,
            UpdatedAt: ts
          });
        } else {
          appendObject_(CONFIG.SHEETS.SETTINGS, {
            SettingKey: key,
            SettingValue: val,
            Deskripsi: String(it.deskripsi || key),
            UpdatedBy: session.userId,
            UpdatedAt: ts
          });
        }
      });
      logAktivitas_(session, 'Settings', 'UPDATE', 'Memperbarui informasi program studi');
      return { ok: true, message: 'Pengaturan program studi berhasil disimpan.' };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function getActivityLogs(token, limit) {
  try {
    requireAuth_(token, [CONFIG.ROLES.ADMIN]);
    var maxRows = Math.min(Math.max(parseInt(limit, 10) || 50, 10), 200);
    var rows = readSheetObjectsSafe_(CONFIG.SHEETS.LOG)
      .slice(-maxRows)
      .reverse()
      .map(function (l) {
        return {
          idLog: String(getField_(l, 'IDLog', '')),
          waktu: String(getField_(l, 'Waktu', '')),
          username: String(getField_(l, 'Username', '')),
          role: String(getField_(l, 'Role', '')),
          modul: String(getField_(l, 'Modul', '')),
          aksi: String(getField_(l, 'Aksi', '')),
          detail: String(getField_(l, 'Detail', ''))
        };
      });
    return { ok: true, data: rows };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}
