function toPengumumanDto_(row) {
  return {
    idPengumuman: String(getField_(row, 'IDPengumuman', '')),
    judul: String(getField_(row, 'Judul', '')),
    kategori: String(getField_(row, 'Kategori', 'Umum')),
    isi: String(getField_(row, 'Isi', '')),
    targetRole: String(getField_(row, 'TargetRole', 'Semua')),
    prioritas: String(getField_(row, 'Prioritas', 'Normal')),
    tanggalMulai: String(getField_(row, 'TanggalMulai', '')).substring(0, 10),
    tanggalSelesai: String(getField_(row, 'TanggalSelesai', '')).substring(0, 10),
    lampiran: String(getField_(row, 'Lampiran', '')),
    status: String(getField_(row, 'Status', 'Aktif')),
    createdBy: String(getField_(row, 'CreatedBy', '')),
    createdAt: String(getField_(row, 'CreatedAt', '')),
    updatedAt: String(getField_(row, 'UpdatedAt', ''))
  };
}

function isPengumumanInWindow_(item, todayIso) {
  if (item.status.toLowerCase() !== 'aktif') return false;
  if (item.tanggalMulai && todayIso < item.tanggalMulai) return false;
  if (item.tanggalSelesai && todayIso > item.tanggalSelesai) return false;
  return true;
}

function sortPengumumanDesc_(list) {
  var weight = { mendesak: 3, penting: 2, normal: 1 };
  return list.sort(function (a, b) {
    var wa = weight[a.prioritas.toLowerCase()] || 1;
    var wb = weight[b.prioritas.toLowerCase()] || 1;
    if (wb !== wa) return wb - wa;
    return String(b.createdAt || b.tanggalMulai).localeCompare(String(a.createdAt || a.tanggalMulai));
  });
}

function getActivePublicPengumuman_(limit) {
  var today = todayDate_();
  var list = readSheetObjectsSafe_(CONFIG.SHEETS.PENGUMUMAN)
    .map(toPengumumanDto_)
    .filter(function (p) {
      return p.targetRole === 'Semua' && isPengumumanInWindow_(p, today);
    });
  sortPengumumanDesc_(list);
  return limit ? list.slice(0, limit) : list;
}

function listPengumuman(token, filters) {
  try {
    var session = requireAuth_(token, []);
    var today = todayDate_();
    var isManager = session.role === CONFIG.ROLES.ADMIN || session.role === CONFIG.ROLES.KAPRODI;
    var search = String(filters && filters.search || '').trim().toLowerCase();
    var kategori = String(filters && filters.kategori || '').trim();
    var statusFilter = String(filters && filters.status || '').trim();

    var list = readSheetObjectsSafe_(CONFIG.SHEETS.PENGUMUMAN).map(toPengumumanDto_);

    list = list.filter(function (p) {
      if (!isManager) {
        if (!isPengumumanInWindow_(p, today)) return false;
        if (p.targetRole !== 'Semua' && p.targetRole !== session.role) return false;
      } else if (statusFilter && p.status !== statusFilter) {
        return false;
      }
      if (kategori && p.kategori !== kategori) return false;
      if (search) {
        var hay = (p.judul + ' ' + p.isi + ' ' + p.kategori).toLowerCase();
        if (hay.indexOf(search) === -1) return false;
      }
      return true;
    });

    sortPengumumanDesc_(list);
    return { ok: true, data: list };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function createPengumuman(token, payload) {
  try {
    var session = requireAuth_(token, [CONFIG.ROLES.ADMIN, CONFIG.ROLES.KAPRODI]);
    var judul = String(payload && payload.judul || '').trim();
    var kategori = String(payload && payload.kategori || 'Umum').trim();
    var isi = String(payload && payload.isi || '').trim();
    var targetRole = String(payload && payload.targetRole || 'Semua').trim();
    var prioritas = String(payload && payload.prioritas || 'Normal').trim();
    var tanggalMulai = String(payload && payload.tanggalMulai || todayDate_()).trim().substring(0, 10);
    var tanggalSelesai = String(payload && payload.tanggalSelesai || '').trim().substring(0, 10);
    var status = String(payload && payload.status || 'Aktif').trim();
    var lampiran = normalizeSafeUrl_(payload && payload.lampiran);

    if (judul.length < 4) return { ok: false, message: 'Judul pengumuman minimal 4 karakter.' };
    if (isi.length < 8) return { ok: false, message: 'Isi pengumuman minimal 8 karakter.' };
    if (['Semua', 'Mahasiswa', 'Dosen'].indexOf(targetRole) === -1) targetRole = 'Semua';
    if (['Normal', 'Penting', 'Mendesak'].indexOf(prioritas) === -1) prioritas = 'Normal';
    if (['Aktif', 'Arsip'].indexOf(status) === -1) status = 'Aktif';
    if (tanggalSelesai && tanggalMulai && tanggalSelesai < tanggalMulai) {
      return { ok: false, message: 'Tanggal selesai tidak boleh sebelum tanggal mulai.' };
    }

    return withLock_(function () {
      var id = generateId_('PGM');
      var ts = nowTimestamp_();
      appendObject_(CONFIG.SHEETS.PENGUMUMAN, {
        IDPengumuman: id,
        Judul: judul,
        Kategori: kategori,
        Isi: isi,
        TargetRole: targetRole,
        Prioritas: prioritas,
        TanggalMulai: tanggalMulai,
        TanggalSelesai: tanggalSelesai,
        Lampiran: lampiran,
        Status: status,
        CreatedBy: session.userId,
        CreatedAt: ts,
        UpdatedAt: ts
      });
      logAktivitas_(session, 'Pengumuman', 'CREATE', 'Tambah pengumuman: ' + judul);
      return { ok: true, message: 'Pengumuman berhasil dipublikasikan.', idPengumuman: id };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function updatePengumuman(token, payload) {
  try {
    var session = requireAuth_(token, [CONFIG.ROLES.ADMIN, CONFIG.ROLES.KAPRODI]);
    var id = String(payload && payload.idPengumuman || '').trim();
    var judul = String(payload && payload.judul || '').trim();
    var kategori = String(payload && payload.kategori || 'Umum').trim();
    var isi = String(payload && payload.isi || '').trim();
    var targetRole = String(payload && payload.targetRole || 'Semua').trim();
    var prioritas = String(payload && payload.prioritas || 'Normal').trim();
    var tanggalMulai = String(payload && payload.tanggalMulai || '').trim().substring(0, 10);
    var tanggalSelesai = String(payload && payload.tanggalSelesai || '').trim().substring(0, 10);
    var status = String(payload && payload.status || 'Aktif').trim();
    var lampiran = normalizeSafeUrl_(payload && payload.lampiran);

    if (!id) return { ok: false, message: 'IDPengumuman tidak valid.' };
    if (judul.length < 4) return { ok: false, message: 'Judul pengumuman minimal 4 karakter.' };
    if (isi.length < 8) return { ok: false, message: 'Isi pengumuman minimal 8 karakter.' };
    if (['Semua', 'Mahasiswa', 'Dosen'].indexOf(targetRole) === -1) targetRole = 'Semua';
    if (['Normal', 'Penting', 'Mendesak'].indexOf(prioritas) === -1) prioritas = 'Normal';
    if (['Aktif', 'Arsip'].indexOf(status) === -1) status = 'Aktif';
    if (tanggalSelesai && tanggalMulai && tanggalSelesai < tanggalMulai) {
      return { ok: false, message: 'Tanggal selesai tidak boleh sebelum tanggal mulai.' };
    }

    return withLock_(function () {
      var row = findRowByKey_(CONFIG.SHEETS.PENGUMUMAN, 'IDPengumuman', id);
      if (!row) return { ok: false, message: 'Pengumuman tidak ditemukan.' };
      updateObjectByRowIndex_(CONFIG.SHEETS.PENGUMUMAN, row.__rowIndex, {
        Judul: judul,
        Kategori: kategori,
        Isi: isi,
        TargetRole: targetRole,
        Prioritas: prioritas,
        TanggalMulai: tanggalMulai,
        TanggalSelesai: tanggalSelesai,
        Lampiran: lampiran,
        Status: status,
        UpdatedAt: nowTimestamp_()
      });
      logAktivitas_(session, 'Pengumuman', 'UPDATE', 'Ubah pengumuman: ' + judul);
      return { ok: true, message: 'Pengumuman berhasil diperbarui.' };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function deletePengumuman(token, idPengumuman) {
  try {
    var session = requireAuth_(token, [CONFIG.ROLES.ADMIN, CONFIG.ROLES.KAPRODI]);
    var id = String(idPengumuman || '').trim();
    if (!id) return { ok: false, message: 'IDPengumuman wajib diisi.' };

    return withLock_(function () {
      var row = findRowByKey_(CONFIG.SHEETS.PENGUMUMAN, 'IDPengumuman', id);
      if (!row) return { ok: false, message: 'Pengumuman tidak ditemukan.' };
      var judul = String(getField_(row, 'Judul', id));
      deleteRowByIndex_(CONFIG.SHEETS.PENGUMUMAN, row.__rowIndex);
      logAktivitas_(session, 'Pengumuman', 'DELETE', 'Hapus pengumuman: ' + judul);
      return { ok: true, message: 'Pengumuman berhasil dihapus.' };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}
