/**
 * ============================================================
 * MODUL LAYANAN AKADEMIK - KELOMPOK 2 (SIM-PRODI)
 * Database: DB_PRODI_SI (Google Spreadsheet)
 * Sheet: JenisLayanan, Pengajuan, Mahasiswa, Users, Dosen, Konsultasi (opsional)
 * ============================================================
 */

const LAYANAN_CONFIG = {
  SHEET_JENIS: 'JenisLayanan',
  SHEET_PENGAJUAN: 'Pengajuan',
  SHEET_MAHASISWA: 'Mahasiswa',
  SHEET_USERS: 'Users',
  SHEET_DOSEN: 'Dosen',
  SHEET_KONSULTASI: 'Konsultasi',
  DEFAULT_SPREADSHEET_ID: '1MZoospM7B_SAhC6Tgpm6i1hjyjjqpoUf1R1SAG5fF0o',
  DRIVE_FOLDER_LAMPIRAN: '1rqgYc5o9qgt44LyZ4vLTn4sDo4MFYfYv',
  DRIVE_FOLDER_HASIL: '15yroSqJwl46QNuXw-B7ynaMlaJYDBgR4'
};

const SESSION_TTL = 21600; // 6 jam

function doGet(e) {
  return HtmlService.createTemplateFromFile('Layanan')
    .evaluate()
    .setTitle('Layanan Akademik - SIM-PRODI AMIK Taruna')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDbSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty('SPREADSHEET_ID') || LAYANAN_CONFIG.DEFAULT_SPREADSHEET_ID;
  return SpreadsheetApp.openById(ssId);
}

function createSession_(user) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('session_' + token, JSON.stringify(user), SESSION_TTL);
  return token;
}

function getSessionUser_(token) {
  if (!token || typeof token !== 'string') {
    throw new Error('Silakan login terlebih dahulu.');
  }
  const saved = CacheService.getScriptCache().get('session_' + token);
  if (!saved) {
    throw new Error('Sesi login berakhir. Silakan login kembali.');
  }
  return JSON.parse(saved);
}

function logoutUser(token) {
  if (token && typeof token === 'string') {
    CacheService.getScriptCache().remove('session_' + token);
  }
  return { ok: true };
}

function assertRole_(sessionUser, allowedRoles) {
  if (!sessionUser || !sessionUser.role || !allowedRoles.includes(sessionUser.role)) {
    throw new Error('Akses ditolak: Anda tidak memiliki hak akses untuk aksi ini.');
  }
}

function isNimExists_(ss, nim) {
  const sheet = ss.getSheetByName(LAYANAN_CONFIG.SHEET_MAHASISWA);
  if (!sheet) return false;
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return false;
  const headers = data[0].map(h => String(h).trim());
  const idxNim = headers.indexOf('NIM');
  const col = idxNim >= 0 ? idxNim : 0;
  return data.slice(1).some(r => String(r[col] || '').trim() === String(nim).trim());
}

function verifyMahasiswaAuth_(ss, nim, password) {
  const cleanNim = String(nim || '').trim();
  const cleanPass = String(password || '');
  if (!cleanNim || !cleanPass) {
    throw new Error('NIM dan Password akun wajib diisi.');
  }

  const sheet = ss.getSheetByName(LAYANAN_CONFIG.SHEET_USERS);
  if (!sheet) throw new Error('Worksheet Users tidak ditemukan.');

  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) throw new Error('Data Users kosong.');

  const headers = rows[0].map(h => String(h).trim());
  const idxNama = headers.indexOf('Nama');
  const idxPass = headers.indexOf('Password');
  const idxRole = headers.indexOf('Role');
  const idxRef = headers.indexOf('RefID');
  const idxStatus = headers.indexOf('Status');

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const role = idxRole >= 0 ? String(r[idxRole] || '').trim() : '';
    const refId = idxRef >= 0 ? String(r[idxRef] || '').trim() : '';
    const passDb = idxPass >= 0 ? String(r[idxPass] || '') : '';
    const status = idxStatus >= 0 ? String(r[idxStatus] || 'Aktif').trim() : 'Aktif';

    if (role.toLowerCase() === 'mahasiswa' && refId === cleanNim) {
      if (status.toLowerCase() !== 'aktif') {
        throw new Error('Akun mahasiswa tidak aktif.');
      }
      if (cleanPass !== passDb) {
        throw new Error('Password untuk NIM tersebut salah.');
      }
      return {
        role: 'Mahasiswa',
        nim: cleanNim,
        name: idxNama >= 0 ? String(r[idxNama] || '').trim() : cleanNim
      };
    }
  }

  throw new Error('NIM atau Password akun tidak sesuai.');
}

function lookupMahasiswaByNim(nim) {
  const cleanNim = String(nim || '').trim();
  if (!cleanNim) return { found: false, nama: '', message: '' };

  const ss = getDbSpreadsheet_();
  const sheet = ss.getSheetByName(LAYANAN_CONFIG.SHEET_MAHASISWA);
  if (!sheet) return { found: false, nama: '', message: 'NIM tidak terdaftar' };

  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return { found: false, nama: '', message: 'NIM tidak terdaftar' };

  const headers = rows[0].map(h => String(h).trim());
  const idxNim = headers.indexOf('NIM');
  const idxNama = headers.indexOf('Nama');
  const idxStatus = headers.indexOf('Status');

  for (let i = 1; i < rows.length; i++) {
    const rNim = String(rows[i][idxNim >= 0 ? idxNim : 0] || '').trim();
    if (rNim === cleanNim) {
      const status = idxStatus >= 0 ? String(rows[i][idxStatus] || 'Aktif').trim() : 'Aktif';
      if (status.toLowerCase() !== 'aktif') {
        return { found: false, nama: '', message: 'NIM tidak terdaftar' };
      }
      return {
        found: true,
        nim: rNim,
        nama: idxNama >= 0 ? String(rows[i][idxNama] || '').trim() : ''
      };
    }
  }
  return { found: false, nama: '', message: 'NIM tidak terdaftar' };
}

function loginUser(credentials) {
  const userIdInput = String((credentials && credentials.username) || '').trim();
  const password = String((credentials && credentials.password) || '');
  const expectedRole = String((credentials && credentials.expectedRole) || '').trim();

  if (!userIdInput || !password) {
    throw new Error('UserID dan password wajib diisi.');
  }

  const ss = getDbSpreadsheet_();
  const sheet = ss.getSheetByName(LAYANAN_CONFIG.SHEET_USERS);
  if (!sheet) throw new Error('Worksheet Users tidak ditemukan.');

  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) throw new Error('Data Users kosong.');

  const headers = rows[0].map(h => String(h).trim());
  const idxId = headers.indexOf('UserID');
  const idxNama = headers.indexOf('Nama');
  const idxEmail = headers.indexOf('Email');
  const idxPass = headers.indexOf('Password');
  const idxRole = headers.indexOf('Role');
  const idxRef = headers.indexOf('RefID');
  const idxStatus = headers.indexOf('Status');

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const userId = idxId >= 0 ? String(r[idxId] || '').trim() : '';
    const email = idxEmail >= 0 ? String(r[idxEmail] || '').trim() : '';
    const pass = idxPass >= 0 ? String(r[idxPass] || '') : '';
    const role = idxRole >= 0 ? String(r[idxRole] || '').trim() : 'Mahasiswa';
    const refId = idxRef >= 0 ? String(r[idxRef] || '').trim() : '';
    const status = idxStatus >= 0 ? String(r[idxStatus] || 'Aktif').trim() : 'Aktif';
    const nama = idxNama >= 0 ? String(r[idxNama] || '').trim() : userId;

    if (!userId || userIdInput.toLowerCase() !== userId.toLowerCase()) continue;
    if (status.toLowerCase() !== 'aktif') throw new Error('Akun tidak aktif.');
    if (password !== pass) throw new Error('Password salah.');

    if (expectedRole === 'Staff' && !['Admin', 'Kaprodi', 'Dosen'].includes(role)) {
      throw new Error('Akun ini bukan Admin, Kaprodi, atau Dosen.');
    }
    if (expectedRole && expectedRole !== 'Staff' && role.toLowerCase() !== expectedRole.toLowerCase()) {
      throw new Error('Role akun tidak sesuai dengan pilihan login.');
    }

    const user = {
      userId: userId,
      email: email,
      name: nama,
      role: role,
      nim: role === 'Mahasiswa' ? refId : ''
    };

    const token = createSession_(user);
    return { ok: true, token: token, user: user };
  }

  throw new Error('UserID atau password salah.');
}

function getJenisLayanan(authArg) {
  const ss = getDbSpreadsheet_();
  if (typeof authArg === 'string' && authArg.trim()) {
    const sessionUser = getSessionUser_(authArg.trim());
    assertRole_(sessionUser, ['Admin', 'Kaprodi', 'Dosen', 'Mahasiswa']);
  } else if (authArg && authArg.nim && authArg.password) {
    verifyMahasiswaAuth_(ss, authArg.nim, authArg.password);
  }

  const sheet = ss.getSheetByName(LAYANAN_CONFIG.SHEET_JENIS);
  if (!sheet) throw new Error('Worksheet JenisLayanan tidak ditemukan.');

  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const headers = values[0].map(h => String(h).trim());
  const idxStatus = headers.indexOf('Status');

  return values.slice(1)
    .filter(r => r[0] && String(idxStatus >= 0 ? r[idxStatus] : 'Aktif').trim().toLowerCase() === 'aktif')
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });
}

function getDaftarDosen() {
  const ss = getDbSpreadsheet_();
  const sheetDosen = ss.getSheetByName(LAYANAN_CONFIG.SHEET_DOSEN);

  if (sheetDosen) {
    const rows = sheetDosen.getDataRange().getValues();
    if (rows.length > 1) {
      const headers = rows[0].map(h => String(h).trim().toLowerCase());
      const idxId = headers.indexOf('iddosen');
      const idxNama = headers.findIndex(h => ['namadosen', 'nama', 'namalengkap'].includes(h));
      const idxBidang = headers.indexOf('bidangkeahlian');
      const idxStatus = headers.indexOf('status');

      const hasil = rows.slice(1)
        .filter(r => {
          const nama = idxNama >= 0 ? String(r[idxNama] || '').trim() : '';
          if (!nama) return false;
          const status = idxStatus >= 0 ? String(r[idxStatus] || 'Aktif').trim() : 'Aktif';
          return !status || ['aktif', 'active'].includes(status.toLowerCase());
        })
        .map(r => ({
          idDosen: idxId >= 0 ? String(r[idxId] || '').trim() : '',
          nama: idxNama >= 0 ? String(r[idxNama] || '').trim() : '',
          role: idxBidang >= 0 && r[idxBidang] ? String(r[idxBidang]).trim() : 'Dosen'
        }));

      if (hasil.length) return hasil;
    }
  }

  const sheetUsers = ss.getSheetByName(LAYANAN_CONFIG.SHEET_USERS);
  if (!sheetUsers) return [];

  const uRows = sheetUsers.getDataRange().getValues();
  if (uRows.length <= 1) return [];

  const uHeaders = uRows[0].map(h => String(h).trim().toLowerCase());
  const idxUId = uHeaders.indexOf('userid');
  const idxUNama = uHeaders.indexOf('nama');
  const idxURole = uHeaders.indexOf('role');
  const idxUStatus = uHeaders.indexOf('status');

  return uRows.slice(1)
    .filter(r => {
      const role = idxURole >= 0 ? String(r[idxURole] || '').trim().toLowerCase() : '';
      const status = idxUStatus >= 0 ? String(r[idxUStatus] || 'Aktif').trim().toLowerCase() : 'aktif';
      return (role.includes('dosen') || role.includes('kaprodi')) && (!status || status === 'aktif');
    })
    .map(r => ({
      idDosen: idxUId >= 0 ? String(r[idxUId] || '').trim() : '',
      nama: idxUNama >= 0 ? String(r[idxUNama] || '').trim() : '',
      role: idxURole >= 0 ? String(r[idxURole] || '').trim() : 'Dosen'
    }));
}

function createKonsultasi(authArg, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getDbSpreadsheet_();
    let nim = '';

    if (typeof authArg === 'string' && authArg.trim()) {
      const sessionUser = getSessionUser_(authArg.trim());
      assertRole_(sessionUser, ['Mahasiswa']);
      nim = String(sessionUser.nim || (payload && payload.NIM) || '').trim();
    } else {
      const mhs = verifyMahasiswaAuth_(
        ss,
        (payload && payload.NIM) || (authArg && authArg.nim),
        (payload && payload.Password) || (authArg && authArg.password)
      );
      nim = mhs.nim;
    }

    if (!nim) throw new Error('NIM wajib diisi.');
    if (!isNimExists_(ss, nim)) {
      throw new Error('NIM tidak terdaftar di worksheet Mahasiswa.');
    }

    const dosenNama = String((payload && payload.DosenNama) || '').trim();
    const topik = String((payload && payload.Topik) || '').trim();
    const tanggalUsulan = String((payload && payload.TanggalUsulan) || '').trim();
    const jamUsulan = String((payload && payload.JamUsulan) || '').trim();
    const catatan = String((payload && payload.Catatan) || '').trim();

    if (!dosenNama || !topik || !tanggalUsulan) {
      throw new Error('Dosen tujuan, topik konsultasi, dan tanggal usulan wajib diisi.');
    }

    let lampiranUrl = '';
    if (payload && payload.lampiranBase64 && payload.lampiranName) {
      lampiranUrl = saveBase64ToDrive_(
        LAYANAN_CONFIG.DRIVE_FOLDER_LAMPIRAN,
        payload.lampiranName,
        payload.lampiranMime,
        payload.lampiranBase64
      );
    }

    const now = new Date();
    const tz = Session.getScriptTimeZone();
    const tanggal = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const randSuffix = Math.random().toString(36).substring(2, 5).toUpperCase();
    const idKonsul = 'KSL-' + Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss') + '-' + randSuffix;

    const ringkasan = `[KONSULTASI] Dosen: ${dosenNama} | Topik: ${topik} | Jadwal: ${tanggalUsulan} ${jamUsulan}`.trim() +
      (catatan ? ` | Catatan: ${catatan}` : '');

    const sheetKonsul = ss.getSheetByName(LAYANAN_CONFIG.SHEET_KONSULTASI);
    if (sheetKonsul) {
      sheetKonsul.appendRow([
        idKonsul,
        tanggal,
        nim,
        dosenNama,
        topik,
        tanggalUsulan,
        jamUsulan,
        catatan,
        lampiranUrl,
        'Menunggu Konfirmasi',
        ''
      ]);
    } else {
      const sheetPengajuan = ss.getSheetByName(LAYANAN_CONFIG.SHEET_PENGAJUAN);
      if (!sheetPengajuan) throw new Error('Worksheet Pengajuan tidak ditemukan.');
      sheetPengajuan.appendRow([
        idKonsul,
        tanggal,
        nim,
        payload.IDLayanan || 'KONSULTASI',
        ringkasan,
        lampiranUrl,
        'Menunggu Verifikasi',
        '',
        '',
        '',
        ''
      ]);
    }

    return { ok: true, IDKonsultasi: idKonsul, Status: 'Menunggu Verifikasi' };
  } finally {
    lock.releaseLock();
  }
}

function getRiwayatPengajuan(authArg) {
  const ss = getDbSpreadsheet_();
  let filterNim = '';
  let isStaff = false;

  if (typeof authArg === 'string' && authArg.trim()) {
    const sessionUser = getSessionUser_(authArg.trim());
    assertRole_(sessionUser, ['Admin', 'Kaprodi', 'Dosen', 'Mahasiswa']);
    if (sessionUser.role === 'Mahasiswa') {
      filterNim = String(sessionUser.nim || '').trim();
    } else {
      isStaff = true;
    }
  } else if (authArg && authArg.nim && authArg.password) {
    const mhs = verifyMahasiswaAuth_(ss, authArg.nim, authArg.password);
    filterNim = mhs.nim;
  } else {
    throw new Error('Silakan verifikasi NIM dan Password akun terlebih dahulu.');
  }

  const sheetPengajuan = ss.getSheetByName(LAYANAN_CONFIG.SHEET_PENGAJUAN);
  const sheetJenis = ss.getSheetByName(LAYANAN_CONFIG.SHEET_JENIS);
  if (!sheetPengajuan) throw new Error('Worksheet Pengajuan tidak ditemukan.');

  const jenisMap = {};
  if (sheetJenis) {
    const jValues = sheetJenis.getDataRange().getValues();
    if (jValues.length > 1) {
      const jHeaders = jValues[0].map(h => String(h).trim());
      const idxId = jHeaders.indexOf('IDLayanan');
      const idxNama = jHeaders.indexOf('NamaLayanan');
      jValues.slice(1).forEach(r => {
        const id = r[idxId >= 0 ? idxId : 0];
        if (id) jenisMap[String(id)] = r[idxNama >= 0 ? idxNama : 1];
      });
    }
  }

  const values = sheetPengajuan.getDataRange().getValues();
  if (values.length <= 1) return [];

  const headers = values[0].map(h => String(h).trim());
  const tz = Session.getScriptTimeZone();

  let list = values.slice(1)
    .filter(r => r[0])
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => {
        const val = r[i];
        obj[h] = val instanceof Date ? Utilities.formatDate(val, tz, 'yyyy-MM-dd') : val;
      });
      obj.NamaLayanan = jenisMap[String(obj.IDLayanan)] || obj.IDLayanan;
      obj.Lampiran = String(obj.Lampiran || '').trim();
      obj.DokumenHasil = String(obj.DokumenHasil || '').trim();
      return obj;
    });

  if (!isStaff) {
    if (!filterNim) return [];
    list = list.filter(item => String(item.NIM).trim() === filterNim);
  }

  return list.reverse();
}

function createPengajuan(authArg, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getDbSpreadsheet_();
    let nim = '';

    if (typeof authArg === 'string' && authArg.trim()) {
      const sessionUser = getSessionUser_(authArg.trim());
      assertRole_(sessionUser, ['Mahasiswa']);
      nim = String(sessionUser.nim || (payload && payload.NIM) || '').trim();
    } else {
      const mhs = verifyMahasiswaAuth_(
        ss,
        (payload && payload.NIM) || (authArg && authArg.nim),
        (payload && payload.Password) || (authArg && authArg.password)
      );
      nim = mhs.nim;
    }

    if (!nim) throw new Error('NIM wajib diisi.');
    if (!isNimExists_(ss, nim)) {
      throw new Error('NIM tidak terdaftar di worksheet Mahasiswa.');
    }

    const jenisList = getJenisLayanan(authArg);
    const validJenis = jenisList.some(j => String(j.IDLayanan) === String(payload && payload.IDLayanan));
    if (!validJenis) throw new Error('Jenis layanan tidak valid.');

    const sheet = ss.getSheetByName(LAYANAN_CONFIG.SHEET_PENGAJUAN);
    const now = new Date();
    const tz = Session.getScriptTimeZone();
    const tanggal = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const randSuffix = Math.random().toString(36).substring(2, 5).toUpperCase();
    const idPengajuan = 'PGJ-' + Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss') + '-' + randSuffix;

    let lampiranUrl = (payload && payload.Lampiran) || '';
    if (payload && payload.lampiranBase64 && payload.lampiranName) {
      lampiranUrl = saveBase64ToDrive_(
        LAYANAN_CONFIG.DRIVE_FOLDER_LAMPIRAN,
        payload.lampiranName,
        payload.lampiranMime,
        payload.lampiranBase64
      );
    }

    sheet.appendRow([
      idPengajuan,
      tanggal,
      nim,
      payload.IDLayanan,
      payload.Keperluan || '',
      lampiranUrl,
      'Menunggu Verifikasi',
      '',
      '',
      '',
      ''
    ]);

    return { ok: true, IDPengajuan: idPengajuan, Status: 'Menunggu Verifikasi' };
  } finally {
    lock.releaseLock();
  }
}

function resubmitPengajuan(authArg, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getDbSpreadsheet_();
    let nim = '';

    if (typeof authArg === 'string' && authArg.trim()) {
      const sessionUser = getSessionUser_(authArg.trim());
      assertRole_(sessionUser, ['Mahasiswa']);
      nim = String(sessionUser.nim || '').trim();
    } else {
      const mhs = verifyMahasiswaAuth_(ss, authArg && authArg.nim, authArg && authArg.password);
      nim = mhs.nim;
    }

    const sheet = ss.getSheetByName(LAYANAN_CONFIG.SHEET_PENGAJUAN);
    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h).trim());

    const idxId = headers.indexOf('IDPengajuan');
    const idxNim = headers.indexOf('NIM');
    const idxKeperluan = headers.indexOf('Keperluan');
    const idxLampiran = headers.indexOf('Lampiran');
    const idxStatus = headers.indexOf('Status');
    const idxTgl = headers.indexOf('TanggalPengajuan');

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idxId]) === String(payload.IDPengajuan)) {
        if (String(data[i][idxNim]).trim() !== nim) {
          throw new Error('Anda hanya dapat merevisi pengajuan milik sendiri.');
        }
        if (String(data[i][idxStatus]) !== 'Revisi') {
          throw new Error('Hanya pengajuan berstatus Revisi yang dapat diajukan kembali.');
        }

        const rowNum = i + 1;
        let lampiranUrl = data[i][idxLampiran];
        if (payload.lampiranBase64 && payload.lampiranName) {
          lampiranUrl = saveBase64ToDrive_(
            LAYANAN_CONFIG.DRIVE_FOLDER_LAMPIRAN,
            payload.lampiranName,
            payload.lampiranMime,
            payload.lampiranBase64
          );
        } else if (payload.Lampiran) {
          lampiranUrl = payload.Lampiran;
        }

        const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
        sheet.getRange(rowNum, idxTgl + 1).setValue(today);
        sheet.getRange(rowNum, idxKeperluan + 1).setValue(payload.Keperluan || data[i][idxKeperluan]);
        sheet.getRange(rowNum, idxLampiran + 1).setValue(lampiranUrl);
        sheet.getRange(rowNum, idxStatus + 1).setValue('Menunggu Verifikasi');

        return { ok: true, IDPengajuan: payload.IDPengajuan, Status: 'Menunggu Verifikasi' };
      }
    }
    throw new Error('IDPengajuan tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

function verifyPengajuan(token, payload) {
  const sessionUser = getSessionUser_(token);
  assertRole_(sessionUser, ['Kaprodi', 'Admin']);

  const allowedStatus = ['Revisi', 'Ditolak', 'Disetujui'];
  if (!allowedStatus.includes(payload.Status)) {
    throw new Error('Status verifikasi tidak valid.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getDbSpreadsheet_();
    const sheet = ss.getSheetByName(LAYANAN_CONFIG.SHEET_PENGAJUAN);
    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h).trim());

    const idxId = headers.indexOf('IDPengajuan');
    const idxStatus = headers.indexOf('Status');
    const idxCatatan = headers.indexOf('Catatan');
    const idxVerifikator = headers.indexOf('Verifikator');
    const idxTglVerif = headers.indexOf('TanggalVerifikasi');

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idxId]) === String(payload.IDPengajuan)) {
        const rowNum = i + 1;
        const tglVerif = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

        sheet.getRange(rowNum, idxStatus + 1).setValue(payload.Status);
        sheet.getRange(rowNum, idxCatatan + 1).setValue(payload.Catatan || '');
        sheet.getRange(rowNum, idxVerifikator + 1).setValue(sessionUser.name || sessionUser.role);
        sheet.getRange(rowNum, idxTglVerif + 1).setValue(tglVerif);

        return { ok: true, IDPengajuan: payload.IDPengajuan, Status: payload.Status };
      }
    }
    throw new Error('IDPengajuan tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

function saveBase64ToDrive_(folderId, fileName, mimeType, base64Data) {
  if (!folderId) {
    throw new Error('Folder ID Google Drive belum diisi di LAYANAN_CONFIG.');
  }
  const folder = DriveApp.getFolderById(folderId);
  const bytes = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', fileName || 'dokumen.jpg');
  const file = folder.createFile(blob);
  return file.getUrl();
}