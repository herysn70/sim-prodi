/**
 * ============================================================================
 * SIM PRODI D3 SISTEM INFORMASI - KELOMPOK 1 (MASTER DATA AKADEMIK)
 * Backend Google Apps Script (Code.gs) untuk Database: DB_PRODI_SI
 * Tab terhubung: Users, Mahasiswa, Dosen (+ LogAktivitas jika tersedia)
 * ============================================================================
 */

const CONFIG = {
  // Kosongkan jika script dibuka langsung dari DB_PRODI_SI (Ekstensi > Apps Script).
  // Isi hanya jika project Apps Script dibuat terpisah (standalone).
  SPREADSHEET_ID: '',
  DOSEN_DOMAIN: '@amiktaruna.ac.id',
  PHOTO_FOLDER_NAME: 'Foto_MasterData_SIMPRODI',
  DEFAULT_PASSWORD: 'Pass123!',
  SHEETS: {
    USERS: 'Users',
    MAHASISWA: 'Mahasiswa',
    DOSEN: 'Dosen',
    LOG: 'LogAktivitas'
  },
  SCHEMA: {
    Users: ['UserID', 'Nama', 'Email', 'Password', 'Role', 'RefID', 'Status'],
    Mahasiswa: [
      'NIM', 'NamaMahasiswa', 'JenisKelamin', 'TempatLahir', 'TanggalLahir',
      'Alamat', 'NoHP', 'Email', 'Angkatan', 'Status', 'DosenPA', 'Foto'
    ],
    Dosen: [
      'IDDosen', 'NIDN', 'NamaDosen', 'Email', 'NoHP', 'BidangKeahlian', 'Status', 'Foto'
    ]
  },
  VALID_STATUS_MHS: ['Aktif', 'Cuti', 'Lulus', 'Nonaktif'],
  VALID_STATUS_UMUM: ['Aktif', 'Nonaktif'],
  VALID_ROLES: ['Admin', 'Kaprodi', 'Dosen', 'Mahasiswa']
};

/**
 * Entry point Web App
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('SIM Prodi SI - Master Data Akademik')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper include file HTML terpisah (jika menggunakan <?= include('Style') ?>)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ============================================================================
 * 1. INISIALISASI & PERBAIKAN HEADER (JALANKAN 1X DI EDITOR APPS SCRIPT)
 * ========================================================================== */

/**
 * Memastikan header Users, Mahasiswa, Dosen lengkap (memperbaiki A1 Users = UserID),
 * menghapus Data Validation yang bisa menghambat appendRow, dan set Plain Text (@).
 */
function initDatabaseK1() {
  const ss = getSpreadsheet_();
  const targetSheets = [CONFIG.SHEETS.USERS, CONFIG.SHEETS.MAHASISWA, CONFIG.SHEETS.DOSEN];

  targetSheets.forEach(function (name) {
    let sheet = ss.getSheetByName(name);
    const expectedHeaders = CONFIG.SCHEMA[name];

    if (!sheet) {
      sheet = ss.insertSheet(name);
    }

    // Pastikan baris header sesuai skema tanpa menghapus data baris 2 ke bawah
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);

    // Hapus Data Validation di seluruh kolom aktif agar penulisan dari script tidak error
    const maxRows = Math.max(sheet.getMaxRows(), 1000);
    sheet.getRange(2, 1, maxRows - 1, expectedHeaders.length)
      .clearDataValidations()
      .setNumberFormat('@');
  });

  return { success: true, message: 'Inisialisasi & perbaikan header Kelompok 1 selesai.' };
}

/* ============================================================================
 * 2. HELPER DATABASE AMAN (ANTI ERROR & LOCK SERVICE)
 * ========================================================================== */

function getSpreadsheet_() {
  if (CONFIG.SPREADSHEET_ID && CONFIG.SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID.trim());
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('Spreadsheet tidak ditemukan. Isi CONFIG.SPREADSHEET_ID atau buka script dari DB_PRODI_SI.');
  }
  return active;
}

function getSheet_(sheetName) {
  const sheet = getSpreadsheet_().getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Tab "' + sheetName + '" tidak ditemukan di spreadsheet.');
  }
  return sheet;
}

/**
 * Membaca seluruh baris sheet menjadi array of objects dengan fallback nama kolom dari SCHEMA
 */
function readSheetObjects_(sheetName) {
  const sheet = getSheet_(sheetName);
  const lastRow = sheet.getLastRow();
  const expectedHeaders = CONFIG.SCHEMA[sheetName] || [];
  const lastCol = Math.max(sheet.getLastColumn(), expectedHeaders.length);

  if (lastRow <= 1 || lastCol === 0) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const rawHeaders = values[0];
  const headers = rawHeaders.map(function (h, idx) {
    const clean = String(h || '').trim();
    if (clean !== '') return clean;
    return expectedHeaders[idx] || ('Col' + (idx + 1));
  });

  const result = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const hasContent = row.some(function (cell) {
      return String(cell || '').trim() !== '';
    });
    if (!hasContent) continue;

    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      obj[headers[c]] = String(row[c] || '').trim();
    }
    result.push(obj);
  }
  return result;
}

/**
 * Menambah 1 baris baru secara aman dengan LockService + Plain Text (@)
 */
function appendRowSafe_(sheetName, dataObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getSheet_(sheetName);
    const headers = CONFIG.SCHEMA[sheetName];

    // Pastikan header baris 1 terisi benar (mengatasi A1 kosong)
    const currentHeader = sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
    if (String(currentHeader[0] || '').trim() === '') {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }

    const rowValues = headers.map(function (col) {
      const val = dataObj[col];
      return (val === undefined || val === null) ? '' : String(val).trim();
    });

    const nextRow = sheet.getLastRow() + 1;
    const targetRange = sheet.getRange(nextRow, 1, 1, rowValues.length);
    targetRange.clearDataValidations();
    targetRange.setNumberFormat('@');
    targetRange.setValues([rowValues]);

    return nextRow;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Memperbarui 1 baris berdasarkan Primary Key (kolom 1)
 */
function updateRowByKey_(sheetName, keyCol, keyVal, patchObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getSheet_(sheetName);
    const headers = CONFIG.SCHEMA[sheetName];
    const keyIdx = headers.indexOf(keyCol);
    if (keyIdx === -1) throw new Error('Kolom kunci tidak valid: ' + keyCol);

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) throw new Error('Data tidak ditemukan.');

    const allValues = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
    const targetKey = String(keyVal).trim().toLowerCase();

    for (let i = 0; i < allValues.length; i++) {
      if (String(allValues[i][keyIdx] || '').trim().toLowerCase() === targetKey) {
        const updatedRow = headers.map(function (col, cIdx) {
          if (Object.prototype.hasOwnProperty.call(patchObj, col) && patchObj[col] !== undefined) {
            return String(patchObj[col] === null ? '' : patchObj[col]).trim();
          }
          return String(allValues[i][cIdx] || '').trim();
        });

        const rowRange = sheet.getRange(i + 2, 1, 1, headers.length);
        rowRange.clearDataValidations();
        rowRange.setNumberFormat('@');
        rowRange.setValues([updatedRow]);
        return true;
      }
    }
    throw new Error('Data dengan ' + keyCol + ' "' + keyVal + '" tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menghapus 1 baris berdasarkan Primary Key
 */
function deleteRowByKey_(sheetName, keyCol, keyVal) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getSheet_(sheetName);
    const headers = CONFIG.SCHEMA[sheetName];
    const keyIdx = headers.indexOf(keyCol);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) throw new Error('Data tidak ditemukan.');

    const keys = sheet.getRange(2, keyIdx + 1, lastRow - 1, 1).getDisplayValues();
    const targetKey = String(keyVal).trim().toLowerCase();

    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim().toLowerCase() === targetKey) {
        sheet.deleteRow(i + 2);
        return true;
      }
    }
    throw new Error('Data dengan ' + keyCol + ' "' + keyVal + '" tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Membuat ID berurutan otomatis (contoh: USR007, DSN003)
 */
function generateNextId_(sheetName, keyCol, prefix, padLength) {
  const rows = readSheetObjects_(sheetName);
  let maxNum = 0;
  const regex = new RegExp('^' + prefix + '(\\d+)$', 'i');

  rows.forEach(function (item) {
    const match = String(item[keyCol] || '').trim().match(regex);
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });

  return prefix + String(maxNum + 1).padStart(padLength, '0');
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || '').trim());
}

function isDosenEmail_(email) {
  return String(email || '').trim().toLowerCase().endsWith(CONFIG.DOSEN_DOMAIN);
}

/**
 * Mencatat log ke tab LogAktivitas secara opsional (aman jika tab tidak ada)
 */
function writeLog_(actor, modul, aksi, detail) {
  try {
    const ss = getSpreadsheet_();
    const logSheet = ss.getSheetByName(CONFIG.SHEETS.LOG);
    if (!logSheet) return;

    const now = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    const logId = 'LOG-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMddHHmmss');
    const row = [
      logId,
      now,
      (actor && actor.UserID) ? actor.UserID : 'SYSTEM',
      (actor && actor.Nama) ? actor.Nama : 'System',
      (actor && actor.Role) ? actor.Role : 'System',
      modul,
      aksi,
      detail
    ];

    const nextRow = logSheet.getLastRow() + 1;
    logSheet.getRange(nextRow, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  } catch (err) {
    // Jangan hentikan proses utama jika logging gagal
  }
}

/* ============================================================================
 * 3. AUTENTIKASI & LOGIN TERPISAH PER ROLE
 * ========================================================================== */

/**
 * Login user dengan pemisahan portal opsional:
 * expectedPortal: 'dosen' (Dosen/Kaprodi), 'mahasiswa' (Mahasiswa), 'admin' (Admin/Kaprodi), atau '' (semua)
 */
function loginUser(email, password, expectedPortal) {
  try {
    const cleanEmail = String(email || '').trim().toLowerCase();
    const cleanPass = String(password || '').trim();
    const portal = String(expectedPortal || '').trim().toLowerCase();

    if (!cleanEmail || !cleanPass) {
      return { success: false, message: 'Email dan password wajib diisi.' };
    }

    const users = readSheetObjects_(CONFIG.SHEETS.USERS);
    const user = users.find(function (u) {
      return u.Email.toLowerCase() === cleanEmail;
    });

    if (!user || user.Password !== cleanPass) {
      return { success: false, message: 'Email atau password salah.' };
    }

    if (user.Status.toLowerCase() !== 'aktif') {
      return { success: false, message: 'Akun Anda berstatus ' + user.Status + '. Hubungi Admin Prodi.' };
    }

    const roleLower = user.Role.toLowerCase();

    // Validasi pemisahan portal & domain khusus dosen
    if (portal === 'dosen' && roleLower !== 'dosen' && roleLower !== 'kaprodi') {
      return { success: false, message: 'Akun ini bukan akun Dosen/Kaprodi.' };
    }
    if (portal === 'mahasiswa' && roleLower !== 'mahasiswa') {
      return { success: false, message: 'Akun ini bukan akun Mahasiswa.' };
    }
    if (portal === 'admin' && roleLower !== 'admin' && roleLower !== 'kaprodi') {
      return { success: false, message: 'Akses khusus Admin atau Kaprodi.' };
    }
    if ((roleLower === 'dosen' || roleLower === 'kaprodi') && !isDosenEmail_(user.Email)) {
      return { success: false, message: 'Akun Dosen/Kaprodi wajib menggunakan email ' + CONFIG.DOSEN_DOMAIN };
    }

    // Ambil detail profil dari Mahasiswa atau Dosen berdasarkan RefID
    let profile = null;
    if (roleLower === 'mahasiswa') {
      profile = readSheetObjects_(CONFIG.SHEETS.MAHASISWA).find(function (m) {
        return m.NIM === user.RefID || m.Email.toLowerCase() === cleanEmail;
      }) || null;
    } else if (roleLower === 'dosen' || roleLower === 'kaprodi') {
      profile = readSheetObjects_(CONFIG.SHEETS.DOSEN).find(function (d) {
        return d.IDDosen === user.RefID || d.Email.toLowerCase() === cleanEmail;
      }) || null;
    }

    const safeUser = {
      UserID: user.UserID,
      Nama: user.Nama,
      Email: user.Email,
      Role: user.Role,
      RefID: user.RefID,
      Status: user.Status,
      Profile: profile
    };

    writeLog_(safeUser, 'Auth', 'LOGIN', 'Login berhasil sebagai ' + safeUser.Role);
    return { success: true, message: 'Login berhasil.', user: safeUser };
  } catch (err) {
    return { success: false, message: 'Gagal login: ' + err.message };
  }
}

/* ============================================================================
 * 4. CRUD USERS (TAB: Users)
 * ========================================================================== */

function getUsers() {
  try {
    const data = readSheetObjects_(CONFIG.SHEETS.USERS);
    return { success: true, data: data };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function addUser(payload, actor) {
  try {
    const nama = String(payload.Nama || '').trim();
    const email = String(payload.Email || '').trim().toLowerCase();
    const password = String(payload.Password || CONFIG.DEFAULT_PASSWORD).trim();
    const role = String(payload.Role || 'Mahasiswa').trim();
    const refId = String(payload.RefID || '').trim();
    const status = String(payload.Status || 'Aktif').trim();

    if (!nama || !email) {
      return { success: false, message: 'Nama dan Email wajib diisi.' };
    }
    if (!isValidEmail_(email)) {
      return { success: false, message: 'Format email tidak valid.' };
    }
    if (CONFIG.VALID_ROLES.indexOf(role) === -1) {
      return { success: false, message: 'Role tidak valid. Pilih: ' + CONFIG.VALID_ROLES.join(', ') };
    }
    if ((role === 'Dosen' || role === 'Kaprodi') && !isDosenEmail_(email)) {
      return { success: false, message: 'Email untuk Dosen/Kaprodi wajib menggunakan domain ' + CONFIG.DOSEN_DOMAIN };
    }
    if (role === 'Mahasiswa' && isDosenEmail_(email)) {
      return { success: false, message: 'Domain ' + CONFIG.DOSEN_DOMAIN + ' khusus untuk Dosen/Kaprodi.' };
    }

    const existing = readSheetObjects_(CONFIG.SHEETS.USERS);
    const duplicate = existing.some(function (u) {
      return u.Email.toLowerCase() === email;
    });
    if (duplicate) {
      return { success: false, message: 'Email sudah terdaftar di tabel Users.' };
    }

    const userId = payload.UserID
      ? String(payload.UserID).trim()
      : generateNextId_(CONFIG.SHEETS.USERS, 'UserID', 'USR', 3);

    const newUser = {
      UserID: userId,
      Nama: nama,
      Email: email,
      Password: password,
      Role: role,
      RefID: refId,
      Status: status
    };

    appendRowSafe_(CONFIG.SHEETS.USERS, newUser);
    writeLog_(actor, 'Users', 'CREATE', 'Tambah user ' + userId + ' (' + email + ')');
    return { success: true, message: 'User berhasil ditambahkan.', data: newUser };
  } catch (err) {
    return { success: false, message: 'Gagal menambah user: ' + err.message };
  }
}

function updateUser(userId, payload, actor) {
  try {
    const users = readSheetObjects_(CONFIG.SHEETS.USERS);
    const current = users.find(function (u) { return u.UserID === String(userId).trim(); });
    if (!current) return { success: false, message: 'UserID tidak ditemukan.' };

    const nextRole = payload.Role !== undefined ? String(payload.Role).trim() : current.Role;
    const nextEmail = payload.Email !== undefined ? String(payload.Email).trim().toLowerCase() : current.Email.toLowerCase();

    if (!isValidEmail_(nextEmail)) {
      return { success: false, message: 'Format email tidak valid.' };
    }
    if ((nextRole === 'Dosen' || nextRole === 'Kaprodi') && !isDosenEmail_(nextEmail)) {
      return { success: false, message: 'Email Dosen/Kaprodi wajib menggunakan ' + CONFIG.DOSEN_DOMAIN };
    }

    const duplicate = users.some(function (u) {
      return u.UserID !== current.UserID && u.Email.toLowerCase() === nextEmail;
    });
    if (duplicate) {
      return { success: false, message: 'Email sudah digunakan oleh user lain.' };
    }

    const patch = Object.assign({}, payload, { Email: nextEmail, Role: nextRole });
    delete patch.UserID; // Primary key tidak diubah

    updateRowByKey_(CONFIG.SHEETS.USERS, 'UserID', current.UserID, patch);
    writeLog_(actor, 'Users', 'UPDATE', 'Update user ' + current.UserID);
    return { success: true, message: 'Data user berhasil diperbarui.' };
  } catch (err) {
    return { success: false, message: 'Gagal memperbarui user: ' + err.message };
  }
}

function deleteUser(userId, actor) {
  try {
    deleteRowByKey_(CONFIG.SHEETS.USERS, 'UserID', userId);
    writeLog_(actor, 'Users', 'DELETE', 'Hapus user ' + userId);
    return { success: true, message: 'User berhasil dihapus.' };
  } catch (err) {
    return { success: false, message: 'Gagal menghapus user: ' + err.message };
  }
}

/* ============================================================================
 * 5. CRUD MAHASISWA (TAB: Mahasiswa - 12 KOLOM)
 * ========================================================================== */

function getMahasiswa() {
  try {
    const mhsList = readSheetObjects_(CONFIG.SHEETS.MAHASISWA);
    const dosenList = readSheetObjects_(CONFIG.SHEETS.DOSEN);
    const dosenMap = {};
    dosenList.forEach(function (d) {
      dosenMap[d.IDDosen] = d.NamaDosen;
    });

    const enriched = mhsList.map(function (m) {
      return Object.assign({}, m, {
        NamaDosenPA: dosenMap[m.DosenPA] || m.DosenPA || '-'
      });
    });

    return { success: true, data: enriched };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function addMahasiswa(payload, actor) {
  try {
    const nim = String(payload.NIM || '').trim();
    const nama = String(payload.NamaMahasiswa || '').trim();
    const email = String(payload.Email || '').trim().toLowerCase();
    const status = String(payload.Status || 'Aktif').trim();

    if (!nim || !nama || !email) {
      return { success: false, message: 'NIM, NamaMahasiswa, dan Email wajib diisi.' };
    }
    if (!isValidEmail_(email)) {
      return { success: false, message: 'Format email mahasiswa tidak valid.' };
    }
    if (isDosenEmail_(email)) {
      return { success: false, message: 'Domain ' + CONFIG.DOSEN_DOMAIN + ' khusus untuk Dosen, gunakan email lain untuk Mahasiswa.' };
    }
    if (CONFIG.VALID_STATUS_MHS.indexOf(status) === -1) {
      return { success: false, message: 'Status mahasiswa harus salah satu dari: ' + CONFIG.VALID_STATUS_MHS.join(', ') };
    }

    const existing = readSheetObjects_(CONFIG.SHEETS.MAHASISWA);
    if (existing.some(function (m) { return m.NIM === nim; })) {
      return { success: false, message: 'NIM "' + nim + '" sudah terdaftar.' };
    }
    if (existing.some(function (m) { return m.Email.toLowerCase() === email; })) {
      return { success: false, message: 'Email "' + email + '" sudah digunakan mahasiswa lain.' };
    }

    const record = {
      NIM: nim,
      NamaMahasiswa: nama,
      JenisKelamin: String(payload.JenisKelamin || '').trim(),
      TempatLahir: String(payload.TempatLahir || '').trim(),
      TanggalLahir: String(payload.TanggalLahir || '').trim(),
      Alamat: String(payload.Alamat || '').trim(),
      NoHP: String(payload.NoHP || '').trim(),
      Email: email,
      Angkatan: String(payload.Angkatan || '').trim(),
      Status: status,
      DosenPA: String(payload.DosenPA || '').trim(),
      Foto: String(payload.Foto || '').trim()
    };

    appendRowSafe_(CONFIG.SHEETS.MAHASISWA, record);

    // Otomatis buat akun login di tab Users (kecuali autoCreateUser === false)
    let accountInfo = null;
    if (payload.autoCreateUser !== false) {
      const userRes = addUser({
        Nama: nama,
        Email: email,
        Password: payload.Password || CONFIG.DEFAULT_PASSWORD,
        Role: 'Mahasiswa',
        RefID: nim,
        Status: status === 'Aktif' ? 'Aktif' : 'Nonaktif'
      }, actor);
      accountInfo = userRes;
    }

    writeLog_(actor, 'Mahasiswa', 'CREATE', 'Tambah mahasiswa NIM ' + nim + ' (' + nama + ')');
    return {
      success: true,
      message: 'Data mahasiswa berhasil ditambahkan.',
      data: record,
      account: accountInfo
    };
  } catch (err) {
    return { success: false, message: 'Gagal menambah mahasiswa: ' + err.message };
  }
}

function updateMahasiswa(nim, payload, actor) {
  try {
    const cleanNim = String(nim || '').trim();
    const list = readSheetObjects_(CONFIG.SHEETS.MAHASISWA);
    const current = list.find(function (m) { return m.NIM === cleanNim; });
    if (!current) return { success: false, message: 'Mahasiswa dengan NIM ' + cleanNim + ' tidak ditemukan.' };

    const patch = Object.assign({}, payload);
    delete patch.NIM;

    if (patch.Email !== undefined) {
      patch.Email = String(patch.Email).trim().toLowerCase();
      if (!isValidEmail_(patch.Email)) return { success: false, message: 'Format email tidak valid.' };
      if (isDosenEmail_(patch.Email)) return { success: false, message: 'Domain ' + CONFIG.DOSEN_DOMAIN + ' khusus Dosen.' };
      if (list.some(function (m) { return m.NIM !== cleanNim && m.Email.toLowerCase() === patch.Email; })) {
        return { success: false, message: 'Email sudah dipakai mahasiswa lain.' };
      }
    }

    if (patch.Status !== undefined && CONFIG.VALID_STATUS_MHS.indexOf(String(patch.Status).trim()) === -1) {
      return { success: false, message: 'Status mahasiswa tidak valid.' };
    }

    updateRowByKey_(CONFIG.SHEETS.MAHASISWA, 'NIM', cleanNim, patch);

    // Sinkronkan Nama/Email/Status ke tab Users jika akun terhubung dengan RefID = NIM
    const linkedUser = readSheetObjects_(CONFIG.SHEETS.USERS).find(function (u) {
      return u.RefID === cleanNim;
    });
    if (linkedUser) {
      const userPatch = {};
      if (patch.NamaMahasiswa !== undefined) userPatch.Nama = patch.NamaMahasiswa;
      if (patch.Email !== undefined) userPatch.Email = patch.Email;
      if (patch.Status !== undefined) userPatch.Status = patch.Status === 'Aktif' ? 'Aktif' : 'Nonaktif';
      if (Object.keys(userPatch).length > 0) {
        updateRowByKey_(CONFIG.SHEETS.USERS, 'UserID', linkedUser.UserID, userPatch);
      }
    }

    writeLog_(actor, 'Mahasiswa', 'UPDATE', 'Update mahasiswa NIM ' + cleanNim);
    return { success: true, message: 'Data mahasiswa berhasil diperbarui.' };
  } catch (err) {
    return { success: false, message: 'Gagal memperbarui mahasiswa: ' + err.message };
  }
}

function deleteMahasiswa(nim, deleteLinkedUser, actor) {
  try {
    const cleanNim = String(nim || '').trim();
    deleteRowByKey_(CONFIG.SHEETS.MAHASISWA, 'NIM', cleanNim);

    if (deleteLinkedUser === true) {
      const linkedUser = readSheetObjects_(CONFIG.SHEETS.USERS).find(function (u) {
        return u.RefID === cleanNim;
      });
      if (linkedUser) {
        deleteRowByKey_(CONFIG.SHEETS.USERS, 'UserID', linkedUser.UserID);
      }
    }

    writeLog_(actor, 'Mahasiswa', 'DELETE', 'Hapus mahasiswa NIM ' + cleanNim);
    return { success: true, message: 'Data mahasiswa berhasil dihapus.' };
  } catch (err) {
    return { success: false, message: 'Gagal menghapus mahasiswa: ' + err.message };
  }
}

/* ============================================================================
 * 6. CRUD DOSEN (TAB: Dosen - 8 KOLOM)
 * ========================================================================== */

function getDosen() {
  try {
    const data = readSheetObjects_(CONFIG.SHEETS.DOSEN);
    return { success: true, data: data };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function addDosen(payload, actor) {
  try {
    const nidn = String(payload.NIDN || '').trim();
    const nama = String(payload.NamaDosen || '').trim();
    const email = String(payload.Email || '').trim().toLowerCase();
    const status = String(payload.Status || 'Aktif').trim();

    if (!nidn || !nama || !email) {
      return { success: false, message: 'NIDN, NamaDosen, dan Email wajib diisi.' };
    }
    if (!isValidEmail_(email)) {
      return { success: false, message: 'Format email dosen tidak valid.' };
    }
    if (!isDosenEmail_(email)) {
      return { success: false, message: 'Email Dosen wajib menggunakan domain ' + CONFIG.DOSEN_DOMAIN };
    }

    const existing = readSheetObjects_(CONFIG.SHEETS.DOSEN);
    const idDosen = payload.IDDosen
      ? String(payload.IDDosen).trim()
      : generateNextId_(CONFIG.SHEETS.DOSEN, 'IDDosen', 'DSN', 3);

    if (existing.some(function (d) { return d.IDDosen.toLowerCase() === idDosen.toLowerCase(); })) {
      return { success: false, message: 'IDDosen "' + idDosen + '" sudah terdaftar.' };
    }
    if (existing.some(function (d) { return d.NIDN === nidn; })) {
      return { success: false, message: 'NIDN "' + nidn + '" sudah terdaftar.' };
    }
    if (existing.some(function (d) { return d.Email.toLowerCase() === email; })) {
      return { success: false, message: 'Email "' + email + '" sudah digunakan dosen lain.' };
    }

    const record = {
      IDDosen: idDosen,
      NIDN: nidn,
      NamaDosen: nama,
      Email: email,
      NoHP: String(payload.NoHP || '').trim(),
      BidangKeahlian: String(payload.BidangKeahlian || '').trim(),
      Status: status,
      Foto: String(payload.Foto || '').trim()
    };

    appendRowSafe_(CONFIG.SHEETS.DOSEN, record);

    // Otomatis buat akun login di tab Users (role default: Dosen, bisa juga Kaprodi)
    let accountInfo = null;
    if (payload.autoCreateUser !== false) {
      const userRole = (payload.Role === 'Kaprodi') ? 'Kaprodi' : 'Dosen';
      accountInfo = addUser({
        Nama: nama,
        Email: email,
        Password: payload.Password || CONFIG.DEFAULT_PASSWORD,
        Role: userRole,
        RefID: idDosen,
        Status: status === 'Aktif' ? 'Aktif' : 'Nonaktif'
      }, actor);
    }

    writeLog_(actor, 'Dosen', 'CREATE', 'Tambah dosen ' + idDosen + ' (' + nama + ')');
    return {
      success: true,
      message: 'Data dosen berhasil ditambahkan.',
      data: record,
      account: accountInfo
    };
  } catch (err) {
    return { success: false, message: 'Gagal menambah dosen: ' + err.message };
  }
}

function updateDosen(idDosen, payload, actor) {
  try {
    const cleanId = String(idDosen || '').trim();
    const list = readSheetObjects_(CONFIG.SHEETS.DOSEN);
    const current = list.find(function (d) { return d.IDDosen === cleanId; });
    if (!current) return { success: false, message: 'Dosen dengan IDDosen ' + cleanId + ' tidak ditemukan.' };

    const patch = Object.assign({}, payload);
    delete patch.IDDosen;

    if (patch.Email !== undefined) {
      patch.Email = String(patch.Email).trim().toLowerCase();
      if (!isValidEmail_(patch.Email)) return { success: false, message: 'Format email tidak valid.' };
      if (!isDosenEmail_(patch.Email)) {
        return { success: false, message: 'Email Dosen wajib menggunakan domain ' + CONFIG.DOSEN_DOMAIN };
      }
      if (list.some(function (d) { return d.IDDosen !== cleanId && d.Email.toLowerCase() === patch.Email; })) {
        return { success: false, message: 'Email sudah digunakan dosen lain.' };
      }
    }

    if (patch.NIDN !== undefined) {
      patch.NIDN = String(patch.NIDN).trim();
      if (list.some(function (d) { return d.IDDosen !== cleanId && d.NIDN === patch.NIDN; })) {
        return { success: false, message: 'NIDN sudah digunakan dosen lain.' };
      }
    }

    updateRowByKey_(CONFIG.SHEETS.DOSEN, 'IDDosen', cleanId, patch);

    // Sinkronkan Nama/Email/Status ke tab Users jika akun terhubung
    const linkedUser = readSheetObjects_(CONFIG.SHEETS.USERS).find(function (u) {
      return u.RefID === cleanId;
    });
    if (linkedUser) {
      const userPatch = {};
      if (patch.NamaDosen !== undefined) userPatch.Nama = patch.NamaDosen;
      if (patch.Email !== undefined) userPatch.Email = patch.Email;
      if (patch.Status !== undefined) userPatch.Status = patch.Status === 'Aktif' ? 'Aktif' : 'Nonaktif';
      if (Object.keys(userPatch).length > 0) {
        updateRowByKey_(CONFIG.SHEETS.USERS, 'UserID', linkedUser.UserID, userPatch);
      }
    }

    writeLog_(actor, 'Dosen', 'UPDATE', 'Update dosen ' + cleanId);
    return { success: true, message: 'Data dosen berhasil diperbarui.' };
  } catch (err) {
    return { success: false, message: 'Gagal memperbarui dosen: ' + err.message };
  }
}

function deleteDosen(idDosen, deleteLinkedUser, actor) {
  try {
    const cleanId = String(idDosen || '').trim();
    deleteRowByKey_(CONFIG.SHEETS.DOSEN, 'IDDosen', cleanId);

    if (deleteLinkedUser === true) {
      const linkedUser = readSheetObjects_(CONFIG.SHEETS.USERS).find(function (u) {
        return u.RefID === cleanId;
      });
      if (linkedUser) {
        deleteRowByKey_(CONFIG.SHEETS.USERS, 'UserID', linkedUser.UserID);
      }
    }

    writeLog_(actor, 'Dosen', 'DELETE', 'Hapus dosen ' + cleanId);
    return { success: true, message: 'Data dosen berhasil dihapus.' };
  } catch (err) {
    return { success: false, message: 'Gagal menghapus dosen: ' + err.message };
  }
}

/* ============================================================================
 * 7. UNGGAH FOTO KE GOOGLE DRIVE (UNTUK KOLOM Foto MAHASISWA & DOSEN)
 * ========================================================================== */

/**
 * Mengunggah file base64 dari <input type="file"> ke folder Google Drive.
 * Mengembalikan URL gambar langsung yang bisa disimpan ke kolom Foto.
 */
function uploadFotoDrive(base64Data, fileName, mimeType) {
  try {
    if (!base64Data) {
      return { success: false, message: 'Data foto kosong.' };
    }

    const folders = DriveApp.getFoldersByName(CONFIG.PHOTO_FOLDER_NAME);
    const folder = folders.hasNext()
      ? folders.next()
      : DriveApp.createFolder(CONFIG.PHOTO_FOLDER_NAME);

    const rawBase64 = base64Data.indexOf(',') !== -1 ? base64Data.split(',')[1] : base64Data;
    const bytes = Utilities.base64Decode(rawBase64);
    const safeName = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss') + '_' + (fileName || 'foto.jpg');
    const blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', safeName);

    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const fileId = file.getId();
    const thumbnailUrl = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w400';

    return {
      success: true,
      fileId: fileId,
      url: thumbnailUrl,
      viewUrl: file.getUrl()
    };
  } catch (err) {
    return { success: false, message: 'Gagal mengunggah foto: ' + err.message };
  }
}

/* ============================================================================
 * 8. RINGKASAN DASHBOARD MASTER DATA (1 KALI PANGGIL)
 * ========================================================================== */

function getDashboardMasterData() {
  try {
    const users = readSheetObjects_(CONFIG.SHEETS.USERS);
    const mahasiswa = getMahasiswa().data;
    const dosen = readSheetObjects_(CONFIG.SHEETS.DOSEN);

    const stats = {
      totalUsers: users.length,
      totalMahasiswa: mahasiswa.length,
      mahasiswaAktif: mahasiswa.filter(function (m) { return m.Status === 'Aktif'; }).length,
      mahasiswaCuti: mahasiswa.filter(function (m) { return m.Status === 'Cuti'; }).length,
      mahasiswaLulus: mahasiswa.filter(function (m) { return m.Status === 'Lulus'; }).length,
      totalDosen: dosen.length,
      dosenAktif: dosen.filter(function (d) { return d.Status === 'Aktif'; }).length
    };

    return {
      success: true,
      stats: stats,
      users: users,
      mahasiswa: mahasiswa,
      dosen: dosen
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}
