function generateSalt_() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}

function hashPassword_(password, salt) {
  var raw = String(salt) + ':' + String(password);
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < digest.length; i++) {
    var b = (digest[i] < 0 ? digest[i] + 256 : digest[i]).toString(16);
    hex += (b.length === 1 ? '0' : '') + b;
  }
  return hex;
}

/**
 * Format hash dalam kolom Password tunggal tanpa perlu menambah kolom baru di sheet Users.
 */
function encodePassword_(plainPassword) {
  var salt = generateSalt_();
  return 'sha256$' + salt + '$' + hashPassword_(plainPassword, salt);
}

function isEncodedHash_(val) {
  return /^sha256\$[a-f0-9]{16}\$[a-f0-9]{64}$/i.test(String(val || '').trim());
}

function safeEqual_(a, b) {
  var sa = String(a || '');
  var sb = String(b || '');
  if (sa.length !== sb.length) return false;
  var diff = 0;
  for (var i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

/**
 * Verifikasi password fleksibel:
 * 1) PasswordHash + Salt (jika kolom tersebut ada & terisi)
 * 2) Kolom Password berformat sha256$<salt>$<hash>
 * 3) Kolom Password teks polos (kompatibilitas 10 akun awal DB_PRODI_SI sebelum migrasi)
 */
function verifyRowPassword_(userRow, inputPassword) {
  var cleanPass = String(inputPassword || '');
  var storedHashCol = String(getField_(userRow, 'PasswordHash', '')).trim();
  var storedSaltCol = String(getField_(userRow, 'Salt', '')).trim();
  if (storedHashCol && storedSaltCol) {
    return safeEqual_(hashPassword_(cleanPass, storedSaltCol), storedHashCol);
  }

  var storedPass = String(getField_(userRow, 'Password', '')).trim();
  if (!storedPass) return false;

  if (isEncodedHash_(storedPass)) {
    var parts = storedPass.split('$');
    return safeEqual_(hashPassword_(cleanPass, parts[1]), parts[2]);
  }
  return safeEqual_(storedPass, cleanPass);
}

/**
 * Menyimpan password baru secara aman dalam format hash.
 */
function buildPasswordPatch_(plainPassword) {
  var hasHashCols = hasSheetColumn_(CONFIG.SHEETS.USERS, ['PasswordHash']) &&
                    hasSheetColumn_(CONFIG.SHEETS.USERS, ['Salt']);
  if (hasHashCols) {
    var salt = generateSalt_();
    return {
      Salt: salt,
      PasswordHash: hashPassword_(plainPassword, salt),
      Password: ''
    };
  }
  return {
    Password: encodePassword_(plainPassword)
  };
}

/**
 * Bentuk objek user aman tanpa Password / PasswordHash / Salt.
 */
function toSafeUser_(row) {
  var email = String(getField_(row, 'Email', ''));
  return {
    userId: String(getField_(row, 'UserID', '')),
    nama: String(getFirstField_(row, ['Nama', 'NamaLengkap'], email)),
    email: email,
    username: String(getFirstField_(row, ['Username', 'Email'], email)),
    role: String(getField_(row, 'Role', '')),
    refId: String(getField_(row, 'RefID', '')),
    status: String(getField_(row, 'Status', 'Aktif')),
    createdAt: String(getField_(row, 'CreatedAt', '')),
    lastLogin: String(getField_(row, 'LastLogin', ''))
  };
}

/**
 * F25: Login menggunakan Email (atau Username jika kolom tersebut ditambahkan nanti).
 */
function loginUser(identifier, password) {
  var cleanId = String(identifier || '').trim().toLowerCase();
  var cleanPass = String(password || '');

  if (!cleanId || !cleanPass) {
    return { ok: false, message: 'Email dan password wajib diisi.' };
  }

  var cache = CacheService.getScriptCache();
  var failKey = 'FAIL_' + cleanId.replace(/[^a-z0-9@._-]/g, '_').substring(0, 80);
  var failCount = parseInt(cache.get(failKey) || '0', 10);
  if (failCount >= CONFIG.MAX_LOGIN_ATTEMPTS) {
    return { ok: false, message: 'Terlalu banyak percobaan gagal. Coba kembali dalam 10 menit.' };
  }

  var userRow = findRowByKeys_(CONFIG.SHEETS.USERS, ['Email', 'Username'], cleanId);
  if (!userRow) {
    cache.put(failKey, String(failCount + 1), CONFIG.LOCKOUT_TTL_SEC);
    return { ok: false, message: 'Email atau password tidak valid.' };
  }

  var status = String(getField_(userRow, 'Status', '')).trim().toLowerCase();
  if (status !== 'aktif') {
    return { ok: false, message: 'Akun Anda berstatus nonaktif. Hubungi Admin Prodi.' };
  }

  if (!verifyRowPassword_(userRow, cleanPass)) {
    cache.put(failKey, String(failCount + 1), CONFIG.LOCKOUT_TTL_SEC);
    return { ok: false, message: 'Email atau password tidak valid.' };
  }

  cache.remove(failKey);

  var safeUser = toSafeUser_(userRow);
  var token = Utilities.getUuid() + '-' + Utilities.getUuid();
  var sessionObj = {
    userId: safeUser.userId,
    nama: safeUser.nama,
    email: safeUser.email,
    username: safeUser.username,
    role: safeUser.role,
    refId: safeUser.refId,
    loginAt: nowTimestamp_()
  };

  cache.put('SESS_' + token, JSON.stringify(sessionObj), CONFIG.SESSION_TTL_SEC);

  if (hasSheetColumn_(CONFIG.SHEETS.USERS, ['LastLogin'])) {
    try {
      withLock_(function () {
        var ts = nowTimestamp_();
        updateObjectByRowIndex_(CONFIG.SHEETS.USERS, userRow.__rowIndex, { LastLogin: ts });
        safeUser.lastLogin = ts;
      });
    } catch (err) {
      Logger.log('Update LastLogin skipped: ' + err.message);
    }
  }

  logAktivitas_(sessionObj, 'Auth', 'LOGIN', 'Login berhasil ke SIM-PRODI');
  return { ok: true, token: token, user: safeUser };
}

/**
 * Validasi sesi & RBAC server-side wajib di setiap fungsi API.
 */
function requireAuth_(token, allowedRoles) {
  var cleanToken = String(token || '').trim();
  if (!cleanToken) {
    throw new Error('UNAUTHORIZED: Sesi tidak ditemukan. Silakan login kembali.');
  }
  var raw = CacheService.getScriptCache().get('SESS_' + cleanToken);
  if (!raw) {
    throw new Error('UNAUTHORIZED: Sesi telah berakhir. Silakan login kembali.');
  }
  var session = JSON.parse(raw);

  var userRow = findRowByKey_(CONFIG.SHEETS.USERS, 'UserID', session.userId);
  if (!userRow || String(getField_(userRow, 'Status', '')).trim().toLowerCase() !== 'aktif') {
    CacheService.getScriptCache().remove('SESS_' + cleanToken);
    throw new Error('UNAUTHORIZED: Akun tidak aktif atau telah dihapus.');
  }

  session.role = String(getField_(userRow, 'Role', session.role)).trim();
  session.nama = String(getFirstField_(userRow, ['Nama', 'NamaLengkap'], session.nama));
  session.email = String(getField_(userRow, 'Email', session.email));
  session.refId = String(getField_(userRow, 'RefID', session.refId));

  if (Array.isArray(allowedRoles) && allowedRoles.length > 0) {
    if (allowedRoles.indexOf(session.role) === -1) {
      throw new Error('FORBIDDEN: Anda tidak memiliki hak akses untuk fitur ini.');
    }
  }
  return session;
}

function getCurrentSession(token) {
  try {
    var session = requireAuth_(token, []);
    return { ok: true, user: session };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function logoutUser(token) {
  try {
    var cleanToken = String(token || '').trim();
    if (cleanToken) {
      var cache = CacheService.getScriptCache();
      var raw = cache.get('SESS_' + cleanToken);
      if (raw) {
        logAktivitas_(JSON.parse(raw), 'Auth', 'LOGOUT', 'Logout dari SIM-PRODI');
      }
      cache.remove('SESS_' + cleanToken);
    }
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function changeOwnPassword(token, oldPassword, newPassword) {
  try {
    var session = requireAuth_(token, []);
    var np = String(newPassword || '');
    if (np.length < 6) return { ok: false, message: 'Password baru minimal 6 karakter.' };

    return withLock_(function () {
      var userRow = findRowByKey_(CONFIG.SHEETS.USERS, 'UserID', session.userId);
      if (!userRow) return { ok: false, message: 'Akun tidak ditemukan.' };
      if (!verifyRowPassword_(userRow, String(oldPassword || ''))) {
        return { ok: false, message: 'Password lama tidak sesuai.' };
      }

      updateObjectByRowIndex_(CONFIG.SHEETS.USERS, userRow.__rowIndex, buildPasswordPatch_(np));
      logAktivitas_(session, 'Auth', 'CHANGE_PASSWORD', 'Memperbarui password pribadi');
      return { ok: true, message: 'Password berhasil diperbarui dan dienkripsi.' };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

/**
 * F26: Daftar pengguna (Khusus Admin).
 */
function listUsers(token, query) {
  try {
    requireAuth_(token, [CONFIG.ROLES.ADMIN]);
    var q = String(query || '').trim().toLowerCase();
    var users = readSheetObjects_(CONFIG.SHEETS.USERS).map(toSafeUser_);
    if (q) {
      users = users.filter(function (u) {
        return (
          u.userId.toLowerCase().indexOf(q) !== -1 ||
          u.nama.toLowerCase().indexOf(q) !== -1 ||
          u.email.toLowerCase().indexOf(q) !== -1 ||
          u.role.toLowerCase().indexOf(q) !== -1 ||
          u.refId.toLowerCase().indexOf(q) !== -1
        );
      });
    }
    return { ok: true, data: users };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

/**
 * F26: Tambah pengguna baru (Khusus Admin) sesuai kolom asli Users.
 */
function createUser(token, payload) {
  try {
    var session = requireAuth_(token, [CONFIG.ROLES.ADMIN]);
    var nama = String(payload && payload.nama || '').trim();
    var email = String(payload && payload.email || '').trim().toLowerCase();
    var password = String(payload && payload.password || '');
    var role = String(payload && payload.role || '').trim();
    var refId = String(payload && payload.refId || '').trim();
    var status = String(payload && payload.status || 'Aktif').trim();

    if (!nama) return { ok: false, message: 'Nama lengkap wajib diisi.' };
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, message: 'Format email tidak valid.' };
    if (password.length < 6) return { ok: false, message: 'Password minimal 6 karakter.' };

    var validRoles = [CONFIG.ROLES.ADMIN, CONFIG.ROLES.KAPRODI, CONFIG.ROLES.DOSEN, CONFIG.ROLES.MAHASISWA];
    if (validRoles.indexOf(role) === -1) return { ok: false, message: 'Role tidak valid.' };
    if (['Aktif', 'Nonaktif'].indexOf(status) === -1) status = 'Aktif';

    return withLock_(function () {
      if (findRowByKey_(CONFIG.SHEETS.USERS, 'Email', email)) {
        return { ok: false, message: 'Email "' + email + '" sudah terdaftar.' };
      }
      var newId = generateId_('USR');
      var passPatch = buildPasswordPatch_(password);
      var rowObj = {
        UserID: newId,
        Nama: nama,
        NamaLengkap: nama,
        Email: email,
        Username: email.split('@')[0],
        Role: role,
        RefID: refId,
        Status: status,
        CreatedAt: nowTimestamp_(),
        LastLogin: ''
      };
      Object.keys(passPatch).forEach(function (k) { rowObj[k] = passPatch[k]; });
      appendObject_(CONFIG.SHEETS.USERS, rowObj);

      logAktivitas_(session, 'Users', 'CREATE', 'Tambah user ' + email + ' (' + role + ')');
      return { ok: true, message: 'Pengguna berhasil ditambahkan.', userId: newId };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

/**
 * F26: Perbarui pengguna (Khusus Admin).
 */
function updateUser(token, payload) {
  try {
    var session = requireAuth_(token, [CONFIG.ROLES.ADMIN]);
    var userId = String(payload && payload.userId || '').trim();
    var nama = String(payload && payload.nama || '').trim();
    var email = String(payload && payload.email || '').trim().toLowerCase();
    var role = String(payload && payload.role || '').trim();
    var refId = String(payload && payload.refId || '').trim();
    var status = String(payload && payload.status || 'Aktif').trim();

    if (!userId) return { ok: false, message: 'UserID wajib diisi.' };
    if (!nama) return { ok: false, message: 'Nama lengkap wajib diisi.' };
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, message: 'Format email tidak valid.' };

    var validRoles = [CONFIG.ROLES.ADMIN, CONFIG.ROLES.KAPRODI, CONFIG.ROLES.DOSEN, CONFIG.ROLES.MAHASISWA];
    if (validRoles.indexOf(role) === -1) return { ok: false, message: 'Role tidak valid.' };
    if (['Aktif', 'Nonaktif'].indexOf(status) === -1) return { ok: false, message: 'Status tidak valid.' };

    if (userId === session.userId && (status !== 'Aktif' || role !== CONFIG.ROLES.ADMIN)) {
      return { ok: false, message: 'Tidak dapat menonaktifkan atau menurunkan role akun Admin yang sedang digunakan.' };
    }

    return withLock_(function () {
      var row = findRowByKey_(CONFIG.SHEETS.USERS, 'UserID', userId);
      if (!row) return { ok: false, message: 'Pengguna tidak ditemukan.' };

      var dupEmail = findRowByKey_(CONFIG.SHEETS.USERS, 'Email', email);
      if (dupEmail && String(getField_(dupEmail, 'UserID', '')) !== userId) {
        return { ok: false, message: 'Email "' + email + '" sudah digunakan akun lain.' };
      }

      updateObjectByRowIndex_(CONFIG.SHEETS.USERS, row.__rowIndex, {
        Nama: nama,
        NamaLengkap: nama,
        Email: email,
        Role: role,
        RefID: refId,
        Status: status
      });

      logAktivitas_(session, 'Users', 'UPDATE', 'Ubah user ' + email + ' -> ' + role + ', ' + status);
      return { ok: true, message: 'Data pengguna berhasil diperbarui.' };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function resetUserPassword(token, userId, newPassword) {
  try {
    var session = requireAuth_(token, [CONFIG.ROLES.ADMIN]);
    var np = String(newPassword || '');
    if (np.length < 6) return { ok: false, message: 'Password baru minimal 6 karakter.' };

    return withLock_(function () {
      var row = findRowByKey_(CONFIG.SHEETS.USERS, 'UserID', userId);
      if (!row) return { ok: false, message: 'Pengguna tidak ditemukan.' };
      updateObjectByRowIndex_(CONFIG.SHEETS.USERS, row.__rowIndex, buildPasswordPatch_(np));
      logAktivitas_(session, 'Users', 'RESET_PASSWORD', 'Reset password user ' + getField_(row, 'Email'));
      return { ok: true, message: 'Password pengguna berhasil direset.' };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function deactivateUser(token, userId) {
  try {
    var session = requireAuth_(token, [CONFIG.ROLES.ADMIN]);
    if (String(userId) === session.userId) {
      return { ok: false, message: 'Anda tidak dapat menonaktifkan akun sendiri.' };
    }
    return withLock_(function () {
      var row = findRowByKey_(CONFIG.SHEETS.USERS, 'UserID', userId);
      if (!row) return { ok: false, message: 'Pengguna tidak ditemukan.' };
      updateObjectByRowIndex_(CONFIG.SHEETS.USERS, row.__rowIndex, { Status: 'Nonaktif' });
      logAktivitas_(session, 'Users', 'DEACTIVATE', 'Nonaktifkan user ' + getField_(row, 'Email'));
      return { ok: true, message: 'Akun pengguna berhasil dinonaktifkan.' };
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

/**
 * Jalankan SEKALI dari Editor Apps Script (sebelum final/presentasi)
 * untuk mengubah seluruh password teks polos di tab Users menjadi hash SHA-256 + salt.
 */
function migratePasswordsToHash() {
  return withLock_(function () {
    var rows = readSheetObjects_(CONFIG.SHEETS.USERS);
    var migrated = 0;
    var skipped = 0;
    rows.forEach(function (r) {
      var hasSplitHash = String(getField_(r, 'PasswordHash', '')).trim() && String(getField_(r, 'Salt', '')).trim();
      var rawPass = String(getField_(r, 'Password', '')).trim();
      if (hasSplitHash || isEncodedHash_(rawPass)) {
        skipped++;
        return;
      }
      if (rawPass) {
        updateObjectByRowIndex_(CONFIG.SHEETS.USERS, r.__rowIndex, buildPasswordPatch_(rawPass));
        migrated++;
      }
    });
    Logger.log('Selesai migrasi password: ' + migrated + ' akun di-hash, ' + skipped + ' akun sudah aman.');
    return { migrated: migrated, skipped: skipped };
  });
}
