var CONFIG = {
  // ID spreadsheet utama bersama (JANGAN jalankan setupDummyK2K3ForTesting di ID ini!)
  SHARED_SPREADSHEET_ID: '1MZoospM7B_SAhC6Tgpm6i1hjyjjqpoUf1R1SAG5fF0o',

  // Biarkan kosong ('') agar otomatis terhubung ke spreadsheet tempat Apps Script dibuka
  // (aman untuk "Salinan dari DB_PRODI_SI").
  SPREADSHEET_ID: '',

  TIMEZONE: 'Asia/Jakarta',
  SESSION_TTL_SEC: 21600, // 6 jam (batas maksimum CacheService)
  MAX_LOGIN_ATTEMPTS: 5,
  LOCKOUT_TTL_SEC: 600,   // 10 menit
  LOCK_TIMEOUT_MS: 15000,
  APP_NAME: 'SIM-PRODI AMIK Taruna Probolinggo',
  APP_SLOGAN: 'Green Campus – Great Future',
  APP_VERSION: '1.1.1',
  SHEETS: {
    USERS: 'Users',
    MAHASISWA: 'Mahasiswa',
    DOSEN: 'Dosen',
    JENIS_LAYANAN: 'JenisLayanan',
    PENGAJUAN: 'Pengajuan',
    KEGIATAN: 'Kegiatan',
    PESERTA: 'PesertaKegiatan',
    DOKUMENTASI: 'Dokumentasi',
    PENGUMUMAN: 'Pengumuman',
    LOG: 'LogAktivitas',
    SETTINGS: 'Settings'
  },
  ROLES: {
    ADMIN: 'Admin',
    KAPRODI: 'Kaprodi',
    DOSEN: 'Dosen',
    MAHASISWA: 'Mahasiswa'
  },
  PUBLIC_SETTING_KEYS: [
    'nama_prodi',
    'nama_kampus',
    'slogan',
    'akreditasi',
    'visi',
    'misi',
    'email_prodi',
    'telepon_prodi',
    'alamat_prodi',
    'tahun_akademik'
  ]
};
