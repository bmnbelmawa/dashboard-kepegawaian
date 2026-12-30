/**
 * DASHBOARD KEPEGAWAIAN — Backend (Google Apps Script)
 * ---------------------------------------------------------------------------
 * Prinsip keamanan:
 *  1. Data hanya disimpan di Spreadsheet milik pemilik skrip (tidak dibagikan).
 *  2. File Excel DIBACA DI BROWSER admin; yang dikirim ke server hanya kolom yang
 *     dipetakan (minimisasi data). File asli tidak pernah diunggah ke Drive.
 *  3. Login aplikasi: password di-hash (HMAC-SHA256 + salt per user + pepper
 *     rahasia di Script Properties, beriterasi), kode OTP via email (opsional),
 *     penguncian setelah 5x gagal, sesi kedaluwarsa otomatis bila tidak aktif.
 *  4. Hak akses berbasis peran, DICEK DI SERVER pada setiap panggilan:
 *       ADMIN     : semua fitur (impor, pengguna, audit, pengaturan, NIP lengkap)
 *       PENGELOLA : dashboard + daftar pegawai (NIP disamarkan) + daftar pensiun/KP
 *       PIMPINAN  : dashboard agregat saja (tanpa nama/NIP)
 *  5. Untuk PIMPINAN, kelompok yang hasil filternya < N orang tidak ditampilkan
 *     agar individu tidak dapat dikenali dari angka agregat.
 *  6. Semua aksi penting dicatat di AUDIT_LOG (tanpa data pribadi pegawai).
 * ---------------------------------------------------------------------------
 */

var APP_NAME = 'Dashboard Kepegawaian';
var ROLES = ['ADMIN', 'PENGELOLA', 'PIMPINAN'];
var HASH_ITER = 400;
var MAX_FAIL = 5;
var LOCK_SECONDS = 15 * 60;
var OTP_SECONDS = 5 * 60;
var GLOBAL_MAX_FAIL = 100; // total login gagal (semua akun) per 10 menit

var SH = { DATA: 'DATA_PEGAWAI', USERS: 'USERS', AUDIT: 'AUDIT_LOG', CONFIG: 'CONFIG', IMPORTS: 'IMPORT_LOG' };

/** Kolom data yang disimpan — HANYA ini. Kolom lain dari Excel dibuang. */
var FIELDS = ['nip', 'nama', 'jk', 'tgl_lahir', 'status', 'kedudukan', 'golongan', 'tmt_gol', 'jabatan',
  'jenis_jabatan', 'jenjang', 'tmt_jabatan', 'pendidikan', 'jurusan', 'tmt_cpns', 'unit_kerja', 'unor_induk', 'kelas_jabatan',
  'satker', 'eselon1', 'eselon', 'bup', 'alamat', 'no_hp', 'status_kawin', 'jml_anak'];
var DATA_COLS = 'A:' + String.fromCharCode(64 + FIELDS.length);

var USER_HEADERS = ['username', 'nama', 'email', 'role', 'salt', 'hash', 'active', 'must_change', 'created', 'last_login'];
var IMPORT_HEADERS = ['waktu', 'oleh', 'nama_file', 'jumlah', 'pns', 'cpns', 'pppk', 'lainnya', 'laki', 'perempuan', 'peringatan'];

var DEFAULT_CONFIG = {
  NAMA_SATKER: 'Direktorat Pembelajaran dan Kemahasiswaan',
  SESSION_MINUTES: '30',
  MIN_N_PIMPINAN: '3',
  BUP_DEFAULT: '58',
  MASK_NIP_PENGELOLA: 'TRUE'
};

var GOL_ORDER = ['I/a', 'I/b', 'I/c', 'I/d', 'II/a', 'II/b', 'II/c', 'II/d', 'III/a', 'III/b', 'III/c', 'III/d',
  'IV/a', 'IV/b', 'IV/c', 'IV/d', 'IV/e'];
var ROMAN = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII', 'XIII', 'XIV', 'XV', 'XVI', 'XVII'];
var PPPK_ORDER = ROMAN.map(function (r) { return 'PPPK ' + r; });
var PEND_ORDER = ['SD', 'SMP', 'SMA', 'D1', 'D2', 'D3', 'D4', 'S1', 'S2', 'S3'];
var JJ_ORDER = ['JPT', 'Administrator', 'Pengawas', 'Struktural', 'Fungsional', 'Pelaksana', 'Alih Daya'];
var STATUS_ORDER = ['PNS', 'CPNS', 'PPPK', 'Non-ASN'];
var USIA_BINS = [['< 25', 0, 24], ['25–29', 25, 29], ['30–34', 30, 34], ['35–39', 35, 39], ['40–44', 40, 44],
  ['45–49', 45, 49], ['50–54', 50, 54], ['55–59', 55, 59], ['≥ 60', 60, 200]];
var MK_BINS = [['< 5 th', 0, 4], ['5–9 th', 5, 9], ['10–14 th', 10, 14], ['15–19 th', 15, 19], ['20–24 th', 20, 24],
  ['25–29 th', 25, 29], ['≥ 30 th', 30, 200]];
var UNKNOWN = 'Tidak diketahui';

/* =========================================================================
 * WEB APP
 * ========================================================================= */
function doGet() {
  // Sengaja TIDAK memakai XFrameOptionsMode.ALLOWALL: halaman data rahasia tidak boleh di-embed situs lain.
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * API untuk frontend di GitHub Pages. Frontend mengirim POST text/plain berisi
 * {fn, args}. Hanya fungsi dalam daftar API_FUNCS yang bisa dipanggil.
 */
var API_FUNCS = {
  apiLogin: function (a) { return apiLogin(a[0], a[1]); },
  apiVerifyOtp: function (a) { return apiVerifyOtp(a[0], a[1]); },
  apiLogout: function (a) { return apiLogout(a[0]); },
  apiChangePassword: function (a) { return apiChangePassword(a[0], a[1], a[2]); },
  apiGetMeta: function (a) { return apiGetMeta(a[0]); },
  apiGetDashboard: function (a) { return apiGetDashboard(a[0], a[1]); },
  apiGetDetail: function (a) { return apiGetDetail(a[0], a[1], a[2]); },
  apiImport: function (a) { return apiImport(a[0], a[1], a[2]); },
  apiDeleteAllData: function (a) { return apiDeleteAllData(a[0], a[1]); },
  apiListUsers: function (a) { return apiListUsers(a[0]); },
  apiSaveUser: function (a) { return apiSaveUser(a[0], a[1]); },
  apiResetPassword: function (a) { return apiResetPassword(a[0], a[1]); },
  apiGetAudit: function (a) { return apiGetAudit(a[0]); },
  apiGetImports: function (a) { return apiGetImports(a[0]); },
  apiGetConfig: function (a) { return apiGetConfig(a[0]); },
  apiSaveConfig: function (a) { return apiSaveConfig(a[0], a[1]); },
  apiLogReport: function (a) { return apiLogReport(a[0], a[1], a[2]); },
  apiSetOtpPause: function (a) { return apiSetOtpPause(a[0], a[1]); },
  apiGetPetaJabatan: function (a) { return apiGetPetaJabatan(a[0], a[1]); },
  apiSaveFormasi: function (a) { return apiSaveFormasi(a[0], a[1]); },
  apiDeleteFormasi: function (a) { return apiDeleteFormasi(a[0], a[1]); },
  apiSaveLandasan: function (a) { return apiSaveLandasan(a[0], a[1], a[2]); },
  apiDeleteLandasan: function (a) { return apiDeleteLandasan(a[0], a[1]); },
  apiGetTimKerja: function (a) { return apiGetTimKerja(a[0]); },
  apiSaveTimAnggota: function (a) { return apiSaveTimAnggota(a[0], a[1]); },
  apiDeleteTimAnggota: function (a) { return apiDeleteTimAnggota(a[0], a[1]); },
  apiSaveTimMeta: function (a) { return apiSaveTimMeta(a[0], a[1]); },
  apiReplaceTimKerja: function (a) { return apiReplaceTimKerja(a[0], a[1], a[2]); },
  apiGetBebanKerja: function (a) { return apiGetBebanKerja(a[0]); },
  apiSaveBebanItem: function (a) { return apiSaveBebanItem(a[0], a[1]); },
  apiDeleteBebanItem: function (a) { return apiDeleteBebanItem(a[0], a[1]); },
  apiSaveBebanJamBulk: function (a) { return apiSaveBebanJamBulk(a[0], a[1]); },
  apiSaveBebanMeta: function (a) { return apiSaveBebanMeta(a[0], a[1]); },
  apiReplaceBebanKerja: function (a) { return apiReplaceBebanKerja(a[0], a[1], a[2]); },
  apiGetLayanan: function (a) { return apiGetLayanan(a[0]); },
  apiSaveProfil: function (a) { return apiSaveProfil(a[0], a[1], a[2]); },
  apiReviewProfil: function (a) { return apiReviewProfil(a[0], a[1], a[2], a[3]); },
  apiCreateUsulan: function (a) { return apiCreateUsulan(a[0], a[1], a[2], a[3], a[4]); },
  apiUpdateUsulan: function (a) { return apiUpdateUsulan(a[0], a[1], a[2], a[3]); }
};

function doPost(e) {
  var out;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fn = API_FUNCS.hasOwnProperty(body.fn) ? API_FUNCS[body.fn] : null;
    var args = Array.isArray(body.args) ? body.args.slice(0, 5) : [];
    out = fn ? fn(args) : { ok: false, error: 'Permintaan tidak dikenal.' };
  } catch (err) {
    out = { ok: false, error: 'Permintaan tidak valid.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* =========================================================================
 * SETUP — jalankan SEKALI dari editor Apps Script (pilih fungsi setup → Run)
 * ========================================================================= */
function setup() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PEPPER')) props.setProperty('PEPPER', randomToken_() + randomToken_());

  var ss;
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('DB Dashboard Kepegawaian (RAHASIA - jangan dibagikan)');
    props.setProperty('SPREADSHEET_ID', ss.getId());
  }
  ensureSheet_(ss, SH.DATA, FIELDS);
  ensureSheet_(ss, SH.USERS, USER_HEADERS);
  ensureSheet_(ss, SH.AUDIT, ['waktu', 'username', 'aksi', 'keterangan']);
  ensureSheet_(ss, SH.IMPORTS, IMPORT_HEADERS);
  var cfgSheet = ensureSheet_(ss, SH.CONFIG, ['kunci', 'nilai']);
  var existing = readConfigRaw_(cfgSheet);
  Object.keys(DEFAULT_CONFIG).forEach(function (k) {
    if (!(k in existing)) cfgSheet.appendRow([k, DEFAULT_CONFIG[k]]);
  });
  var first = ss.getSheetByName('Sheet1') || ss.getSheetByName('Lembar1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);

  // Kolom teks agar NIP 18 digit tidak berubah jadi notasi ilmiah
  ss.getSheetByName(SH.DATA).getRange(DATA_COLS).setNumberFormat('@');

  var users = getUsers_();
  var msg;
  if (!users.length) {
    var temp = 'Adm-' + randomToken_().slice(0, 10);
    createUser_({ username: 'admin', nama: 'Administrator', email: Session.getEffectiveUser().getEmail(), role: 'ADMIN' }, temp, true);
    msg = 'Akun awal dibuat. Username: admin | Password sementara: ' + temp +
      ' (wajib diganti saat login pertama). Kode OTP dikirim ke ' + Session.getEffectiveUser().getEmail();
  } else {
    msg = 'Setup selesai. Pengguna sudah ada (' + users.length + ' akun).';
  }
  audit_('system', 'SETUP', 'Setup dijalankan');
  Logger.log(msg);
  Logger.log('Spreadsheet database: ' + ss.getUrl());
  return msg;
}

/** Darurat: reset password admin dari editor bila lupa. Jalankan manual, lihat Log. */
function resetAdminPassword() {
  var temp = 'Adm-' + randomToken_().slice(0, 10);
  var sh = db_().getSheetByName(SH.USERS);
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === 'admin') {
      var salt = randomToken_();
      sh.getRange(i + 1, 5, 1, 4).setValues([[salt, hashPw_(temp, salt), 'TRUE', 'TRUE']]);
      audit_('system', 'RESET_ADMIN', 'Reset password admin dari editor');
      Logger.log('Password sementara admin: ' + temp);
      return;
    }
  }
  Logger.log('Akun admin tidak ditemukan.');
}

/* =========================================================================
 * API — AUTENTIKASI
 * ========================================================================= */
function apiLogin(username, password) {
  return safe_(function () {
    username = String(username || '').trim().toLowerCase();
    password = String(password || '');
    if (!username || !password) throw userErr_('Username dan password wajib diisi.');
    var cache = CacheService.getScriptCache();
    var failKey = 'fail_' + username;
    var fails = Number(cache.get(failKey) || 0);
    if (fails >= MAX_FAIL) throw userErr_('Akun dikunci sementara karena terlalu banyak percobaan. Coba lagi dalam 15 menit.');
    var gfail = Number(cache.get('gfail') || 0);
    if (gfail >= GLOBAL_MAX_FAIL) throw userErr_('Terlalu banyak percobaan masuk yang gagal. Layanan login dijeda 10 menit.');

    var u = findUser_(username);
    var ok = u && isTrue_(u.active) && constEq_(hashPw_(password, u.salt), u.hash);
    if (!ok) {
      cache.put(failKey, String(fails + 1), LOCK_SECONDS);
      cache.put('gfail', String(gfail + 1), 600);
      audit_(username, 'LOGIN_GAGAL', 'Percobaan ke-' + (fails + 1));
      throw userErr_('Username atau password salah.');
    }
    cache.remove(failKey);

    // OTP wajib, kecuali admin menonaktifkannya sementara (otomatis aktif kembali saat batas waktu habis).
    if (otpPausedUntil_() > Date.now()) {
      audit_(u.username, 'LOGIN_TANPA_OTP', 'OTP sedang dinonaktifkan sementara');
      return startSession_(u);
    }
    if (!u.email) throw userErr_('Akun ini belum memiliki email untuk kode verifikasi. Hubungi admin.');
    {
      var code = String(1000000 + (parseInt(randomToken_().slice(0, 8), 16) % 1000000)).slice(1);
      var ticket = randomToken_();
      cache.put('otp_' + ticket, JSON.stringify({ u: u.username, h: hashPw_(code, ticket), t: 0 }), OTP_SECONDS);
      MailApp.sendEmail({
        to: u.email,
        subject: '[' + APP_NAME + '] Kode masuk: ' + code,
        body: 'Kode masuk Anda: ' + code + '\n\nBerlaku 5 menit. Jangan berikan kode ini kepada siapa pun.\n' +
          'Jika Anda tidak sedang masuk ke ' + APP_NAME + ', abaikan email ini dan segera hubungi admin.'
      });
      return { otpRequired: true, ticket: ticket, email: maskEmail_(u.email) };
    }
  });
}

function apiVerifyOtp(ticket, code) {
  return safe_(function () {
    var cache = CacheService.getScriptCache();
    var raw = cache.get('otp_' + ticket);
    if (!raw) throw userErr_('Kode sudah kedaluwarsa. Silakan masuk ulang.');
    var o = JSON.parse(raw);
    if (!constEq_(hashPw_(String(code || '').trim(), ticket), o.h)) {
      o.t++;
      if (o.t >= 5) { cache.remove('otp_' + ticket); audit_(o.u, 'OTP_GAGAL', '5x salah, tiket dibatalkan'); throw userErr_('Terlalu banyak kode salah. Silakan masuk ulang.'); }
      cache.put('otp_' + ticket, JSON.stringify(o), OTP_SECONDS);
      throw userErr_('Kode salah.');
    }
    cache.remove('otp_' + ticket);
    var u = findUser_(o.u);
    if (!u || !isTrue_(u.active)) throw userErr_('Akun tidak aktif.');
    return startSession_(u);
  });
}

function apiLogout(token) {
  return safe_(function () {
    var s = readSession_(token);
    if (s) audit_(s.u, 'LOGOUT', '');
    CacheService.getScriptCache().remove('sess_' + token);
    return true;
  });
}

function apiChangePassword(token, oldPw, newPw) {
  return guard_(token, ROLES, function (s) {
    var u = findUser_(s.u);
    if (!constEq_(hashPw_(String(oldPw || ''), u.salt), u.hash)) throw userErr_('Password lama salah.');
    validatePw_(newPw, u.username);
    var salt = randomToken_();
    updateUserFields_(u.username, { salt: salt, hash: hashPw_(newPw, salt), must_change: 'FALSE' });
    audit_(s.u, 'GANTI_PASSWORD', '');
    s.mc = false; putSession_(token, s);
    return true;
  }, true);
}

/* =========================================================================
 * API — DASHBOARD
 * ========================================================================= */
function apiGetMeta(token) {
  return guard_(token, ROLES, function (s) {
    var cfg = getConfig_();
    var recs = readRecords_();
    var imports = readImports_();
    var last = imports.length ? imports[imports.length - 1] : null;
    return {
      user: { username: s.u, nama: s.n, role: s.r },
      satker: cfg.NAMA_SATKER,
      total: recs.length,
      lastImport: last ? { waktu: last.waktu, oleh: last.oleh, jumlah: last.jumlah } : null,
      options: buildOptions_(recs)
    };
  });
}

function apiGetDashboard(token, filters) {
  return guard_(token, ROLES, function (s) {
    var cfg = getConfig_();
    var recs = applyFilters_(readRecords_(), filters || {});
    var minN = s.r === 'PIMPINAN' ? Number(cfg.MIN_N_PIMPINAN || 3) : 0;
    if (minN && recs.length > 0 && recs.length < minN) {
      return { suppressed: true, minN: minN, n: null };
    }
    var dash = computeDashboard_(recs, new Date(), cfg);
    dash.trend = readImports_().slice(-12).map(function (r) { return { waktu: r.waktu, jumlah: Number(r.jumlah) }; });
    if (s.r === 'PIMPINAN') { delete dash.lists; }
    else dash.lists = maskLists_(dash.lists, s.r, cfg);
    return dash;
  });
}

function apiGetDetail(token, filters, query) {
  return guard_(token, ['ADMIN', 'PENGELOLA'], function (s) {
    var cfg = getConfig_();
    var now = new Date();
    var recs = applyFilters_(readRecords_(), filters || {});
    var q = String(query || '').trim().toUpperCase();
    if (q) recs = recs.filter(function (r) { return (r.nama + ' ' + r.nip + ' ' + r.jabatan + ' ' + r.unit_kerja).toUpperCase().indexOf(q) >= 0; });
    var mask = s.r !== 'ADMIN' && isTrue_(cfg.MASK_NIP_PENGELOLA);
    var rows = recs.map(function (r) {
      var d = derive_(r, now, cfg);
      return {
        nip: mask ? maskNip_(r.nip) : r.nip, nama: r.nama, status: r.status + (r.kedudukan && r.kedudukan !== 'Aktif' ? ' · ' + r.kedudukan : ''), golongan: r.golongan || '',
        kelas: r.kelas_jabatan,
        jabatan: r.jabatan, jenis_jabatan: r.jenis_jabatan, pendidikan: r.pendidikan + (r.jurusan ? ' – ' + r.jurusan : ''),
        unit_kerja: r.unit_kerja, usia: d.usia, masa_kerja: d.mkText, tmt_pensiun: d.tmtPensiun ? fmtMonth_(d.tmtPensiun) : ''
      };
    });
    rows.sort(function (a, b) { return a.nama.localeCompare(b.nama); });
    audit_(s.u, 'LIHAT_DAFTAR', 'Daftar pegawai (' + rows.length + ' baris)' + (q ? ', pencarian' : ''));
    return { rows: rows.slice(0, 2000), total: rows.length, masked: mask };
  });
}

/* =========================================================================
 * API — IMPOR (ADMIN)
 * ========================================================================= */
/**
 * rows: array objek berkunci FIELDS (sudah dipetakan di browser). Server tetap
 * memvalidasi & menormalisasi ulang — data dari klien tidak dipercaya mentah.
 */
function apiImport(token, rows, fileName) {
  return guard_(token, ['ADMIN'], function (s) {
    if (!Array.isArray(rows) || !rows.length) throw userErr_('Tidak ada baris data.');
    if (rows.length > 20000) throw userErr_('Terlalu banyak baris (maks 20.000).');
    var warnings = [];
    var seen = {};
    var clean = [];
    rows.forEach(function (raw, i) {
      var r = normalizeRecord_(raw);
      if (!r.nama && !r.nip) return; // baris kosong
      if (r.nip) {
        if (seen[r.nip]) { warnings.push('NIP ganda dilewati (baris ' + (i + 1) + ')'); return; }
        seen[r.nip] = true;
      }
      clean.push(r);
    });
    if (!clean.length) throw userErr_('Tidak ada baris valid setelah validasi.');

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sh = db_().getSheetByName(SH.DATA);
      sh.clearContents();
      var values = [FIELDS].concat(clean.map(function (r) { return FIELDS.map(function (f) { return r[f] || ''; }); }));
      sh.getRange(DATA_COLS).setNumberFormat('@');
      sh.getRange(1, 1, values.length, FIELDS.length).setValues(values);
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }

    var c = countBy_(clean, 'status'), g = countBy_(clean, 'jk');
    var missing = qualityCounts_(clean);
    Object.keys(missing).forEach(function (k) { if (missing[k] && missing[k] < clean.length) warnings.push(missing[k] + ' baris tanpa ' + k); });
    db_().getSheetByName(SH.IMPORTS).appendRow([new Date(), s.u, String(fileName || '').slice(0, 120), clean.length,
      c.PNS || 0, c.CPNS || 0, c.PPPK || 0, (c['Non-ASN'] || 0) + (c[UNKNOWN] || 0), g.L || 0, g.P || 0, warnings.slice(0, 5).join('; ')]);
    audit_(s.u, 'IMPOR_DATA', clean.length + ' baris dari ' + String(fileName || '-').slice(0, 80));
    var konflik = 0;
    try { readRecords_().forEach(function (r) { if (r._konflik && r._konflik.length) konflik++; }); } catch (e) { konflik = 0; }
    return { imported: clean.length, warnings: warnings.slice(0, 50), konflik: konflik };
  });
}

/** Catat setiap cetak/unduh laporan di log audit (laporan dibuat di browser, bukan di server). */
function apiLogReport(token, format, info) {
  return guard_(token, ROLES, function (s) {
    var fmt = format === 'docx' ? 'Word' : format === 'xlsx' ? 'Excel' : format === 'png' ? 'Gambar PNG' : format === 'svg' ? 'Gambar SVG' : 'PDF';
    var withNames = info && info.names && s.r !== 'PIMPINAN';
    audit_(s.u, 'CETAK_LAPORAN', fmt + (withNames ? ' + daftar nama' : '') + (info && info.filter ? ' | filter: ' + String(info.filter).slice(0, 120) : ''));
    return { allowNames: s.r !== 'PIMPINAN' };
  });
}

function apiDeleteAllData(token, confirmText) {
  return guard_(token, ['ADMIN'], function (s) {
    if (confirmText !== 'HAPUS') throw userErr_('Ketik HAPUS untuk konfirmasi.');
    var sh = db_().getSheetByName(SH.DATA);
    sh.clearContents();
    sh.getRange(1, 1, 1, FIELDS.length).setValues([FIELDS]);
    audit_(s.u, 'HAPUS_SEMUA_DATA', '');
    return true;
  });
}

/* =========================================================================
 * API — PENGGUNA, AUDIT, PENGATURAN (ADMIN)
 * ========================================================================= */
function apiListUsers(token) {
  return guard_(token, ['ADMIN'], function () {
    return getUsers_().map(function (u) {
      return { username: u.username, nama: u.nama, email: u.email, role: u.role, active: isTrue_(u.active), last_login: u.last_login ? fmtDateTime_(u.last_login) : '' };
    });
  });
}

function apiSaveUser(token, data) {
  return guard_(token, ['ADMIN'], function (s) {
    var username = String(data.username || '').trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,32}$/.test(username)) throw userErr_('Username 3–32 karakter: huruf kecil, angka, titik, garis bawah, strip.');
    if (ROLES.indexOf(data.role) < 0) throw userErr_('Peran tidak valid.');
    var email = String(data.email || '').trim();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw userErr_('Email wajib diisi dengan format yang benar (dipakai untuk kode OTP).');
    var exist = findUser_(username);
    if (exist) {
      if (username === s.u && (data.role !== 'ADMIN' || data.active === false)) throw userErr_('Anda tidak dapat menurunkan peran / menonaktifkan akun sendiri.');
      updateUserFields_(username, { nama: String(data.nama || '').slice(0, 80), email: email, role: data.role, active: data.active === false ? 'FALSE' : 'TRUE' });
      if (data.active === false) killSessionsOf_(username);
      audit_(s.u, 'UBAH_PENGGUNA', username + ' → ' + data.role + (data.active === false ? ' (nonaktif)' : ''));
      return { ok: true };
    }
    var temp = 'Tmp-' + randomToken_().slice(0, 10);
    createUser_({ username: username, nama: String(data.nama || '').slice(0, 80), email: email, role: data.role }, temp, true);
    audit_(s.u, 'TAMBAH_PENGGUNA', username + ' (' + data.role + ')');
    return { ok: true, tempPassword: temp };
  });
}

function apiResetPassword(token, username) {
  return guard_(token, ['ADMIN'], function (s) {
    var u = findUser_(username);
    if (!u) throw userErr_('Pengguna tidak ditemukan.');
    var temp = 'Tmp-' + randomToken_().slice(0, 10);
    var salt = randomToken_();
    updateUserFields_(u.username, { salt: salt, hash: hashPw_(temp, salt), must_change: 'TRUE' });
    killSessionsOf_(u.username);
    CacheService.getScriptCache().remove('fail_' + u.username);
    audit_(s.u, 'RESET_PASSWORD', u.username);
    return { tempPassword: temp };
  });
}

function apiGetAudit(token) {
  return guard_(token, ['ADMIN'], function () {
    var sh = db_().getSheetByName(SH.AUDIT);
    var n = sh.getLastRow();
    if (n < 2) return [];
    var start = Math.max(2, n - 299);
    return sh.getRange(start, 1, n - start + 1, 4).getValues().reverse().map(function (r) {
      return { waktu: fmtDateTime_(r[0]), username: r[1], aksi: r[2], ket: r[3] };
    });
  });
}

function apiGetImports(token) {
  return guard_(token, ['ADMIN'], function () {
    return readImports_().reverse().map(function (r) { return { waktu: fmtDateTime_(r.tgl), oleh: r.oleh, file: String(r.nama_file), jumlah: Number(r.jumlah), peringatan: String(r.peringatan || '') }; });
  });
}

function apiGetConfig(token) {
  return guard_(token, ['ADMIN'], function () {
    var c = getConfig_();
    var until = otpPausedUntil_();
    c.otpPaused = until > Date.now();
    c.otpPausedUntil = c.otpPaused ? fmtDateTime_(new Date(until)) : '';
    return c;
  });
}

/** Nonaktifkan OTP sementara (hours 1–72) atau aktifkan kembali sekarang (hours 0). Hanya ADMIN, tercatat di audit. */
function apiSetOtpPause(token, hours) {
  return guard_(token, ['ADMIN'], function (s) {
    var hrs = Number(hours);
    var props = PropertiesService.getScriptProperties();
    if (!hrs) {
      props.deleteProperty('OTP_OFF_UNTIL');
      audit_(s.u, 'OTP_DIAKTIFKAN', 'OTP diaktifkan kembali');
      return { paused: false, until: '' };
    }
    if (!(hrs >= 1 && hrs <= 24)) throw userErr_('Durasi 1–24 jam.');
    var until = Date.now() + hrs * 3600000;
    props.setProperty('OTP_OFF_UNTIL', String(until));
    audit_(s.u, 'OTP_DINONAKTIFKAN', 'Selama ' + hrs + ' jam, sampai ' + fmtDateTime_(new Date(until)));
    return { paused: true, until: fmtDateTime_(new Date(until)) };
  });
}

function otpPausedUntil_() {
  var v = Number(PropertiesService.getScriptProperties().getProperty('OTP_OFF_UNTIL') || 0);
  if (v && v <= Date.now()) { PropertiesService.getScriptProperties().deleteProperty('OTP_OFF_UNTIL'); return 0; }
  if (v > Date.now() + 24 * 3600000) { v = Date.now() + 24 * 3600000; PropertiesService.getScriptProperties().setProperty('OTP_OFF_UNTIL', String(v)); } // batas maksimal 24 jam
  return v;
}

function apiSaveConfig(token, cfg) {
  return guard_(token, ['ADMIN'], function (s) {
    var sh = db_().getSheetByName(SH.CONFIG);
    var rows = sh.getDataRange().getValues();
    var allowed = Object.keys(DEFAULT_CONFIG);
    var changed = [];
    allowed.forEach(function (k) {
      if (!(k in cfg)) return;
      var v = String(cfg[k]).slice(0, 120);
      if (k === 'SESSION_MINUTES' && !(Number(v) >= 5 && Number(v) <= 360)) throw userErr_('Durasi sesi 5–360 menit.');
      if (k === 'MIN_N_PIMPINAN' && !(Number(v) >= 0 && Number(v) <= 20)) throw userErr_('Batas minimum 0–20.');
      if (k === 'BUP_DEFAULT' && !(Number(v) >= 50 && Number(v) <= 70)) throw userErr_('BUP 50–70.');
      for (var i = 1; i < rows.length; i++) if (rows[i][0] === k) { if (String(rows[i][1]) !== v) { sh.getRange(i + 1, 2).setValue(v); changed.push(k); } return; }
      sh.appendRow([k, v]); changed.push(k);
    });
    audit_(s.u, 'UBAH_PENGATURAN', changed.join(', '));
    return getConfig_();
  });
}

/* =========================================================================
 * PETA JABATAN — Kepmen Diktisaintek Nomor 181/M/KEP/2026 (12 Agustus 2026),
 * Lampiran F.2 Direktorat Pembelajaran dan Kemahasiswaan.
 * Kolom: [nama jabatan, kelas, B (bezetting menurut SK), K (kebutuhan)]
 * ========================================================================= */
var PETA_SK = { nomor: '181/M/KEP/2026', tanggal: '12 Agustus 2026', unitKerja: 'Direktorat Pembelajaran dan Kemahasiswaan' };
var PETA_UNITS = [
  { kode: 'DIR', nama: 'Direktur (jabatan pimpinan)', rows: [['Direktur Pembelajaran dan Kemahasiswaan', 15, 1, 1, 'JPT']] },
  { kode: 'JF', nama: 'Kelompok Jabatan Fungsional', rows: [
    ['Analis Kebijakan Ahli Madya', 12, 2, 4], ['Pengembang Teknologi Pembelajaran Ahli Madya', 12, 0, 1], ['Perencana Ahli Madya', 12, 0, 1],
    ['Analis Kebijakan Ahli Muda', 10, 2, 6], ['Pengembang Teknologi Pembelajaran Ahli Muda', 10, 3, 3], ['Analis Pengelolaan Keuangan APBN Ahli Muda', 10, 0, 1],
    ['Analis Kerja Sama Ahli Muda', 10, 0, 2], ['Perencana Ahli Muda', 10, 0, 2], ['Pranata Komputer Ahli Muda', 9, 1, 1],
    ['Pranata Komputer Ahli Pertama', 8, 1, 1], ['Analis Pengelolaan Keuangan APBN Ahli Pertama', 8, 0, 3], ['Analis Kebijakan Ahli Pertama', 8, 1, 3],
    ['Pengembang Teknologi Pembelajaran Ahli Pertama', 8, 3, 4], ['Perencana Ahli Pertama', 8, 2, 2], ['Analis Kerja Sama Ahli Pertama', 8, 0, 3]] },
  { kode: 'PM', nama: 'Subdirektorat Penjaminan Mutu', rows: [
    ['Kepala Subdirektorat Penjaminan Mutu', 12, 1, 1, 'Administrator'],
    ['Analis Kebijakan Ahli Muda', 10, 1, 3], ['Analis Kebijakan Ahli Pertama', 8, 0, 2], ['Pranata Komputer Ahli Pertama', 8, 1, 1],
    ['Pengembang Teknologi Pembelajaran Ahli Pertama', 8, 0, 1], ['Penelaah Teknis Kebijakan', 7, 4, 5], ['Penata Layanan Operasional', 7, 2, 2],
    ['Pengolah Data dan Informasi', 6, 8, 12], ['Pengelola Layanan Operasional', 6, 1, 1], ['Pengadministrasi Perkantoran', 5, 6, 6],
    ['Operator Layanan Operasional', 5, 0, 1]] },
  { kode: 'TU', nama: 'Subbagian Tata Usaha', rows: [
    ['Kepala Subbagian Tata Usaha', 9, 1, 1, 'Pengawas'],
    ['Pranata Keuangan APBN Mahir', 8, 1, 4], ['Analis Anggaran Ahli Pertama', 8, 0, 1], ['Analis SDM Aparatur Ahli Pertama', 8, 0, 1],
    ['Pranata SDM Aparatur Penyelia', 8, 0, 1], ['Arsiparis Ahli Pertama', 8, 0, 1], ['Arsiparis Penyelia', 8, 0, 2],
    ['Pranata Keuangan APBN Terampil', 7, 1, 3], ['Pranata SDM Aparatur Mahir', 7, 0, 2], ['Arsiparis Mahir', 7, 0, 1],
    ['Penata Laksana Barang Terampil', 7, 1, 1], ['Penelaah Teknis Kebijakan', 7, 16, 17], ['Penata Layanan Operasional', 7, 4, 4],
    ['Pranata SDM Aparatur Terampil', 6, 0, 3], ['Arsiparis Terampil', 6, 1, 1], ['Pengolah Data dan Informasi', 6, 5, 9],
    ['Pengelola Layanan Operasional', 6, 3, 5], ['Pengelola Keprotokolan', 6, 0, 1], ['Pengadministrasi Perkantoran', 5, 15, 15],
    ['Operator Layanan Operasional', 5, 0, 1], ['Pengelola Umum Operasional', 1, 1, 1]] }
];

/* ---------- Pembaruan formasi (persetujuan instansi pembina / KemenPANRB) ---------- */
var FORMASI_SHEET = 'FORMASI_UPDATE';
var FORMASI_HEADERS = ['jabatan', 'kelas', 'kebutuhan', 'nomor_surat', 'tanggal_surat', 'instansi', 'keterangan', 'diubah_oleh', 'waktu'];
var FORMASI_SEED = [
  ['Analis Kebijakan Ahli Madya', 12, 3], ['Analis Kebijakan Ahli Muda', 10, 6], ['Analis Kebijakan Ahli Pertama', 8, 7]
].map(function (r) {
  return [r[0], r[1], r[2], 'B/5676/M.SM.01.00/2026', '17 November 2026', 'Kementerian PANRB',
    'Persetujuan Kebutuhan JF di Lingkungan Kemdiktisaintek; sebaran JF Analis Kebijakan unit Direktorat Pembelajaran dan Kemahasiswaan', 'system', new Date()];
});

function formasiSheet_() {
  var ss = db_(), sh = ss.getSheetByName(FORMASI_SHEET);
  if (!sh) {
    sh = ensureSheet_(ss, FORMASI_SHEET, FORMASI_HEADERS);
    if (FORMASI_SEED.length) sh.getRange(2, 1, FORMASI_SEED.length, FORMASI_HEADERS.length).setValues(FORMASI_SEED);
  }
  return sh;
}

function getFormasiUpdates_() {
  var v = formasiSheet_().getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    var o = {}; FORMASI_HEADERS.forEach(function (h, j) { o[h] = v[i][j]; });
    o.kelas = Number(o.kelas) || 0; o.kebutuhan = Number(o.kebutuhan) || 0;
    o.waktu = o.waktu ? fmtDateTime_(o.waktu) : '';
    o.jabatan = String(o.jabatan); o.nomor_surat = String(o.nomor_surat || ''); o.tanggal_surat = String(o.tanggal_surat || '');
    o.instansi = String(o.instansi || ''); o.keterangan = String(o.keterangan || ''); o.diubah_oleh = String(o.diubah_oleh || '');
    out.push(o);
  }
  return out;
}

var PETA_EDITORS = ['ADMIN', 'PENGELOLA']; // boleh memutakhirkan peta jabatan & landasan perubahannya

function apiSaveFormasi(token, d) {
  return guard_(token, PETA_EDITORS, function (s) {
    var jab = intiJabatan_(String(d.jabatan || '')).slice(0, 120);
    if (!jab) throw userErr_('Nama jabatan wajib diisi.');
    var k = Number(d.kebutuhan), kelas = Number(d.kelas);
    if (!(k >= 0 && k <= 999 && Math.floor(k) === k)) throw userErr_('Kebutuhan harus bilangan bulat 0–999.');
    if (!(kelas >= 1 && kelas <= 17)) throw userErr_('Kelas jabatan 1–17.');
    if (!String(d.nomor_surat || '').trim()) throw userErr_('Nomor surat dasar wajib diisi.');
    var row = [jab, kelas, k, String(d.nomor_surat).slice(0, 80), String(d.tanggal_surat || '').slice(0, 40), String(d.instansi || '').slice(0, 80),
      String(d.keterangan || '').slice(0, 200), s.u, new Date()];
    var sh = formasiSheet_(), v = sh.getDataRange().getValues(), key = jabKey_(jab);
    for (var i = 1; i < v.length; i++) if (jabKey_(v[i][0]) === key) {
      sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      audit_(s.u, 'UBAH_FORMASI', jab + ' → ' + k + ' (' + row[3] + ')');
      return getFormasiUpdates_();
    }
    sh.appendRow(row);
    audit_(s.u, 'TAMBAH_FORMASI', jab + ' → ' + k + ' (' + row[3] + ')');
    return getFormasiUpdates_();
  });
}

function apiDeleteFormasi(token, jabatan) {
  return guard_(token, PETA_EDITORS, function (s) {
    var sh = formasiSheet_(), v = sh.getDataRange().getValues(), key = jabKey_(jabatan);
    for (var i = v.length - 1; i >= 1; i--) if (jabKey_(v[i][0]) === key) {
      sh.deleteRow(i + 1);
      audit_(s.u, 'HAPUS_FORMASI', String(jabatan).slice(0, 120) + ' (kembali ke SK)');
    }
    return getFormasiUpdates_();
  });
}

/** Ubah landasan (surat dasar) untuk semua pembaruan formasi yang memakai nomor surat `lama`. */
function apiSaveLandasan(token, lama, d) {
  return guard_(token, PETA_EDITORS, function (s) {
    lama = String(lama || '').trim(); d = d || {};
    var nomor = String(d.nomor_surat || '').trim().slice(0, 80);
    if (!lama) throw userErr_('Landasan yang diubah tidak dikenali.');
    if (!nomor) throw userErr_('Nomor surat dasar wajib diisi.');
    var tgl = String(d.tanggal_surat || '').trim().slice(0, 40), ins = String(d.instansi || '').trim().slice(0, 80), ket = String(d.keterangan || '').trim().slice(0, 200);
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var sh = formasiSheet_(), v = sh.getDataRange().getValues(), n = 0;
      for (var i = 1; i < v.length; i++) if (v[i][0] && String(v[i][3]).trim() === lama) {
        sh.getRange(i + 1, 4, 1, 6).setValues([[nomor, tgl, ins, d.keterangan == null ? v[i][6] : ket, s.u, new Date()]]); n++;
      }
      if (!n) throw userErr_('Tidak ada pembaruan formasi dengan surat dasar ' + lama + '.');
    } finally { lock.releaseLock(); }
    audit_(s.u, 'UBAH_LANDASAN_PETA', lama + (lama !== nomor ? ' → ' + nomor : '') + ' · ' + n + ' jabatan');
    return getFormasiUpdates_();
  });
}

/** Hapus satu landasan beserta seluruh perubahan kebutuhan yang didasarkan padanya (kembali ke angka SK). */
function apiDeleteLandasan(token, nomor) {
  return guard_(token, PETA_EDITORS, function (s) {
    nomor = String(nomor || '').trim(); var n = 0;
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var sh = formasiSheet_(), v = sh.getDataRange().getValues();
      for (var i = v.length - 1; i >= 1; i--) if (v[i][0] && String(v[i][3]).trim() === nomor) { sh.deleteRow(i + 1); n++; }
    } finally { lock.releaseLock(); }
    if (!n) throw userErr_('Landasan tidak ditemukan.');
    audit_(s.u, 'HAPUS_LANDASAN_PETA', nomor + ' · ' + n + ' jabatan kembali ke SK');
    return getFormasiUpdates_();
  });
}

/** Kebutuhan per unit per jabatan, setelah pembaruan formasi diterapkan.
 *  Selisih terhadap SK ditambahkan/dikurangkan mulai dari Kelompok Jabatan Fungsional. */
function unitKebutuhan_(updates) {
  var uk = {}, extra = [];
  PETA_UNITS.forEach(function (u) { u.rows.forEach(function (row) { var k = jabKey_(row[0]); (uk[k] = uk[k] || {})[u.kode] = (uk[k][u.kode] || 0) + row[3]; }); });
  (updates || []).forEach(function (up) {
    var key = jabKey_(up.jabatan);
    if (!uk[key]) { uk[key] = { JF: up.kebutuhan }; extra.push(up); return; }
    var cur = 0; Object.keys(uk[key]).forEach(function (c) { cur += uk[key][c]; });
    var delta = up.kebutuhan - cur;
    var order = ['JF'].concat(Object.keys(uk[key]).filter(function (c) { return c !== 'JF'; }));
    if (delta > 0) { var tgt = uk[key].JF != null ? 'JF' : order.filter(function (c) { return uk[key][c] != null; })[0]; uk[key][tgt] += delta; }
    while (delta < 0) {
      var c = order.filter(function (x) { return uk[key][x] > 0; })[0];
      if (!c) break;
      uk[key][c]--; delta++;
    }
  });
  return { uk: uk, extra: extra };
}

/** Kunci pencocokan nama jabatan: abaikan huruf besar/kecil, tanda baca, "pada <unit>", dan SDM = Sumber Daya Manusia. */
function jabKey_(s) {
  return String(s || '').toLowerCase().replace(/\s+pada\s+.*$/, '').replace(/\bkasubdit\b/g, 'kepala subdirektorat').replace(/\bkasubbag\b/g, 'kepala subbagian').replace(/\bkabag\b/g, 'kepala bagian')
    .replace(/sumber\s+daya\s+manusia/g, 'sdm').replace(/anggaran pendapatan dan belanja negara/g, 'apbn')
    .replace(/[^a-z0-9]/g, '');
}

/** Petunjuk unit dari teks jabatan/unit kerja: PM = Subdit Penjaminan Mutu, TU = Subbag Tata Usaha. */
function unitHint_(r) {
  var t = [r.jabatan, r.unit_kerja, r.unor_induk].join(' ');
  if (/penjaminan\s+mutu/i.test(t)) return 'PM';
  if (/tata\s+usaha|\bsubbag(ian)?\s+tu\b/i.test(t)) return 'TU';
  if (/kelompok\s+jabatan\s+fungsional/i.test(t)) return 'JF';
  return '';
}

/** Susun data bagan per unit. Pegawai dengan petunjuk unit ditempatkan di unitnya; sisanya dialokasikan
 *  otomatis mengisi kebutuhan unit sesuai urutan SK, kelebihan ke unit dengan kebutuhan terbesar. */
function buildBagan_(map, UK) {
  var alokasi = 0, per = {}; // per[key][unitKode] = b
  var ukOf = function (key, kode, def) { return UK && UK.uk[key] && UK.uk[key][kode] != null ? UK.uk[key][kode] : def; };
  Object.keys(map).forEach(function (key) {
    var m = map[key], units = [];
    PETA_UNITS.forEach(function (u) { u.rows.forEach(function (row) { if (jabKey_(row[0]) === key) units.push({ kode: u.kode, k: ukOf(key, u.kode, row[3]), b: 0 }); }); });
    if (!units.length) units.push({ kode: 'JF', k: m.k, b: 0 });
    var pending = [];
    m.pegawai.forEach(function (p) {
      var u = units.filter(function (x) { return x.kode === p._unit; })[0] || (units.length === 1 ? units[0] : null);
      if (u) u.b++; else pending.push(p);
    });
    pending.forEach(function () {
      var u = units.filter(function (x) { return x.b < x.k; })[0] || units.slice().sort(function (a, b) { return b.k - a.k; })[0];
      u.b++; alokasi++;
    });
    per[key] = {}; units.forEach(function (u) { per[key][u.kode] = u.b; });
  });
  var out = PETA_UNITS.map(function (u) {
    var rows = u.rows.map(function (row) {
      var key = jabKey_(row[0]);
      return { nama: row[0], kelas: row[1], bSk: row[2], k: ukOf(key, u.kode, row[3]), kSk: row[3], b: (per[key] && per[key][u.kode]) || 0, head: !!row[4], level: row[4] || '',
        upd: ukOf(key, u.kode, row[3]) !== row[3] };
    });
    if (u.kode === 'JF' && UK) UK.extra.forEach(function (up) {
      var key = jabKey_(up.jabatan);
      rows.push({ nama: up.jabatan, kelas: up.kelas, bSk: 0, k: up.kebutuhan, kSk: 0, b: (per[key] && per[key].JF) || 0, head: false, level: '', upd: true });
    });
    rows = rows.filter(function (r) { return r.head || r.k > 0 || r.b > 0; });
    return { kode: u.kode, nama: u.nama, rows: rows };
  });
  return { units: out, alokasi: alokasi };
}

function apiGetPetaJabatan(token, basis) {
  return guard_(token, ROLES, function (s) {
    var updatesAll = getFormasiUpdates_();
    var useUpd = basis !== 'sk';
    var updates = useUpd ? updatesAll : [];
    var UK = unitKebutuhan_(updates);
    var cfg = getConfig_();
    var all = readRecords_();
    // Hanya pegawai Direktorat Belmawa bila data memuat beberapa satker
    var isBel = function (r) { return /pembelajaran dan kemahasiswaan|belmawa/i.test([r.satker, r.eselon1, r.unit_kerja, r.unor_induk].join(' ')); };
    var anyBel = all.some(isBel);
    var recs = anyBel ? all.filter(isBel) : all;
    var showNames = s.r !== 'PIMPINAN';
    var mask = s.r !== 'ADMIN' && isTrue_(cfg.MASK_NIP_PENGELOLA);

    // Gabungkan kebutuhan per jabatan (lintas unit)
    var map = {}, order = [];
    PETA_UNITS.forEach(function (u) {
      u.rows.forEach(function (row) {
        var k = jabKey_(row[0]);
        if (!map[k]) {
          var jenis = row[4] || (JF_JENJANG_RE.test(row[0]) ? 'Fungsional' : 'Pelaksana');
          map[k] = { nama: row[0], kelas: row[1], jenis: jenis, kelompok: row[4] ? 'Struktural' : jenis, k: 0, bSk: 0, units: [], pegawai: [] };
          order.push(k);
        }
        map[k].k += row[3]; map[k].bSk += row[2];
        map[k].units.push({ unit: u.nama, k: row[3], b: row[2] });
      });
    });

    // Terapkan pembaruan formasi
    var updByKey = {};
    updates.forEach(function (up) {
      var key = jabKey_(up.jabatan); updByKey[key] = up;
      if (!map[key]) {
        map[key] = { nama: up.jabatan, kelas: up.kelas, jenis: JF_JENJANG_RE.test(up.jabatan) ? 'Fungsional' : 'Pelaksana', kelompok: JF_JENJANG_RE.test(up.jabatan) ? 'Fungsional' : 'Pelaksana',
          k: 0, bSk: 0, units: [{ unit: 'Kelompok Jabatan Fungsional', k: 0, b: 0 }], pegawai: [], baru: true };
        order.push(key);
      }
      var m = map[key];
      m.kSk = m.k; m.k = up.kebutuhan;
      m.update = { nomor: up.nomor_surat, tanggal: up.tanggal_surat, instansi: up.instansi };
      var uk = UK.uk[key] || {};
      m.units = m.units.map(function (u) { var kode = PETA_UNITS.filter(function (x) { return x.nama === u.unit; })[0].kode; return { unit: u.unit, k: uk[kode] || 0, b: u.b }; });
    });

    var outside = [], alihDaya = 0;
    recs.forEach(function (r) {
      if (isAlihDaya_(r)) { alihDaya++; return; }
      var key = jabKey_(intiJabatan_(r.jabatan));
      var p = { nama: r.nama, nip: mask ? maskNip_(r.nip) : r.nip, golongan: r.golongan, kelas: r.kelas_jabatan, jabatan: jabFull_(r), kedudukan: r.kedudukan,
        _unit: unitHint_(r) };
      if (map[key]) map[key].pegawai.push(p); else if (r.jabatan) outside.push(p);
    });

    var bagan = buildBagan_(map, UK), alokasi = bagan.alokasi;
    outside.forEach(function (p) { delete p._unit; });
    var rows = order.map(function (k) {
      var m = map[k];
      var b = m.pegawai.length;
      var kelasBeda = m.pegawai.filter(function (p) { return p.kelas && Number(p.kelas) !== Number(m.kelas); }).length;
      m.pegawai.sort(function (a, c) { return a.nama.localeCompare(c.nama); });
      m.pegawai.forEach(function (p) { delete p._unit; });
      return { nama: m.nama, kelas: m.kelas, jenis: m.jenis, kelompok: m.kelompok, k: m.k, b: b, selisih: b - m.k, bSk: m.bSk, units: m.units,
        kSk: m.kSk, update: m.update, baru: !!m.baru,
        kelasBeda: kelasBeda, pegawai: showNames ? m.pegawai : undefined };
    }).sort(function (a, c) {
      var g = ['Struktural', 'Fungsional', 'Pelaksana'];
      return g.indexOf(a.kelompok) - g.indexOf(c.kelompok) || c.kelas - a.kelas || a.nama.localeCompare(c.nama);
    });

    var kelas = {};
    rows.forEach(function (r) { var o = kelas[r.kelas] = kelas[r.kelas] || { kelas: r.kelas, k: 0, b: 0 }; o.k += r.k; o.b += r.b; });
    audit_(s.u, 'LIHAT_PETA_JABATAN', showNames ? 'dengan nama' : 'agregat');
    var imp = readImports_();
    return {
      sk: PETA_SK, canEdit: PETA_EDITORS.indexOf(s.r) >= 0, rows: rows, perKelas: Object.keys(kelas).map(function (k) { return kelas[k]; }).sort(function (a, b) { return b.kelas - a.kelas; }),
      outside: showNames ? outside.sort(function (a, b) { return a.nama.localeCompare(b.nama); }) : undefined, outsideCount: outside.length, alihDaya: alihDaya,
      bagan: bagan.units, alokasi: alokasi, basis: useUpd ? 'update' : 'sk', updates: updatesAll,
      pegawaiTotal: recs.length, filteredBelmawa: anyBel && recs.length !== all.length, showNames: showNames, masked: mask,
      dataPer: imp.length ? imp[imp.length - 1].waktu : ''
    };
  });
}

/* =========================================================================
 * LAYANAN KEPEGAWAIAN — pemutakhiran pendidikan, KP, KGB, Satyalancana
 * Data pemutakhiran disimpan terpisah (PROFIL_LAYANAN) per NIP sehingga tetap
 * ada walaupun data pegawai diimpor ulang, dan diutamakan atas data impor.
 * ========================================================================= */
var PROFIL_SHEET = 'PROFIL_LAYANAN';
var PROFIL_FIELDS = ['nip', 'pendidikan', 'jurusan', 'tahun_lulus', 'golongan', 'tmt_gol', 'no_sk_kp', 'tmt_kgb', 'no_sk_kgb',
  'slks10', 'slks20', 'slks30', 'diubah_oleh', 'waktu', 'jabatan', 'kelas_jabatan', 'tmt_jabatan', 'no_sk_jabatan',
  'kedudukan', 'bko_tempat', 'no_sk_bko', 'tubel_kategori', 'tubel_mulai', 'tubel_selesai', 'no_sk_tubel', 'impor_snapshot',
  'tgl_lahir', 'alamat', 'no_hp', 'status_kawin', 'jml_anak', 'tmt_purna',
  'tubel_jenjang', 'tubel_prodi', 'tubel_pt', 'tubel_negara', 'tubel_biaya'];
var TUBEL_JENJANG = ['D3', 'D4', 'S1', 'S2', 'S3', 'Profesi', 'Spesialis'];
var KED_LIST = ['Aktif', 'BKO di Tempat Lain', 'Tugas Belajar', 'Purna Tugas'];
var TUBEL_KAT = ['Meninggalkan tugas', 'Tidak meninggalkan tugas'];
/** Kedudukan tampilan: tugas belajar dirinci per kategori. */
function kedTampil_(ked, kat) { return ked === 'Tugas Belajar' && kat ? 'Tugas Belajar (' + kat.toLowerCase() + ')' : ked; }
function kedBase_(k) { k = String(k || ''); return /^Tugas Belajar/.test(k) ? 'Tugas Belajar' : /^BKO/.test(k) ? 'BKO di Tempat Lain' : /^Purna|Pensiun/i.test(k) ? 'Purna Tugas' : k; }
// Kolom yang bisa dimutakhirkan (kolom jabatan ditambahkan di belakang agar baris lama tetap terbaca)
var PROFIL_EDIT = PROFIL_FIELDS.filter(function (f) { return ['nip', 'diubah_oleh', 'waktu', 'impor_snapshot'].indexOf(f) < 0; });
var USULAN_SHEET = 'USULAN_LAYANAN';
var USULAN_FIELDS = ['id', 'jenis', 'nip', 'nama', 'detail', 'target', 'status', 'catatan', 'dibuat_oleh', 'dibuat', 'diubah_oleh', 'diubah'];
var RIWAYAT_SHEET = 'RIWAYAT_PROFIL';
var USULAN_STATUS = ['Diajukan', 'Diproses', 'Selesai', 'Ditolak'];
var SLKS_LEVELS = [10, 20, 30];

function layananSheet_(name, headers) { return ensureSheet_(db_(), name, headers); }

function getProfilMap_() {
  var sh = db_().getSheetByName(PROFIL_SHEET);
  var out = {};
  if (!sh) return out;
  var v = sh.getDataRange().getValues();
  var head = (v[0] || []).map(String);
  var idx = PROFIL_FIELDS.map(function (f, j) { var k = head.indexOf(f); return k >= 0 ? k : j; });
  for (var i = 1; i < v.length; i++) {
    var nip = String(v[i][0] || '').replace(/\D/g, '');
    if (!nip) continue;
    var o = {};
    PROFIL_FIELDS.forEach(function (f, n) {
      var x = v[i][idx[n]];
      if (x instanceof Date) o[f] = f === 'waktu' ? x : isoDate_(x); // jaga-jaga bila Sheets mengubah teks tanggal menjadi Date
      else o[f] = String(x == null ? '' : x);
    });
    o._row = i + 1; out[nip] = o;
  }
  return out;
}

/** ID samaran untuk pegawai (tidak membuka NIP ke peran yang NIP-nya disamarkan). */
function pegId_(nip) {
  var pepper = PropertiesService.getScriptProperties().getProperty('PEPPER') || '';
  return toHex_(Utilities.computeHmacSha256Signature('peg:' + nip, pepper)).slice(0, 20);
}

function kgbInfo_(r, prof, now) {
  // KGB tiap 2 tahun sejak TMT KGB terakhir; bila belum diisi, diperkirakan dari TMT CPNS.
  var base = parseIso_(prof && prof.tmt_kgb), est = false;
  if (!base) {
    var tc = parseIso_(r.tmt_cpns);
    if (!tc) return null;
    var yrs = diffYM_(tc, now).y; var step = Math.floor(yrs / 2) * 2;
    base = new Date(tc.getFullYear() + step, tc.getMonth(), 1); est = true;
  }
  var next = new Date(base.getFullYear() + 2, base.getMonth(), base.getDate());
  while (next < addMonths_(now, -12)) next = new Date(next.getFullYear() + 2, next.getMonth(), next.getDate());
  var days = Math.round((next - now) / 86400000);
  return { next: next, est: est, days: days };
}

function slksInfo_(r, prof, now) {
  var tc = parseIso_(r.tmt_cpns);
  if (!tc) return null;
  var mk = diffYM_(tc, now).y, eligible = [], upcoming = null;
  SLKS_LEVELS.forEach(function (lv) {
    var has = prof && String(prof['slks' + lv] || '').trim();
    if (has) return;
    if (mk >= lv) eligible.push(lv);
    else if (!upcoming) upcoming = { level: lv, tanggal: new Date(tc.getFullYear() + lv, tc.getMonth(), tc.getDate()) };
  });
  return { mk: mk, eligible: eligible, upcoming: upcoming };
}

function apiGetLayanan(token) {
  return guard_(token, ['ADMIN', 'PENGELOLA'], function (s) {
    var cfg = getConfig_(), now = new Date();
    var mask = s.r !== 'ADMIN' && isTrue_(cfg.MASK_NIP_PENGELOLA);
    var prof = getProfilMap_();
    var all = readRecords_(true); // termasuk yang purna tugas (ditandai), agar statusnya dapat dilihat/dikembalikan
    var recs = all.filter(function (r) { return r.nip && (r.status === 'PNS' || r.status === 'CPNS' || r.status === 'PPPK'); });
    var periode = nextKpPeriode_(now);
    // Ulang tahun: semua pegawai (termasuk non-ASN) yang tanggal lahirnya diketahui
    var ultah = [];
    all.forEach(function (r) {
      var t = parseIso_(r.tgl_lahir); if (!t || !r.nama || r._purna) return;
      ultah.push({ nama: r.nama, nip: '', jabatan: r.jabatan ? jabFull_(r) : '', unit: r.unit_kerja && r.unit_kerja !== UNKNOWN ? tidyJab_(r.unit_kerja) : '',
        status: r.status || '', bulan: t.getMonth() + 1, tgl: t.getDate(), thn: t.getFullYear() });
    });
    var KELAS = kelasResmi_();
    var rows = recs.map(function (r) {
      var kp = KELAS[jabKey_(intiJabatan_(r.jabatan))] || '';
      var p = prof[r.nip] || null;
      var pns = r.status === 'PNS';
      var kgb = pns || r.status === 'PPPK' ? kgbInfo_(r, p, now) : null;
      var sl = pns ? slksInfo_(r, p, now) : null;
      var d = derive_(r, now, cfg);
      var lengkap = { pendidikan: !!(r.pendidikan && r.pendidikan !== UNKNOWN), tmt_gol: !!r.tmt_gol, tmt_kgb: !!(p && p.tmt_kgb), slks: !!(p && (p.slks10 || p.slks20 || p.slks30)) || (sl && sl.mk < 10),
        jabatan: !!(r.jabatan && r.kelas_jabatan && r.tmt_jabatan),
        pribadi: !!(r.tgl_lahir && r.alamat && r.no_hp && r.status_kawin && String(r.jml_anak || '') !== '') };
      return {
        id: pegId_(r.nip), nama: r.nama, nip: mask ? maskNip_(r.nip) : r.nip, status: r.status, golongan: r.golongan || '', jabatan: jabFull_(r),
        tgl_lahir: r.tgl_lahir || '', alamat: r.alamat || '', no_hp: mask ? maskHp_(r.no_hp || '') : (r.no_hp || ''), hpMasked: !!(mask && r.no_hp),
        status_kawin: r.status_kawin || '', jml_anak: r.jml_anak == null ? '' : String(r.jml_anak),
        jk: r.jk || '', unit: r.unit_kerja && r.unit_kerja !== UNKNOWN ? tidyJab_(r.unit_kerja) : '', tmt_cpns: r.tmt_cpns || '',
        // kolom yang benar-benar berasal dari pemutakhiran (berbeda dari data impor, atau tidak ada di data impor)
        upd: p ? PROFIL_EDIT.filter(function (f) {
          if (!p[f]) return false;
          if (OVR_FIELDS.indexOf(f) >= 0) return ovrKey_(f, p[f]) !== ovrKey_(f, (r._imp || {})[f]);
          if (PROFIL_SECTIONS.kedudukan.indexOf(f) >= 0) return !!p.kedudukan && ovrKey_('kedudukan', p.kedudukan) !== ovrKey_('kedudukan', (r._imp || {}).kedudukan);
          return true;
        }) : [],
        pendidikan: r.pendidikan === UNKNOWN ? '' : r.pendidikan, jurusan: r.jurusan || '', tahun_lulus: p ? p.tahun_lulus : '',
        tmt_gol: r.tmt_gol || '', no_sk_kp: p ? p.no_sk_kp : '', tmt_kgb: p ? p.tmt_kgb : '', no_sk_kgb: p ? p.no_sk_kgb : '',
        jenis_jabatan: r.jenis_jabatan || '', kelas_jabatan: r.kelas_jabatan || '', kelasPeta: kp ? String(kp) : '', tmt_jabatan: r.tmt_jabatan || '',
        no_sk_jabatan: p ? p.no_sk_jabatan : '',
        konflik: (r._konflik || []).map(function (f) { var hm = function (v) { v = String(v || ''); return f === 'no_hp' && mask ? maskHp_(v) : v; }; return { f: f, label: OVR_LABEL[f], impor: hm(r._imp[f]), profil: hm(p[f]) }; }),
        usia: d.usia, bup: d.bup, tmtPensiun: pns && d.tmtPensiun ? fmtDate_(d.tmtPensiun) : '', tmtPensiunIso: pns && d.tmtPensiun ? isoDate_(d.tmtPensiun) : '',
        pensiunDays: pns && d.tmtPensiun ? Math.round((d.tmtPensiun - now) / 86400000) : null,
        kedudukan: r.kedudukan || '', kedBase: kedBase_(r.kedudukan), kedUpdated: !!(p && p.kedudukan),
        bko_tempat: p ? p.bko_tempat : '', no_sk_bko: p ? p.no_sk_bko : '', tubel_kategori: p ? p.tubel_kategori : '',
        tubel_mulai: p ? p.tubel_mulai : '', tubel_selesai: p ? p.tubel_selesai : '', no_sk_tubel: p ? p.no_sk_tubel : '',
        tubel_jenjang: p ? p.tubel_jenjang : '', tubel_prodi: p ? p.tubel_prodi : '', tubel_pt: p ? p.tubel_pt : '', tubel_negara: p ? p.tubel_negara : '', tubel_biaya: p ? p.tubel_biaya : '',
        purna: !!r._purna, tmt_purna: r.tmt_purna || (p ? p.tmt_purna : '') || '',
        tubelDays: p && p.tubel_selesai && parseIso_(p.tubel_selesai) ? Math.round((parseIso_(p.tubel_selesai) - now) / 86400000) : null, jabUpdated: !!(p && (p.jabatan || p.kelas_jabatan || p.tmt_jabatan)),
        slks10: p ? p.slks10 : '', slks20: p ? p.slks20 : '', slks30: p ? p.slks30 : '',
        masaKerja: d.mkText, mkTahun: d.mkYears,
        kgbNext: kgb ? fmtDate_(kgb.next) : '', kgbNextIso: kgb ? isoDate_(kgb.next) : '', kgbDays: kgb ? kgb.days : null, kgbEst: kgb ? kgb.est : false,
        kpEligible: d.kpEligible, kpNaikKe: d.kpNext, kpPeriode: fmtDate_(periode),
        slksEligible: sl ? sl.eligible : [], slksUpcoming: sl && sl.upcoming ? { level: sl.upcoming.level, tanggal: fmtDate_(sl.upcoming.tanggal) } : null,
        lengkap: lengkap, diubah: p ? (p.diubah_oleh + (p.waktu ? ' · ' + fmtDateTime_(p.waktu) : '')) : ''
      };
    }).sort(function (a, b) { return a.nama.localeCompare(b.nama); });
    var idToName = {}; rows.forEach(function (r) { idToName[r.id] = r.nama; });
    audit_(s.u, 'LIHAT_LAYANAN', rows.length + ' pegawai');
    var jl = {};
    PETA_UNITS.forEach(function (u) { u.rows.forEach(function (row) { jl[row[0]] = KELAS[jabKey_(row[0])] || row[1]; }); });
    recs.forEach(function (r) { var n = intiJabatan_(r.jabatan); if (n && !jl[n]) jl[n] = r.kelas_jabatan || ''; });
    var petaSet = {}; PETA_UNITS.forEach(function (u) { u.rows.forEach(function (row) { petaSet[row[0]] = 1; }); });
    var jabatanList = Object.keys(jl).sort().map(function (n) { return { nama: n, kelas: petaSet[n] ? String(jl[n] || '') : '', peta: !!petaSet[n] }; });
    // Tenaga alih daya / non-ASN aktif (untuk cetak nominatif per status); tanpa NIK/kontak
    var nonAsn = all.filter(function (r) { return !r._purna && recs.indexOf(r) < 0 && r.nama; }).map(function (r) {
      return { nama: r.nama, jabatan: jabFull_(r) || r.jabatan || '', pendidikan: r.pendidikan === UNKNOWN ? '' : (r.pendidikan || ''), jurusan: r.jurusan || '', jk: r.jk || '',
        unit: r.unit_kerja && r.unit_kerja !== UNKNOWN ? tidyJab_(r.unit_kerja) : '', tgl_lahir: r.tgl_lahir || '' };
    });
    return { rows: rows, nonAsn: nonAsn, ultah: ultah, today: isoDate_(now), jabatanList: jabatanList, usulan: getUsulan_(mask), periodeKp: fmtDate_(periode), statusList: USULAN_STATUS, asOf: fmtDate_(now) };
  });
}

function isoDate_(d) { return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate()); }

function findNipById_(id) {
  var recs = readRecords_(true);
  for (var i = 0; i < recs.length; i++) if (recs[i].nip && pegId_(recs[i].nip) === id) return recs[i];
  return null;
}

/** Bagian form pemutakhiran → kolom yang disimpan. Penyimpanan bersifat parsial per bagian. */
var PROFIL_SECTIONS = {
  kedudukan: ['kedudukan', 'bko_tempat', 'no_sk_bko', 'tubel_kategori', 'tubel_mulai', 'tubel_selesai', 'no_sk_tubel', 'tmt_purna',
    'tubel_jenjang', 'tubel_prodi', 'tubel_pt', 'tubel_negara', 'tubel_biaya'],
  jabatan: ['jabatan', 'kelas_jabatan', 'tmt_jabatan', 'no_sk_jabatan'],
  pendidikan: ['pendidikan', 'jurusan', 'tahun_lulus'],
  kp: ['golongan', 'tmt_gol', 'no_sk_kp'],
  kgb: ['tmt_kgb', 'no_sk_kgb'],
  slks: ['slks10', 'slks20', 'slks30'],
  pribadi: ['tgl_lahir', 'alamat', 'no_hp', 'status_kawin', 'jml_anak']
};
/** Kolom yang menimpa data impor (dipantau bila data impor berubah setelah dimutakhirkan). */
var OVR_FIELDS = ['kedudukan', 'jabatan', 'kelas_jabatan', 'tmt_jabatan', 'pendidikan', 'jurusan', 'golongan', 'tmt_gol',
  'tgl_lahir', 'alamat', 'no_hp', 'status_kawin', 'jml_anak'];
var OVR_LABEL = { kedudukan: 'Kedudukan', jabatan: 'Nama jabatan', kelas_jabatan: 'Kelas jabatan', tmt_jabatan: 'TMT jabatan',
  pendidikan: 'Pendidikan', jurusan: 'Jurusan', golongan: 'Golongan', tmt_gol: 'TMT golongan',
  tgl_lahir: 'Tanggal lahir', alamat: 'Alamat', no_hp: 'Nomor HP', status_kawin: 'Status pernikahan', jml_anak: 'Jumlah anak' };
function ovrKey_(f, v) {
  v = String(v == null ? '' : v).trim();
  if (f === 'jabatan') return jabKey_(intiJabatan_(v));
  if (f === 'kedudukan') return kedBase_(v);
  return v.toUpperCase();
}
function parseSnap_(t) { try { return t ? JSON.parse(t) : null; } catch (e) { return null; } }
/** Daftar kolom yang data impornya berubah sejak dimutakhirkan dan kini berbeda dengan hasil pemutakhiran. */
function konflikProfil_(pf, imp) {
  var snap = parseSnap_(pf && pf.impor_snapshot);
  if (!snap) return [];
  return OVR_FIELDS.filter(function (f) {
    if (!pf[f] || !imp[f]) return false;
    var ki = ovrKey_(f, imp[f]);
    return ki !== ovrKey_(f, snap[f]) && ki !== ovrKey_(f, pf[f]);
  });
}

/** Tulis satu baris PROFIL_LAYANAN (nilai lengkap) + catat riwayat perubahan. Dipanggil di dalam lock. */
function writeProfil_(r, next, user) {
  var sh = layananSheet_(PROFIL_SHEET, PROFIL_FIELDS);
  if (sh.getLastColumn() < PROFIL_FIELDS.length) sh.getRange(1, 1, 1, PROFIL_FIELDS.length).setValues([PROFIL_FIELDS]).setFontWeight('bold');
  sh.getRange('A:M').setNumberFormat('@'); sh.getRange('O:AK').setNumberFormat('@');
  var old = getProfilMap_()[r.nip] || {};
  var row = PROFIL_FIELDS.map(function (f) { return f === 'nip' ? r.nip : f === 'diubah_oleh' ? user : f === 'waktu' ? new Date() : (next[f] == null ? '' : String(next[f])); });
  if (old._row) sh.getRange(old._row, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  var rw = layananSheet_(RIWAYAT_SHEET, ['waktu', 'oleh', 'pegawai', 'kolom', 'lama', 'baru']);
  var n = 0;
  PROFIL_EDIT.forEach(function (f) {
    var a = String(old[f] == null ? '' : old[f]), b = String(next[f] == null ? '' : next[f]);
    if (a !== b) { rw.appendRow([new Date(), user, pegId_(r.nip), f, a, b]); n++; }
  });
  return n;
}

function apiSaveProfil(token, id, data) {
  return guard_(token, ['ADMIN', 'PENGELOLA'], function (s) {
    var r = findNipById_(String(id || ''));
    if (!r) throw userErr_('Pegawai tidak ditemukan. Muat ulang halaman.');
    data = data || {};
    var has = function (f) { return Object.prototype.hasOwnProperty.call(data, f); };
    var str = function (f, n) { return String(data[f] == null ? '' : data[f]).replace(/[\u0000-\u001f]/g, '').trim().slice(0, n); };
    var sections = Object.keys(PROFIL_SECTIONS).filter(function (k) { return PROFIL_SECTIONS[k].some(has); });
    if (!sections.length) throw userErr_('Tidak ada data yang disimpan.');
    var c = {};
    if (sections.indexOf('pendidikan') >= 0) {
      c.pendidikan = data.pendidikan ? normPend_(String(data.pendidikan)) : '';
      c.jurusan = str('jurusan', 100); c.tahun_lulus = str('tahun_lulus', 10).replace(/\D/g, '').slice(0, 4);
      if (c.pendidikan === UNKNOWN) throw userErr_('Jenjang pendidikan tidak dikenali (contoh: SMA, D3, S1, S2, S3).');
      if (c.tahun_lulus && (Number(c.tahun_lulus) < 1950 || Number(c.tahun_lulus) > new Date().getFullYear())) throw userErr_('Tahun lulus tidak valid.');
    }
    if (sections.indexOf('kp') >= 0) {
      c.golongan = data.golongan ? normGol_(String(data.golongan), r.status) : '';
      c.tmt_gol = normDate_(str('tmt_gol', 30)); c.no_sk_kp = str('no_sk_kp', 80);
      if (data.golongan && !c.golongan) throw userErr_('Golongan tidak dikenali (contoh: III/b).');
      if (data.tmt_gol && !c.tmt_gol) throw userErr_('Format TMT golongan tidak valid.');
    }
    if (sections.indexOf('kgb') >= 0) {
      c.tmt_kgb = normDate_(str('tmt_kgb', 30)); c.no_sk_kgb = str('no_sk_kgb', 80);
      if (data.tmt_kgb && !c.tmt_kgb) throw userErr_('Format TMT KGB tidak valid.');
    }
    if (sections.indexOf('pribadi') >= 0) {
      c.tgl_lahir = normDate_(str('tgl_lahir', 30)); c.alamat = str('alamat', 200);
      c.no_hp = has('no_hp') ? normHp_(str('no_hp', 30)) : null; // null = tidak diubah (nomor disamarkan untuk pengelola)
      c.status_kawin = str('status_kawin', 20);
      c.jml_anak = str('jml_anak', 3).replace(/\D/g, '');
      if (data.tgl_lahir && !c.tgl_lahir) throw userErr_('Format tanggal lahir tidak valid.');
      if (c.tgl_lahir) { var umur = diffYM_(parseIso_(c.tgl_lahir), new Date()).y; if (umur < 17 || umur > 75) throw userErr_('Tanggal lahir tidak wajar (usia ' + umur + ' tahun).'); }
      if (has('no_hp') && data.no_hp && !c.no_hp) throw userErr_('Nomor HP tidak valid (8–15 digit).');
      if (c.status_kawin && KAWIN_LIST.indexOf(c.status_kawin) < 0) throw userErr_('Status pernikahan tidak valid.');
      if (c.jml_anak !== '') { if (Number(c.jml_anak) > 20) throw userErr_('Jumlah anak tidak wajar.'); c.jml_anak = String(Number(c.jml_anak)); }
    }
    if (sections.indexOf('slks') >= 0) { c.slks10 = str('slks10', 60); c.slks20 = str('slks20', 60); c.slks30 = str('slks30', 60); }
    if (sections.indexOf('jabatan') >= 0) {
      c.jabatan = tidyJab_(str('jabatan', 150)).slice(0, 150);
      c.kelas_jabatan = str('kelas_jabatan', 5).replace(/\D/g, '').slice(0, 2);
      c.tmt_jabatan = normDate_(str('tmt_jabatan', 30)); c.no_sk_jabatan = str('no_sk_jabatan', 80);
      if (c.kelas_jabatan && (Number(c.kelas_jabatan) < 1 || Number(c.kelas_jabatan) > 17)) throw userErr_('Kelas jabatan harus angka 1–17.');
      if (data.tmt_jabatan && !c.tmt_jabatan) throw userErr_('Format TMT jabatan tidak valid.');
      if (c.tmt_jabatan && parseIso_(c.tmt_jabatan) > new Date()) throw userErr_('TMT jabatan tidak boleh di masa depan.');
      // Kelas yang sama dengan peta jabatan tidak disimpan, agar tetap mengikuti peta bila formasi/kelas diperbarui
      var kpeta = kelasResmi_()[jabKey_(intiJabatan_(c.jabatan || r.jabatan))];
      if (kpeta && String(kpeta) === c.kelas_jabatan) c.kelas_jabatan = '';
    }
    if (sections.indexOf('kedudukan') >= 0) {
      c.kedudukan = str('kedudukan', 40);
      if (c.kedudukan && KED_LIST.indexOf(c.kedudukan) < 0) throw userErr_('Status kedudukan tidak valid.');
      c.bko_tempat = ''; c.no_sk_bko = ''; c.tubel_kategori = ''; c.tubel_mulai = ''; c.tubel_selesai = ''; c.no_sk_tubel = ''; c.tmt_purna = '';
      c.tubel_jenjang = ''; c.tubel_prodi = ''; c.tubel_pt = ''; c.tubel_negara = ''; c.tubel_biaya = '';
      if (c.kedudukan === 'Purna Tugas') {
        c.tmt_purna = normDate_(str('tmt_purna', 30));
        if (!c.tmt_purna) throw userErr_('Isi TMT purna tugas (pensiun).');
      }
      if (c.kedudukan === 'BKO di Tempat Lain') {
        c.bko_tempat = str('bko_tempat', 150); c.no_sk_bko = str('no_sk_bko', 80);
        if (!c.bko_tempat) throw userErr_('Isi unit/instansi tempat BKO.');
      }
      if (c.kedudukan === 'Tugas Belajar') {
        c.tubel_kategori = str('tubel_kategori', 40);
        if (TUBEL_KAT.indexOf(c.tubel_kategori) < 0) throw userErr_('Pilih kategori tugas belajar: meninggalkan tugas atau tidak meninggalkan tugas.');
        c.tubel_mulai = normDate_(str('tubel_mulai', 30)); c.tubel_selesai = normDate_(str('tubel_selesai', 30));
        if (!c.tubel_mulai || !c.tubel_selesai) throw userErr_('Isi jangka waktu tugas belajar (tanggal mulai dan selesai).');
        if (parseIso_(c.tubel_selesai) <= parseIso_(c.tubel_mulai)) throw userErr_('Tanggal selesai tugas belajar harus setelah tanggal mulai.');
        c.no_sk_tubel = str('no_sk_tubel', 80);
        c.tubel_jenjang = str('tubel_jenjang', 20); c.tubel_prodi = str('tubel_prodi', 120); c.tubel_pt = str('tubel_pt', 150);
        c.tubel_negara = str('tubel_negara', 80); c.tubel_biaya = str('tubel_biaya', 120);
        if (c.tubel_jenjang && TUBEL_JENJANG.indexOf(c.tubel_jenjang) < 0) throw userErr_('Jenjang tugas belajar tidak valid.');
      }
    }
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var old = getProfilMap_()[r.nip] || {}, next = {};
      PROFIL_EDIT.forEach(function (f) { next[f] = old[f] || ''; });
      sections.forEach(function (k) { PROFIL_SECTIONS[k].forEach(function (f) { if (c[f] === null) return; next[f] = c[f] == null ? '' : c[f]; }); });
      next.impor_snapshot = JSON.stringify(r._imp || {}); // data impor saat ini, pembanding bila impor berikutnya berubah
      writeProfil_(r, next, s.u);
    } finally { lock.releaseLock(); }
    audit_(s.u, 'MUTAKHIRKAN_PROFIL', 'Pegawai ' + pegId_(r.nip).slice(0, 8) + ' · ' + sections.join(', '));
    return true;
  });
}

/** Tinjau perbedaan data impor: 'kembalikan' kolom tertentu ke data impor, atau 'tetap' memakai hasil pemutakhiran. */
function apiReviewProfil(token, id, action, fields) {
  return guard_(token, ['ADMIN', 'PENGELOLA'], function (s) {
    var r = findNipById_(String(id || ''));
    if (!r) throw userErr_('Pegawai tidak ditemukan. Muat ulang halaman.');
    if (action !== 'kembalikan' && action !== 'tetap') throw userErr_('Aksi tidak valid.');
    fields = (fields || []).filter(function (f) { return OVR_FIELDS.indexOf(f) >= 0; });
    if (action === 'kembalikan' && !fields.length) throw userErr_('Pilih kolom yang dikembalikan ke data impor.');
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var old = getProfilMap_()[r.nip];
      if (!old) throw userErr_('Pegawai ini belum pernah dimutakhirkan.');
      var next = {};
      PROFIL_EDIT.forEach(function (f) { next[f] = old[f] || ''; });
      if (action === 'kembalikan') fields.forEach(function (f) {
        next[f] = '';
        if (f === 'kedudukan') PROFIL_SECTIONS.kedudukan.forEach(function (k) { next[k] = ''; });
      });
      next.impor_snapshot = JSON.stringify(r._imp || {});
      writeProfil_(r, next, s.u);
    } finally { lock.releaseLock(); }
    audit_(s.u, action === 'kembalikan' ? 'KEMBALI_KE_DATA_IMPOR' : 'TETAP_DATA_PEMUTAKHIRAN', 'Pegawai ' + pegId_(r.nip).slice(0, 8) + (fields.length ? ' · ' + fields.join(', ') : ''));
    return true;
  });
}

/* ===================== TIM KERJA (Nota Dinas Direktur) =====================
 * Data penempatan pegawai pada tim kerja HANYA disimpan di spreadsheet basis data (privat),
 * tidak di kode/GitHub. Dapat dibaca oleh pengguna yang login; diubah oleh ADMIN & PENGELOLA. */
var TIM_SHEET = 'TIM_KERJA', TIM_META_SHEET = 'TIM_KERJA_META', TIM_ARSIP_SHEET = 'TIM_KERJA_ARSIP';
var TIM_FIELDS = ['id', 'tim', 'sub', 'peran', 'jabatan', 'kelas', 'nama', 'nip', 'gol', 'ket', 'urut', 'diubah_oleh', 'waktu'];
var TIM_PERAN = ['Ketua Tim Kerja', 'Kepala Subdirektorat', 'Kepala Subbagian', 'Penanggung Jawab', 'Anggota'];
var TIM_LOWONG_OK = ['Ketua Tim Kerja', 'Kepala Subdirektorat', 'Kepala Subbagian'];
var TIM_META_KEYS = ['nomor', 'tanggal', 'berlaku', 'perihal', 'mencabut'];

function timSheet_() {
  var sh = ensureSheet_(db_(), TIM_SHEET, TIM_FIELDS);
  sh.getRange('A:K').setNumberFormat('@');
  return sh;
}
function timStatus_(gol, jabatan) {
  gol = String(gol || '').trim();
  if (/alih\s*daya|ahli\s*daya/i.test(gol + ' ' + jabatan)) return 'Alih Daya';
  if (/^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII|XIII|XIV|XV|XVI|XVII)$/.test(gol)) return 'PPPK';
  if (/^(I|II|III|IV)\/[a-e]$/i.test(gol)) return 'PNS';
  return '';
}
function getTimRows_() {
  var sh = db_().getSheetByName(TIM_SHEET); if (!sh) return [];
  var v = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0] || (!v[i][6] && !v[i][1])) continue;
    var o = { _row: i + 1 }; TIM_FIELDS.forEach(function (f, j) { o[f] = v[i][j] instanceof Date ? fmtDateTime_(v[i][j]) : String(v[i][j] == null ? '' : v[i][j]); });
    o.urut = Number(o.urut) || i; out.push(o);
  }
  return out.sort(function (a, b) { return a.urut - b.urut; });
}
function getTimMeta_() {
  var sh = db_().getSheetByName(TIM_META_SHEET), o = {};
  TIM_META_KEYS.forEach(function (k) { o[k] = ''; });
  if (!sh) return o;
  sh.getDataRange().getValues().slice(1).forEach(function (r) { if (TIM_META_KEYS.indexOf(String(r[0])) >= 0) o[r[0]] = r[1] instanceof Date ? fmtDate_(r[1]) : String(r[1] || ''); });
  return o;
}
function writeTimMeta_(meta) {
  var sh = ensureSheet_(db_(), TIM_META_SHEET, ['kunci', 'nilai']);
  sh.getRange('A:B').setNumberFormat('@');
  var rows = TIM_META_KEYS.map(function (k) { return [k, String((meta || {})[k] || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, 300)]; });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
}
function cleanTimRow_(d) {
  var str = function (k, n) { return String(d[k] == null ? '' : d[k]).replace(/[\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, n); };
  var o = { tim: str('tim', 120), sub: str('sub', 160), peran: str('peran', 40) || 'Anggota', jabatan: tidyJab_(str('jabatan', 150)), kelas: str('kelas', 3).replace(/\D/g, ''),
    nama: str('nama', 120), nip: String(d.nip == null ? '' : d.nip).replace(/[^\d•]/g, ''), gol: str('gol', 20), ket: str('ket', 120) };
  if (!o.tim) throw userErr_('Nama tim kerja wajib diisi.');
  // jabatan pimpinan tim (ketua/kepala) boleh dibiarkan lowong: nama dikosongkan
  if (!o.nama && (o.sub || TIM_LOWONG_OK.indexOf(o.peran) < 0)) throw userErr_('Nama pegawai wajib diisi (hanya jabatan ketua/kepala tim tanpa sub-tim yang boleh lowong).');
  if (TIM_PERAN.indexOf(o.peran) < 0) throw userErr_('Peran tidak valid: ' + o.peran);
  if (o.kelas && (Number(o.kelas) < 1 || Number(o.kelas) > 17)) throw userErr_('Kelas jabatan 1–17.');
  return o;
}

/** Nama tanpa gelar, huruf kecil — untuk mencocokkan nama di nota dinas dengan data nominatif. */
function normNama_(v) {
  var x = String(v || '').split(',')[0].replace(/\b(prof|dr|drs|dra|ir|hj|h|apt|ns)\.\s*/gi, '');
  return x.toLowerCase().replace(/[^a-z\s']/g, ' ').replace(/\s+/g, ' ').trim();
}
function timStatusRec_(p) {
  if (!p) return '';
  if (p.status === 'PNS' || p.status === 'CPNS') return 'PNS';
  if (p.status === 'PPPK') return 'PPPK';
  return 'Alih Daya';
}

function apiGetTimKerja(token) {
  return guard_(token, ROLES, function (s) {
    var cfg = getConfig_(), mask = s.r === 'PENGELOLA' && isTrue_(cfg.MASK_NIP_PENGELOLA), hideNip = s.r === 'PIMPINAN';
    var recs = readRecords_(true), byNip = {}, byNama = {}, byNip17 = {};
    recs.forEach(function (r) {
      if (r.nip) { byNip[r.nip] = r; (byNip17[r.nip.slice(0, 17)] = byNip17[r.nip.slice(0, 17)] || []).push(r); }
      var k = normNama_(r.nama); if (k) (byNama[k] = byNama[k] || []).push(r);
    });
    var namaKeys = Object.keys(byNama);
    var match = function (t) {
      if (t.nip && byNip[t.nip]) return { p: byNip[t.nip], by: 'NIP' };
      var k = normNama_(t.nama);
      if (k && byNama[k] && byNama[k].length === 1) return { p: byNama[k][0], by: 'nama' };
      if (t.nip && t.nip.length === 17 && byNip17[t.nip] && byNip17[t.nip].length === 1) return { p: byNip17[t.nip][0], by: 'NIP' };
      var tok = k.split(' ');
      if (tok.length >= 2) {
        var pre = tok.slice(0, 2).join(' '), c = namaKeys.filter(function (n) { return n.indexOf(pre) === 0; });
        if (c.length === 1 && byNama[c[0]].length === 1) return { p: byNama[c[0]][0], by: 'nama' };
      }
      return null;
    };
    var used = {}, all = getTimRows_();
    // jabatan lowong (tanpa nama) tidak dihitung sebagai pegawai
    var lowong = all.filter(function (t) { return !t.nama; }).map(function (t) {
      return { id: t.id, tim: t.tim, sub: t.sub, peran: t.peran, jabatan: t.jabatan, kelas: t.kelas, ket: t.ket, nama: '', nip: '', gol: '', lowong: true, nipValid: true, terdata: false,
        diubah: (t.diubah_oleh || '') + (t.waktu ? ' · ' + t.waktu : '') };
    });
    var rows = all.filter(function (t) { return !!t.nama; }).map(function (t) {
      var m = match(t), p = m && m.p;
      if (p && p.nip) used[p.nip] = 1; else if (p) used['@' + normNama_(p.nama)] = 1;
      var nip = p && p.nip ? p.nip : t.nip;
      var ked = p && p.kedudukan && !/^Aktif$/i.test(p.kedudukan) ? p.kedudukan : '';
      var o = { id: t.id, tim: t.tim, sub: t.sub, peran: t.peran, ket: t.ket,
        nama: p ? p.nama : t.nama, jabatan: p && p.jabatan ? jabFull_(p) : t.jabatan, kelas: p && p.kelas_jabatan ? String(p.kelas_jabatan) : t.kelas,
        gol: p && p.golongan ? p.golongan : t.gol, status: p ? timStatusRec_(p) : timStatus_(t.gol, t.jabatan),
        nip: hideNip ? '' : mask ? maskNip_(nip) : nip, nipValid: !nip || nip.length === 18,
        kedudukan: ked, terdata: !!p, cocokVia: m ? m.by : '', purna: !!(p && p._purna), tmt_purna: p && p.tmt_purna ? p.tmt_purna : '',
        // nilai asli di nota dinas, ditampilkan bila berbeda dari data nominatif
        nd: p ? { nama: t.nama, jabatan: t.jabatan, gol: t.gol, nipBeda: !!(t.nip && p.nip && t.nip !== p.nip) } : null,
        diubah: (t.diubah_oleh || '') + (t.waktu ? ' · ' + t.waktu : '') };
      return o;
    });
    // pegawai aktif pada data nominatif yang belum masuk tim kerja mana pun (pimpinan tinggi tidak termasuk)
    var belum = recs.filter(function (r) {
      return !r._purna && r.jenis_jabatan !== 'JPT' && !/^direktur\b/i.test(String(r.jabatan || '').trim()) && !(r.nip ? used[r.nip] : used['@' + normNama_(r.nama)]);
    }).map(function (r) {
      return { nama: r.nama, jabatan: r.jabatan ? jabFull_(r) : '', gol: r.golongan || '', status: timStatusRec_(r), unit: r.unit_kerja && r.unit_kerja !== UNKNOWN ? tidyJab_(r.unit_kerja) : '',
        nip: hideNip ? '' : mask ? maskNip_(r.nip) : r.nip, kedudukan: r.kedudukan && r.kedudukan !== 'Aktif' ? r.kedudukan : '' };
    }).sort(function (a, b) { return a.nama.localeCompare(b.nama); });
    audit_(s.u, 'LIHAT_TIM_KERJA', rows.length + ' baris');
    var pimpinan = recs.filter(function (r) { return !r._purna && (r.jenis_jabatan === 'JPT' || /^direktur\b/i.test(String(r.jabatan || '').trim())); })
      .map(function (r) { return { nama: r.nama, jabatan: r.jabatan ? jabFull_(r) : 'Direktur' }; });
    return { meta: getTimMeta_(), rows: rows, lowong: lowong, belum: belum, pimpinan: pimpinan, nominatif: recs.filter(function (r) { return !r._purna; }).length,
      canEdit: PETA_EDITORS.indexOf(s.r) >= 0, masked: mask, nipHidden: hideNip, peranList: TIM_PERAN };
  });
}

function apiSaveTimAnggota(token, d) {
  return guard_(token, PETA_EDITORS, function (s) {
    var o = cleanTimRow_(d || {}), id = String((d || {}).id || '');
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var sh = timSheet_(), rows = getTimRows_(), old = id ? rows.filter(function (r) { return r.id === id; })[0] : null;
      if (id && !old) throw userErr_('Data anggota tidak ditemukan. Muat ulang halaman.');
      if (/•/.test(o.nip)) o.nip = old ? old.nip : ''; // NIP disamarkan: tidak diubah
      if (o.nip && o.nip.length !== 18) throw userErr_('NIP harus 18 digit (kosongkan untuk tenaga alih daya).');
      var urut = old ? old.urut : (rows.length ? Math.max.apply(null, rows.map(function (r) { return r.urut; })) + 1 : 1);
      var row = [old ? old.id : 'tk-' + randomToken_().slice(0, 10), o.tim, o.sub, o.peran, o.jabatan, o.kelas, o.nama, o.nip, o.gol, o.ket, String(urut), s.u, new Date()];
      if (old) sh.getRange(old._row, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    } finally { lock.releaseLock(); }
    audit_(s.u, id ? 'UBAH_TIM_KERJA' : 'TAMBAH_TIM_KERJA', (o.nama || '(lowong)') + ' → ' + o.tim + (o.sub ? ' / ' + o.sub : '') + ' (' + o.peran + ')');
    return true;
  });
}

function apiDeleteTimAnggota(token, id) {
  return guard_(token, PETA_EDITORS, function (s) {
    var lock = LockService.getScriptLock(); lock.waitLock(20000); var nama = '';
    try {
      var r = getTimRows_().filter(function (x) { return x.id === String(id || ''); })[0];
      if (!r) throw userErr_('Data anggota tidak ditemukan.');
      nama = r.nama || ('(lowong) ' + r.peran + ' ' + r.tim); timSheet_().deleteRow(r._row);
    } finally { lock.releaseLock(); }
    audit_(s.u, 'HAPUS_TIM_KERJA', nama);
    return true;
  });
}

function apiSaveTimMeta(token, meta) {
  return guard_(token, PETA_EDITORS, function (s) {
    if (!String((meta || {}).nomor || '').trim()) throw userErr_('Nomor nota dinas wajib diisi.');
    writeTimMeta_(meta);
    audit_(s.u, 'UBAH_DASAR_TIM_KERJA', String(meta.nomor).slice(0, 80));
    return getTimMeta_();
  });
}

/** Ganti seluruh susunan tim kerja (mis. nota dinas baru). Susunan lama diarsipkan lebih dulu. */
function saveTimAll_(rows, meta, user) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var old = getTimRows_(), oldMeta = getTimMeta_();
    var byNama = {}; old.forEach(function (r) { if (r.nip) byNama[r.nama.toLowerCase()] = r.nip; });
    var clean = rows.map(function (d, i) {
      var o = cleanTimRow_(d);
      if (!o.nip || /•/.test(o.nip)) o.nip = byNama[o.nama.toLowerCase()] || ''; // NIP kosong/disamarkan: ambil dari data lama
      return ['tk-' + randomToken_().slice(0, 10), o.tim, o.sub, o.peran, o.jabatan, o.kelas, o.nama, o.nip, o.gol, o.ket, String(i + 1), user, new Date()];
    });
    if (!clean.length) throw userErr_('Tidak ada baris anggota tim kerja.');
    if (old.length) {
      var ar = ensureSheet_(db_(), TIM_ARSIP_SHEET, ['diarsipkan', 'oleh', 'nota_dinas'].concat(TIM_FIELDS));
      ar.getRange(ar.getLastRow() + 1, 1, old.length, 3 + TIM_FIELDS.length).setValues(old.map(function (r) {
        return [new Date(), user, oldMeta.nomor].concat(TIM_FIELDS.map(function (f) { return String(r[f] == null ? '' : r[f]); }));
      }));
    }
    var sh = timSheet_();
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TIM_FIELDS.length).clearContent();
    sh.getRange(2, 1, clean.length, TIM_FIELDS.length).setValues(clean);
    if (meta) writeTimMeta_(meta);
    return clean.length;
  } finally { lock.releaseLock(); }
}
function apiReplaceTimKerja(token, rows, meta) {
  return guard_(token, PETA_EDITORS, function (s) {
    if (!Array.isArray(rows) || rows.length > 1000) throw userErr_('Data tim kerja tidak valid.');
    if (!meta || !String(meta.nomor || '').trim()) throw userErr_('Nomor nota dinas wajib diisi.');
    var n = saveTimAll_(rows, meta, s.u);
    audit_(s.u, 'IMPOR_TIM_KERJA', n + ' anggota · ' + String(meta.nomor).slice(0, 80));
    return { jumlah: n };
  });
}

function getUsulan_(mask) {
  var sh = db_().getSheetByName(USULAN_SHEET);
  if (!sh) return [];
  var v = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    var o = {}; USULAN_FIELDS.forEach(function (f, j) { o[f] = v[i][j]; });
    o.nip = mask ? maskNip_(String(o.nip)) : String(o.nip);
    o.dibuat = o.dibuat ? fmtDateTime_(o.dibuat) : ''; o.diubah = o.diubah ? fmtDateTime_(o.diubah) : '';
    if (o.target instanceof Date) o.target = fmtDate_(o.target);
    ['id', 'jenis', 'nama', 'detail', 'target', 'status', 'catatan', 'dibuat_oleh', 'diubah_oleh'].forEach(function (k) { o[k] = String(o[k] == null ? '' : o[k]); });
    out.push(o);
  }
  return out.reverse();
}

function apiCreateUsulan(token, id, jenis, detail, target) {
  return guard_(token, ['ADMIN', 'PENGELOLA'], function (s) {
    if (['KGB', 'KP', 'Satyalancana', 'Pensiun'].indexOf(jenis) < 0) throw userErr_('Jenis layanan tidak valid.');
    var r = findNipById_(String(id || ''));
    if (!r) throw userErr_('Pegawai tidak ditemukan.');
    var sh = layananSheet_(USULAN_SHEET, USULAN_FIELDS);
    sh.getRange('A:F').setNumberFormat('@');
    var v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][2]) === r.nip && v[i][1] === jenis && String(v[i][5]) === String(target || '') && ['Diajukan', 'Diproses'].indexOf(String(v[i][6])) >= 0)
        throw userErr_('Usulan ' + jenis + ' untuk pegawai ini dengan target yang sama masih aktif.');
    }
    var uid = 'U' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    sh.appendRow([uid, jenis, r.nip, r.nama, String(detail || '').slice(0, 120), String(target || '').slice(0, 40), 'Diajukan', '', s.u, new Date(), '', '']);
    audit_(s.u, 'USULAN_BARU', jenis + ' ' + uid);
    return uid;
  });
}

function apiUpdateUsulan(token, uid, status, catatan) {
  return guard_(token, ['ADMIN', 'PENGELOLA'], function (s) {
    if (USULAN_STATUS.indexOf(status) < 0) throw userErr_('Status tidak valid.');
    var sh = db_().getSheetByName(USULAN_SHEET);
    if (!sh) throw userErr_('Usulan tidak ditemukan.');
    var v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) if (String(v[i][0]) === String(uid)) {
      sh.getRange(i + 1, 7, 1, 2).setValues([[status, String(catatan || '').slice(0, 200)]]);
      sh.getRange(i + 1, 11, 1, 2).setValues([[s.u, new Date()]]);
      audit_(s.u, 'USULAN_STATUS', uid + ' → ' + status);
      return true;
    }
    throw userErr_('Usulan tidak ditemukan.');
  });
}

/* =========================================================================
 * PERHITUNGAN DASHBOARD (fungsi murni — mudah diuji)
 * ========================================================================= */
function computeDashboard_(recs, now, cfg) {
  var n = recs.length;
  var derived = recs.map(function (r) { return derive_(r, now, cfg); });
  var sumAge = 0, cAge = 0, sumMk = 0, cMk = 0;
  derived.forEach(function (d) {
    if (d.usia !== null) { sumAge += d.usia; cAge++; }
    if (d.mkYears !== null) { sumMk += d.mkYears + d.mkMonths / 12; cMk++; }
  });

  var periode = nextKpPeriode_(now);
  var in12 = addMonths_(now, 12), in24 = addMonths_(now, 24);
  var pensiun12 = 0, lewatBup = 0;
  var pensiunList = [], kpList = [];
  var pensiunPerTahun = {};
  var y0 = now.getFullYear();
  for (var y = y0; y <= y0 + 5; y++) pensiunPerTahun[y] = 0;

  recs.forEach(function (r, i) {
    var d = derived[i];
    if (d.tmtPensiun) {
      if (d.tmtPensiun < now) lewatBup++;
      else if (d.tmtPensiun <= in12) pensiun12++;
      var py = d.tmtPensiun.getFullYear();
      if (py in pensiunPerTahun) pensiunPerTahun[py]++;
      if (d.tmtPensiun <= in24) pensiunList.push({ nama: r.nama, nip: r.nip, golongan: r.golongan, jabatan: r.jabatan, unit_kerja: r.unit_kerja, bup: d.bup, tmt: d.tmtPensiun, lewat: d.tmtPensiun < now });
    }
    if (d.kpEligible) kpList.push({ nama: r.nama, nip: r.nip, golongan: r.golongan, tmt_gol: r.tmt_gol, jabatan: r.jabatan, unit_kerja: r.unit_kerja, naikKe: d.kpNext });
  });
  pensiunList.sort(function (a, b) { return a.tmt - b.tmt; });

  var byStatus = countBy_(recs, 'status');
  var byJk = countBy_(recs, 'jk');

  var piramida = USIA_BINS.map(function (b) { return { label: b[0], L: 0, P: 0, X: 0 }; });
  var mkBins = MK_BINS.map(function (b) { return { label: b[0], value: 0 }; });
  var mkUnknown = 0, ageUnknown = 0;
  derived.forEach(function (d, i) {
    if (d.usia === null) ageUnknown++;
    else for (var k = 0; k < USIA_BINS.length; k++) if (d.usia >= USIA_BINS[k][1] && d.usia <= USIA_BINS[k][2]) {
      var jk = recs[i].jk === 'L' ? 'L' : recs[i].jk === 'P' ? 'P' : 'X'; piramida[k][jk]++; break;
    }
    if (d.mkYears === null) mkUnknown++;
    else for (var m = 0; m < MK_BINS.length; m++) if (d.mkYears >= MK_BINS[m][1] && d.mkYears <= MK_BINS[m][2]) { mkBins[m].value++; break; }
  });

  var jabBins = [['< 1 th', 0, 0], ['1–2 th', 1, 2], ['3–4 th', 3, 4], ['5–9 th', 5, 9], ['≥ 10 th', 10, 200]].map(function (b) { return { label: b[0], lo: b[1], hi: b[2], value: 0 }; });
  var jabCount = 0;
  recs.forEach(function (r) {
    var t = parseIso_(r.tmt_jabatan);
    if (!t || t > now) return;
    var yy = diffYM_(t, now).y; jabCount++;
    for (var k = 0; k < jabBins.length; k++) if (yy >= jabBins[k].lo && yy <= jabBins[k].hi) { jabBins[k].value++; break; }
  });
  var has = function (f, bad) { return recs.some(function (r) { return r[f] && r[f] !== (bad || UNKNOWN); }); };
  var kelas = countBy_(recs.filter(function (r) { return r.kelas_jabatan; }), 'kelas_jabatan');
  var kelasArr = Object.keys(kelas).sort(function (a, b) { return Number(b) - Number(a); }).map(function (k) { return { label: 'Kelas ' + k, value: kelas[k] }; });

  return {
    n: n,
    asOf: fmtDate_(now),
    available: {
      pendidikan: has('pendidikan'), tmt_gol: has('tmt_gol'), tgl_lahir: has('tgl_lahir'), tmt_cpns: has('tmt_cpns'),
      tmt_jabatan: jabCount > 0, kelas_jabatan: kelasArr.length > 0, kedudukan: has('kedudukan', '-'),
      satker: recs.some(function (r) { return r.satker; })
    },
    kpi: {
      total: n,
      pns: (byStatus.PNS || 0) + (byStatus.CPNS || 0),
      cpns: byStatus.CPNS || 0,
      pppk: byStatus.PPPK || 0,
      nonAsn: byStatus['Non-ASN'] || 0,
      laki: byJk.L || 0,
      perempuan: byJk.P || 0,
      rataUsia: cAge ? Math.round(sumAge / cAge * 10) / 10 : null,
      rataMasaKerja: cMk ? Math.round(sumMk / cMk * 10) / 10 : null,
      pensiun12: pensiun12,
      lewatBup: lewatBup,
      kpBerikut: kpList.length,
      periodeKp: fmtDate_(periode)
    },
    charts: {
      golongan: ordered_(countBy_(recs.filter(function (r) { return r.status !== 'Non-ASN'; }), 'golongan'), GOL_ORDER.concat(PPPK_ORDER)),
      pendidikan: ordered_(countBy_(recs, 'pendidikan'), PEND_ORDER),
      jenisJabatan: ordered_(countBy_(recs, 'jenis_jabatan'), JJ_ORDER),
      status: ordered_(byStatus, STATUS_ORDER),
      unit: topN_(sortedDesc_(countBy_(recs, 'unit_kerja')), 25),
      satker: topN_(sortedDesc_(countBy_(recs.filter(function (r) { return r.satker; }), 'satker')), 25),
      piramida: piramida,
      usiaUnknown: ageUnknown,
      masaKerja: mkBins,
      masaKerjaUnknown: mkUnknown,
      kedudukan: sortedDesc_(countBy_(recs.filter(function (r) { return r.kedudukan; }), 'kedudukan')),
      jabFungsional: topN_(sortedDesc_(countJab_(recs, 'Fungsional')), 20),
      jabPelaksana: topN_(sortedDesc_(countJab_(recs, 'Pelaksana')), 20),
      jenjang: ordered_(countBy_(recs.filter(function (r) { return r.jenis_jabatan === 'Fungsional' && r.jenjang; }), 'jenjang'),
        ['Ahli Utama', 'Ahli Madya', 'Ahli Muda', 'Ahli Pertama', 'Penyelia', 'Mahir', 'Terampil', 'Pemula']),
      lamaJabatan: jabBins.map(function (b) { return { label: b.label, value: b.value }; }),
      kelasJabatan: kelasArr,
      pensiunPerTahun: Object.keys(pensiunPerTahun).map(function (k) { return { label: k, value: pensiunPerTahun[k] }; })
    },
    lists: { pensiun: pensiunList, kp: kpList },
    quality: qualityCounts_(recs)
  };
}

function derive_(r, now, cfg) {
  var out = { usia: null, mkYears: null, mkMonths: 0, mkText: '', tmtPensiun: null, bup: null, kpEligible: false, kpNext: '' };
  var lahir = parseIso_(r.tgl_lahir);
  if (lahir) out.usia = diffYM_(lahir, now).y;
  var tmt = parseIso_(r.tmt_cpns);
  if (tmt && tmt <= now) {
    var mk = diffYM_(tmt, now);
    out.mkYears = mk.y; out.mkMonths = mk.m; out.mkText = mk.y + ' th ' + mk.m + ' bl';
  }
  if (lahir && (r.status === 'PNS' || r.status === 'CPNS' || r.status === 'PPPK')) {
    out.bup = bupFor_(r, cfg);
    // TMT pensiun = tanggal 1 bulan berikutnya setelah mencapai BUP
    out.tmtPensiun = new Date(lahir.getFullYear() + out.bup, lahir.getMonth() + 1, 1);
  }
  if (r.status === 'PNS' && r.golongan && GOL_ORDER.indexOf(r.golongan) >= 0 && r.golongan !== 'IV/e') {
    var tg = parseIso_(r.tmt_gol);
    var periode = nextKpPeriode_(now);
    if (tg && new Date(tg.getFullYear() + 4, tg.getMonth(), tg.getDate()) <= periode) {
      out.kpEligible = true;
      out.kpNext = GOL_ORDER[GOL_ORDER.indexOf(r.golongan) + 1];
    }
  }
  return out;
}

function bupFor_(r, cfg) {
  if (Number(r.bup) >= 50 && Number(r.bup) <= 70) return Number(r.bup); // BUP dari file sumber diutamakan
  var base = Number((cfg && cfg.BUP_DEFAULT) || 58);
  if (r.jenis_jabatan === 'JPT') return Math.max(base, 60);
  if (r.jenis_jabatan === 'Fungsional') {
    if (r.jenjang === 'Ahli Utama') return Math.max(base, 65);
    if (r.jenjang === 'Ahli Madya') return Math.max(base, 60);
  }
  return base;
}

function nextKpPeriode_(now) {
  var y = now.getFullYear();
  var apr = new Date(y, 3, 1), okt = new Date(y, 9, 1);
  if (now < apr) return apr;
  if (now < okt) return okt;
  return new Date(y + 1, 3, 1);
}

function applyFilters_(recs, f) {
  return recs.filter(function (r) {
    if (f.unit && r.unit_kerja !== f.unit) return false;
    if (f.status && r.status !== f.status) return false;
    if (f.jenis_jabatan && r.jenis_jabatan !== f.jenis_jabatan) return false;
    if (f.jk && r.jk !== f.jk) return false;
    if (f.pendidikan && r.pendidikan !== f.pendidikan) return false;
    if (f.kedudukan && r.kedudukan !== f.kedudukan) return false;
    if (f.eselon1 && r.eselon1 !== f.eselon1) return false;
    if (f.jab) {
      // R::<rumpun> = semua jenjang satu jabatan fungsional; J::<nama lengkap> = satu jabatan spesifik
      var sp = String(f.jab).split('::');
      if (sp[0] === 'R' && jabNama_(r) !== sp[1]) return false;
      if (sp[0] === 'J' && jabFull_(r) !== sp[1]) return false;
    }
    if (f.jenjang && r.jenjang !== f.jenjang) return false;
    if (f.satker && r.satker !== f.satker) return false;
    if (f.ruang) {
      var g = r.golongan || '';
      var ruang = g.indexOf('PPPK') === 0 ? 'PPPK' : g.split('/')[0];
      if (ruang !== f.ruang) return false;
    }
    return true;
  });
}

function buildOptions_(recs) {
  var uniq = function (k) { var o = {}; recs.forEach(function (r) { if (r[k]) o[r[k]] = 1; }); return Object.keys(o); };
  return {
    unit: uniq('unit_kerja').sort(),
    status: STATUS_ORDER.filter(function (s) { return uniq('status').indexOf(s) >= 0; }),
    jenis_jabatan: JJ_ORDER.concat([UNKNOWN]).filter(function (s) { return uniq('jenis_jabatan').indexOf(s) >= 0; }),
    pendidikan: PEND_ORDER.concat([UNKNOWN]).filter(function (s) { return uniq('pendidikan').indexOf(s) >= 0; }),
    kedudukan: uniq('kedudukan').sort(),
    jabTree: jabTree_(recs),
    jenjang: ['Ahli Utama', 'Ahli Madya', 'Ahli Muda', 'Ahli Pertama', 'Penyelia', 'Mahir', 'Terampil', 'Pemula'].filter(function (j) { return uniq('jenjang').indexOf(j) >= 0; }),
    eselon1: uniq('eselon1').sort(),
    satker: uniq('satker').sort(),
    ruang: ['I', 'II', 'III', 'IV', 'PPPK']
  };
}

/** Nama jabatan tanpa jenjang dan tanpa keterangan unit ("... pada Subbagian X"). */
function jabNama_(r) {
  var s = intiJabatan_(r.jabatan);
  if (r.jenis_jabatan === 'Fungsional') s = s.replace(/\b(Ahli\s+(Utama|Madya|Muda|Pertama)|Penyelia|Mahir|Terampil|Pemula)\b/ig, '');
  s = s.replace(/[\s,\-–]+$/, '').replace(/\s+/g, ' ').trim();
  return s || UNKNOWN;
}

/** Nama jabatan lengkap (dengan jenjang) tanpa keterangan unit. */
function jabFull_(r) {
  return intiJabatan_(r.jabatan) || UNKNOWN;
}

var JENJANG_ORDER = ['Ahli Pertama', 'Ahli Muda', 'Ahli Madya', 'Ahli Utama', 'Pemula', 'Terampil', 'Mahir', 'Penyelia'];
/** Pohon pilihan jabatan: Fungsional dikelompokkan per rumpun → jenjang; Pelaksana daftar datar. */
function jabTree_(recs) {
  var F = {}, P = {};
  recs.forEach(function (r) {
    if (!r.jabatan) return;
    if (r.jenis_jabatan === 'Fungsional') { var k = jabNama_(r); (F[k] = F[k] || {})[jabFull_(r)] = r.jenjang || ''; }
    else if (r.jenis_jabatan === 'Pelaksana') P[jabFull_(r)] = 1;
  });
  return {
    Fungsional: Object.keys(F).sort().map(function (k) {
      var items = Object.keys(F[k]).sort(function (a, b) {
        var ia = JENJANG_ORDER.indexOf(F[k][a]), ib = JENJANG_ORDER.indexOf(F[k][b]);
        return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib) || a.localeCompare(b);
      });
      return { rumpun: k, items: items };
    }),
    Pelaksana: Object.keys(P).sort()
  };
}

function uniqJab_(recs, jenis) {
  var o = {};
  recs.forEach(function (r) { if (r.jenis_jabatan === jenis && r.jabatan) o[jabNama_(r)] = 1; });
  return Object.keys(o).sort();
}

function maskLists_(lists, role, cfg) {
  var mask = role !== 'ADMIN' && isTrue_(cfg.MASK_NIP_PENGELOLA);
  return {
    pensiun: lists.pensiun.map(function (p) { return { nama: p.nama, nip: mask ? maskNip_(p.nip) : p.nip, golongan: p.golongan, jabatan: p.jabatan, unit_kerja: p.unit_kerja, bup: p.bup, tmt: fmtDate_(p.tmt) + (p.lewat ? ' (lewat)' : '') }; }),
    kp: lists.kp.map(function (p) { return { nama: p.nama, nip: mask ? maskNip_(p.nip) : p.nip, golongan: p.golongan, naikKe: p.naikKe, tmt_gol: p.tmt_gol ? fmtDate_(parseIso_(p.tmt_gol)) : '', jabatan: p.jabatan, unit_kerja: p.unit_kerja }; })
  };
}

function qualityCounts_(recs) {
  var q = { 'NIP': 0, 'tanggal lahir': 0, 'TMT CPNS': 0, 'golongan': 0, 'pendidikan': 0, 'jenis kelamin': 0, 'unit kerja': 0 };
  recs.forEach(function (r) {
    if (!r.nip) q['NIP']++;
    if (!r.tgl_lahir) q['tanggal lahir']++;
    if (!r.tmt_cpns && r.status !== 'Non-ASN') q['TMT CPNS']++;
    if (!r.golongan && r.status !== 'Non-ASN') q['golongan']++;
    if (r.pendidikan === UNKNOWN) q['pendidikan']++;
    if (r.jk !== 'L' && r.jk !== 'P') q['jenis kelamin']++;
    if (r.unit_kerja === UNKNOWN) q['unit kerja']++;
  });
  return q;
}

/* =========================================================================
 * NORMALISASI DATA
 * ========================================================================= */
function normalizeRecord_(raw) {
  var g = function (k) { return raw && raw[k] != null ? String(raw[k]).replace(/\s+/g, ' ').trim().slice(0, 200) : ''; };
  var r = {};
  r.nip = g('nip').replace(/[^0-9]/g, '');
  r.nama = g('nama');
  r.status = normStatus_(g('status'), r.nip);
  // Tanpa kolom jenis pegawai: golongan berbentuk angka romawi saja (mis. "IX") menandakan PPPK
  if (!g('status') && /^(?:GOL(?:ONGAN)?\.?\s*)?(?:[IVX]{1,5}|\d{1,2})$/i.test(g('golongan')) && !/^(I|II|III|IV)\s*[\/-]?\s*[A-E]$/i.test(g('golongan'))) r.status = 'PPPK';
  r.jk = normJk_(g('jk'));
  r.tgl_lahir = normDate_(g('tgl_lahir'));
  r.tmt_cpns = normDate_(g('tmt_cpns'));
  r.tmt_gol = normDate_(g('tmt_gol'));
  // Lengkapi dari struktur NIP 18 digit (yyyymmdd lahir, yyyymm TMT CPNS, kode JK)
  if (r.nip.length === 18) {
    var lahir = r.nip.slice(0, 4) + '-' + r.nip.slice(4, 6) + '-' + r.nip.slice(6, 8);
    var tmt = r.nip.slice(8, 12) + '-' + r.nip.slice(12, 14) + '-01';
    if (!r.tgl_lahir && parseIso_(lahir)) r.tgl_lahir = lahir;
    if (!r.tmt_cpns && parseIso_(tmt)) r.tmt_cpns = tmt;
    if (!r.jk) r.jk = r.nip.charAt(14) === '1' ? 'L' : r.nip.charAt(14) === '2' ? 'P' : '';
  }
  r.golongan = normGol_(g('golongan'), r.status);
  r.jabatan = fixNarasi_(g('jabatan'));
  r.eselon = g('eselon');
  var es = r.eselon.toUpperCase().match(/^(?:ESELON\s*)?(IV|III|II|I)\b/);
  var jj = classifyJabatan_(g('jenis_jabatan') + (es ? ' ESELON ' + es[1] : ''), r.jabatan);
  var bup = Number(String(g('bup')).replace(/[^0-9]/g, '').slice(0, 2));
  r.bup = bup >= 50 && bup <= 70 ? String(bup) : '';
  r.jenis_jabatan = jj;
  r.jenjang = normJenjang_(g('jenjang') + ' ' + r.jabatan);
  r.pendidikan = normPend_(g('pendidikan'));
  r.jurusan = g('jurusan');
  r.unit_kerja = fixNarasi_(g('unit_kerja')) || UNKNOWN;
  r.unor_induk = fixNarasi_(g('unor_induk'));
  r.satker = fixNarasi_(g('satker'));
  r.eselon1 = fixNarasi_(g('eselon1'));
  if (isAlihDaya_(r)) { r.status = 'Non-ASN'; r.jenis_jabatan = 'Alih Daya'; }
  r.kedudukan = normKedudukan_(g('kedudukan'));
  r.alamat = g('alamat').replace(/[\u0000-\u001f]/g, '');
  r.no_hp = normHp_(g('no_hp'));
  r.status_kawin = normKawin_(g('status_kawin'));
  var ja = g('jml_anak').replace(/\D/g, ''); r.jml_anak = ja !== '' && Number(ja) <= 20 ? String(Number(ja)) : '';
  r.tmt_jabatan = normDate_(g('tmt_jabatan'));
  r.kelas_jabatan = g('kelas_jabatan').replace(/[^0-9]/g, '');
  return r;
}

function normStatus_(v, nip) {
  var s = v.toUpperCase();
  if (/PPPK|P3K|PERJANJIAN KERJA/.test(s)) return 'PPPK';
  if (/CPNS|CALON/.test(s)) return 'CPNS';
  if (/PPNPN|HONOR|KONTRAK|NON[\s-]?ASN|OUTSOURC/.test(s)) return 'Non-ASN';
  if (/PNS|PEGAWAI NEGERI|ASN/.test(s)) return 'PNS';
  if (!s && nip && nip.length === 18) return 'PNS';
  return s ? 'Non-ASN' : UNKNOWN;
}

function normHp_(v) {
  var d = String(v || '').replace(/[^0-9+]/g, '');
  if (/^\+?62/.test(d)) d = '0' + d.replace(/^\+?62/, '');
  d = d.replace(/\D/g, '');
  return d.length >= 8 && d.length <= 15 ? d : '';
}
var KAWIN_LIST = ['Belum kawin', 'Kawin', 'Cerai hidup', 'Cerai mati'];
function normKawin_(v) {
  var s = String(v || '').toUpperCase();
  if (!s) return '';
  if (/BELUM|LAJANG|TIDAK KAWIN/.test(s)) return 'Belum kawin';
  if (/CERAI\s*MATI|JANDA MATI|DUDA MATI/.test(s)) return 'Cerai mati';
  if (/CERAI|JANDA|DUDA/.test(s)) return 'Cerai hidup';
  if (/KAWIN|MENIKAH|NIKAH/.test(s)) return 'Kawin';
  return '';
}
function maskHp_(h) { return h && h.length > 6 ? h.slice(0, 4) + '•'.repeat(h.length - 7) + h.slice(-3) : (h ? '•••' : ''); }

function normKedudukan_(v) {
  var s = v.toUpperCase();
  if (!s) return '';
  if (/^AKTIF$|^AKTIF\b/.test(s)) return 'Aktif';
  if (/TUGAS BELAJAR/.test(s)) return 'Tugas Belajar';
  if (/CLTN|DI LUAR TANGGUNGAN/.test(s)) return 'CLTN';
  if (/DIPEKERJAKAN|DIPERBANTUKAN/.test(s)) return 'Dipekerjakan/Diperbantukan';
  if (/PEMBERHENTIAN SEMENTARA/.test(s)) return 'Pemberhentian Sementara';
  if (/MPP|MASA PERSIAPAN PENSIUN/.test(s)) return 'Masa Persiapan Pensiun';
  if (/PURNA|PENSIUN|DIBERHENTIKAN|MENINGGAL/.test(s)) return 'Purna Tugas';
  return v.replace(/\s+/g, ' ').trim();
}

function normJk_(v) {
  var s = v.toUpperCase();
  if (/LAKI|PRIA|^L$|^1$|^M$|^MALE$/.test(s)) return 'L';
  if (/PEREMPUAN|WANITA|^P$|^2$|^W$|^F$|^FEMALE$/.test(s)) return 'P';
  return '';
}

function normGol_(v, status) {
  var s = v.toUpperCase().replace(/\s+/g, ' ');
  if (!s) return '';
  var m = s.match(/\b(IV|III|II|I)\s*[\/\-.]?\s*([A-E])\b/);
  if (m) return m[1] + '/' + m[2].toLowerCase();
  m = s.match(/\b([1-4])\s*[\/\-.]?\s*([A-E])\b/);
  if (m) return ROMAN[Number(m[1]) - 1] + '/' + m[2].toLowerCase();
  if (status === 'PPPK') {
    m = s.match(/^(?:PPPK\s*)?(?:GOL(?:ONGAN)?\.?\s*)?([IVX]{1,5}|\d{1,2})$/);
    if (m) {
      var idx = /^\d+$/.test(m[1]) ? Number(m[1]) - 1 : ROMAN.indexOf(m[1]);
      if (idx >= 0 && idx < ROMAN.length) return 'PPPK ' + ROMAN[idx];
    }
  }
  return '';
}

function normPend_(v) {
  var s = v.toUpperCase();
  if (!s) return UNKNOWN;
  if (/\bS-?3\b|DOKTOR|STRATA\s*(3|III)\b|PH\.?\s?D/.test(s)) return 'S3';
  if (/\bS-?2\b|MAGISTER|MASTER|STRATA\s*(2|II)\b|PASCA ?SARJANA|SPESIALIS/.test(s)) return 'S2';
  if (/\bD-?IV\b|\bD-?4\b|DIPLOMA\s*(IV|4)\b|SARJANA TERAPAN|S-?1 TERAPAN/.test(s)) return 'D4';
  if (/\bS-?1\b|SARJANA|STRATA\s*(1|I)\b/.test(s)) return 'S1';
  if (/\bD-?III\b|\bD-?3\b|DIPLOMA\s*(III|3)\b/.test(s)) return 'D3';
  if (/\bD-?II\b|\bD-?2\b|DIPLOMA\s*(II|2)\b/.test(s)) return 'D2';
  if (/\bD-?I\b|\bD-?1\b|DIPLOMA\s*(I|1)\b/.test(s)) return 'D1';
  if (/\bSMA\b|SLTA|\bSMK\b|\bSTM\b|SMEA|\bSMU\b|\bMA\b|PAKET C/.test(s)) return 'SMA';
  if (/\bSMP\b|SLTP|\bMTS\b|PAKET B/.test(s)) return 'SMP';
  if (/\bSD\b|SEKOLAH DASAR|\bMI\b|PAKET A/.test(s)) return 'SD';
  return UNKNOWN;
}

function strukLevel_(x) {
  x = String(x || '').toUpperCase();
  if (/\bJPT\b|PIMPINAN TINGGI|ESELON\s*(I|II|1|2)\b|^DIREKTUR|DIREKTUR JENDERAL|SEKRETARIS DIREKTORAT JENDERAL/.test(x)) return 'JPT';
  if (/ADMINISTRATOR|ESELON\s*(III|3)\b|KEPALA BAGIAN|KEPALA SUBDIREKTORAT|KASUBDIT|KABAG\b/.test(x)) return 'Administrator';
  if (/PENGAWAS|ESELON\s*(IV|4)\b|KEPALA SUBBAGIAN|KASUBBAG|KEPALA SEKSI|KASI\b/.test(x)) return 'Pengawas';
  return '';
}
/** Nama jabatan struktural (Direktur, Kepala Subdirektorat/Kasubdit, Kepala Subbagian/Kasubbag, …). */
function strukJabatan_(jabatan) { var t = String(jabatan || '').trim().toUpperCase(); return /^(DIREKTUR|KEPALA (BAGIAN|SUBDIREKTORAT|SUBBAGIAN|SEKSI)|KASUBDIT|KASUBBAG|KABAG|KASI)\b/.test(t) ? strukLevel_(t) : ''; }
function classifyJabatan_(jenis, jabatan) {
  var J = String(jenis || '').toUpperCase(), T = String(jabatan || '').toUpperCase();
  var level = strukLevel_;
  // Nama jabatan struktural selalu struktural, walaupun kolom jenis jabatan menulis "Pelaksana"
  var sj = strukJabatan_(T); if (sj) return sj;
  var fung = /FUNGSIONAL|\bJF\b|\bJFT\b|AHLI (PERTAMA|MUDA|MADYA|UTAMA)|TERAMPIL|MAHIR|PENYELIA|PEMULA/;
  var pel = /FUNGSIONAL UMUM|\bJFU\b|PELAKSANA/;
  // Nama jabatan yang memuat jenjang JF (mis. "Pengembang Teknologi Pembelajaran, Ahli Pertama") selalu Fungsional,
  // walaupun kolom jenis jabatan di file sumber menulis lain.
  if (JF_JENJANG_RE.test(T) && !level(T)) return 'Fungsional';
  if (J) {
    if (pel.test(J)) return 'Pelaksana';
    if (fung.test(J)) return 'Fungsional';
    if (/STRUKTURAL/.test(J) || level(J)) return level(J) || level(T) || 'Struktural';
  }
  if (!T) return UNKNOWN;
  if (pel.test(T)) return 'Pelaksana';
  if (fung.test(T)) return 'Fungsional';
  return level(T) || 'Pelaksana';
}

var JF_JENJANG_RE = /\b(AHLI\s+(PERTAMA|MUDA|MADYA|UTAMA)|TERAMPIL|MAHIR|PENYELIA|PEMULA)\b/i;

/** Rapikan nama jabatan: huruf kapital semua → Huruf Awal Kapital; koma sebelum jenjang dihapus. */
function tidyJab_(s) {
  s = String(s || '').replace(/\s*,\s*(?=(AHLI|TERAMPIL|MAHIR|PENYELIA|PEMULA)\b)/ig, ' ').replace(/\s+/g, ' ').trim();
  if (s && s === s.toUpperCase() && /[A-Z]/.test(s)) {
    var small = { DAN: 'dan', PADA: 'pada', DI: 'di', KE: 'ke', DARI: 'dari', YANG: 'yang', ATAU: 'atau' };
    s = s.split(' ').map(function (w, i) { return i && small[w] ? small[w] : w.charAt(0) + w.slice(1).toLowerCase(); }).join(' ');
  }
  return s;
}

/** Perbaiki penamaan unit: "Direktorat Jenderal Pendidikan Tinggi, Riset, dan Teknologi" → "Direktorat Jenderal Pendidikan Tinggi". */
function fixNarasi_(s) {
  return String(s || '').replace(/Direktorat\s+Jenderal\s+Pendidikan\s+Tinggi\s*,?\s*Riset\s*,?\s*dan\s+Teknologi/gi, 'Direktorat Jenderal Pendidikan Tinggi');
}

/** Ambil inti nama jabatan: buang keterangan unit/organisasi dan pangkat yang ditulis di belakangnya.
 *  "Kepala Subbagian Tata Usaha, Direktorat Pembelajaran dan ..." → "Kepala Subbagian Tata Usaha"
 *  "Direktur Pembelajaran dan Kemahasiswaan Direktorat Jenderal ..., Pembina Utama Madya" → "Direktur Pembelajaran dan Kemahasiswaan" */
function intiJabatan_(s) {
  s = tidyJab_(s);
  s = s.replace(/\s+pada\s+.*$/i, '');
  s = s.replace(/\s*,\s*(Direktorat|Subdirektorat|Subdit|Subbagian|Bagian|Sekretariat|Biro|Pusat|Kementerian|Ditjen|Pembina|Penata|Pengatur|Juru)\b.*$/i, '');
  s = s.replace(/\s+(Direktorat\s+Jenderal|Sekretariat\s+Direktorat\s+Jenderal|Kementerian|Ditjen)\b.*$/i, '');
  return s.replace(/[\s,\-–]+$/, '').trim();
}

function isAlihDaya_(r) { return /alih\s*daya|outsourc|ppnpn|tenaga\s+pendukung/i.test(String(r.jabatan || '') + ' ' + String(r.status || '')); }

function normJenjang_(v) {
  var s = v.toUpperCase();
  var list = ['Ahli Utama', 'Ahli Madya', 'Ahli Muda', 'Ahli Pertama', 'Penyelia', 'Mahir', 'Terampil', 'Pemula'];
  for (var i = 0; i < list.length; i++) if (s.indexOf(list[i].toUpperCase()) >= 0) return list[i];
  return '';
}

var BULAN_ID = { JAN: 1, JANUARI: 1, FEB: 2, FEBRUARI: 2, MAR: 3, MARET: 3, APR: 4, APRIL: 4, MEI: 5, MAY: 5, JUN: 6, JUNI: 6,
  JUL: 7, JULI: 7, AGU: 8, AGT: 8, AGS: 8, AGUSTUS: 8, AUG: 8, SEP: 9, SEPT: 9, SEPTEMBER: 9, OKT: 10, OKTOBER: 10, OCT: 10,
  NOV: 11, NOPEMBER: 11, NOVEMBER: 11, DES: 12, DESEMBER: 12, DEC: 12 };

/** Terima: yyyy-mm-dd, dd-mm-yyyy, dd/mm/yyyy, "12 Januari 1985", nomor seri Excel. Keluaran ISO yyyy-mm-dd. */
function normDate_(v) {
  if (!v) return '';
  var s = String(v).trim(), m, y, mo, d;
  if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/))) { d = +m[1]; mo = +m[2]; y = +m[3]; }
  else if ((m = s.match(/^(\d{1,2})[\s-]+([A-Za-z]+)\.?[\s-]+(\d{4})$/))) { d = +m[1]; mo = BULAN_ID[m[2].toUpperCase()]; y = +m[3]; }
  else if ((m = s.match(/^(\d{5})(\.\d+)?$/))) { // nomor seri Excel
    var dt = new Date(Date.UTC(1899, 11, 30) + Number(m[1]) * 86400000);
    y = dt.getUTCFullYear(); mo = dt.getUTCMonth() + 1; d = dt.getUTCDate();
  } else return '';
  var iso = y + '-' + pad2_(mo) + '-' + pad2_(d);
  return parseIso_(iso) ? iso : '';
}

/* =========================================================================
 * SESI & KEAMANAN
 * ========================================================================= */
function startSession_(u) {
  var token = randomToken_() + randomToken_();
  var s = { u: u.username, n: u.nama, r: u.role, mc: isTrue_(u.must_change), ts: Date.now() };
  putSession_(token, s);
  updateUserFields_(u.username, { last_login: new Date() });
  audit_(u.username, 'LOGIN', u.role);
  return { token: token, user: { username: u.username, nama: u.nama, role: u.role }, mustChange: s.mc };
}

function putSession_(token, s) {
  var minutes = Number(getConfig_().SESSION_MINUTES || 30);
  CacheService.getScriptCache().put('sess_' + token, JSON.stringify(s), Math.min(21600, minutes * 60));
}

function readSession_(token) {
  if (!token || typeof token !== 'string' || token.length < 40) return null;
  var raw = CacheService.getScriptCache().get('sess_' + token);
  return raw ? JSON.parse(raw) : null;
}

function killSessionsOf_(username) {
  // Sesi tersimpan per token; tandai pengguna agar sesi lamanya ditolak.
  CacheService.getScriptCache().put('revoked_' + username, String(Date.now()), 21600);
}

/** Pembungkus API: cek sesi, peran, perpanjang sesi, tangani error tanpa membocorkan detail. */
function guard_(token, roles, fn, allowMustChange) {
  return safe_(function () {
    var s = readSession_(token);
    if (!s) throw authErr_();
    var revoked = CacheService.getScriptCache().get('revoked_' + s.u);
    if (revoked) {
      var u0 = findUser_(s.u);
      if (!u0 || !isTrue_(u0.active) || !s.ts || s.ts < Number(revoked)) { CacheService.getScriptCache().remove('sess_' + token); throw authErr_(); }
    }
    if (roles.indexOf(s.r) < 0) throw userErr_('Anda tidak memiliki akses ke fitur ini.');
    if (s.mc && !allowMustChange) throw userErr_('Silakan ganti password terlebih dahulu.');
    s.ts = s.ts || Date.now();
    putSession_(token, s); // sliding expiry
    return fn(s);
  });
}

function safe_(fn) {
  try {
    return { ok: true, data: fn() };
  } catch (e) {
    if (e && e.userMessage) return { ok: false, error: e.userMessage, auth: !!e.auth };
    console.error(e && e.stack ? e.stack : e);
    return { ok: false, error: 'Terjadi kesalahan pada server. Silakan coba lagi.' };
  }
}
function userErr_(m) { var e = new Error(m); e.userMessage = m; return e; }
function authErr_() { var e = userErr_('Sesi berakhir. Silakan masuk kembali.'); e.auth = true; return e; }

function hashPw_(pw, salt) {
  var pepper = PropertiesService.getScriptProperties().getProperty('PEPPER') || '';
  var h = salt + ':' + pw;
  for (var i = 0; i < HASH_ITER; i++) h = toHex_(Utilities.computeHmacSha256Signature(h + salt, pepper));
  return h;
}

function validatePw_(pw, username) {
  pw = String(pw || '');
  if (pw.length < 10) throw userErr_('Password minimal 10 karakter.');
  if (!/[A-Za-z]/.test(pw) || !/[0-9]/.test(pw)) throw userErr_('Password harus mengandung huruf dan angka.');
  if (pw.toLowerCase().indexOf(username) >= 0) throw userErr_('Password tidak boleh memuat username.');
}

function constEq_(a, b) {
  a = String(a || ''); b = String(b || '');
  if (a.length !== b.length) return false;
  var r = 0;
  for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}

function randomToken_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8); }
function toHex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join(''); }
function maskNip_(nip) { return nip && nip.length > 8 ? nip.slice(0, 4) + '•'.repeat(nip.length - 8) + nip.slice(-4) : (nip ? '••••' : ''); }
function maskEmail_(e) { var p = e.split('@'); return p[0].slice(0, 2) + '•••@' + p[1]; }

/* =========================================================================
 * PENYIMPANAN
 * ========================================================================= */
function db_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw userErr_('Aplikasi belum di-setup. Admin perlu menjalankan fungsi setup().');
  return SpreadsheetApp.openById(id);
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}

/** Kelas jabatan resmi per nama jabatan: Kepmen 181/M/KEP/2026 + pembaruan formasi. */
function kelasResmi_() {
  var m = {};
  PETA_UNITS.forEach(function (u) { u.rows.forEach(function (row) { m[jabKey_(row[0])] = row[1]; }); });
  try {
    var sh = db_().getSheetByName(FORMASI_SHEET);
    if (sh) sh.getDataRange().getValues().slice(1).forEach(function (r) { if (r[0] && Number(r[1])) m[jabKey_(intiJabatan_(r[0]))] = Number(r[1]); });
  } catch (e) { /* abaikan */ }
  return m;
}

/** Data pegawai gabungan (impor + pemutakhiran). Pegawai yang sudah purna tugas tidak diikutkan,
 *  kecuali denganPurna = true (dipakai layanan & tim kerja untuk menampilkan/mengembalikan statusnya). */
function readRecords_(denganPurna) {
  var KELAS = kelasResmi_(), today = isoDate_(new Date());
  var PROF = {};
  try { PROF = getProfilMap_(); } catch (e) { PROF = {}; }
  var sh = db_().getSheetByName(SH.DATA);
  var v = sh.getDataRange().getValues();
  var out = [];
  if (!v.length) return out;
  var head = v[0].map(String); // baca berdasarkan judul kolom, aman bila susunan kolom berubah
  for (var i = 1; i < v.length; i++) {
    var o = {};
    FIELDS.forEach(function (f) { var j = head.indexOf(f); o[f] = j >= 0 && v[i][j] != null ? String(v[i][j]) : ''; });
    ['jabatan', 'unit_kerja', 'satker', 'eselon1', 'unor_induk'].forEach(function (f) { o[f] = fixNarasi_(o[f]); });
    if (isAlihDaya_(o)) { o.status = 'Non-ASN'; o.jenis_jabatan = 'Alih Daya'; }
    // Koreksi data lama: jabatan berjenjang JF yang terlanjur tersimpan sebagai Pelaksana
    var sjb = o.jenis_jabatan !== 'Alih Daya' ? strukJabatan_(o.jabatan) : '';
    if (sjb && ['JPT', 'Administrator', 'Pengawas'].indexOf(o.jenis_jabatan) < 0) o.jenis_jabatan = sjb;
    if (o.jenis_jabatan !== 'Fungsional' && JF_JENJANG_RE.test(o.jabatan) &&
        ['JPT', 'Administrator', 'Pengawas', 'Alih Daya'].indexOf(o.jenis_jabatan) < 0) {
      o.jenis_jabatan = 'Fungsional';
      if (!o.jenjang) o.jenjang = normJenjang_(o.jabatan);
    }
    // Data hasil pemutakhiran layanan (diverifikasi TU) diutamakan atas data impor
    var pf = o.nip && PROF[o.nip];
    o._imp = {}; OVR_FIELDS.forEach(function (f) { o._imp[f] = o[f] || ''; });
    o._konflik = pf ? konflikProfil_(pf, o._imp) : [];
    if (pf) {
      if (pf.pendidikan) o.pendidikan = normPend_(pf.pendidikan);
      if (pf.jurusan) o.jurusan = pf.jurusan;
      if (pf.golongan) o.golongan = pf.golongan;
      if (pf.tmt_gol) o.tmt_gol = pf.tmt_gol;
      if (pf.tmt_jabatan) o.tmt_jabatan = pf.tmt_jabatan;
      if (pf.kedudukan) o.kedudukan = kedTampil_(pf.kedudukan, pf.tubel_kategori);
      if (pf.kedudukan === 'Purna Tugas') { o.tmt_purna = pf.tmt_purna || ''; o.kedudukan = o.tmt_purna > today ? 'Aktif' : 'Purna Tugas'; }
      ['tgl_lahir', 'alamat', 'no_hp', 'status_kawin', 'jml_anak'].forEach(function (f) { if (pf[f] !== '' && pf[f] != null) o[f] = pf[f]; });
      if (pf.jabatan && o.jenis_jabatan !== 'Alih Daya') {
        o.jabatan = pf.jabatan;
        o.jenis_jabatan = classifyJabatan_('', pf.jabatan);
        o.jenjang = o.jenis_jabatan === 'Fungsional' ? normJenjang_(pf.jabatan) : '';
      }
    }
    // Kelas jabatan mengikuti Kepmen 181/M/KEP/2026 untuk jabatan yang ada di peta jabatan;
    // kelas yang dimutakhirkan TU (mis. penyesuaian SK terbaru) diutamakan.
    var kr = KELAS[jabKey_(intiJabatan_(o.jabatan))];
    if (kr && o.jenis_jabatan !== 'Alih Daya') { o.kelas_sumber = o.kelas_jabatan; o.kelas_jabatan = String(kr); }
    if (pf && pf.kelas_jabatan && o.jenis_jabatan !== 'Alih Daya') { if (!o.kelas_sumber) o.kelas_sumber = o.kelas_jabatan; o.kelas_jabatan = String(pf.kelas_jabatan); }
    o._purna = kedBase_(o.kedudukan) === 'Purna Tugas';
    if ((o.nama || o.nip) && (denganPurna || !o._purna)) out.push(o);
  }
  return out;
}

function readImports_() {
  var v = db_().getSheetByName(SH.IMPORTS).getDataRange().getValues();
  var out = [];
  for (var i = 1; i < v.length; i++) { var o = {}; IMPORT_HEADERS.forEach(function (h, j) { o[h] = v[i][j]; }); o.tgl = new Date(o.waktu); o.waktu = fmtDate_(o.tgl); out.push(o); }
  return out;
}

function readConfigRaw_(sh) {
  var v = sh.getDataRange().getValues(), o = {};
  for (var i = 1; i < v.length; i++) if (v[i][0]) o[v[i][0]] = String(v[i][1]);
  return o;
}
function getConfig_() {
  var o = {};
  Object.keys(DEFAULT_CONFIG).forEach(function (k) { o[k] = DEFAULT_CONFIG[k]; });
  var raw = readConfigRaw_(db_().getSheetByName(SH.CONFIG));
  Object.keys(raw).forEach(function (k) { o[k] = raw[k]; });
  return o;
}

function getUsers_() {
  var v = db_().getSheetByName(SH.USERS).getDataRange().getValues();
  var out = [];
  for (var i = 1; i < v.length; i++) { var o = {}; USER_HEADERS.forEach(function (h, j) { o[h] = v[i][j]; }); o.username = String(o.username); if (o.username) out.push(o); }
  return out;
}
function findUser_(username) {
  username = String(username || '').toLowerCase();
  var list = getUsers_();
  for (var i = 0; i < list.length; i++) if (list[i].username.toLowerCase() === username) return list[i];
  return null;
}
function createUser_(u, pw, mustChange) {
  var salt = randomToken_();
  db_().getSheetByName(SH.USERS).appendRow([u.username, u.nama || '', u.email || '', u.role, salt, hashPw_(pw, salt), 'TRUE', mustChange ? 'TRUE' : 'FALSE', new Date(), '']);
}
function updateUserFields_(username, fields) {
  var sh = db_().getSheetByName(SH.USERS);
  var v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === username.toLowerCase()) {
      Object.keys(fields).forEach(function (k) { var c = USER_HEADERS.indexOf(k); if (c >= 0) sh.getRange(i + 1, c + 1).setValue(fields[k]); });
      return;
    }
  }
}

function audit_(username, aksi, ket) {
  try { db_().getSheetByName(SH.AUDIT).appendRow([new Date(), username, aksi, String(ket || '').slice(0, 200)]); } catch (e) { console.error(e); }
}

/* =========================================================================
 * UTILITAS
 * ========================================================================= */
function countBy_(arr, key) { var o = {}; arr.forEach(function (r) { var k = r[key] || UNKNOWN; o[k] = (o[k] || 0) + 1; }); return o; }
function ordered_(counts, order) {
  var out = [];
  order.forEach(function (k) { if (counts[k]) out.push({ label: k, value: counts[k] }); });
  Object.keys(counts).forEach(function (k) { if (order.indexOf(k) < 0) out.push({ label: k, value: counts[k] }); });
  return out;
}
function sortedDesc_(counts) { return Object.keys(counts).map(function (k) { return { label: k, value: counts[k] }; }).sort(function (a, b) { return b.value - a.value; }); }
function countJab_(recs, jenis) {
  var o = {};
  recs.forEach(function (r) { if (r.jenis_jabatan === jenis && r.jabatan) { var k = jabNama_(r); o[k] = (o[k] || 0) + 1; } });
  return o;
}
function topN_(arr, n) {
  if (arr.length <= n) return arr;
  var rest = arr.slice(n - 1).reduce(function (s, x) { return s + x.value; }, 0);
  return arr.slice(0, n - 1).concat([{ label: 'Lainnya (' + (arr.length - n + 1) + ' kategori)', value: rest }]);
}
function isTrue_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function pad2_(n) { return ('0' + n).slice(-2); }
function parseIso_(s) {
  var m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  var d = new Date(+m[1], +m[2] - 1, +m[3]);
  if (d.getFullYear() !== +m[1] || d.getMonth() !== +m[2] - 1 || d.getDate() !== +m[3]) return null;
  if (+m[1] < 1900 || +m[1] > 2100) return null;
  return d;
}
function diffYM_(a, b) {
  var y = b.getFullYear() - a.getFullYear(), m = b.getMonth() - a.getMonth();
  if (b.getDate() < a.getDate()) m--;
  if (m < 0) { y--; m += 12; }
  return { y: y, m: m };
}
function addMonths_(d, n) { return new Date(d.getFullYear(), d.getMonth() + n, d.getDate()); }
var BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
function fmtDate_(d) { return d && !isNaN(d) ? d.getDate() + ' ' + BLN[d.getMonth()] + ' ' + d.getFullYear() : ''; }
function fmtMonth_(d) { return d ? BLN[d.getMonth()] + ' ' + d.getFullYear() : ''; }
function fmtDateTime_(d) { d = new Date(d); return isNaN(d) ? '' : fmtDate_(d) + ' ' + pad2_(d.getHours()) + ':' + pad2_(d.getMinutes()); }


/* ===================== ANALISIS BEBAN KERJA (program/kegiatan per penanggung jawab substansi) =====================
 * Sebaran rincian output (RO), pagu, dan penanggung jawab disimpan HANYA di spreadsheet basis data (privat).
 * Anggota tiap PJ diambil dari TIM_KERJA yang tersinkron dengan data nominatif. Analisis dihitung di peramban. */
var BEBAN_SHEET = 'BEBAN_KERJA', BEBAN_META_SHEET = 'BEBAN_KERJA_META', BEBAN_ARSIP_SHEET = 'BEBAN_KERJA_ARSIP';
var BEBAN_FIELDS = ['id', 'kode_ro', 'ro', 'target', 'satuan', 'pagu', 'tim_file', 'pj_file', 'program', 'kegiatan', 'unit_tim', 'unit_sub',
  'bobot', 'jml_kegiatan', 'jam_kerja', 'catatan', 'urut', 'diubah_oleh', 'waktu', 'rincian_jam'];
var BEBAN_META_KEYS = ['dasar', 'tahun', 'w_pagu', 'w_keg', 'jam_efektif', 'batas_tinggi', 'batas_rendah', 'jam_mode', 'tahun_kal', 'jam_hari', 'allowance', 'cuti_lain'];
var BEBAN_META_DEF = { dasar: '', tahun: '', w_pagu: '50', w_keg: '50', jam_efektif: '1250', batas_tinggi: '1.2', batas_rendah: '0.8',
  jam_mode: 'kalender', tahun_kal: '2026', jam_hari: '7.5', allowance: '30', cuti_lain: '0' };

function bebanSheet_() {
  var sh = ensureSheet_(db_(), BEBAN_SHEET, BEBAN_FIELDS);
  if (String(sh.getRange(1, 20).getValue()) !== 'rincian_jam') sh.getRange(1, 20).setValue('rincian_jam'); // kolom baru pada lembar lama
  sh.getRange('A:T').setNumberFormat('@');
  return sh;
}
function getBebanRows_() {
  var sh = db_().getSheetByName(BEBAN_SHEET); if (!sh) return [];
  var v = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    var o = { _row: i + 1 }; BEBAN_FIELDS.forEach(function (f, j) { o[f] = v[i][j] instanceof Date ? fmtDateTime_(v[i][j]) : String(v[i][j] == null ? '' : v[i][j]); });
    o.urut = Number(o.urut) || i; out.push(o);
  }
  return out.sort(function (a, b) { return a.urut - b.urut; });
}
function getBebanMeta_() {
  var sh = db_().getSheetByName(BEBAN_META_SHEET), o = {};
  BEBAN_META_KEYS.forEach(function (k) { o[k] = BEBAN_META_DEF[k]; });
  if (!sh) return o;
  sh.getDataRange().getValues().slice(1).forEach(function (r) { if (BEBAN_META_KEYS.indexOf(String(r[0])) >= 0 && String(r[1]) !== '') o[r[0]] = String(r[1]); });
  return o;
}
function cleanBebanMeta_(m) {
  m = m || {}; var o = {};
  var num = function (k, lo, hi) { var x = Number(String(m[k] == null ? BEBAN_META_DEF[k] : m[k]).replace(',', '.')); if (!isFinite(x) || x < lo || x > hi) throw userErr_('Nilai ' + k + ' harus ' + lo + '–' + hi + '.'); return String(x); };
  o.dasar = String(m.dasar || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, 300);
  o.tahun = String(m.tahun || '').replace(/\D/g, '').slice(0, 4);
  o.w_pagu = num('w_pagu', 0, 100); o.w_keg = num('w_keg', 0, 100);
  if (Number(o.w_pagu) + Number(o.w_keg) <= 0) throw userErr_('Bobot anggaran dan kegiatan tidak boleh keduanya 0.');
  o.jam_efektif = num('jam_efektif', 100, 3000); o.batas_tinggi = num('batas_tinggi', 1, 5); o.batas_rendah = num('batas_rendah', 0, 1);
  o.jam_mode = String(m.jam_mode || BEBAN_META_DEF.jam_mode) === 'manual' ? 'manual' : 'kalender';
  o.tahun_kal = String(m.tahun_kal || BEBAN_META_DEF.tahun_kal).replace(/\D/g, '').slice(0, 4) || BEBAN_META_DEF.tahun_kal;
  o.jam_hari = num('jam_hari', 1, 12); o.allowance = num('allowance', 0, 60); o.cuti_lain = num('cuti_lain', 0, 60);
  return o;
}
function writeBebanMeta_(meta) {
  var sh = ensureSheet_(db_(), BEBAN_META_SHEET, ['kunci', 'nilai']);
  sh.getRange('A:B').setNumberFormat('@');
  var rows = BEBAN_META_KEYS.map(function (k) { return [k, meta[k]]; });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
}
function cleanBebanItem_(d) {
  d = d || {};
  var str = function (k, n) { return String(d[k] == null ? '' : d[k]).replace(/[\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, n); };
  var num = function (k, lo, hi, def) {
    var raw = String(d[k] == null ? '' : d[k]).trim(); if (raw === '') return def;
    var x = Number(raw.replace(/[^\d.,-]/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'));
    if (!isFinite(x) || x < lo || x > hi) throw userErr_('Nilai ' + k + ' tidak valid.');
    return String(Math.round(x * 100) / 100);
  };
  var o = { kode_ro: str('kode_ro', 30), ro: str('ro', 300), target: num('target', 0, 1e9, ''), satuan: str('satuan', 40), pagu: num('pagu', 0, 1e14, '0'),
    tim_file: str('tim_file', 120), pj_file: str('pj_file', 200), program: str('program', 400), kegiatan: str('kegiatan', 1500),
    unit_tim: str('unit_tim', 120), unit_sub: str('unit_sub', 160), bobot: num('bobot', 1, 5, '2'), jml_kegiatan: num('jml_kegiatan', 1, 200, '1'),
    jam_kerja: num('jam_kerja', 0, 1e6, ''), catatan: str('catatan', 300), rincian_jam: '' };
  if (!o.ro && !o.program) throw userErr_('Rincian output atau program wajib diisi.');
  var rj = cleanRincianJam_(d.rincian_jam);
  if (rj) { o.rincian_jam = rj.json; o.jam_kerja = String(rj.jam); }
  return o;
}
/** Rincian jam kerja ABK: {j: jenis, t: [[tahapan, norma jam, volume, satuan], ...]}; jam kerja = Σ norma × volume. */
function cleanRincianJam_(v) {
  if (v == null || v === '') return null;
  var o; try { o = typeof v === 'string' ? JSON.parse(v) : v; } catch (e) { throw userErr_('Rincian jam kerja tidak valid.'); }
  if (!o || !Array.isArray(o.t)) throw userErr_('Rincian jam kerja tidak valid.');
  if (o.t.length > 40) throw userErr_('Rincian jam kerja maksimal 40 tahapan.');
  var jenis = String(o.j || 'manual').replace(/[^a-z]/g, '').slice(0, 12), jam = 0;
  var t = o.t.map(function (r) {
    var nama = String(r[0] == null ? '' : r[0]).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, 160), norma = Number(r[1]), vol = Number(r[2]), sat = String(r[3] == null ? '' : r[3]).trim().slice(0, 30);
    if (!nama) throw userErr_('Nama tahapan wajib diisi.');
    if (!isFinite(norma) || norma < 0 || norma > 10000 || !isFinite(vol) || vol < 0 || vol > 1e6) throw userErr_('Norma waktu/volume tahapan "' + nama.slice(0, 40) + '" tidak valid.');
    norma = Math.round(norma * 100) / 100; vol = Math.round(vol * 100) / 100; jam += norma * vol;
    var fg = String(r[4] == null ? '' : r[4]).replace(/[^a-z]/g, '').slice(0, 12);
    return fg ? [nama, norma, vol, sat, fg] : [nama, norma, vol, sat];
  }).filter(function (r) { return r[0]; });
  if (!t.length) return null;
  var json = JSON.stringify({ j: jenis, t: t, c: String(o.c || '').slice(0, 300) });
  if (json.length > 45000) throw userErr_('Rincian jam kerja terlalu panjang.');
  return { json: json, jam: Math.round(jam) };
}
function bebanRowArr_(id, o, urut, user) {
  return [id, o.kode_ro, o.ro, o.target, o.satuan, o.pagu, o.tim_file, o.pj_file, o.program, o.kegiatan, o.unit_tim, o.unit_sub,
    o.bobot, o.jml_kegiatan, o.jam_kerja, o.catatan, String(urut), user, new Date(), o.rincian_jam || ''];
}
function apiGetBebanKerja(token) {
  return guard_(token, ROLES, function (s) {
    var rows = getBebanRows_().map(function (r) { var o = {}; BEBAN_FIELDS.forEach(function (f) { o[f] = r[f]; }); o.diubah = (r.diubah_oleh || '') + (r.waktu ? ' · ' + r.waktu : ''); return o; });
    audit_(s.u, 'LIHAT_BEBAN_KERJA', rows.length + ' kegiatan');
    return { items: rows, meta: getBebanMeta_(), canEdit: PETA_EDITORS.indexOf(s.r) >= 0 };
  });
}
function apiSaveBebanItem(token, d) {
  return guard_(token, PETA_EDITORS, function (s) {
    var o = cleanBebanItem_(d), id = String((d || {}).id || '');
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var sh = bebanSheet_(), rows = getBebanRows_(), old = id ? rows.filter(function (r) { return r.id === id; })[0] : null;
      if (id && !old) throw userErr_('Data kegiatan tidak ditemukan. Muat ulang halaman.');
      var urut = old ? old.urut : (rows.length ? Math.max.apply(null, rows.map(function (r) { return r.urut; })) + 1 : 1);
      var row = bebanRowArr_(old ? old.id : 'bk-' + randomToken_().slice(0, 10), o, urut, s.u);
      if (old) sh.getRange(old._row, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    } finally { lock.releaseLock(); }
    audit_(s.u, id ? 'UBAH_BEBAN_KERJA' : 'TAMBAH_BEBAN_KERJA', (o.kode_ro || '') + ' → ' + (o.unit_sub || o.unit_tim || 'belum dipetakan'));
    return true;
  });
}
/** Simpan rincian jam kerja ABK banyak kegiatan sekaligus (estimasi otomatis). */
function apiSaveBebanJamBulk(token, list) {
  return guard_(token, PETA_EDITORS, function (s) {
    if (!Array.isArray(list) || !list.length || list.length > 500) throw userErr_('Data jam kerja tidak valid.');
    var n = 0, lock = LockService.getScriptLock(); lock.waitLock(30000);
    try {
      var sh = bebanSheet_(), rows = getBebanRows_(), by = {}; rows.forEach(function (r) { by[r.id] = r; });
      list.forEach(function (d) {
        var old = by[String(d.id || '')]; if (!old) return;
        var x = {}; BEBAN_FIELDS.forEach(function (f) { x[f] = old[f]; });
        x.rincian_jam = d.rincian_jam; if (d.jml_kegiatan) x.jml_kegiatan = d.jml_kegiatan;
        var o = cleanBebanItem_(x);
        sh.getRange(old._row, 1, 1, BEBAN_FIELDS.length).setValues([bebanRowArr_(old.id, o, old.urut, s.u)]); n++;
      });
    } finally { lock.releaseLock(); }
    audit_(s.u, 'ESTIMASI_JAM_BEBAN_KERJA', n + ' kegiatan');
    return { jumlah: n };
  });
}
function apiDeleteBebanItem(token, id) {
  return guard_(token, PETA_EDITORS, function (s) {
    var lock = LockService.getScriptLock(), info = ""; lock.waitLock(20000);
    try {
      var old = getBebanRows_().filter(function (r) { return r.id === String(id || ''); })[0];
      if (!old) throw userErr_('Data kegiatan tidak ditemukan.');
      info = old.kode_ro + ' ' + old.ro.slice(0, 60);
      db_().getSheetByName(BEBAN_SHEET).deleteRow(old._row);
    } finally { lock.releaseLock(); }
    audit_(s.u, 'HAPUS_BEBAN_KERJA', info);
    return true;
  });
}
function apiSaveBebanMeta(token, meta) {
  return guard_(token, PETA_EDITORS, function (s) {
    var m = cleanBebanMeta_(meta);
    writeBebanMeta_(m);
    audit_(s.u, 'UBAH_PENGATURAN_BEBAN_KERJA', 'bobot ' + m.w_pagu + '/' + m.w_keg + ' · jam ' + m.jam_efektif);
    return m;
  });
}
function apiReplaceBebanKerja(token, rows, meta) {
  return guard_(token, PETA_EDITORS, function (s) {
    if (!Array.isArray(rows) || !rows.length || rows.length > 2000) throw userErr_('Data program/kegiatan tidak valid.');
    var clean = rows.map(function (d) { return cleanBebanItem_(d); });
    var cur = getBebanMeta_(); Object.keys(meta || {}).forEach(function (k) { if (meta[k] != null && meta[k] !== '') cur[k] = meta[k]; });
    var m = cleanBebanMeta_(cur);
    var lock = LockService.getScriptLock(); lock.waitLock(30000);
    try {
      var old = getBebanRows_();
      if (old.length) {
        var ar = ensureSheet_(db_(), BEBAN_ARSIP_SHEET, ['diarsipkan', 'oleh', 'dasar'].concat(BEBAN_FIELDS));
        ar.getRange(ar.getLastRow() + 1, 1, old.length, 3 + BEBAN_FIELDS.length).setValues(old.map(function (r) {
          return [new Date(), s.u, getBebanMeta_().dasar].concat(BEBAN_FIELDS.map(function (f) { return String(r[f] == null ? '' : r[f]); }));
        }));
      }
      var sh = bebanSheet_();
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, BEBAN_FIELDS.length).clearContent();
      sh.getRange(2, 1, clean.length, BEBAN_FIELDS.length).setValues(clean.map(function (o, i) { return bebanRowArr_('bk-' + randomToken_().slice(0, 10), o, i + 1, s.u); }));
      writeBebanMeta_(m);
    } finally { lock.releaseLock(); }
    audit_(s.u, 'IMPOR_BEBAN_KERJA', clean.length + ' kegiatan · ' + (m.dasar || '').slice(0, 80));
    return { jumlah: clean.length };
  });
}

