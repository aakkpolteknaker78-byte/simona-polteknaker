/* DIBANGKITKAN OTOMATIS dari backend/*.gs oleh tools/build-bundle.js — jangan diedit. */
(function (root) {
function SimonaBackend(G) {
var SpreadsheetApp = G.SpreadsheetApp; var CacheService = G.CacheService; var PropertiesService = G.PropertiesService; var LockService = G.LockService; var Utilities = G.Utilities; var Session = G.Session; var ContentService = G.ContentService; var DriveApp = G.DriveApp; var MailApp = G.MailApp; var UrlFetchApp = G.UrlFetchApp; var ScriptApp = G.ScriptApp; var Logger = G.Logger; var console = G.console;
// ---- Config.gs
/**
 * SI-MONA Polteknaker — Config.gs
 * Konstanta aplikasi: skema tabel, peran, bidang, jenis dokumen, pengaturan bawaan, pemetaan awal.
 * Tidak ada rahasia di berkas ini. Rahasia (SESSION_SECRET, ID spreadsheet) ada di Script Properties.
 */
var APP_VERSION = '2.1.0';
var APP_NAMA = 'SI-MONA Polteknaker';

/** Skema Google Sheets: nama tab → urutan kolom. Kolom dibaca berdasarkan NAMA header, bukan posisi. */
var SKEMA = {
  PENGATURAN: ['key', 'value', 'keterangan'],
  USERS: ['id', 'email', 'nama', 'jabatan', 'role', 'bidang', 'unit', 'salt', 'hash', 'aktif', 'created_at', 'last_login'],
  MAP_BIDANG: ['sub_key', 'bidang', 'uraian'],
  SAKTI: ['ta', 'bulan', 'kro', 'kro_nama', 'ro', 'ro_nama', 'komp', 'komp_nama', 'sub', 'sub_nama', 'sub_key', 'akun', 'akun_nama', 'pagu', 'lock', 'lalu', 'ini', 'sd', 'sisa', 'batch_id'],
  SAKTI_DETIL: ['ta', 'bulan', 'sub_key', 'akun', 'kode', 'uraian', 'pagu', 'lalu', 'ini', 'sd', 'sisa', 'batch_id'],
  BULANAN: ['ta', 'bulan', 'sub_key', 'nilai', 'sumber'],
  RPD: ['ta', 'sub_key', 'bulan', 'nilai'],
  KEGIATAN: ['id', 'ta', 'bulan', 'sub_key', 'akun', 'uraian', 'nilai', 'status_bayar', 'no_sp2d', 'bidang', 'unit', 'status_verifikasi', 'catatan', 'input_by', 'created_at', 'updated_at'],
  DOKUMEN: ['id', 'jenis', 'ta', 'bulan', 'sub_key', 'bidang', 'unit', 'nama_file', 'file_id', 'mime', 'ukuran_kb', 'keterangan', 'uploader', 'created_at'],
  LOG_IMPORT: ['batch_id', 'jenis', 'nama_file', 'ta', 'bulan', 'jumlah_baris', 'total_pagu', 'total_realisasi', 'status', 'user', 'waktu'],
  AUDIT_LOG: ['waktu', 'user', 'aksi', 'objek', 'detail']
};

/** Kolom kode disimpan sebagai TEKS agar '052' / '001' tidak berubah menjadi angka. */
var KOLOM_TEKS = {
  PENGATURAN: ['key', 'value'],
  MAP_BIDANG: ['sub_key'],
  SAKTI: ['kro', 'ro', 'komp', 'sub', 'sub_key', 'akun'],
  SAKTI_DETIL: ['sub_key', 'akun', 'kode'],
  BULANAN: ['sub_key'],
  RPD: ['sub_key'],
  KEGIATAN: ['sub_key', 'akun', 'no_sp2d'],
  DOKUMEN: ['sub_key'],
  USERS: ['salt', 'hash']
};

/** Tab yang perubahannya TIDAK membatalkan cache data dashboard (L2). */
var TAB_TANPA_VERSI_DATA = { USERS: 1, AUDIT_LOG: 1 };

var ROLES = { SUPERADMIN: 'Super Admin', OPERATOR: 'Operator', PIMPINAN: 'Pimpinan' };
var BIDANG = ['Bidang I', 'Bidang II', 'Bidang III'];
var BIDANG_NAMA = { 'Bidang I': 'Akademik', 'Bidang II': 'Umum dan Keuangan', 'Bidang III': 'Kemahasiswaan dan Kerja Sama' };

/** Tujuh jenis berkas pendukung (kode → nama folder/menu). */
var JENIS_DOK = {
  CMS: 'Bukti Transfer CMS',
  PAJAK: 'SSE dan Bukti Setor Pajak',
  SBM: 'SBM',
  SP2D: 'SP2D',
  BARJAS: 'Dokumen Barjas',
  PERSEDIAAN: 'Persediaan',
  LPJ: 'LPJ'
};
var MIME_BOLEH = { 'application/pdf': 'pdf', 'image/jpeg': 'jpg', 'image/png': 'png' };
var MAKS_UNGGAH_BYTE = 10 * 1024 * 1024;
var NAMA_BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

/** Pengaturan umum (Kelas C, boleh di sheet). Hanya kunci di daftar ini yang bisa diubah lewat API. */
var PENGATURAN_AWAL = [
  ['NAMA_APP', 'SI-MONA Polteknaker', 'Nama aplikasi'],
  ['INSTANSI', 'Politeknik Ketenagakerjaan', 'Nama instansi'],
  ['KEMENTERIAN', 'Kementerian Ketenagakerjaan Republik Indonesia', 'Baris pertama kop rekap'],
  ['ALAMAT', '', 'Alamat instansi untuk kop rekap PDF'],
  ['TA_AKTIF', '2026', 'Tahun anggaran aktif'],
  ['LOGO_URL', '', 'URL logo (PNG/JPG) untuk kop rekap PDF dan tampilan'],
  ['AMBANG_RENDAH', '50', 'Ambang realisasi rendah bawaan (%)'],
  ['TARGET_BULANAN', '5,10,20,25,30,40,50,60,70,80,90,100', 'Target serapan kumulatif Jan–Des (%), pisahkan koma. GANTI dengan target resmi.'],
  ['TTD_KOTA', 'Jakarta', 'Kota pada kolom tanda tangan'],
  ['TTD_JABATAN', 'Direktur Politeknik Ketenagakerjaan', 'Jabatan penanda tangan rekap'],
  ['TTD_NAMA', '', 'Nama penanda tangan rekap'],
  ['TTD_NIP', '', 'NIP penanda tangan rekap'],
  ['EMAIL_REKAP', '', 'Penerima rekap bulanan (pisahkan koma)'],
  ['KIRIM_PERINGATAN', 'YA', 'Kirim email peringatan serapan rendah (YA/TIDAK)'],
  ['KEEP_WARM', 'YA', 'Hangatkan cache tiap 5 menit (YA/TIDAK)']
];
var PENGATURAN_BOLEH_UBAH = PENGATURAN_AWAL.map(function (r) { return r[0]; });
/** Pengaturan yang boleh dikirim ke semua pengguna yang sudah login. */
var PENGATURAN_PUBLIK = ['NAMA_APP', 'INSTANSI', 'TA_AKTIF', 'LOGO_URL', 'AMBANG_RENDAH', 'TARGET_BULANAN'];

/** Pemetaan awal sub komponen → bidang (dari file Realisasi Anggaran 2026, sheet Bidang I/II/III & Tabel Bidang). */
var MAP_AWAL = [
  ["AEA.001.052.0A","Bidang I","Sertifikasi Dosen"],
  ["AEA.001.052.0B","Bidang I","Lembaga Sertifikasi Profesi Polteknaker"],
  ["AEA.001.052.0C","Bidang I","Sertifikasi TOEIC Mahasiswa"],
  ["AEA.001.052.0E","Bidang I","TOEIC Prediction Test (seluruh kelas)"],
  ["AEA.001.052.0F","Bidang I","Pelatihan peningkatan keterampilan bahasa Inggris"],
  ["AEA.001.054.0A","Bidang I","Magang Dosen Politeknik Ketengakerjaan"],
  ["AEA.001.054.0B","Bidang II","Pelatihan Tenaga Kependidikan"],
  ["AEA.002.051.0A","Bidang III","Penerimaan Mahasiswa Baru Politeknik Ketenagakerjaan"],
  ["AEA.002.051.0B","Bidang III","Pengenalan Kehidupan Kampus Mahasiswa Baru"],
  ["AEA.002.052.0A","Bidang III","Indonesian Conference on Industrial Relations (ICON IR)"],
  ["AEA.002.052.0B","Bidang III","MSDM Festival"],
  ["AEA.002.052.0C","Bidang III","Konferensi K3 (INCOSHET) Prodi K3"],
  ["AEA.002.052.0D","Bidang III","Pembinaan Prestasi Mahasiswa"],
  ["AEA.002.052.0E","Bidang III","Bootcamp Ergonomi"],
  ["AEA.002.053.0A","Bidang III","Unit Kegiatan Mahasiswa Polteknaker"],
  ["AEA.002.053.0B","Bidang III","Partisipasi Forum Perguruan Tinggi"],
  ["AEA.002.054.0A","Bidang III","Hacksprint"],
  ["AEA.002.054.0B","Bidang III","Temu Alumni"],
  ["AEA.002.054.0C","Bidang III","Mentoring Pembinaan Karakter dan Penguatan Nilai-Nilai Keagamaan Mahasiswa"],
  ["AEA.002.054.0D","Bidang III","Training of Trainers Pembimbing Kerohanian Mahasiswa"],
  ["AEA.002.054.0E","Bidang III","Pembinaan Karakter Empathy Care"],
  ["AEA.002.054.0F","Bidang III","Latihan Dasar kepemimpinan (LDKM) bagi UKM dan Ormawa"],
  ["AEA.002.054.0G","Bidang III","Career Preparation Program"],
  ["AEA.002.054.0H","Bidang III","Pelatihan First Aid"],
  ["AEA.002.054.0I","Bidang III","Pelatihan Pengembangan Karakter"],
  ["AEA.002.054.0J","Bidang III","Pengembangan kewirausahaan Mahasiswa"],
  ["AEA.003.051.0A","Bidang II","Penyusunan Laporan Keuangan dan BMN"],
  ["AEA.003.051.0B","Bidang II","Penyusunan SPIP (Sistem Pengendalian Internal Pemerintah)"],
  ["AEA.003.051.0C","Bidang II","Pengelolaan Arsip dan Persuratan"],
  ["AEA.003.051.0D","Bidang II","Sosialisasi Pembangunan dan Penerapan ZI di lingkungan Polteknaker"],
  ["AEA.003.051.0E","Bidang II","Koordinasi Lintas Sektor"],
  ["AEA.003.051.0F","Bidang II","Penyusunan Program Kerja. Anggaran 2027 dan Revisi/Review Anggaran 2026"],
  ["AEA.003.051.0G","Bidang II","Polteknaker Menuju Satker PNBP dan BLU"],
  ["AEA.003.051.0H","Bidang II","Penyusunan Dokumen SKP Pegawai"],
  ["AEA.003.051.0I","Bidang II","Penyusunan Anjab dan ABK"],
  ["AEC.001.051.0A","Bidang III","Monitoring dan Survei Administrasi Kerjasama Polteknaker dengan Industri"],
  ["AEC.001.051.0B","Bidang III","Tindak Lanjut Kerjasama dengan Pemerintah Luar Negeri"],
  ["AEC.001.051.0C","Bidang III","Innovation On Manapower Summit"],
  ["AEC.001.051.0D","Bidang III","Pilot Project Jejaring Kawasan Industri"],
  ["AEC.001.051.0E","Bidang III","Evaluasi MoU Dunia Usaha Dunia Industri (DUDI)"],
  ["CAA.001.051.0A","Bidang II","Pengadaan Peralatan Fasilitas Perkantoran"],
  ["CBJ.001.051.0A","Bidang II","Belanja Modal Gedung dan Bangunan"],
  ["EBA.994.001.0A","Bidang II","Pembayaran Gaji dan Tunjangan PNS"],
  ["EBA.994.001.0B","Bidang II","Pembayaran Gaji dan Tunjangan PPPK"],
  ["EBA.994.002.0A","Bidang II","Operasional dan Pemeliharaan Kantor"],
  ["EBA.994.002.0B","Bidang II","Langganan Daya dan Jasa di Politeknik"],
  ["EBA.994.002.0C","Bidang II","Koordinasi/Konsultasi/Rapat Kerja/Rapat Dinas/Rapat Pimpinan"],
  ["EBA.994.002.0D","Bidang II","Jasa Pramubakti/Keamanan/Kebersihan dan Administrasi Kantor"],
  ["EBA.994.002.0E","Bidang II","Pemeliharaan Peralatan Perkantoran"],
  ["EBA.994.002.0F","Bidang II","Perawatan Kendaraan Dinas Bermotor Roda 4 dan 2 di Politeknik"],
  ["EBA.994.002.0G","Bidang II","Pemeliharaan Gedung dan Bangunan"],
  ["SBA.001.051.0A","Bidang I","Penerapan Kurikulum Berbasis OBE"],
  ["SBA.001.051.0B","Bidang I","Praktek Kunjungan di Perusahaan"],
  ["SBA.001.051.0C","Bidang I","Monitoring Magang"],
  ["SBA.001.051.0D","Bidang I","Penyelenggaraan Ujian Mahasiswa Politeknik Ketenagakerjaan"],
  ["SBA.001.051.0E","Bidang I","Tugas Akhir Mahasiswa"],
  ["SBA.001.051.0F","Bidang I","Yudisium dan Wisuda"],
  ["SBA.001.051.0G","Bidang I","Kegiatan Praktik K3"],
  ["SBA.001.051.0H","Bidang I","Kuliah Umum"],
  ["SBA.001.051.0I","Bidang II","Dies Natalis"],
  ["SBA.001.051.0J","Bidang II","Dies Natalis"],
  ["SBA.001.051.0K","Bidang I","Layanan Pembelajaran"],
  ["SBA.001.052.0A","Bidang I","Pelaksanaan Penelitian"],
  ["SBA.001.052.0B","Bidang I","Pengelolaan Penelitian Ketenagakerjaan"],
  ["SBA.001.053.0A","Bidang I","PKM Prodi Relasi Industri"],
  ["SBA.001.053.0B","Bidang I","PKM Prodi K3"],
  ["SBA.001.053.0C","Bidang I","PKM Prodi MSDM"],
  ["SBA.001.053.0D","Bidang I","Penyusunan Buletin/Jurnal/Profil Politeknik Ketenagakerjaan"],
  ["SBA.001.055.0A","Bidang I","Satuan Penjamin Mutu Internal"],
  ["SBA.001.055.0B","Bidang I","Penyusunan Peraturan Senat"],
  ["SBA.001.055.0C","Bidang II","Penyusunan ISO 90001 dan 14001"],
  ["SBA.001.055.0D","Bidang II","Reviu RIP dan Penyusunan Renstra Polteknaker Periode 2027 s.d 2031"],
  ["SBA.001.055.0E","Bidang II","Penyusunan Perdir tentang Beban Kerja Dosen Politeknik Ketenagakerjaan"]
];

// ---- Core.gs
/**
 * SI-MONA Polteknaker — Core.gs
 * Inti server REST: pintu masuk doPost/doGet, batch, _sesudah, cache 2 lapis (L1 tabel, L2 respons),
 * mesin DB (tabel di memori + unit-of-work), lock pendek, registry aksi & RBAC.
 * Pola: gas-scale-turbo2 + gas-pro-api. Semua respons JSON lewat ContentService.
 */

// ====================== STATE PER EKSEKUSI ======================
var _SS = null, _DB = {}, _PEND = {}, _LOG = {}, _VERS = null, _PROP = null, _PROP_UBAH = {}, _SET = null;
function resetEksekusi_() { _SS = null; _DB = {}; _PEND = {}; _LOG = {}; _VERS = null; _PROP = null; _PROP_UBAH = {}; _SET = null; }

// ====================== PINTU MASUK ======================
function doPost(e) {
  resetEksekusi_();
  var t0 = Date.now(), req, res;
  try { req = JSON.parse(e.postData.contents); }
  catch (x) { return json_({ ok: false, error: { code: 'VALIDATION', message: 'Format permintaan tidak valid.' } }); }
  try {
    if (req.action === 'batch') {
      var calls = (req.payload && req.payload.calls) || [];
      res = { ok: true, data: calls.slice(0, 10).map(function (c) {
        var a = A[c.action];
        if (!a || a.tulis) return { ok: false, error: { code: 'VALIDATION', message: 'Batch hanya untuk aksi baca.' } };
        return jalankan_({ action: c.action, token: req.token, payload: c.payload || {} });
      }) };
    } else {
      var sesudah = req.payload && req.payload._sesudah;
      if (sesudah) delete req.payload._sesudah;
      res = jalankan_(req);
      if (res.ok && sesudah) res.sesudah = bacaSesudah_(sesudah, res, req.token);
    }
  } catch (err) {
    res = { ok: false, error: { code: 'SERVER', message: 'Terjadi kesalahan server: ' + pesanAman_(err) } };
  }
  res.ms = Date.now() - t0; res.v = APP_VERSION;
  if (res.ms > 5000) console.warn('LAMBAT ' + (req && req.action) + ' ' + res.ms + ' ms');
  return json_(res);
}

function doGet(e) {
  resetEksekusi_();
  var p = (e && e.parameter) || {};
  try {
    if (p.w) return json_({ ok: true, data: hangatkan_(String(p.w)) });
    return json_({ ok: true, data: { app: APP_NAMA, versi: APP_VERSION, siap: !!prop_('SPREADSHEET_ID') } });
  } catch (err) { return json_({ ok: false, error: { code: 'SERVER', message: pesanAman_(err) } }); }
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function pesanAman_(err) { return String((err && err.message) || err).replace(/[A-Za-z0-9_-]{30,}/g, '[…]'); }   // jangan bocorkan ID/rahasia
function galat_(code, message, fields) { var e = new Error(message); e.code = code; e.fields = fields || null; return e; }

// ====================== REGISTRY AKSI & RBAC ======================
/** A[nama] = { roles: [...] | null (semua yang login), publik, tulis, fn(ctx, p) } */
var A = {};
var SEMUA = null;

function jalankanAksi_(req) {
  var a = A[req.action];
  if (!a) return { ok: false, error: { code: 'VALIDATION', message: 'Aksi tidak dikenal: ' + req.action } };
  var ctx = { u: null, sesi: {} };
  if (!a.publik) {
    ctx.u = verifikasiToken_(req.token, ctx.sesi);
    if (!ctx.u) return { ok: false, error: { code: 'AUTH_REQUIRED', message: 'Sesi berakhir. Silakan masuk kembali.' } };
    if (a.roles && a.roles.indexOf(ctx.u.role) < 0) return { ok: false, error: { code: 'FORBIDDEN', message: 'Anda tidak memiliki akses untuk tindakan ini.' } };
  }
  try {
    var data = a.fn(ctx, req.payload || {});
    var res = { ok: true, data: data === undefined ? null : data };
    if (ctx.sesi.tokenBaru) res.tokenBaru = ctx.sesi.tokenBaru;
    return res;
  } catch (err) {
    if (err && err.code) return { ok: false, error: { code: err.code, message: err.message, fields: err.fields || null } };
    console.error(req.action + ': ' + (err && err.stack || err));
    return { ok: false, error: { code: 'SERVER', message: 'Terjadi kesalahan server: ' + pesanAman_(err) } };
  }
}

// ====================== CACHE RESPONS PER PENGGUNA (L2) ======================
var CACHE_AKSI = { 'auth.boot': 1, 'dash.data': 1, 'dash.detil': 1, 'keg.list': 1, 'dok.list': 1, 'imp.riwayat': 1, 'set.map': 1, 'set.umum': 1 };

function jalankan_(req) {
  var a = A[req.action], p = req.payload || {}, kunci = null, sesi = {};
  if (a && !a.tulis && CACHE_AKSI[req.action] && !p._fresh) {
    var uid = 'publik';
    if (!a.publik) {
      var u = verifikasiToken_(req.token, sesi);
      if (!u) return jalankanAksi_(req);
      if (a.roles && a.roles.indexOf(u.role) < 0) return jalankanAksi_(req);
      uid = u.id + '_' + u.role + '_' + u.bidang;
    }
    kunci = 'r_' + versi_('data') + '_' + hashPendek_(uid + '|' + req.action + '|' + JSON.stringify(p));
    var hit = CacheX.get(kunci);
    if (hit) { hit.cached = true; if (sesi.tokenBaru) hit.tokenBaru = sesi.tokenBaru; return hit; }
  }
  var segar = !!p._fresh;
  delete p._fresh;
  if (segar) bersihkanCacheTabel_();
  var res = jalankanAksi_(req);
  if (kunci && res.ok) { var s = {}; for (var k in res) if (k !== 'tokenBaru') s[k] = res[k]; CacheX.put(kunci, s, 300); }
  if (Object.keys(_PEND).length || Object.keys(_LOG).length || Object.keys(_PROP_UBAH).length) kunciDanFlush_();
  return res;
}

function bacaSesudah_(daftar, res, tokenAwal) {
  var token = res.tokenBaru || (res.data && res.data.token) || tokenAwal;
  return (daftar || []).slice(0, 6).map(function (c) {
    var a = A[c[0]];
    if (!a || a.tulis) return { ok: false, error: { code: 'VALIDATION', message: '_sesudah hanya untuk aksi baca.' } };
    return jalankan_({ action: c[0], token: token, payload: c[1] || {} });
  });
}

function hashPendek_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)).slice(0, 22); }

// ====================== SCRIPT PROPERTIES (baca sekali, tulis sekali) ======================
function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k, def) { if (!_PROP) _PROP = props_().getProperties(); var v = _PROP[k]; return v === undefined || v === null || v === '' ? (def === undefined ? '' : def) : v; }
function setProp_(k, v) { if (!_PROP) _PROP = props_().getProperties(); _PROP[k] = String(v); _PROP_UBAH[k] = String(v); }
function flushProp_() { if (Object.keys(_PROP_UBAH).length) { props_().setProperties(_PROP_UBAH); _PROP_UBAH = {}; } }

// ====================== CacheX: nilai besar dipecah 90 KB ======================
var CacheX = {
  SZ: 90000,
  c: function () { return CacheService.getScriptCache(); },
  get: function (key) {
    try {
      var c = this.c(), head = c.get(key); if (head == null) return null;
      if (head.indexOf('__chunks:') !== 0) return JSON.parse(head);
      var n = +head.slice(9), keys = []; for (var i = 0; i < n; i++) keys.push(key + '#' + i);
      var parts = c.getAll(keys), s = '';
      for (var j = 0; j < n; j++) { if (parts[keys[j]] == null) return null; s += parts[keys[j]]; }
      return JSON.parse(s);
    } catch (e) { return null; }
  },
  put: function (key, val, ttl) {
    try {
      var s = JSON.stringify(val), c = this.c();
      if (s.length <= this.SZ) { c.put(key, s, ttl); return true; }
      var n = Math.ceil(s.length / this.SZ); if (n > 30) return false;
      var m = {}; for (var i = 0; i < n; i++) m[key + '#' + i] = s.substr(i * this.SZ, this.SZ);
      c.putAll(m, ttl); c.put(key, '__chunks:' + n, ttl); return true;
    } catch (e) { return false; }
  }
};

/** Versi cache per lingkup ('tab_<NAMA>' dan 'data'). Tulis menaikkan versi → kunci lama mati sendiri. */
function versi_(lingkup) {
  if (!_VERS) { var raw = CacheService.getScriptCache().get('vers'); _VERS = raw ? JSON.parse(raw) : {}; }
  if (!_VERS[lingkup]) { _VERS[lingkup] = Utilities.getUuid().slice(0, 8); CacheService.getScriptCache().put('vers', JSON.stringify(_VERS), 21600); }
  return _VERS[lingkup];
}
function naikkanVersi_(lingkup) {
  var c = CacheService.getScriptCache(), raw = c.get('vers'); _VERS = raw ? JSON.parse(raw) : {};
  lingkup.forEach(function (s) { _VERS[s] = Utilities.getUuid().slice(0, 8); });
  c.put('vers', JSON.stringify(_VERS), 21600);
}
function bersihkanCacheTabel_() { CacheService.getScriptCache().remove('vers'); _VERS = null; _DB = {}; }

// ====================== MESIN DB ======================
function ss_() {
  if (!_SS) {
    var id = prop_('SPREADSHEET_ID');
    if (!id) throw galat_('BELUM_SETUP', 'Aplikasi belum di-setup. Jalankan setupAppEnvironment() dari editor Apps Script.');
    _SS = SpreadsheetApp.openById(id);
  }
  return _SS;
}
function sheet_(t) {
  var ss = ss_(), sh = ss.getSheetByName(t);
  if (sh) return sh;
  if (!SKEMA[t]) throw galat_('BELUM_SETUP', 'Tab "' + t + '" tidak ada. Jalankan setupAppEnvironment().');
  // Tab baru di versi yang lebih baru (mis. SAKTI_DETIL): buat otomatis agar tidak perlu setup ulang.
  sh = ss.insertSheet(t); var head = SKEMA[t];
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#0B2E59').setFontColor('#FFFFFF');
  (KOLOM_TEKS[t] || []).forEach(function (c) { var i = head.indexOf(c); if (i >= 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
  sh.setFrozenRows(1);
  return sh;
}

function keString_(v) {
  if (v instanceof Date) {
    var tz = Session.getScriptTimeZone(), jam = Utilities.formatDate(v, tz, 'HH:mm');
    return v.getFullYear() < 1901 ? jam : Utilities.formatDate(v, tz, jam === '00:00' ? 'yyyy-MM-dd' : "yyyy-MM-dd'T'HH:mm:ss");
  }
  return v;
}

function muatTabel_(t) {
  if (_DB[t]) return _DB[t];
  var key = 't_' + t + '_' + versi_('tab_' + t), hit = CacheX.get(key);
  if (hit) { _DB[t] = { head: hit.head, rows: hit.rows, n0: hit.rows.length, idx: null }; return _DB[t]; }
  var sh = sheet_(t), last = sh.getLastRow(), lastCol = Math.max(1, sh.getLastColumn());
  var vals = sh.getRange(1, 1, Math.max(1, last), lastCol).getValues();
  var head = vals[0].map(String);
  var rows = vals.slice(1).map(function (r) {
    var o = {}, kosong = true;
    head.forEach(function (h, j) { if (h) { o[h] = keString_(r[j]); if (o[h] !== '') kosong = false; } });
    if (kosong) o.__kosong = true;
    return o;
  });
  _DB[t] = { head: head, rows: rows, n0: rows.length, idx: null };
  CacheX.put(key, { head: head, rows: rows }, 3600);
  return _DB[t];
}
function indeks_(t, kol) {
  kol = kol || 'id';
  var d = muatTabel_(t); d.idxs = d.idxs || {};
  var ix = d.idxs[kol];
  if (!ix || ix.n !== d.rows.length) { ix = { n: d.rows.length, m: {} }; d.rows.forEach(function (r, i) { if (!r.__kosong && r[kol] !== '' && r[kol] != null) ix.m[String(r[kol])] = i; }); d.idxs[kol] = ix; }
  return ix.m;
}
function sel_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') v = JSON.stringify(v);
  if (typeof v === 'string' && /^[=+\-@]/.test(v) && !/^-?\d/.test(v)) v = "'" + v;
  if (typeof v === 'string' && v.length > 45000) v = v.slice(0, 45000);
  return v;
}
function pend_(t) { return (_PEND[t] = _PEND[t] || { tambah: [], ubah: {}, penuh: false }); }

var DB = {
  all: function (t) { return muatTabel_(t).rows.filter(function (r) { return !r.__kosong; }); },
  get: function (t, id, kol) { var i = indeks_(t, kol)[String(id)]; return i === undefined ? null : muatTabel_(t).rows[i]; },
  insert: function (t, rows) { var d = muatTabel_(t), p = pend_(t); rows.forEach(function (r) { d.rows.push(r); if (!p.penuh) p.tambah.push(r); }); },
  update: function (t, id, patch, kol) {
    var d = muatTabel_(t), i = indeks_(t, kol)[String(id)];
    if (i === undefined) throw galat_('NOT_FOUND', 'Data tidak ditemukan.');
    Object.keys(patch).forEach(function (k) { d.rows[i][k] = patch[k]; });
    var p = pend_(t); if (!p.penuh && i < d.n0) p.ubah[i] = 1;
    return d.rows[i];
  },
  /** Ganti seluruh isi tab (dipakai untuk hapus/replace). Ditulis 1× setValues saat flush. */
  ganti: function (t, rows) { var d = muatTabel_(t); d.rows = rows.slice(); d.idxs = null; var p = pend_(t); p.penuh = true; p.tambah = []; p.ubah = {}; },
  hapusJika: function (t, fn) { var sisa = DB.all(t).filter(function (r) { return !fn(r); }); var n = DB.all(t).length - sisa.length; if (n) DB.ganti(t, sisa); return n; },
  /** Tambah baris log (append-only) tanpa memuat seluruh tab. */
  log: function (t, row) { (_LOG[t] = _LOG[t] || []).push(row); }
};

function flush_() {
  var ubahTab = [];
  Object.keys(_PEND).forEach(function (t) {
    var p = _PEND[t], d = _DB[t], sh = sheet_(t), head = d.head;
    var baris = function (r) { return head.map(function (c) { return c ? sel_(r[c]) : ''; }); };
    if (p.penuh) {
      var rows = d.rows.filter(function (r) { return !r.__kosong; });
      var lama = Math.max(0, sh.getLastRow() - 1);
      if (rows.length) {
        var perlu = rows.length + 1, maks = sh.getMaxRows();
        if (perlu > maks) sh.insertRowsAfter(maks, perlu - maks + 200);
        sh.getRange(2, 1, rows.length, head.length).setValues(rows.map(baris));
      }
      if (lama > rows.length) sh.getRange(rows.length + 2, 1, lama - rows.length, head.length).clearContent();
      d.rows = rows; d.n0 = rows.length; d.idxs = null;
    } else {
      var idx = Object.keys(p.ubah).map(Number).sort(function (a, b) { return a - b; }), i = 0;
      while (i < idx.length) {
        var a = idx[i], b = a;
        while (i + 1 < idx.length && idx[i + 1] - b <= 1) { i++; b = idx[i]; }
        sh.getRange(a + 2, 1, b - a + 1, head.length).setValues(d.rows.slice(a, b + 1).map(baris));
        i++;
      }
      if (p.tambah.length) {
        var mulai = d.n0 + 2, perlu2 = mulai + p.tambah.length - 1, maks2 = sh.getMaxRows();
        if (perlu2 > maks2) sh.insertRowsAfter(maks2, perlu2 - maks2 + 200);
        sh.getRange(mulai, 1, p.tambah.length, head.length).setValues(p.tambah.map(baris));
        d.n0 = d.rows.length;
      }
    }
    ubahTab.push(t);
  });
  Object.keys(_LOG).forEach(function (t) {
    var sh = sheet_(t), head = SKEMA[t], rows = _LOG[t].map(function (r) { return head.map(function (c) { return sel_(r[c]); }); });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, head.length).setValues(rows);
  });
  if (ubahTab.length) {
    var lingkup = ubahTab.map(function (t) { return 'tab_' + t; });
    if (ubahTab.some(function (t) { return !TAB_TANPA_VERSI_DATA[t]; })) lingkup.push('data');
    naikkanVersi_(lingkup);
    ubahTab.forEach(function (t) { var d = _DB[t]; CacheX.put('t_' + t + '_' + versi_('tab_' + t), { head: d.head, rows: d.rows }, 3600); });   // write-through (indeks baris tetap = nomor baris)
  }
  _PEND = {}; _LOG = {};
  flushProp_();
}

// ====================== LOCK PENDEK ======================
function kunci_(fn) {
  var l = LockService.getScriptLock();
  if (!l.tryLock(20000)) throw galat_('SERVER_BUSY', 'Server sedang sibuk. Mencoba ulang otomatis…');
  try { _DB = {}; _VERS = null; _SET = null; var r = fn(); flush_(); return r; }
  catch (e) { _PEND = {}; _LOG = {}; _DB = {}; _PROP_UBAH = {}; throw e; }
  finally { l.releaseLock(); }
}
function kunciDanFlush_() { var l = LockService.getScriptLock(); if (!l.tryLock(15000)) return; try { flush_(); } finally { l.releaseLock(); } }

// ====================== HANGATKAN & UTIL ======================
function hangatkan_(lingkup) {
  var c = CacheService.getScriptCache(), flag = 'warm_' + lingkup;
  if (c.get(flag)) return 'lewati';
  c.put(flag, '1', lingkup === 'tick' ? 240 : 60);
  if (!prop_('SPREADSHEET_ID')) return 'belum-setup';
  ['PENGATURAN', 'MAP_BIDANG', 'SAKTI', 'BULANAN', 'RPD', 'DOKUMEN', 'KEGIATAN', 'LOG_IMPORT'].forEach(function (t) { muatTabel_(t); });
  return 'ok';
}

function nowIso_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', "yyyy-MM-dd'T'HH:mm:ss"); }
function uuid_() { return Utilities.getUuid(); }
function angka_(v) { var n = Number(v); return isFinite(n) ? n : 0; }
function teks_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, maks || 500); }

/** Pengaturan dari tab PENGATURAN (dimemo per eksekusi). */
function setelan_() {
  if (_SET) return _SET;
  var o = {}; PENGATURAN_AWAL.forEach(function (r) { o[r[0]] = r[1]; });
  DB.all('PENGATURAN').forEach(function (r) { if (r.key) o[r.key] = String(r.value); });
  _SET = o; return o;
}
function setting_(k, def) { var v = setelan_()[k]; return v === undefined || v === '' ? (def === undefined ? '' : def) : v; }
function targetBulanan_() {
  var t = String(setting_('TARGET_BULANAN', '')).split(/[,;\s]+/).map(Number).filter(function (x) { return isFinite(x); });
  while (t.length < 12) t.push(t.length ? t[t.length - 1] : 100);
  return t.slice(0, 12);
}
function audit_(ctx, aksi, objek, detail) {
  DB.log('AUDIT_LOG', { waktu: nowIso_(), user: ctx && ctx.u ? ctx.u.email : 'sistem', aksi: aksi, objek: objek || '', detail: typeof detail === 'string' ? detail : JSON.stringify(redaksi_(detail || {})).slice(0, 2000) });
}

// ---- Keamanan.gs
/**
 * SI-MONA Polteknaker — Keamanan.gs
 * Sandi hash bergaram (SHA-256 berulang), token sesi HMAC 12 jam tanpa penyimpanan, cabut sesi,
 * kunci akun 10 menit setelah 5× gagal, redaksi log. Rahasia hanya di Script Properties.
 */
var SESI_JAM = 12;
var BATAS_GAGAL = 5, KUNCI_MENIT = 10;

// ---------------------- kriptografi ----------------------
function acak_(n, huruf) {
  huruf = huruf || 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  var s = '';
  while (s.length < n) Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Math.random()).forEach(function (b) { if (s.length < n) s += huruf[(b & 0xff) % huruf.length]; });
  return s;
}
function sandiAcak_(n) { var s = acak_(n || 12); return /\d/.test(s) && /[A-Za-z]/.test(s) ? s : sandiAcak_(n); }
/** SHA-256 berulang (HMAC 300 putaran) dengan salt unik per pengguna. */
function hashPass_(pass, salt) {
  var h = String(pass);
  for (var i = 0; i < 300; i++) h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h + salt, salt));
  return h;
}
function samaAman_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var r = 0; for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}
function secret_() {
  var s = prop_('SESSION_SECRET');
  if (!s) { s = acak_(64); props_().setProperty('SESSION_SECRET', s); if (_PROP) _PROP.SESSION_SECRET = s; }
  return s;
}
function hmac_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret_())).replace(/=+$/, ''); }
function b64url_(s) { return Utilities.base64EncodeWebSafe(s, Utilities.Charset.UTF_8).replace(/=+$/, ''); }
function dariB64url_(b) { while (b.length % 4) b += '='; return Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString('UTF-8'); }

// ---------------------- token sesi ----------------------
function buatToken_(u, iat) {
  var now = iat || Date.now();
  var body = b64url_(JSON.stringify({ i: u.id, e: u.email, n: u.nama, r: u.role, b: u.bidang || '', un: u.unit || '', t: now, x: now + SESI_JAM * 3600e3 }));
  return body + '.' + hmac_(body);
}
/** Verifikasi token tanpa membaca Sheets. Mengisi sesi.tokenBaru bila umur > separuh masa berlaku (sliding). */
function verifikasiToken_(t, sesi) {
  try {
    var parts = String(t || '').split('.');
    if (parts.length !== 2 || !samaAman_(hmac_(parts[0]), parts[1])) return null;
    var p = JSON.parse(dariB64url_(parts[0]));
    if (!p.x || p.x < Date.now()) return null;
    var rev = Number(prop_('REV_' + p.i, 0));
    if (p.t < rev) return null;
    var u = { id: p.i, email: p.e, nama: p.n, role: p.r, bidang: p.b, unit: p.un };
    if (sesi && Date.now() - p.t > SESI_JAM * 1800e3) sesi.tokenBaru = buatToken_(u);
    return u;
  } catch (e) { return null; }
}
/** Cabut semua sesi seorang pengguna (dipakai saat peran/bidang/sandi berubah atau dinonaktifkan). */
function cabutSesi_(id) { setProp_('REV_' + id, String(Date.now())); }

// ---------------------- redaksi log ----------------------
var POLA_RAHASIA = /(token|password|passwd|sandi|secret|rahasia|credential|api[_-]?key|hash|salt|authorization|otp|pin|data)$/i;
function redaksi_(o, d) {
  d = d || 0;
  if (o === null || typeof o !== 'object' || d > 4) return o;
  if (Array.isArray(o)) return o.length > 20 ? '[' + o.length + ' item]' : o.map(function (x) { return redaksi_(x, d + 1); });
  var out = {}; Object.keys(o).forEach(function (k) { out[k] = POLA_RAHASIA.test(k) ? '[DISAMARKAN]' : redaksi_(o[k], d + 1); });
  return out;
}

function publikUser_(r) {
  return { id: r.id, email: r.email, nama: r.nama, jabatan: r.jabatan, role: r.role, bidang: r.bidang, unit: r.unit, aktif: r.aktif, created_at: r.created_at, last_login: r.last_login };
}

// ---------------------- AKSI AUTENTIKASI ----------------------
A['auth.login'] = { publik: true, tulis: true, fn: function (ctx, p) {
  var email = teks_(p.email, 120).toLowerCase(), sandi = String(p.sandi || '');
  if (!email || !sandi) throw galat_('VALIDATION', 'Email dan sandi wajib diisi.');
  var c = CacheService.getScriptCache(), kGagal = 'lf_' + hashPendek_(email), gagal = Number(c.get(kGagal) || 0);
  if (gagal >= BATAS_GAGAL) throw galat_('LOCKED', 'Akun dikunci sementara karena ' + BATAS_GAGAL + ' kali gagal masuk. Coba lagi dalam ' + KUNCI_MENIT + ' menit.');
  var u = DB.all('USERS').filter(function (r) { return String(r.email).toLowerCase() === email; })[0];
  var ok = u && String(u.aktif).toUpperCase() === 'YA' && samaAman_(hashPass_(sandi, u.salt), u.hash);
  if (!ok) {
    c.put(kGagal, String(gagal + 1), KUNCI_MENIT * 60);
    var sisa = BATAS_GAGAL - gagal - 1;
    if (u && String(u.aktif).toUpperCase() !== 'YA' && samaAman_(hashPass_(sandi, u.salt), u.hash)) throw galat_('AUTH_FAILED', 'Akun Anda dinonaktifkan. Hubungi Super Admin.');
    throw galat_('AUTH_FAILED', sisa > 0 ? 'Email atau sandi salah. Sisa percobaan: ' + sisa + '.' : 'Akun dikunci ' + KUNCI_MENIT + ' menit karena terlalu banyak percobaan.');
  }
  c.remove(kGagal);
  var me = publikUser_(u);
  kunci_(function () { DB.update('USERS', u.id, { last_login: nowIso_() }); audit_({ u: me }, 'login', 'USERS', me.email); });
  return { token: buatToken_(me), me: me };
} };

/** Data kerangka aplikasi: identitas, peran, pengaturan publik, status data SAKTI. */
A['auth.boot'] = { fn: function (ctx) {
  var s = setelan_(), pub = {};
  PENGATURAN_PUBLIK.forEach(function (k) { pub[k] = s[k]; });
  var log = DB.all('LOG_IMPORT').filter(function (r) { return r.jenis === 'SAKTI' && r.status === 'Berhasil' && String(r.ta) === String(s.TA_AKTIF); });
  log.sort(function (a, b) { return String(b.waktu).localeCompare(String(a.waktu)); });
  var out = {
    me: ctx.u, app: pub, versi: APP_VERSION, bidang: BIDANG, bidangNama: BIDANG_NAMA, jenisDok: JENIS_DOK,
    sakti: log[0] ? { waktu: log[0].waktu, bulan: Number(log[0].bulan), ta: Number(log[0].ta), file: log[0].nama_file } : null
  };
  if (ctx.u.role === ROLES.SUPERADMIN) out.dbUrl = 'https://docs.google.com/spreadsheets/d/' + prop_('SPREADSHEET_ID') + '/edit';
  return out;
} };

A['auth.gantiSandi'] = { tulis: true, fn: function (ctx, p) {
  var lama = String(p.lama || ''), baru = String(p.baru || '');
  if (baru.length < 8) throw galat_('VALIDATION', 'Sandi baru minimal 8 karakter.', { baru: 'Minimal 8 karakter.' });
  if (baru === lama) throw galat_('VALIDATION', 'Sandi baru harus berbeda dari sandi lama.', { baru: 'Harus berbeda.' });
  return kunci_(function () {
    var u = DB.get('USERS', ctx.u.id);
    if (!u || !samaAman_(hashPass_(lama, u.salt), u.hash)) throw galat_('VALIDATION', 'Sandi lama tidak sesuai.', { lama: 'Sandi lama salah.' });
    var salt = uuid_();
    DB.update('USERS', u.id, { salt: salt, hash: hashPass_(baru, salt) });
    cabutSesi_(u.id);
    audit_(ctx, 'ganti_sandi', 'USERS', u.email);
    return { token: buatToken_(ctx.u, Date.now() + 1) };
  });
} };

// ---- Dashboard.gs
/**
 * SI-MONA Polteknaker — Dashboard.gs
 * Menyusun MODEL DATA ringkas untuk dashboard dalam satu panggilan. Semua filter, grafik, dan tabel
 * dihitung di browser dari model ini, sehingga ganti filter/menu tidak memanggil server lagi.
 * Angka resmi = snapshot SAKTI terakhir. Tren bulanan = "periode ini" SAKTI per bulan, bulan tanpa SAKTI memakai historis.
 */

function petaBidang_() { var m = {}; DB.all('MAP_BIDANG').forEach(function (r) { if (r.sub_key) m[r.sub_key] = { b: r.bidang, n: r.uraian }; }); return m; }

/** Bulan SAKTI terakhir yang sudah diimport untuk TA tertentu (0 bila belum ada). */
function bulanSaktiTerakhir_(ta) {
  var maks = 0; DB.all('SAKTI').forEach(function (r) { if (String(r.ta) === String(ta) && Number(r.bulan) > maks) maks = Number(r.bulan); });
  return maks;
}

/** Apakah pengguna boleh melihat data bidang b. */
function bolehBidang_(u, b) { return u.role !== ROLES.OPERATOR || u.bidang === b; }

function modelDash_(u, ta) {
  ta = String(ta || setting_('TA_AKTIF', '2026'));
  var peta = petaBidang_(), bln = bulanSaktiTerakhir_(ta);
  var semuaSakti = DB.all('SAKTI').filter(function (r) { return String(r.ta) === ta; });
  var snap = semuaSakti.filter(function (r) { return Number(r.bulan) === bln; });

  // --- sub komponen & akun dari snapshot terakhir
  var subs = {}, akun = [];
  snap.forEach(function (r) {
    var k = r.sub_key, m = peta[k], b = m ? m.b : '';
    if (!bolehBidang_(u, b)) return;
    var s = subs[k];
    if (!s) s = subs[k] = { k: k, b: b, kro: r.kro, kroN: r.kro_nama, ro: r.ro, roN: r.ro_nama, komp: r.komp, kompN: r.komp_nama, sub: r.sub, n: r.sub_nama || (m && m.n) || '', pagu: 0, sd: 0, ini: 0, lalu: 0, sisa: 0 };
    ['pagu', 'sd', 'ini', 'lalu', 'sisa'].forEach(function (f) { s[f] += angka_(r[f]); });
    akun.push({ k: k, a: r.akun, n: r.akun_nama, pagu: angka_(r.pagu), sd: angka_(r.sd), ini: angka_(r.ini), sisa: angka_(r.sisa) });
  });
  // sub yang terpetakan tetapi belum ada di SAKTI (agar bisa dipilih di form)
  Object.keys(peta).forEach(function (k) {
    if (subs[k] || !bolehBidang_(u, peta[k].b)) return;
    var p = k.split('.');
    subs[k] = { k: k, b: peta[k].b, kro: p[0], kroN: '', ro: p[0] + '.' + p[1], roN: '', komp: p[2], kompN: '', sub: p[2] + '.' + p[3], n: peta[k].n, pagu: 0, sd: 0, ini: 0, lalu: 0, sisa: 0, kosong: 1 };
  });

  // --- realisasi per bulan: SAKTI "periode ini" untuk bulan yang diimport, selain itu historis
  var bulanSakti = {}; DB.all('BULANAN').forEach(function (r) { if (String(r.ta) === ta && r.sumber === 'SAKTI') bulanSakti[Number(r.bulan)] = 1; });
  var seri = {};
  DB.all('BULANAN').forEach(function (r) {
    if (String(r.ta) !== ta || !subs[r.sub_key]) return;
    var m = Number(r.bulan); if (m < 1 || m > 12) return;
    if (bulanSakti[m] ? r.sumber !== 'SAKTI' : r.sumber !== 'HISTORIS') return;
    (seri[r.sub_key] = seri[r.sub_key] || [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0])[m - 1] += angka_(r.nilai);
  });
  var rpd = {};
  DB.all('RPD').forEach(function (r) {
    if (String(r.ta) !== ta || !subs[r.sub_key]) return;
    var m = Number(r.bulan); if (m < 1 || m > 12) return;
    (rpd[r.sub_key] = rpd[r.sub_key] || [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0])[m - 1] += angka_(r.nilai);
  });

  // --- dokumen SPJ per sub komponen & jenis
  var dok = {}, dokJenis = {}, dokBidang = {}, dokTotal = 0;
  DB.all('DOKUMEN').forEach(function (r) {
    if (String(r.ta) !== ta || !bolehBidang_(u, r.bidang)) return;
    dokTotal++; dokJenis[r.jenis] = (dokJenis[r.jenis] || 0) + 1; dokBidang[r.bidang] = (dokBidang[r.bidang] || 0) + 1;
    if (r.sub_key) dok[r.sub_key] = (dok[r.sub_key] || 0) + 1;
  });

  // --- kegiatan sudah dilaksanakan, belum SP2D
  var keg = {}, kegN = 0, kegNilai = 0;
  DB.all('KEGIATAN').forEach(function (r) {
    if (String(r.ta) !== ta || !bolehBidang_(u, r.bidang)) return;
    if (r.status_bayar !== 'Sudah SP2D' && r.status_verifikasi !== 'Ditolak') {
      var g = keg[r.sub_key] = keg[r.sub_key] || { n: 0, v: 0 }; g.n++; g.v += angka_(r.nilai); kegN++; kegNilai += angka_(r.nilai);
    }
  });

  var tambahanSakti = semuaSakti.length ? Object.keys(semuaSakti.reduce(function (o, r) { o[r.bulan] = 1; return o; }, {})).map(Number).sort(function (a, b) { return a - b; }) : [];
  return {
    ta: Number(ta), bulanData: bln, bulanSakti: tambahanSakti, target: targetBulanan_(), ambang: Number(setting_('AMBANG_RENDAH', '50')),
    subs: Object.keys(subs).sort().map(function (k) { return subs[k]; }), akun: akun, seri: seri, rpd: rpd,
    dok: dok, dokJenis: dokJenis, dokBidang: dokBidang, dokTotal: dokTotal, keg: keg, kegN: kegN, kegNilai: kegNilai,
    belumPeta: Object.keys(subs).filter(function (k) { return !subs[k].b; }),
    lingkup: u.role === ROLES.OPERATOR ? u.bidang : 'Semua'
  };
}

A['dash.data'] = { fn: function (ctx, p) { return modelDash_(ctx.u, p.ta); } };

/**
 * Rincian (detil) SAKTI per akun dari snapshot terbaru + catatan kegiatan operator.
 * Dipisah dari dash.data agar dashboard awal tetap ringan; diambil sekali lalu di-cache.
 * Bentuk ringkas: d = [[sub_key, akun, kode, uraian, pagu, sd, sisa, ini], ...]
 */
A['dash.detil'] = { fn: function (ctx, p) {
  var ta = String(p.ta || setting_('TA_AKTIF', '2026')), peta = petaBidang_(), d = [], bln = 0;
  DB.all('SAKTI_DETIL').forEach(function (r) {
    if (String(r.ta) !== ta) return;
    var m = peta[r.sub_key]; if (!bolehBidang_(ctx.u, m ? m.b : '')) return;
    bln = Number(r.bulan);
    d.push([r.sub_key, r.akun, r.kode, r.uraian, angka_(r.pagu), angka_(r.sd), angka_(r.sisa), angka_(r.ini)]);
  });
  var keg = [];
  DB.all('KEGIATAN').forEach(function (r) {
    if (String(r.ta) !== ta || !bolehBidang_(ctx.u, r.bidang)) return;
    keg.push([r.sub_key, r.akun, r.uraian, angka_(r.nilai), r.status_bayar, r.status_verifikasi, Number(r.bulan), r.unit || '']);
  });
  return { ta: Number(ta), bulan: bln, d: d, keg: keg };
} };

// ---- Modul.gs
/**
 * SI-MONA Polteknaker — Modul.gs
 * Aksi data: Catatan Kegiatan (dengan verifikasi), Berkas Pendukung (Drive privat), Import (SAKTI, historis, RPD),
 * Pengguna, Pemetaan bidang, Pengaturan umum. Hak akses selalu diperiksa di server.
 */
var SA = [ROLES.SUPERADMIN], SA_OP = [ROLES.SUPERADMIN, ROLES.OPERATOR];
var RX_SUBKEY = /^[A-Z]{3}\.\d{3}\.\d{3}\.[0-9A-Z]{2}$/;

function taAktif_(p) { return String((p && p.ta) || setting_('TA_AKTIF', '2026')); }
function bidangSub_(subKey) { var m = DB.get('MAP_BIDANG', subKey, 'sub_key'); return m ? m.bidang : ''; }
function pastikanBidang_(ctx, b) { if (ctx.u.role === ROLES.OPERATOR && ctx.u.bidang !== b) throw galat_('FORBIDDEN', 'Anda hanya dapat mengelola data ' + ctx.u.bidang + '.'); }

// =========================== CATATAN KEGIATAN ===========================
A['keg.list'] = { fn: function (ctx, p) {
  var ta = taAktif_(p);
  return DB.all('KEGIATAN').filter(function (r) { return String(r.ta) === ta && bolehBidang_(ctx.u, r.bidang); })
    .sort(function (a, b) { return String(b.created_at).localeCompare(String(a.created_at)); });
} };

A['keg.simpan'] = { roles: SA_OP, tulis: true, fn: function (ctx, p) {
  var f = {}, bulan = Number(p.bulan), nilai = Math.round(angka_(p.nilai)), uraian = teks_(p.uraian, 500), sub = teks_(p.sub_key, 20), akun = teks_(p.akun, 6);
  if (!(bulan >= 1 && bulan <= 12)) f.bulan = 'Pilih bulan.';
  if (!RX_SUBKEY.test(sub)) f.sub_key = 'Pilih sub komponen.';
  if (akun && !/^\d{6}$/.test(akun)) f.akun = 'Kode akun 6 digit.';
  if (uraian.length < 5) f.uraian = 'Uraian minimal 5 karakter.';
  if (!(nilai > 0)) f.nilai = 'Nilai harus lebih dari 0.';
  var status = p.status_bayar === 'Sudah SP2D' ? 'Sudah SP2D' : 'Belum SP2D';
  if (status === 'Sudah SP2D' && !teks_(p.no_sp2d)) f.no_sp2d = 'Isi nomor SP2D.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  return kunci_(function () {
    var b = bidangSub_(sub);
    if (!b) throw galat_('VALIDATION', 'Sub komponen belum dipetakan ke bidang. Hubungi Super Admin.', { sub_key: 'Belum dipetakan.' });
    pastikanBidang_(ctx, b);
    var now = nowIso_(), data = { ta: taAktif_(p), bulan: bulan, sub_key: sub, akun: akun, uraian: uraian, nilai: nilai, status_bayar: status, no_sp2d: teks_(p.no_sp2d, 60), bidang: b, updated_at: now };
    var row;
    if (p.id) {
      var lama = DB.get('KEGIATAN', p.id);
      if (!lama) throw galat_('NOT_FOUND', 'Catatan tidak ditemukan.');
      if (ctx.u.role !== ROLES.SUPERADMIN) {
        if (lama.input_by !== ctx.u.email) throw galat_('FORBIDDEN', 'Anda hanya dapat mengubah catatan milik sendiri.');
        if (lama.status_verifikasi === 'Terverifikasi') throw galat_('FORBIDDEN', 'Catatan yang sudah terverifikasi tidak dapat diubah.');
        data.status_verifikasi = 'Diajukan'; data.catatan = lama.status_verifikasi === 'Ditolak' ? 'Diajukan ulang. ' + lama.catatan : lama.catatan;
      }
      row = DB.update('KEGIATAN', p.id, data);
      audit_(ctx, 'ubah', 'KEGIATAN', { id: p.id, nilai: nilai });
    } else {
      data.id = uuid_(); data.unit = ctx.u.unit || ''; data.input_by = ctx.u.email; data.created_at = now;
      data.status_verifikasi = ctx.u.role === ROLES.SUPERADMIN ? 'Terverifikasi' : 'Diajukan'; data.catatan = '';
      DB.insert('KEGIATAN', [data]); row = data;
      audit_(ctx, 'tambah', 'KEGIATAN', { id: data.id, nilai: nilai });
    }
    // peringatan bila melebihi sisa pagu SAKTI
    var sisa = 0, bl = bulanSaktiTerakhir_(data.ta);
    DB.all('SAKTI').forEach(function (r) { if (String(r.ta) === String(data.ta) && Number(r.bulan) === bl && r.sub_key === sub && (!akun || r.akun === akun)) sisa += angka_(r.sisa); });
    return { row: row, peringatan: bl && nilai > sisa ? 'Nilai melebihi sisa pagu SAKTI (Rp ' + sisa.toLocaleString('id-ID') + ').' : '' };
  });
} };

A['keg.hapus'] = { roles: SA_OP, tulis: true, fn: function (ctx, p) {
  return kunci_(function () {
    var r = DB.get('KEGIATAN', p.id); if (!r) throw galat_('NOT_FOUND', 'Catatan tidak ditemukan.');
    if (ctx.u.role !== ROLES.SUPERADMIN && (r.input_by !== ctx.u.email || r.status_verifikasi === 'Terverifikasi')) throw galat_('FORBIDDEN', 'Hanya catatan milik sendiri yang belum terverifikasi yang dapat dihapus.');
    DB.hapusJika('KEGIATAN', function (x) { return x.id === p.id; });
    audit_(ctx, 'hapus', 'KEGIATAN', { id: p.id, uraian: r.uraian });
    return { id: p.id };
  });
} };

A['keg.verif'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  var st = p.status === 'Ditolak' ? 'Ditolak' : 'Terverifikasi', cat = teks_(p.catatan, 300);
  if (st === 'Ditolak' && cat.length < 3) throw galat_('VALIDATION', 'Penolakan wajib disertai catatan.', { catatan: 'Tulis alasan penolakan.' });
  return kunci_(function () {
    var r = DB.update('KEGIATAN', p.id, { status_verifikasi: st, catatan: cat, updated_at: nowIso_() });
    audit_(ctx, 'verifikasi', 'KEGIATAN', { id: p.id, status: st });
    return { row: r };
  });
} };

// =========================== BERKAS PENDUKUNG ===========================
function folderRoot_() { return DriveApp.getFolderById(prop_('ROOT_FOLDER_ID')); }
/** Ambil/buat subfolder bertingkat. ID disimpan di cache agar tidak mencari ulang. */
function folderJalur_(bagian) {
  var c = CacheService.getScriptCache(), kunciC = 'fd_' + hashPendek_(bagian.join('/')), id = c.get(kunciC);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  var f = folderRoot_();
  bagian.forEach(function (nm) { var it = f.getFoldersByName(nm); f = it.hasNext() ? it.next() : f.createFolder(nm); });
  c.put(kunciC, f.getId(), 21600);
  return f;
}
function kodeJenis_(j) { var k = String(j || '').toUpperCase(); if (!JENIS_DOK[k]) throw galat_('VALIDATION', 'Jenis dokumen tidak dikenal.'); return k; }

A['dok.list'] = { fn: function (ctx, p) {
  var ta = taAktif_(p), j = p.jenis ? kodeJenis_(p.jenis) : '';
  return DB.all('DOKUMEN').filter(function (r) { return String(r.ta) === ta && (!j || r.jenis === j) && bolehBidang_(ctx.u, r.bidang); })
    .sort(function (a, b) { return String(b.created_at).localeCompare(String(a.created_at)); });
} };

A['dok.unggah'] = { roles: SA_OP, tulis: true, fn: function (ctx, p) {
  var j = kodeJenis_(p.jenis), bulan = Number(p.bulan), sub = teks_(p.sub_key, 20), b = teks_(p.bidang, 20), mime = String(p.mime || '');
  var nama = teks_(p.nama, 120).replace(/[\\\/:*?"<>|]+/g, '_');
  if (!MIME_BOLEH[mime]) throw galat_('VALIDATION', 'Hanya PDF, JPG, atau PNG.', { berkas: 'Format tidak didukung.' });
  if (!(bulan >= 1 && bulan <= 12)) throw galat_('VALIDATION', 'Pilih bulan.', { bulan: 'Pilih bulan.' });
  var data = String(p.data || ''), byte = Math.floor(data.length * 3 / 4);
  if (!data) throw galat_('VALIDATION', 'Pilih berkas.', { berkas: 'Pilih berkas.' });
  if (byte > MAKS_UNGGAH_BYTE + 3) throw galat_('VALIDATION', 'Ukuran berkas maksimal 10 MB.', { berkas: 'Maksimal 10 MB.' });
  if (sub) { if (!RX_SUBKEY.test(sub)) throw galat_('VALIDATION', 'Kode sub komponen tidak valid.'); b = bidangSub_(sub) || b; }
  if (BIDANG.indexOf(b) < 0) throw galat_('VALIDATION', 'Dokumen wajib terkait sub komponen atau bidang.', { sub_key: 'Pilih sub komponen atau bidang.' });
  if (ctx.u.role === ROLES.OPERATOR && !sub) b = ctx.u.bidang;
  pastikanBidang_(ctx, b);
  var ta = taAktif_(p);
  // Tulis ke Drive DI LUAR lock (lambat), baru catat di Sheets di dalam lock pendek.
  var folder = folderJalur_(['TA ' + ta, JENIS_DOK[j], ('0' + bulan).slice(-2) + '-' + NAMA_BULAN[bulan - 1], b]);
  var tgl = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyyMMdd');
  var blob = Utilities.newBlob(Utilities.base64Decode(data), mime, tgl + '_' + j + '_' + (sub || b.replace(/\s/g, '')) + '_' + nama);
  var file = folder.createFile(blob);
  try {
    return kunci_(function () {
      var row = { id: uuid_(), jenis: j, ta: ta, bulan: bulan, sub_key: sub, bidang: b, unit: ctx.u.unit || '', nama_file: nama, file_id: file.getId(), mime: mime, ukuran_kb: Math.round(byte / 1024), keterangan: teks_(p.keterangan, 300), uploader: ctx.u.email, created_at: nowIso_() };
      DB.insert('DOKUMEN', [row]);
      audit_(ctx, 'unggah', 'DOKUMEN', { id: row.id, jenis: j, nama: nama });
      return { row: row };
    });
  } catch (e) { try { file.setTrashed(true); } catch (x) { } throw e; }
} };

/** Pratinjau/unduh lewat aplikasi: berkas tetap privat di Drive. */
A['dok.ambil'] = { fn: function (ctx, p) {
  var r = DB.get('DOKUMEN', p.id);
  if (!r || !bolehBidang_(ctx.u, r.bidang)) throw galat_('NOT_FOUND', 'Dokumen tidak ditemukan.');
  var f = DriveApp.getFileById(r.file_id);
  return { nama: r.nama_file, mime: r.mime, data: Utilities.base64Encode(f.getBlob().getBytes()), url: ctx.u.role === ROLES.SUPERADMIN ? f.getUrl() : '' };
} };

A['dok.hapus'] = { roles: SA_OP, tulis: true, fn: function (ctx, p) {
  var fileId = kunci_(function () {
    var r = DB.get('DOKUMEN', p.id); if (!r) throw galat_('NOT_FOUND', 'Dokumen tidak ditemukan.');
    if (ctx.u.role !== ROLES.SUPERADMIN && r.uploader !== ctx.u.email) throw galat_('FORBIDDEN', 'Anda hanya dapat menghapus unggahan sendiri.');
    DB.hapusJika('DOKUMEN', function (x) { return x.id === p.id; });
    audit_(ctx, 'hapus', 'DOKUMEN', { id: p.id, nama: r.nama_file });
    return r.file_id;
  });
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) { }
  return { id: p.id };
} };

// =========================== IMPORT (Super Admin) ===========================
A['imp.sakti'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  var ta = String(p.ta || ''), bulan = Number(p.bulan), rows = p.akun || [], tot = p.total || {};
  if (!/^\d{4}$/.test(ta) || !(bulan >= 1 && bulan <= 12)) throw galat_('VALIDATION', 'Tahun anggaran dan bulan wajib valid.');
  if (!rows.length) throw galat_('VALIDATION', 'Tidak ada baris akun yang terbaca.');
  var sum = { pagu: 0, sd: 0, ini: 0 };
  var bersih = rows.map(function (r) {
    var o = {};
    SKEMA.SAKTI.forEach(function (k) { o[k] = r[k]; });
    ['pagu', 'lock', 'lalu', 'ini', 'sd', 'sisa'].forEach(function (k) { o[k] = angka_(r[k]); });
    ['kro', 'ro', 'komp', 'sub', 'akun'].forEach(function (k) { o[k] = teks_(r[k], 20); });
    o.sub_key = o.ro + '.' + o.sub;
    if (!RX_SUBKEY.test(o.sub_key) || !/^\d{6}$/.test(o.akun)) throw galat_('VALIDATION', 'Baris tidak valid: ' + o.sub_key + ' / ' + o.akun);
    sum.pagu += o.pagu; sum.sd += o.sd; sum.ini += o.ini;
    return o;
  });
  if (!(Math.abs(sum.pagu - angka_(tot.pagu)) < 1 && Math.abs(sum.sd - angka_(tot.sd)) < 1 && Math.abs(sum.ini - angka_(tot.ini)) < 1))
    throw galat_('VALIDATION', 'Total baris akun tidak sama dengan baris "JUMLAH SELURUHNYA". Import dibatalkan.');
  return kunci_(function () {
    var batch = 'S' + ta + ('0' + bulan).slice(-2) + '-' + uuid_().slice(0, 6);
    bersih.forEach(function (o) { o.ta = ta; o.bulan = bulan; o.batch_id = batch; });
    DB.ganti('SAKTI', DB.all('SAKTI').filter(function (r) { return !(String(r.ta) === ta && Number(r.bulan) === bulan); }).concat(bersih));
    var agg = {}; bersih.forEach(function (o) { agg[o.sub_key] = (agg[o.sub_key] || 0) + o.ini; });
    DB.ganti('BULANAN', DB.all('BULANAN').filter(function (r) { return !(String(r.ta) === ta && Number(r.bulan) === bulan && r.sumber === 'SAKTI'); })
      .concat(Object.keys(agg).map(function (k) { return { ta: ta, bulan: bulan, sub_key: k, nilai: agg[k], sumber: 'SAKTI' }; })));
    // Rincian (detil) hanya disimpan untuk snapshot TERBARU per TA, agar tab tetap kecil.
    var nDetil = 0, blnDetil = 0;
    DB.all('SAKTI_DETIL').forEach(function (r) { if (String(r.ta) === ta && Number(r.bulan) > blnDetil) blnDetil = Number(r.bulan); });
    if (Array.isArray(p.detil) && bulan >= blnDetil) {
      var dt = p.detil.map(function (r) {
        var o = { ta: ta, bulan: bulan, sub_key: teks_(r.sub_key, 20), akun: teks_(r.akun, 6), kode: teks_(r.kode, 10), uraian: teks_(r.uraian, 250), batch_id: batch };
        ['pagu', 'lalu', 'ini', 'sd', 'sisa'].forEach(function (k) { o[k] = angka_(r[k]); });
        return o;
      }).filter(function (o) { return RX_SUBKEY.test(o.sub_key) && /^\d{6}$/.test(o.akun); });
      DB.ganti('SAKTI_DETIL', DB.all('SAKTI_DETIL').filter(function (r) { return String(r.ta) !== ta; }).concat(dt));
      nDetil = dt.length;
    }
    var peta = petaBidang_(), belum = Object.keys(agg).filter(function (k) { return !peta[k]; });
    DB.insert('LOG_IMPORT', [{ batch_id: batch, jenis: 'SAKTI', nama_file: teks_(p.nama_file, 150), ta: ta, bulan: bulan, jumlah_baris: bersih.length, total_pagu: sum.pagu, total_realisasi: sum.sd, status: 'Berhasil', user: ctx.u.email, waktu: nowIso_() }]);
    audit_(ctx, 'import_sakti', 'SAKTI', { ta: ta, bulan: bulan, baris: bersih.length });
    return { batch: batch, baris: bersih.length, detil: nDetil, belumPeta: belum };
  });
} };

A['imp.historis'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  var ta = taAktif_(p), data = p.bulanan || [], peta = p.map || [];
  var bersih = data.filter(function (r) { return RX_SUBKEY.test(r.sub_key) && Number(r.bulan) >= 1 && Number(r.bulan) <= 12; })
    .map(function (r) { return { ta: ta, bulan: Number(r.bulan), sub_key: r.sub_key, nilai: angka_(r.nilai), sumber: 'HISTORIS' }; });
  if (!bersih.length && !peta.length) throw galat_('VALIDATION', 'Tidak ada data historis yang terbaca.');
  return kunci_(function () {
    DB.ganti('BULANAN', DB.all('BULANAN').filter(function (r) { return !(String(r.ta) === ta && r.sumber === 'HISTORIS'); }).concat(bersih));
    var nPeta = 0;
    if (p.perbaruiPeta && peta.length) {
      var m = {}; DB.all('MAP_BIDANG').forEach(function (r) { m[r.sub_key] = r; });
      peta.forEach(function (r) { if (RX_SUBKEY.test(r.sub_key) && BIDANG.indexOf(r.bidang) >= 0) { m[r.sub_key] = { sub_key: r.sub_key, bidang: r.bidang, uraian: teks_(r.uraian, 200) }; nPeta++; } });
      DB.ganti('MAP_BIDANG', Object.keys(m).sort().map(function (k) { return m[k]; }));
    }
    var tot = bersih.reduce(function (a, r) { return a + r.nilai; }, 0), bl = bersih.reduce(function (a, r) { return Math.max(a, r.bulan); }, 0);
    DB.insert('LOG_IMPORT', [{ batch_id: 'H' + ta + '-' + uuid_().slice(0, 6), jenis: 'HISTORIS', nama_file: teks_(p.nama_file, 150), ta: ta, bulan: bl, jumlah_baris: bersih.length, total_pagu: '', total_realisasi: tot, status: 'Berhasil', user: ctx.u.email, waktu: nowIso_() }]);
    audit_(ctx, 'import_historis', 'BULANAN', { baris: bersih.length, peta: nPeta });
    return { baris: bersih.length, peta: nPeta };
  });
} };

A['imp.rpd'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  var ta = taAktif_(p);
  var bersih = (p.rows || []).filter(function (r) { return RX_SUBKEY.test(r.sub_key) && Number(r.bulan) >= 1 && Number(r.bulan) <= 12; })
    .map(function (r) { return { ta: ta, sub_key: r.sub_key, bulan: Number(r.bulan), nilai: angka_(r.nilai) }; });
  if (!bersih.length) throw galat_('VALIDATION', 'Tidak ada baris RPD yang valid. Gunakan template dari aplikasi.');
  return kunci_(function () {
    DB.ganti('RPD', DB.all('RPD').filter(function (r) { return String(r.ta) !== ta; }).concat(bersih));
    var tot = bersih.reduce(function (a, r) { return a + r.nilai; }, 0);
    DB.insert('LOG_IMPORT', [{ batch_id: 'R' + ta + '-' + uuid_().slice(0, 6), jenis: 'RPD', nama_file: teks_(p.nama_file, 150), ta: ta, bulan: '', jumlah_baris: bersih.length, total_pagu: tot, total_realisasi: '', status: 'Berhasil', user: ctx.u.email, waktu: nowIso_() }]);
    audit_(ctx, 'import_rpd', 'RPD', { baris: bersih.length });
    return { baris: bersih.length, total: tot };
  });
} };

A['imp.riwayat'] = { roles: SA, fn: function () {
  return DB.all('LOG_IMPORT').sort(function (a, b) { return String(b.waktu).localeCompare(String(a.waktu)); }).slice(0, 30);
} };

// =========================== PENGATURAN (Super Admin) ===========================
A['set.users'] = { roles: SA, fn: function () { return DB.all('USERS').map(publikUser_); } };

A['set.userSimpan'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  var f = {}, email = teks_(p.email, 120).toLowerCase(), role = teks_(p.role, 20), bidang = teks_(p.bidang, 20), aktif = p.aktif === 'TIDAK' ? 'TIDAK' : 'YA';
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) f.email = 'Email tidak valid.';
  if (teks_(p.nama).length < 3) f.nama = 'Nama minimal 3 karakter.';
  var daftarPeran = [ROLES.SUPERADMIN, ROLES.OPERATOR, ROLES.PIMPINAN];
  if (daftarPeran.indexOf(role) < 0) f.role = 'Pilih peran.';
  if (role === ROLES.OPERATOR && BIDANG.indexOf(bidang) < 0) f.bidang = 'Operator wajib terikat ke satu bidang.';
  if (role !== ROLES.OPERATOR && BIDANG.indexOf(bidang) < 0) bidang = 'Semua';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  return kunci_(function () {
    var semua = DB.all('USERS'), dupe = semua.filter(function (u) { return String(u.email).toLowerCase() === email && u.id !== p.id; })[0];
    if (dupe) throw galat_('VALIDATION', 'Email sudah terdaftar.', { email: 'Sudah dipakai pengguna lain.' });
    var data = { email: email, nama: teks_(p.nama, 120), jabatan: teks_(p.jabatan, 120), role: role, bidang: bidang, unit: teks_(p.unit, 60), aktif: aktif };
    var sandi = '';
    if (p.id) {
      if (p.id === ctx.u.id && (aktif !== 'YA' || role !== ROLES.SUPERADMIN)) throw galat_('VALIDATION', 'Anda tidak dapat menonaktifkan atau menurunkan peran akun sendiri.');
      DB.update('USERS', p.id, data); cabutSesi_(p.id);
      audit_(ctx, 'ubah', 'USERS', { email: email, role: role, aktif: aktif });
    } else {
      sandi = sandiAcak_(12); var salt = uuid_();
      data.id = uuid_(); data.salt = salt; data.hash = hashPass_(sandi, salt); data.created_at = nowIso_(); data.last_login = '';
      DB.insert('USERS', [data]);
      audit_(ctx, 'tambah', 'USERS', { email: email, role: role });
    }
    return { user: publikUser_(DB.get('USERS', p.id || data.id)), sandiAwal: sandi };
  });
} };

A['set.userReset'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  return kunci_(function () {
    var u = DB.get('USERS', p.id); if (!u) throw galat_('NOT_FOUND', 'Pengguna tidak ditemukan.');
    var sandi = sandiAcak_(12), salt = uuid_();
    DB.update('USERS', p.id, { salt: salt, hash: hashPass_(sandi, salt) }); cabutSesi_(p.id);
    audit_(ctx, 'reset_sandi', 'USERS', u.email);
    return { email: u.email, sandiBaru: sandi };
  });
} };

A['set.map'] = { roles: SA, fn: function () { return DB.all('MAP_BIDANG').sort(function (a, b) { return a.sub_key < b.sub_key ? -1 : 1; }); } };

A['set.mapSimpan'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  var rows = p.rows || [], salah = [], lihat = {};
  var bersih = rows.map(function (r, i) {
    var o = { sub_key: teks_(r.sub_key, 20).toUpperCase(), bidang: teks_(r.bidang, 20), uraian: teks_(r.uraian, 200) };
    if (!RX_SUBKEY.test(o.sub_key)) salah.push('Baris ' + (i + 1) + ': kode "' + o.sub_key + '" (format AAA.999.999.XX)');
    else if (BIDANG.indexOf(o.bidang) < 0) salah.push('Baris ' + (i + 1) + ': bidang belum dipilih');
    else if (lihat[o.sub_key]) salah.push('Baris ' + (i + 1) + ': kode ganda ' + o.sub_key);
    lihat[o.sub_key] = 1; return o;
  });
  if (salah.length) throw galat_('VALIDATION', salah.slice(0, 5).join('; '));
  return kunci_(function () { DB.ganti('MAP_BIDANG', bersih); audit_(ctx, 'simpan', 'MAP_BIDANG', { baris: bersih.length }); return { baris: bersih.length }; });
} };

A['set.umum'] = { roles: SA, fn: function () {
  var s = setelan_(); return PENGATURAN_AWAL.map(function (r) { return { key: r[0], value: s[r[0]], keterangan: r[2] }; });
} };

A['set.umumSimpan'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  var kv = p.kv || {}, f = {};
  if (kv.TA_AKTIF !== undefined && !/^\d{4}$/.test(String(kv.TA_AKTIF))) f.TA_AKTIF = 'Tahun 4 digit.';
  if (kv.AMBANG_RENDAH !== undefined && !(Number(kv.AMBANG_RENDAH) > 0 && Number(kv.AMBANG_RENDAH) < 100)) f.AMBANG_RENDAH = 'Antara 1–99.';
  if (kv.TARGET_BULANAN !== undefined) { var t = String(kv.TARGET_BULANAN).split(/[,;\s]+/).filter(String); if (t.length !== 12 || t.some(function (x) { return !(Number(x) >= 0 && Number(x) <= 100); })) f.TARGET_BULANAN = 'Isi 12 angka 0–100, dipisah koma.'; }
  if (kv.EMAIL_REKAP) { var bad = String(kv.EMAIL_REKAP).split(/[,;\s]+/).filter(String).filter(function (e) { return !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e); }); if (bad.length) f.EMAIL_REKAP = 'Email tidak valid: ' + bad.join(', '); }
  if (kv.LOGO_URL && !/^https:\/\//.test(kv.LOGO_URL)) f.LOGO_URL = 'URL harus diawali https://';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  return kunci_(function () {
    var ada = {}; DB.all('PENGATURAN').forEach(function (r) { ada[r.key] = r; });
    var rows = DB.all('PENGATURAN').slice();
    Object.keys(kv).forEach(function (k) {
      if (PENGATURAN_BOLEH_UBAH.indexOf(k) < 0) return;
      var v = teks_(kv[k], 1000);
      if (ada[k]) ada[k].value = v; else { var ket = PENGATURAN_AWAL.filter(function (r) { return r[0] === k; })[0]; rows.push({ key: k, value: v, keterangan: ket ? ket[2] : '' }); }
    });
    DB.ganti('PENGATURAN', rows);
    audit_(ctx, 'simpan', 'PENGATURAN', Object.keys(kv).join(','));
    return { ok: true };
  });
} };

// ---- Laporan.gs
/**
 * SI-MONA Polteknaker — Laporan.gs
 * Rekap PDF berkop resmi (HTML → PDF di server), email rekap & peringatan serapan rendah,
 * pemicu otomatis tanggal 5 pukul 07.00 WIB, dan pemicu hangatkan cache.
 * Pengiriman email TIDAK pernah dilakukan di jalur respons pengguna (hanya di pemicu).
 */
function rp_(n) { n = Math.round(angka_(n)); return 'Rp ' + n.toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function pct_(a, b) { return b ? (a / b * 100) : 0; }
function fpct_(x) { return x.toFixed(2).replace('.', ',') + '%'; }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function statusSerapan_(persen, target) { var r = target ? persen / target : 1; return r >= 1 ? 'Sangat baik' : r >= 0.75 ? 'On track' : 'Perlu akselerasi'; }

/** Ringkasan per bidang & daftar sub komponen di bawah ambang (dipakai rekap PDF dan email). */
function ringkasan_(u, ta) {
  var m = modelDash_(u, ta), bl = m.bulanData, target = bl ? m.target[bl - 1] : 0, amb = m.ambang;
  var tot = { pagu: 0, sd: 0, sisa: 0, ini: 0 }, perB = {};
  BIDANG.concat(['']).forEach(function (b) { perB[b] = { pagu: 0, sd: 0, sisa: 0, n: 0 }; });
  m.subs.forEach(function (s) {
    tot.pagu += s.pagu; tot.sd += s.sd; tot.sisa += s.sisa; tot.ini += s.ini;
    var g = perB[s.b] || perB['']; g.pagu += s.pagu; g.sd += s.sd; g.sisa += s.sisa; g.n++;
  });
  var rendah = m.subs.filter(function (s) { return s.pagu > 0 && pct_(s.sd, s.pagu) < amb; })
    .sort(function (a, b) { return b.sisa - a.sisa; });
  return { m: m, bl: bl, target: target, ambang: amb, tot: tot, perB: perB, rendah: rendah };
}

function htmlRekap_(R) {
  var s = setelan_(), bl = R.bl, persen = pct_(R.tot.sd, R.tot.pagu), logo = '';
  if (s.LOGO_URL) { try { var img = UrlFetchApp.fetch(s.LOGO_URL, { muteHttpExceptions: true }); if (img.getResponseCode() === 200) logo = '<img src="data:' + img.getBlob().getContentType() + ';base64,' + Utilities.base64Encode(img.getContent()) + '" style="height:70px">'; } catch (e) { } }
  var tgl = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'd') + ' ' + NAMA_BULAN[Number(Utilities.formatDate(new Date(), 'Asia/Jakarta', 'M')) - 1] + ' ' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');
  var th = 'style="background:#0B2E59;color:#fff;padding:6px 8px;font-size:9pt;text-align:left"', td = 'style="padding:5px 8px;border-bottom:1px solid #D5DCE6;font-size:9pt"', tdr = 'style="padding:5px 8px;border-bottom:1px solid #D5DCE6;font-size:9pt;text-align:right"';
  var baris = BIDANG.map(function (b) {
    var g = R.perB[b], p = pct_(g.sd, g.pagu);
    return '<tr><td ' + td + '>' + b + ' — ' + BIDANG_NAMA[b] + '</td><td ' + tdr + '>' + rp_(g.pagu) + '</td><td ' + tdr + '>' + rp_(g.sd) + '</td><td ' + tdr + '>' + rp_(g.sisa) + '</td><td ' + tdr + '>' + fpct_(p) + '</td><td ' + td + '>' + statusSerapan_(p, R.target) + '</td></tr>';
  }).join('');
  if (R.perB[''].n) { var g0 = R.perB['']; baris += '<tr><td ' + td + '>Belum dipetakan</td><td ' + tdr + '>' + rp_(g0.pagu) + '</td><td ' + tdr + '>' + rp_(g0.sd) + '</td><td ' + tdr + '>' + rp_(g0.sisa) + '</td><td ' + tdr + '>' + fpct_(pct_(g0.sd, g0.pagu)) + '</td><td ' + td + '>-</td></tr>'; }
  var rendah = R.rendah.slice(0, 40).map(function (x, i) {
    return '<tr><td ' + td + '>' + (i + 1) + '</td><td ' + td + '>' + esc_(x.k) + '</td><td ' + td + '>' + esc_(x.n) + '</td><td ' + td + '>' + esc_(x.b || '-') + '</td><td ' + tdr + '>' + rp_(x.pagu) + '</td><td ' + tdr + '>' + rp_(x.sd) + '</td><td ' + tdr + '>' + fpct_(pct_(x.sd, x.pagu)) + '</td></tr>';
  }).join('') || '<tr><td ' + td + ' colspan="7">Tidak ada sub komponen di bawah ambang.</td></tr>';
  return '<html><head><meta charset="utf-8"><style>@page{size:A4;margin:16mm 14mm}body{font-family:Arial,Helvetica,sans-serif;color:#1B2733;font-size:10pt}h2{font-size:12pt;margin:14px 0 6px;color:#0B2E59}table{border-collapse:collapse;width:100%}</style></head><body>' +
    '<table><tr><td style="width:80px">' + logo + '</td><td style="text-align:center"><div style="font-size:11pt;font-weight:bold">' + esc_(String(s.KEMENTERIAN).toUpperCase()) + '</div><div style="font-size:14pt;font-weight:bold;color:#0B2E59">' + esc_(String(s.INSTANSI).toUpperCase()) + '</div><div style="font-size:8.5pt">' + esc_(s.ALAMAT) + '</div></td><td style="width:80px"></td></tr></table>' +
    '<div style="border-bottom:3px solid #0B2E59;margin:6px 0 2px"></div><div style="border-bottom:1px solid #C9A227;margin-bottom:14px"></div>' +
    '<div style="text-align:center;font-weight:bold;font-size:12pt">REKAP MONITORING REALISASI ANGGARAN TA ' + R.m.ta + '</div>' +
    '<div style="text-align:center;font-size:9.5pt;margin-bottom:12px">Sumber: Laporan SAKTI GLP039 s.d. ' + (bl ? NAMA_BULAN[bl - 1] : '-') + ' ' + R.m.ta + '</div>' +
    '<h2>A. Ringkasan</h2><table>' +
    '<tr><td ' + td + '>Total pagu</td><td ' + tdr + '>' + rp_(R.tot.pagu) + '</td><td ' + td + '>Realisasi s.d. ' + (bl ? NAMA_BULAN[bl - 1] : '-') + '</td><td ' + tdr + '>' + rp_(R.tot.sd) + '</td></tr>' +
    '<tr><td ' + td + '>Sisa anggaran</td><td ' + tdr + '>' + rp_(R.tot.sisa) + '</td><td ' + td + '>Persentase realisasi</td><td ' + tdr + '><b>' + fpct_(persen) + '</b></td></tr>' +
    '<tr><td ' + td + '>Target kumulatif bulan data</td><td ' + tdr + '>' + fpct_(R.target) + '</td><td ' + td + '>Status</td><td ' + tdr + '><b>' + statusSerapan_(persen, R.target) + '</b></td></tr></table>' +
    '<h2>B. Realisasi per Bidang</h2><table><tr><th ' + th + '>Bidang</th><th ' + th + '>Pagu</th><th ' + th + '>Realisasi</th><th ' + th + '>Sisa</th><th ' + th + '>Serapan</th><th ' + th + '>Status</th></tr>' + baris +
    '<tr><td style="background:#0B2E59;color:#fff;padding:6px 8px;font-weight:bold;font-size:9pt">TOTAL</td><td style="background:#0B2E59;color:#fff;padding:6px 8px;text-align:right;font-size:9pt">' + rp_(R.tot.pagu) + '</td><td style="background:#0B2E59;color:#fff;padding:6px 8px;text-align:right;font-size:9pt">' + rp_(R.tot.sd) + '</td><td style="background:#0B2E59;color:#fff;padding:6px 8px;text-align:right;font-size:9pt">' + rp_(R.tot.sisa) + '</td><td style="background:#0B2E59;color:#fff;padding:6px 8px;text-align:right;font-size:9pt">' + fpct_(persen) + '</td><td style="background:#0B2E59;color:#fff;padding:6px 8px;font-size:9pt">' + statusSerapan_(persen, R.target) + '</td></tr></table>' +
    '<h2>C. Sub Komponen dengan Realisasi di Bawah ' + R.ambang + '%</h2><table><tr><th ' + th + '>No</th><th ' + th + '>Kode</th><th ' + th + '>Uraian</th><th ' + th + '>Bidang</th><th ' + th + '>Pagu</th><th ' + th + '>Realisasi</th><th ' + th + '>%</th></tr>' + rendah + '</table>' +
    '<table style="margin-top:28px"><tr><td style="width:55%"></td><td style="font-size:10pt">' + esc_(s.TTD_KOTA) + ', ' + tgl + '<br>' + esc_(s.TTD_JABATAN) + '<br><br><br><br><br><b><u>' + esc_(s.TTD_NAMA || '..............................') + '</u></b><br>' + (s.TTD_NIP ? 'NIP ' + esc_(s.TTD_NIP) : '') + '</td></tr></table>' +
    '<div style="margin-top:18px;font-size:7.5pt;color:#5A6B80">Dicetak otomatis oleh ' + esc_(s.NAMA_APP) + ' pada ' + nowIso_().replace('T', ' ') + '. Catatan kegiatan unit tidak dijumlahkan ke angka serapan resmi.</div>' +
    '</body></html>';
}

function buatRekapPdf_(u, ta) {
  var R = ringkasan_(u, ta);
  var nama = 'Rekap_SI-MONA_TA' + R.m.ta + '_' + (R.bl ? ('0' + R.bl).slice(-2) + '-' + NAMA_BULAN[R.bl - 1] : 'tanpa-data') + '.pdf';
  var pdf = Utilities.newBlob(htmlRekap_(R), 'text/html', 'rekap.html').getAs('application/pdf').setName(nama);
  return { R: R, blob: pdf, nama: nama };
}

/** Super Admin & Pimpinan: unduh rekap PDF (juga disimpan di folder Laporan Bulanan). */
A['lap.rekap'] = { roles: [ROLES.SUPERADMIN, ROLES.PIMPINAN], fn: function (ctx, p) {
  var r = buatRekapPdf_({ role: ROLES.SUPERADMIN }, p.ta), url = '';
  try { var f = folderJalur_(['TA ' + r.R.m.ta, 'Laporan Bulanan']).createFile(r.blob); url = ctx.u.role === ROLES.SUPERADMIN ? f.getUrl() : ''; } catch (e) { }
  return { nama: r.nama, mime: r.blob.getContentType(), data: Utilities.base64Encode(r.blob.getBytes()), url: url };
} };

// =========================== PEMICU OTOMATIS ===========================
/** Dijalankan pemicu setiap tanggal 5 pukul 07.00 WIB: simpan rekap PDF, kirim ke EMAIL_REKAP, kirim peringatan. */
function jalankanBulanan() {
  resetEksekusi_();
  var admin = { role: ROLES.SUPERADMIN }, r = buatRekapPdf_(admin), s = setelan_();
  folderJalur_(['TA ' + r.R.m.ta, 'Laporan Bulanan']).createFile(r.blob);
  var tujuan = String(s.EMAIL_REKAP || '').split(/[,;\s]+/).filter(String);
  var judul = '[' + s.NAMA_APP + '] Rekap realisasi anggaran TA ' + r.R.m.ta + ' s.d. ' + (r.R.bl ? NAMA_BULAN[r.R.bl - 1] : '-');
  if (tujuan.length) MailApp.sendEmail({ to: tujuan.join(','), subject: judul, htmlBody: 'Terlampir rekap monitoring realisasi anggaran ' + esc_(s.INSTANSI) + '.<br>Realisasi: <b>' + fpct_(pct_(r.R.tot.sd, r.R.tot.pagu)) + '</b> (' + rp_(r.R.tot.sd) + ' dari ' + rp_(r.R.tot.pagu) + ').', attachments: [r.blob] });
  if (String(s.KIRIM_PERINGATAN).toUpperCase() === 'YA') kirimPeringatan_(r.R);
  Logger.log('Rekap bulanan selesai: ' + r.nama);
}

/** Satu email ringkasan per operator/pimpinan bidang (hemat kuota). */
function kirimPeringatan_(R) {
  var s = setelan_(), perB = {};
  R.rendah.forEach(function (x) { if (x.b) (perB[x.b] = perB[x.b] || []).push(x); });
  DB.all('USERS').forEach(function (u) {
    if (String(u.aktif).toUpperCase() !== 'YA' || u.role === ROLES.SUPERADMIN || !perB[u.bidang]) return;
    if (MailApp.getRemainingDailyQuota() < 2) return;
    var list = perB[u.bidang].slice(0, 25).map(function (x) { return '<li><b>' + esc_(x.k) + '</b> ' + esc_(x.n) + ' — ' + fpct_(pct_(x.sd, x.pagu)) + ', sisa ' + rp_(x.sisa) + '</li>'; }).join('');
    MailApp.sendEmail({ to: u.email, subject: '[' + s.NAMA_APP + '] ' + perB[u.bidang].length + ' sub komponen ' + u.bidang + ' di bawah ' + R.ambang + '%',
      htmlBody: 'Yth. ' + esc_(u.nama) + ',<br><br>Berdasarkan data SAKTI s.d. ' + (R.bl ? NAMA_BULAN[R.bl - 1] : '-') + ', sub komponen berikut masih di bawah ambang ' + R.ambang + '%:<ul>' + list + '</ul>Mohon identifikasi hambatan dan susun rencana penarikan dana. Terima kasih.' });
  });
}

/** Hangatkan cache tiap 5 menit (opsional, dimatikan lewat pengaturan KEEP_WARM = TIDAK). */
function pemicuHangat() { resetEksekusi_(); if (String(setting_('KEEP_WARM', 'YA')).toUpperCase() === 'YA') hangatkan_('tick'); }

/** Jalankan SEKALI dari editor: pasang pemicu bulanan (tgl 5, 07.00 WIB) dan hangatkan (5 menit). Aman diulang. */
function pasangTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (['jalankanBulanan', 'pemicuHangat'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('jalankanBulanan').timeBased().onMonthDay(5).atHour(7).inTimezone('Asia/Jakarta').create();
  ScriptApp.newTrigger('pemicuHangat').timeBased().everyMinutes(5).create();
  Logger.log('Pemicu terpasang: rekap bulanan (tgl 5, 07.00 WIB) dan hangatkan cache (5 menit).');
}

// ---- Setup.gs
/**
 * SI-MONA Polteknaker — Setup.gs
 * Fungsi yang dijalankan dari editor Apps Script:
 *   setupAppEnvironment()   — sekali di awal (aman diulang, tidak menimpa data/rahasia yang ada)
 *   pasangTrigger()         — lihat Laporan.gs
 *   resetSandiSuperAdmin()  — bila lupa sandi Super Admin
 *   bersihkanCache()        — setelah mengedit langsung di Google Sheets
 *   pindaiMigrasiV1() / migrasiDariV1() — salin data dari spreadsheet SI-MONA v1.0 (tanpa mengubah yang lama)
 * Isi ID spreadsheet lama untuk migrasi di Script Properties: MIGRASI_SUMBER_ID.
 */

function setupAppEnvironment() {
  resetEksekusi_();
  var P = props_(), log = [];
  // 1) Folder akar Drive
  var root = null, rid = P.getProperty('ROOT_FOLDER_ID');
  if (rid) { try { root = DriveApp.getFolderById(rid); } catch (e) { root = null; } }
  if (!root) { root = DriveApp.createFolder('SI-MONA Polteknaker'); P.setProperty('ROOT_FOLDER_ID', root.getId()); log.push('Folder Drive dibuat.'); }
  // 2) Spreadsheet database
  var ss = null, sid = P.getProperty('SPREADSHEET_ID');
  if (sid) { try { ss = SpreadsheetApp.openById(sid); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('SI-MONA Database');
    try { DriveApp.getFileById(ss.getId()).moveTo(root); } catch (e) { }
    P.setProperty('SPREADSHEET_ID', ss.getId()); log.push('Spreadsheet database dibuat.');
  }
  // 3) Tab + header + format teks untuk kolom kode
  Object.keys(SKEMA).forEach(function (t) {
    var sh = ss.getSheetByName(t), head = SKEMA[t];
    if (!sh) { var first = ss.getSheets()[0]; sh = (first && first.getLastRow() === 0 && /^(Sheet|Lembar)\s?1$/.test(first.getName())) ? first.setName(t) : ss.insertSheet(t); }
    var ada = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String) : [];
    if (!ada.length || !ada[0]) sh.getRange(1, 1, 1, head.length).setValues([head]);
    else { var kurang = head.filter(function (h) { return ada.indexOf(h) < 0; }); if (kurang.length) sh.getRange(1, ada.length + 1, 1, kurang.length).setValues([kurang]); }
    var hd = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    (KOLOM_TEKS[t] || []).forEach(function (c) { var i = hd.indexOf(c); if (i >= 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
    sh.getRange(1, 1, 1, hd.length).setFontWeight('bold').setBackground('#0B2E59').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  });
  // 4) Pengaturan bawaan (hanya kunci yang belum ada)
  var shSet = ss.getSheetByName('PENGATURAN');
  var adaKey = shSet.getLastRow() > 1 ? shSet.getRange(2, 1, shSet.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  var baru = PENGATURAN_AWAL.filter(function (r) { return adaKey.indexOf(r[0]) < 0; });
  if (baru.length) shSet.getRange(shSet.getLastRow() + 1, 1, baru.length, 3).setValues(baru);
  // 5) Pemetaan bidang awal
  var shMap = ss.getSheetByName('MAP_BIDANG');
  if (shMap.getLastRow() < 2 && MAP_AWAL.length) { shMap.getRange(2, 1, MAP_AWAL.length, 3).setValues(MAP_AWAL); log.push('Pemetaan awal ' + MAP_AWAL.length + ' sub komponen diisi.'); }
  // 6) Rahasia sesi (Script Properties, dibangkitkan otomatis)
  if (!P.getProperty('SESSION_SECRET')) { P.setProperty('SESSION_SECRET', acak_(64)); log.push('SESSION_SECRET dibuat.'); }
  // 7) Super Admin awal
  var shU = ss.getSheetByName('USERS'), infoSandi = '';
  if (shU.getLastRow() < 2) {
    var email = '';
    try { email = (Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
    email = email || 'admin@polteknaker.ac.id';
    var sandi = sandiAcak_(12), salt = Utilities.getUuid();
    var row = SKEMA.USERS.map(function (c) { return { id: Utilities.getUuid(), email: email, nama: 'Super Admin', jabatan: 'Kasubbag AAKK', role: ROLES.SUPERADMIN, bidang: 'Semua', unit: 'AAKK', salt: salt, hash: hashPass_(sandi, salt), aktif: 'YA', created_at: nowIso_(), last_login: '' }[c]; });
    shU.getRange(2, 1, 1, row.length).setValues([row]);
    infoSandi = email + ' / ' + sandi;
  }
  // 8) Folder dokumen per jenis untuk TA aktif
  var ta = PENGATURAN_AWAL.filter(function (r) { return r[0] === 'TA_AKTIF'; })[0][1];
  try { var v = shSet.getRange(2, 1, shSet.getLastRow() - 1, 2).getValues().filter(function (r) { return r[0] === 'TA_AKTIF'; })[0]; if (v && v[1]) ta = String(v[1]); } catch (e) { }
  var fTa = anakFolder_(root, 'TA ' + ta);
  Object.keys(JENIS_DOK).forEach(function (k) { anakFolder_(fTa, JENIS_DOK[k]); });
  anakFolder_(fTa, 'Laporan Bulanan');
  bersihkanCache();
  Logger.log('Spreadsheet : ' + ss.getUrl());
  Logger.log('Folder Drive: ' + root.getUrl());
  log.forEach(function (x) { Logger.log('• ' + x); });
  if (infoSandi) {
    Logger.log('🔐 LOGIN SUPER ADMIN (catat sekarang — hanya tampil sekali):');
    Logger.log('   Email : ' + infoSandi.split(' / ')[0]);
    Logger.log('   Sandi : ' + infoSandi.split(' / ')[1]);
  }
  Logger.log('✅ Setup selesai. Lanjutkan: jalankan pasangTrigger(), lalu Deploy sebagai Aplikasi web.');
}

function anakFolder_(parent, name) { var it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }

/** Bila lupa sandi Super Admin: sandi baru tampil di Log eksekusi. */
function resetSandiSuperAdmin() {
  resetEksekusi_();
  var email = ''; try { email = (Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
  var hasil = kunci_(function () {
    var admins = DB.all('USERS').filter(function (u) { return u.role === ROLES.SUPERADMIN; });
    var u = admins.filter(function (x) { return String(x.email).toLowerCase() === email; })[0] || admins[0];
    if (!u) throw new Error('Tidak ada akun Super Admin. Jalankan setupAppEnvironment().');
    var sandi = sandiAcak_(12), salt = Utilities.getUuid();
    DB.update('USERS', u.id, { salt: salt, hash: hashPass_(sandi, salt), aktif: 'YA' });
    cabutSesi_(u.id);
    return { email: u.email, sandi: sandi };
  });
  CacheService.getScriptCache().remove('lf_' + hashPendek_(hasil.email));
  Logger.log('🔐 Sandi baru untuk ' + hasil.email + ': ' + hasil.sandi);
}

/** Jalankan setelah mengubah data langsung di Google Sheets agar aplikasi langsung membaca data terbaru. */
function bersihkanCache() { CacheService.getScriptCache().remove('vers'); _VERS = null; Logger.log('Cache dibersihkan.'); }

/** Rotasi rahasia sesi: semua pengguna harus login ulang. */
function rotasiSecretSesi() { props_().setProperty('SESSION_SECRET', acak_(64)); Logger.log('✅ SESSION_SECRET dirotasi — semua sesi berakhir.'); }

// =========================== MIGRASI DARI v1.0 ===========================
/** Rencana migrasi: tab, kunci alami, kolom yang boleh diperbarui. Spreadsheet lama hanya DIBACA. */
var RENCANA_MIGRASI = [
  { tab: 'USERS', kunci: function (r) { return String(r.email || '').toLowerCase().trim(); }, ubah: ['nama', 'jabatan', 'unit'] },
  { tab: 'MAP_BIDANG', kunci: function (r) { return r.sub_key; }, ubah: ['bidang', 'uraian'] },
  { tab: 'PENGATURAN', kunci: function (r) { return r.key; }, ubah: [] },
  { tab: 'SAKTI', kunci: function (r) { return [r.ta, r.bulan, r.sub_key, r.akun].join('|'); }, ubah: ['pagu', 'lock', 'lalu', 'ini', 'sd', 'sisa'] },
  { tab: 'BULANAN', kunci: function (r) { return [r.ta, r.bulan, r.sub_key, r.sumber].join('|'); }, ubah: ['nilai'] },
  { tab: 'RPD', kunci: function (r) { return [r.ta, r.sub_key, r.bulan].join('|'); }, ubah: ['nilai'] },
  { tab: 'KEGIATAN', kunci: function (r) { return r.id; }, ubah: [] },
  { tab: 'DOKUMEN', kunci: function (r) { return r.id; }, ubah: [] },
  { tab: 'LOG_IMPORT', kunci: function (r) { return r.batch_id; }, ubah: [] }
];

function bacaSumber_(ss, nama) {
  var sh = ss.getSheetByName(nama); if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getDataRange().getValues(), h = v[0].map(String);
  return v.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) { var o = {}; h.forEach(function (k, i) { if (k) o[k] = keString_(r[i]); }); return o; });
}

function migrasi_(dryRun) {
  resetEksekusi_();
  var idLama = prop_('MIGRASI_SUMBER_ID');
  if (!idLama) throw new Error('Isi Script Properties MIGRASI_SUMBER_ID dengan ID spreadsheet SI-MONA v1.0 lebih dulu.');
  var m = String(idLama).match(/\/d\/([A-Za-z0-9_-]{20,})/); idLama = m ? m[1] : String(idLama).trim();
  if (idLama === prop_('SPREADSHEET_ID')) throw new Error('ID yang diisi adalah database BARU. Isi dengan ID spreadsheet LAMA.');
  var lama = SpreadsheetApp.openById(idLama), hasil = [];
  var kerja = function () {
    RENCANA_MIGRASI.forEach(function (pl) {
      var src = bacaSumber_(lama, pl.tab), tgt = DB.all(pl.tab), idx = {}, res = { tab: pl.tab, tambah: 0, ubah: 0, lewati: 0 };
      tgt.forEach(function (r, i) { var k = pl.kunci(r); if (k) idx[k] = i; });
      var lihat = {}, baru = [];
      src.forEach(function (s) {
        var k = pl.kunci(s); if (!k || lihat[k]) { res.lewati++; return; } lihat[k] = 1;
        if (idx[k] !== undefined) {
          var row = tgt[idx[k]], beda = false;
          pl.ubah.forEach(function (f) { if (s[f] !== undefined && s[f] !== '' && String(row[f]) !== String(s[f])) { row[f] = s[f]; beda = true; } });
          beda ? res.ubah++ : res.lewati++;
        } else { var o = {}; SKEMA[pl.tab].forEach(function (c) { o[c] = s[c] !== undefined ? s[c] : ''; }); baru.push(o); res.tambah++; }
      });
      if (!dryRun && (res.tambah || res.ubah)) DB.ganti(pl.tab, tgt.concat(baru));
      hasil.push(res);
    });
  };
  if (dryRun) kerja(); else kunci_(kerja);
  hasil.forEach(function (r) { Logger.log((dryRun ? '[PINDAI] ' : '[MIGRASI] ') + r.tab + ': tambah ' + r.tambah + ', ubah ' + r.ubah + ', lewati ' + r.lewati); });
  Logger.log(dryRun ? 'Pindai selesai. Belum ada yang ditulis. Jalankan migrasiDariV1() untuk menyalin.' : '✅ Migrasi selesai. Aman dijalankan ulang (delta sync) sebelum pindah ke versi baru.');
  return hasil;
}
function pindaiMigrasiV1() { return migrasi_(true); }
function migrasiDariV1() { return migrasi_(false); }

return {doPost: doPost, doGet: doGet, setupAppEnvironment: setupAppEnvironment, pasangTrigger: pasangTrigger, resetSandiSuperAdmin: resetSandiSuperAdmin, bersihkanCache: bersihkanCache, jalankanBulanan: jalankanBulanan, pemicuHangat: pemicuHangat, hashPass_: hashPass_, pindaiMigrasiV1: pindaiMigrasiV1, migrasiDariV1: migrasiDariV1, APP_VERSION: APP_VERSION, MAP_AWAL: MAP_AWAL};
}
if (typeof module !== 'undefined' && module.exports) module.exports = SimonaBackend; else root.SimonaBackend = SimonaBackend;
})(this);
