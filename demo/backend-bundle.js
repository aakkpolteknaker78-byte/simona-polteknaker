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
var APP_VERSION = '2.4.1';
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

/** Skema SIBUK (modul keuangan AAKK). Disimpan di SPREADSHEET TERPISAH (Script Properties: SIBUK_SPREADSHEET_ID). */
var SKEMA_SIBUK = {
  MASTER_UNIT: ['id', 'bidang', 'nama', 'pic', 'kata_kunci', 'bersama', 'aktif', 'updated_at'],
  PAGU_UNIT: ['ta', 'sub_key', 'akun', 'kode', 'uraian', 'unit_id', 'nilai', 'oleh', 'waktu'],
  STATUS_TA: ['ta', 'status', 'oleh', 'waktu', 'alasan'],
  LOG_SIBUK: ['waktu', 'user', 'ta', 'aksi', 'objek', 'detail'],
  KONFIGURASI: ['key', 'value'],
  JENIS_PAJAK: ['id', 'nama', 'tarif', 'dasar', 'keterangan', 'aktif', 'updated_at'],
  MODAL_UP: ['id', 'ta', 'tanggal', 'nilai', 'keterangan', 'oleh', 'waktu', 'kantong', 'impor'],
  BATCH_UP: ['id', 'ta', 'urut', 'kode', 'tgl_mulai', 'kas_awal', 'tgl_tutup', 'kantong', 'impor'],
  TRANSAKSI: ['id', 'ta', 'urut', 'no_bukti', 'tanggal', 'jalur', 'batch_id', 'unit_id', 'sub_key', 'akun', 'uraian', 'penerima', 'bruto', 'pajak', 'neto', 'status', 'gup_id', 'pk_id', 'balik_id', 'no_ref', 'file_id', 'file_nama', 'file_mime', 'alasan', 'oleh', 'waktu', 'diubah', 'kantong', 'impor', 'catatan'],
  TRANSAKSI_PAJAK: ['trx_id', 'ta', 'jenis_id', 'nama', 'tarif', 'dasar', 'nilai'],
  PANJAR: ['id', 'ta', 'urut', 'no_pk', 'tanggal', 'batch_id', 'unit_id', 'sub_key', 'akun', 'uraian', 'penerima', 'nilai', 'kembali', 'batas_spj', 'batal', 'alasan', 'oleh', 'waktu', 'kantong'],
  PENGAJUAN_GUP: ['id', 'ta', 'urut', 'no_gup', 'tanggal', 'batch_id', 'jumlah', 'total', 'status', 'tgl_cair', 'no_sp2d', 'alasan', 'oleh', 'waktu', 'kantong', 'masuk', 'impor'],
  MUTASI_PAGU: ['id', 'ta', 'sub_key', 'akun', 'dari_unit', 'ke_unit', 'nilai', 'alasan', 'oleh', 'waktu'],
  SALDO_KAS: ['id', 'ta', 'tanggal', 'bank', 'tunai', 'pajak_belum_setor', 'buku', 'selisih', 'catatan', 'oleh', 'waktu', 'kantong']
};
/** Kas dipisah per jenis uang persediaan dan sumber dana. LS tidak lewat kas, tetapi sumber dananya tetap dicatat. */
var KANTONG_KAS = ['UP RM', 'UP PNBP', 'TUP RM', 'TUP PNBP'], KANTONG_LS = ['LS RM', 'LS PNBP'];
/** Pengaturan SIBUK: [kunci, nilai bawaan]. Semuanya diubah dari menu Pengaturan SIBUK. */
var KONF_SIBUK = [
  ['KAS_UP_RM', '100000000'], ['KAS_UP_PNBP', '100000000'], ['BATAS_UP', ''], ['HARI_SPJ', '7'], ['LIBUR', ''], ['AMBANG_KUNING', '50'], ['AMBANG_MERAH', '70'], ['WAJIB_BUKTI', 'YA'],
  ['FORMAT_KWITANSI', 'KWT/AAKK/{no}/{ta}'], ['FORMAT_PK', 'PK/AAKK/{no}/{ta}'], ['FORMAT_GUP', 'GUP/AAKK/{no}/{ta}'], ['MAK_AWALAN', '026.01.DL.2238'], ['KOTA', 'Jakarta'],
  ['TTD_PPK_JABATAN', 'Pejabat Pembuat Komitmen'], ['TTD_PPK_NAMA', ''], ['TTD_PPK_NIP', ''],
  ['TTD_BEND_JABATAN', 'Bendahara Pengeluaran Pembantu'], ['TTD_BEND_NAMA', ''], ['TTD_BEND_NIP', ''],
  ['TTD_KASUB_JABATAN', 'Kepala Subbagian AAKK'], ['TTD_KASUB_NAMA', ''], ['TTD_KASUB_NIP', '']
];
/** Bidang yang dikelola AAKK di SIBUK. */
var BIDANG_SIBUK = ['Bidang I', 'Bidang III'];
/** Unit awal saat SIBUK disiapkan: [bidang, nama, kata kunci untuk usulan, bersama]. Semuanya dapat diubah di aplikasi. */
var UNIT_AWAL = [
  ['Bidang I', 'Prodi Relasi Industri', 'Prodi RI, RI, Relasi Industri, ICON IR', ''],
  ['Bidang I', 'Prodi K3', 'Prodi K3, K3', ''],
  ['Bidang I', 'Prodi MSDM', 'Prodi MSDM, MSDM', ''],
  ['Bidang I', 'UPPM', 'UPPM, Penelitian, PKM, Jurnal', ''],
  ['Bidang I', 'Laboratorium', 'Laboratorium, Lab', ''],
  ['Bidang I', 'Perpustakaan', 'Perpustakaan', ''],
  ['Bidang I', 'Bersama Bidang I', '', 'YA'],
  ['Bidang III', 'Kemahasiswaan', 'Kegiatan Mahasiswa, UKM, Ormawa, Prestasi Mahasiswa, Kehidupan Kampus, Karakter, Kerohanian, Kewirausahaan, Alumni', ''],
  ['Bidang III', 'Humas dan Kerja Sama', 'Kerjasama, Kerja Sama, MoU, Jejaring', ''],
  ['Bidang III', 'Bersama Bidang III', '', 'YA']
];
function skema_(t) { return SKEMA[t] || SKEMA_SIBUK[t]; }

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
  USERS: ['salt', 'hash'],
  PAGU_UNIT: ['sub_key', 'akun', 'kode', 'uraian'],
  MASTER_UNIT: ['nama', 'pic', 'kata_kunci'],
  STATUS_TA: ['alasan'],
  KONFIGURASI: ['key', 'value'],
  JENIS_PAJAK: ['nama', 'dasar', 'keterangan'],
  MODAL_UP: ['tanggal', 'keterangan'],
  BATCH_UP: ['kode', 'tgl_mulai', 'tgl_tutup'],
  TRANSAKSI: ['no_bukti', 'tanggal', 'sub_key', 'akun', 'uraian', 'penerima', 'no_ref', 'file_nama', 'alasan', 'impor', 'catatan'],
  TRANSAKSI_PAJAK: ['nama', 'dasar'],
  PANJAR: ['no_pk', 'tanggal', 'sub_key', 'akun', 'uraian', 'penerima', 'batas_spj', 'alasan'],
  PENGAJUAN_GUP: ['no_gup', 'tanggal', 'tgl_cair', 'no_sp2d', 'alasan'],
  MUTASI_PAGU: ['sub_key', 'akun', 'alasan'],
  SALDO_KAS: ['tanggal', 'catatan']
};

/** Tab yang perubahannya TIDAK membatalkan cache data dashboard (L2). */
var TAB_TANPA_VERSI_DATA = { USERS: 1, AUDIT_LOG: 1 };

var ROLES = { SUPERADMIN: 'Super Admin', OPERATOR: 'Operator', PIMPINAN: 'Pimpinan', SEKRETARIS: 'Sekretaris', PENGELOLA_KEUANGAN: 'Pengelola Keuangan', PENGELOLA_AAKK: 'Pengelola Keuangan AAKK' };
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
var _SS = null, _SSB = null, _DB = {}, _PEND = {}, _LOG = {}, _VERS = null, _PROP = null, _PROP_UBAH = {}, _SET = null;
function resetEksekusi_() { _SS = null; _SSB = null; _DB = {}; _PEND = {}; _LOG = {}; _VERS = null; _PROP = null; _PROP_UBAH = {}; _SET = null; }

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
var CACHE_AKSI = { 'auth.boot': 1, 'dash.data': 1, 'dash.detil': 1, 'keg.list': 1, 'dok.list': 1, 'imp.riwayat': 1, 'set.map': 1, 'set.umum': 1, 'sibuk.data': 1, 'sibuk.kas': 1 };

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
    kunci = 'r_' + versi_('data') + (req.action.indexOf('sibuk.') === 0 ? versi_('sibuk') : '') + '_' + hashPendek_(uid + '|' + req.action + '|' + JSON.stringify(p));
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
/** Spreadsheet SIBUK (terpisah dari database SI-MONA). Dibuat lewat aksi sibuk.siapkan. */
function ssSibuk_() {
  if (!_SSB) {
    var id = prop_('SIBUK_SPREADSHEET_ID');
    if (!id) throw galat_('SIBUK_BELUM_SIAP', 'SIBUK belum disiapkan. Super Admin perlu menekan "Siapkan SIBUK".');
    _SSB = SpreadsheetApp.openById(id);
  }
  return _SSB;
}
function sheet_(t) {
  var ss = SKEMA_SIBUK[t] ? ssSibuk_() : ss_(), sh = ss.getSheetByName(t);
  if (sh) return sh;
  if (!skema_(t)) throw galat_('BELUM_SETUP', 'Tab "' + t + '" tidak ada. Jalankan setupAppEnvironment().');
  // Tab baru di versi yang lebih baru (mis. SAKTI_DETIL): buat otomatis agar tidak perlu setup ulang.
  try { sh = ss.insertSheet(t); } catch (e) { sh = ss.getSheetByName(t); if (sh) return sh; throw e; }   // dibuat eksekusi lain pada saat yang sama
  return siapkanKepala_(sh, t, skema_(t), 0);
}
/** Tab baru hanya 1000 baris x 26 kolom; menulis di luarnya ditolak Google Sheets. */
function pastikanUkuran_(sh, baris, kolom) {
  var b = sh.getMaxRows(), k = kolom ? sh.getMaxColumns() : 0;
  if (baris > b) sh.insertRowsAfter(b, baris - b + 200);
  if (kolom && kolom > k) sh.insertColumnsAfter(k, kolom - k);
}
/** Tulis judul kolom mulai kolom ke-(dari+1), termasuk format teksnya. */
function siapkanKepala_(sh, t, kolom, dari) {
  pastikanUkuran_(sh, 1, dari + kolom.length);
  sh.getRange(1, dari + 1, 1, kolom.length).setValues([kolom]).setFontWeight('bold').setBackground('#0B2E59').setFontColor('#FFFFFF');
  (KOLOM_TEKS[t] || []).forEach(function (c) { var i = kolom.indexOf(c); if (i >= 0) sh.getRange(1, dari + i + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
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

function kunciTab_(t) { return 't_' + t + (SKEMA_SIBUK[t] ? SKEMA_SIBUK[t].length : '') + '_' + versi_('tab_' + t); }
function muatTabel_(t) {
  if (_DB[t]) return _DB[t];
  var key = kunciTab_(t), hit = CacheX.get(key);
  if (hit) { _DB[t] = { head: hit.head, rows: hit.rows, n0: hit.rows.length, idx: null }; return _DB[t]; }
  var sh = sheet_(t), last = sh.getLastRow(), lastCol = Math.max(1, sh.getLastColumn());
  var vals = sh.getRange(1, 1, Math.max(1, last), lastCol).getValues();
  var head = vals[0].map(String);
  if (SKEMA_SIBUK[t]) {   // kolom yang ditambahkan versi baru: lengkapi judulnya, isi baris lama tetap kosong
    var kurang = SKEMA_SIBUK[t].filter(function (c) { return head.indexOf(c) < 0; });
    if (kurang.length) { siapkanKepala_(sh, t, kurang, head.length); head = head.concat(kurang); vals = vals.map(function (r) { return r.concat(kurang.map(function () { return ''; })); }); }
  }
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
        pastikanUkuran_(sh, rows.length + 1);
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
        var mulai = d.n0 + 2; pastikanUkuran_(sh, mulai + p.tambah.length - 1);
        sh.getRange(mulai, 1, p.tambah.length, head.length).setValues(p.tambah.map(baris));
        d.n0 = d.rows.length;
      }
    }
    ubahTab.push(t);
  });
  Object.keys(_LOG).forEach(function (t) {
    var sh = sheet_(t), head = skema_(t), rows = _LOG[t].map(function (r) { return head.map(function (c) { return sel_(r[c]); }); });
    var akhir = sh.getLastRow(); pastikanUkuran_(sh, akhir + rows.length);
    sh.getRange(akhir + 1, 1, rows.length, head.length).setValues(rows);
    if (SKEMA_SIBUK[t]) { delete _DB[t]; naikkanVersi_(['tab_' + t, 'sibuk']); }   // riwayat SIBUK langsung terbaca
  });
  if (ubahTab.length) {
    var lingkup = ubahTab.map(function (t) { return 'tab_' + t; });
    if (ubahTab.some(function (t) { return !TAB_TANPA_VERSI_DATA[t] && !SKEMA_SIBUK[t]; })) lingkup.push('data');
    if (ubahTab.some(function (t) { return !!SKEMA_SIBUK[t]; })) lingkup.push('sibuk');   // tidak membatalkan cache dashboard
    naikkanVersi_(lingkup);
    ubahTab.forEach(function (t) { var d = _DB[t]; CacheX.put(kunciTab_(t), { head: d.head, rows: d.rows }, 3600); });   // write-through (indeks baris tetap = nomor baris)
  }
  _PEND = {}; _LOG = {};
  flushProp_();
}

// ====================== LOCK PENDEK ======================
function kunci_(fn) {
  var l = LockService.getScriptLock();
  if (!l.tryLock(20000)) throw galat_('SERVER_BUSY', 'Server sedang sibuk. Mencoba ulang otomatis…');
  if (!Object.keys(_PROP_UBAH).length) _PROP = null;   // status kunci TA dibaca ulang di dalam kunci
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
/** Semua peran dapat melihat data semua bidang. Pembatasan penulisan tetap di pastikanBidang_ (Modul.gs). */
function bolehBidang_(u, b) { return !!u; }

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
    lingkup: 'Semua'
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
var SA = [ROLES.SUPERADMIN], SA_OP = [ROLES.SUPERADMIN, ROLES.OPERATOR], IMPOR = [ROLES.SUPERADMIN, ROLES.PENGELOLA_KEUANGAN, ROLES.PENGELOLA_AAKK];
var RX_SUBKEY = /^[A-Z]{3}\.\d{3}\.\d{3}\.[0-9A-Z]{2}$/;

function taAktif_(p) { return String((p && p.ta) || setting_('TA_AKTIF', '2026')); }
function bidangSub_(subKey) { var m = DB.get('MAP_BIDANG', subKey, 'sub_key'); return m ? m.bidang : ''; }
/** Operator dapat memasukkan data semua bidang; hanya peran tulis (SA_OP) yang diizinkan (dicek di definisi aksi). */
function pastikanBidang_(ctx, b) { return true; }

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
A['imp.sakti'] = { roles: IMPOR, tulis: true, fn: function (ctx, p) {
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
    if (!RX_SUBKEY.test(o.sub_key) || !/^(\d{6})?$/.test(o.akun)) throw galat_('VALIDATION', 'Baris tidak valid: ' + o.sub_key + ' / ' + o.akun);
    sum.pagu += o.pagu; sum.sd += o.sd; sum.ini += o.ini;
    return o;
  });
  if (!(Math.abs(sum.pagu - angka_(tot.pagu)) < 1 && Math.abs(sum.sd - angka_(tot.sd)) < 1 && Math.abs(sum.ini - angka_(tot.ini)) < 1))
    throw galat_('VALIDATION', 'Total baris akun tidak sama dengan baris "JUMLAH SELURUHNYA". Import dibatalkan.');
  return kunci_(function () {
    pastikanTaBuka_(ta);
    var batch = 'S' + ta + ('0' + bulan).slice(-2) + '-' + uuid_().slice(0, 6);
    bersih.forEach(function (o) { o.ta = ta; o.bulan = bulan; o.batch_id = batch; });
    DB.ganti('SAKTI', DB.all('SAKTI').filter(function (r) { return !(String(r.ta) === ta && Number(r.bulan) === bulan); }).concat(bersih));
    var agg = {}; bersih.forEach(function (o) { agg[o.sub_key] = (agg[o.sub_key] || 0) + o.ini; });
    DB.ganti('BULANAN', DB.all('BULANAN').filter(function (r) { return !(String(r.ta) === ta && Number(r.bulan) === bulan && r.sumber === 'SAKTI'); })
      .concat(Object.keys(agg).map(function (k) { return { ta: ta, bulan: bulan, sub_key: k, nilai: agg[k], sumber: 'SAKTI' }; })));
    // Rincian (detil) hanya disimpan untuk snapshot TERBARU per TA, agar tab tetap kecil.
    var nDetil = 0, blnDetil = 0;
    DB.all('SAKTI_DETIL').forEach(function (r) { if (String(r.ta) === ta && Number(r.bulan) > blnDetil) blnDetil = Number(r.bulan); });
    if (Array.isArray(p.detil) && p.detil.length && bulan >= blnDetil) {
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

A['imp.historis'] = { roles: IMPOR, tulis: true, fn: function (ctx, p) {
  var ta = taAktif_(p), data = p.bulanan || [], peta = p.map || [];
  var bersih = data.filter(function (r) { return RX_SUBKEY.test(r.sub_key) && Number(r.bulan) >= 1 && Number(r.bulan) <= 12; })
    .map(function (r) { return { ta: ta, bulan: Number(r.bulan), sub_key: r.sub_key, nilai: angka_(r.nilai), sumber: 'HISTORIS' }; });
  if (!bersih.length && !peta.length) throw galat_('VALIDATION', 'Tidak ada data historis yang terbaca.');
  return kunci_(function () {
    pastikanTaBuka_(ta);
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

A['imp.rpd'] = { roles: IMPOR, tulis: true, fn: function (ctx, p) {
  var ta = taAktif_(p);
  var bersih = (p.rows || []).filter(function (r) { return RX_SUBKEY.test(r.sub_key) && Number(r.bulan) >= 1 && Number(r.bulan) <= 12; })
    .map(function (r) { return { ta: ta, sub_key: r.sub_key, bulan: Number(r.bulan), nilai: angka_(r.nilai) }; });
  if (!bersih.length) throw galat_('VALIDATION', 'Tidak ada baris RPD yang valid. Gunakan template dari aplikasi.');
  return kunci_(function () {
    pastikanTaBuka_(ta);
    DB.ganti('RPD', DB.all('RPD').filter(function (r) { return String(r.ta) !== ta; }).concat(bersih));
    var tot = bersih.reduce(function (a, r) { return a + r.nilai; }, 0);
    DB.insert('LOG_IMPORT', [{ batch_id: 'R' + ta + '-' + uuid_().slice(0, 6), jenis: 'RPD', nama_file: teks_(p.nama_file, 150), ta: ta, bulan: '', jumlah_baris: bersih.length, total_pagu: tot, total_realisasi: '', status: 'Berhasil', user: ctx.u.email, waktu: nowIso_() }]);
    audit_(ctx, 'import_rpd', 'RPD', { baris: bersih.length });
    return { baris: bersih.length, total: tot };
  });
} };

A['imp.riwayat'] = { roles: IMPOR, fn: function () {
  return DB.all('LOG_IMPORT').sort(function (a, b) { return String(b.waktu).localeCompare(String(a.waktu)); }).slice(0, 30);
} };

// =========================== PENGATURAN (Super Admin) ===========================
A['set.users'] = { roles: SA, fn: function () { return DB.all('USERS').map(publikUser_); } };

A['set.userSimpan'] = { roles: SA, tulis: true, fn: function (ctx, p) {
  var f = {}, email = teks_(p.email, 120).toLowerCase(), role = teks_(p.role, 40), bidang = teks_(p.bidang, 20), aktif = p.aktif === 'TIDAK' ? 'TIDAK' : 'YA';
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) f.email = 'Email tidak valid.';
  if (teks_(p.nama).length < 3) f.nama = 'Nama minimal 3 karakter.';
  var daftarPeran = [ROLES.SUPERADMIN, ROLES.OPERATOR, ROLES.PIMPINAN, ROLES.SEKRETARIS, ROLES.PENGELOLA_KEUANGAN, ROLES.PENGELOLA_AAKK];
  if (daftarPeran.indexOf(role) < 0) f.role = 'Pilih peran.';
  if (BIDANG.indexOf(bidang) < 0) bidang = 'Semua';   // Operator, Sekretaris, dan Pengelola Keuangan melihat semua bidang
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

// ---- Sibuk.gs
/**
 * SI-MONA Polteknaker — Sibuk.gs
 * SIBUK: modul keuangan Subbag AAKK. Hanya Super Admin dan Pengelola Keuangan AAKK.
 * Bagian 1: persiapan, tahun anggaran (buka/kunci), master unit, pembagian pagu SAKTI ke unit.
 * Bagian 2: transaksi UP/LS, panjar kerja, GUP, kas UP, pajak, mutasi pagu, bukti, dan pengaturan.
 *
 * Aturan pokok:
 *  - Data SAKTI hanya DIBACA. Data SIBUK ada di spreadsheet terpisah, tidak ikut di respons dashboard SI-MONA.
 *  - Kas dipisah per kantong (UP RM, UP PNBP, TUP RM, TUP PNBP). Kegiatan bidang lain yang dibayar dari kas AAKK
 *    tetap mengurangi kas, tetapi tidak masuk pagu unit (unit_id kosong).
 *  - Pagu unit tidak diketik: setiap kegiatan (sub komponen) diberi unit, lalu pagunya mengikuti snapshot SAKTI terakhir.
 *  - Jumlah semua pembagian + yang belum dibagi SELALU sama dengan pagu SAKTI bidang yang dikelola.
 */
/** Selalu diawali huruf, agar Google Sheets tidak mengubahnya menjadi angka (mis. 0123e456). */
function idPendek_() { return 'x' + uuid_().slice(0, 8); }
var SIBUK_ROLES = [ROLES.SUPERADMIN, ROLES.PENGELOLA_AAKK];

// =========================== TAHUN ANGGARAN ===========================
/** TA terkunci disimpan di Script Properties, sehingga mengedit sel di spreadsheet tidak dapat membuka kunci. */
function taTerkunci_() { return String(prop_('SIBUK_TA_TERKUNCI', '')).split(',').filter(Boolean); }
function pastikanTaBuka_(ta) {
  if (taTerkunci_().indexOf(String(ta)) >= 0) throw galat_('TA_TERKUNCI', 'Tahun anggaran ' + ta + ' sudah dikunci. Super Admin dapat membuka kuncinya di SIBUK › Unit & Tahun Anggaran.');
}
function daftarTa_() {
  var o = {}, kunci = taTerkunci_();
  var catat = function (ta) { ta = String(ta); if (/^\d{4}$/.test(ta) && !o[ta]) o[ta] = { ta: Number(ta), terkunci: kunci.indexOf(ta) >= 0, oleh: '', waktu: '', alasan: '', sakti: false }; return o[ta]; };
  catat(setting_('TA_AKTIF', '2026'));
  DB.all('SAKTI').forEach(function (r) { var x = catat(r.ta); if (x) x.sakti = true; });
  DB.all('STATUS_TA').forEach(function (r) { var x = catat(r.ta); if (x) { x.oleh = r.oleh; x.waktu = r.waktu; x.alasan = r.alasan; } });
  return Object.keys(o).sort().reverse().map(function (k) { return o[k]; });
}
function logSibuk_(ctx, ta, aksi, objek, detail) {
  DB.log('LOG_SIBUK', { waktu: nowIso_(), user: ctx.u.email, ta: ta || '', aksi: aksi, objek: teks_(objek, 200), detail: teks_(detail, 1000) });
}

// =========================== PERSIAPAN (sekali) ===========================
A['sibuk.siapkan'] = { roles: [ROLES.SUPERADMIN], tulis: true, fn: function (ctx) {
  return kunci_(function () {
    if (prop_('SIBUK_SPREADSHEET_ID')) return { siap: true, baru: false };
    // Folder sendiri di Drive pemilik, DI LUAR folder SI-MONA, agar tidak mewarisi izin berbaginya.
    var folder = DriveApp.createFolder('SIBUK AAKK (terbatas)');
    var ss = SpreadsheetApp.create('SIBUK AAKK Database');
    try { DriveApp.getFileById(ss.getId()).moveTo(folder); } catch (e) { }
    setProp_('SIBUK_SPREADSHEET_ID', ss.getId()); setProp_('SIBUK_FOLDER_ID', folder.getId());
    _SSB = ss;
    var pertama = ss.getSheets()[0];
    Object.keys(SKEMA_SIBUK).forEach(function (t, i) {
      if (i === 0 && pertama && pertama.getLastRow() === 0) { pertama.setName(t); siapkanKepala_(pertama, t, SKEMA_SIBUK[t], 0); } else sheet_(t);
    });
    var now = nowIso_();
    DB.insert('MASTER_UNIT', UNIT_AWAL.map(function (u) { return { id: idPendek_(), bidang: u[0], nama: u[1], pic: '', kata_kunci: u[2], bersama: u[3], aktif: 'YA', updated_at: now }; }));
    logSibuk_(ctx, '', 'siapkan', 'SIBUK', 'Spreadsheet SIBUK dibuat dengan ' + UNIT_AWAL.length + ' unit awal');
    audit_(ctx, 'siapkan', 'SIBUK', '');
    return { siap: true, baru: true };
  });
} };

// =========================== MODEL PEMBAGIAN PAGU ===========================
/**
 * Menyusun kegiatan, rincian, dan pembagian pagu dari snapshot SAKTI terakhir.
 * alok = [[unit_id, sub_key, akun, pagu, realisasi]]; unit_id '' = belum dibagi, '*' = realisasi yang tidak dapat dipisah per unit.
 */
function modelSibuk_(ta) {
  ta = String(ta);
  var bln = bulanSaktiTerakhir_(ta), peta = petaBidang_(), keg = {}, luar = {}, akunN = {}, rinci = {}, blnDetil = 0;
  DB.all('SAKTI').forEach(function (r) {
    if (String(r.ta) !== ta || Number(r.bulan) !== bln) return;
    var m = peta[r.sub_key];
    if (!m || BIDANG_SIBUK.indexOf(m.b) < 0) {   // bidang lain: hanya nama dan akunnya, untuk belanja yang dibayar dari kas AAKK
      var l = luar[r.sub_key] || (luar[r.sub_key] = { k: r.sub_key, b: m ? m.b : '', n: r.sub_nama || r.sub_key, akun: {} });
      if (r.akun) { l.akun[r.akun] = 1; akunN[r.akun] = r.akun_nama; } return;
    }
    var k = keg[r.sub_key] || (keg[r.sub_key] = { k: r.sub_key, b: m.b, n: r.sub_nama || m.n || r.sub_key, ro: r.ro_nama, komp: r.komp_nama, pagu: 0, sd: 0, cara: '', unit: '', akun: {}, soal: [] });
    var a = k.akun[r.akun] || (k.akun[r.akun] = { pagu: 0, sd: 0 });
    a.pagu += angka_(r.pagu); a.sd += angka_(r.sd); k.pagu += angka_(r.pagu); k.sd += angka_(r.sd);
    if (r.akun) akunN[r.akun] = r.akun_nama;
  });
  DB.all('SAKTI_DETIL').forEach(function (r) {
    if (String(r.ta) !== ta) return;
    blnDetil = Number(r.bulan);
    if (!keg[r.sub_key]) return;
    (rinci[r.sub_key] = rinci[r.sub_key] || {})[r.akun + '|' + r.kode] = { k: r.sub_key, a: String(r.akun), d: String(r.kode), n: r.uraian, pagu: angka_(r.pagu), sd: angka_(r.sd), bagi: [] };
  });

  var alok = [], hilang = [], perKeg = {};
  DB.all('PAGU_UNIT').forEach(function (r) { if (String(r.ta) === ta) (perKeg[r.sub_key] = perKeg[r.sub_key] || []).push(r); });
  Object.keys(perKeg).forEach(function (k) { if (!keg[k]) hilang.push({ k: k, n: (perKeg[k].filter(function (r) { return !r.kode; })[0] || {}).uraian || '' }); });

  Object.keys(keg).forEach(function (kk) {
    var k = keg[kk], rows = perKeg[kk] || [], utuh = rows.filter(function (r) { return !r.kode; })[0];
    if (!rows.length) { Object.keys(k.akun).forEach(function (a) { alok.push(['', kk, a, k.akun[a].pagu, k.akun[a].sd]); }); return; }
    if (utuh) {
      k.cara = 'UTUH'; k.unit = String(utuh.unit_id);
      if (utuh.uraian && utuh.uraian !== k.n) k.soal.push({ t: 'nama', lama: utuh.uraian, baru: k.n });
      Object.keys(k.akun).forEach(function (a) { alok.push([k.unit, kk, a, k.akun[a].pagu, k.akun[a].sd]); });
      return;
    }
    k.cara = 'RINCI';
    var dt = rinci[kk] || {}, jP = 0, jS = 0;
    rows.forEach(function (r) {
      var d = dt[r.akun + '|' + r.kode];
      if (!d) { k.soal.push({ t: 'hilang', a: String(r.akun), d: String(r.kode), lama: r.uraian }); return; }
      if (!d.bagi.length && r.uraian && r.uraian !== d.n) k.soal.push({ t: 'nama', a: d.a, d: d.d, lama: r.uraian, baru: d.n });
      d.bagi.push([String(r.unit_id), r.nilai === '' || r.nilai == null ? null : angka_(r.nilai)]);
    });
    Object.keys(dt).forEach(function (x) {
      var d = dt[x]; jP += d.pagu; jS += d.sd;
      if (!d.bagi.length) { alok.push(['', kk, d.a, d.pagu, d.sd]); k.soal.push({ t: 'baru', a: d.a, d: d.d, baru: d.n, nilai: d.pagu }); return; }
      if (d.bagi.length === 1 && d.bagi[0][1] === null) { alok.push([d.bagi[0][0], kk, d.a, d.pagu, d.sd]); return; }
      var j = 0; d.bagi.forEach(function (b) { j += b[1] || 0; alok.push([b[0], kk, d.a, b[1] || 0, 0]); });
      if (d.sd) alok.push(['*', kk, d.a, 0, d.sd]);
      if (Math.abs(d.pagu - j) >= 1) { alok.push(['', kk, d.a, d.pagu - j, 0]); k.soal.push({ t: 'bagi', a: d.a, d: d.d, baru: d.n, nilai: d.pagu - j }); }
    });
    // Rincian lebih lama daripada snapshot (mis. laporan terakhir hanya sampai sub komponen): selisihnya tidak boleh hilang.
    if (Math.abs(k.pagu - jP) >= 1 || Math.abs(k.sd - jS) >= 1) {
      if (Math.abs(k.pagu - jP) >= 1) alok.push(['', kk, '', k.pagu - jP, 0]);
      if (Math.abs(k.sd - jS) >= 1) alok.push(['*', kk, '', 0, k.sd - jS]);
      k.soal.push({ t: 'basi', nilai: k.pagu - jP });
    }
  });
  return { ta: Number(ta), bulan: bln, blnDetil: blnDetil, keg: keg, luar: luar, rinci: rinci, akunN: akunN, alok: alok, hilang: hilang };
}

A['sibuk.data'] = { roles: SIBUK_ROLES, fn: function (ctx, p) {
  if (!prop_('SIBUK_SPREADSHEET_ID')) return { siap: false };
  var ta = String(p.ta || setting_('TA_AKTIF', '2026'));
  if (!/^\d{4}$/.test(ta)) throw galat_('VALIDATION', 'Tahun anggaran tidak valid.');
  var m = modelSibuk_(ta), det = [], daftar = daftarTa_();
  Object.keys(m.rinci).sort().forEach(function (k) { Object.keys(m.rinci[k]).forEach(function (x) { var d = m.rinci[k][x]; det.push([d.k, d.a, d.d, d.n, d.pagu, d.sd, d.bagi]); }); });
  return {
    siap: true, ta: m.ta, bulan: m.bulan, blnDetil: m.blnDetil, terkunci: taTerkunci_().indexOf(ta) >= 0, daftarTa: daftar, bidang: BIDANG_SIBUK,
    unit: DB.all('MASTER_UNIT').map(function (u) { return { id: String(u.id), b: u.bidang, n: u.nama, pic: u.pic, kata: u.kata_kunci, bersama: u.bersama === 'YA', aktif: u.aktif !== 'TIDAK' }; }),
    keg: Object.keys(m.keg).sort().map(function (k) { var x = m.keg[k]; return { k: x.k, b: x.b, n: x.n, ro: x.ro, komp: x.komp, pagu: x.pagu, sd: x.sd, cara: x.cara, unit: x.unit, soal: x.soal }; }),
    det: det, luar: Object.keys(m.luar).sort().map(function (k) { var x = m.luar[k]; return { k: x.k, b: x.b, n: x.n, a: Object.keys(x.akun).sort() }; }), akunN: m.akunN, alok: m.alok, hilang: m.hilang, pos: posisi_(ta, m).map(function (x) { return [x.u, x.k, x.a, x.pagu, x.mut, x.up, x.ls, x.pk]; }),
    dbUrl: ctx.u.role === ROLES.SUPERADMIN ? 'https://docs.google.com/spreadsheets/d/' + prop_('SIBUK_SPREADSHEET_ID') + '/edit' : ''
  };
} };

/** Riwayat perubahan terbaru (100 baris). */
A['sibuk.log'] = { roles: SIBUK_ROLES, fn: function () {
  if (!prop_('SIBUK_SPREADSHEET_ID')) return [];
  return DB.all('LOG_SIBUK').slice(-100).reverse();
} };

// =========================== PEMBAGIAN PAGU ===========================
/**
 * p.items = [{ k, cara:'UTUH', unit }, { k, cara:'RINCI', rinci:[{ a, d, bagi:[[unit, nilai|null], …] }] }, { k, cara:'' }]
 * Pembagian lama kegiatan yang dikirim diganti seluruhnya; kegiatan lain tidak tersentuh.
 */
A['sibuk.paguSimpan'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  var ta = String(p.ta || ''), items = Array.isArray(p.items) ? p.items : [];
  if (!/^\d{4}$/.test(ta)) throw galat_('VALIDATION', 'Tahun anggaran tidak valid.');
  if (!items.length) throw galat_('VALIDATION', 'Tidak ada kegiatan yang dipilih.');
  return kunci_(function () {
    pastikanTaBuka_(ta);
    var m = modelSibuk_(ta), awal = sisa_(posisi_(ta, m));
    terapkanPagu_(ctx, ta, m, items);
    jagaPagu_(ta, modelSibuk_(ta), awal);   // unit yang pagunya sudah dipakai tidak boleh kehilangan pagu itu
    return { kegiatan: items.length };
  });
} };
function terapkanPagu_(ctx, ta, m, items) {
    var unit = {}, lama = {}, baru = [], ganti = {}, now = nowIso_();
    DB.all('MASTER_UNIT').forEach(function (u) { unit[u.id] = u; });
    DB.all('PAGU_UNIT').forEach(function (r) { if (String(r.ta) === ta) lama[r.sub_key + '|' + r.unit_id] = 1; });
    var cekUnit = function (id, kg) {
      var u = unit[id]; if (!u) throw galat_('VALIDATION', kg.n + ': pilih unit yang tersedia.');
      if (u.aktif === 'TIDAK' && !lama[kg.k + '|' + id]) throw galat_('VALIDATION', 'Unit ' + u.nama + ' sudah nonaktif.');
      return String(id);
    };
    var catat = [];
    items.forEach(function (it) {
      var kg = m.keg[it.k]; if (!kg) throw galat_('VALIDATION', 'Kegiatan ' + teks_(it.k, 20) + ' tidak ada di data SAKTI TA ' + ta + '.');
      if (ganti[kg.k]) throw galat_('VALIDATION', 'Kegiatan ' + kg.k + ' dikirim dua kali.');
      ganti[kg.k] = 1;
      var dasar = function (o) { o.ta = ta; o.sub_key = kg.k; o.oleh = ctx.u.email; o.waktu = now; baru.push(o); };
      if (it.cara === 'UTUH') {
        dasar({ akun: '', kode: '', uraian: kg.n, unit_id: cekUnit(it.unit, kg), nilai: '' });
        catat.push(kg.k + ' → ' + unit[it.unit].nama);
      } else if (it.cara === 'RINCI') {
        var dt = m.rinci[kg.k] || {}, lihat = {}, n = 0;
        if (!Object.keys(dt).length) throw galat_('VALIDATION', kg.n + ': rincian belanja belum ada. Impor laporan GLP039 sampai tingkat Akun dan Item.');
        (it.rinci || []).forEach(function (r) {
          var x = String(r.a) + '|' + String(r.d), d = dt[x], bagi = r.bagi || [];
          if (!d) throw galat_('VALIDATION', kg.n + ': rincian ' + teks_(r.d, 10) + ' tidak ada di laporan SAKTI terakhir. Muat ulang halaman.');
          if (lihat[x]) throw galat_('VALIDATION', d.n + ': rincian dikirim dua kali.'); lihat[x] = 1;
          if (!bagi.length) return;
          if (bagi.length === 1 && (bagi[0][1] === null || bagi[0][1] === undefined || bagi[0][1] === '')) {
            dasar({ akun: d.a, kode: d.d, uraian: d.n, unit_id: cekUnit(bagi[0][0], kg), nilai: '' });
          } else {
            var j = 0, u2 = {};
            bagi.forEach(function (b) {
              var v = Number(b[1]), id = cekUnit(b[0], kg);
              if (!(v > 0) || Math.round(v) !== v) throw galat_('VALIDATION', d.n + ': nilai setiap unit harus lebih dari nol, tanpa desimal.');
              if (u2[id]) throw galat_('VALIDATION', d.n + ': ' + unit[id].nama + ' dipilih dua kali.'); u2[id] = 1;
              j += v; dasar({ akun: d.a, kode: d.d, uraian: d.n, unit_id: id, nilai: v });
            });
            if (Math.abs(j - d.pagu) >= 1) throw galat_('VALIDATION', d.n + ': jumlah pembagian harus sama dengan pagu rincian.');
          }
          n++;
        });
        if (!n) throw galat_('VALIDATION', kg.n + ': belum ada rincian yang diberi unit.');
        catat.push(kg.k + ' → per rincian (' + n + ' dari ' + Object.keys(dt).length + ')');
      } else if (it.cara === '') catat.push(kg.k + ' → pembagian dihapus');
      else throw galat_('VALIDATION', 'Cara pembagian tidak dikenal.');
    });
    DB.ganti('PAGU_UNIT', DB.all('PAGU_UNIT').filter(function (r) { return !(String(r.ta) === ta && ganti[r.sub_key]); }).concat(baru));
    for (var i = 0; i < catat.length; i += 15) logSibuk_(ctx, ta, 'bagi_pagu', catat.length + ' kegiatan', catat.slice(i, i + 15).join('; '));
}

// =========================== MASTER UNIT ===========================
A['sibuk.unitSimpan'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  var f = {}, nama = teks_(p.nama, 80), bidang = teks_(p.bidang, 20), aktif = p.aktif === 'TIDAK' ? 'TIDAK' : 'YA';
  if (nama.length < 2) f.nama = 'Isi nama unit.';
  if (BIDANG_SIBUK.indexOf(bidang) < 0) f.bidang = 'Pilih bidang.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  return kunci_(function () {
    var semua = DB.all('MASTER_UNIT');
    if (semua.some(function (u) { return String(u.nama).toLowerCase() === nama.toLowerCase() && String(u.id) !== String(p.id || ''); })) throw galat_('VALIDATION', 'Nama unit sudah dipakai.', { nama: 'Sudah dipakai unit lain.' });
    var data = { bidang: bidang, nama: nama, pic: teks_(p.pic, 80), kata_kunci: teks_(p.kata, 300), aktif: aktif, updated_at: nowIso_() };
    if (p.id) {
      var u = DB.get('MASTER_UNIT', p.id); if (!u) throw galat_('NOT_FOUND', 'Unit tidak ditemukan.');
      if (aktif === 'TIDAK') {
        if (u.bersama === 'YA') throw galat_('VALIDATION', 'Unit bersama tidak dapat dinonaktifkan.', { aktif: 'Unit bersama harus tetap aktif.' });
        var kunci = taTerkunci_(), pakai = {};
        DB.all('PAGU_UNIT').forEach(function (r) { if (String(r.unit_id) === String(p.id) && kunci.indexOf(String(r.ta)) < 0) pakai[r.sub_key] = 1; });
        var n = Object.keys(pakai).length;
        if (n) throw galat_('VALIDATION', 'Unit masih memegang pagu ' + n + ' kegiatan di tahun yang terbuka. Pindahkan dulu di Pagu Unit.', { aktif: 'Masih dipakai ' + n + ' kegiatan.' });
      }
      DB.update('MASTER_UNIT', p.id, data);
      logSibuk_(ctx, '', 'ubah_unit', nama, u.nama !== nama ? 'Nama lama: ' + u.nama : (u.aktif !== aktif ? 'Status: ' + (aktif === 'YA' ? 'aktif' : 'nonaktif') : ''));
    } else {
      data.id = idPendek_(); data.bersama = '';
      DB.insert('MASTER_UNIT', [data]); logSibuk_(ctx, '', 'tambah_unit', nama, bidang);
    }
    return { id: p.id || data.id };
  });
} };

// =========================== BUKA / KUNCI TAHUN ANGGARAN (Super Admin) ===========================
A['sibuk.taAtur'] = { roles: [ROLES.SUPERADMIN], tulis: true, fn: function (ctx, p) {
  var ta = String(p.ta || ''), aksi = String(p.aksi || ''), alasan = teks_(p.alasan, 300);
  if (!/^20\d{2}$/.test(ta)) throw galat_('VALIDATION', 'Isi tahun 4 digit.', { ta: 'Contoh: 2027.' });
  if (['tambah', 'kunci', 'buka'].indexOf(aksi) < 0) throw galat_('VALIDATION', 'Tindakan tidak dikenal.');
  if (aksi === 'buka' && alasan.length < 5) throw galat_('VALIDATION', 'Alasan wajib diisi.', { alasan: 'Tulis alasan membuka kunci.' });
  return kunci_(function () {
    var ada = daftarTa_().some(function (x) { return String(x.ta) === ta; }), kunci = taTerkunci_(), t = kunci.indexOf(ta) >= 0;
    if (aksi === 'tambah') { if (ada) throw galat_('VALIDATION', 'Tahun ' + ta + ' sudah ada.', { ta: 'Sudah ada.' }); }
    else if (!ada) throw galat_('NOT_FOUND', 'Tahun ' + ta + ' tidak ditemukan.');
    if (aksi === 'kunci') {
      if (t) throw galat_('VALIDATION', 'Tahun ' + ta + ' sudah terkunci.');
      var kk = kasUp_(ta), sisaKerja = [];
      if (kk.nPk) sisaKerja.push(kk.nPk + ' panjar belum selesai SPJ'); if (kk.nGup) sisaKerja.push(kk.nGup + ' pengajuan GUP belum cair'); if (kk.nBelum) sisaKerja.push(kk.nBelum + ' bukti UP belum diajukan GUP');
      if (sisaKerja.length && alasan.length < 5) throw galat_('VALIDATION', 'Masih ada ' + sisaKerja.join(', ') + '. Selesaikan dulu, atau isi alasan bila tetap ingin mengunci.', { alasan: 'Alasan wajib karena masih ada yang belum selesai.' });
      setProp_('SIBUK_TA_TERKUNCI', kunci.concat([ta]).join(','));
    }
    if (aksi === 'buka') { if (!t) throw galat_('VALIDATION', 'Tahun ' + ta + ' tidak terkunci.'); setProp_('SIBUK_TA_TERKUNCI', kunci.filter(function (x) { return x !== ta; }).join(',')); }
    var row = { ta: ta, status: aksi === 'kunci' ? 'Terkunci' : 'Terbuka', oleh: ctx.u.email, waktu: nowIso_(), alasan: alasan };
    if (DB.get('STATUS_TA', ta, 'ta')) DB.update('STATUS_TA', ta, row, 'ta'); else DB.insert('STATUS_TA', [row]);
    logSibuk_(ctx, ta, aksi + '_ta', 'TA ' + ta, alasan); audit_(ctx, aksi + '_ta', 'SIBUK', { ta: ta });
    return row;
  });
} };

// ============================================================================================
// BAGIAN 2 — TRANSAKSI, PANJAR, GUP, KAS UP
// ============================================================================================
/**
 * Neraca kas UP (selalu berlaku, diuji otomatis):
 *   besaran UP = kas di tangan + panjar belum SPJ + bukti UP yang belum cair GUP-nya
 * Kas tidak disimpan sebagai angka; selalu dihitung dari mutasinya.
 */
var STATUS_LS = ['Pengajuan', 'Verifikasi PPK', 'SPM', 'SP2D'];

function konf_() {
  var o = {}; KONF_SIBUK.forEach(function (r) { o[r[0]] = r[1]; });
  DB.all('KONFIGURASI').forEach(function (r) { if (o[r.key] !== undefined) o[r.key] = String(r.value == null ? '' : r.value); });
  return o;
}
function kt_(r) { return String(r.kantong || (r.jalur === 'LS' ? 'LS RM' : 'UP RM')); }
function pilihKantong_(v, daftar) { v = String(v || ''); if (daftar.indexOf(v) < 0) throw galat_('VALIDATION', 'Pilih kas atau sumber dana.', { kantong: 'Pilih salah satu.' }); return v; }
function barisTa_(t, ta) { return DB.all(t).filter(function (r) { return String(r.ta) === String(ta); }); }
function trxAktif_(ta) { return barisTa_('TRANSAKSI', ta).filter(function (r) { return r.status !== 'Batal'; }); }

/** Panjar + jumlah SPJ-nya. sisa = uang yang masih harus dipertanggungjawabkan. */
function panjar_(ta) {
  var spj = {}; trxAktif_(ta).forEach(function (t) { if (t.pk_id) spj[t.pk_id] = (spj[t.pk_id] || 0) + angka_(t.bruto); });
  return barisTa_('PANJAR', ta).map(function (r) { var s = spj[r.id] || 0; return { r: r, spj: s, sisa: r.batal === 'YA' ? 0 : angka_(r.nilai) - s - angka_(r.kembali) }; });
}

/** Posisi pagu per unit × kegiatan × akun: pagu SAKTI, mutasi, terpakai UP, LS, dan tertahan panjar. */
function posisi_(ta, m) {
  var o = {}, g = function (u, k, a) { var x = u + '|' + k + '|' + a; return o[x] || (o[x] = { u: String(u), k: k, a: String(a), pagu: 0, mut: 0, up: 0, ls: 0, pk: 0 }); };
  m.alok.forEach(function (x) { if (x[0] && x[0] !== '*') g(x[0], x[1], x[2]).pagu += x[3]; });
  barisTa_('MUTASI_PAGU', ta).forEach(function (r) { g(r.dari_unit, r.sub_key, r.akun).mut -= angka_(r.nilai); g(r.ke_unit, r.sub_key, r.akun).mut += angka_(r.nilai); });
  trxAktif_(ta).forEach(function (t) { if (t.unit_id) g(t.unit_id, t.sub_key, t.akun)[t.jalur === 'LS' ? 'ls' : 'up'] += angka_(t.bruto); });
  panjar_(ta).forEach(function (p) { if (p.sisa && p.r.unit_id) g(p.r.unit_id, p.r.sub_key, p.r.akun).pk += p.sisa; });
  return Object.keys(o).map(function (x) { return o[x]; });
}
function sisa_(pos) { var o = {}; pos.forEach(function (x) { o[x.u + '|' + x.k + '|' + x.a] = x.pagu + x.mut - x.up - x.ls - x.pk; }); return o; }
/** Tolak bila ada sisa pagu yang menjadi (lebih) negatif dibanding sebelum perubahan. */
function jagaPagu_(ta, m, awal) {
  posisi_(ta, m).forEach(function (x) {
    var s = x.pagu + x.mut - x.up - x.ls - x.pk, w = awal[x.u + '|' + x.k + '|' + x.a] || 0;
    if (s < -0.5 && s < w - 0.5) {
      var u = DB.get('MASTER_UNIT', x.u), kg = m.keg[x.k];
      throw galat_('PAGU_KURANG', 'Pagu ' + (u ? u.nama : 'unit') + ' untuk ' + (kg ? kg.n : x.k) + ' akun ' + (x.a || '-') + ' tidak cukup. Tersedia ' + rupiah_(Math.max(0, w)) + ', kurang ' + rupiah_(Math.min(-s, w - s)) + '.', { bruto: 'Melebihi sisa pagu.', nilai: 'Melebihi sisa pagu.' });
    }
  });
}
function rupiah_(n) { return 'Rp ' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

/** Kas satu kantong, atau jumlah semua kantong bila kt kosong. `masuk` = uang yang benar-benar diterima saat GUP cair (boleh berbeda dari nilai SPJ). */
function kasUp_(ta, kt) {
  var o = { modal: 0, kas: 0, belum: 0, proses: 0, panjar: 0, nBelum: 0, nPk: 0, nGup: 0 }, ini = function (r) { return !kt || kt_(r) === kt; };
  barisTa_('MODAL_UP', ta).forEach(function (r) { if (ini(r)) o.modal += angka_(r.nilai); });
  o.kas = o.modal;
  barisTa_('PENGAJUAN_GUP', ta).forEach(function (r) { if (!ini(r)) return; if (r.status === 'Cair') { var v = masukGup_(r); o.kas += v; o.modal += v - angka_(r.total); } if (r.status === 'Proses') o.nGup++; });
  trxAktif_(ta).forEach(function (t) {
    if (t.jalur !== 'UP' || !ini(t)) return; var v = angka_(t.bruto);
    if (!t.pk_id) o.kas -= v;
    if (t.status === 'Belum GUP') { o.belum += v; o.nBelum++; } else if (t.status === 'Proses GUP') o.proses += v;
  });
  panjar_(ta).forEach(function (p) { if (p.r.batal === 'YA' || !ini(p.r)) return; o.kas -= angka_(p.r.nilai) - angka_(p.r.kembali); o.panjar += p.sisa; if (p.sisa > 0) o.nPk++; });
  return o;
}
function masukGup_(r) { return r.masuk === '' || r.masuk == null ? angka_(r.total) : angka_(r.masuk); }
function semuaKas_(ta) { var o = {}; KANTONG_KAS.forEach(function (k) { o[k] = kasUp_(ta, k).kas; }); return o; }
/** Tolak bila kas salah satu kantong menjadi (lebih) negatif dibanding sebelum perubahan. */
function jagaKas_(ta, awal) {
  var kini = semuaKas_(ta);
  KANTONG_KAS.forEach(function (k) { if (kini[k] < -0.5 && kini[k] < awal[k] - 0.5) throw galat_('KAS_KURANG', 'Kas ' + k + ' tidak cukup. Tersedia ' + rupiah_(Math.max(0, awal[k])) + '.', { bruto: 'Melebihi sisa kas ' + k + '.', nilai: 'Melebihi sisa kas ' + k + '.' }); });
}
function batchAktif_(ta, kt) { return barisTa_('BATCH_UP', ta).filter(function (b) { return !b.tgl_tutup && kt_(b) === kt; }).sort(function (a, b) { return Number(b.urut) - Number(a.urut); })[0] || null; }
function kodeBatch_(ta, kt, n) { return kt.replace(' ', '-') + '-' + ta + '-' + ('0' + n).slice(-2); }
function bukaBatch_(ta, kt, tgl) {
  var n = barisTa_('BATCH_UP', ta).reduce(function (a, b) { return kt_(b) === kt ? Math.max(a, Number(b.urut)) : a; }, 0) + 1;
  var b = { id: idPendek_(), ta: ta, urut: n, kode: kodeBatch_(ta, kt, n), tgl_mulai: tgl, kas_awal: kasUp_(ta, kt).kas, tgl_tutup: '', kantong: kt };
  DB.insert('BATCH_UP', [b]); return b;
}
function wajibBatch_(ta, kt) { var b = batchAktif_(ta, kt); if (!b) throw galat_('VALIDATION', 'Kas ' + kt + ' tahun ' + ta + ' belum dibuka. Buka dulu di Revolving & GUP.', { kantong: 'Kas ini belum dibuka.' }); return b; }

// ---------------------- validasi kecil ----------------------
function hariIni_() { return nowIso_().slice(0, 10); }
function tgl_(v, ta, kol) {
  var s = String(v || ''), p = s.split('-').map(Number), d = new Date(Date.UTC(p[0], p[1] - 1, p[2])), f = {};
  var pesan = !/^\d{4}-\d{2}-\d{2}$/.test(s) || d.getUTCDate() !== p[2] || d.getUTCMonth() !== p[1] - 1 ? 'Tanggal tidak valid.' : String(p[0]) !== String(ta) ? 'Tanggal harus di tahun ' + ta + '.' : s > hariIni_() ? 'Tanggal belum terjadi.' : '';
  if (pesan) { f[kol || 'tanggal'] = pesan; throw galat_('VALIDATION', pesan, f); }
  return s;
}
function uang_(v, kol, nama) { var n = Number(v), f = {}; if (!(n > 0) || Math.round(n) !== n || n > 1e12) { f[kol] = nama + ' harus lebih dari nol, tanpa desimal.'; throw galat_('VALIDATION', f[kol], f); } return n; }
function alasan_(v) { var s = teks_(v, 300); if (s.length < 5) throw galat_('VALIDATION', 'Alasan wajib diisi.', { alasan: 'Tulis alasannya, minimal 5 huruf.' }); return s; }
function libur_(s) { var o = {}; String(s || '').split(/[\s,;]+/).forEach(function (x) { if (/^\d{4}-\d{2}-\d{2}$/.test(x)) o[x] = 1; }); return o; }
/** n hari kerja setelah tanggal (Sabtu, Minggu, dan tanggal libur di pengaturan dilewati). */
function hariKerja_(tgl, n, libur) {
  var p = tgl.split('-').map(Number), d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  while (n > 0) { d.setUTCDate(d.getUTCDate() + 1); var w = d.getUTCDay(), s = d.toISOString().slice(0, 10); if (w !== 0 && w !== 6 && !libur[s]) n--; }
  return d.toISOString().slice(0, 10);
}
function nomor_(tab, ta, format, tgl) {
  var n = barisTa_(tab, ta).reduce(function (a, r) { return Math.max(a, Number(r.urut) || 0); }, 0) + 1, rom = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];
  return { urut: n, no: String(format).replace('{no}', ('00' + n).slice(-Math.max(3, String(n).length))).replace('{ta}', ta).replace('{bulan}', rom[Number(tgl.slice(5, 7)) - 1]) };
}
/** Bungkus semua aksi tulis bagian 2: kunci server, TA terbuka, lalu pagu dan kas diperiksa ulang sesudah perubahan. */
function tulisSibuk_(ctx, p, fn) {
  var ta = String((p && p.ta) || ''); if (!/^\d{4}$/.test(ta)) throw galat_('VALIDATION', 'Tahun anggaran tidak valid.');
  return kunci_(function () {
    pastikanTaBuka_(ta);
    var m = modelSibuk_(ta), awal = sisa_(posisi_(ta, m)), kas = semuaKas_(ta), hasil = fn(ta, m, konf_());
    jagaPagu_(ta, m, awal); jagaKas_(ta, kas);
    return hasil;
  });
}
function ambilTa_(tab, id, ta, nama) { var r = DB.get(tab, id); if (!r || String(r.ta) !== ta) throw galat_('NOT_FOUND', nama + ' tidak ditemukan. Muat ulang halaman.'); return r; }
function pos3_(p, m) {
  var f = {}, u = DB.get('MASTER_UNIT', p.unit_id), k = m.keg[p.sub_key], a = String(p.akun || '');
  if (p.unit_id === 'LUAR' || p.unit_id === '') {   // kegiatan bidang lain yang dibayar dari kas AAKK: tanpa pagu unit
    var l = m.luar[p.sub_key]; if (p.unit_id === '' && !l) f.unit_id = 'Pilih unit.'; else if (!l) f.sub_key = 'Pilih kegiatan.'; else if (!l.akun[a]) f.akun = 'Pilih akun.';
    if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
    return { unit_id: '', sub_key: l.k, akun: a };
  }
  if (!u) f.unit_id = 'Pilih unit.'; if (!k) f.sub_key = 'Pilih kegiatan.'; if (!/^\d{6}$/.test(a) || (k && !k.akun[a])) f.akun = 'Pilih akun.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  return { unit_id: String(u.id), sub_key: k.k, akun: a };
}

// ---------------------- BACA ----------------------
A['sibuk.kas'] = { roles: SIBUK_ROLES, fn: function (ctx, p) {
  if (!prop_('SIBUK_SPREADSHEET_ID')) return { siap: false };
  var ta = String(p.ta || setting_('TA_AKTIF', '2026')), pj = {};
  barisTa_('TRANSAKSI_PAJAK', ta).forEach(function (r) { (pj[r.trx_id] = pj[r.trx_id] || []).push([String(r.jenis_id), r.nama, angka_(r.tarif), angka_(r.nilai)]); });
  return {
    siap: true, ta: Number(ta), konf: konf_(), kas: kasUp_(ta), hari: hariIni_(), kantong: KANTONG_KAS, kantongLs: KANTONG_LS,
    kt: KANTONG_KAS.map(function (k) { var b = batchAktif_(ta, k), o = kasUp_(ta, k); o.id = k; o.batch = b ? { kode: b.kode, mulai: b.tgl_mulai, awal: angka_(b.kas_awal) } : null; return o; }).filter(function (o) { return o.batch; }),
    impor: ringkasImpor_(ta), semuaBatch: barisTa_('BATCH_UP', ta).map(function (b) { return { id: b.id, kt: kt_(b), i: Number(b.urut), kode: b.kode, mulai: b.tgl_mulai, tutup: b.tgl_tutup, awal: angka_(b.kas_awal), im: b.impor || '' }; }).sort(function (a, z) { return a.kt === z.kt ? a.i - z.i : a.kt < z.kt ? -1 : 1; }),
    pajak: DB.all('JENIS_PAJAK').map(function (r) { return { id: String(r.id), n: r.nama, t: angka_(r.tarif), d: r.dasar, ket: r.keterangan, aktif: r.aktif !== 'TIDAK' }; }),
    trx: barisTa_('TRANSAKSI', ta).map(function (t) {
      return { id: t.id, no: t.no_bukti, tgl: t.tanggal, j: t.jalur, u: String(t.unit_id), k: t.sub_key, a: String(t.akun), n: t.uraian, p: t.penerima, br: angka_(t.bruto), pj: angka_(t.pajak), nt: angka_(t.neto), s: t.status, g: t.gup_id, pk: t.pk_id, bl: t.balik_id, ref: t.no_ref, f: t.file_id ? t.file_nama : '', al: t.alasan, o: t.oleh, w: t.waktu, kt: kt_(t), im: t.impor || '', c: t.catatan || '', b: t.batch_id || '', x: pj[t.id] || [] };
    }).sort(function (a, z) { return a.tgl < z.tgl ? 1 : a.tgl > z.tgl ? -1 : a.w < z.w ? 1 : -1; }),
    pk: panjar_(ta).map(function (x) { var r = x.r; return { id: r.id, no: r.no_pk, tgl: r.tanggal, u: String(r.unit_id), k: r.sub_key, a: String(r.akun), n: r.uraian, p: r.penerima, v: angka_(r.nilai), kb: angka_(r.kembali), spj: x.spj, sisa: x.sisa, batas: r.batas_spj, batal: r.batal === 'YA', al: r.alasan, kt: kt_(r), b: r.batch_id }; }).reverse(),
    gup: barisTa_('PENGAJUAN_GUP', ta).map(function (r) { return { id: r.id, no: r.no_gup, tgl: r.tanggal, n: angka_(r.jumlah), v: angka_(r.total), s: r.status, cair: r.tgl_cair, ref: r.no_sp2d, al: r.alasan, kt: kt_(r), msk: masukGup_(r), b: r.batch_id }; }).reverse(),
    modal: barisTa_('MODAL_UP', ta).map(function (r) { return { tgl: r.tanggal, v: angka_(r.nilai), n: r.keterangan, o: r.oleh, kt: kt_(r), im: r.impor || '' }; }).reverse(),
    mutasi: barisTa_('MUTASI_PAGU', ta).map(function (r) { return { k: r.sub_key, a: String(r.akun), d: String(r.dari_unit), ke: String(r.ke_unit), v: angka_(r.nilai), al: r.alasan, o: r.oleh, w: r.waktu }; }).reverse(),
    saldo: barisTa_('SALDO_KAS', ta).map(function (r) { return { tgl: r.tanggal, bank: angka_(r.bank), tunai: angka_(r.tunai), pj: angka_(r.pajak_belum_setor), buku: angka_(r.buku), sel: angka_(r.selisih), n: r.catatan, o: r.oleh, kt: r.kantong || '' }; }).slice(-12).reverse()
  };
} };

// ---------------------- KAS UP ----------------------
/** Membuka kas satu kantong. Nilai bawaan ada di pengaturan, tetapi bisa diganti saat membuka. */
A['sibuk.upBuka'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var kt = pilihKantong_(p.kantong, KANTONG_KAS); if (batchAktif_(ta, kt)) throw galat_('VALIDATION', 'Kas ' + kt + ' tahun ' + ta + ' sudah dibuka.', { kantong: 'Sudah dibuka.' });
    var v = uang_(p.nilai, 'nilai', 'Uang masuk'), tgl = tgl_(p.tanggal, ta);
    DB.insert('MODAL_UP', [{ id: uuid_(), ta: ta, tanggal: tgl, nilai: v, keterangan: 'Kas awal', oleh: ctx.u.email, waktu: nowIso_(), kantong: kt }]);
    var b = bukaBatch_(ta, kt, tgl); logSibuk_(ctx, ta, 'buka_up', b.kode, rupiah_(v)); return { kode: b.kode };
  });
} };
/** Menambah/mengurangi besaran UP (termasuk pengembalian sisa UP akhir tahun). Hanya Super Admin. */
A['sibuk.upUbah'] = { roles: [ROLES.SUPERADMIN], tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var kt = pilihKantong_(p.kantong, KANTONG_KAS); wajibBatch_(ta, kt);
    var v = uang_(p.nilai, 'nilai', 'Nilai') * (p.arah === 'kurang' ? -1 : 1), al = alasan_(p.alasan);
    DB.insert('MODAL_UP', [{ id: uuid_(), ta: ta, tanggal: tgl_(p.tanggal, ta), nilai: v, keterangan: al, oleh: ctx.u.email, waktu: nowIso_(), kantong: kt }]);
    logSibuk_(ctx, ta, 'ubah_up', kt + (v < 0 ? ' kurang ' : ' tambah ') + rupiah_(Math.abs(v)), al); return { ok: 1 };
  });
} };
A['sibuk.saldoSimpan'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var n = function (k) { var v = Number(p[k] || 0), f = {}; if (!(v >= 0) || Math.round(v) !== v) { f[k] = 'Isi angka, minimal nol.'; throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f); } return v; };
    var kt = p.kantong ? pilihKantong_(p.kantong, KANTONG_KAS) : '';
    var r = { id: uuid_(), ta: ta, kantong: kt, tanggal: tgl_(p.tanggal, ta), bank: n('bank'), tunai: n('tunai'), pajak_belum_setor: n('pajak'), buku: kasUp_(ta, kt).kas, catatan: teks_(p.catatan, 300), oleh: ctx.u.email, waktu: nowIso_() };
    r.selisih = r.bank + r.tunai - r.pajak_belum_setor - r.buku;
    DB.insert('SALDO_KAS', [r]); logSibuk_(ctx, ta, 'cek_kas', (kt || 'Semua kas') + ' ' + r.tanggal, 'Selisih ' + (r.selisih < 0 ? '-' : '') + rupiah_(Math.abs(r.selisih))); return { selisih: r.selisih };
  });
} };

// ---------------------- TRANSAKSI UP / LS / SPJ PANJAR ----------------------
A['sibuk.trxSimpan'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta, m, K) {
    var lama = p.id ? ambilTa_('TRANSAKSI', p.id, ta, 'Transaksi') : null, pk = null, f = {};
    if (lama) {
      if (lama.balik_id) throw galat_('VALIDATION', 'Transaksi ini terkait pembalik dan tidak dapat diubah.');
      if (lama.status !== 'Belum GUP' && (lama.jalur !== 'LS' || lama.status === 'SP2D' || lama.status === 'Batal')) throw galat_('VALIDATION', 'Transaksi berstatus ' + lama.status + ' tidak dapat diubah.');
    }
    var pkId = lama ? lama.pk_id : p.pk_id;
    if (pkId) {
      pk = panjar_(ta).filter(function (x) { return x.r.id === pkId; })[0]; if (!pk || pk.r.batal === 'YA') throw galat_('NOT_FOUND', 'Panjar tidak ditemukan.');
      p.unit_id = pk.r.unit_id; p.sub_key = pk.r.sub_key;
    }
    var jalur = lama ? lama.jalur : pk ? 'UP' : p.jalur; if (jalur !== 'UP' && jalur !== 'LS') throw galat_('VALIDATION', 'Pilih jalur pembayaran.', { jalur: 'Pilih UP atau LS.' });
    var kt = lama ? kt_(lama) : pk ? kt_(pk.r) : pilihKantong_(p.kantong, jalur === 'LS' ? KANTONG_LS : KANTONG_KAS), lamaPj = {};
    if (lama) DB.all('TRANSAKSI_PAJAK').forEach(function (r) { if (r.trx_id === lama.id) lamaPj[r.jenis_id] = { id: r.jenis_id, nama: r.nama, tarif: r.tarif, dasar: r.dasar }; });
    var o = pos3_(p, m); o.tanggal = tgl_(p.tanggal, ta); o.uraian = teks_(p.uraian, 300); o.penerima = teks_(p.penerima, 120);
    if (o.uraian.length < 5) f.uraian = 'Tulis uraian pembayaran.'; if (o.penerima.length < 3) f.penerima = 'Isi nama penerima.';
    if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
    o.bruto = uang_(p.bruto, 'bruto', 'Nilai bruto');
    if (jalur === 'UP' && Number(K.BATAS_UP) > 0 && o.bruto > Number(K.BATAS_UP)) throw galat_('VALIDATION', 'Pembayaran UP ke satu penerima dibatasi ' + rupiah_(Number(K.BATAS_UP)) + '. Gunakan jalur LS.', { bruto: 'Melebihi batas ' + rupiah_(Number(K.BATAS_UP)) + '.' });
    if (pk && o.tanggal < pk.r.tanggal) throw galat_('VALIDATION', 'Tanggal SPJ tidak boleh sebelum tanggal panjar.', { tanggal: 'Panjar cair ' + pk.r.tanggal + '.' });
    var ada = {}, pajak = 0, rinci = (p.pajak || []).map(function (x) {
      var j = DB.get('JENIS_PAJAK', x.id) || lamaPj[x.id], v = Number(x.nilai); if (!j || (j.aktif === 'TIDAK' && !lama)) throw galat_('VALIDATION', 'Jenis pajak tidak tersedia.');
      if (ada[x.id]) throw galat_('VALIDATION', j.nama + ' dipilih dua kali.'); ada[x.id] = 1;
      if (!(v >= 0) || Math.round(v) !== v) throw galat_('VALIDATION', 'Nilai ' + j.nama + ' harus angka tanpa desimal.');
      pajak += v; return { ta: ta, jenis_id: j.id, nama: j.nama, tarif: j.tarif, dasar: j.dasar, nilai: v };
    });
    if (pajak >= o.bruto) throw galat_('VALIDATION', 'Jumlah pajak harus lebih kecil daripada nilai bruto.', { bruto: 'Lebih kecil daripada pajaknya.' });
    o.pajak = pajak; o.neto = o.bruto - pajak;
    if (!lama && !p.yakin) {
      var kembar = trxAktif_(ta).filter(function (t) { return t.jalur === jalur && t.tanggal === o.tanggal && t.sub_key === o.sub_key && String(t.akun) === o.akun && angka_(t.bruto) === o.bruto && String(t.penerima).toLowerCase() === o.penerima.toLowerCase(); })[0];
      if (kembar) throw galat_('MUNGKIN_GANDA', 'Sudah ada ' + kembar.no_bukti + ' dengan tanggal, penerima, akun, dan nilai yang sama.');
    }
    var id = lama ? lama.id : uuid_();
    if (lama) {
      var beda = ['tanggal', 'unit_id', 'sub_key', 'akun', 'uraian', 'penerima', 'bruto', 'pajak'].filter(function (k) { return String(lama[k]) !== String(o[k]); }).map(function (k) { return k + ': ' + lama[k] + ' → ' + o[k]; });
      o.diubah = nowIso_(); DB.update('TRANSAKSI', id, o); DB.hapusJika('TRANSAKSI_PAJAK', function (r) { return r.trx_id === id; });
      logSibuk_(ctx, ta, 'ubah_trx', lama.no_bukti, beda.join('; '));
    } else {
      var b = jalur === 'UP' ? wajibBatch_(ta, kt) : null;
      var no = nomor_('TRANSAKSI', ta, K.FORMAT_KWITANSI, o.tanggal);
      o.id = id; o.ta = ta; o.urut = no.urut; o.no_bukti = no.no; o.jalur = jalur; o.kantong = kt; o.batch_id = b ? b.id : ''; o.status = jalur === 'UP' ? 'Belum GUP' : STATUS_LS[0]; o.pk_id = pk ? pk.r.id : ''; o.oleh = ctx.u.email; o.waktu = nowIso_();
      DB.insert('TRANSAKSI', [o]); logSibuk_(ctx, ta, 'tambah_trx', o.no_bukti, kt + ' ' + rupiah_(o.bruto) + ' · ' + o.penerima);
    }
    if (rinci.length) DB.insert('TRANSAKSI_PAJAK', rinci.map(function (r) { r.trx_id = id; return r; }));
    if (pk) { var x2 = panjar_(ta).filter(function (x) { return x.r.id === pk.r.id; })[0]; if (x2.sisa < 0) throw galat_('VALIDATION', 'SPJ melebihi sisa panjar. Kelebihannya dicatat sebagai transaksi UP biasa.', { bruto: 'Sisa panjar ' + rupiah_(x2.sisa + o.bruto) + '.' }); }
    return { id: id, no: lama ? lama.no_bukti : o.no_bukti };
  });
} };

A['sibuk.trxBatal'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var t = ambilTa_('TRANSAKSI', p.id, ta, 'Transaksi'), al = alasan_(p.alasan);
    if (t.balik_id || (t.status !== 'Belum GUP' && (t.jalur !== 'LS' || t.status === 'SP2D' || t.status === 'Batal'))) throw galat_('VALIDATION', 'Transaksi ini tidak dapat dibatalkan. Gunakan transaksi pembalik.');
    DB.update('TRANSAKSI', t.id, { status: 'Batal', alasan: al, diubah: nowIso_() }); logSibuk_(ctx, ta, 'batal_trx', t.no_bukti, al); return { no: t.no_bukti };
  });
} };
/** Koreksi transaksi final: baris baru bernilai negatif. UP → uang kembali ke kas, mengurangi GUP berikutnya. */
A['sibuk.trxBalik'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta, m, K) {
    var t = ambilTa_('TRANSAKSI', p.id, ta, 'Transaksi'), al = alasan_(p.alasan), tgl = tgl_(p.tanggal, ta);
    if (t.balik_id) throw galat_('VALIDATION', 'Transaksi ini sudah dibalik atau merupakan pembalik.');
    if (t.status !== 'Cair' && t.status !== 'SP2D') throw galat_('VALIDATION', 'Pembalik hanya untuk transaksi yang sudah cair atau SP2D.');
    if (tgl < t.tanggal) throw galat_('VALIDATION', 'Tanggal pembalik tidak boleh sebelum transaksinya.', { tanggal: 'Paling awal ' + t.tanggal + '.' });
    if (t.impor === 'SALDO') throw galat_('VALIDATION', 'Saldo awal SAKTI tidak dibalik. Hitung ulang di Cek SAKTI.');
    var no = nomor_('TRANSAKSI', ta, K.FORMAT_KWITANSI, tgl), b = t.jalur === 'UP' ? wajibBatch_(ta, kt_(t)) : null, id = uuid_();
    DB.insert('TRANSAKSI', [{ id: id, ta: ta, urut: no.urut, no_bukti: no.no, tanggal: tgl, jalur: t.jalur, kantong: kt_(t), batch_id: b ? b.id : '', unit_id: t.unit_id, sub_key: t.sub_key, akun: t.akun, uraian: teks_('Pembalik ' + t.no_bukti + ': ' + t.uraian, 300), penerima: t.penerima, bruto: -angka_(t.bruto), pajak: -angka_(t.pajak), neto: -angka_(t.neto), status: t.jalur === 'UP' ? 'Belum GUP' : 'SP2D', balik_id: t.id, alasan: al, oleh: ctx.u.email, waktu: nowIso_() }]);
    var pj = DB.all('TRANSAKSI_PAJAK').filter(function (r) { return r.trx_id === t.id; }).map(function (r) { return { trx_id: id, ta: ta, jenis_id: r.jenis_id, nama: r.nama, tarif: r.tarif, dasar: r.dasar, nilai: -angka_(r.nilai) }; });
    if (pj.length) DB.insert('TRANSAKSI_PAJAK', pj);
    DB.update('TRANSAKSI', t.id, { balik_id: id }); logSibuk_(ctx, ta, 'balik_trx', t.no_bukti + ' → ' + no.no, al); return { no: no.no };
  });
} };
A['sibuk.lsStatus'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var t = ambilTa_('TRANSAKSI', p.id, ta, 'Transaksi'), s = String(p.status || ''), ref = teks_(p.no_ref, 60);
    if (t.jalur !== 'LS' || STATUS_LS.indexOf(t.status) < 0) throw galat_('VALIDATION', 'Status hanya diubah untuk transaksi LS.');
    if (t.status === 'SP2D') throw galat_('VALIDATION', 'Transaksi sudah SP2D dan tidak dapat diubah.');
    if (STATUS_LS.indexOf(s) < 0) throw galat_('VALIDATION', 'Pilih status.', { status: 'Pilih status.' });
    if (s === 'SP2D' && ref.length < 5) throw galat_('VALIDATION', 'Nomor SP2D wajib diisi.', { no_ref: 'Isi nomor SP2D.' });
    DB.update('TRANSAKSI', t.id, { status: s, no_ref: ref || t.no_ref, diubah: nowIso_() }); logSibuk_(ctx, ta, 'status_ls', t.no_bukti, t.status + ' → ' + s + (ref ? ' (' + ref + ')' : '')); return { ok: 1 };
  });
} };

// ---------------------- BUKTI (Drive privat) ----------------------
A['sibuk.buktiUnggah'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  var ta = String(p.ta || ''), mime = String(p.mime || ''), data = String(p.data || ''), byte = Math.floor(data.length * 3 / 4);
  if (!MIME_BOLEH[mime]) throw galat_('VALIDATION', 'Hanya PDF, JPG, atau PNG.', { berkas: 'Format tidak didukung.' });
  if (!data || byte > MAKS_UNGGAH_BYTE + 3) throw galat_('VALIDATION', data ? 'Ukuran berkas maksimal 10 MB.' : 'Pilih berkas.', { berkas: data ? 'Maksimal 10 MB.' : 'Pilih berkas.' });
  pastikanTaBuka_(ta);
  var t0 = ambilTa_('TRANSAKSI', p.id, ta, 'Transaksi'), b = t0.batch_id ? DB.get('BATCH_UP', t0.batch_id) : null, nama = String(t0.no_bukti).replace(/[^A-Za-z0-9]+/g, '-') + '.' + MIME_BOLEH[mime];
  var folder = anakFolder_(anakFolder_(DriveApp.getFolderById(prop_('SIBUK_FOLDER_ID')), 'TA ' + ta), b ? b.kode : 'LS');
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(data), mime, nama)), buang = '';
  try {
    kunci_(function () {
      pastikanTaBuka_(ta);
      var t = ambilTa_('TRANSAKSI', p.id, ta, 'Transaksi');
      if (t.file_id && (t.status === 'Cair' || t.status === 'Proses GUP' || t.status === 'SP2D')) throw galat_('VALIDATION', 'Bukti transaksi berstatus ' + t.status + ' tidak dapat diganti.');
      buang = t.file_id; DB.update('TRANSAKSI', t.id, { file_id: file.getId(), file_nama: nama, file_mime: mime }); logSibuk_(ctx, ta, 'unggah_bukti', t.no_bukti, buang ? 'Mengganti bukti lama' : nama);
    });
  } catch (e) { try { file.setTrashed(true); } catch (x) { } throw e; }
  if (buang) try { DriveApp.getFileById(buang).setTrashed(true); } catch (x) { }
  return { nama: nama };
} };
A['sibuk.buktiAmbil'] = { roles: SIBUK_ROLES, fn: function (ctx, p) {
  var t = DB.get('TRANSAKSI', p.id); if (!t || !t.file_id) throw galat_('NOT_FOUND', 'Bukti belum diunggah.');
  return { nama: t.file_nama, mime: t.file_mime, data: Utilities.base64Encode(DriveApp.getFileById(t.file_id).getBlob().getBytes()) };
} };

// ---------------------- PANJAR KERJA ----------------------
A['sibuk.pkSimpan'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta, m, K) {
    var kt = pilihKantong_(p.kantong, KANTONG_KAS), b = wajibBatch_(ta, kt), f = {};
    var o = pos3_(p, m); o.tanggal = tgl_(p.tanggal, ta); o.uraian = teks_(p.uraian, 300); o.penerima = teks_(p.penerima, 120);
    if (o.uraian.length < 5) f.uraian = 'Tulis keperluan panjar.'; if (o.penerima.length < 3) f.penerima = 'Isi nama penerima.';
    if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
    o.nilai = uang_(p.nilai, 'nilai', 'Nilai panjar');
    if (!p.yakin && barisTa_('PANJAR', ta).some(function (x) { return x.batal !== 'YA' && x.tanggal === o.tanggal && x.sub_key === o.sub_key && angka_(x.nilai) === o.nilai && String(x.penerima).toLowerCase() === o.penerima.toLowerCase(); })) throw galat_('MUNGKIN_GANDA', 'Sudah ada panjar dengan tanggal, penerima, kegiatan, dan nilai yang sama.');
    var no = nomor_('PANJAR', ta, K.FORMAT_PK, o.tanggal);
    o.id = uuid_(); o.ta = ta; o.urut = no.urut; o.no_pk = no.no; o.kantong = kt; o.batch_id = b.id; o.kembali = 0; o.batas_spj = hariKerja_(o.tanggal, Number(K.HARI_SPJ) || 0, libur_(K.LIBUR)); o.batal = ''; o.oleh = ctx.u.email; o.waktu = nowIso_();
    DB.insert('PANJAR', [o]); logSibuk_(ctx, ta, 'tambah_pk', o.no_pk, rupiah_(o.nilai) + ' · ' + o.penerima); return { no: o.no_pk, batas: o.batas_spj };
  });
} };
A['sibuk.pkKembali'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var r = ambilTa_('PANJAR', p.id, ta, 'Panjar'), v = uang_(p.nilai, 'nilai', 'Uang kembali'), x = panjar_(ta).filter(function (y) { return y.r.id === r.id; })[0];
    if (v > x.sisa) throw galat_('VALIDATION', 'Uang kembali melebihi sisa panjar ' + rupiah_(x.sisa) + '.', { nilai: 'Maksimal ' + rupiah_(x.sisa) + '.' });
    DB.update('PANJAR', r.id, { kembali: angka_(r.kembali) + v }); logSibuk_(ctx, ta, 'kembali_pk', r.no_pk, rupiah_(v)); return { ok: 1 };
  });
} };
A['sibuk.pkBatal'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var r = ambilTa_('PANJAR', p.id, ta, 'Panjar'), al = alasan_(p.alasan), x = panjar_(ta).filter(function (y) { return y.r.id === r.id; })[0];
    if (r.batal === 'YA') throw galat_('VALIDATION', 'Panjar sudah dibatalkan.');
    if (x.spj || angka_(r.kembali)) throw galat_('VALIDATION', 'Panjar yang sudah ada SPJ atau uang kembali tidak dapat dibatalkan.');
    DB.update('PANJAR', r.id, { batal: 'YA', alasan: al }); logSibuk_(ctx, ta, 'batal_pk', r.no_pk, al); return { ok: 1 };
  });
} };

// ---------------------- GUP ----------------------
A['sibuk.gupAjukan'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta, m, K) {
    var ids = p.ids || [], ada = {}, tot = 0, tgl = tgl_(p.tanggal, ta), kt = '';
    if (!ids.length) throw galat_('VALIDATION', 'Pilih bukti yang akan diajukan.');
    var L = ids.map(function (id) { var t = ambilTa_('TRANSAKSI', id, ta, 'Transaksi'); if (ada[id]) throw galat_('VALIDATION', 'Bukti ' + t.no_bukti + ' dikirim dua kali.'); ada[id] = 1; if (t.jalur !== 'UP' || t.status !== 'Belum GUP') throw galat_('VALIDATION', t.no_bukti + ' tidak berstatus Belum GUP. Muat ulang halaman.'); if (t.tanggal > tgl) throw galat_('VALIDATION', 'Tanggal pengajuan tidak boleh sebelum ' + t.no_bukti + '.', { tanggal: 'Ada bukti bertanggal ' + t.tanggal + '.' }); if (kt && kt !== kt_(t)) throw galat_('VALIDATION', 'Satu pengajuan hanya untuk satu kas. Pilih bukti ' + kt + ' saja.'); kt = kt_(t); tot += angka_(t.bruto); return t; });
    var b = wajibBatch_(ta, kt);
    var tanpa = L.filter(function (t) { return !t.file_id && !t.balik_id; });
    if (K.WAJIB_BUKTI === 'YA' && tanpa.length) throw galat_('VALIDATION', tanpa.length + ' transaksi belum punya pindaian bukti: ' + tanpa.slice(0, 3).map(function (t) { return t.no_bukti; }).join(', ') + (tanpa.length > 3 ? ', …' : '') + '.');
    if (!(tot > 0)) throw galat_('VALIDATION', 'Total pengajuan harus lebih dari nol.');
    var no = nomor_('PENGAJUAN_GUP', ta, K.FORMAT_GUP, tgl), g = { id: uuid_(), ta: ta, urut: no.urut, no_gup: no.no, tanggal: tgl, batch_id: b.id, kantong: kt, masuk: '', jumlah: L.length, total: tot, status: 'Proses', oleh: ctx.u.email, waktu: nowIso_() };
    DB.insert('PENGAJUAN_GUP', [g]); L.forEach(function (t) { DB.update('TRANSAKSI', t.id, { status: 'Proses GUP', gup_id: g.id }); });
    logSibuk_(ctx, ta, 'ajukan_gup', g.no_gup, kt + ' · ' + L.length + ' bukti, ' + rupiah_(tot)); return { id: g.id, no: g.no_gup };
  });
} };
A['sibuk.gupCair'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var g = ambilTa_('PENGAJUAN_GUP', p.id, ta, 'Pengajuan GUP'), tgl = tgl_(p.tanggal, ta), ref = teks_(p.no_sp2d, 60), kt = kt_(g), b = batchAktif_(ta, kt), msk = p.masuk === undefined || p.masuk === '' ? angka_(g.total) : Number(p.masuk);
    if (g.status !== 'Proses') throw galat_('VALIDATION', 'Pengajuan ini berstatus ' + g.status + '.');
    if (!(msk >= 0) || Math.round(msk) !== msk || msk > 1e12) throw galat_('VALIDATION', 'Uang masuk harus angka tanpa desimal, minimal nol.', { masuk: 'Isi angka, minimal nol.' });
    if (tgl < g.tanggal) throw galat_('VALIDATION', 'Tanggal cair tidak boleh sebelum tanggal pengajuan.', { tanggal: 'Diajukan ' + g.tanggal + '.' });
    DB.update('PENGAJUAN_GUP', g.id, { status: 'Cair', tgl_cair: tgl, no_sp2d: ref, masuk: msk });
    trxAktif_(ta).forEach(function (t) { if (t.gup_id === g.id) DB.update('TRANSAKSI', t.id, { status: 'Cair' }); });
    if (b) DB.update('BATCH_UP', b.id, { tgl_tutup: tgl });
    var n = bukaBatch_(ta, kt, tgl); logSibuk_(ctx, ta, 'cair_gup', g.no_gup, 'SPJ ' + rupiah_(angka_(g.total)) + ', uang masuk ' + rupiah_(msk) + ' · batch ' + n.kode); return { kode: n.kode };
  });
} };
A['sibuk.gupBatal'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var g = ambilTa_('PENGAJUAN_GUP', p.id, ta, 'Pengajuan GUP'), al = alasan_(p.alasan);
    if (g.status !== 'Proses') throw galat_('VALIDATION', 'Pengajuan ini berstatus ' + g.status + '.');
    DB.update('PENGAJUAN_GUP', g.id, { status: 'Batal', alasan: al }); trxAktif_(ta).forEach(function (t) { if (t.gup_id === g.id) DB.update('TRANSAKSI', t.id, { status: 'Belum GUP', gup_id: '' }); });
    logSibuk_(ctx, ta, 'batal_gup', g.no_gup, al); return { ok: 1 };
  });
} };

// ---------------------- MUTASI PAGU ----------------------
A['sibuk.mutasiSimpan'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta, m) {
    var o = pos3_({ unit_id: p.dari, sub_key: p.sub_key, akun: p.akun }, m), ke = DB.get('MASTER_UNIT', p.ke), v = uang_(p.nilai, 'nilai', 'Nilai mutasi'), al = alasan_(p.alasan);
    if (!ke || ke.aktif === 'TIDAK') throw galat_('VALIDATION', 'Pilih unit tujuan.', { ke: 'Pilih unit tujuan.' });
    if (String(ke.id) === o.unit_id) throw galat_('VALIDATION', 'Unit tujuan harus berbeda.', { ke: 'Pilih unit lain.' });
    DB.insert('MUTASI_PAGU', [{ id: uuid_(), ta: ta, sub_key: o.sub_key, akun: o.akun, dari_unit: o.unit_id, ke_unit: ke.id, nilai: v, alasan: al, oleh: ctx.u.email, waktu: nowIso_() }]);
    logSibuk_(ctx, ta, 'mutasi_pagu', o.sub_key + ' ' + o.akun, DB.get('MASTER_UNIT', o.unit_id).nama + ' → ' + ke.nama + ' ' + rupiah_(v) + ' · ' + al); return { ok: 1 };
  });
} };

// ---------------------- PENGATURAN ----------------------
A['sibuk.konfSimpan'] = { roles: [ROLES.SUPERADMIN], tulis: true, fn: function (ctx, p) {
  var kv = p.kv || {}, f = {}, sah = {}; KONF_SIBUK.forEach(function (r) { if (kv[r[0]] !== undefined) sah[r[0]] = teks_(kv[r[0]], r[0] === 'LIBUR' ? 2000 : 120); });
  var bulat = function (k, a, b, kosong) { if (sah[k] === undefined || (kosong && sah[k] === '')) return; var n = Number(sah[k]); if (sah[k] === '' || Math.round(n) !== n || n < a || n > b) f[k] = 'Isi angka ' + a + ' sampai ' + String(b).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + '.'; };
  bulat('KAS_UP_RM', 1, 1e11); bulat('KAS_UP_PNBP', 1, 1e11); bulat('BATAS_UP', 0, 1e11, true); bulat('HARI_SPJ', 1, 90); bulat('AMBANG_KUNING', 1, 100); bulat('AMBANG_MERAH', 1, 100);
  if (sah.WAJIB_BUKTI !== undefined && ['YA', 'TIDAK'].indexOf(sah.WAJIB_BUKTI) < 0) f.WAJIB_BUKTI = 'Pilih salah satu.';
  ['FORMAT_KWITANSI', 'FORMAT_PK', 'FORMAT_GUP'].forEach(function (k) { if (sah[k] !== undefined && (sah[k].indexOf('{no}') < 0 || sah[k].indexOf('{ta}') < 0)) f[k] = 'Harus memuat {no} dan {ta}.'; });
  if (sah.LIBUR) { var salah = sah.LIBUR.split(/[\s,;]+/).filter(function (x) { return x && !/^20\d{2}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(x); }); if (salah.length) f.LIBUR = 'Format tanggal salah: ' + salah.slice(0, 3).join(', ') + '. Contoh 2027-01-01.'; }
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  return kunci_(function () {
    var lama = konf_(), ubah = Object.keys(sah).filter(function (k) { return lama[k] !== sah[k]; });
    ubah.forEach(function (k) { if (DB.get('KONFIGURASI', k, 'key')) DB.update('KONFIGURASI', k, { value: sah[k] }, 'key'); else DB.insert('KONFIGURASI', [{ key: k, value: sah[k] }]); });
    if (ubah.length) logSibuk_(ctx, '', 'ubah_pengaturan', ubah.length + ' pengaturan', ubah.map(function (k) { return k + ': ' + (lama[k] || '(kosong)') + ' → ' + (sah[k] || '(kosong)'); }).join('; '));
    return { ubah: ubah.length };
  });
} };
/** Jenis pajak. Mengubah tarif hanya berlaku untuk transaksi baru; tarif lama tersimpan di tiap transaksi. */
A['sibuk.pajakSimpan'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  var items = (Array.isArray(p.items) ? p.items : [p]).slice(0, 30).map(function (x) {
    var f = {}, t = Number(String(x.tarif).replace(',', '.')), o = { id: teks_(x.id, 20), nama: teks_(x.nama, 80), tarif: t, dasar: String(x.dasar || ''), keterangan: teks_(x.keterangan, 200), aktif: x.aktif === 'TIDAK' ? 'TIDAK' : 'YA', updated_at: nowIso_() };
    if (o.nama.length < 3) f.nama = 'Isi nama pajak.'; if (!(t > 0 && t <= 100) || String(x.tarif).trim() === '') f.tarif = 'Isi 0,01 sampai 100.'; if (['PPN', 'DPP', 'BRUTO'].indexOf(o.dasar) < 0) f.dasar = 'Pilih dasar hitung.';
    if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f); return o;
  });
  return kunci_(function () {
    items.forEach(function (o) {
      if (DB.all('JENIS_PAJAK').some(function (r) { return String(r.nama).toLowerCase() === o.nama.toLowerCase() && String(r.id) !== o.id; })) throw galat_('VALIDATION', 'Nama pajak sudah ada: ' + o.nama + '.', { nama: 'Sudah dipakai.' });
      var l = o.id ? DB.get('JENIS_PAJAK', o.id) : null; if (o.id && !l) throw galat_('NOT_FOUND', 'Jenis pajak tidak ditemukan.');
      if (l) { logSibuk_(ctx, '', 'ubah_pajak', o.nama, 'Tarif ' + l.tarif + '% → ' + o.tarif + '% · dasar ' + l.dasar + ' → ' + o.dasar + ' · ' + (o.aktif === 'YA' ? 'aktif' : 'nonaktif')); DB.update('JENIS_PAJAK', o.id, o); }
      else { o.id = idPendek_(); DB.insert('JENIS_PAJAK', [o]); logSibuk_(ctx, '', 'tambah_pajak', o.nama, o.tarif + '% · dasar ' + o.dasar); }
    });
    return { n: items.length };
  });
} };

// ============================================================================================
// BAGIAN 3 — IMPOR BKU, SALDO AWAL SAKTI, PINDAH UNIT
// ============================================================================================
/**
 * Impor BKU memasukkan catatan yang sudah terjadi, jadi batas pagu dan kas TIDAK menolak; yang melebihi pagu dilaporkan.
 * Semua baris hasil impor ditandai kolom `impor` ('BKU' atau 'SALDO'), sehingga dapat diganti atau dihapus tanpa menyentuh catatan yang diketik.
 */
function ringkasImpor_(ta) {
  var T = barisTa_('TRANSAKSI', ta), b = T.filter(function (t) { return t.impor === 'BKU'; }), s = T.filter(function (t) { return t.impor === 'SALDO'; });
  if (!b.length && !s.length) return null;
  return { n: b.length, v: b.reduce(function (a, t) { return a + angka_(t.bruto); }, 0), w: b.length ? b[0].waktu : '', o: b.length ? b[0].oleh : '', nSaldo: s.length, vSaldo: s.reduce(function (a, t) { return a + angka_(t.bruto); }, 0), wSaldo: s.length ? s[0].waktu : '' };
}
/** Kas sudah dipakai lewat aplikasi (bukan dari impor)? Batch kosong yang baru dibuka tidak dihitung. */
function kasDipakai_(ta) {
  return trxAktif_(ta).some(function (t) { return !t.impor && t.jalur === 'UP'; }) || barisTa_('PANJAR', ta).some(function (r) { return r.batal !== 'YA'; }) || barisTa_('PENGAJUAN_GUP', ta).some(function (r) { return !r.impor && r.status !== 'Batal'; }) || trxAktif_(ta).some(function (t) { return t.impor === 'BKU' && t.balik_id; }) ||
    (!!ringkasImpor_(ta) && barisTa_('BATCH_UP', ta).some(function (b) { return !b.impor; }));
}
function hapusImpor_(ta) {
  var id = {}; barisTa_('TRANSAKSI', ta).forEach(function (t) { if (t.impor) id[t.id] = 1; });
  DB.hapusJika('TRANSAKSI_PAJAK', function (r) { return id[r.trx_id]; }); DB.hapusJika('TRANSAKSI', function (r) { return id[r.id]; });
  ['MODAL_UP', 'BATCH_UP', 'PENGAJUAN_GUP'].forEach(function (t) { DB.hapusJika(t, function (r) { return String(r.ta) === ta && r.impor; }); });
}
/**
 * Saldo awal: selisih realisasi SAKTI dengan catatan SIBUK yang seharusnya sudah ada di SAKTI, per unit × kegiatan × akun.
 * Umumnya pembayaran LS yang tidak dicatat di BKU. Setelah ini, sisa pagu = pagu − realisasi SAKTI − yang belum masuk SAKTI.
 *   c = sudah cair / SP2D, q = GUP masih diproses, s = realisasi SAKTI, e = bagian q yang belum tampak di SAKTI (c+q−s, maksimal q)
 *   penyesuaian tiap unit = s − c − q + e
 */
function hitungSaldo_(ctx, ta) {
  DB.hapusJika('TRANSAKSI', function (r) { return String(r.ta) === ta && r.impor === 'SALDO'; });
  var m = modelSibuk_(ta), P = {}, g = function (u, k, a) { var x = u + '|' + k + '|' + a; return P[x] || (P[x] = { u: u, k: k, a: a, s: 0, c: 0, q: 0 }); }, besar = {}, n = { baris: 0, tambah: 0, kurang: 0, tanpaUnit: 0 }, rows = [], now = nowIso_(), hari = hariIni_();
  if (!m.bulan) return n;
  m.alok.forEach(function (x) { if (x[0] && x[0] !== '*') { var y = x[1] + '|' + x[2], b = besar[y]; if (!b || x[3] > b[1]) besar[y] = [x[0], x[3]]; if (!besar[x[1]] || x[3] > besar[x[1]][1]) besar[x[1]] = [x[0], x[3]]; } });
  m.alok.forEach(function (x) {   // realisasi tanpa unit jelas ditaruh di unit pemegang pagu terbesar akun itu
    if (!x[4]) return; var u = x[0] && x[0] !== '*' ? x[0] : ((besar[x[1] + '|' + x[2]] || besar[x[1]] || [''])[0]);
    if (!u) { n.tanpaUnit += x[4]; return; } g(u, x[1], x[2]).s += x[4];
  });
  trxAktif_(ta).forEach(function (t) { if (!t.unit_id) return; var y = g(String(t.unit_id), t.sub_key, String(t.akun)); if (t.status === 'Cair' || t.status === 'SP2D') y.c += angka_(t.bruto); else if (t.status === 'Proses GUP') y.q += angka_(t.bruto); });
  var akhir = new Date(Date.UTC(Number(ta), m.bulan, 0)).toISOString().slice(0, 10); if (akhir > hari) akhir = hari;
  // Dihitung per kegiatan × akun dulu, lalu dibagi ke unit, karena unit di catatan bisa berbeda dari unit di rincian SAKTI.
  var A1 = {}; Object.keys(P).sort().forEach(function (x) { var y = P[x], z = y.k + '|' + y.a, t = A1[z] || (A1[z] = { s: 0, c: 0, q: 0, u: [] }); t.s += y.s; t.c += y.c; t.q += y.q; t.u.push(y); });
  Object.keys(A1).sort().forEach(function (z) {
    var t = A1[z], sisa = Math.min(t.q, Math.max(0, t.c + t.q - t.s));   // bagian GUP diproses yang belum tampak di SAKTI
    t.u.sort(function (a, b) { return (b.c + b.q - b.s) - (a.c + a.q - a.s); }).forEach(function (y) { y.e = Math.min(sisa, y.q); sisa -= y.e; });
    t.u.forEach(function (y) {
      var v = Math.round(y.s - y.c - y.q + y.e); if (!v) return;
      n.baris++; if (v > 0) n.tambah += v; else n.kurang -= v;
      rows.push({ id: uuid_(), ta: ta, urut: 0, no_bukti: 'SALDO/' + ('00' + n.baris).slice(-3), tanggal: akhir, jalur: 'LS', kantong: 'LS SAKTI', batch_id: '', unit_id: y.u, sub_key: y.k, akun: y.a, uraian: v > 0 ? 'Realisasi SAKTI yang tidak tercatat di SIBUK, umumnya pembayaran LS' : 'Penyesuaian: di SAKTI realisasi akun atau unit ini lebih kecil daripada catatan SIBUK', penerima: 'Rekap SAKTI', bruto: v, pajak: 0, neto: v, status: 'SP2D', gup_id: '', pk_id: '', balik_id: '', no_ref: '', oleh: ctx.u.email, waktu: now, impor: 'SALDO', catatan: '' });
    });
  });
  if (rows.length) DB.insert('TRANSAKSI', rows);
  return n;
}
function lebihPagu_(ta, m) {
  return posisi_(ta, m).filter(function (x) { return x.pagu + x.mut - x.up - x.ls - x.pk < -0.5; }).map(function (x) { return [x.u, x.k, x.a, x.pagu + x.mut, x.up + x.ls + x.pk]; }).sort(function (a, b) { return (a[3] - a[4]) - (b[3] - b[4]); });
}

/**
 * p = { ta, uji, ganti, saldo, nama_file, pagu:[item paguSimpan], batch:[{kt,i,tgl,masuk,selisih,st,ket}], trx:[{kode,kt,b,tgl,n,p,u,k,a,v,ppn,pph,c}] }
 * uji:true menghitung hasilnya tanpa menyimpan apa pun.
 */
A['sibuk.imporBku'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  var ta = String(p.ta || ''), B = Array.isArray(p.batch) ? p.batch : [], L = Array.isArray(p.trx) ? p.trx : [], STB = ['Cair', 'Proses GUP', 'Belum GUP'];
  if (!/^\d{4}$/.test(ta)) throw galat_('VALIDATION', 'Tahun anggaran tidak valid.');
  if (!L.length) throw galat_('VALIDATION', 'Berkas tidak memuat transaksi.');
  if (L.length > 5000 || B.length > 200) throw galat_('VALIDATION', 'Berkas terlalu besar. Maksimal 5.000 transaksi.');
  return kunci_(function () {
    pastikanTaBuka_(ta);
    if (kasDipakai_(ta)) throw galat_('SUDAH_DIPAKAI', 'Kas TA ' + ta + ' sudah dipakai untuk transaksi, panjar, atau GUP di aplikasi, sehingga BKU tidak bisa diimpor lagi. Catat sisanya lewat Transaksi baru.');
    var lama = {}, adaLama = false; barisTa_('TRANSAKSI', ta).forEach(function (t) { if (t.impor === 'BKU') { adaLama = true; lama[t.no_bukti] = t; } });
    if (adaLama && !p.ganti && !p.uji) throw galat_('SUDAH_IMPOR', 'BKU TA ' + ta + ' sudah pernah diimpor. Pilih ganti bila ingin menimpanya.');
    var m = modelSibuk_(ta); if (!Object.keys(m.keg).length) throw galat_('VALIDATION', 'Impor laporan SAKTI TA ' + ta + ' dulu.');
    hapusImpor_(ta); DB.hapusJika('BATCH_UP', function (r) { return String(r.ta) === ta; }); DB.hapusJika('MODAL_UP', function (r) { return String(r.ta) === ta; });   // batch kosong yang terlanjur dibuka
    if (p.pagu && p.pagu.length) { terapkanPagu_(ctx, ta, m, p.pagu); m = modelSibuk_(ta); }

    var salah = [], ada = {}, now = nowIso_(), hari = hariIni_(), kas = {}, tglSah = function (s) { try { return tgl_(s, ta); } catch (e) { return ''; } };
    B.forEach(function (b) {
      var kt = String(b.kt), i = Number(b.i), nm = 'Batch ' + teks_(kt, 12) + ' ' + teks_(b.i, 4);
      if (KANTONG_KAS.indexOf(kt) < 0) return salah.push(nm + ': kas tidak dikenal'); var K = kas[kt] || (kas[kt] = []);
      if (!(i > 0) || Math.round(i) !== i || K[i]) return salah.push(nm + ': nomor batch salah atau ganda');
      if (!tglSah(b.tgl)) salah.push(nm + ': tanggal tidak valid'); if (STB.indexOf(b.st) < 0) salah.push(nm + ': status tidak dikenal');
      if (!(Number(b.masuk) >= 0) || Math.round(Number(b.masuk)) !== Number(b.masuk)) salah.push(nm + ': uang masuk tidak valid'); if (Math.round(Number(b.selisih || 0)) !== Number(b.selisih || 0)) salah.push(nm + ': selisih tidak valid');
      K[i] = { b: b, id: idPendek_(), gup: b.st === 'Belum GUP' ? '' : uuid_(), trx: [], tot: 0, akhir: '' };
    });
    Object.keys(kas).forEach(function (kt) { for (var i = 1; i < kas[kt].length; i++) if (!kas[kt][i]) { salah.push('Batch ' + kt + ' ' + i + ' tidak ada'); break; } });
    var trx = [], pajak = [], total = { UP: 0, LS: 0 }, luar = { n: 0, v: 0 }, tanpaAkun = 0;
    L.forEach(function (r, ix) {
      var kode = teks_(r.kode, 40), nm = kode || 'Baris ' + (ix + 1), kt = String(r.kt || ''), ls = KANTONG_LS.indexOf(kt) >= 0, K = ls ? null : (kas[kt] || [])[Number(r.b)], v = Number(r.v), ppn = Number(r.ppn || 0), pph = Number(r.pph || 0), a = String(r.a || ''), kg = m.keg[r.k], lr = m.luar[r.k], u = '', tg = tglSah(r.tgl), old = lama[kode];
      if (!kode || ada[kode]) return salah.push(nm + ': kode kosong atau ganda'); ada[kode] = 1;
      if (!ls && !K) return salah.push(nm + ': batch tidak ada di daftar'); if (!tg) salah.push(nm + ': tanggal tidak valid atau belum terjadi');
      if (!(v > 0) || Math.round(v) !== v || v > 1e12) return salah.push(nm + ': nilai tidak valid'); if (!(ppn >= 0 && pph >= 0) || Math.round(ppn + pph) !== ppn + pph || ppn + pph >= v) return salah.push(nm + ': pajak tidak valid');
      if (!/^\d{6}$/.test(a)) return salah.push(nm + ': akun harus 6 angka'); if (!kg && !lr) return salah.push(nm + ': kegiatan ' + teks_(r.k, 20) + ' tidak ada di SAKTI');
      if (kg) { u = String(old && old.diubah && old.unit_id ? old.unit_id : r.u || ''); if (!DB.get('MASTER_UNIT', u)) return salah.push(nm + ': unit belum ditentukan'); if (!kg.akun[a]) tanpaAkun++; } else { luar.n++; luar.v += v; }
      var o = { id: old ? old.id : uuid_(), ta: ta, urut: 0, no_bukti: kode, tanggal: tg, jalur: ls ? 'LS' : 'UP', kantong: kt, batch_id: K ? K.id : '', unit_id: u, sub_key: r.k, akun: a, uraian: teks_(r.n, 300) || 'Tanpa uraian', penerima: teks_(r.p, 120) || 'Tidak disebut di BKU', bruto: v, pajak: ppn + pph, neto: v - ppn - pph, status: ls ? STATUS_LS[0] : K.b.st, gup_id: K ? K.gup : '', pk_id: '', balik_id: '', no_ref: '', file_id: old ? old.file_id : '', file_nama: old ? old.file_nama : '', file_mime: old ? old.file_mime : '', alasan: '', oleh: ctx.u.email, waktu: now, diubah: old && old.diubah ? old.diubah : '', impor: 'BKU', catatan: teks_(r.c, 500) };
      trx.push(o); total[o.jalur] += v; if (K) { K.tot += v; K.trx.push(o); if (tg > K.akhir) K.akhir = tg; }
      [['ppn', 'PPN', ppn], ['pph', 'PPh', pph]].forEach(function (x) { if (x[2]) pajak.push({ trx_id: o.id, ta: ta, jenis_id: 'bku-' + x[0], nama: x[1], tarif: '', dasar: 'BRUTO', nilai: x[2] }); });
    });
    if (salah.length) throw galat_('VALIDATION', salah.length + ' baris perlu diperbaiki: ' + salah.slice(0, 8).join('; ') + (salah.length > 8 ? '; dan ' + (salah.length - 8) + ' lainnya.' : '.'));

    var modal = [], batch = [], gup = [];
    Object.keys(kas).forEach(function (kt) {
      var saldo = 0;
      kas[kt].forEach(function (x, i) {
        var b = x.b, nx = kas[kt][i + 1], m0 = Number(b.masuk), sl = Number(b.selisih || 0), tambah = function (v, k) { if (v) modal.push({ id: uuid_(), ta: ta, tanggal: b.tgl, nilai: v, keterangan: teks_(k, 300), oleh: ctx.u.email, waktu: now, kantong: kt, impor: 'BKU' }); };
        saldo += m0 + sl;
        if (i === 1) tambah(m0, 'Uang masuk pertama. ' + (b.ket || '')); else if (kas[kt][i - 1].b.st !== 'Cair') tambah(m0, 'Uang masuk batch ' + i + '. ' + (b.ket || ''));
        tambah(sl, 'Selisih saldo awal batch ' + i + ' di BKU. ' + (b.ket || ''));
        batch.push({ id: x.id, ta: ta, urut: i, kode: kodeBatch_(ta, kt, i), tgl_mulai: b.tgl, kas_awal: saldo, tgl_tutup: nx ? nx.b.tgl : '', kantong: kt, impor: 'BKU' });
        saldo -= x.tot;
        if (x.gup && x.trx.length) { var tc = b.st === 'Cair' ? (nx && nx.b.tgl >= x.akhir ? nx.b.tgl : x.akhir) : ''; gup.push({ id: x.gup, ta: ta, urut: 0, no_gup: 'SPJ ' + kodeBatch_(ta, kt, i), tanggal: x.akhir, batch_id: x.id, jumlah: x.trx.length, total: x.tot, status: b.st === 'Cair' ? 'Cair' : 'Proses', tgl_cair: tc, no_sp2d: '', alasan: teks_(b.ket, 300), oleh: ctx.u.email, waktu: now, kantong: kt, masuk: b.st === 'Cair' ? (nx ? Number(nx.b.masuk) : 0) : '', impor: 'BKU' }); }
      });
    });
    DB.insert('MODAL_UP', modal); DB.insert('BATCH_UP', batch); if (gup.length) DB.insert('PENGAJUAN_GUP', gup);
    DB.insert('TRANSAKSI', trx); if (pajak.length) DB.insert('TRANSAKSI_PAJAK', pajak);
    var saldoAwal = p.saldo ? hitungSaldo_(ctx, ta) : null, akhirKas = {}; Object.keys(kas).forEach(function (kt) { akhirKas[kt] = kasUp_(ta, kt); });
    var hasil = { trx: trx.length, up: total.UP, ls: total.LS, nLs: trx.filter(function (t) { return t.jalur === 'LS'; }).length, batch: batch.length, kas: akhirKas, luar: luar, saldo: saldoAwal, lebih: lebihPagu_(ta, m), tanpaAkun: tanpaAkun, ganti: adaLama, hari: hari };
    if (p.uji) { _PEND = {}; _LOG = {}; _DB = {}; hasil.uji = true; return hasil; }
    logSibuk_(ctx, ta, 'impor_bku', trx.length + ' transaksi', teks_(p.nama_file, 120) + ' · UP dan TUP ' + rupiah_(total.UP) + ', LS ' + rupiah_(total.LS) + (adaLama ? ' · mengganti impor sebelumnya' : '')); audit_(ctx, 'impor_bku', 'SIBUK', { ta: ta, baris: trx.length });
    return hasil;
  });
} };
A['sibuk.imporHapus'] = { roles: [ROLES.SUPERADMIN], tulis: true, fn: function (ctx, p) {
  var ta = String(p.ta || ''), al = alasan_(p.alasan);
  return kunci_(function () {
    pastikanTaBuka_(ta); var r = ringkasImpor_(ta); if (!r) throw galat_('NOT_FOUND', 'Tidak ada data impor BKU untuk TA ' + ta + '.');
    if (kasDipakai_(ta)) throw galat_('SUDAH_DIPAKAI', 'Sudah ada transaksi, panjar, atau GUP baru setelah impor. Data impor tidak bisa dihapus lagi.');
    hapusImpor_(ta); logSibuk_(ctx, ta, 'hapus_impor', r.n + ' transaksi', al); audit_(ctx, 'hapus_impor', 'SIBUK', { ta: ta }); return { n: r.n };
  });
} };
/** Dipakai setelah laporan SAKTI yang lebih baru diimpor. */
A['sibuk.saldoHitung'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  var ta = String(p.ta || ''); if (!/^\d{4}$/.test(ta)) throw galat_('VALIDATION', 'Tahun anggaran tidak valid.');
  return kunci_(function () { pastikanTaBuka_(ta); var n = hitungSaldo_(ctx, ta); logSibuk_(ctx, ta, 'saldo_sakti', n.baris + ' penyesuaian', 'Tambah ' + rupiah_(n.tambah) + ', kurang ' + rupiah_(n.kurang)); return n; });
} };
/** Memindahkan unit satu transaksi (nilai dan status tidak berubah), juga untuk transaksi yang sudah cair. */
A['sibuk.trxUnit'] = { roles: SIBUK_ROLES, tulis: true, fn: function (ctx, p) {
  return tulisSibuk_(ctx, p, function (ta) {
    var t = ambilTa_('TRANSAKSI', p.id, ta, 'Transaksi'), u = DB.get('MASTER_UNIT', p.unit_id);
    if (!u || u.aktif === 'TIDAK') throw galat_('VALIDATION', 'Pilih unit.', { unit_id: 'Pilih unit.' });
    if (!t.unit_id || t.status === 'Batal' || t.pk_id || t.balik_id || t.impor === 'SALDO') throw galat_('VALIDATION', 'Unit transaksi ini tidak dapat dipindahkan.');
    if (String(t.unit_id) === String(u.id)) throw galat_('VALIDATION', 'Pilih unit yang berbeda.', { unit_id: 'Sama dengan unit sekarang.' });
    var l = DB.get('MASTER_UNIT', t.unit_id); DB.update('TRANSAKSI', t.id, { unit_id: String(u.id), diubah: nowIso_() });
    if (barisTa_('TRANSAKSI', ta).some(function (x) { return x.impor === 'SALDO'; })) hitungSaldo_(ctx, ta);
    logSibuk_(ctx, ta, 'pindah_unit', t.no_bukti, (l ? l.nama : '-') + ' → ' + u.nama); return { ok: 1 };
  });
} };

return {doPost: doPost, doGet: doGet, setupAppEnvironment: setupAppEnvironment, pasangTrigger: pasangTrigger, resetSandiSuperAdmin: resetSandiSuperAdmin, bersihkanCache: bersihkanCache, jalankanBulanan: jalankanBulanan, pemicuHangat: pemicuHangat, hashPass_: hashPass_, pindaiMigrasiV1: pindaiMigrasiV1, migrasiDariV1: migrasiDariV1, APP_VERSION: APP_VERSION, MAP_AWAL: MAP_AWAL, BIDANG_SIBUK: BIDANG_SIBUK};
}
if (typeof module !== 'undefined' && module.exports) module.exports = SimonaBackend; else root.SimonaBackend = SimonaBackend;
})(this);
