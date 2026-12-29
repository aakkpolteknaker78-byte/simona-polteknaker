/* SI-MONA — server demo di browser. Menjalankan KODE BACKEND YANG SAMA (backend-bundle.js, hasil gabungan *.gs)
   di atas simulator GAS, sehingga perilaku demo identik dengan server sungguhan. Hanya dimuat saat mode demo. */
(function () {
  'use strict';
  var KUNCI = 'simona_demo_v5', SANDI = 'demo12345', ADMIN = 'admin@demo.polteknaker.id';
  var sim, be, simpanT;
  function post(req) { return JSON.parse(be.doPost({ postData: { contents: JSON.stringify(req) } }).getContent()); }
  function simpan() { clearTimeout(simpanT); simpanT = setTimeout(function () { try { localStorage.setItem(KUNCI, sim.simpanState(true)); } catch (e) { } }, 400); }
  function aturSandi(ss, emailRole) {
    var sh = sim.state.sheets[ss].USERS.d, head = sh[0];
    var iE = head.indexOf('email'), iS = head.indexOf('salt'), iH = head.indexOf('hash');
    sh.forEach(function (r, i) { if (i && r[iE]) { var salt = 'demo-' + r[iE]; r[iS] = salt; r[iH] = be.hashPass_(SANDI, salt); } });
  }
  function seed() {
    sim = GasSim.buat({ email: ADMIN }); be = SimonaBackend(sim.globals);
    be.setupAppEnvironment();
    var ss = sim.state.props.SPREADSHEET_ID;
    aturSandi(ss); sim.kosongkanCache();
    var D = window.DEMO_DATA, T = post({ action: 'auth.login', payload: { email: ADMIN, sandi: SANDI } }).data.token;
    [['akademik@demo.polteknaker.id', 'Rina Kusuma, M.Si.', 'Kaprodi Relasi Industri', 'Operator', 'Bidang I', 'Prodi RI'],
     ['umum@demo.polteknaker.id', 'Siti Rahmawati, S.E.', 'Kasubbag Umum & Keuangan', 'Operator', 'Bidang II', 'Subbag Umum'],
     ['kemahasiswaan@demo.polteknaker.id', 'Budi Santoso, M.M.', 'Staf Kemahasiswaan', 'Operator', 'Bidang III', 'AAKK'],
     ['direktur@demo.polteknaker.id', 'Direktur Polteknaker', 'Direktur', 'Pimpinan', 'Semua', 'Direktorat'],
     ['keuangan.aakk@demo.polteknaker.id', 'Pengelola Keuangan AAKK', 'Pengelola Keuangan', 'Pengelola Keuangan AAKK', 'Semua', 'AAKK'],
     ['wadir1@demo.polteknaker.id', 'Wakil Direktur I', 'Wadir I', 'Pimpinan', 'Bidang I', 'Direktorat']].forEach(function (u) {
      post({ action: 'set.userSimpan', token: T, payload: { email: u[0], nama: u[1], jabatan: u[2], role: u[3], bidang: u[4], unit: u[5], aktif: 'YA' } });
    });
    aturSandi(ss); sim.kosongkanCache();
    post({ action: 'set.umumSimpan', token: T, payload: { kv: { ALAMAT: 'Jakarta', TTD_NAMA: '(nama penanda tangan)', EMAIL_REKAP: '' } } });
    post({ action: 'imp.historis', token: T, payload: { ta: '2026', bulanan: D.hist, map: [], perbaruiPeta: false, nama_file: 'Realisasi_Anggaran_2026.xlsx (contoh)' } });
    post({ action: 'imp.rpd', token: T, payload: { ta: '2026', rows: D.rpd, nama_file: 'RPD_contoh_sintetis.xlsx' } });
    post({ action: 'imp.sakti', token: T, payload: { ta: '2026', bulan: D.sakti.bulan, akun: D.sakti.akun, detil: D.sakti.detil, total: D.sakti.total, nama_file: 'Realisasi Akrual 15 Juni 2026.xlsx' } });
    // contoh catatan kegiatan & dokumen
    var TO = post({ action: 'auth.login', payload: { email: 'akademik@demo.polteknaker.id', sandi: SANDI } }).data.token;
    var M = post({ action: 'dash.data', token: TO, payload: {} }).data, subs = M.subs.filter(function (s) { return !s.kosong; });
    var pdf = btoa('%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj 2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj 3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>endobj 4 0 obj<</Length 88>>stream\nBT /F1 22 Tf 72 760 Td (Dokumen contoh SI-MONA) Tj 0 -30 Td /F1 12 Tf (Mode demo - bukan dokumen resmi) Tj ET\nendstream endobj 5 0 obj<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF');
    [['Belanja konsumsi rapat penyusunan kurikulum OBE', 4250000, 'Belum SP2D'], ['Honorarium narasumber praktisi industri', 3600000, 'Belum SP2D'], ['Penggandaan modul praktikum semester ganjil', 7800000, 'Sudah SP2D']].forEach(function (k, i) {
      var s = subs[i % subs.length];
      post({ action: 'keg.simpan', token: TO, payload: { bulan: 6, sub_key: s.k, uraian: k[0], nilai: k[1], status_bayar: k[2], no_sp2d: k[2] === 'Sudah SP2D' ? '260352632' + (101 + i) : '' } });
      post({ action: 'dok.unggah', token: TO, payload: { jenis: ['LPJ', 'SP2D', 'CMS'][i], bulan: 6, sub_key: s.k, nama: ['LPJ_', 'SP2D_', 'CMS_'][i] + s.k.replace(/\./g, '') + '_Jun2026.pdf', mime: 'application/pdf', data: pdf, keterangan: k[0] } });
    });
    var TU = post({ action: 'auth.login', payload: { email: 'umum@demo.polteknaker.id', sandi: SANDI } }).data.token;
    var MU = post({ action: 'dash.data', token: TU, payload: {} }).data.subs.filter(function (s) { return s.sd > 0; });
    MU.slice(0, 2).forEach(function (s, i) { post({ action: 'dok.unggah', token: TU, payload: { jenis: 'LPJ', bulan: 5 + i, sub_key: s.k, nama: 'LPJ_' + s.k.replace(/\./g, '') + '.pdf', mime: 'application/pdf', data: pdf, keterangan: 'LPJ ' + s.n } }); });
    post({ action: 'keg.simpan', token: TU, payload: { bulan: 6, sub_key: MU[0].k, uraian: 'Pemeliharaan rutin jaringan dan server kampus', nilai: 24900000, status_bayar: 'Belum SP2D' } });
    simpan();
  }
  window.DemoServer = {
    siapkan: function () {
      var raw = null; try { raw = localStorage.getItem(KUNCI); } catch (e) { }
      if (raw) { try { sim = GasSim.buat({ email: ADMIN, state: JSON.parse(raw) }); be = SimonaBackend(sim.globals); return Promise.resolve(); } catch (e) { } }
      seed(); return Promise.resolve();
    },
    kirim: function (req) {
      var tunda = 80 + Math.random() * 60;   // meniru latensi jaringan ringan
      return new Promise(function (ok) { setTimeout(function () { var res = post(req); if (!/^(auth\.boot|dash\.|keg\.list|dok\.list|dok\.ambil|imp\.riwayat|set\.users|set\.map|set\.umum|lap\.|sibuk\.(data|kas|log|buktiAmbil))/.test(req.action)) simpan(); ok(JSON.parse(JSON.stringify(res))); }, tunda); });
    },
    sim: function () { return sim; }
  };
})();
