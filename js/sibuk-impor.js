/* SI-MONA — SIBUK bagian 3: impor BKU Excel dan pencocokan dengan realisasi SAKTI.
   Berkas dibaca di browser; server memeriksa ulang, menghitung hasilnya (uji) lebih dulu, baru menyimpan. */
window.SibukImpor = function (S) {
  'use strict';
  var $ = S.$, $$ = S.$$, esc = S.esc, opsi = S.opsi, toast = S.toast, Modal = S.Modal, T = S.T, Router = S.Router, BULAN = S.BULAN, Kas = S.Kas;
  function rp(n) { return Fmt.rp(n); }
  var IM = null;   // berkas yang sedang diperiksa, hilang saat halaman ditutup

  // ---------- menentukan unit ----------
  /** Pembagian pagu untuk kegiatan yang belum punya unit: usulan dari nama, sisanya ke unit Bersama bidangnya. */
  function lengkapiPagu(D) {
    var U = S.usulan(D), ada = {}; U.forEach(function (x) { ada[x.k.k] = 1; });
    var bs = function (b) { return D.unit.filter(function (u) { return u.bersama && u.aktif && u.b === b; })[0]; }, sisa = D.keg.filter(function (k) { return !k.cara && !ada[k.k] && bs(k.b); });
    return { items: U.map(function (x) { return x.item; }).concat(sisa.map(function (k) { return { k: k.k, cara: 'UTUH', unit: bs(k.b).id }; })), nUsul: U.length, sisa: sisa };
  }
  /** Unit tiap transaksi mengikuti pembagian pagu. Bila akunnya dipegang beberapa unit, dipilih dari kata kunci di uraian. */
  function tentukanUnit(D, items, trx) {
    var peta = {}, pg = {}; D.det.forEach(function (d) { pg[d[0] + '|' + d[1] + '|' + d[2]] = d[4]; });
    D.keg.forEach(function (k) { peta[k.k] = { satu: k.cara === 'UTUH' ? k.unit : '', ak: {} }; });
    D.alok.forEach(function (x) { if (x[0] && x[0] !== '*' && peta[x[1]] && !peta[x[1]].satu) { var a = peta[x[1]].ak; (a[x[2]] = a[x[2]] || {})[x[0]] = (a[x[2]][x[0]] || 0) + x[3]; } });
    items.forEach(function (it) { var p = peta[it.k]; if (it.cara === 'UTUH') p.satu = it.unit; else it.rinci.forEach(function (r) { if (!r.bagi.length) return; var a = p.ak[r.a] = p.ak[r.a] || {}, u = r.bagi[0][0]; a[u] = (a[u] || 0) + (pg[it.k + '|' + r.a + '|' + r.d] || 0); }); });
    var kira = 0;
    trx.forEach(function (t) {
      var p = peta[t.k]; t.u = ''; t.kira = false; if (!p) return;
      if (p.satu) { t.u = p.satu; return; }
      var c = p.ak[t.a]; if (!c) { c = {}; Object.keys(p.ak).forEach(function (a) { Object.keys(p.ak[a]).forEach(function (u) { c[u] = (c[u] || 0) + p.ak[a][u]; }); }); }
      var L = Object.keys(c).sort(function (a, b) { return c[b] - c[a]; }), h = L.length > 1 && S.cocokUnit(D, t.n);
      if (L.length === 1) t.u = L[0]; else if (h && L.indexOf(h) >= 0) t.u = h;
      else { var b = L.filter(function (u) { return D._U[u] && D._U[u].bersama; })[0]; t.u = b || L[0] || ''; if (!b) { t.kira = true; kira++; } }
    });
    return kira;
  }

  // ============================ TAB IMPOR ============================
  function tab(box, D, K) {
    if (IM && IM.ta !== K.ta) IM = null;
    var r = K.impor && K.impor.n ? K.impor : null, tulis = !D.terkunci;
    box.innerHTML = (r ? '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-check2-circle"></i>BKU sudah diimpor</h3><span class="sp"></span>' + (tulis && S.sa() ? '<button class="btn btn-sm btn-d" id="ibHapus">Hapus data impor</button>' : '') + '</div><div class="panel-b"><div class="sb-sisa" style="margin:0"><div><small>Transaksi</small><b>' + r.n + '</b></div><div><small>Nilai</small><b>' + rp(r.v) + '</b></div><div><small>Saldo awal SAKTI</small><b>' + rp(r.vSaldo) + '</b></div><div><small>Diimpor</small><b>' + S.tglId(r.w) + '</b></div></div><p class="hint" style="margin:12px 0 0">Mengimpor berkas baru akan mengganti data impor ini. Itu hanya bisa selama kasnya belum dipakai untuk transaksi baru di aplikasi.</p></div></section>' : '') +
      '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-file-earmark-arrow-up"></i>' + (r ? 'Ganti dengan berkas baru' : 'Impor BKU') + '</h3></div><div class="panel-b">' + (!tulis ? '<p class="muted" style="margin:0">TA ' + D.ta + ' terkunci.</p>' : !D.keg.length ? '<p class="muted" style="margin:0">Impor laporan SAKTI TA ' + D.ta + ' dulu di <a href="#/import">Import Database</a>.</p>' :
        '<p class="desc" style="margin-top:0">Memasukkan catatan UP, TUP, dan LS dari Excel sekaligus: kas per sumber dana, transaksi, pajak, dan unitnya. Tidak ada yang tersimpan sebelum Anda menekan Simpan.</p><div class="fld" style="margin:0"><span class="lbl">Berkas "BKU siap impor" (lembar BATCH dan TRANSAKSI)</span><label class="filebox" id="ibBox"><input type="file" accept=".xlsx,.xls"><span class="btn btn-sm"><i class="bi bi-folder2-open"></i>Pilih berkas</span><span class="nm">' + (IM ? esc(IM.nama) : 'atau seret berkas ke sini') + '</span></label></div>') + '</div></section><div id="ibHasil" class="isi-hal"></div>';
    if ($('#ibHapus', box)) $('#ibHapus', box).onclick = function () { Kas.dialog({ judul: 'Hapus data impor BKU', ikon: 'bi-trash', bahaya: true, label: 'Hapus data impor', isi: '<p style="margin-top:0">' + r.n + ' transaksi hasil impor, batch kasnya, dan saldo awal SAKTI dihapus. Pembagian pagu unit dan catatan yang diketik di aplikasi tetap ada.</p>' + Kas.fAlasan(), pesan: 'Data impor dihapus.', kirim: function (f, o) { Kas.kirim('imporHapus', { ta: K.ta, alasan: f.alasan.value.trim() }, o); } }); };
    if ($('#ibBox', box)) S.siapkanBox($('#ibBox', box), function (file, el) {
      $('.nm', el).textContent = 'Membaca ' + file.name + '…'; IM = null; $('#ibHasil', box).innerHTML = '';
      S.bacaWb(file).then(function (sh) {
        delete sh.__urut; var p = SimonaParser.parseBku(sh);
        if (p.salah) throw new Error(p.salah === 'asli' ? 'Ini berkas BKU asli. Pakai berkas "BKU siap impor" yang memuat lembar BATCH dan TRANSAKSI.' : p.pesan || 'Lembar BATCH dan TRANSAKSI tidak ditemukan.');
        if (!p.trx.length) throw new Error('Lembar TRANSAKSI masih kosong.');
        IM = { ta: K.ta, nama: file.name, batch: p.batch, trx: p.trx, saldo: true }; $('.nm', el).textContent = file.name + ' · ' + p.trx.length + ' transaksi'; periksa(box, D, K);
      }).catch(function (e) { $('.nm', el).textContent = 'atau seret berkas ke sini'; toast(e.message, 'err', 8000); });
    });
    if (IM && IM.hasil) gambar(box, D, K);
  }
  function muatan(D, K, uji) { return { ta: K.ta, uji: uji, ganti: !!(K.impor && K.impor.n), saldo: IM.saldo, nama_file: IM.nama, pagu: IM.pagu.items, batch: IM.batch, trx: IM.trx.map(function (t) { return { kode: t.kode, kt: t.kt, b: t.b, tgl: t.tgl, n: t.n, p: t.p, u: t.u, k: t.k, a: t.a, v: t.v, ppn: t.ppn, pph: t.pph, c: t.c }; }) }; }
  function periksa(box, D, K) {
    IM.pagu = lengkapiPagu(D); IM.kira = tentukanUnit(D, IM.pagu.items, IM.trx); var h = $('#ibHasil', box);
    h.innerHTML = '<section class="card kosong"><span class="spin"></span><b>Memeriksa ' + IM.trx.length + ' transaksi</b></section>';
    T('sibuk.imporBku', muatan(D, K, true), { batasMs: 180000 }).then(function (r) { IM.hasil = r; gambar(box, D, K); }, function (er) { h.innerHTML = '<div class="note bad"><i class="bi bi-x-octagon"></i><div><b>Berkas belum bisa diimpor.</b> ' + esc(er.message) + '</div></div>'; });
  }
  function tabelLebih(D, L) { return '<div class="tbl-wrap" style="max-height:340px;overflow:auto"><table class="tbl sb-tumpuk"><thead><tr><th>Kegiatan dan akun</th><th>Unit</th><th class="r">Pagu</th><th class="r">Terpakai</th><th class="r">Lebih</th></tr></thead><tbody>' + L.map(function (x) { return '<tr><td><b>' + esc((D._K[x[1]] || { n: x[1] }).n) + '</b><small>' + esc(x[1]) + ' · ' + esc(x[2] + ' ' + (D.akunN[x[2]] || '')) + '</small></td><td data-l="Unit">' + esc(S.namaUnit(D, x[0])) + '</td><td class="r" data-l="Pagu">' + rp(x[3]) + '</td><td class="r" data-l="Terpakai">' + rp(x[4]) + '</td><td class="r c-bad" data-l="Lebih"><b>' + rp(x[4] - x[3]) + '</b></td></tr>'; }).join('') + '</tbody></table></div>'; }
  function gambar(box, D, K) {
    var r = IM.hasil, h = $('#ibHasil', box), kt = Object.keys(r.kas), G = IM.pagu;
    h.innerHTML = '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-eye"></i>Hasil pemeriksaan</h3><span class="pill info">Belum disimpan</span></div><div class="tbl-wrap"><table class="tbl sb-tumpuk"><thead><tr><th>Kas</th><th class="r">Di tangan</th><th class="r">Belum diajukan GUP</th><th class="r">GUP diproses</th><th class="r">Besaran kas</th></tr></thead><tbody>' +
      kt.map(function (k) { var x = r.kas[k]; return '<tr><td><b>' + esc(k) + '</b><small>' + IM.batch.filter(function (b) { return b.kt === k; }).length + ' batch, ' + IM.trx.filter(function (t) { return t.kt === k; }).length + ' transaksi</small></td><td class="r ' + (x.kas < 0 ? 'c-bad' : '') + '" data-l="Di tangan"><b>' + rp(x.kas) + '</b></td><td class="r" data-l="Belum diajukan GUP">' + rp(x.belum) + '</td><td class="r" data-l="GUP diproses">' + rp(x.proses) + '</td><td class="r" data-l="Besaran kas">' + rp(x.modal) + '</td></tr>'; }).join('') + '</tbody></table></div><div class="panel-b"><ul class="sb-daftar">' +
      '<li><b>' + r.trx + ' transaksi</b>: UP dan TUP ' + rp(r.up) + (r.nLs ? ', serta ' + r.nLs + ' tagihan LS ' + rp(r.ls) + ' berstatus Pengajuan' : '') + '.</li>' +
      (G.items.length ? '<li><b>' + G.items.length + ' kegiatan belum punya unit</b> dan akan diisi otomatis: ' + G.nUsul + ' dari nama kegiatannya' + (G.sisa.length ? ', ' + G.sisa.length + ' ke unit Bersama' : '') + '. Bisa diubah nanti di Pagu Unit.</li>' : '') +
      (IM.kira ? '<li><b>' + IM.kira + ' transaksi memakai unit perkiraan</b> karena uraiannya tidak menyebut unit. Bisa dipindahkan dari rincian transaksinya.</li>' : '') +
      (r.luar.n ? '<li><b>' + r.luar.n + ' transaksi bidang lain</b> senilai ' + rp(r.luar.v) + ' mengurangi kas, tetapi tidak masuk pagu unit.</li>' : '') +
      (r.saldo ? '<li><b>Saldo awal SAKTI ' + rp(r.saldo.tambah - r.saldo.kurang) + '</b>: realisasi yang tidak ada di BKU, umumnya LS, ikut mengurangi sisa pagu. Unit dan akunnya mengikuti rincian SAKTI.</li>' : '') + '</ul>' +
      '<label class="cek" style="margin-top:12px"><input type="checkbox" id="ibSaldo"' + (IM.saldo ? ' checked' : '') + '> Sesuaikan dengan realisasi SAKTI ' + (D.bulan ? BULAN[D.bulan - 1] + ' ' + D.ta : '') + ', supaya sisa pagu langsung benar</label></div></section>' +
      (r.lebih.length ? '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-exclamation-triangle"></i>Melebihi pagu</h3><span class="pill warn">' + r.lebih.length + '</span></div><div class="panel-b" style="flex:none"><p class="desc" style="margin:0">Tetap bisa disimpan, karena ini catatan yang sudah terjadi. Periksa akunnya, atau siapkan revisi.</p></div>' + tabelLebih(D, r.lebih) + '</section>' : '') +
      '<div style="display:flex;flex-wrap:wrap;gap:8px;justify-content:flex-end"><button class="btn" id="ibBatal">Batal</button><button class="btn btn-p" id="ibOk"><i class="bi bi-save"></i>' + (r.ganti ? 'Ganti data impor' : 'Simpan ke SIBUK') + '</button></div>';
    $('#ibSaldo', h).onchange = function () { IM.saldo = this.checked; periksa(box, D, K); };
    $('#ibBatal', h).onclick = function () { IM = null; Router.tampilkan({ diam: true }); };
    $('#ibOk', h).onclick = function () {
      var b = this, kirim = function () { S.tombolSibuk(b, true, 'Menyimpan'); T('sibuk.imporBku', muatan(D, K, false), { sesudah: S.sesudah(), batasMs: 300000 }).then(function (x) { IM = null; toast(x.trx + ' transaksi masuk ke SIBUK.', 'ok', 5000); location.hash = '#/sibuk'; }, function (er) { S.tombolSibuk(b, false); toast(er.message, 'err', 9000); }); };
      if (!r.ganti) return kirim(); Modal.konfirmasi('Ganti data impor', 'Data BKU yang diimpor sebelumnya diganti dengan <b>' + esc(IM.nama) + '</b>. Pindaian bukti dan unit yang pernah diubah tetap dipertahankan bila kodenya sama.', 'Ganti').then(function (ya) { if (ya) kirim(); });
    };
  }

  // ============================ CEK SAKTI ============================
  /** Catatan SIBUK yang mestinya sudah ada di SAKTI (cair, SP2D, atau GUP diproses), tanpa saldo awal, dibandingkan per kegiatan × akun. */
  function banding(D, K) {
    var o = {}, g = function (k, a) { var x = k + '|' + a; return o[x] || (o[x] = { k: k, a: a, s: 0, c: 0, b: 0, pagu: 0 }); };
    D.alok.forEach(function (x) { var y = g(x[1], x[2]); y.s += x[4]; y.pagu += x[3]; });
    K.trx.forEach(function (t) { if (t.s === 'Batal' || t.im === 'SALDO' || !t.u) return; var y = g(t.k, t.a); if (t.s === 'Cair' || t.s === 'SP2D' || t.s === 'Proses GUP') y.c += t.br; else y.b += t.br; });
    return Object.keys(o).map(function (x) { var y = o[x]; y.d = y.s - y.c; y.sisa = y.pagu - y.s - y.b; return y; });
  }
  function halBanding(ctx, D, K) {
    var s = S.st(), f = s.bf || (s.bf = { j: 'lebih', bidang: '', cari: '' }), L = banding(D, K), J = function (fn, k) { return L.filter(fn).reduce(function (a, x) { return a + Math.abs(x[k]); }, 0); }, n = function (fn) { return L.filter(fn).length; };
    var FL = { lebih: function (x) { return x.d <= -1; }, kurang: function (x) { return x.d >= 1; }, cocok: function (x) { return Math.abs(x.d) < 1 && x.c; }, belum: function (x) { return x.b; }, '': function (x) { return x.s || x.c || x.b; } };
    ctx.el.innerHTML = S.kepala(D, 'Cek SAKTI', 'Membandingkan catatan SIBUK dengan realisasi SAKTI' + (D.bulan ? ' s.d. ' + BULAN[D.bulan - 1] : '') + ' untuk setiap kegiatan dan akun.') + (D.keg.length ?
      '<div class="kpis sb-kpis">' + [['k1', 'Cocok', n(FL.cocok) + ' akun', 'bi-check2-circle', 'Sama sampai rupiah'], ['k4', 'SIBUK lebih besar', rp(J(FL.lebih, 'd')), 'bi-exclamation-triangle', '<b>' + n(FL.lebih) + '</b> akun, perlu dicek'], ['k2', 'SAKTI lebih besar', rp(J(FL.kurang, 'd')), 'bi-graph-up-arrow', 'Umumnya LS yang tidak dicatat'], ['k3', 'Belum masuk SAKTI', rp(J(FL.belum, 'b')), 'bi-hourglass-split', 'Belum GUP atau LS belum SP2D']].map(function (x) { return '<div class="kpi ' + x[0] + '"><div class="t"><small>' + x[1] + '</small><b>' + x[2] + '</b><i class="bi ' + x[3] + '"></i></div><div class="f"><span>' + x[4] + '</span></div></div>'; }).join('') + '</div>' +
      '<div class="note"><i class="bi bi-info-circle"></i><div>' + (K.impor && K.impor.nSaldo ? 'Saldo awal SAKTI terakhir dihitung ' + S.tglId(K.impor.wSaldo) + '. Setelah laporan SAKTI baru diimpor, hitung ulang supaya sisa pagu ikut diperbarui.' : 'Saldo awal SAKTI belum dihitung, sehingga sisa pagu di dashboard belum memperhitungkan LS yang tidak dicatat di SIBUK.') + (D.terkunci ? '' : ' <button class="btn btn-sm" id="bdHit" style="margin-left:6px">' + (K.impor && K.impor.nSaldo ? 'Hitung ulang' : 'Hitung saldo awal') + '</button>') + '</div></div>' +
      '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-check2-square"></i>Per kegiatan dan akun</h3><span class="pill" id="bdN"></span></div><div class="panel-b" style="flex:none"><div class="filt sb-filt"><div class="fld"><label class="lbl" for="bdJ">Tampilkan</label><select class="sel" id="bdJ" data-f="j">' + opsi([['lebih', 'SIBUK lebih besar'], ['kurang', 'SAKTI lebih besar'], ['belum', 'Belum masuk SAKTI'], ['cocok', 'Sudah cocok']], f.j, 'Semua') + '</select></div><div class="fld"><label class="lbl" for="bdB">Bidang</label><select class="sel" id="bdB" data-f="bidang">' + opsi(D.bidang, f.bidang, 'Semua') + '</select></div><div class="fld"><label class="lbl" for="bdC">Cari</label><div class="ico-inp"><i class="bi bi-search"></i><input class="inp" type="search" id="bdC" value="' + esc(f.cari) + '" placeholder="Kegiatan atau akun" autocomplete="off"></div></div></div></div>' +
      '<div class="tbl-wrap"><table class="tbl sb-klik sb-tumpuk sb-bd"><thead><tr><th>Kegiatan dan akun</th><th class="r">Pagu</th><th class="r">Realisasi SAKTI</th><th class="r">Tercatat di SIBUK</th><th class="r">Selisih</th><th class="r">Belum masuk SAKTI</th><th class="r">Sisa pagu</th></tr></thead><tbody id="bdIsi"></tbody></table></div></section>' : '');
    S.pasangTa(ctx); if (!D.keg.length) return;
    function gambar() {
      var q = f.cari.trim().toLowerCase(), M = L.filter(function (x) { var k = D._K[x.k] || {}; return FL[f.j](x) && (!f.bidang || k.b === f.bidang) && (!q || (k.n + ' ' + x.k + ' ' + x.a + ' ' + (D.akunN[x.a] || '')).toLowerCase().indexOf(q) >= 0); }).sort(function (a, b) { return f.j === 'belum' ? b.b - a.b : Math.abs(b.d) - Math.abs(a.d); });
      $('#bdN', ctx.el).textContent = M.length + ' akun';
      $('#bdIsi', ctx.el).innerHTML = M.map(function (x) { return '<tr data-tx="' + esc(x.k + '|' + x.a) + '" tabindex="0"><td><b>' + esc((D._K[x.k] || { n: x.k }).n) + '</b><small>' + esc(x.k) + ' · ' + esc(x.a + ' ' + (D.akunN[x.a] || '(tidak ada di SAKTI)')) + '</small></td><td class="r" data-l="Pagu">' + rp(x.pagu) + '</td><td class="r real" data-l="Realisasi SAKTI">' + rp(x.s) + '</td><td class="r" data-l="Tercatat di SIBUK">' + rp(x.c) + '</td><td class="r ' + (x.d <= -1 ? 'c-bad' : '') + '" data-l="Selisih"><b>' + (Math.abs(x.d) < 1 ? '<span class="c-ok">Cocok</span>' : rp(x.d)) + '</b></td><td class="r" data-l="Belum masuk SAKTI">' + (x.b ? rp(x.b) : '-') + '</td><td class="r ' + (x.sisa < 0 ? 'c-bad' : '') + '" data-l="Sisa pagu">' + rp(x.sisa) + '</td></tr>'; }).join('') || '<tr><td colspan="7"><div class="kosong"><i class="bi bi-check2-circle"></i><b>Tidak ada akun di kelompok ini</b></div></td></tr>';
    }
    gambar(); $$('[data-f]', ctx.el).forEach(function (x) { x.onchange = function () { f[x.dataset.f] = x.value; gambar(); }; }); $('#bdC', ctx.el).oninput = S.debounce(function () { f.cari = $('#bdC', ctx.el).value; gambar(); }, 150);
    if ($('#bdHit', ctx.el)) $('#bdHit', ctx.el).onclick = function () { Kas.kirim('saldoHitung', { ta: K.ta }, { btn: this, pesan: function (r) { return r.baris + ' akun disesuaikan dengan SAKTI.'; } }); };
    var buka = function (e) { var r = e.target.closest('[data-tx]'); if (!r) return; var p = r.dataset.tx.split('|'), M = K.trx.filter(function (t) { return t.k === p[0] && t.a === p[1] && t.s !== 'Batal' && t.im !== 'SALDO' && t.u; });
      Modal.buka({ judul: (D._K[p[0]] || { n: p[0] }).n, sub: 'Akun ' + p[1] + ' · ' + M.length + ' transaksi di SIBUK', ikon: 'bi-list-ul', lebar: 860, isi: M.length ? '<div class="tbl-wrap"><table class="tbl sb-tumpuk"><thead><tr><th>Bukti</th><th>Uraian</th><th>Status</th><th class="r">Bruto</th></tr></thead><tbody>' + M.map(function (t) { return '<tr><td><b>' + esc(t.no) + '</b><small>' + S.tglId(t.tgl, false) + ' · ' + esc(t.kt) + '</small></td><td data-l="Uraian"><span>' + esc(t.n) + (t.c ? '<small>' + esc(t.c) + '</small>' : '') + '</span></td><td data-l="Status">' + esc(t.s) + '</td><td class="r" data-l="Bruto">' + rp(t.br) + '</td></tr>'; }).join('') + '</tbody></table></div>' : '<p class="muted">Tidak ada transaksi SIBUK di akun ini. Realisasinya berasal dari pembayaran yang tidak dicatat di SIBUK, umumnya LS.</p>', kaki: '<button class="btn btn-p" data-tutup>Tutup</button>' }); };
    $('#bdIsi', ctx.el).onclick = buka; $('#bdIsi', ctx.el).onkeydown = function (e) { if (e.key === 'Enter') buka(e); };
  }
  return { tab: tab, halBanding: halBanding, tentukanUnit: tentukanUnit, lengkapiPagu: lengkapiPagu, banding: banding };
};
