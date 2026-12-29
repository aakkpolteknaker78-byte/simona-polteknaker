/* SI-MONA — modul SIBUK (keuangan AAKK). Hanya tampil untuk Super Admin dan Pengelola Keuangan AAKK;
   server memeriksa ulang setiap permintaan. Angka pagu & realisasi berasal dari laporan SAKTI yang sudah diimpor. */
window.SibukModul = function (H) {
  'use strict';
  var $ = H.$, $$ = H.$$, esc = H.esc, opsi = H.opsi, toast = H.toast, Modal = H.Modal, Q = H.Q, T = H.T, Router = H.Router, Sesi = H.Sesi, BULAN = H.BULAN;
  var ROLES = [H.R_SA, H.R_PKA];

  function st() { var h = H.hst(); return h.sibuk || (h.sibuk = { ta: '', bidang: '', status: '', cari: '' }); }
  function pl() { var t = st().ta; return t ? { ta: t } : {}; }
  function sesudah() { return [['sibuk.data', pl()], ['sibuk.kas', pl()]]; }
  function sa() { return Sesi.adalah(H.R_SA); }

  // ---------- olah model ----------
  function siapkan(D) {
    if (D._siap || !D.siap) return D;
    var U = {}, K = {}, X = {}; D.unit.forEach(function (u) { U[u.id] = u; }); (D.luar || []).forEach(function (k) { X[k.k] = k; }); D.keg.forEach(function (k) { K[k.k] = k; k.bagi = {}; k.belum = 0; k.rinci = []; });
    D.det.forEach(function (d) { if (K[d[0]]) K[d[0]].rinci.push({ a: d[1], d: d[2], n: d[3], pagu: d[4], sd: d[5], bagi: d[6] }); });
    D.alok.forEach(function (a) { var k = K[a[1]]; if (a[0] === '') k.belum += a[3]; else if (a[0] !== '*') k.bagi[a[0]] = (k.bagi[a[0]] || 0) + a[3]; });
    Object.defineProperty(D, '_siap', { value: true }); Object.defineProperty(D, '_U', { value: U }); Object.defineProperty(D, '_K', { value: K }); Object.defineProperty(D, '_X', { value: X });
    return D;
  }
  /** Rekap per unit untuk bidang kegiatan tertentu. '' = belum dibagi, '*' = realisasi yang tidak dapat dipisah. */
  function rekap(D, bidang) {
    var o = {}, tot = { pagu: 0, sd: 0 };
    D.alok.forEach(function (a) {
      var k = D._K[a[1]]; if (bidang && k.b !== bidang) return;
      var x = o[a[0]] || (o[a[0]] = { id: a[0], pagu: 0, sd: 0, keg: {} });
      x.pagu += a[3]; x.sd += a[4]; if (a[3] || a[4]) { var g = x.keg[a[1]] || (x.keg[a[1]] = { pagu: 0, sd: 0 }); g.pagu += a[3]; g.sd += a[4]; }
      tot.pagu += a[3]; tot.sd += a[4];
    });
    return { u: o, tot: tot };
  }
  function namaUnit(D, id) { return id === '' ? 'Belum dibagi' : (D._U[id] ? D._U[id].n : 'Unit terhapus'); }
  /** Unit sebuah transaksi. Tanpa unit = belanja bidang lain yang dibayar dari kas AAKK. */
  function unitTrx(D, t) { return t.u ? namaUnit(D, t.u) : ((D._X[t.k] || {}).b || 'Bidang lain') + ' (di luar pagu unit)'; }
  function pesanSoal(s) {
    var rc = s.a ? ' <small>' + esc(s.a) + '</small>' : '';
    if (s.t === 'nama') return 'Nama berubah dari "' + esc(s.lama) + '" menjadi "' + esc(s.baru) + '"' + rc + '. Pastikan unitnya masih tepat.';
    if (s.t === 'baru') return 'Rincian baru belum punya unit: ' + esc(s.baru) + ', ' + Fmt.rp(s.nilai) + rc + '.';
    if (s.t === 'hilang') return 'Rincian "' + esc(s.lama) + '" tidak ada lagi di laporan SAKTI terakhir' + rc + '.';
    if (s.t === 'bagi') return 'Pagu "' + esc(s.baru) + '" berubah, selisih ' + Fmt.rp(s.nilai) + ' belum dibagi' + rc + '.';
    return 'Laporan SAKTI terakhir tidak memuat rincian, sehingga pembagian memakai rincian dari impor sebelumnya' + (Math.abs(s.nilai) >= 1 ? ' (selisih pagu ' + Fmt.rp(s.nilai) + ')' : '') + '.';
  }

  // ---------- kerangka halaman bersama ----------
  function kepala(D, judul, isi) {
    var s = st();
    return '<section class="card pagehd"><div><div class="eyebrow"><i class="bi bi-wallet2"></i>SIBUK · Keuangan AAKK</div><h2>' + judul + '</h2><p>' + isi + '</p></div><span class="sp"></span>' +
      '<div class="sb-ta"><label class="lbl" for="sbTa">Tahun anggaran</label><select class="sel" id="sbTa">' + opsi(D.daftarTa.map(function (t) { return [t.ta, t.ta + (t.terkunci ? ' (terkunci)' : '')]; }), D.ta) + '</select></div></section>' +
      (D.terkunci ? '<div class="note warn"><i class="bi bi-lock"></i><div><b>TA ' + D.ta + ' terkunci.</b> Data hanya bisa dilihat. ' + (sa() ? '<a href="#/sibuk/atur">Buka kunci</a> bila ada koreksi.' : 'Hubungi Super Admin bila ada koreksi.') + '</div></div>' : '') +
      (!D.keg.length ? '<div class="note"><i class="bi bi-info-circle"></i><div>Belum ada data SAKTI TA ' + D.ta + ' untuk Bidang I dan Bidang III. <a href="#/import">Impor laporan GLP039</a> sampai tingkat Akun dan Item.</div></div>' : '');
  }
  function pasangTa(ctx) { var x = $('#sbTa', ctx.el); if (x) x.onchange = function () { st().ta = this.value; Router.tampilkan({ diam: true }); }; }
  function halaman(ctx, fn) {
    return Promise.all([Q('sibuk.data', pl()), Q('sibuk.kas', pl())]).then(function (h) {
      var D = h[0]; if (ctx.basi()) return;
      if (!D.siap) return belumSiap(ctx);
      siapkan(D); return fn(D, h[1]);
    }, function (er) {
      if (/tidak dikenal/i.test(er.message)) throw new Error('Backend belum memuat modul SIBUK. Perbarui Sibuk, Config, Core, dan Modul di Apps Script, lalu deploy versi baru.');
      throw er;
    });
  }
  function belumSiap(ctx) {
    ctx.el.innerHTML = '<section class="card kosong"><i class="bi bi-wallet2"></i><b>SIBUK belum disiapkan</b>' + (sa() ?
      '<p>Aplikasi akan membuat spreadsheet khusus SIBUK di Google Drive Anda, terpisah dari database SI-MONA. Cukup sekali.</p><button class="btn btn-p" id="sbSiap"><i class="bi bi-magic"></i>Siapkan SIBUK</button>' :
      '<p>Minta Super Admin membuka menu ini dan menekan "Siapkan SIBUK".</p>') + '</section>';
    var b = $('#sbSiap', ctx.el); if (b) b.onclick = function () {
      H.tombolSibuk(b, true, 'Menyiapkan');
      T('sibuk.siapkan', {}, { sesudah: sesudah() }).then(function () { toast('SIBUK siap dipakai.'); Router.muatUlang(); }, function (er) { H.tombolSibuk(b, false); toast(er.message, 'err'); });
    };
  }
  function bar(p) { return '<div class="mini-bar" style="margin:4px 0 0"><i style="width:' + Math.max(0, Math.min(100, p)) + '%"></i></div>'; }
  function kpi(c, l, v, ic, f) { return '<div class="kpi ' + c + '"><div class="t"><small>' + l + '</small><b title="' + v + '">' + v + '</b><i class="bi ' + ic + '"></i></div><div class="f"><span>' + f + '</span></div></div>'; }

  // ============================ DASHBOARD ============================
  function dashboard(ctx, D, K) {
    var s = st(), R = rekap(D, s.bidang), belum = R.u[''] ? R.u[''].pagu : 0;
    var keg = D.keg.filter(function (k) { return !s.bidang || k.b === s.bidang; }), nBagi = keg.filter(function (k) { return k.cara && Math.abs(k.belum) < 1; }).length, periksa = keg.filter(function (k) { return k.soal.length; });
    // pemakaian menurut SIBUK (dihitung server) per unit
    var P = {}, tot = { up: 0, ls: 0, pk: 0 };
    D.pos.forEach(function (x) { var k = D._K[x[1]]; if (s.bidang && (!k || k.b !== s.bidang)) return; var y = P[x[0]] || (P[x[0]] = { id: x[0], pagu: 0, up: 0, ls: 0, pk: 0, sd: 0, keg: {} }); y.pagu += x[3] + x[4]; y.up += x[5]; y.ls += x[6]; y.pk += x[7]; var g = y.keg[x[1]] || (y.keg[x[1]] = { pagu: 0, up: 0, ls: 0, pk: 0, sd: 0 }); g.pagu += x[3] + x[4]; g.up += x[5]; g.ls += x[6]; g.pk += x[7]; tot.up += x[5]; tot.ls += x[6]; tot.pk += x[7]; });
    Object.keys(R.u).forEach(function (id) { if (P[id]) { P[id].sd = R.u[id].sd; Object.keys(R.u[id].keg).forEach(function (k) { if (P[id].keg[k]) P[id].keg[k].sd = R.u[id].keg[k].sd; }); } });
    var unit = Object.keys(P).map(function (id) { return P[id]; }).filter(function (x) { return x.pagu || x.up || x.ls || x.pk; }).sort(function (a, b) { return b.pagu - a.pagu; }), pakai = tot.up + tot.ls, sisa = R.tot.pagu - pakai - tot.pk, tak = R.u['*'], luar = K.trx.reduce(function (a, t) { return a + (!t.u && t.s !== 'Batal' && t.j === 'UP' ? t.br : 0); }, 0);
    ctx.el.innerHTML = kepala(D, 'Dashboard SIBUK', 'Pagu, pemakaian, dan kas UP unit di Bidang I dan Bidang III.') + (D.keg.length ?
      '<div class="tabs" role="group" aria-label="Pilih bidang">' + [['', 'Semua']].concat(D.bidang.map(function (b) { return [b, b + ' · ' + Sesi.boot.bidangNama[b]]; })).map(function (b) { return '<button type="button" data-bd="' + esc(b[0]) + '" class="' + (s.bidang === b[0] ? 'on' : '') + '" aria-pressed="' + (s.bidang === b[0]) + '">' + esc(b[1]) + '</button>'; }).join('') + '</div>' +
      '<div class="kpis sb-kpis5">' +
      kpi('k1', 'Pagu', Fmt.rp(R.tot.pagu), 'bi-cash-stack', '<b>' + nBagi + '</b> dari ' + keg.length + ' kegiatan sudah dibagi') +
      kpi('k3', 'Terpakai di SIBUK', Fmt.rp(pakai), 'bi-receipt', 'UP ' + Fmt.rp(tot.up) + (K.impor && K.impor.nSaldo ? ' · LS dan saldo awal ' : ' · LS ') + Fmt.rp(tot.ls)) +
      kpi('k5 sb-rp', 'Panjar belum SPJ', Fmt.rp(tot.pk), 'bi-cash-coin', 'Pagunya ditahan sampai SPJ') +
      kpi('k4', 'Sisa pagu', Fmt.rp(sisa), 'bi-hourglass-split', '<b>' + Fmt.pct(H.pct(pakai, R.tot.pagu), 1) + '</b> sudah terpakai') +
      kpi('k2', 'Realisasi SAKTI', Fmt.rp(R.tot.sd), 'bi-graph-up-arrow', (D.bulan ? 's.d. ' + BULAN[D.bulan - 1] + ', ' : '') + '<b>' + Fmt.pct(H.pct(R.tot.sd, R.tot.pagu), 1) + '</b> dari pagu') + '</div>' +
      (Math.abs(belum) >= 1 ? '<div class="note warn"><i class="bi bi-exclamation-triangle"></i><div><b>' + Fmt.rp(belum) + ' belum dibagi ke unit.</b> <a href="#/sibuk/pagu?status=belum">Atur di Pagu Unit</a>.</div></div>' : '') +
      (periksa.length ? '<div class="note warn"><i class="bi bi-search"></i><div><b>' + periksa.length + ' kegiatan perlu diperiksa</b> karena laporan SAKTI berubah. <a href="#/sibuk/pagu?status=periksa">Lihat kegiatannya</a>.</div></div>' : '') +
      (K.kt.length || !D.terkunci ? Kas.radar(K, true) : '') +
      (luar ? '<div class="note"><i class="bi bi-info-circle"></i><div>Kas AAKK juga membayar belanja bidang lain sebesar <b>' + Fmt.rp(luar) + '</b>. Belanja ini mengurangi kas, tetapi tidak masuk pagu unit di bawah.</div></div>' : '') +
      (!K.trx.length && !D.terkunci ? '<div class="note"><i class="bi bi-file-earmark-arrow-up"></i><div>Sudah punya catatan di BKU Excel? <a href="#/sibuk/atur?tab=impor">Impor BKU</a> supaya saldonya langsung terisi.</div></div>' : '') +
      '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-buildings"></i>Pagu dan pemakaian per unit</h3><span class="pill">' + unit.length + ' unit</span><span class="sp"></span><button class="btn btn-sm" id="sbUn"><i class="bi bi-file-earmark-excel"></i>Unduh data</button></div><div class="tbl-wrap"><table class="tbl sb-klik sb-tumpuk"><thead><tr><th>Unit</th><th class="r">Pagu</th><th class="r">UP</th><th class="r">LS</th><th class="r">Panjar</th><th class="r">Sisa</th><th>Terpakai</th><th class="r">Realisasi SAKTI</th></tr></thead><tbody>' +
      unit.map(function (x) { var u = D._U[x.id] || {}, si = x.pagu - x.up - x.ls - x.pk, p = H.pct(x.up + x.ls, x.pagu); return '<tr data-unit="' + esc(x.id) + '" tabindex="0"><td><b>' + esc(namaUnit(D, x.id)) + '</b><small>' + Object.keys(x.keg).length + ' kegiatan' + (u.pic ? ' · PIC ' + esc(u.pic) : '') + '</small></td><td class="r" data-l="Pagu">' + Fmt.rp(x.pagu) + '</td><td class="r" data-l="UP">' + Fmt.rp(x.up) + '</td><td class="r" data-l="LS">' + Fmt.rp(x.ls) + '</td><td class="r" data-l="Panjar">' + Fmt.rp(x.pk) + '</td><td class="r ' + (si < 0 ? 'c-bad' : '') + '" data-l="Sisa"><b>' + Fmt.rp(si) + '</b></td><td data-l="Terpakai" style="min-width:100px"><span>' + Fmt.pct(p, 1) + bar(p) + '</span></td><td class="r real" data-l="Realisasi SAKTI">' + Fmt.rp(x.sd) + '</td></tr>'; }).join('') +
      (Math.abs(belum) >= 1 ? '<tr class="sb-belum"><td><b>Belum dibagi</b><small>Belum punya unit</small></td><td class="r" data-l="Pagu">' + Fmt.rp(belum) + '</td><td class="r sb-hp">-</td><td class="r sb-hp">-</td><td class="r sb-hp">-</td><td class="r" data-l="Sisa">' + Fmt.rp(belum) + '</td><td class="sb-hp">-</td><td class="r real" data-l="Realisasi SAKTI">' + Fmt.rp(R.u[''].sd) + '</td></tr>' : '') +
      (tak && Math.abs(tak.sd) >= 1 ? '<tr class="sb-belum"><td><b>Realisasi belum terpisah</b><small>Dari rincian yang pagunya dibagi ke beberapa unit</small></td><td class="r sb-hp">-</td><td class="r sb-hp">-</td><td class="r sb-hp">-</td><td class="r sb-hp">-</td><td class="r sb-hp">-</td><td class="sb-hp">-</td><td class="r real" data-l="Realisasi SAKTI">' + Fmt.rp(tak.sd) + '</td></tr>' : '') +
      '</tbody><tfoot><tr><td>Total</td><td class="r" data-l="Pagu">' + Fmt.rp(R.tot.pagu) + '</td><td class="r" data-l="UP">' + Fmt.rp(tot.up) + '</td><td class="r" data-l="LS">' + Fmt.rp(tot.ls) + '</td><td class="r" data-l="Panjar">' + Fmt.rp(tot.pk) + '</td><td class="r" data-l="Sisa">' + Fmt.rp(sisa) + '</td><td data-l="Terpakai">' + Fmt.pct(H.pct(pakai, R.tot.pagu), 1) + '</td><td class="r" data-l="Realisasi SAKTI">' + Fmt.rp(R.tot.sd) + '</td></tr></tfoot></table></div><div class="panel-b" style="flex:none"><p class="hint" style="margin:0">Pemakaian SIBUK dan realisasi SAKTI tidak dijumlahkan. Transaksi UP baru muncul di SAKTI setelah dipertanggungjawabkan.</p></div></section>' : '');
    pasangTa(ctx); if ($('#sbUn', ctx.el)) $('#sbUn', ctx.el).onclick = function () { Kas.unduhData(D, K); };
    var buka = function (id) { modalUnitKeg(D, P[id]); };
    ctx.el.addEventListener('click', function (e) {
      var b = e.target.closest('[data-bd]'); if (b) { s.bidang = b.getAttribute('data-bd'); return Router.tampilkan({ diam: true }); }
      var u = e.target.closest('tr[data-unit]'); if (u) buka(u.getAttribute('data-unit'));
    });
    ctx.el.addEventListener('keydown', function (e) { if (e.key === 'Enter' && e.target.matches('tr[data-unit]')) buka(e.target.getAttribute('data-unit')); });
  }
  function modalUnitKeg(D, x) {
    var L = Object.keys(x.keg).sort(function (a, b) { return x.keg[b].pagu - x.keg[a].pagu; });
    Modal.buka({ judul: namaUnit(D, x.id), sub: 'TA ' + D.ta + ' · ' + L.length + ' kegiatan · pagu ' + Fmt.rp(x.pagu), ikon: 'bi-building', lebar: 960,
      isi: '<div class="tbl-wrap"><table class="tbl sb-tumpuk"><thead><tr><th>Kegiatan</th><th class="r">Pagu</th><th class="r">UP dan LS</th><th class="r">Panjar</th><th class="r">Sisa</th><th class="r">Realisasi SAKTI</th></tr></thead><tbody>' + L.map(function (k) { var g = x.keg[k], kg = D._K[k] || { n: k, b: 'Tidak ada di laporan terakhir' }; return '<tr><td><b>' + esc(kg.n) + '</b><small>' + esc(k) + ' · ' + esc(kg.b) + (kg.cara === 'RINCI' ? ' · sebagian rincian' : '') + '</small></td><td class="r" data-l="Pagu">' + Fmt.rp(g.pagu) + '</td><td class="r" data-l="UP dan LS">' + Fmt.rp(g.up + g.ls) + '</td><td class="r" data-l="Panjar">' + Fmt.rp(g.pk) + '</td><td class="r" data-l="Sisa"><b>' + Fmt.rp(g.pagu - g.up - g.ls - g.pk) + '</b></td><td class="r real" data-l="Realisasi SAKTI">' + Fmt.rp(g.sd) + '</td></tr>'; }).join('') + '</tbody></table></div>',
      kaki: '<button class="btn btn-p" data-tutup>Tutup</button>' });
  }

  // ============================ PAGU UNIT ============================
  function paguUnit(ctx, D, K) {
    var s = st(); if (ctx.q.status) { s.status = ctx.q.status; history.replaceState(null, '', '#/sibuk/pagu'); }
    var usul = D.terkunci ? [] : usulan(D);
    ctx.el.innerHTML = kepala(D, 'Pagu Unit', 'Tentukan unit untuk setiap kegiatan. Pagunya terisi dari SAKTI dan ikut berubah saat laporan baru diimpor.') + (D.keg.length ?
      (usul.length ? '<div class="note"><i class="bi bi-lightbulb"></i><div><b>' + usul.length + ' kegiatan sudah bisa diusulkan unitnya</b> dari namanya. Usulan baru disimpan setelah Anda periksa. <button class="btn btn-sm" id="sbUsul" style="margin-left:6px">Periksa usulan</button></div></div>' : '') +
      (D.hilang.length ? '<div class="note warn"><i class="bi bi-exclamation-triangle"></i><div><b>' + D.hilang.length + ' kegiatan yang pernah dibagi tidak ada di laporan SAKTI terakhir:</b> ' + D.hilang.map(function (h) { return esc((h.n ? h.n + ' ' : '') + '(' + h.k + ')'); }).join(', ') + '.</div></div>' : '') +
      '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-list-check"></i>Kegiatan</h3><span class="pill" id="sbN"></span><span class="sp"></span>' + (D.terkunci ? '' : '<button class="btn btn-sm" id="sbMut"><i class="bi bi-arrow-left-right"></i>Mutasi antar unit</button>') + '</div><div class="panel-b" style="flex:none"><div class="filt sb-filt">' +
      '<div class="fld"><label class="lbl" for="sbB">Bidang</label><select class="sel" id="sbB" name="bidang">' + opsi(D.bidang.map(function (b) { return [b, b + ' — ' + Sesi.boot.bidangNama[b]]; }), s.bidang, 'Semua') + '</select></div>' +
      '<div class="fld"><label class="lbl" for="sbS">Status</label><select class="sel" id="sbS" name="status">' + opsi([['belum', 'Belum selesai dibagi'], ['selesai', 'Sudah dibagi'], ['periksa', 'Perlu diperiksa']], s.status, 'Semua') + '</select></div>' +
      '<div class="fld"><label class="lbl" for="sbC">Cari</label><div class="ico-inp"><i class="bi bi-search"></i><input class="inp" id="sbC" type="search" placeholder="Nama kegiatan, kode, atau unit" value="' + esc(s.cari) + '" autocomplete="off"></div></div></div></div>' +
      '<div class="tbl-wrap"><table class="tbl sb-klik sb-tumpuk"><thead><tr><th>Kegiatan</th><th class="r">Pagu SAKTI</th><th>Unit</th><th class="r">Belum dibagi</th><th class="r"><span class="sr">Aksi</span></th></tr></thead><tbody id="sbIsi"></tbody></table></div></section>' + Kas.daftarMutasi(D, K) : '');
    pasangTa(ctx); if (!D.keg.length) return;
    function gambar() {
      var q = s.cari.trim().toLowerCase();
      var L = D.keg.filter(function (k) {
        var selesai = k.cara && Math.abs(k.belum) < 1;
        if (s.bidang && k.b !== s.bidang) return false;
        if (s.status === 'belum' && selesai || s.status === 'selesai' && !selesai || s.status === 'periksa' && !k.soal.length) return false;
        return !q || (k.n + ' ' + k.k + ' ' + Object.keys(k.bagi).map(function (u) { return namaUnit(D, u); }).join(' ')).toLowerCase().indexOf(q) >= 0;
      });
      $('#sbN', ctx.el).textContent = L.length + ' dari ' + D.keg.length;
      $('#sbIsi', ctx.el).innerHTML = L.map(function (k) {
        var u = Object.keys(k.bagi).sort(function (a, b) { return k.bagi[b] - k.bagi[a]; });
        return '<tr data-keg="' + esc(k.k) + '"><td><b>' + esc(k.n) + '</b><small>' + esc(k.k) + ' · ' + esc(k.b) + '</small>' + (k.soal.length ? '<span class="pill warn" style="margin-top:5px"><i class="bi bi-search"></i>' + k.soal.length + ' perlu diperiksa</span>' : '') + '</td><td class="r" data-l="Pagu SAKTI">' + Fmt.rp(k.pagu) + '</td><td data-l="Unit"><div class="sb-unit">' +
          (u.length ? u.slice(0, 4).map(function (id) { return '<span class="pill" title="' + esc(namaUnit(D, id)) + ' ' + Fmt.rp(k.bagi[id]) + '">' + esc(namaUnit(D, id)) + '</span>'; }).join('') + (u.length > 4 ? '<span class="pill">+' + (u.length - 4) + '</span>' : '') : '<span class="muted">Belum ada</span>') + '</div></td><td class="r" data-l="Belum dibagi">' + (Math.abs(k.belum) < 1 ? '<span class="c-ok"><i class="bi bi-check-lg"></i><span class="sr">Selesai</span></span>' : '<span class="c-warn">' + Fmt.rp(k.belum) + '</span>') + '</td><td class="r"><button class="btn btn-sm" type="button" aria-label="' + (D.terkunci ? 'Lihat ' : 'Atur unit ') + esc(k.n) + '">' + (D.terkunci ? 'Lihat' : 'Atur') + '</button></td></tr>';
      }).join('') || '<tr><td colspan="5"><div class="kosong"><i class="bi bi-funnel"></i><b>Tidak ada kegiatan yang cocok</b>Ubah bidang, status, atau kata pencarian.</div></td></tr>';
    }
    gambar();
    $$('#sbB,#sbS', ctx.el).forEach(function (x) { x.onchange = function () { s[this.name] = this.value; gambar(); }; });
    $('#sbC', ctx.el).oninput = H.debounce(function () { s.cari = $('#sbC', ctx.el).value; gambar(); }, 150);
    if ($('#sbMut', ctx.el)) $('#sbMut', ctx.el).onclick = function () { Kas.modalMutasi(D, K); };
    if ($('#sbUsul', ctx.el)) $('#sbUsul', ctx.el).onclick = function () { modalUsulan(D, usul); };
    $('#sbIsi', ctx.el).onclick = function (e) { var tr = e.target.closest('tr[data-keg]'); if (tr) modalAtur(D, D._K[tr.getAttribute('data-keg')]); };
  }

  // ---------- usulan unit dari kata kunci ----------
  function kata(t) { return ' ' + String(t || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim() + ' '; }
  /** Unit dengan kata kunci terpanjang yang cocok utuh. Seri antar-unit = tidak diusulkan. */
  function cocokUnit(D, teks) {
    var t = kata(teks), best = 0, id = null;
    D.unit.forEach(function (u) {
      if (!u.aktif || u.bersama) return;
      String(u.kata || '').split(',').forEach(function (w) { w = kata(w); if (w.length < 4 || t.indexOf(w) < 0) return; if (w.length > best) { best = w.length; id = u.id; } else if (w.length === best && id !== u.id) id = null; });
    });
    return id;
  }
  function usulan(D) {
    var out = [];
    D.keg.forEach(function (k) {
      if (k.cara) return;
      var u = cocokUnit(D, k.n);
      if (u) return out.push({ k: k, item: { k: k.k, cara: 'UTUH', unit: u }, teks: esc(namaUnit(D, u)) });
      var bs = D.unit.filter(function (x) { return x.bersama && x.b === k.b && x.aktif; })[0], hit = {}, kena = 0;
      var rc = k.rinci.map(function (r) { var id = cocokUnit(D, r.n); if (id) kena++; else id = bs && bs.id; if (id) hit[id] = (hit[id] || 0) + r.pagu; return { a: r.a, d: r.d, bagi: id ? [[id, null]] : [] }; });
      if (kena) out.push({ k: k, item: { k: k.k, cara: 'RINCI', rinci: rc }, teks: Object.keys(hit).sort(function (a, b) { return hit[b] - hit[a]; }).map(function (id) { return esc(namaUnit(D, id)) + ' <small style="display:inline;white-space:nowrap">' + Fmt.rp(hit[id]) + '</small>'; }).join('<br>') });
    });
    return out;
  }
  function modalUsulan(D, L) {
    var m = Modal.buka({ judul: 'Usulan unit', sub: 'Dicocokkan dari nama kegiatan dan rincian dengan kata kunci unit', ikon: 'bi-lightbulb', lebar: 900, kunci: true,
      isi: '<p class="muted" style="margin:0 0 12px">Hapus centang pada usulan yang tidak tepat. Rincian yang tidak menyebut unit dimasukkan ke unit Bersama. Semua masih bisa diubah setelah disimpan.</p><div class="tbl-wrap"><table class="tbl"><thead><tr><th style="width:44px"><input type="checkbox" id="usAll" checked aria-label="Pilih semua"></th><th>Kegiatan</th><th class="r">Pagu</th><th>Usulan unit</th></tr></thead><tbody>' +
        L.map(function (x, i) { return '<tr><td><input type="checkbox" class="usCk" data-i="' + i + '" checked aria-label="' + esc(x.k.n) + '"></td><td><b>' + esc(x.k.n) + '</b><small>' + esc(x.k.k) + ' · ' + esc(x.k.b) + (x.item.cara === 'RINCI' ? ' · dibagi per rincian' : '') + '</small></td><td class="r">' + Fmt.rp(x.k.pagu) + '</td><td>' + x.teks + '</td></tr>'; }).join('') + '</tbody></table></div>',
      kaki: '<span class="sp" id="usN"></span><button class="btn" data-tutup>Batal</button><button class="btn btn-p" id="usOk"><i class="bi bi-save"></i>Simpan usulan terpilih</button>' });
    var ck = $$('.usCk', m.el), n = function () { var c = ck.filter(function (x) { return x.checked; }).length; $('#usN', m.el).textContent = c + ' dari ' + L.length + ' dipilih'; $('#usOk', m.el).disabled = !c; $('#usAll', m.el).checked = c === L.length; };
    n(); $('#usAll', m.el).onchange = function () { var v = this.checked; ck.forEach(function (x) { x.checked = v; }); n(); }; ck.forEach(function (x) { x.onchange = n; });
    $('#usOk', m.el).onclick = function () { simpanPagu(D, ck.filter(function (x) { return x.checked; }).map(function (x) { return L[x.getAttribute('data-i')].item; }), this, m); };
  }
  function simpanPagu(D, items, btn, m) {
    H.tombolSibuk(btn, true, 'Menyimpan');
    return T('sibuk.paguSimpan', { ta: D.ta, items: items }, { sesudah: sesudah() }).then(function (r) { m.tutup(); toast('Pembagian ' + r.kegiatan + ' kegiatan tersimpan.'); Router.muatUlang(); }, function (er) { H.tombolSibuk(btn, false); toast(er.message, 'err'); });
  }

  // ---------- atur satu kegiatan ----------
  function opsiUnit(D, bidang, val, kosong, ekstra) {
    var g = D.bidang.slice().sort(function (a) { return a === bidang ? -1 : 1; });
    return '<option value="">' + esc(kosong || 'Pilih unit') + '</option>' + (ekstra || '') + g.map(function (b) {
      var L = D.unit.filter(function (u) { return u.b === b && (u.aktif || u.id === val); });
      return L.length ? '<optgroup label="' + esc(b) + '">' + L.map(function (u) { return '<option value="' + esc(u.id) + '"' + (u.id === val ? ' selected' : '') + '>' + esc(u.n) + (u.aktif ? '' : ' (nonaktif)') + '</option>'; }).join('') + '</optgroup>' : '';
    }).join('');
  }
  function modalAtur(D, k) {
    var ro = D.terkunci, adaRinci = k.rinci.length > 0, cara = k.cara || 'UTUH', unit = k.unit || '';
    var R = k.rinci.map(function (r) { return { a: r.a, d: r.d, n: r.n, pagu: r.pagu, sd: r.sd, multi: r.bagi.length > 1 || (r.bagi[0] && r.bagi[0][1] !== null), bagi: r.bagi.map(function (b) { return [b[0], b[1]]; }) }; });
    var m = Modal.buka({ judul: k.n, sub: k.k + ' · ' + k.b + ' · pagu ' + Fmt.rp(k.pagu), ikon: 'bi-pie-chart', lebar: 920, kunci: !ro, isi: '<div id="atSoal"></div><div id="atIsi"></div>',
      kaki: '<span class="sp" id="atInfo" aria-live="polite"></span>' + (k.cara && !ro ? '<button class="btn btn-d" id="atHapus">Hapus pembagian</button>' : '') + '<button class="btn" data-tutup>' + (ro ? 'Tutup' : 'Batal') + '</button>' + (ro ? '' : '<button class="btn btn-p" id="atOk"><i class="bi bi-save"></i>Simpan</button>') });
    if (k.soal.length) $('#atSoal', m.el).innerHTML = '<div class="note warn" style="margin-bottom:14px"><i class="bi bi-search"></i><div><b>Perlu diperiksa</b><ul style="margin:4px 0 0;padding-left:18px">' + k.soal.slice(0, 8).map(function (s) { return '<li>' + pesanSoal(s) + '</li>'; }).join('') + (k.soal.length > 8 ? '<li>dan ' + (k.soal.length - 8) + ' lainnya</li>' : '') + '</ul>' + (ro ? '' : 'Tanda ini hilang setelah pembagian diperiksa dan disimpan lagi.') + '</div></div>';
    var box = $('#atIsi', m.el);
    function isiR(r) { return r.multi ? r.bagi.reduce(function (a, b) { return a + (Number(b[1]) || 0); }, 0) : (r.bagi[0] ? r.pagu : 0); }
    function info() {
      var x = $('#atInfo', m.el);
      if (cara === 'UTUH') { x.textContent = unit ? Fmt.rp(k.pagu) + ' ke ' + namaUnit(D, unit) : ''; return; }
      var j = R.reduce(function (a, r) { return a + isiR(r); }, 0), tot = R.reduce(function (a, r) { return a + r.pagu; }, 0), n = R.filter(function (r) { return r.bagi.length; }).length;
      x.textContent = n + ' dari ' + R.length + ' rincian · ' + (Math.abs(tot - j) < 1 ? 'semua pagu sudah dibagi' : 'sisa ' + Fmt.rp(tot - j));
    }
    function barisR(r, i) {
      var dis = ro ? ' disabled' : '';
      var x = '<tr><td>' + esc(r.n) + '<small>' + esc(r.d) + '</small></td><td class="r">' + Fmt.rp(r.pagu) + '</td><td style="min-width:230px"><select class="sel" data-r="' + i + '" aria-label="Unit untuk ' + esc(r.n) + '"' + dis + '>' + opsiUnit(D, k.b, r.multi ? '' : (r.bagi[0] || [''])[0], 'Pilih unit', '<option value="*"' + (r.multi ? ' selected' : '') + '>Bagi ke beberapa unit</option>') + '</select>';
      if (r.multi) {
        var sisa = r.pagu - isiR(r);
        x += '<div class="sb-bagi">' + r.bagi.map(function (b, j) { return '<div><select class="sel" data-r="' + i + '" data-j="' + j + '" aria-label="Unit ke-' + (j + 1) + '"' + dis + '>' + opsiUnit(D, k.b, b[0]) + '</select><input class="inp r num" inputmode="numeric" data-v="' + i + '" data-j="' + j + '" value="' + (b[1] ? Fmt.angka(b[1]) : '') + '" placeholder="Nilai (Rp)" aria-label="Nilai unit ke-' + (j + 1) + '"' + dis + '>' + (ro ? '' : '<button class="btn btn-sm btn-ic" type="button" data-hp="' + i + '" data-j="' + j + '" aria-label="Hapus unit ini"><i class="bi bi-x-lg"></i></button>') + '</div>'; }).join('') +
          '<div class="kaki">' + (ro ? '' : '<button class="btn btn-sm" type="button" data-tb="' + i + '"><i class="bi bi-plus-lg"></i>Tambah unit</button>') + '<span data-sisa="' + i + '" class="' + (Math.abs(sisa) < 1 ? 'c-ok' : 'c-bad') + '">' + teksSisa(sisa) + '</span></div></div>';
      }
      return x + '</td></tr>';
    }
    function teksSisa(s) { return Math.abs(s) < 1 ? 'Pas' : s > 0 ? 'Kurang ' + Fmt.rp(s) : 'Lebih ' + Fmt.rp(-s); }
    function gambar() {
      var h = '<div class="tabs sb-cara" role="radiogroup" aria-label="Cara pembagian"><button type="button" role="radio" data-cr="UTUH" aria-checked="' + (cara === 'UTUH') + '" class="' + (cara === 'UTUH' ? 'on' : '') + '"' + (ro ? ' disabled' : '') + '>Satu unit</button><button type="button" role="radio" data-cr="RINCI" aria-checked="' + (cara === 'RINCI') + '" class="' + (cara === 'RINCI' ? 'on' : '') + '"' + (ro || !adaRinci ? ' disabled' : '') + '>Per rincian</button></div>';
      if (cara === 'UTUH') h += '<div class="fld" style="max-width:420px"><label class="lbl" for="atU">Unit yang memegang seluruh pagu kegiatan ini</label><select class="sel" id="atU"' + (ro ? ' disabled' : '') + '>' + opsiUnit(D, k.b, unit) + '</select></div>' + (adaRinci ? '' : '<p class="hint">Pembagian per rincian memerlukan laporan GLP039 sampai tingkat Akun dan Item.</p>');
      else {
        var ak = '';
        h += (ro ? '' : '<div class="sb-isi"><label class="lbl" for="atB">Isi rincian yang masih kosong dengan</label><select class="sel" id="atB">' + opsiUnit(D, k.b, (D.unit.filter(function (u) { return u.bersama && u.b === k.b; })[0] || {}).id) + '</select><button class="btn" type="button" id="atIsiKosong">Isi</button></div>') +
          '<div class="tbl-wrap"><table class="tbl sb-rinci"><thead><tr><th>Rincian</th><th class="r">Pagu</th><th>Unit</th></tr></thead><tbody>' + R.map(function (r, i) { var g = ''; if (r.a !== ak) { ak = r.a; g = '<tr class="ro"><td colspan="3">' + esc(D.akunN[r.a] || 'Akun') + ' (' + esc(r.a) + ')</td></tr>'; } return g + barisR(r, i); }).join('') + '</tbody></table></div>';
      }
      var gl = $('.mdl-b', m.el).scrollTop; box.innerHTML = h; $('.mdl-b', m.el).scrollTop = gl; info();
    }
    gambar();
    box.addEventListener('click', function (e) {
      var b = e.target.closest('button'); if (!b || b.disabled) return;
      if (b.dataset.cr) { if (cara !== b.dataset.cr) { cara = b.dataset.cr; if (cara === 'RINCI' && unit && !R.some(function (r) { return r.bagi.length; })) R.forEach(function (r) { r.bagi = [[unit, null]]; }); gambar(); } }
      else if (b.id === 'atIsiKosong') { var u = $('#atB', box).value; if (!u) return toast('Pilih unitnya dulu.', 'warn'); R.forEach(function (r) { if (!r.bagi.length) r.bagi = [[u, null]]; }); gambar(); }
      else if (b.dataset.tb) { R[b.dataset.tb].bagi.push(['', null]); gambar(); }
      else if (b.dataset.hp) { var r = R[b.dataset.hp]; r.bagi.splice(b.dataset.j, 1); if (!r.bagi.length) r.multi = false; gambar(); }
    });
    box.addEventListener('change', function (e) {
      var t = e.target;
      if (t.id === 'atU') { unit = t.value; info(); }
      else if (t.dataset.r !== undefined && t.dataset.j !== undefined) { R[t.dataset.r].bagi[t.dataset.j][0] = t.value; info(); }
      else if (t.dataset.r !== undefined) { var r = R[t.dataset.r]; if (t.value === '*') { r.multi = true; r.bagi = [[(r.bagi[0] || [''])[0], null], ['', null]]; gambar(); } else { var tadi = r.multi; r.multi = false; r.bagi = t.value ? [[t.value, null]] : []; if (tadi) gambar(); else info(); } }
      else if (t.dataset.v !== undefined) t.value = t.value ? Fmt.angka(H.angkaDari(t.value)) : '';
    });
    box.addEventListener('input', function (e) { var t = e.target; if (t.dataset.v === undefined) return; var r = R[t.dataset.v]; r.bagi[t.dataset.j][1] = H.angkaDari(t.value); var s = r.pagu - isiR(r), x = $('[data-sisa="' + t.dataset.v + '"]', box); x.textContent = teksSisa(s); x.className = Math.abs(s) < 1 ? 'c-ok' : 'c-bad'; info(); });
    if (ro) return;
    $('#atOk', m.el).onclick = function () {
      if (cara === 'UTUH') { if (!unit) return toast('Pilih unitnya dulu.', 'err'); return simpanPagu(D, [{ k: k.k, cara: 'UTUH', unit: unit }], this, m); }
      var salah = R.filter(function (r) { return r.multi && (Math.abs(r.pagu - isiR(r)) >= 1 || r.bagi.some(function (b) { return !b[0] || !b[1]; })); })[0];
      if (salah) return toast('Lengkapi pembagian "' + salah.n + '": pilih unit dan isi nilai sampai pas.', 'err');
      simpanPagu(D, [{ k: k.k, cara: 'RINCI', rinci: R.filter(function (r) { return r.bagi.length; }).map(function (r) { return { a: r.a, d: r.d, bagi: r.multi ? r.bagi : [[r.bagi[0][0], null]] }; }) }], this, m);
    };
    if ($('#atHapus', m.el)) $('#atHapus', m.el).onclick = function () { var b = this; Modal.konfirmasi('Hapus pembagian', 'Hapus pembagian unit untuk <b>' + esc(k.n) + '</b>? Pagunya kembali berstatus belum dibagi.', 'Hapus', true).then(function (ya) { if (ya) simpanPagu(D, [{ k: k.k, cara: '' }], b, m); }); };
  }

  // ============================ UNIT & TAHUN ANGGARAN ============================
  var AKSI = { siapkan: 'Menyiapkan SIBUK', bagi_pagu: 'Membagi pagu', ubah_unit: 'Mengubah unit', tambah_unit: 'Menambah unit', tambah_ta: 'Menambah tahun', kunci_ta: 'Mengunci tahun', buka_ta: 'Membuka kunci tahun', buka_up: 'Membuka kas UP', ubah_up: 'Mengubah besaran UP', cek_kas: 'Mencocokkan kas', tambah_trx: 'Mencatat transaksi', ubah_trx: 'Mengubah transaksi', batal_trx: 'Membatalkan transaksi', balik_trx: 'Membuat pembalik', status_ls: 'Mengubah status LS', unggah_bukti: 'Mengunggah bukti', tambah_pk: 'Mencatat panjar', kembali_pk: 'Uang panjar kembali', batal_pk: 'Membatalkan panjar', ajukan_gup: 'Mengajukan GUP', cair_gup: 'GUP cair', batal_gup: 'Membatalkan pengajuan GUP', mutasi_pagu: 'Mutasi pagu', ubah_pengaturan: 'Mengubah pengaturan', ubah_pajak: 'Mengubah pajak', tambah_pajak: 'Menambah pajak', impor_bku: 'Mengimpor BKU', hapus_impor: 'Menghapus data impor BKU', saldo_sakti: 'Menghitung saldo awal SAKTI', pindah_unit: 'Memindahkan unit transaksi' };
  var TAB = [['unit', 'Unit', 'bi-buildings'], ['ta', 'Tahun anggaran', 'bi-calendar3'], ['pajak', 'Pajak', 'bi-percent'], ['up', 'UP, nomor, tanda tangan', 'bi-sliders'], ['impor', 'Impor BKU', 'bi-file-earmark-arrow-up'], ['log', 'Riwayat', 'bi-clock-history']];
  function atur(ctx, D, K, log) {
    var s = st(); if (ctx.q.tab) { s.tab = ctx.q.tab; history.replaceState(null, '', '#/sibuk/atur'); } var tab = s.tab || 'unit';
    var hit = {}; D.keg.forEach(function (k) { Object.keys(k.bagi).forEach(function (u) { hit[u] = (hit[u] || 0) + 1; }); });
    ctx.el.innerHTML = kepala(D, 'Pengaturan SIBUK', 'Unit, tahun anggaran, pajak, kas UP, nomor dokumen, penanda tangan, dan impor BKU.') +
      '<div class="tabs" role="tablist">' + TAB.map(function (t) { return '<button type="button" role="tab" data-tb="' + t[0] + '" class="' + (tab === t[0] ? 'on' : '') + '" aria-selected="' + (tab === t[0]) + '"><i class="bi ' + t[2] + '"></i>' + t[1] + '</button>'; }).join('') + '</div><div id="atBox" class="isi-hal"></div>';
    pasangTa(ctx); var box = $('#atBox', ctx.el);
    $$('[data-tb]', ctx.el).forEach(function (b) { b.onclick = function () { s.tab = b.getAttribute('data-tb'); Router.tampilkan({ diam: true }); }; });
    if (tab === 'pajak') return Kas.tabPajak(box, D, K);
    if (tab === 'up') return Kas.tabUp(box, D, K);
    if (tab === 'impor') return Impor.tab(box, D, K);
    if (tab === 'unit') box.innerHTML = '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-buildings"></i>Unit</h3><span class="pill">' + D.unit.filter(function (u) { return u.aktif; }).length + ' aktif</span><span class="sp"></span><button class="btn btn-sm btn-g" id="unAdd"><i class="bi bi-plus-lg"></i>Tambah unit</button></div><div class="tbl-wrap"><table class="tbl"><thead><tr><th>Unit</th><th>PIC</th><th>Kata kunci usulan</th><th class="r">Kegiatan TA ' + D.ta + '</th><th>Status</th><th class="r"><span class="sr">Aksi</span></th></tr></thead><tbody>' +
      D.bidang.map(function (b) { return '<tr class="ro"><td colspan="6">' + esc(b + ' — ' + Sesi.boot.bidangNama[b]) + '</td></tr>' + D.unit.filter(function (u) { return u.b === b; }).map(function (u) { return '<tr><td><b>' + esc(u.n) + '</b>' + (u.bersama ? '<small>Untuk belanja yang dipakai bersama</small>' : '') + '</td><td>' + (esc(u.pic) || '<span class="muted" style="white-space:nowrap">Belum diisi</span>') + '</td><td class="muted">' + (esc(u.kata) || '-') + '</td><td class="r">' + (hit[u.id] || 0) + '</td><td><span class="pill dot ' + (u.aktif ? 'ok' : 'bad') + '">' + (u.aktif ? 'Aktif' : 'Nonaktif') + '</span></td><td class="r"><button class="btn btn-sm btn-ic" data-un="' + esc(u.id) + '" aria-label="Ubah ' + esc(u.n) + '"><i class="bi bi-pencil"></i></button></td></tr>'; }).join(''); }).join('') + '</tbody></table></div></section>';
    if (tab === 'ta') box.innerHTML = '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-calendar3"></i>Tahun anggaran</h3><span class="sp"></span>' + (sa() ? '<button class="btn btn-sm" id="taAdd"><i class="bi bi-plus-lg"></i>Tambah tahun</button>' : '<span class="meta">Diatur Super Admin</span>') + '</div><div class="tbl-wrap"><table class="tbl"><thead><tr><th>Tahun</th><th>Status</th><th>Data SAKTI</th><th>Perubahan terakhir</th><th class="r"><span class="sr">Aksi</span></th></tr></thead><tbody>' +
      D.daftarTa.map(function (t) { return '<tr><td><b>' + t.ta + '</b></td><td><span class="pill ' + (t.terkunci ? 'warn' : 'ok') + '"><i class="bi ' + (t.terkunci ? 'bi-lock' : 'bi-unlock') + '"></i>' + (t.terkunci ? 'Terkunci' : 'Terbuka') + '</span></td><td>' + (t.sakti ? 'Sudah diimpor' : '<span class="muted">Belum ada</span>') + '</td><td>' + (t.waktu ? H.tglId(t.waktu) + '<small>' + esc(t.oleh) + (t.alasan ? ' · ' + esc(t.alasan) : '') + '</small>' : '-') + '</td><td class="r">' + (sa() ? '<button class="btn btn-sm" data-ta="' + t.ta + '" data-kunci="' + (t.terkunci ? '' : '1') + '">' + (t.terkunci ? 'Buka kunci' : 'Kunci') + '</button>' : '') + '</td></tr>'; }).join('') + '</tbody></table></div></section>';
    if (tab === 'log') box.innerHTML = '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-clock-history"></i>Riwayat perubahan</h3><span class="sp"></span><span class="meta">' + log.length + ' terakhir</span></div><div class="tbl-wrap"><table class="tbl"><thead><tr><th>Waktu</th><th>Pengguna</th><th>Perubahan</th></tr></thead><tbody>' +
      log.map(function (l) { return '<tr><td style="white-space:nowrap">' + H.tglId(l.waktu) + '</td><td>' + esc(l.user) + '</td><td><b>' + esc(AKSI[l.aksi] || l.aksi) + '</b>' + (l.ta ? ' · TA ' + esc(l.ta) : '') + '<small>' + esc([l.objek, l.detail].filter(Boolean).join(' · ')) + '</small></td></tr>'; }).join('') + '</tbody></table></div></section>';
    if ($('#unAdd', ctx.el)) $('#unAdd', ctx.el).onclick = function () { modalUnit(D, null); };
    if ($('#taAdd', ctx.el)) $('#taAdd', ctx.el).onclick = function () { modalTa(D); };
    ctx.el.addEventListener('click', function (e) {
      var u = e.target.closest('[data-un]'); if (u) return modalUnit(D, D._U[u.getAttribute('data-un')]);
      var t = e.target.closest('[data-ta]'); if (t) (t.getAttribute('data-kunci') ? kunciTa : bukaTa)(D, t.getAttribute('data-ta'));
    });
  }
  function kirimTa(p, pesan, gagal) { return T('sibuk.taAtur', p, { sesudah: sesudah().concat([['sibuk.log', {}]]) }).then(function () { toast(pesan); Router.muatUlang(); return true; }, gagal || function (er) { toast(er.message, 'err'); }); }
  function kunciTa(D, ta) {
    var b = String(D.ta) === String(ta) ? D.keg.reduce(function (a, k) { return a + Math.abs(k.belum); }, 0) : 0;
    formTa('Kunci TA ' + ta, '<p style="margin-top:0">Setelah dikunci, semua pencatatan SIBUK serta impor SAKTI, historis, dan RPD untuk TA ' + ta + ' ditolak sampai kuncinya dibuka lagi. Data tetap bisa dilihat dan dicetak.</p>' + (b >= 1 ? '<div class="note warn" style="margin-bottom:14px"><i class="bi bi-exclamation-triangle"></i><div>Masih ada ' + Fmt.rp(b) + ' yang belum dibagi ke unit.</div></div>' : '') + '<div class="fld"><label class="lbl" for="taAl">Alasan</label><input class="inp" id="taAl" name="alasan" maxlength="300"><span class="hint">Wajib bila masih ada panjar, GUP, atau bukti UP yang belum selesai.</span></div>', 'Kunci TA ' + ta, function (f, g) { return kirimTa({ ta: ta, aksi: 'kunci', alasan: f.alasan.value.trim() }, 'TA ' + ta + ' terkunci.', g); });
  }
  function formTa(judul, isi, label, fn) {
    var m = Modal.buka({ judul: judul, ikon: 'bi-calendar3', lebar: 460, isi: '<form id="fTa" novalidate>' + isi + '</form>', kaki: '<button class="btn" data-tutup>Batal</button><button class="btn btn-p" id="taOk">' + label + '</button>' }), f = $('#fTa', m.el), b = $('#taOk', m.el);
    f.onsubmit = function (e) { e.preventDefault(); b.click(); };
    b.onclick = function () { H.tombolSibuk(b, true, 'Menyimpan'); fn(f, function (er) { H.tombolSibuk(b, false); H.tampilSalah(f, er); }).then(function (ok) { if (ok) m.tutup(); }); };
  }
  function bukaTa(D, ta) { formTa('Buka kunci TA ' + ta, '<div class="fld"><label class="lbl" for="taAl">Alasan membuka kunci</label><input class="inp" id="taAl" name="alasan" maxlength="300"><span class="hint">Tercatat di riwayat perubahan.</span></div>', 'Buka kunci', function (f, g) { return kirimTa({ ta: ta, aksi: 'buka', alasan: f.alasan.value.trim() }, 'Kunci TA ' + ta + ' dibuka.', g); }); }
  function modalTa(D) { var n = Math.max.apply(null, D.daftarTa.map(function (t) { return t.ta; })) + 1; formTa('Tambah tahun anggaran', '<div class="fld"><label class="lbl" for="taTh">Tahun</label><input class="inp" id="taTh" name="ta" inputmode="numeric" maxlength="4" value="' + n + '"><span class="hint">Pagunya terisi setelah laporan SAKTI tahun itu diimpor.</span></div>', 'Tambah', function (f, g) { return kirimTa({ ta: f.ta.value.trim(), aksi: 'tambah' }, 'TA ' + f.ta.value.trim() + ' ditambahkan.', g); }); }
  function modalUnit(D, u) {
    var baru = !u; u = u || { b: D.bidang[0], n: '', pic: '', kata: '', aktif: true };
    var m = Modal.buka({ judul: baru ? 'Tambah unit' : 'Ubah unit', ikon: 'bi-building', lebar: 560,
      isi: '<form id="fUn" novalidate><div class="fld"><label class="lbl" for="unN">Nama unit</label><input class="inp" id="unN" name="nama" maxlength="80" value="' + esc(u.n) + '"></div><div class="g2f"><div class="fld"><label class="lbl" for="unB">Bidang</label><select class="sel" id="unB" name="bidang">' + opsi(D.bidang.map(function (b) { return [b, b + ' — ' + Sesi.boot.bidangNama[b]]; }), u.b) + '</select></div><div class="fld"><label class="lbl" for="unA">Status</label><select class="sel" id="unA" name="aktif">' + opsi([['YA', 'Aktif'], ['TIDAK', 'Nonaktif']], u.aktif ? 'YA' : 'TIDAK') + '</select></div></div><div class="fld"><label class="lbl" for="unP">PIC</label><input class="inp" id="unP" name="pic" maxlength="80" value="' + esc(u.pic) + '"></div>' +
        (u.bersama ? '' : '<div class="fld"><label class="lbl" for="unK">Kata kunci usulan</label><input class="inp" id="unK" name="kata" maxlength="300" value="' + esc(u.kata) + '"><span class="hint">Pisahkan dengan koma. Kegiatan yang namanya memuat kata ini diusulkan ke unit ini.</span></div>') + '</form>',
      kaki: '<button class="btn" data-tutup>Batal</button><button class="btn btn-p" id="unOk"><i class="bi bi-save"></i>Simpan</button>' });
    var f = $('#fUn', m.el), b = $('#unOk', m.el); f.onsubmit = function (e) { e.preventDefault(); b.click(); };
    b.onclick = function () {
      var d = { id: u.id || '' }; $$('[name]', f).forEach(function (x) { d[x.name] = x.value.trim(); }); H.tombolSibuk(b, true, 'Menyimpan');
      T('sibuk.unitSimpan', d, { sesudah: sesudah().concat([['sibuk.log', {}]]) }).then(function () { m.tutup(); toast(baru ? 'Unit ditambahkan.' : 'Unit diperbarui.'); Router.muatUlang(); }, function (er) { H.tombolSibuk(b, false); H.tampilSalah(f, er); });
    };
  }

  // ============================ PENDAFTARAN HALAMAN ============================
  var alatUnduh = Object.assign({}, H, { unitTrx: unitTrx, namaUnit: namaUnit }), Unduh = window.SibukUnduh(alatUnduh);
  var Kas = window.SibukKas(Object.assign({}, H, { Unduh: Unduh, st: st, sesudah: sesudah, sa: sa, kepala: kepala, pasangTa: pasangTa, namaUnit: namaUnit, unitTrx: unitTrx, opsiUnit: opsiUnit, cocokUnit: cocokUnit, usulan: usulan }));
  var Impor = window.SibukImpor(Object.assign({}, H, { st: st, sesudah: sesudah, sa: sa, kepala: kepala, pasangTa: pasangTa, namaUnit: namaUnit, unitTrx: unitTrx, cocokUnit: cocokUnit, usulan: usulan, Kas: Kas })); alatUnduh.banding = Impor.banding;
  var HAL = {
    '': [['Dashboard SIBUK', 'Keuangan Subbag AAKK'], dashboard], trx: [['Transaksi', 'UP dan LS'], Kas.halTrx], pk: [['Panjar Kerja', 'Uang muka kegiatan'], Kas.halPk],
    gup: [['Revolving & GUP', 'Kas UP dan penggantiannya'], Kas.halGup], banding: [['Cek SAKTI', 'Catatan SIBUK dan realisasi SAKTI'], Impor.halBanding], pagu: [['Pagu Unit', 'Pembagian pagu SAKTI ke unit'], paguUnit], atur: [['Pengaturan SIBUK', 'Keuangan Subbag AAKK'], null]
  };
  Router.daftar('sibuk', {
    roles: ROLES, judul: function (r) { return (HAL[r.arg] || HAL[''])[0]; }, kerangka: 'tabel',
    muat: function (o) { return sesudah().concat(o && o.arg === 'atur' ? [['sibuk.log', {}]] : []); },
    render: function (ctx) {
      if (ctx.arg === 'atur') { var lg = Q('sibuk.log', {}); lg.catch(function () { }); return halaman(ctx, function (D, K) { return lg.then(function (l) { if (!ctx.basi()) atur(ctx, D, K, l); }); }); }
      return halaman(ctx, function (D, K) { (HAL[ctx.arg] || HAL[''])[1](ctx, D, K); });
    }
  });
};
