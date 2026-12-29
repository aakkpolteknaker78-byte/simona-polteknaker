/* SI-MONA — SIBUK: unduhan Excel.
   1. Unduh BKU  : untuk Bendahara, satu lembar per batch, susunannya sama dengan BKU Excel yang biasa dipakai.
   2. Unduh data : untuk pengelola, semua transaksi dalam satu lembar, susunannya sama dengan berkas "BKU siap impor". */
window.SibukUnduh = function (S) {
  'use strict';
  var KOL = ['NO', 'tanggal', 'No. Inv./ Kuitansi', 'Uraian Belanja', 'RO', 'akun', 'Kegiatan', 'Jenis Belanja', 'Jumlah', 'PPN', 'PPH', 'Total Pajak', 'Unit', 'Status'], LEBAR = [5, 11, 17, 62, 28, 9, 34, 28, 15, 13, 13, 13, 22, 14];
  var RP = '#,##0;[Red]-#,##0;"-"', GARIS = { style: 'thin', color: { rgb: '9AA5B1' } }, KOTAK = { top: GARIS, bottom: GARIS, left: GARIS, right: GARIS };
  function huruf(i) { return String.fromCharCode(65 + i); }
  function gaya(o) { return Object.assign({ font: { name: 'Arial Narrow', sz: 10, bold: !!o.tebal, color: { rgb: o.warna || '000000' } }, alignment: { vertical: o.tengah ? 'center' : 'top', horizontal: o.rata || (o.masuk ? 'left' : undefined), indent: o.masuk || undefined, wrapText: !!o.lipat } }, o.kotak === false ? {} : { border: KOTAK }, o.isi ? { fill: { patternType: 'solid', fgColor: { rgb: o.isi } } } : {}, o.fmt ? { numFmt: o.fmt } : {}); }
  function sel(v, o) { o = o || {}; var c = { s: gaya(o) }; if (o.f) { c.t = 'n'; c.f = o.f; c.v = v; } else if (typeof v === 'number') { c.t = 'n'; c.v = v; } else { c.t = 's'; c.v = v == null ? '' : String(v); } if (o.fmt) c.z = o.fmt; return c; }
  function serial(iso) { var p = String(iso).split('-'); return Date.UTC(p[0], p[1] - 1, p[2]) / 86400000 + 25569; }
  function tglPanjang(iso) { var p = String(iso).split('-'); return Number(p[2]) + ' ' + S.BULAN[p[1] - 1] + ' ' + p[0]; }
  function angka(n) { return Fmt.angka(n); }
  /** SBA.001.051.0G → 026.01.DL.2238.SBA.001.051.G, seperti di BKU. */
  function ro(K, k) { return [K.konf.MAK_AWALAN, String(k).replace(/\.0([A-Z])$/, '.$1')].filter(Boolean).join('.'); }
  function kegiatan(D, k) { return (D._K[k] || D._X[k] || { n: k }).n; }
  function uraian(t) { var p = String(t.p || ''); return t.n + (p && p !== 'Tidak disebut di BKU' && t.n.toLowerCase().indexOf(p.toLowerCase()) < 0 ? ' an. ' + p : ''); }
  function pajak(t) { var ppn = 0, pph = 0; t.x.forEach(function (x) { if (/ppn/i.test(x[1])) ppn += x[3]; else pph += x[3]; }); return [ppn, pph]; }
  function urut(L) { return L.slice().sort(function (a, z) { if (a.im === 'BKU' && z.im === 'BKU') return a.no < z.no ? -1 : 1; return a.tgl < z.tgl ? -1 : a.tgl > z.tgl ? 1 : a.no < z.no ? -1 : 1; }); }
  function namaLembar(b) { var p = b.kt.split(' '); return 'BKU-' + p[0] + ' ' + b.i + ' ' + p[1]; }

  /** Lembar kosong + penulis sel. */
  function lembar(lebar) { var ws = { '!cols': lebar.map(function (w) { return { wch: w }; }), '!rows': [] }, m = 0, k = 0; return { ws: ws, tulis: function (r, c, v, o) { ws[huruf(c) + r] = sel(v, o); if (r > m) m = r; if (c > k) k = c; }, selesai: function () { ws['!ref'] = 'A1:' + huruf(k) + m; ws['!margins'] = { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 }; return ws; } }; }
  function isiBaris(L, D, K, trx, mulai) {
    urut(trx).forEach(function (t, i) {
      var r = mulai + i, pj = pajak(t);
      L.tulis(r, 0, i + 1, { rata: 'center' }); L.tulis(r, 1, serial(t.tgl), { fmt: 'dd/mm/yyyy', rata: 'center' }); L.tulis(r, 2, t.no); L.tulis(r, 3, uraian(t), { lipat: true }); L.tulis(r, 4, ro(K, t.k)); L.tulis(r, 5, Number(t.a), { rata: 'center' });
      L.tulis(r, 6, kegiatan(D, t.k), { lipat: true }); L.tulis(r, 7, D.akunN[t.a] || '', { lipat: true }); L.tulis(r, 8, t.br, { fmt: RP }); L.tulis(r, 9, pj[0], { fmt: RP }); L.tulis(r, 10, pj[1], { fmt: RP }); L.tulis(r, 11, pj[0] + pj[1], { fmt: RP, f: 'J' + r + '+K' + r }); L.tulis(r, 12, S.unitTrx(D, t), { lipat: true, masuk: 1 }); L.tulis(r, 13, t.s, { rata: 'center' });
    });
    return mulai + trx.length;
  }
  function kepala(L, judul) { KOL.forEach(function (k, i) { L.tulis(1, i, k, { tebal: true, rata: 'center', isi: '0B2E59', warna: 'FFFFFF', lipat: true }); L.tulis(2, i, i === 3 ? judul : '', { tebal: true, rata: 'center', lipat: true, isi: 'EAF1FB' }); }); }
  function jumlah(L, r, trx) { var J = [0, 0, 0]; trx.forEach(function (t) { var p = pajak(t); J[0] += t.br; J[1] += p[0]; J[2] += p[1]; }); for (var c = 0; c < KOL.length; c++) L.tulis(r, c, c === 7 ? 'JUMLAH' : '', { tebal: true, isi: 'EAF1FB' }); [J[0], J[1], J[2], J[1] + J[2]].forEach(function (v, i) { var h = huruf(8 + i); L.tulis(r, 8 + i, v, { tebal: true, isi: 'EAF1FB', fmt: RP, f: trx.length ? 'SUM(' + h + '3:' + h + (r - 1) + ')' : '0' }); }); return J[0]; }

  /** Ringkasan kas satu batch. Selisih yang tidak berasal dari belanja batch ini (panjar, ubah besaran) ditulis di baris sendiri. */
  function hitungBatch(K, b) {
    var trx = K.trx.filter(function (t) { return t.b === b.id && t.s !== 'Batal'; }), langsung = 0, spjPk = 0; trx.forEach(function (t) { if (t.pk) spjPk += t.br; else langsung += t.br; });
    var pk = K.pk.filter(function (x) { return x.b === b.id && !x.batal; }).reduce(function (a, x) { return a + x.v - x.kb; }, 0), kt = K.kt.filter(function (x) { return x.id === b.kt; })[0], aktif = kt && kt.batch.kode === b.kode;
    var ubah = K.modal.filter(function (m) { return m.kt === b.kt && !m.im && m.n !== 'Kas awal' && m.tgl >= b.mulai && (!b.tutup || m.tgl < b.tutup); }).reduce(function (a, m) { return a + m.v; }, 0);
    var sisa = b.awal + ubah - langsung - pk; if (aktif) sisa = kt.kas;
    else {   // batch yang ditutup lewat aplikasi: kas penutup = kas awal batch berikutnya dikurangi uang masuk yang membukanya
      var nx = K.semuaBatch.filter(function (x) { return x.kt === b.kt && x.i === b.i + 1; })[0], g = nx && !nx.im ? K.gup.filter(function (x) { return x.kt === b.kt && x.s === 'Cair' && x.cair === nx.mulai; }) : []; if (g.length === 1) sisa = nx.awal - g[0].msk;
    }
    return { trx: trx, spj: langsung + spjPk, sisa: sisa, lain: sisa - (b.awal - langsung - spjPk), aktif: aktif };
  }
  function lembarBatch(D, K, b) {
    var L = lembar(LEBAR), h = hitungBatch(K, b); kepala(L, 'Uang muka ' + angka(b.awal) + ' · kas dibuka ' + tglPanjang(b.mulai)); L.ws['!rows'][0] = { hpt: 18 }; L.ws['!rows'][1] = { hpt: 18 };
    var r = isiBaris(L, D, K, h.trx, 3); jumlah(L, r, h.trx); var q = r + 2;
    ['Uang Muka', 'Total SPJ', h.lain ? 'Panjar dan perubahan kas' : '', 'Sisa Uang Muka'].filter(Boolean).forEach(function (t, i) { L.tulis(q, 7 + i, t, { tebal: true, rata: 'center', lipat: true, isi: 'EAF1FB' }); });
    L.tulis(q + 1, 6, 'Kas ' + b.kt, { tebal: true }); L.tulis(q + 1, 7, b.awal, { fmt: RP }); L.tulis(q + 1, 8, h.spj, { fmt: RP, f: 'I' + r });
    if (h.lain) { L.tulis(q + 1, 9, h.lain, { fmt: RP }); L.tulis(q + 1, 10, h.sisa, { tebal: true, fmt: RP, f: 'H' + (q + 1) + '-I' + (q + 1) + '+J' + (q + 1) }); } else L.tulis(q + 1, 9, h.sisa, { tebal: true, fmt: RP, f: 'H' + (q + 1) + '-I' + (q + 1) });
    L.jumlahBaris = r; return { ws: L.selesai(), h: h, sel: { muka: 'H' + (q + 1), spj: 'I' + (q + 1), lain: h.lain ? 'J' + (q + 1) : '', sisa: (h.lain ? 'K' : 'J') + (q + 1) } };
  }
  function lembarLs(D, K, trx) { var L = lembar(LEBAR); kepala(L, 'Pembayaran langsung (LS) TA ' + K.ta); L.ws['!rows'][0] = { hpt: 18 }; L.ws['!rows'][1] = { hpt: 18 }; var r = isiBaris(L, D, K, trx, 3); jumlah(L, r, trx); return L.selesai(); }
  function lembarPanjar(D, K, pk) {
    var J = ['NO', 'Nomor PK', 'Tanggal', 'Kas', 'Penerima', 'Keperluan', 'Unit', 'Nilai', 'Sudah SPJ', 'Kembali', 'Sisa', 'Batas SPJ'], L = lembar([5, 20, 12, 11, 28, 46, 24, 15, 15, 15, 15, 12]); J.forEach(function (k, i) { L.tulis(1, i, k, { tebal: true, rata: 'center', isi: '0B2E59', warna: 'FFFFFF' }); });
    pk.forEach(function (x, i) { var r = i + 2; [i + 1, x.no, serial(x.tgl), x.kt, x.p, x.n, S.unitTrx(D, x), x.v, x.spj, x.kb].forEach(function (v, c) { L.tulis(r, c, v, c === 2 ? { fmt: 'dd/mm/yyyy' } : c > 6 ? { fmt: RP } : { lipat: c === 5 }); }); L.tulis(r, 10, x.sisa, { fmt: RP, f: 'H' + r + '-I' + r + '-J' + r }); L.tulis(r, 11, x.batas ? serial(x.batas) : '', { fmt: 'dd/mm/yyyy' }); }); return L.selesai();
  }
  function lembarRekap(D, K, BT) {
    var L = lembar([14, 10, 14, 11, 17, 17, 20, 17, 26]), J = ['Kas', 'Batch', 'Kas dibuka', 'Bukti', 'Uang Muka', 'Total SPJ', 'Panjar dan perubahan kas', 'Sisa', 'Uang masuk dan selisih sesudahnya'];
    L.tulis(1, 0, 'REKAP BUKU KAS UMUM SUBBAG AAKK TA ' + K.ta, { tebal: true, kotak: false }); L.tulis(2, 0, 'Dibuat dari SIBUK per ' + tglPanjang(K.hari), { kotak: false }); J.forEach(function (k, i) { L.tulis(4, i, k, { tebal: true, rata: 'center', isi: '0B2E59', warna: 'FFFFFF', lipat: true }); }); L.ws['!rows'][3] = { hpt: 28 };
    BT.forEach(function (x, i) {
      var r = i + 5, b = x.b, h = x.o.h, n = "'" + x.nama + "'!", nx = BT[i + 1] && BT[i + 1].b.kt === b.kt && BT[i + 1].b.i === b.i + 1 ? BT[i + 1] : null; L.tulis(r, 0, b.kt); L.tulis(r, 1, b.i, { rata: 'center' }); L.tulis(r, 2, serial(b.mulai), { fmt: 'dd/mm/yyyy', rata: 'center' }); L.tulis(r, 3, h.trx.length, { rata: 'center' });
      L.tulis(r, 4, b.awal, { fmt: RP, f: n + x.o.sel.muka }); L.tulis(r, 5, h.spj, { fmt: RP, f: n + x.o.sel.spj }); if (x.o.sel.lain) L.tulis(r, 6, h.lain, { fmt: RP, f: n + x.o.sel.lain }); else L.tulis(r, 6, 0, { fmt: RP }); L.tulis(r, 7, h.sisa, { tebal: true, fmt: RP, f: 'E' + r + '-F' + r + '+G' + r }); if (nx) L.tulis(r, 8, nx.b.awal - h.sisa, { fmt: RP, f: 'E' + (r + 1) + '-H' + r }); else L.tulis(r, 8, h.aktif ? 'Batch berjalan' : '', { rata: 'center' });
    });
    var a = BT.length + 5; J.forEach(function (_, c) { L.tulis(a, c, c === 0 ? 'JUMLAH SPJ' : '', { tebal: true, isi: 'EAF1FB' }); }); L.tulis(a, 5, BT.reduce(function (s, x) { return s + x.o.h.spj; }, 0), { tebal: true, isi: 'EAF1FB', fmt: RP, f: 'SUM(F5:F' + (a - 1) + ')' }); L.tulis(a, 3, BT.reduce(function (s, x) { return s + x.o.h.trx.length; }, 0), { tebal: true, isi: 'EAF1FB', rata: 'center', f: 'SUM(D5:D' + (a - 1) + ')' });
    return L.selesai();
  }
  /** Satu pengajuan GUP. Bila isinya persis satu batch, dipakai lembar batch lengkap dengan sisa uang mukanya. */
  function lembarGup(D, K, g) {
    var trx = K.trx.filter(function (t) { return t.g === g.id && t.s !== 'Batal'; }), b = K.semuaBatch.filter(function (x) { return x.id === g.b; })[0], sama = b && K.trx.filter(function (t) { return t.b === b.id && t.s !== 'Batal'; });
    if (sama && sama.length === trx.length && sama.every(function (t) { return t.g === g.id; })) return { nama: namaLembar(b), ws: lembarBatch(D, K, b).ws };
    var L = lembar(LEBAR); kepala(L, 'Pengajuan ' + g.no + ' · kas ' + g.kt + ', ' + tglPanjang(g.tgl)); L.ws['!rows'][0] = { hpt: 18 }; L.ws['!rows'][1] = { hpt: 18 }; jumlah(L, isiBaris(L, D, K, trx, 3), trx); return { nama: g.no.replace(/[^A-Za-z0-9 -]+/g, '-').slice(0, 31), ws: L.selesai() };
  }
  /** o = { kt: kantong atau '' (semua), batch: id atau '' (semua), ls: true/false } atau { gup: pengajuan } → { nama, wb } */
  function susun(D, K, o) {
    if (o.gup) { var gx = lembarGup(D, K, o.gup), sh = {}; sh[gx.nama] = gx.ws; return { nama: gx.nama + ' TA ' + K.ta + '.xlsx', wb: { SheetNames: [gx.nama], Sheets: sh } }; }
    var B = K.semuaBatch.filter(function (b) { return (!o.kt || b.kt === o.kt) && (!o.batch || b.id === o.batch); }), wb = { SheetNames: [], Sheets: {} }, tambah = function (n, ws) { wb.SheetNames.push(n); wb.Sheets[n] = ws; };
    var urutan = K.kantong, BT = B.sort(function (a, z) { return a.kt === z.kt ? a.i - z.i : urutan.indexOf(a.kt) - urutan.indexOf(z.kt); }).map(function (b) { return { b: b, nama: namaLembar(b), o: lembarBatch(D, K, b) }; });
    var ls = o.batch || !o.ls ? [] : K.trx.filter(function (t) { return t.j === 'LS' && t.im !== 'SALDO' && t.s !== 'Batal' && (!o.kt || t.kt === 'LS ' + o.kt.split(' ')[1]); }), pk = o.batch ? [] : K.pk.filter(function (x) { return x.sisa > 0 && (!o.kt || x.kt === o.kt); });
    if (BT.length > 1) tambah('REKAP', lembarRekap(D, K, BT)); BT.forEach(function (x) { tambah(x.nama, x.o.ws); }); if (ls.length) tambah('LS', lembarLs(D, K, ls)); if (pk.length) tambah('PK', lembarPanjar(D, K, pk));
    return { wb: wb, nama: (o.batch ? BT[0].nama : 'BKU ' + (o.kt || 'semua kas')) + ' TA ' + K.ta + '.xlsx' };
  }

  // ============================ UNDUH DATA ============================
  var KOP = { tebal: true, rata: 'center', isi: '0B2E59', warna: 'FFFFFF', lipat: true, tengah: true }, JML = { tebal: true, isi: 'EAF1FB' }, RPT = { tebal: true, isi: 'EAF1FB', fmt: RP }, TG = { fmt: 'dd/mm/yyyy', rata: 'center' };
  var TRX = [['Kode', 17], ['Kas', 11], ['Batch', 7], ['Tanggal', 12], ['Uraian', 60], ['Penerima', 28], ['Kegiatan', 17], ['Nama Kegiatan', 38], ['Akun', 9], ['Jumlah', 15], ['PPN', 13], ['PPh', 13], ['Total Pajak', 13], ['Neto', 15], ['Status', 13], ['Bidang', 12], ['Unit', 30], ['Nama Akun', 34], ['Nomor GUP', 22], ['Nomor Dokumen', 20], ['Pindaian Bukti', 13], ['Catatan', 46]];
  function lebar(K) { return K.map(function (k) { return k[1]; }); }
  function kepalaRata(L, K, r) { K.forEach(function (k, i) { L.tulis(r, i, k[0], KOP); }); L.ws['!rows'][r - 1] = { hpt: 28 }; }
  function sah(K) { return K.trx.filter(function (t) { return t.s !== 'Batal' && t.im !== 'SALDO'; }); }
  /** Urutan daftar: kas, batch, lalu tanggal atau nomor bukti. */
  function urutData(K, L) {
    var kas = K.kantong.concat(K.kantongLs), bt = {}; K.semuaBatch.forEach(function (b) { bt[b.id] = b.i; });
    var o = {}; L.forEach(function (t) { var k = kas.indexOf(t.kt) + '|' + (bt[t.b] || 0); (o[k] = o[k] || []).push(t); });
    return Object.keys(o).sort(function (a, z) { a = a.split('|'); z = z.split('|'); return a[0] - z[0] || a[1] - z[1]; }).reduce(function (a, k) { return a.concat(urut(o[k])); }, []);
  }
  function lembarTrx(D, K, trx) {
    var L = lembar(lebar(TRX)), bt = {}, gp = {}, n = trx.length + 1; K.semuaBatch.forEach(function (b) { bt[b.id] = b.i; }); K.gup.forEach(function (g) { gp[g.id] = g.no; }); kepalaRata(L, TRX, 1);
    trx.forEach(function (t, i) {
      var r = i + 2, pj = pajak(t), v = [t.no, t.kt, bt[t.b] || '', serial(t.tgl), t.n, t.p, t.k, kegiatan(D, t.k), Number(t.a), t.br, pj[0], pj[1]];
      v.forEach(function (x, c) { L.tulis(r, c, x, c === 3 ? TG : c > 8 ? { fmt: RP } : { lipat: c === 4 || c === 5 || c === 7, rata: c === 2 || c === 8 ? 'center' : undefined }); });
      L.tulis(r, 12, pj[0] + pj[1], { fmt: RP, f: 'K' + r + '+L' + r }); L.tulis(r, 13, t.br - pj[0] - pj[1], { fmt: RP, f: 'J' + r + '-M' + r });
      [t.s, (D._K[t.k] || D._X[t.k] || {}).b || '', S.unitTrx(D, t), D.akunN[t.a] || '', gp[t.g] || '', t.ref || '', t.f ? 'Ada' : 'Belum', t.c || ''].forEach(function (x, c) { L.tulis(r, 14 + c, x, { lipat: c === 2 || c === 3 || c === 7, rata: c === 0 || c === 6 ? 'center' : undefined }); });
    });
    if (trx.length) { var a = n + 2, J = [0, 0, 0]; trx.forEach(function (t) { var p = pajak(t); J[0] += t.br; J[1] += p[0]; J[2] += p[1]; }); for (var c = 0; c < TRX.length; c++) L.tulis(a, c, c === 4 ? 'JUMLAH (mengikuti saringan Excel)' : '', JML); [J[0], J[1], J[2], J[1] + J[2], J[0] - J[1] - J[2]].forEach(function (v, i) { var h = huruf(9 + i); L.tulis(a, 9 + i, v, Object.assign({ f: 'SUBTOTAL(9,' + h + '2:' + h + n + ')' }, RPT)); }); L.ws['!autofilter'] = { ref: 'A1:' + huruf(TRX.length - 1) + n }; }
    return L.selesai();
  }
  /** Rumus jumlah bersyarat ke lembar TRANSAKSI. s = [[huruf kolom, sel syarat], …] */
  function syarat(n, s) { return s.map(function (x) { return 'TRANSAKSI!$' + x[0] + '$2:$' + x[0] + '$' + n + ',' + x[1]; }).join(','); }
  function fJml(n, s) { return 'SUMIFS(TRANSAKSI!$J$2:$J$' + n + ',' + syarat(n, s) + ')'; }
  function fHit(n, s) { return 'COUNTIFS(' + syarat(n, s) + ')'; }
  function jml(L) { return L.reduce(function (a, t) { return a + t.br; }, 0); }
  function lembarBatchData(K, trx, n) {
    var B = [['Kas', 11], ['Batch', 7], ['Kode Batch', 17], ['Kas Dibuka', 12], ['Kas Ditutup', 12], ['Uang Masuk dan Selisih', 17], ['Uang Muka', 16], ['Jumlah SPJ', 16], ['Panjar dan Perubahan Kas', 17], ['Sisa', 16], ['Bukti', 8], ['Status SPJ', 15]], L = lembar(lebar(B)), lalu = null, urutan = K.kantong; kepalaRata(L, B, 1);
    K.semuaBatch.slice().sort(function (a, z) { return a.kt === z.kt ? a.i - z.i : urutan.indexOf(a.kt) - urutan.indexOf(z.kt); }).forEach(function (b, i) {
      var r = i + 2, h = hitungBatch(K, b), sm = lalu && lalu.kt === b.kt, st = {}, x = [['B', 'A' + r], ['C', 'B' + r]]; h.trx.forEach(function (t) { st[t.s] = 1; }); st = Object.keys(st);
      L.tulis(r, 0, b.kt); L.tulis(r, 1, b.i, { rata: 'center' }); L.tulis(r, 2, b.kode); L.tulis(r, 3, serial(b.mulai), TG); if (b.tutup) L.tulis(r, 4, serial(b.tutup), TG); else L.tulis(r, 4, 'Berjalan', { rata: 'center' });
      L.tulis(r, 5, sm ? b.awal - lalu.sisa : b.awal, { fmt: RP, f: sm ? 'G' + r + '-J' + (r - 1) : 'G' + r }); L.tulis(r, 6, b.awal, { fmt: RP }); L.tulis(r, 7, h.spj, { fmt: RP, f: n > 1 ? fJml(n, x) : '0' }); L.tulis(r, 8, h.lain, { fmt: RP }); L.tulis(r, 9, h.sisa, { tebal: true, fmt: RP, f: 'G' + r + '-H' + r + '+I' + r });
      L.tulis(r, 10, h.trx.length, { rata: 'center', f: n > 1 ? fHit(n, x) : '0' }); L.tulis(r, 11, st.length === 1 ? st[0] : st.length ? 'Campuran' : 'Belum ada', { rata: 'center' }); lalu = { kt: b.kt, sisa: h.sisa };
    });
    return L.selesai();
  }
  /** Pagu dan pemakaian per unit × kegiatan. Sama dengan tabel di Dashboard SIBUK. */
  function barisPagu(D) {
    var o = {}, g = function (u, k) { var x = u + '|' + k; return o[x] || (o[x] = { u: u, k: k, pagu: 0, up: 0, ls: 0, pk: 0, sd: 0 }); };
    D.pos.forEach(function (x) { var y = g(x[0], x[1]); y.pagu += x[3] + x[4]; y.up += x[5]; y.ls += x[6]; y.pk += x[7]; });
    D.alok.forEach(function (a) { var y = g(a[0], a[1]); y.sd += a[4]; if (a[0] === '') y.pagu += a[3]; });
    var nama = function (u) { return u === '*' ? 'Realisasi belum terpisah' : S.namaUnit(D, u); }, no = function (u) { return u === '' ? 1 : u === '*' ? 2 : 0; };
    return Object.keys(o).map(function (x) { var y = o[x], k = D._K[y.k] || D._X[y.k] || {}; y.un = nama(y.u); y.b = k.b || ''; y.n = k.n || y.k; return y; }).filter(function (y) { return Math.abs(y.pagu) >= 1 || y.up || y.ls || y.pk || Math.abs(y.sd) >= 1; }).sort(function (a, z) { return no(a.u) - no(z.u) || (a.b < z.b ? -1 : a.b > z.b ? 1 : 0) || (a.un < z.un ? -1 : a.un > z.un ? 1 : 0) || (a.k < z.k ? -1 : 1); });
  }
  function lembarPagu(P) {
    var J = [['Bidang', 12], ['Unit', 30], ['Kegiatan', 17], ['Nama Kegiatan', 46], ['Pagu', 17], ['UP dan TUP', 17], ['LS dan Saldo Awal SAKTI', 17], ['Panjar Belum SPJ', 16], ['Sisa Pagu', 17], ['Terpakai', 10], ['Realisasi SAKTI', 17]], L = lembar(lebar(J)), n = P.length + 1, T = { pagu: 0, up: 0, ls: 0, pk: 0, sd: 0 }; kepalaRata(L, J, 1);
    var isi = function (r, y, g) { L.tulis(r, 4, y.pagu, g(4)); L.tulis(r, 5, y.up, g(5)); L.tulis(r, 6, y.ls, g(6)); L.tulis(r, 7, y.pk, g(7)); L.tulis(r, 8, y.pagu - y.up - y.ls - y.pk, Object.assign({}, g(8), { f: 'E' + r + '-F' + r + '-G' + r + '-H' + r })); L.tulis(r, 9, y.pagu ? (y.up + y.ls) / y.pagu : 0, Object.assign({}, g(9), { fmt: '0.0%', f: 'IF(E' + r + '=0,0,(F' + r + '+G' + r + ')/E' + r + ')' })); L.tulis(r, 10, y.sd, g(10)); };
    P.forEach(function (y, i) { var r = i + 2; [y.b, y.un, y.k, y.n].forEach(function (v, c) { L.tulis(r, c, v, { lipat: c === 1 || c === 3 }); }); isi(r, y, function () { return { fmt: RP }; }); Object.keys(T).forEach(function (k) { T[k] += y[k]; }); });
    if (P.length) { var a = n + 2; ['', 'JUMLAH (mengikuti saringan Excel)', '', ''].forEach(function (v, c) { L.tulis(a, c, v, JML); }); isi(a, T, function (c) { return c === 8 || c === 9 ? RPT : Object.assign({ f: 'SUBTOTAL(9,' + huruf(c) + '2:' + huruf(c) + n + ')' }, RPT); }); L.ws['!autofilter'] = { ref: 'A1:K' + n }; }
    return { ws: L.selesai(), n: n, T: T };
  }
  function lembarBanding(D, K) {
    var J = [['Bidang', 12], ['Kegiatan', 17], ['Nama Kegiatan', 42], ['Akun', 9], ['Nama Akun', 34], ['Pagu', 16], ['Realisasi SAKTI' + (D.bulan ? ' s.d. ' + S.BULAN[D.bulan - 1] : ''), 17], ['Tercatat di SIBUK', 16], ['SIBUK Lebih dari SAKTI', 16], ['SAKTI Lebih dari SIBUK', 16], ['Belum Masuk SAKTI', 16], ['Sisa Pagu', 16], ['Keterangan', 38]], L = lembar(lebar(J)); kepalaRata(L, J, 1);
    var M = S.banding(D, K).filter(function (x) { return Math.abs(x.pagu) >= 1 || x.s || x.c || x.b; }).map(function (x) { var k = D._K[x.k] || {}; x.bd = k.b || ''; x.nk = k.n || x.k; return x; }).sort(function (a, z) { return a.bd === z.bd ? (a.k === z.k ? (a.a < z.a ? -1 : 1) : a.k < z.k ? -1 : 1) : a.bd < z.bd ? -1 : 1; }), n = M.length + 1, T = [0, 0, 0, 0, 0, 0, 0];
    M.forEach(function (x, i) {
      var r = i + 2, v = [x.pagu, x.s, x.c, Math.max(0, x.c - x.s), Math.max(0, x.s - x.c), x.b, x.sisa], lebih = x.d <= -1, f = [, , , 'MAX(H' + r + '-G' + r + ',0)', 'MAX(G' + r + '-H' + r + ',0)', , 'F' + r + '-G' + r + '-K' + r];
      [x.bd, x.k, x.nk, Number(x.a), D.akunN[x.a] || ''].forEach(function (y, c) { L.tulis(r, c, y, { lipat: c === 2 || c === 4, rata: c === 3 ? 'center' : undefined }); });
      v.forEach(function (y, c) { L.tulis(r, 5 + c, y, { fmt: RP, f: f[c], isi: c === 3 && lebih ? 'FBE3E3' : undefined }); T[c] += y; });
      L.tulis(r, 12, lebih ? 'Perlu dicek' : x.d >= 1 ? 'Umumnya LS yang tidak dicatat di SIBUK' : x.c ? 'Cocok' : '', { lipat: true });
    });
    if (M.length) { var a = n + 2; for (var c = 0; c < J.length; c++) L.tulis(a, c, c === 2 ? 'JUMLAH (mengikuti saringan Excel)' : '', JML); T.forEach(function (v, i) { var h = huruf(5 + i); L.tulis(a, 5 + i, v, Object.assign({ f: 'SUBTOTAL(9,' + h + '2:' + h + n + ')' }, RPT)); }); L.ws['!autofilter'] = { ref: 'A1:M' + n }; }
    return L.selesai();
  }
  function lembarRingkas(D, K, trx, P, nPagu) {
    var L = lembar([36, 17, 17, 17, 19, 17, 17]), r = 1, n = trx.length + 1, judul = function (t) { L.tulis(r++, 0, t, { tebal: true, kotak: false }); }, kop = function (J) { J.forEach(function (k, i) { L.tulis(r, i, k, KOP); }); L.ws['!rows'][r - 1] = { hpt: 28 }; r++; }, tot = function (a, c, v, o) { L.tulis(r, c, v, Object.assign({ f: 'SUM(' + huruf(c) + a + ':' + huruf(c) + (r - 1) + ')' }, RPT, o)); }, TNG = { rata: 'center', fmt: '#,##0' };
    judul('DATA SIBUK SUBBAG AAKK TA ' + K.ta); L.tulis(r++, 0, 'Diunduh dari SIBUK ' + tglPanjang(K.hari) + (D.bulan ? '. Realisasi SAKTI s.d. ' + S.BULAN[D.bulan - 1] : '') + '. Untuk dibaca dan diolah, bukan untuk diimpor kembali.', { kotak: false }); r++;
    var ada = trx.length > 0, a, st = {};
    if (K.kt.length) {
      judul('Kas UP dan TUP'); kop(['Kas', 'Batch', 'Transaksi', 'Jumlah Belanja', 'Uang Masuk dan Selisih', 'Panjar Belum SPJ', 'Sisa Kas']); a = r; var J = [0, 0, 0, 0, 0, 0];
      K.kt.forEach(function (k) {
        var M = trx.filter(function (t) { return t.kt === k.id; }), b = jml(M), v = [K.semuaBatch.filter(function (x) { return x.kt === k.id; }).length, M.length, b, k.kas + b + k.panjar, k.panjar, k.kas], s = [['B', 'A' + r]]; v.forEach(function (x, i) { J[i] += x; });
        L.tulis(r, 0, k.id); L.tulis(r, 1, v[0], TNG); L.tulis(r, 2, v[1], Object.assign({}, TNG, { f: ada ? fHit(n, s) : '0' })); L.tulis(r, 3, v[2], { fmt: RP, f: ada ? fJml(n, s) : '0' }); L.tulis(r, 4, v[3], { fmt: RP }); L.tulis(r, 5, v[4], { fmt: RP }); L.tulis(r, 6, v[5], { tebal: true, fmt: RP, f: 'E' + r + '-D' + r + '-F' + r }); r++;
      });
      L.tulis(r, 0, 'Jumlah', JML); J.forEach(function (v, i) { tot(a, i + 1, v, i < 2 ? TNG : {}); }); r += 2;
    }
    trx.forEach(function (t) { var x = st[t.s] || (st[t.s] = [0, 0]); x[0]++; x[1] += t.br; });
    if (ada) { judul('Menurut status'); kop(['Status', 'Transaksi', 'Jumlah Belanja']); a = r; Object.keys(st).sort().forEach(function (s) { L.tulis(r, 0, s); L.tulis(r, 1, st[s][0], Object.assign({}, TNG, { f: fHit(n, [['O', 'A' + r]]) })); L.tulis(r, 2, st[s][1], { fmt: RP, f: fJml(n, [['O', 'A' + r]]) }); r++; }); L.tulis(r, 0, 'Jumlah', JML); tot(a, 1, trx.length, TNG); tot(a, 2, jml(trx)); r += 2; }
    if (P.length) {
      judul('Pagu dan pemakaian per unit'); kop(['Unit', 'Pagu', 'UP dan TUP', 'LS dan Saldo Awal SAKTI', 'Panjar Belum SPJ', 'Sisa Pagu', 'Realisasi SAKTI']); a = r; var U = {}, ur = [], T = [0, 0, 0, 0, 0, 0];
      P.forEach(function (y) { var x = U[y.un]; if (!x) { x = U[y.un] = [0, 0, 0, 0, 0]; ur.push(y.un); } x[0] += y.pagu; x[1] += y.up; x[2] += y.ls; x[3] += y.pk; x[4] += y.sd; });
      ur.forEach(function (u) { var x = U[u], v = [x[0], x[1], x[2], x[3], x[0] - x[1] - x[2] - x[3], x[4]], h = ['E', 'F', 'G', 'H', '', 'K']; L.tulis(r, 0, u, { lipat: true }); v.forEach(function (y, i) { T[i] += y; L.tulis(r, i + 1, y, { fmt: RP, tebal: i === 4, f: h[i] ? "SUMIFS('PAGU UNIT'!$" + h[i] + '$2:$' + h[i] + '$' + nPagu + ",'PAGU UNIT'!$B$2:$B$" + nPagu + ',A' + r + ')' : 'B' + r + '-C' + r + '-D' + r + '-E' + r }); }); r++; });
      L.tulis(r, 0, 'Jumlah', JML); T.forEach(function (v, i) { tot(a, i + 1, v); }); r += 2;
    }
    var luar = trx.filter(function (t) { return !t.u; }); if (luar.length) L.tulis(r++, 0, luar.length + ' transaksi bidang lain senilai Rp ' + angka(Math.round(jml(luar))) + ' dibayar dari kas AAKK. Belanja ini mengurangi kas, tetapi tidak masuk pagu unit di atas.', { kotak: false });
    return L.selesai();
  }
  /** o = { trx: daftar transaksi hasil saringan } → hanya lembar TRANSAKSI; tanpa trx → seluruh data TA ini. */
  function susunData(D, K, o) {
    var wb = { SheetNames: [], Sheets: {} }, tambah = function (n, ws) { wb.SheetNames.push(n); wb.Sheets[n] = ws; };
    if (o && o.trx) { var M = urutData(K, o.trx.filter(function (t) { return t.im !== 'SALDO'; })); if (M.length) tambah('TRANSAKSI', lembarTrx(D, K, M)); return { nama: 'Transaksi SIBUK TA ' + K.ta + ' tersaring.xlsx', wb: wb }; }
    var trx = urutData(K, sah(K)), n = trx.length + 1, P = barisPagu(D), lp = lembarPagu(P), btl = K.trx.filter(function (t) { return t.s === 'Batal'; }), pk = K.pk.filter(function (x) { return !x.batal; });
    if (!trx.length && !P.length) return { nama: '', wb: wb };
    tambah('RINGKASAN', lembarRingkas(D, K, trx, P, lp.n)); if (K.semuaBatch.length) tambah('BATCH', lembarBatchData(K, trx, n)); if (trx.length) tambah('TRANSAKSI', lembarTrx(D, K, trx)); if (pk.length) tambah('PANJAR', lembarPanjar(D, K, pk)); if (P.length) { tambah('PAGU UNIT', lp.ws); tambah('BANDING SAKTI', lembarBanding(D, K)); } if (btl.length) tambah('BATAL', lembarTrx(D, K, urutData(K, btl)));
    return { nama: 'Data SIBUK TA ' + K.ta + '.xlsx', wb: wb };
  }
  /** Baris judul kolom tiap lembar, untuk dibekukan dan diulang saat dicetak. 0 = tidak ada. */
  function barisKepala(n) { return n === 'REKAP' ? 4 : n === 'RINGKASAN' ? 0 : 1; }
  /** SheetJS tidak menulis pengaturan cetak, jadi ditambahkan langsung ke XML: lanskap A4, muat selebar halaman, judul kolom tetap terlihat. */
  function siapCetak(X, wb) {
    wb.Workbook = { Names: wb.SheetNames.map(function (n, i) { var r = barisKepala(n); return r && { Name: '_xlnm.Print_Titles', Sheet: i, Ref: "'" + n + "'!$" + r + ':$' + r }; }).filter(Boolean) };
    var asli = X.write(wb, { bookType: 'xlsx', type: 'array', cellStyles: true });
    try {
      var z = X.CFB.read(new Uint8Array(asli), { type: 'array' }), dec = new TextDecoder(), enc = new TextEncoder(), n = 0;
      z.FullPaths.forEach(function (nm, i) {
        var m = nm.match(/worksheets\/sheet(\d+)\.xml$/); if (!m) return; var f = z.FileIndex[i], t = dec.decode(new Uint8Array(f.content)), beku = barisKepala(wb.SheetNames[m[1] - 1]);
        t = t.replace(/<sheetPr\/>|<sheetPr>.*?<\/sheetPr>/, '').replace(/(<worksheet[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>').replace(/<sheetView workbookViewId="0"\s*(?:\/>|><\/sheetView>)/, !beku ? '<sheetView showGridLines="0" workbookViewId="0"/>' : '<sheetView workbookViewId="0"><pane ySplit="' + beku + '" topLeftCell="A' + (beku + 1) + '" activePane="bottomLeft" state="frozen"/></sheetView>').replace(/(<pageMargins[^>]*\/>)/, '$1<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>');
        f.content = enc.encode(t); f.size = f.content.length; n++;
      });
      return n === wb.SheetNames.length ? new Uint8Array(X.CFB.write(z, { fileType: 'zip', type: 'array' })) : asli;
    } catch (e) { return asli; }
  }
  function unduhData(D, K, o) { return unduh(D, K, o, susunData); }
  function unduh(D, K, o, buat) {
    return S.xlsxGaya().then(function (X) { var h = (buat || susun)(D, K, o); if (!h.wb.SheetNames.length) throw new Error('Belum ada transaksi untuk pilihan ini.'); S.unduhBlob(new Blob([siapCetak(X, h.wb)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), h.nama); S.toast(h.nama + ' diunduh.'); }).catch(function (e) { S.toast(e.message || 'Excel gagal dibuat.', 'err'); });
  }
  return { unduh: unduh, unduhData: unduhData, siapCetak: siapCetak, susun: susun, susunData: susunData, hitungBatch: hitungBatch };
};
