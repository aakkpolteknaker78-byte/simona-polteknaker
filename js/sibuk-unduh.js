/* SI-MONA — SIBUK: unduhan Excel BKU untuk Bendahara. Susunan kolom dan nama lembarnya sama dengan BKU Excel yang biasa dipakai. */
window.SibukUnduh = function (S) {
  'use strict';
  var KOL = ['NO', 'tanggal', 'No. Inv./ Kuitansi', 'Uraian Belanja', 'RO', 'akun', 'Kegiatan', 'Jenis Belanja', 'Jumlah', 'PPN', 'PPH', 'Total Pajak', 'Unit', 'Status'], LEBAR = [5, 11, 17, 62, 28, 9, 34, 28, 15, 13, 13, 13, 22, 14];
  var RP = '#,##0;[Red]-#,##0;"-"', GARIS = { style: 'thin', color: { rgb: '9AA5B1' } }, KOTAK = { top: GARIS, bottom: GARIS, left: GARIS, right: GARIS };
  function huruf(i) { return String.fromCharCode(65 + i); }
  function gaya(o) { return Object.assign({ font: { name: 'Arial Narrow', sz: 10, bold: !!o.tebal, color: { rgb: o.warna || '000000' } }, alignment: { vertical: 'top', horizontal: o.rata || (o.masuk ? 'left' : undefined), indent: o.masuk || undefined, wrapText: !!o.lipat } }, o.kotak === false ? {} : { border: KOTAK }, o.isi ? { fill: { patternType: 'solid', fgColor: { rgb: o.isi } } } : {}, o.fmt ? { numFmt: o.fmt } : {}); }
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
  /** SheetJS tidak menulis pengaturan cetak, jadi ditambahkan langsung ke XML: lanskap A4, muat selebar halaman, judul kolom tetap terlihat. */
  function siapCetak(X, wb) {
    wb.Workbook = { Names: wb.SheetNames.map(function (n, i) { var r = n === 'REKAP' ? 4 : 1; return { Name: '_xlnm.Print_Titles', Sheet: i, Ref: "'" + n + "'!$" + r + ':$' + r }; }) };
    var asli = X.write(wb, { bookType: 'xlsx', type: 'array', cellStyles: true });
    try {
      var z = X.CFB.read(new Uint8Array(asli), { type: 'array' }), dec = new TextDecoder(), enc = new TextEncoder(), n = 0;
      z.FullPaths.forEach(function (nm, i) {
        var m = nm.match(/worksheets\/sheet(\d+)\.xml$/); if (!m) return; var f = z.FileIndex[i], t = dec.decode(new Uint8Array(f.content)), beku = wb.SheetNames[m[1] - 1] === 'REKAP' ? 4 : 1;
        t = t.replace(/<sheetPr\/>|<sheetPr>.*?<\/sheetPr>/, '').replace(/(<worksheet[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>').replace(/<sheetView workbookViewId="0"\s*(?:\/>|><\/sheetView>)/, '<sheetView workbookViewId="0"><pane ySplit="' + beku + '" topLeftCell="A' + (beku + 1) + '" activePane="bottomLeft" state="frozen"/></sheetView>').replace(/(<pageMargins[^>]*\/>)/, '$1<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>');
        f.content = enc.encode(t); f.size = f.content.length; n++;
      });
      return n === wb.SheetNames.length ? new Uint8Array(X.CFB.write(z, { fileType: 'zip', type: 'array' })) : asli;
    } catch (e) { return asli; }
  }
  function unduh(D, K, o) {
    return S.xlsxGaya().then(function (X) { var h = susun(D, K, o); if (!h.wb.SheetNames.length) throw new Error('Belum ada transaksi untuk pilihan ini.'); S.unduhBlob(new Blob([siapCetak(X, h.wb)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), h.nama); S.toast(h.nama + ' diunduh.'); }).catch(function (e) { S.toast(e.message || 'Excel gagal dibuat.', 'err'); });
  }
  return { unduh: unduh, siapCetak: siapCetak, susun: susun, hitungBatch: hitungBatch };
};
