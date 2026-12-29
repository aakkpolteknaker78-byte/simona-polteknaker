/* SI-MONA — Parser Excel (SAKTI GLP039, Historis Bidang, RPD). Berjalan di browser (SheetJS) dan di Node untuk uji. */
var SimonaParser = (function () {
  var RX = {
    program: /^[A-Z]{2}$/, kegiatan: /^[A-Z]{2}\.?\d{4}$/, kro: /^[A-Z]{3}$/, ro: /^[A-Z]{3}\.\d{3}$/,
    komponen: /^\d{3}$/, sub: /^\d{3}\.[0-9A-Z]{2}$/, akun: /^\d{6}$/
  };
  var BULAN = ['januari', 'februari', 'maret', 'april', 'mei', 'juni', 'juli', 'agustus', 'september', 'oktober', 'november', 'desember'];
  function levelOf(code) { for (var k in RX) if (RX[k].test(code)) return k; return null; }
  function clean(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }
  function num(v) { return (typeof v === 'number' && isFinite(v)) ? v : null; }
  function bulanDari(h) { h = clean(h).toLowerCase(); for (var i = 0; i < 12; i++) if (h.indexOf(BULAN[i].slice(0, 3)) === 0) return i + 1; return 0; }

  /* Laporan SAKTI GLP039 — Ketersediaan Dana Detail. Mengembalikan baris per akun. */
  function parseSakti(rows) {
    var ta = null, bulan = null, total = null, akun = [], detil = [], akunAkhir = null, mulai = 14, level = '', subBaris = [];
    var c = { kro: '', kroNama: '', ro: '', roNama: '', komp: '', kompNama: '', sub: '', subNama: '' };
    rows.forEach(function (r) {
      if (!r) return;
      var cells = r.map(clean), joined = cells.join(' '), m;
      if (!ta && /KETERSEDIAAN DANA/i.test(joined) && (m = joined.match(/TA\s+(\d{4})/i))) ta = +m[1];
      if (!bulan && (m = joined.match(/Periode\s+([A-Za-z]+)\s+(\d{4})/i)) && BULAN.indexOf(m[1].toLowerCase()) >= 0) { bulan = BULAN.indexOf(m[1].toLowerCase()) + 1; ta = ta || +m[2]; }
      // Posisi kolom angka berbeda antar unduhan SAKTI: ambil dari judul "Pagu Revisi" (nilai ada 1 kolom di kirinya)
      var ip = cells.findIndex(function (x) { return /^Pagu Revisi$/i.test(x); }); if (ip > 0) mulai = ip - 1;
      if (!level && /^Per Program/i.test(cells[0] || '')) level = cells[0];
      var nums = []; for (var i = mulai; i < r.length; i++) { var n = num(r[i]); if (n !== null) nums.push(n); }
      if (/JUMLAH SELURUHNYA/i.test(joined) && nums.length >= 7) { total = { pagu: nums[0], lock: nums[1], lalu: nums[2], ini: nums[3], sd: nums[4], sisa: nums[6] }; return; }
      var code = null, ci = -1;
      for (var j = 0; j < Math.min(r.length, mulai); j++) if (cells[j] && levelOf(cells[j])) { code = cells[j]; ci = j; break; }
      if (!code && nums.length >= 7 && akunAkhir) {
        // Baris rincian (detil) di bawah akun, mis. "000587. Sertifikasi Perpanjangan Asesor Kompetensi"
        for (var d = 0; d < Math.min(r.length, mulai); d++) {
          var md = cells[d] && cells[d].match(/^(\d{6})\.\s*(.+)$/);
          if (md) { detil.push({ sub_key: akunAkhir.sub_key, akun: akunAkhir.akun, kode: md[1], uraian: md[2], pagu: nums[0], lalu: nums[2], ini: nums[3], sd: nums[4], sisa: nums[6] }); break; }
        }
        return;
      }
      if (!code || nums.length < 7) return;
      var ur = ''; for (var k = ci + 1; k < Math.min(r.length, mulai); k++) if (cells[k] && typeof r[k] === 'string') { ur = cells[k]; break; }
      var lv = levelOf(code);
      akunAkhir = null;
      if (lv === 'kro') { c.kro = code; c.kroNama = ur; }
      else if (lv === 'ro') { c.ro = code; c.roNama = ur; }
      else if (lv === 'komponen') { c.komp = code; c.kompNama = ur; }
      else if (lv === 'sub') { c.sub = code; c.subNama = ur; subBaris.push({ kro: c.kro, kro_nama: c.kroNama, ro: c.ro, ro_nama: c.roNama, komp: c.komp, komp_nama: c.kompNama, sub: c.sub, sub_nama: c.subNama, sub_key: c.ro + '.' + c.sub, akun: '', akun_nama: '(rincian akun tidak tersedia di file)', pagu: nums[0], lock: nums[1], lalu: nums[2], ini: nums[3], sd: nums[4], sisa: nums[6] }); }
      else if (lv === 'akun') akun.push({ kro: c.kro, kro_nama: c.kroNama, ro: c.ro, ro_nama: c.roNama, komp: c.komp, komp_nama: c.kompNama, sub: c.sub, sub_nama: c.subNama, sub_key: c.ro + '.' + c.sub, akun: code, akun_nama: ur, pagu: nums[0], lock: nums[1], lalu: nums[2], ini: nums[3], sd: nums[4], sisa: nums[6] }); akunAkhir = akun[akun.length - 1];
    });
    // File yang diunduh hanya sampai Sub Komponen: pakai baris sub komponen sebagai satu baris tanpa akun.
    var tanpaAkun = !akun.length;
    if (tanpaAkun) akun = subBaris;
    function sum(k) { return akun.reduce(function (a, x) { return a + (x[k] || 0); }, 0); }
    var cek = { pagu: sum('pagu'), sd: sum('sd'), ini: sum('ini'), lalu: sum('lalu'), sisa: sum('sisa') };
    var cocok = !!total && Math.abs(cek.pagu - total.pagu) < 1 && Math.abs(cek.sd - total.sd) < 1 && Math.abs(cek.ini - total.ini) < 1;
        return { ta: ta, bulan: bulan, total: total, cek: cek, cocok: cocok, akun: akun, detil: detil, level: level, tanpaAkun: tanpaAkun };
  }

  /* File historis internal: sheet "Bidang I/II/III" — realisasi per bulan per sub komponen + pemetaan bidang. */
  function parseHistoris(sheets) {
    var out = [], map = [];
    Object.keys(sheets).forEach(function (name) {
      var mb = name.trim().match(/^Bidang\s+(I{1,3})$/i); if (!mb) return;
      var bidang = 'Bidang ' + mb[1].toUpperCase(), rows = sheets[name], h = -1, kc = -1;
      for (var i = 0; i < Math.min(rows.length, 15); i++) { var cc = (rows[i] || []).map(clean); var k = cc.findIndex(function (x) { return /^kode$/i.test(x); }); if (k >= 0) { h = i; kc = k; break; } }
      if (h < 0) return;
      var mCols = {}; rows[h].forEach(function (x, ix) { var b = bulanDari(x); if (b && !mCols[b]) mCols[b] = ix; });
      var ro = '';
      for (var r = h + 1; r < rows.length; r++) {
        var row = rows[r] || [], code = clean(row[kc]), lv = levelOf(code);
        if (lv === 'ro') ro = code;
        else if (lv === 'sub' && ro) {
          var key = ro + '.' + code;
          map.push({ sub_key: key, bidang: bidang, uraian: clean(row[kc + 1]) });
          for (var b = 1; b <= 12; b++) { var v = mCols[b] != null ? num(row[mCols[b]]) : null; if (v) out.push({ bulan: b, sub_key: key, nilai: v }); }
        }
      }
    });
    return { bulanan: out, map: map };
  }

  /* Template RPD: kolom sub_key | Januari ... Desember */
  function parseRpd(rows) {
    var h = -1, kc = -1;
    for (var i = 0; i < Math.min(rows.length, 10); i++) { var k = (rows[i] || []).map(function (x) { return clean(x).toLowerCase(); }).findIndex(function (x) { return x === 'sub_key' || x === 'kode'; }); if (k >= 0) { h = i; kc = k; break; } }
    if (h < 0) return [];
    var mCols = {}; rows[h].forEach(function (x, ix) { var b = bulanDari(x); if (b && !mCols[b]) mCols[b] = ix; });
    var out = [];
    rows.slice(h + 1).forEach(function (r) {
      var key = clean(r && r[kc]); if (!/^[A-Z]{3}\.\d{3}\.\d{3}\.[0-9A-Z]{2}$/.test(key)) return;
      for (var b = 1; b <= 12; b++) { var v = mCols[b] != null ? num(r[mCols[b]]) : null; if (v) out.push({ sub_key: key, bulan: b, nilai: v }); }
    });
    return out;
  }
  /* Berkas BKU siap impor (SIBUK): lembar BATCH dan TRANSAKSI, dibaca menurut judul kolom. Hasil: { batch, trx } atau { salah }. */
  function tglIso(v) {
    if (v instanceof Date) return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2) + '-' + ('0' + v.getDate()).slice(-2);
    if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
    var m = clean(v).match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/); if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    return clean(v);
  }
  function parseBku(sheets) {
    var cari = function (n) { var k = Object.keys(sheets).filter(function (x) { return x.trim().toUpperCase() === n; })[0]; return k && sheets[k]; }, st = cari('TRANSAKSI'), sb = cari('BATCH'), sr = cari('RINGKASAN');
    if (sr && /^DATA SIBUK/i.test(clean((sr[0] || [])[0]))) return { salah: 'unduhan', pesan: 'Ini hasil Unduh data dari SIBUK, untuk dibaca saja. Pilih berkas "BKU siap impor".' };
    if (!st || !sb) return { salah: Object.keys(sheets).some(function (x) { return /^BKU-/i.test(x.trim()); }) ? 'asli' : 'format' };
    var baca = function (rows, wajib) {
      var h = (rows[0] || []).map(function (x) { return clean(x).toLowerCase(); }), kurang = wajib.filter(function (w) { return h.indexOf(w) < 0; }); if (kurang.length) throw new Error('Kolom ' + kurang.join(', ') + ' tidak ada.');
      return rows.slice(1).map(function (r, i) { var o = { _r: i + 2 }; h.forEach(function (k, j) { if (k) o[k] = r[j]; }); return o; });
    }, n0 = function (v) { if (v === '' || v == null) return 0; if (typeof v === 'number') return v; var x = num(v); return x === null ? NaN : x; };
    try {
      return {
        batch: baca(sb, ['kas', 'batch', 'tanggal', 'uang masuk', 'status']).filter(function (r) { return clean(r.kas) && clean(r.batch); }).map(function (r) { return { kt: clean(r.kas).toUpperCase(), i: n0(r.batch), tgl: tglIso(r.tanggal), masuk: n0(r['uang masuk']), selisih: n0(r['selisih saldo']), st: clean(r.status), ket: clean(r.keterangan) }; }),
        trx: baca(st, ['kode', 'kas', 'batch', 'tanggal', 'uraian', 'kegiatan', 'akun', 'jumlah']).filter(function (r) { return clean(r.kode) || clean(r.uraian); }).map(function (r) { return { kode: clean(r.kode), kt: clean(r.kas).toUpperCase(), b: n0(r.batch), tgl: tglIso(r.tanggal), n: clean(r.uraian), p: clean(r.penerima), k: clean(r.kegiatan), a: clean(r.akun), v: n0(r.jumlah), ppn: n0(r.ppn), pph: n0(r.pph), c: clean(r.catatan) }; })
      };
    } catch (e) { return { salah: 'kolom', pesan: e.message }; }
  }
  return { parseBku: parseBku, parseSakti: parseSakti, parseHistoris: parseHistoris, parseRpd: parseRpd, levelOf: levelOf, BULAN: BULAN };
})();
if (typeof module !== 'undefined') module.exports = SimonaParser;
