/* SI-MONA — grafik SVG ringan (tanpa pustaka). Semua fungsi mengembalikan string SVG/HTML.
   Tooltip: elemen dengan atribut data-tip ditangani pendengar global di app.js. */
var Fmt = (function () {
  function rp(n) { n = Math.round(Number(n) || 0); return (n < 0 ? '-Rp ' : 'Rp ') + Math.abs(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
  function pct(x, d) { if (!isFinite(x)) x = 0; return x.toFixed(d == null ? 2 : d).replace('.', ',') + '%'; }
  function ringkas(n) {
    n = Number(n) || 0; var a = Math.abs(n);
    if (a >= 1e12) return 'Rp ' + (n / 1e12).toFixed(2).replace('.', ',') + ' T';
    if (a >= 1e9) return 'Rp ' + (n / 1e9).toFixed(2).replace('.', ',') + ' M';
    if (a >= 1e6) return 'Rp ' + (n / 1e6).toFixed(1).replace('.', ',') + ' jt';
    return rp(n);
  }
  function sumbu(n) { var a = Math.abs(n); if (a >= 1e9) return (n / 1e9).toFixed(a >= 1e10 ? 0 : 1).replace('.', ',') + ' M'; if (a >= 1e6) return Math.round(n / 1e6) + ' jt'; if (a >= 1e3) return Math.round(n / 1e3) + ' rb'; return String(Math.round(n)); }
  function angka(n) { return Math.round(Number(n) || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
  return { rp: rp, pct: pct, ringkas: ringkas, sumbu: sumbu, angka: angka };
})();

var Charts = (function () {
  var BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var PAL = ['var(--c1)', '#0E8C87', '#6B4FBB', '#E07B24', '#1F5FAD', '#C9A227', '#B23A6B', '#3E8E41', '#7A8CA5'];
  function e(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function langkah(maks) { if (maks <= 0) return 1; var p = Math.pow(10, Math.floor(Math.log10(maks / 4))), m = maks / 4 / p; return (m <= 1 ? 1 : m <= 2 ? 2 : m <= 2.5 ? 2.5 : m <= 5 ? 5 : 10) * p; }
  function kosong(teks) { return '<div class="empty-chart"><i class="bi bi-bar-chart"></i><span>' + e(teks || 'Belum ada data untuk filter ini.') + '</span></div>'; }

  /* Tren realisasi bulanan (garis + area) dengan garis RPD putus-putus. */
  function tren(o) {
    var n = o.n || 12, real = (o.real || []).slice(0, n), rpd = (o.rpd || []).slice(0, n);
    var maks = Math.max.apply(null, real.concat(rpd).concat([1]));
    if (!real.some(Boolean) && !rpd.some(Boolean)) return kosong();
    var W = 400, H = 210, L = 40, R = 10, T = 12, B = 26, w = W - L - R, h = H - T - B, st = langkah(maks), top = Math.ceil(maks / st) * st;
    var x = function (i) { return L + (n === 1 ? w / 2 : i * w / (n - 1)); }, y = function (v) { return T + h - v / top * h; };
    var s = '<svg class="chart anim" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Tren realisasi bulanan"><defs><linearGradient id="gArea" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#0E8C87" stop-opacity=".28"/><stop offset="1" stop-color="#0E8C87" stop-opacity="0"/></linearGradient></defs>';
    for (var g = 0; g <= top + 1e-6; g += st) s += '<line class="grid" x1="' + L + '" x2="' + (W - R) + '" y1="' + y(g) + '" y2="' + y(g) + '"/><text x="' + (L - 6) + '" y="' + (y(g) + 3) + '" text-anchor="end">' + Fmt.sumbu(g) + '</text>';
    for (var i = 0; i < n; i++) s += '<text x="' + x(i) + '" y="' + (H - 8) + '" text-anchor="middle">' + BLN[i] + '</text>';
    var pts = real.map(function (v, i) { return x(i) + ',' + y(v); }), nr = real.length;
    if (nr) s += '<path class="area" d="M' + x(0) + ',' + y(0) + ' L' + pts.join(' L') + ' L' + x(nr - 1) + ',' + y(0) + 'Z"/>';
    if (rpd.some(Boolean)) s += '<polyline class="rpd" points="' + rpd.map(function (v, i) { return x(i) + ',' + y(v); }).join(' ') + '"/>';
    s += '<polyline class="ln" points="' + pts.join(' ') + '"/>';
    for (var j = 0; j < n; j++) { if (j < real.length) continue; if (rpd[j]) s += '<rect x="' + (x(j) - w / n / 2) + '" y="' + T + '" width="' + (w / n) + '" height="' + h + '" fill="transparent" data-tip="' + e(BLN[j] + ' ' + (o.ta || '') + '\nRPD: ' + Fmt.rp(rpd[j])) + '"/>'; }
    real.forEach(function (v, i) {
      var tip = BLN[i] + ' ' + (o.ta || '') + '\nRealisasi: ' + Fmt.rp(v) + (rpd[i] ? '\nRPD: ' + Fmt.rp(rpd[i]) + '\nDeviasi: ' + Fmt.pct((v - rpd[i]) / rpd[i] * 100) : '');
      s += '<circle class="dot" cx="' + x(i) + '" cy="' + y(v) + '" r="' + (i === o.sorot - 1 ? 5 : 3.2) + '"' + (i === o.sorot - 1 ? ' style="fill:#C9A227;stroke:#C9A227"' : '') + '/>';
      s += '<rect x="' + (x(i) - w / n / 2) + '" y="' + T + '" width="' + (w / n) + '" height="' + h + '" fill="transparent" data-tip="' + e(tip) + '"/>';
    });
    return s + '</svg><div class="legend"><span><i class="ln"></i>Realisasi</span><span><i class="ds"></i>RPD</span></div>';
  }

  /* Donat komposisi. items: [{label, value, sub}] */
  function donat(items, tengah) {
    var tot = items.reduce(function (a, x) { return a + x.value; }, 0);
    if (!tot) return kosong();
    var R = 70, r = 46, cx = 80, cy = 80, a0 = -Math.PI / 2, s = '<svg class="chart anim" viewBox="0 0 160 160" style="max-width:170px" role="img" aria-label="Komposisi">';
    items.forEach(function (it, i) {
      var f = it.value / tot, a1 = a0 + f * Math.PI * 2 - (items.length > 1 ? 0.012 : 0), big = f > 0.5 ? 1 : 0;
      if (f >= 0.9999) { s += '<circle class="seg" cx="80" cy="80" r="' + ((R + r) / 2) + '" fill="none" stroke="' + PAL[i % PAL.length] + '" stroke-width="' + (R - r) + '" data-tip="' + e(it.label + '\n' + Fmt.rp(it.value) + ' (100%)') + '"/>'; return; }
      var p = function (a, rr) { return (cx + rr * Math.cos(a)).toFixed(2) + ',' + (cy + rr * Math.sin(a)).toFixed(2); };
      s += '<path class="seg" fill="' + PAL[i % PAL.length] + '" d="M' + p(a0, R) + ' A' + R + ',' + R + ' 0 ' + big + ' 1 ' + p(a1, R) + ' L' + p(a1, r) + ' A' + r + ',' + r + ' 0 ' + big + ' 0 ' + p(a0, r) + 'Z" data-tip="' + e(it.label + '\n' + Fmt.rp(it.value) + ' (' + Fmt.pct(f * 100, 1) + ')' + (it.sub ? '\n' + it.sub : '')) + '"/>';
      a0 = a0 + f * Math.PI * 2;
    });
    s += '<text x="80" y="78" text-anchor="middle" style="font-size:22px;font-weight:800;fill:var(--tx);font-family:var(--f-h)">' + e(tengah[0]) + '</text><text x="80" y="96" text-anchor="middle" style="font-size:10px">' + e(tengah[1]) + '</text></svg>';
    var leg = items.map(function (it, i) { return '<div data-tip="' + e(it.label + '\n' + Fmt.rp(it.value)) + '"><i style="background:' + PAL[i % PAL.length] + '"></i><span>' + e(it.short || it.label) + '</span><b>' + Fmt.pct(it.value / tot * 100, 1) + '</b></div>'; }).join('');
    return '<div class="donut-wrap">' + s + '<div class="donut-leg">' + leg + '</div></div>';
  }

  /* Batang horizontal. items: [{label, value, tip, warna}] */
  function hbar(items, o) {
    o = o || {};
    if (!items.length) return kosong(o.kosong);
    var maks = Math.max.apply(null, items.map(function (x) { return x.value; }).concat([1])), W = 400, rowH = 25, L = 104, R = 58, H = items.length * rowH + 22, w = W - L - R;
    var s = '<svg class="chart anim" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + e(o.aria || 'Grafik batang') + '">';
    items.forEach(function (it, i) {
      var y = 4 + i * rowH, bw = Math.max(2, it.value / maks * w);
      s += '<text x="' + (L - 8) + '" y="' + (y + 13) + '" text-anchor="end" style="font-weight:600">' + e(it.label) + '</text>';
      s += '<rect x="' + L + '" y="' + (y + 3) + '" width="' + w + '" height="13" rx="6.5" fill="var(--strip)"/>';
      s += '<rect class="bar growx" style="animation-delay:' + (i * 40) + 'ms" x="' + L + '" y="' + (y + 3) + '" width="' + bw + '" height="13" rx="6.5" fill="' + (it.warna || '#E07B24') + '" data-tip="' + e(it.tip || (it.label + '\n' + Fmt.rp(it.value))) + '"/>';
      s += '<text x="' + (L + w + 6) + '" y="' + (y + 13) + '">' + e(o.fmt ? o.fmt(it.value) : Fmt.ringkas(it.value)) + '</text>';
    });
    return s + '</svg>';
  }

  /* Batang vertikal berkelompok: alokasi vs realisasi. items: [{label, a, b, tip}] */
  function kelompok(items, o) {
    o = o || {};
    if (!items.length) return kosong();
    var maks = Math.max.apply(null, items.map(function (x) { return Math.max(x.a, x.b); }).concat([1])), W = 400, H = 230, L = 40, R = 6, T = 10, B = 30, w = W - L - R, h = H - T - B, st = langkah(maks), top = Math.ceil(maks / st) * st;
    var y = function (v) { return T + h - v / top * h; }, slot = w / items.length, bw = Math.min(16, slot * 0.32);
    var s = '<svg class="chart anim" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Alokasi dibanding realisasi">';
    for (var g = 0; g <= top + 1e-6; g += st) s += '<line class="grid" x1="' + L + '" x2="' + (W - R) + '" y1="' + y(g) + '" y2="' + y(g) + '"/><text x="' + (L - 6) + '" y="' + (y(g) + 3) + '" text-anchor="end">' + Fmt.sumbu(g) + '</text>';
    items.forEach(function (it, i) {
      var cx = L + slot * i + slot / 2;
      s += '<rect class="bar growy" style="animation-delay:' + (i * 50) + 'ms" x="' + (cx - bw - 1) + '" y="' + y(it.a) + '" width="' + bw + '" height="' + (T + h - y(it.a)) + '" rx="3" fill="var(--c1)" data-tip="' + e(it.tip) + '"/>';
      s += '<rect class="bar growy" style="animation-delay:' + (i * 50 + 25) + 'ms" x="' + (cx + 1) + '" y="' + y(it.b) + '" width="' + bw + '" height="' + (T + h - y(it.b)) + '" rx="3" fill="#C9A227" data-tip="' + e(it.tip) + '"/>';
      s += '<text x="' + cx + '" y="' + (H - 12) + '" text-anchor="middle" style="font-size:' + (items.length > 8 ? 8 : 9.5) + 'px">' + e(it.label) + '</text>';
    });
    return s + '</svg><div class="legend"><span><i class="sw" style="background:var(--c1)"></i>Alokasi</span><span><i class="sw" style="background:#C9A227"></i>Realisasi</span></div>';
  }
  return { tren: tren, donat: donat, hbar: hbar, kelompok: kelompok, PAL: PAL, kosong: kosong };
})();
