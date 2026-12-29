/* SI-MONA Polteknaker — aplikasi klien (SPA vanilla JS)
   Pola kinerja gas-scale-turbo2: 1 klik ≤ 1 perjalanan jaringan, kembali ke menu = 0 panggilan,
   SWR 30 dtk, penggabung batch per tik, prefetch idle + niat, boot tersimpan (F5 tanpa menunggu),
   login 1 panggilan (_sesudah), tulis + baca dalam 1 panggilan. Semua filter dashboard dihitung di browser. */
(function () {
  'use strict';
  var CFG = window.CONFIG || {};
  var DEMO = !!CFG.USE_MOCK || /[?&]demo=1/.test(location.search) || !/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(CFG.GAS_API_URL || '');
  var BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var BLN3 = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var R_SA = 'Super Admin', R_OP = 'Operator', R_PIM = 'Pimpinan', R_SEK = 'Sekretaris', R_PK = 'Pengelola Keuangan', R_PKA = 'Pengelola Keuangan AAKK';
  var JENIS = [['CMS', 'Bukti Transfer CMS', 'bi-receipt'], ['PAJAK', 'SSE dan Bukti Setor Pajak', 'bi-bank'], ['SBM', 'SBM', 'bi-file-earmark-text'], ['SP2D', 'SP2D', 'bi-cash-stack'], ['BARJAS', 'Dokumen Barjas', 'bi-folder2-open'], ['PERSEDIAAN', 'Persediaan', 'bi-box-seam'], ['LPJ', 'LPJ', 'bi-clipboard-check']];
  var JENIS_NAMA = {}; JENIS.forEach(function (j) { JENIS_NAMA[j[0]] = j[1]; });

  // ============================ UTIL ============================
  function $(s, r) { return (r || document).querySelector(s); }
  function $$(s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function debounce(fn, ms) { var t; return function () { var a = arguments, s = this; clearTimeout(t); t = setTimeout(function () { fn.apply(s, a); }, ms); }; }
  function jeda(ms) { return new Promise(function (ok) { setTimeout(ok, ms); }); }
  function pct(a, b) { return b ? a / b * 100 : 0; }
  function tglId(iso, jam) {
    if (!iso) return '-'; var m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/); if (!m) return esc(iso);
    return Number(m[3]) + ' ' + BLN3[Number(m[2]) - 1] + ' ' + m[1] + (jam !== false && m[4] ? ', ' + m[4] + '.' + m[5] : '');
  }
  function hashData(d) { var s = JSON.stringify(d), h = 5381; for (var i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0; return h; }
  function inisial(n) { return String(n || '?').replace(/[^A-Za-z ]/g, '').split(/\s+/).filter(Boolean).slice(0, 2).map(function (x) { return x[0]; }).join('').toUpperCase() || 'U'; }
  /** Nama dulu, kode di dalam kurung: "Sertifikasi Kompetensi (052)". Tanpa nama → kode saja. */
  function lbl(nama, kode) { nama = String(nama || '').trim(); kode = String(kode || ''); return nama && kode ? nama + ' (' + kode + ')' : nama || kode; }
  function opsi(list, val, kosong) { return (kosong != null ? '<option value="">' + esc(kosong) + '</option>' : '') + list.map(function (o) { var v = Array.isArray(o) ? o[0] : o, t = Array.isArray(o) ? o[1] : o; return '<option value="' + esc(v) + '"' + (String(v) === String(val) ? ' selected' : '') + '>' + esc(t) + '</option>'; }).join(''); }
  function statusSerapan(p, target) { var r = target ? p / target : 1; return r >= 1 ? { t: 'Sangat baik', c: 'ok' } : r >= 0.75 ? { t: 'On track', c: 'warn' } : { t: 'Perlu akselerasi', c: 'bad' }; }
  function angkaDari(s) { return Number(String(s || '').replace(/[^\d]/g, '')) || 0; }
  function lazyScript(src) { lazyScript.c = lazyScript.c || {}; if (!lazyScript.c[src]) lazyScript.c[src] = new Promise(function (ok, gagal) { var s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = function () { delete lazyScript.c[src]; gagal(new Error('Gagal memuat pustaka. Periksa koneksi.')); }; document.head.appendChild(s); }); return lazyScript.c[src]; }
  var XLSX_SRC = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
  var PDFJS_SRC = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js', PDFJS_WORKER = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  var XLSX_GAYA_SRC = 'https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js';
  /** SheetJS yang bisa menulis warna, garis, dan huruf. Bila gagal dimuat, dipakai versi biasa (isi sama, tanpa gaya). */
  function xlsxGaya() { if (xlsxGaya.x) return Promise.resolve(xlsxGaya.x); return xlsx().then(function (X) { return lazyScript(XLSX_GAYA_SRC).then(function () { xlsxGaya.x = window.XLSX; window.XLSX = X; return xlsxGaya.x; }, function () { return X; }); }); }
  function xlsx() { return window.XLSX ? Promise.resolve(window.XLSX) : lazyScript(XLSX_SRC).then(function () { return window.XLSX; }); }
  function siapkanBox(box, cb) { var inp = $('input', box); inp.onchange = function () { if (inp.files[0]) cb(inp.files[0], box); }; ['dragover', 'dragenter'].forEach(function (ev) { box.addEventListener(ev, function (e) { e.preventDefault(); box.classList.add('drag'); }); }); ['dragleave', 'drop'].forEach(function (ev) { box.addEventListener(ev, function (e) { e.preventDefault(); box.classList.remove('drag'); if (ev === 'drop' && e.dataTransfer.files[0]) cb(e.dataTransfer.files[0], box); }); }); }
  function bacaWb(file) { return xlsx().then(function (X) { return file.arrayBuffer().then(function (buf) { return X.read(buf, { type: 'array' }); }).then(function (wb) { var o = {}; wb.SheetNames.forEach(function (n) { o[n] = X.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }); }); o.__urut = wb.SheetNames; return o; }); }); }
  function unduhBlob(blob, nama) { var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = nama; document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500); }
  function b64keBlob(b64, mime) { var bin = atob(b64), u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return new Blob([u], { type: mime }); }
  function bacaBase64(file) { return new Promise(function (ok, gagal) { var r = new FileReader(); r.onload = function () { ok(String(r.result).split(',')[1] || ''); }; r.onerror = function () { gagal(new Error('Berkas tidak bisa dibaca.')); }; r.readAsDataURL(file); }); }

  // ---------- toast & progres ----------
  function toast(msg, jenis, ms) {
    var w = $('#toasts'), t = document.createElement('div'), ic = { ok: 'bi-check-circle-fill', err: 'bi-x-circle-fill', warn: 'bi-exclamation-triangle-fill', info: 'bi-info-circle-fill' };
    jenis = jenis || 'ok'; t.className = 'toast ' + jenis; t.setAttribute('role', jenis === 'err' ? 'alert' : 'status');
    t.innerHTML = '<i class="bi ' + ic[jenis] + '"></i><div>' + esc(msg) + '</div>';
    w.appendChild(t); setTimeout(function () { t.style.opacity = '0'; t.style.transition = 'opacity .3s'; setTimeout(function () { t.remove(); }, 320); }, ms || (jenis === 'err' ? 5500 : 3200));
  }
  var Muat = { n: 0, el: null, mulai: function () { this.n++; var e = this.el || (this.el = $('#muat')); e.classList.add('on'); e.style.width = '35%'; clearTimeout(this.t); this.t = setTimeout(function () { if (Muat.n) e.style.width = '75%'; }, 700); },
    selesai: function () { this.n = Math.max(0, this.n - 1); if (!this.n) { var e = this.el; e.style.width = '100%'; setTimeout(function () { if (!Muat.n) { e.classList.remove('on'); e.style.width = '0'; } }, 250); } } };

  // ---------- modal ----------
  var Modal = {
    tumpuk: [],
    buka: function (o) {
      var bg = document.createElement('div'); bg.className = 'mdl-bg';
      bg.innerHTML = '<div class="mdl" role="dialog" aria-modal="true" style="--w:' + (o.lebar || 720) + 'px"><div class="mdl-h"><div><h3>' + (o.ikon ? '<i class="bi ' + o.ikon + '"></i> ' : '') + esc(o.judul) + '</h3>' + (o.sub ? '<small>' + esc(o.sub) + '</small>' : '') + '</div><button class="x" type="button" aria-label="Tutup"><i class="bi bi-x-lg"></i></button></div><div class="mdl-b">' + (o.isi || '') + '</div>' + (o.kaki ? '<div class="mdl-f">' + o.kaki + '</div>' : '') + '</div>';
      document.body.appendChild(bg);
      var m = { el: bg, b: $('.mdl-b', bg), f: $('.mdl-f', bg), tutup: function () { if (!bg.parentNode) return; bg.remove(); Modal.tumpuk = Modal.tumpuk.filter(function (x) { return x !== m; }); if (o.onTutup) o.onTutup(); if (m.fokusLama) try { m.fokusLama.focus(); } catch (e) { } } };
      m.fokusLama = document.activeElement;
      $('.x', bg).onclick = m.tutup;
      bg.addEventListener('mousedown', function (e) { if (e.target === bg && !o.kunci) m.tutup(); });
      $$('[data-tutup]', bg).forEach(function (b) { b.onclick = m.tutup; });
      Modal.tumpuk.push(m);
      setTimeout(function () { var f = $('input:not([type=hidden]):not([disabled]), select, textarea, .mdl-f .btn-p', bg); if (f) f.focus(); }, 30);
      return m;
    },
    konfirmasi: function (judul, pesan, label, bahaya) {
      return new Promise(function (ok) {
        var m = Modal.buka({ judul: judul, ikon: bahaya ? 'bi-exclamation-triangle' : 'bi-question-circle', lebar: 460, isi: '<p style="margin:0">' + pesan + '</p>', kaki: '<button class="btn" data-tutup>Batal</button><button class="btn ' + (bahaya ? 'btn-d' : 'btn-p') + '" id="kfYa">' + esc(label || 'Ya') + '</button>', onTutup: function () { ok(false); } });
        $('#kfYa', m.el).onclick = function () { m.tutup = (function (t) { return function () { m.el.remove(); Modal.tumpuk = Modal.tumpuk.filter(function (x) { return x !== m; }); }; })(); m.tutup(); ok(true); };
        setTimeout(function () { $('#kfYa', m.el).focus(); }, 40);
      });
    }
  };
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && Modal.tumpuk.length) Modal.tumpuk[Modal.tumpuk.length - 1].tutup(); });
  function tampilSalah(form, err) {
    $$('.fld.salah', form).forEach(function (f) { f.classList.remove('salah'); var x = $('.err', f); if (x) x.textContent = ''; });
    var fields = (err && err.fields) || {}, pertama = null;
    Object.keys(fields).forEach(function (k) { var inp = $('[name="' + k + '"]', form); if (!inp) return; var f = inp.closest('.fld'); if (!f) return; f.classList.add('salah'); var x = $('.err', f); if (!x) { x = document.createElement('div'); x.className = 'err'; f.appendChild(x); } x.textContent = fields[k]; pertama = pertama || inp; });
    if (pertama) pertama.focus();
    if (err && err.message) toast(err.message, 'err');
  }
  function tombolSibuk(btn, sibuk, teks) { if (!btn) return; if (sibuk) { btn.dataset.asli = btn.innerHTML; btn.disabled = true; btn.innerHTML = '<span class="spin"></span> ' + esc(teks || 'Memproses…'); } else { btn.disabled = false; if (btn.dataset.asli) btn.innerHTML = btn.dataset.asli; } }

  // ---------- tooltip grafik ----------
  var tip = document.createElement('div'); tip.id = 'tip'; document.addEventListener('DOMContentLoaded', function () { document.body.appendChild(tip); });
  function posTip(e) { var x = e.clientX + 14, y = e.clientY + 14, r = tip.getBoundingClientRect(); if (x + r.width > innerWidth - 8) x = e.clientX - r.width - 14; if (y + r.height > innerHeight - 8) y = e.clientY - r.height - 14; tip.style.left = x + 'px'; tip.style.top = y + 'px'; }
  document.addEventListener('mouseover', function (e) { var t = e.target.closest && e.target.closest('[data-tip]'); if (!t) { tip.classList.remove('on'); return; } tip.textContent = t.getAttribute('data-tip'); tip.classList.add('on'); posTip(e); });
  document.addEventListener('mousemove', function (e) { if (tip.classList.contains('on')) posTip(e); }, { passive: true });
  document.addEventListener('touchstart', function (e) { var t = e.target.closest && e.target.closest('[data-tip]'); if (!t) { tip.classList.remove('on'); return; } tip.textContent = t.getAttribute('data-tip'); tip.classList.add('on'); var p = e.touches[0]; posTip({ clientX: p.clientX, clientY: p.clientY }); }, { passive: true });

  // ============================ API (turbo2 §4.1) ============================
  var BACA = {};
  'auth.boot dash.data dash.detil keg.list dok.list dok.ambil imp.riwayat set.users set.map set.umum lap.rekap sibuk.data sibuk.kas sibuk.log sibuk.buktiAmbil'.split(' ').forEach(function (a) { BACA[a] = 1; });
  function ApiError(code, message, fields) { this.code = code || 'SERVER'; this.message = message || 'Terjadi kesalahan.'; this.fields = fields || null; }
  ApiError.prototype = Object.create(Error.prototype);
  var API = {
    token: '', putus: false, lastMs: 0, versiServer: '',
    panggil: function (action, payload, o) {
      o = o || {};
      var self = this, req = { action: action, token: this.token, payload: payload ? JSON.parse(JSON.stringify(payload)) : {} };
      if (o.sesudah) req.payload._sesudah = o.sesudah;
      if (!o.diam) Muat.mulai();
      return this._kirim(req, o, 0).then(function (res) {
        if (!o.diam) Muat.selesai();
        if (res.tokenBaru) { self.token = res.tokenBaru; Sesi.simpanToken(res.tokenBaru); }
        if (res.ms != null) self.lastMs = res.ms;
        if (res.v) self.versiServer = res.v;
        if (!res.ok) {
          var er = res.error || {};
          if (er.code === 'AUTH_REQUIRED' && action !== 'auth.login') Sesi.berakhir(er.message);
          throw new ApiError(er.code, er.message, er.fields);
        }
        if (!BACA[action] && action !== 'batch') Data.setelahTulis(o.sesudah, res.sesudah);
        return o.lengkap ? res : res.data;
      }, function (err) {
        if (!o.diam) Muat.selesai();
        throw err instanceof ApiError ? err : new ApiError('JARINGAN', (err && err.message) || 'Koneksi gagal.');
      });
    },
    _kirim: function (req, o, coba) {
      var self = this, bolehUlang = BACA[req.action] || req.action === 'batch';
      var jalan;
      if (DEMO) jalan = window.DemoServer.kirim(req);
      else {
        var ctrl = window.AbortController ? new AbortController() : null, batas = setTimeout(function () { if (ctrl) ctrl.abort(); }, o.batasMs || 60000);
        jalan = fetch(CFG.GAS_API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(req), redirect: 'follow', signal: ctrl ? ctrl.signal : undefined })
          .then(function (r) { clearTimeout(batas); if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); }, function (e) { clearTimeout(batas); throw e; })
          .then(function (t) { try { return JSON.parse(t); } catch (e) { throw new Error('Respons server bukan JSON. Periksa URL /exec dan akses "Siapa saja".'); } });
      }
      return jalan.then(function (res) {
        self.putus = false; Shell.daring(true);
        if (!res.ok && res.error && res.error.code === 'SERVER_BUSY' && coba < 2) return jeda(700 * (coba + 1)).then(function () { return self._kirim(req, o, coba + 1); });
        return res;
      }, function (err) {
        if (bolehUlang && coba < 2) return jeda(600 * (coba + 1)).then(function () { return self._kirim(req, o, coba + 1); });
        self.putus = true; Shell.daring(navigator.onLine);
        throw new ApiError('JARINGAN', err && err.name === 'AbortError' ? 'Server tidak merespons (batas waktu). Coba lagi.' : 'Tidak dapat terhubung ke server. ' + ((err && err.message) || ''));
      });
    },
    hangatkan: function (lingkup) {
      if (DEMO) return;
      try { var k = 'warm_' + lingkup, t = +sessionStorage.getItem(k) || 0; if (Date.now() - t < 240000) return; sessionStorage.setItem(k, Date.now()); fetch(CFG.GAS_API_URL + '?w=' + lingkup, { mode: 'no-cors' }).catch(function () { }); } catch (e) { }
    }
  };

  // ============================ DATA (SWR + batch + prefetch) ============================
  var Data = {
    c: {}, inflight: {}, epoch: 0, dipakai: {}, antre: null, SEGAR: 30000,
    kunci: function (a, p) { return a + '|' + JSON.stringify(p || {}); },
    ambil: function (a, p, o) {
      o = o || {}; var k = this.kunci(a, p), e = this.c[k], segar = o.ttl == null ? this.SEGAR : o.ttl;
      this.dipakai[k] = 1;
      if (e && !o.paksa && !e.tulis) { if (e.basi || Date.now() - e.t > segar) this._jaringan(a, p, k, true); return Promise.resolve(e.d); }
      return this._jaringan(a, p, k, false, o.paksa);
    },
    _jaringan: function (a, p, k, latar, segarkan) {
      var self = this, ep = this.epoch;
      if (this.inflight[k] && !segarkan) return this.inflight[k];
      var pk = segarkan ? Object.assign({ _fresh: true }, p || {}) : p;
      var pr = this._antre(a, pk, latar).then(function (d) {
        delete self.inflight[k];
        if (ep !== self.epoch && latar) return d;
        var lama = self.c[k], h = hashData(d);
        self.c[k] = { d: d, t: Date.now(), h: h };
        self.simpanSesi();
        if (latar && lama && lama.h !== h && self.dipakai[k]) Router.segarkanDiam();
        return d;
      }, function (er) { delete self.inflight[k]; if (latar) return null; throw er; });
      this.inflight[k] = pr; return pr;
    },
    _antre: function (a, p, diam) {
      var self = this;
      return new Promise(function (ok, gagal) {
        if (!self.antre) { self.antre = []; setTimeout(function () { self._kirimAntre(); }, 0); }
        self.antre.push({ a: a, p: p, ok: ok, gagal: gagal, diam: diam });
      });
    },
    _kirimAntre: function () {
      var q = this.antre; this.antre = null;
      while (q && q.length) {
        var paket = q.splice(0, 10);
        if (paket.length === 1) { var j = paket[0]; API.panggil(j.a, j.p, { diam: j.diam }).then(j.ok, j.gagal); continue; }
        (function (paket) {
          API.panggil('batch', { calls: paket.map(function (j) { return { action: j.a, payload: j.p }; }) }, { diam: paket.every(function (j) { return j.diam; }) })
            .then(function (hasil) {
              paket.forEach(function (j, i) {
                var r = hasil[i] || {};
                if (r.tokenBaru) { API.token = r.tokenBaru; Sesi.simpanToken(r.tokenBaru); }
                if (r.ok) j.ok(r.data);
                else { if (r.error && r.error.code === 'AUTH_REQUIRED') Sesi.berakhir(r.error.message); j.gagal(new ApiError((r.error || {}).code, (r.error || {}).message)); }
              });
            }, function (er) { paket.forEach(function (j) { j.gagal(er); }); });
        })(paket);
      }
    },
    setelahTulis: function (minta, hasil) {
      this.epoch++; var c = this.c, self = this;
      Object.keys(c).forEach(function (k) { c[k].basi = true; c[k].tulis = true; });
      (hasil || []).forEach(function (r, i) { var q = minta && minta[i]; if (r && r.ok && q) self.c[self.kunci(q[0], q[1])] = { d: r.data, t: Date.now(), h: hashData(r.data) }; });
      this.simpanSesi();
    },
    hapusSemua: function () { this.c = {}; this.inflight = {}; this.epoch++; try { Object.keys(sessionStorage).forEach(function (k) { if (/^(swr_|boot_)/.test(k)) sessionStorage.removeItem(k); }); } catch (e) { } },
    prefetch: function (daftar, segera) {
      var self = this, f = function () { daftar.forEach(function (x) { var k = self.kunci(x[0], x[1]); if (!self.c[k] && !self.inflight[k]) self._jaringan(x[0], x[1] || {}, k, true); }); };
      if (segera) f(); else if (window.requestIdleCallback) requestIdleCallback(f, { timeout: 2500 }); else setTimeout(f, 900);
    },
    simpanSesi: debounce(function () { if (!Sesi.uid) return; try { var o = {}; Object.keys(Data.c).filter(function (k) { return k.indexOf('dok.ambil') !== 0 && k.indexOf('sibuk.') !== 0 && k.indexOf('lap.') !== 0; }).sort(function (a, b) { return Data.c[b].t - Data.c[a].t; }).slice(0, 20).forEach(function (k) { o[k] = Data.c[k]; }); sessionStorage.setItem('swr_' + Sesi.uid, JSON.stringify(o)); } catch (e) { } }, 1200),
    pulihkanSesi: function () { try { var o = JSON.parse(sessionStorage.getItem('swr_' + Sesi.uid) || '{}'); Object.keys(o).forEach(function (k) { o[k].basi = true; Data.c[k] = o[k]; }); } catch (e) { } }
  };
  function Q(a, p, o) { return Data.ambil(a, p, o); }
  function T(a, p, o) { return API.panggil(a, p, o); }

  // ============================ SESI ============================
  var Sesi = {
    uid: '', me: null, boot: null,
    simpanToken: function (t) { API.token = t; try { localStorage.setItem('simona_token', t); } catch (e) { } },
    simpan: function (token, me) { this.simpanToken(token); this.me = me; this.uid = me.id; try { localStorage.setItem('simona_me', JSON.stringify(me)); } catch (e) { } },
    pulihkan: function () { try { var t = localStorage.getItem('simona_token'), me = JSON.parse(localStorage.getItem('simona_me') || 'null'); if (t && me) { API.token = t; this.me = me; this.uid = me.id; return true; } } catch (e) { } return false; },
    terapkanBoot: function (b) { this.boot = b; this.me = b.me; this.uid = b.me.id; try { sessionStorage.setItem('boot_' + this.uid, JSON.stringify(b)); localStorage.setItem('simona_me', JSON.stringify(b.me)); } catch (e) { } },
    bootTersimpan: function () { try { return JSON.parse(sessionStorage.getItem('boot_' + this.uid) || 'null'); } catch (e) { return null; } },
    hapus: function () { Data.hapusSemua(); API.token = ''; this.me = null; this.uid = ''; this.boot = null; HST = {}; try { localStorage.removeItem('simona_token'); localStorage.removeItem('simona_me'); } catch (e) { } },
    berakhir: function (pesan) { if (!this.uid && !API.token) return; this.hapus(); Modal.tumpuk.slice().forEach(function (m) { m.tutup(); }); Login.tampil(); toast(pesan || 'Sesi berakhir. Silakan masuk kembali.', 'warn'); },
    adalah: function (r) { return this.me && this.me.role === r; },
    /* peran hanya-baca (tidak mengisi data): Pimpinan, Sekretaris, Pengelola Keuangan */
    bacaSaja: function () { return this.adalah(R_PIM) || this.adalah(R_SEK) || this.adalah(R_PK) || this.adalah(R_PKA); },
    /* boleh mengimpor laporan (Import Database) */
    bolehImpor: function () { return this.adalah(R_SA) || this.adalah(R_PK) || this.adalah(R_PKA); },
    /* SIBUK: modul keuangan AAKK (server tetap memeriksa setiap permintaan) */
    bolehSibuk: function () { return this.adalah(R_SA) || this.adalah(R_PKA); }
  };
  var HST = {};   // state filter per halaman (dipertahankan saat pindah menu)

  // ============================ SHELL ============================
  var Shell = {
    gambar: function () {
      var me = Sesi.me, b = Sesi.boot || {}, app = b.app || {};
      var nav = '<div class="grp">Utama</div>' + link('beranda', 'bi-grid-1x2', 'Beranda') + link('kegiatan', 'bi-journal-text', 'Catatan Kegiatan') +
        '<div class="grp">Berkas Pendukung</div>' + JENIS.map(function (j) { return link('berkas/' + j[0], j[2], j[1]); }).join('') +
        (Sesi.bolehSibuk() ? '<div class="grp">SIBUK · Keuangan AAKK</div>' + link('sibuk', 'bi-wallet2', 'Dashboard SIBUK') + link('sibuk/trx', 'bi-receipt-cutoff', 'Transaksi') + link('sibuk/pk', 'bi-cash-coin', 'Panjar Kerja') + link('sibuk/gup', 'bi-arrow-repeat', 'Revolving & GUP') + link('sibuk/pagu', 'bi-pie-chart', 'Pagu Unit') + link('sibuk/banding', 'bi-check2-square', 'Cek SAKTI') + link('sibuk/atur', 'bi-sliders2', 'Pengaturan SIBUK') : '') +
        (Sesi.bolehImpor() || me.role === R_SA ? '<div class="grp">Administrasi</div>' + (Sesi.bolehImpor() ? link('import', 'bi-cloud-arrow-up', 'Import Database') : '') + (me.role === R_SA ? link('pengaturan', 'bi-gear', 'Pengaturan') : '') : '') +
        '<div class="grp">Akun</div><button type="button" data-act="sandi"><i class="bi bi-key"></i>Ganti sandi</button><button type="button" data-act="keluar"><i class="bi bi-box-arrow-right"></i>Logout</button>';
      function link(h, ic, t) { return '<a href="#/' + h + '" data-nav="' + h + '"><i class="bi ' + ic + '"></i><span>' + esc(t) + '</span></a>'; }
      $('#nav').innerHTML = nav;
      $('#brandSub').textContent = 'Monitoring Realisasi TA ' + (app.TA_AKTIF || '');
      $('#chipTa').innerHTML = '<i class="bi bi-calendar3"></i>TA ' + esc(app.TA_AKTIF || '-');
      $('#userNm').textContent = me.role;
      $('#userAv').textContent = inisial(me.nama);
      $('#dbLink').classList.toggle('hidden', !b.dbUrl); if (b.dbUrl) $('#dbLink').href = b.dbUrl;
      $('#verApp').title = 'Server v' + (b.versi || '-'); $('#verApp').textContent = 'v' + window.SIMONA.versi + (DEMO ? ' · mode demo' : '');
      this.chipSakti();
      document.title = (app.NAMA_APP || 'SI-MONA') + ' — ' + (app.INSTANSI || 'Polteknaker');
    },
    chipSakti: function () { var s = Sesi.boot && Sesi.boot.sakti; $('#chipSakti').innerHTML = '<i class="bi bi-clock-history"></i>' + (s ? 'Update SAKTI: ' + tglId(s.waktu) : 'Data SAKTI belum diimport'); },
    tandai: function (h) { $$('#nav a').forEach(function (a) { a.classList.toggle('on', a.getAttribute('data-nav') === h); if (a.getAttribute('data-nav') === h) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current'); }); },
    judul: function (t, s) { $('#pgTitle').textContent = t; $('#pgSub').textContent = s || ''; },
    tutupNav: function () { $('#app').classList.remove('nav-open'); },
    daring: function (ya) { var el = $('#offline'); if (el) el.classList.toggle('hidden', ya !== false); },
    menuUser: function () {
      var ada = $('.menu-pop'); if (ada) { ada.remove(); return; }
      var me = Sesi.me, m = document.createElement('div'); m.className = 'menu-pop'; m.setAttribute('role', 'menu');
      m.innerHTML = '<div class="hd"><b>' + esc(me.nama) + '</b><small>' + esc(me.email) + '</small><br><span class="pill info" style="margin-top:6px">' + esc(me.role + (me.bidang && me.bidang !== 'Semua' ? ' · ' + me.bidang : '')) + '</span></div>' +
        '<button data-act="sandi" role="menuitem"><i class="bi bi-key"></i>Ganti sandi</button><button data-act="tema" role="menuitem"><i class="bi bi-moon-stars"></i>Mode gelap / terang</button><button data-act="keluar" role="menuitem"><i class="bi bi-box-arrow-right"></i>Logout</button>';
      $('.top').appendChild(m);
      setTimeout(function () { document.addEventListener('click', function tutup(e) { if (!m.contains(e.target)) { m.remove(); document.removeEventListener('click', tutup); } }); }, 0);
    }
  };
  function aturTema(t) { document.documentElement.setAttribute('data-theme', t); try { localStorage.setItem('simona_tema', t); } catch (e) { } var b = $('#btnTema'); if (b) b.innerHTML = t === 'dark' ? '<i class="bi bi-sun"></i> Mode terang' : '<i class="bi bi-moon-stars"></i> Mode gelap'; var mt = $('meta[name=theme-color]'); if (mt) mt.content = t === 'dark' ? '#071A33' : '#0B2E59'; }
  function gantiTema() { aturTema(document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark'); }

  document.addEventListener('click', function (e) {
    var a = e.target.closest('[data-act]'); if (!a) return;
    var act = a.getAttribute('data-act');
    if (act === 'sandi') { e.preventDefault(); $('.menu-pop') && $('.menu-pop').remove(); Shell.tutupNav(); modalSandi(); }
    else if (act === 'keluar') { e.preventDefault(); keluar(); }
    else if (act === 'tema') { gantiTema(); $('.menu-pop') && $('.menu-pop').remove(); }
    else if (act === 'user') { e.stopPropagation(); Shell.menuUser(); }
    else if (act === 'burger') $('#app').classList.toggle('nav-open');
    else if (act === 'backdrop') Shell.tutupNav();
    else if (act === 'refresh') segarkanSemua(a);
  });
  function keluar() { Modal.konfirmasi('Keluar', 'Akhiri sesi dan keluar dari SI-MONA?', 'Logout').then(function (ya) { if (!ya) return; Sesi.hapus(); Login.tampil(); toast('Anda telah keluar.', 'info'); }); }
  function segarkanSemua(btn) {
    tombolSibuk(btn, true, 'Memuat');
    Data.c = {}; Data.epoch++;
    Promise.all([Q('auth.boot', {}, { paksa: true }).then(function (b) { Sesi.terapkanBoot(b); Shell.gambar(); })]).then(function () { return Router.tampilkan({ diam: true }); })
      .then(function () { toast('Data diperbarui dari server.', 'info'); }, function (er) { toast(er.message, 'err'); }).then(function () { tombolSibuk(btn, false); });
  }

  // ============================ ROUTER ============================
  var Halaman = {};
  var Router = {
    seq: 0, cur: null,
    daftar: function (id, d) { Halaman[id] = d; },
    parse: function () { var h = location.hash.replace(/^#\/?/, ''), q = {}, i = h.indexOf('?'); if (i >= 0) { h.slice(i + 1).split('&').forEach(function (kv) { var p = kv.split('='); if (p[0]) q[decodeURIComponent(p[0])] = decodeURIComponent(p[1] || ''); }); h = h.slice(0, i); } var p = h.split('/'); return { id: p[0] || 'beranda', arg: p[1] || '', q: q, path: h || 'beranda' }; },
    tampilkan: function (o) {
      o = o || {};
      var r = this.parse(), d = Halaman[r.id];
      if (!d || (d.roles && d.roles.indexOf(Sesi.me.role) < 0)) { if (location.hash !== '#/beranda') { location.hash = '#/beranda'; return Promise.resolve(); } r = { id: 'beranda', arg: '', q: {}, path: 'beranda' }; d = Halaman.beranda; }
      var my = ++this.seq, self = this, isi = $('#isi'), el = document.createElement('div'), tunda = [];
      el.className = 'isi-hal';
      var ctx = { el: el, q: r.q, arg: r.arg, basi: function () { return my !== self.seq; }, nanti: function (fn) { tunda.push(fn); } };
      this.cur = r;
      var jd = typeof d.judul === 'function' ? d.judul(r) : d.judul; Shell.judul(jd[0], jd[1]);
      Shell.tandai(r.path); Shell.tutupNav();
      var gulir = window.scrollY;
      var skel = o.diam ? null : setTimeout(function () { if (!ctx.basi()) isi.innerHTML = '<div class="isi-hal">' + kerangka(d.kerangka) + '</div>'; }, 90);
      return Promise.resolve().then(function () { return d.render(ctx); }).then(function () {
        clearTimeout(skel); isi.classList.remove('redup');
        if (ctx.basi()) return;
        isi.replaceChildren(el);
        if (o.diam) window.scrollTo(0, gulir); else window.scrollTo(0, 0);
        tunda.forEach(function (fn) { try { fn(); } catch (e) { console.error(e); } });
      }, function (er) {
        clearTimeout(skel); isi.classList.remove('redup');
        if (ctx.basi()) return;
        isi.innerHTML = '<div class="isi-hal"><div class="card kosong"><i class="bi bi-wifi-off"></i><b>Data belum dapat dimuat</b><p>' + esc(er.message) + '</p><button class="btn btn-p" id="cobaLagi"><i class="bi bi-arrow-clockwise"></i> Coba lagi</button></div></div>';
        $('#cobaLagi').onclick = function () { Router.tampilkan(); };
      });
    },
    segarkanDiam: debounce(function () { if (Modal.tumpuk.length) { Router._tunda = true; return; } Router.tampilkan({ diam: true }); }, 120),
    muatUlang: function () { $('#isi').classList.add('redup'); return this.tampilkan({ diam: true }); }
  };
  function kerangka(jenis) {
    var b = function (h, w) { return '<div class="sk" style="height:' + h + 'px;' + (w ? 'width:' + w : '') + '"></div>'; };
    if (jenis === 'dash') return b(150) + '<div class="kpis">' + [1, 2, 3, 4, 5].map(function () { return b(104); }).join('') + '</div>' + b(170) + '<div class="g3">' + b(300) + b(300) + b(300) + '</div>';
    if (jenis === 'kartu') return b(100) + b(130) + '<div class="docs">' + [1, 2, 3, 4, 5, 6].map(function () { return b(260); }).join('') + '</div>';
    return b(100) + b(110) + b(380);
  }
  window.addEventListener('hashchange', function () { if (Sesi.me) Router.tampilkan(); });

  // prefetch niat: kursor mendekat / sentuh / fokus pada menu
  var niatTerakhir = {};
  ['mouseover', 'touchstart', 'focusin'].forEach(function (ev) {
    document.addEventListener(ev, function (e) {
      var a = e.target.closest && e.target.closest('a[href^="#/"]'); if (!a || !Sesi.me) return;
      var h = a.getAttribute('href').slice(2), id = h.split(/[?\/]/)[0], d = Halaman[id];
      if (!d || !d.muat || Date.now() - (niatTerakhir[h] || 0) < 30000) return;
      if (d.roles && d.roles.indexOf(Sesi.me.role) < 0) return;
      niatTerakhir[h] = Date.now(); Data.prefetch(d.muat({ arg: h.split('/')[1] || '' }), true);
    }, { passive: true });
  });

  // ============================ PERHITUNGAN DASHBOARD ============================
  function siapkanModel(M) {
    if (M._siap) return M;
    var by = {}; M.akun.forEach(function (a) { (by[a.k] = by[a.k] || []).push(a); }); M._akunBy = by;
    M._subBy = {}; M.subs.forEach(function (s) { M._subBy[s.k] = s; s._cari = (s.k + ' ' + s.n + ' ' + s.roN + ' ' + s.kompN + ' ' + s.kroN).toLowerCase(); });
    if (!M.bulanData) M.subs.forEach(function (s) { var sr = M.seri[s.k]; s.sd = sr ? sr.reduce(function (a, v) { return a + v; }, 0) : 0; });   // SAKTI belum ada: realisasi dari data historis
    M._siap = true; return M;
  }
  function filterAwal(M) { var b = Sesi.me.role === R_PIM && Sesi.me.bidang && Sesi.me.bidang !== 'Semua' ? Sesi.me.bidang : ''; return { bidang: b, kro: '', ro: '', komp: '', bulan: M.bulanData || (new Date().getMonth() + 1), cari: '', ambang: M.ambang || 50, rendah: false, grup: 'bidang', hal: 1 }; }
  function hitung(M, f) {
    siapkanModel(M);
    var q = (f.cari || '').trim().toLowerCase(), amb = Number(f.ambang) || 50;
    var subs = [];
    M.subs.forEach(function (s) {
      if (f.bidang && s.b !== f.bidang) return; if (f.kro && s.kro !== f.kro) return; if (f.ro && s.ro !== f.ro) return; if (f.komp && s.ro + '.' + s.komp !== f.komp) return;
      var x = s;
      if (q && s._cari.indexOf(q) < 0) {
        var ak = (M._akunBy[s.k] || []).filter(function (a) { return (a.a + ' ' + a.n).toLowerCase().indexOf(q) >= 0; });
        if (!ak.length) return;
        x = Object.assign({}, s, { pagu: 0, sd: 0, sisa: 0, ini: 0, _akun: ak }); ak.forEach(function (a) { x.pagu += a.pagu; x.sd += a.sd; x.sisa += a.sisa; x.ini += a.ini; });
      }
      x._p = pct(x.sd, x.pagu);
      if (f.rendah && !(x.pagu > 0 && x._p < amb)) return;
      subs.push(x);
    });
    var tot = { pagu: 0, sd: 0, sisa: 0, ini: 0 }; subs.forEach(function (s) { tot.pagu += s.pagu; tot.sd += s.sd; tot.sisa += s.sisa; tot.ini += s.ini; });
    var bl = Number(f.bulan) || M.bulanData, bd = M.bulanData, real = [], rpd = [];
    for (var i = 0; i < 12; i++) { real.push(0); rpd.push(0); }
    subs.forEach(function (s) { var sr = M.seri[s.k], rp = M.rpd[s.k]; for (var i = 0; i < 12; i++) { if (sr) real[i] += sr[i]; if (rp) rpd[i] += rp[i]; } });
    var target = bd ? M.target[bd - 1] : 0, persen = pct(tot.sd, tot.pagu);
    var perB = {}; (Sesi.boot.bidang || []).forEach(function (b) { perB[b] = { b: b, pagu: 0, sd: 0, sisa: 0, n: 0, nDok: 0, nReal: 0 }; });
    subs.forEach(function (s) { var g = perB[s.b || '—'] || (perB[s.b || '—'] = { b: s.b || '—', pagu: 0, sd: 0, sisa: 0, n: 0, nDok: 0, nReal: 0 }); g.pagu += s.pagu; g.sd += s.sd; g.sisa += s.sisa; g.n++; if (s.sd > 0) { g.nReal++; if (M.dok[s.k]) g.nDok++; } });
    var rendah = subs.filter(function (s) { return s.pagu > 0 && s._p < amb; }).sort(function (a, b) { return b.sisa - a.sisa; });
    var sisaBulan = bd >= 12 ? 1 : 12 - bd;
    var kegN = 0, kegV = 0; subs.forEach(function (s) { var g = M.keg[s.k]; if (g) { kegN += g.n; kegV += g.v; } });
    var nReal = subs.filter(function (s) { return s.sd > 0; }), nDok = nReal.filter(function (s) { return M.dok[s.k]; });
    var dev = bd && rpd[bd - 1] ? (real[bd - 1] - rpd[bd - 1]) / rpd[bd - 1] * 100 : null;
    var dokTotal = 0; subs.forEach(function (s) { dokTotal += M.dok[s.k] || 0; });
    return { subs: subs, tot: tot, persen: persen, target: target, st: statusSerapan(persen, target), real: real, rpd: rpd, bl: bl, bd: bd, realBulan: real[bl - 1] || 0, perB: perB, rendah: rendah,
      butuh: tot.sisa / sisaBulan, kegN: kegN, kegV: kegV, nReal: nReal.length, nDok: nDok.length, dev: dev, amb: amb, dokTotal: dokTotal,
      nRo: Object.keys(subs.reduce(function (o, s) { o[s.ro] = 1; return o; }, {})).length };
  }
  function kelompokkan(H, grup) {
    var g = {}, urut = [];
    H.subs.forEach(function (s) {
      var k = grup === 'kro' ? s.kro : grup === 'ro' ? s.ro : grup === 'sub' ? s.k : (s.b || 'Belum dipetakan');
      var r = g[k];
      if (!r) { r = g[k] = { k: k, nama: grup === 'kro' ? s.kroN : grup === 'ro' ? s.roN : grup === 'sub' ? s.n : ((Sesi.boot.bidangNama || {})[s.b] || 'Sub komponen tanpa bidang'), pagu: 0, sd: 0, sisa: 0, n: 0, subs: [] }; urut.push(r); }
      r.pagu += s.pagu; r.sd += s.sd; r.sisa += s.sisa; r.n++; r.subs.push(s);
    });
    urut.forEach(function (r) { r.p = pct(r.sd, r.pagu); });
    return urut.sort(function (a, b) { return a.k < b.k ? -1 : 1; });
  }

  // ============================ HALAMAN: BERANDA ============================
  Router.daftar('beranda', {
    judul: ['Beranda', 'Dashboard monitoring realisasi anggaran Politeknik Ketenagakerjaan'], kerangka: 'dash',
    muat: function () { return [['dash.data', {}]]; },
    render: function (ctx) {
      return Q('dash.data', {}).then(function (M) {
        if (ctx.basi()) return;
        siapkanModel(M);
        Data.prefetch([['dash.detil', {}]]);   // rincian siap sebelum diklik
        var f = HST.beranda || (HST.beranda = filterAwal(M));
        var app = Sesi.boot.app || {}, bd = M.bulanData, pimpinan = Sesi.bacaSaja();
        var kro = uniq(M.subs, 'kro', 'kroN'), ro = uniq(M.subs.filter(function (s) { return !f.kro || s.kro === f.kro; }), 'ro', 'roN'), komp = uniq(M.subs.filter(function (s) { return (!f.kro || s.kro === f.kro) && (!f.ro || s.ro === f.ro); }).map(function (s) { return { kk: s.ro + '.' + s.komp, kd: s.komp, kn: s.kompN }; }), 'kk', 'kn', 'kd');
        var bidangOps = (Sesi.boot.bidang || []).map(function (b) { return [b, b + ' — ' + Sesi.boot.bidangNama[b]]; });
        var bulanOps = []; for (var i = 1; i <= 12; i++) bulanOps.push([i, BULAN[i - 1]]);
        ctx.el.innerHTML =
          '<section class="banner"><div style="position:relative;z-index:1"><span class="tag"><i class="bi bi-activity"></i>Monitoring Realisasi Anggaran</span><h2>Dashboard Realisasi Anggaran ' + esc(app.INSTANSI || 'Politeknik Ketenagakerjaan') + ' TA ' + esc(M.ta) + '</h2><p>Pantau alokasi, realisasi bulanan, capaian KRO/RO, sisa anggaran, dan sub komponen dengan realisasi rendah untuk mendukung pengambilan keputusan.</p><div class="pils"><span><i class="bi bi-funnel"></i>Filter responsif</span><span><i class="bi bi-graph-up"></i>Grafik animatif</span><span><i class="bi bi-diagram-3"></i>Akses per bidang</span><span><i class="bi bi-phone"></i>Mobile friendly</span></div></div>' +
          '<div class="side-info"><div class="bx"><i class="bi bi-database-check"></i><div><small>Data SAKTI s.d.</small><b>' + (bd ? BULAN[bd - 1] + ' ' + M.ta : 'Belum diimport') + '</b></div></div><div class="bx"><i class="bi bi-bullseye"></i><div><small>Target serapan internal</small><b>' + (bd ? Fmt.pct(M.target[bd - 1], 0) + ' s.d. ' + BULAN[bd - 1] : '—') + '</b></div></div></div></section>' +
          (M.belumPeta && M.belumPeta.length && Sesi.adalah(R_SA) ? '<div class="note warn"><i class="bi bi-exclamation-triangle"></i><div><b>' + M.belumPeta.length + ' sub komponen belum dipetakan ke bidang</b> (' + esc(M.belumPeta.slice(0, 4).join(', ')) + (M.belumPeta.length > 4 ? ', …' : '') + '). <a href="#/pengaturan?tab=peta">Petakan sekarang</a>.</div></div>' : '') +
          (!bd ? '<div class="note"><i class="bi bi-info-circle"></i><div>Belum ada data SAKTI untuk TA ' + esc(M.ta) + '. ' + (Sesi.bolehImpor() ? '<a href="#/import">Import laporan GLP039</a> untuk mengisi dashboard.' : 'Hubungi Super Admin untuk mengimport laporan GLP039.') + '</div></div>' : '') +
          '<div id="bKpi"></div>' +
          '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-sliders"></i>Filter Dashboard</h3><span class="sp"></span><div class="toolbar">' +
          (Sesi.bolehImpor() ? '<a class="btn btn-sm" href="#/import"><i class="bi bi-cloud-arrow-up"></i>Import Database</a>' : '') +
          (!pimpinan ? '<button class="btn btn-sm btn-g" data-b="tambah"><i class="bi bi-plus-lg"></i>Tambah Data</button><button class="btn btn-sm" data-b="berikut"><i class="bi bi-calendar-plus"></i>Input Bulan Berikutnya</button>' : '') +
          '</div></div><div class="panel-b"><p class="desc">RO dan Komponen otomatis mengikuti KRO/RO yang dipilih. Semua filter diproses langsung di perangkat Anda.</p>' +
          '<div class="filt">' +
          fld('Bidang', '<select class="sel" name="bidang"' + (M.lingkup !== 'Semua' ? ' disabled' : '') + '>' + opsi(bidangOps, M.lingkup !== 'Semua' ? M.lingkup : f.bidang, 'Semua bidang') + '</select>') +
          fld('KRO', '<select class="sel" name="kro">' + opsi(kro, f.kro, 'Semua KRO') + '</select>') +
          fld('RO', '<select class="sel" name="ro">' + opsi(ro, f.ro, 'Semua RO') + '</select>') +
          fld('Komponen', '<select class="sel" name="komp">' + opsi(komp, f.komp, 'Semua komponen') + '</select>') +
          '</div><div class="filt b2">' +
          fld('Bulan', '<select class="sel" name="bulan">' + opsi(bulanOps, f.bulan) + '</select>') +
          fld('Pencarian uraian / akun', '<div class="ico-inp"><i class="bi bi-search"></i><input class="inp" name="cari" type="search" placeholder="Cari akun, uraian, kode RO atau sub komponen" value="' + esc(f.cari) + '" autocomplete="off"></div>') +
          fld('Ambang realisasi rendah', '<select class="sel" name="ambang">' + opsi([25, 40, 50, 60, 75].map(function (x) { return [x, 'Di bawah ' + x + '%']; }), f.ambang) + '</select>') +
          '<div class="fld"><span class="lbl">&nbsp;</span><label class="cek" style="min-height:42px"><span class="switch"><input type="checkbox" name="rendah"' + (f.rendah ? ' checked' : '') + '><span></span></span>Realisasi rendah saja</label></div>' +
          '</div></div></section><div id="bDyn" style="display:grid;gap:20px"></div>';
        function fld(l, x) { return '<div class="fld"><label class="lbl">' + l + '</label>' + x + '</div>'; }
        var gambar = function () { gambarBeranda(ctx.el, M, f); };
        gambar();
        var cariD = debounce(function () { f.hal = 1; gambar(); }, 180);
        ctx.el.addEventListener('input', function (e) { if (e.target.name === 'cari') { f.cari = e.target.value; cariD(); } });
        ctx.el.addEventListener('change', function (e) {
          var n = e.target.name; if (!n || n === 'cari') return;
          if (n === 'grup') { f.grup = e.target.value; f.hal = 1; gambar(); return; }
          f[n] = e.target.type === 'checkbox' ? e.target.checked : e.target.value; f.hal = 1;
          if (n === 'kro') { f.ro = ''; f.komp = ''; } if (n === 'ro') f.komp = '';
          if (n === 'kro' || n === 'ro') return Router.tampilkan({ diam: true });
          gambar();
        });
        ctx.el.addEventListener('click', function (e) {
          var b = e.target.closest('[data-b]'); if (!b) return;
          var act = b.getAttribute('data-b');
          if (act === 'tambah') modalKegiatan(M, null);
          else if (act === 'berikut') { var nb = Math.min(12, (M.bulanData || 0) + 1); if (Sesi.bolehImpor()) location.hash = '#/import?bulan=' + nb; else modalKegiatan(M, null, nb); }
          else if (act === 'detail') modalDetail(M, f, b.getAttribute('data-k'));
          else if (act === 'reset') { HST.beranda = filterAwal(M); Router.tampilkan({ diam: true }); }
          else if (act === 'hal') { f.hal = Number(b.getAttribute('data-h')); gambar(); $('#tblMon', ctx.el).scrollIntoView({ block: 'nearest' }); }
          else if (act === 'excel') unduhExcelDash(M, f, b);
          else if (act === 'pdf') unduhRekap(b);
        });
      });
    }
  });
  function uniq(list, k, n, kd) { var o = {}, out = []; list.forEach(function (s) { if (s[k] && !o[s[k]]) { o[s[k]] = 1; out.push([s[k], lbl(s[n], s[kd || k])]); } }); return out.sort(function (a, b) { return a[0] < b[0] ? -1 : 1; }); }

  /** Penanda filter yang sedang aktif, agar jelas mengapa angka tidak mencakup semua data. */
  function chipFilter(M, f) {
    var c = [], s0;
    if (f.bidang && M.lingkup === 'Semua') c.push('Bidang: ' + f.bidang);
    if (f.kro) { s0 = M.subs.filter(function (s) { return s.kro === f.kro; })[0] || {}; c.push('KRO: ' + lbl(s0.kroN, f.kro)); }
    if (f.ro) { s0 = M.subs.filter(function (s) { return s.ro === f.ro; })[0] || {}; c.push('RO: ' + lbl(s0.roN, f.ro)); }
    if (f.komp) { s0 = M.subs.filter(function (s) { return s.ro + '.' + s.komp === f.komp; })[0] || {}; c.push('Komponen: ' + lbl(s0.kompN, f.komp.split('.').pop())); }
    if (f.cari) c.push('Cari: "' + f.cari + '"');
    if (f.rendah) c.push('Hanya realisasi rendah');
    if (!c.length) return '';
    return '<div class="note warn filter-aktif"><i class="bi bi-funnel-fill"></i><div><b>Filter aktif</b>, angka di bawah hanya untuk: ' + c.map(function (x) { return '<span class="pill">' + esc(x) + '</span>'; }).join(' ') + ' <button class="btn btn-sm" data-b="reset"><i class="bi bi-x-circle"></i>Tampilkan semua</button></div></div>';
  }
  function gambarBeranda(root, M, f) {
    var H = hitung(M, f), bd = H.bd, bl = H.bl, st = H.st;
    var terbesar = Object.keys(H.perB).map(function (k) { return H.perB[k]; }).filter(function (g) { return g.pagu || g.sd; }).sort(function (a, b) { return b.sd - a.sd; })[0];
    $('#bKpi', root).innerHTML = chipFilter(M, f) + '<section class="kpis">' +
      kpi('k1', 'Total alokasi anggaran', Fmt.rp(H.tot.pagu), 'bi-wallet2', (bd ? (M.akun.some(function (x) { return x.a; }) ? '<b>' + M.akun.length + '</b> baris akun · ' : 'Rincian akun belum ada · ') : 'Pagu dari import SAKTI · ') + '<b>' + H.subs.length + '</b> sub komponen') +
      kpi('k2', 'Realisasi bulan ' + BULAN[bl - 1], Fmt.rp(H.realBulan), 'bi-calendar-check', bl <= bd ? 'Periode ini (SAKTI' + (M.bulanSakti.indexOf(bl) < 0 ? '/historis' : '') + ')' : H.realBulan ? 'Dari data historis' : 'Belum ada data bulan ini') +
      kpi('k3', bd ? 'Total realisasi s.d. ' + BULAN[bd - 1] : 'Total realisasi (historis)', Fmt.rp(H.tot.sd), 'bi-graph-up-arrow', bd ? 'Sisa <b>' + Fmt.rp(H.tot.sisa) + '</b>' : 'Sisa tampil setelah import SAKTI') +
      kpi('k4', 'Persentase realisasi', Fmt.pct(H.persen), 'bi-pie-chart', (H.tot.pagu ? '<span class="pill ' + st.c + '">' + st.t + '</span> target ' + Fmt.pct(H.target, 0) : '<span class="pill info">Menunggu pagu SAKTI</span>')) +
      kpi('k5', 'Realisasi terbesar', terbesar ? esc(terbesar.b + ' · ' + (Sesi.boot.bidangNama[terbesar.b] || '')) : '—', 'bi-trophy', terbesar ? '<b>' + Fmt.ringkas(terbesar.sd) + '</b>' + (terbesar.pagu ? ' (' + Fmt.pct(pct(terbesar.sd, terbesar.pagu)) + ' dari pagunya)' : '') : '') + '</section>';
    function kpi(c, t, v, ic, f2) { return '<div class="kpi ' + c + '"><div class="t"><small>' + esc(t) + '</small><b class="num" title="' + esc(String(v).replace(/<[^>]+>/g, '')) + '">' + v + '</b><i class="bi ' + ic + '"></i></div><div class="f">' + f2 + '</div></div>'; }

    // grafik
    var kroAgg = {}; H.subs.forEach(function (s) { var g = kroAgg[s.kro] || (kroAgg[s.kro] = { label: lbl(s.kroN, s.kro), short: lbl(s.kroN, s.kro), value: 0, sd: 0 }); g.value += s.pagu; g.sd += s.sd; });
    var donat = Object.keys(kroAgg).sort().map(function (k) { var g = kroAgg[k]; g.sub = 'Realisasi ' + Fmt.rp(g.sd) + ' (' + Fmt.pct(pct(g.sd, g.value)) + ')'; return g; });
    var sisaRendah = H.rendah.slice(0, 8).map(function (s) { return { label: s.k.replace(/^(\w{3}\.\d{3})\.(\d{3})\./, '$1.$2.'), value: s.sisa, warna: s._p < H.amb / 2 ? '#B42318' : '#E07B24', tip: s.k + ' · ' + s.n + '\nSisa ' + Fmt.rp(s.sisa) + '\nSerapan ' + Fmt.pct(s._p) }; });
    var roAgg = {}; H.subs.forEach(function (s) { var g = roAgg[s.ro] || (roAgg[s.ro] = { label: s.ro, nama: s.roN, a: 0, b: 0 }); g.a += s.pagu; g.b += s.sd; });
    var roItems = Object.keys(roAgg).sort().map(function (k) { var g = roAgg[k]; g.tip = lbl(g.nama, g.label) + '\nAlokasi ' + Fmt.rp(g.a) + '\nRealisasi ' + Fmt.rp(g.b) + ' (' + Fmt.pct(pct(g.b, g.a)) + ')'; return g; });
    var bidangRows = Object.keys(H.perB).map(function (k) { return H.perB[k]; }).filter(function (g) { return g.n; });
    var bdgHtml = bidangRows.map(function (g) { var p = pct(g.sd, g.pagu), s2 = statusSerapan(p, H.target); return '<div class="rw"><div class="h"><span><b>' + esc(g.b) + '</b> ' + esc(Sesi.boot.bidangNama[g.b] || '') + '</span><span class="p c-' + s2.c + '">' + Fmt.pct(p) + '</span></div><div class="bar-t"><i class="bg-' + s2.c + '" style="width:' + Math.min(100, p) + '%"></i>' + (H.target ? '<em style="left:' + Math.min(100, H.target) + '%" title="Target ' + Fmt.pct(H.target, 0) + '"></em>' : '') + '</div><div class="s"><span>' + Fmt.ringkas(g.sd) + ' dari ' + Fmt.ringkas(g.pagu) + '</span><span>' + g.n + ' sub komponen</span></div></div>'; }).join('') || Charts.kosong();
    var terendah = bidangRows.filter(function (g) { return g.pagu; }).sort(function (a, b) { return pct(a.sd, a.pagu) - pct(b.sd, b.pagu); })[0];
    var sisaTerbesar = H.rendah[0];
    var ins = [];
    if (bd) ins.push('Serapan <b>' + Fmt.pct(H.persen) + '</b> ' + (H.persen >= H.target ? 'sudah memenuhi' : 'masih di bawah') + ' target internal <b>' + Fmt.pct(H.target, 0) + '</b> s.d. ' + BULAN[bd - 1] + ' (' + st.t.toLowerCase() + ').');
    if (terendah && bidangRows.length > 1) ins.push('Serapan terendah ada di <b>' + esc(terendah.b) + '</b> (' + Fmt.pct(pct(terendah.sd, terendah.pagu)) + ').');
    if (sisaTerbesar) ins.push('Sisa terbesar di bawah ambang: <b>' + esc(sisaTerbesar.k) + '</b> ' + esc(sisaTerbesar.n) + ' (' + Fmt.ringkas(sisaTerbesar.sisa) + ').');
    if (bd) ins.push('Untuk mencapai 100%, rata-rata realisasi yang dibutuhkan <b>' + Fmt.ringkas(H.butuh) + '</b> per bulan selama ' + (bd >= 12 ? 'sisa tahun' : (12 - bd) + ' bulan tersisa') + '.');
    if (H.dev != null) ins.push('Deviasi realisasi terhadap RPD ' + BULAN[bd - 1] + ': <b>' + Fmt.pct(H.dev) + '</b>.');
    var notif = H.rendah.slice(0, 8).map(function (s) { var merah = s._p < H.amb / 2; return '<div class="nt ' + (merah ? 'red' : 'amb') + '"><b><i class="bi bi-exclamation-triangle"></i>' + esc(s.k) + ' · ' + esc(s.n) + '</b><p>' + esc(s.b || 'Belum dipetakan') + ' · capaian ' + Fmt.pct(s._p) + ' · sisa ' + Fmt.rp(s.sisa) + '</p><p class="muted">Perlu akselerasi: identifikasi hambatan, jadwal kegiatan, dan rencana penarikan dana.</p></div>'; }).join('') || '<div class="kosong" style="padding:20px"><i class="bi bi-emoji-smile"></i>Tidak ada sub komponen di bawah ambang ' + H.amb + '%.</div>';
    var spjBid = bidangRows.map(function (g) { return '<div style="display:flex;justify-content:space-between;font-size:12px"><span>' + esc(g.b) + '</span><b class="num">' + g.nDok + '/' + g.nReal + '</b></div><div class="mini-bar"><i style="width:' + pct(g.nDok, g.nReal) + '%"></i></div>'; }).join('');
    var chipsJenis = JENIS.map(function (j) { return '<span>' + esc(j[1]) + ': ' + (M.dokJenis[j[0]] || 0) + '</span>'; }).join('');
    var grup = f.grup, rows = kelompokkan(H, grup), per = 10, nHal = Math.max(1, Math.ceil(rows.length / per)); if (f.hal > nHal) f.hal = nHal;
    var hal = rows.slice((f.hal - 1) * per, f.hal * per);
    var labelGrup = { bidang: 'Bidang', kro: 'KRO', ro: 'RO', sub: 'Sub komponen' }[grup];
    var tbody = hal.map(function (r, i) { var s2 = statusSerapan(r.p, H.target); return '<tr><td>' + ((f.hal - 1) * per + i + 1) + '</td><td>' + (grup === 'bidang' ? '<b>' + esc(r.k) + '</b><small>' + esc(r.nama || '') + ' · ' + r.n + ' sub komponen</small>' : '<b>' + esc(lbl(r.nama, r.k)) + '</b>' + (grup !== 'sub' ? '<small>' + r.n + ' sub komponen</small>' : '')) + '</td><td class="r">' + Fmt.rp(r.pagu) + '</td><td class="r real">' + Fmt.rp(r.sd) + '</td><td class="r">' + Fmt.rp(r.sisa) + '</td><td class="r"><b>' + Fmt.pct(r.p) + '</b></td><td><span class="pill ' + s2.c + '">' + s2.t + '</span></td><td class="r"><button class="btn btn-sm btn-t" data-b="detail" data-k="' + esc(grup + '|' + r.k) + '"><i class="bi bi-eye"></i>Detail</button></td></tr>'; }).join('');
    var stT = statusSerapan(H.persen, H.target);
    $('#bDyn', root).innerHTML =
      '<div class="g3">' +
      panel('bi-graph-up', 'Tren Realisasi Bulanan', '<p class="desc">Realisasi per bulan sesuai filter; garis putus-putus = RPD.</p>' + Charts.tren({ real: H.real.slice(0, bd), rpd: H.rpd, n: 12, ta: M.ta, sorot: bl })) +
      panel('bi-pie-chart', 'Komposisi Pagu per KRO', '<p class="desc">Arahkan kursor atau sentuh untuk melihat realisasi.</p>' + Charts.donat(donat, [String(donat.length), 'Data KRO'])) +
      panel('bi-bar-chart-steps', 'Sisa Anggaran Sub Komponen Rendah', '<p class="desc">Prioritas percepatan, diurutkan dari sisa terbesar.</p>' + Charts.hbar(sisaRendah, { kosong: 'Tidak ada sub komponen di bawah ambang.', aria: 'Sisa anggaran sub komponen rendah' })) +
      '</div><div class="g3">' +
      panel('bi-bar-chart', 'Alokasi vs Realisasi per RO', Charts.kelompok(roItems)) +
      panel('bi-bar-chart-line', 'Serapan Anggaran per Bidang', '<div class="bdg">' + bdgHtml + '</div><p class="hint" style="text-align:center;margin:14px 0 0">— garis = target internal ' + Fmt.pct(H.target, 0) + (bd ? ' s.d. ' + BULAN[bd - 1] : '') + '</p>') +
      panel('bi-stars', 'Insight Otomatis', '<div class="prog-box"><div class="h"><span>Progres realisasi</span><span class="c-' + st.c + '">' + Fmt.pct(H.persen) + '</span></div><div class="bar-t"><i class="bg-' + st.c + '" style="width:' + Math.min(100, H.persen) + '%"></i>' + (H.target ? '<em style="left:' + Math.min(100, H.target) + '%"></em>' : '') + '</div><div class="tri"><div>Alokasi<b>' + Fmt.ringkas(H.tot.pagu) + '</b></div><div>Realisasi<b>' + Fmt.ringkas(H.tot.sd) + '</b></div><div>Sisa<b>' + Fmt.ringkas(H.tot.sisa) + '</b></div></div></div><ul class="ins">' + ins.map(function (x) { return '<li>' + x + '</li>'; }).join('') + '</ul>') +
      '</div><div class="g3">' +
      panel('bi-bell', 'Notifikasi / Peringatan', '<p class="desc">Sub komponen dengan realisasi di bawah ambang ' + H.amb + '%.</p><div class="notifs">' + notif + '</div>') +
      panel('bi-folder-check', 'Kelengkapan Dokumen SPJ', '<p class="desc">Sub komponen yang sudah ada realisasinya dan sudah memiliki dokumen.</p><div style="display:flex;align-items:baseline;gap:10px;margin-bottom:12px"><span class="big-pct">' + Fmt.pct(pct(H.nDok, H.nReal), 1) + '</span><span class="muted">' + H.nDok + ' dari ' + H.nReal + ' sub komponen</span></div>' + spjBid + '<div class="chips">' + chipsJenis + '</div>') +
      panel('bi-clipboard-data', 'Rekap Kinerja Anggaran', '<div class="kv"><div><span>Total RO</span><b>' + H.nRo + '</b></div><div><span>Total sub komponen</span><b>' + H.subs.length + '</b></div><div><span>Sub komponen realisasi rendah</span><b class="c-bad">' + H.rendah.length + '</b></div><div><span>Total alokasi</span><b>' + Fmt.rp(H.tot.pagu) + '</b></div><div><span>Total realisasi</span><b class="real" style="color:var(--teal)">' + Fmt.rp(H.tot.sd) + '</b></div><div><span>Persentase</span><b>' + Fmt.pct(H.persen) + '</b></div><div><span>Kegiatan belum SP2D</span><b>' + H.kegN + ' (' + Fmt.ringkas(H.kegV) + ')</b></div><div><span>Deviasi RPD ' + (bd ? BLN3[bd - 1] : '') + '</span><b>' + (H.dev == null ? '<span class="muted">RPD belum diisi</span>' : Fmt.pct(H.dev)) + '</b></div><div><span>Status</span><b><span class="pill ' + st.c + '">' + st.t + '</span></b></div></div>') +
      '</div>' +
      '<section class="card panel" id="tblMon"><div class="panel-h"><h3><i class="bi bi-table"></i>Daftar Monitoring Realisasi Anggaran</h3><span class="sp"></span><div class="toolbar"><select class="sel" name="grup" style="min-height:34px;width:auto;font-size:12.5px" aria-label="Kelompokkan">' + opsi([['bidang', 'Per bidang'], ['kro', 'Per KRO'], ['ro', 'Per RO'], ['sub', 'Per sub komponen']], grup) + '</select><button class="btn btn-sm btn-g" data-b="detail" data-k="semua|"><i class="bi bi-diagram-3"></i>Rincian lengkap</button><button class="btn btn-sm" data-b="excel"><i class="bi bi-file-earmark-spreadsheet"></i>Unduh Excel</button>' + (Sesi.me.role !== R_OP ? '<button class="btn btn-sm" data-b="pdf"><i class="bi bi-file-earmark-pdf"></i>Rekap PDF</button>' : '') + '</div></div>' +
      '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>No</th><th>' + labelGrup + '</th><th class="r">Pagu anggaran</th><th class="r">Realisasi</th><th class="r">Sisa anggaran</th><th class="r">Serapan</th><th>Status</th><th class="r">Detail</th></tr></thead><tbody>' + (tbody || '<tr><td colspan="8"><div class="kosong"><i class="bi bi-search"></i><b>Tidak ada data</b>Ubah filter untuk menampilkan data.</div></td></tr>') + '</tbody>' +
      '<tfoot><tr><td colspan="2">TOTAL</td><td class="r">' + Fmt.rp(H.tot.pagu) + '</td><td class="r">' + Fmt.rp(H.tot.sd) + '</td><td class="r">' + Fmt.rp(H.tot.sisa) + '</td><td class="r">' + Fmt.pct(H.persen) + '</td><td colspan="2">' + stT.t + '</td></tr></tfoot></table></div>' +
      '<div class="pager"><span>Menampilkan ' + hal.length + ' dari ' + rows.length + ' ' + labelGrup.toLowerCase() + ' · Halaman ' + f.hal + '/' + nHal + '</span><span class="pg"><button class="btn btn-sm btn-ic" data-b="hal" data-h="' + Math.max(1, f.hal - 1) + '"' + (f.hal <= 1 ? ' disabled' : '') + ' aria-label="Sebelumnya"><i class="bi bi-chevron-left"></i></button><button class="btn btn-sm btn-ic" data-b="hal" data-h="' + Math.min(nHal, f.hal + 1) + '"' + (f.hal >= nHal ? ' disabled' : '') + ' aria-label="Berikutnya"><i class="bi bi-chevron-right"></i></button></span></div></section>' +
      '<section class="card ribbon">' + rib('#0B2E59', 'bi-bullseye', 'Target s.d. ' + (bd ? BLN3[bd - 1] : '-'), Fmt.pct(H.target, 0)) + rib('#0E8C87', 'bi-graph-up-arrow', 'Capaian serapan', Fmt.pct(H.persen)) + rib('#6B4FBB', 'bi-wallet', 'Sisa anggaran', Fmt.ringkas(H.tot.sisa)) + rib('#E07B24', 'bi-calendar-event', 'Kebutuhan per bulan', Fmt.ringkas(H.butuh)) + rib('#1F5FAD', 'bi-folder2', 'Dokumen SPJ', H.dokTotal + ' file') + '</section>';
    function panel(ic, t, body) { return '<section class="card panel"><div class="panel-h"><h3><i class="bi ' + ic + '"></i>' + t + '</h3></div><div class="panel-b">' + body + '</div></section>'; }
    function rib(c, ic, t, v) { return '<div><span class="ic" style="background:' + c + '"><i class="bi ' + ic + '"></i></span><span><small>' + t + '</small><b>' + v + '</b></span></div>'; }
  }

  /* Rincian bertingkat: KRO › RO › Komponen › Sub komponen › Akun › Rincian (SAKTI) + catatan kegiatan operator.
     Rincian diambil dari 'dash.detil' (1 panggilan, di-cache & di-prefetch); buka/tutup baris tanpa ke server. */
  function modalDetail(M, f, kunci) {
    var p = kunci.split('|'), grup = p[0], k = p.slice(1).join('|'), H = hitung(M, f);
    var subs = grup === 'semua' ? H.subs.slice() : H.subs.filter(function (s) { return (grup === 'kro' ? s.kro : grup === 'ro' ? s.ro : grup === 'sub' ? s.k : (s.b || 'Belum dipetakan')) === k; });
    var tot = { pagu: 0, sd: 0, sisa: 0 }; subs.forEach(function (s) { tot.pagu += s.pagu; tot.sd += s.sd; tot.sisa += s.sisa; });
    var ps = pct(tot.sd, tot.pagu), st = statusSerapan(ps, H.target);
    var judul = grup === 'semua' ? 'Semua data sesuai filter' : grup === 'bidang' ? k + (Sesi.boot.bidangNama[k] ? ' (' + Sesi.boot.bidangNama[k] + ')' : '') : (function () { var s0 = subs[0] || {}; return lbl(grup === 'kro' ? s0.kroN : grup === 'ro' ? s0.roN : s0.n, k); })();
    var m = Modal.buka({ judul: 'Rincian Anggaran — ' + judul, sub: 'KRO › RO › Komponen › Sub komponen › Akun › Rincian · Data SAKTI s.d. ' + (M.bulanData ? BULAN[M.bulanData - 1] + ' ' + M.ta : '-'), lebar: 1180,
      isi: '<div class="drill-kpi"><div><small>Total pagu</small><b>' + Fmt.rp(tot.pagu) + '</b></div><div><small>Total realisasi</small><b style="color:var(--teal)">' + Fmt.rp(tot.sd) + '</b></div><div><small>Sisa anggaran</small><b>' + Fmt.rp(tot.sisa) + '</b></div><div><small>Serapan</small><b>' + Fmt.pct(ps) + '</b> <span class="pill ' + st.c + '">' + st.t + '</span></div></div>' +
        '<div class="pohon-bar"><button class="btn btn-sm" data-pn="buka"><i class="bi bi-arrows-expand"></i>Buka sampai akun</button><button class="btn btn-sm" data-pn="tutup"><i class="bi bi-arrows-collapse"></i>Tutup semua</button><span class="muted" id="pnInfo"></span></div>' +
        '<div class="card tbl-wrap" style="box-shadow:none"><table class="tbl pohon"><thead><tr><th>Uraian (kode)</th><th class="r">Pagu</th><th class="r">Realisasi</th><th class="r">Sisa</th><th class="r">Serapan</th><th class="r">SPJ</th></tr></thead><tbody id="pnBody"><tr><td colspan="6"><div class="kosong"><i class="bi bi-hourglass-split"></i>Memuat rincian…</div></td></tr></tbody></table></div>',
      kaki: '<span class="sp">Klik baris bertanda ▸ untuk membuka tingkat di bawahnya.</span><button class="btn" id="dtXls"><i class="bi bi-download"></i>Unduh Excel</button><button class="btn btn-p" data-tutup>Tutup</button>' });
    $$('[data-tutup]', m.el).forEach(function (b) { b.onclick = m.tutup; });
    var pp = function (x, pagu) { if (!pagu) return '<span class="muted">—</span>'; var s2 = statusSerapan(x, H.target); return '<span class="pill ' + s2.c + '">' + Fmt.pct(x) + '</span>'; };
    var pohon = null;

    function susun(D) {
      // indeks rincian & kegiatan per sub_key|akun
      var dt = {}, kg = {};
      (D && D.d || []).forEach(function (r) { (dt[r[0] + '|' + r[1]] = dt[r[0] + '|' + r[1]] || []).push(r); });
      (D && D.keg || []).forEach(function (r) { (kg[r[0] + '|' + (r[1] || '')] = kg[r[0] + '|' + (r[1] || '')] || []).push(r); });
      var akar = { anak: {}, urut: [] };
      function simpul(induk, id, nama, kode, tingkat) {
        var n = induk.anak[id]; if (!n) { n = induk.anak[id] = { id: id, nama: nama, kode: kode, t: tingkat, pagu: 0, sd: 0, sisa: 0, spj: 0, anak: {}, urut: [] }; induk.urut.push(n); }
        return n;
      }
      subs.forEach(function (s) {
        var n1 = simpul(akar, s.kro, s.kroN, s.kro, 'kro'), n2 = simpul(n1, s.ro, s.roN, s.ro, 'ro'), n3 = simpul(n2, s.ro + '.' + s.komp, s.kompN, s.komp, 'komp'), n4 = simpul(n3, s.k, s.n, s.sub || s.k, 'sub');
        n4.sub = s; n4.spj = M.dok[s.k] || 0;
        [n1, n2, n3, n4].forEach(function (n) { n.pagu += s.pagu; n.sd += s.sd; n.sisa += s.sisa; });
        [n1, n2, n3].forEach(function (n) { n.spj += M.dok[s.k] || 0; });
        (s._akun || M._akunBy[s.k] || []).forEach(function (a) {
          var n5 = simpul(n4, s.k + '.' + a.a, a.n, a.a, 'akun'); n5.pagu = a.pagu; n5.sd = a.sd; n5.sisa = a.sisa;
          (dt[s.k + '|' + a.a] || []).forEach(function (r) { var n6 = simpul(n5, s.k + '.' + a.a + '.' + r[2], r[3], r[2], 'detil'); n6.pagu = r[4]; n6.sd = r[5]; n6.sisa = r[6]; });
          n5.keg = kg[s.k + '|' + a.a] || [];
        });
        n4.keg = kg[s.k + '|'] || [];   // catatan tanpa akun
      });
      return akar;
    }
    var TK = { kro: 'KRO', ro: 'RO', komp: 'Komponen', sub: 'Sub komponen', akun: 'Akun', detil: 'Rincian' };
    function baris(n, induk, lv) {
      var punya = n.urut.length || (n.keg && n.keg.length);
      var spj = n.t === 'sub' ? (n.spj ? '<span class="pill info">' + n.spj + ' file</span>' : n.sd > 0 ? '<span class="pill warn">Belum</span>' : '—') : (n.t === 'kro' || n.t === 'ro' || n.t === 'komp') && n.spj ? n.spj : '';
      var h = '<tr class="pn t-' + n.t + (lv > 0 ? ' hidden' : '') + '" data-id="' + esc(n.id) + '" data-p="' + esc(induk) + '"' + (punya ? ' tabindex="0" aria-expanded="false"' : '') + '>' +
        '<td style="--lv:' + lv + '">' + (punya ? '<span class="chev"><i class="bi bi-chevron-right"></i></span>' : '<span class="chev nol"></span>') + '<span class="tk">' + TK[n.t] + '</span>' + esc(lbl(n.nama, n.kode)) + '</td>' +
        '<td class="r">' + Fmt.rp(n.pagu) + '</td><td class="r real">' + Fmt.rp(n.sd) + '</td><td class="r">' + Fmt.rp(n.sisa) + '</td><td class="r">' + pp(pct(n.sd, n.pagu), n.pagu) + '</td><td class="r">' + spj + '</td></tr>';
      n.urut.forEach(function (c) { h += baris(c, n.id, lv + 1); });
      (n.keg || []).forEach(function (r, i) {
        var lunas = r[4] === 'Sudah SP2D', tolak = r[5] === 'Ditolak';
        h += '<tr class="pn t-keg hidden" data-id="' + esc(n.id + '#k' + i) + '" data-p="' + esc(n.id) + '"><td style="--lv:' + (lv + 1) + '"><span class="chev nol"></span><span class="tk keg"><i class="bi bi-journal-text"></i>Kegiatan</span>' + esc(r[2]) +
          '<small>' + esc(BULAN[(r[6] || 1) - 1] || '') + (r[7] ? ' · ' + esc(r[7]) : '') + ' · <span class="pill ' + (tolak ? 'bad' : lunas ? 'ok' : 'warn') + '">' + esc(tolak ? 'Ditolak' : r[4] || 'Belum SP2D') + '</span></small></td>' +
          '<td class="r" colspan="3"><span class="muted">Nilai kegiatan</span> <b>' + Fmt.rp(r[3]) + '</b></td><td></td><td></td></tr>';
      });
      return h;
    }
    function gambar(D) {
      pohon = susun(D);
      var h = pohon.urut.map(function (n) { return baris(n, '', 0); }).join('');
      $('#pnBody', m.el).innerHTML = h || '<tr><td colspan="6"><div class="kosong"><i class="bi bi-search"></i><b>Tidak ada data</b></div></td></tr>';
      var nDet = D && D.d ? D.d.filter(function (r) { return subs.some(function (s) { return s.k === r[0]; }); }).length : 0;
      $('#pnInfo', m.el).textContent = !M.bulanData ? 'Data SAKTI belum diimport, rincian akun belum tersedia.' : nDet ? nDet + ' baris rincian' : 'Rincian (detil) belum ada. Import ulang laporan GLP039 untuk menampilkannya.';
      // buka otomatis sampai sub komponen
      $$('tr.pn', m.el).forEach(function (tr) { if (/t-(kro|ro|komp)/.test(tr.className)) setBuka(tr, true); });
    }
    function setBuka(tr, buka) {
      var id = tr.getAttribute('data-id'); if (!tr.hasAttribute('aria-expanded')) return;
      tr.classList.toggle('buka', buka); tr.setAttribute('aria-expanded', buka);
      $$('tr.pn', m.el).forEach(function (x) {
        if (x.getAttribute('data-p') === id) { x.classList.toggle('hidden', !buka); if (!buka) tutupBawah(x); }
      });
    }
    function tutupBawah(tr) { if (tr.classList.contains('buka')) setBuka(tr, false); }
    function togg(tr) { if (tr && tr.hasAttribute('aria-expanded')) setBuka(tr, !tr.classList.contains('buka')); }
    m.b.addEventListener('click', function (e) {
      var b = e.target.closest('button[data-pn]');
      if (b) {
        var buka = b.getAttribute('data-pn') === 'buka';
        if (!buka) { $$('tr.pn', m.el).forEach(function (tr) { if (tr.classList.contains('t-kro')) setBuka(tr, false); }); return; }
        $$('tr.pn', m.el).forEach(function (tr) { if (/t-(kro|ro|komp|sub)\b/.test(tr.className)) setBuka(tr, true); });
        return;
      }
      togg(e.target.closest('tr.pn'));
    });
    m.b.addEventListener('keydown', function (e) { var tr = e.target.closest('tr.pn'); if (tr && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); togg(tr); } });
    var detil = null;
    Q('dash.detil', {}).then(function (D) { detil = D; gambar(D); }, function () { gambar(null); $('#pnInfo', m.el).textContent = 'Rincian gagal dimuat; menampilkan sampai tingkat akun.'; });
    $('#dtXls', m.el).onclick = function () {
      var b = this; if (!pohon) return; tombolSibuk(b, true, 'Menyiapkan');
      xlsx().then(function (X) {
        var aoa = [['Tingkat', 'Kode', 'Uraian', 'Pagu', 'Realisasi', 'Sisa', 'Serapan (%)', 'Kode lengkap']];
        (function jalan(list) { list.forEach(function (n) { aoa.push([TK[n.t], n.kode, n.nama || '', n.pagu, n.sd, n.sisa, n.pagu ? +pct(n.sd, n.pagu).toFixed(2) : '', n.id]); (n.keg || []).forEach(function (r) { aoa.push(['Kegiatan', '', r[2], '', '', '', '', r[4] + ' · nilai ' + r[3]]); }); jalan(n.urut); }); })(pohon.urut);
        var wb = X.utils.book_new(), ws = X.utils.aoa_to_sheet(aoa); ws['!cols'] = [{ wch: 13 }, { wch: 12 }, { wch: 60 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 11 }, { wch: 30 }];
        X.utils.book_append_sheet(wb, ws, 'Rincian'); X.writeFile(wb, 'Rincian_' + (grup === 'semua' ? 'Semua' : k.replace(/[^\w.-]+/g, '_')) + '_TA' + M.ta + '.xlsx');
      }).catch(function (er) { toast(er.message, 'err'); }).then(function () { tombolSibuk(b, false); });
    };
  }

  function unduhExcelDash(M, f, btn) {
    tombolSibuk(btn, true, 'Menyiapkan');
    xlsx().then(function (X) {
      var H = hitung(M, f), wb = X.utils.book_new();
      var a1 = [['Kelompok', 'Uraian', 'Pagu', 'Realisasi s.d.', 'Sisa', 'Serapan (%)', 'Status']];
      kelompokkan(H, f.grup).forEach(function (r) { a1.push([r.k, r.nama, r.pagu, r.sd, r.sisa, +r.p.toFixed(2), statusSerapan(r.p, H.target).t]); });
      a1.push(['TOTAL', '', H.tot.pagu, H.tot.sd, H.tot.sisa, +H.persen.toFixed(2), H.st.t]);
      var a2 = [['Sub key', 'Uraian', 'Bidang', 'KRO', 'RO', 'Komponen', 'Pagu', 'Realisasi s.d.', 'Realisasi periode ini', 'Sisa', 'Serapan (%)', 'Dokumen SPJ'].concat(BLN3.map(function (b) { return 'Real ' + b; })).concat(BLN3.map(function (b) { return 'RPD ' + b; }))];
      H.subs.forEach(function (s) { a2.push([s.k, s.n, s.b, s.kro, s.ro, s.komp, s.pagu, s.sd, s.ini, s.sisa, +s._p.toFixed(2), M.dok[s.k] || 0].concat(M.seri[s.k] || BLN3.map(function () { return 0; })).concat(M.rpd[s.k] || BLN3.map(function () { return 0; }))); });
      var a3 = [['Sub key', 'Akun', 'Uraian akun', 'Pagu', 'Realisasi s.d.', 'Periode ini', 'Sisa']];
      H.subs.forEach(function (s) { (s._akun || M._akunBy[s.k] || []).forEach(function (a) { a3.push([s.k, a.a, a.n, a.pagu, a.sd, a.ini, a.sisa]); }); });
      [[a1, 'Rekap'], [a2, 'Sub komponen'], [a3, 'Akun']].forEach(function (x) { var ws = X.utils.aoa_to_sheet(x[0]); ws['!cols'] = x[0][0].map(function (h, i) { return { wch: i === 1 || (x[1] === 'Akun' && i === 2) ? 46 : 16 }; }); X.utils.book_append_sheet(wb, ws, x[1]); });
      X.writeFile(wb, 'Monitoring_Realisasi_TA' + M.ta + '_' + (M.bulanData ? BLN3[M.bulanData - 1] : '') + '.xlsx');
      toast('Berkas Excel diunduh.');
    }).catch(function (er) { toast(er.message, 'err'); }).then(function () { tombolSibuk(btn, false); });
  }
  function unduhRekap(btn) {
    tombolSibuk(btn, true, 'Menyusun PDF');
    API.panggil('lap.rekap', {}).then(function (r) {
      var blob = b64keBlob(r.data, r.mime);
      if (/html/.test(r.mime)) { var w = window.open(URL.createObjectURL(blob), '_blank'); if (!w) unduhBlob(blob, r.nama.replace(/\.pdf$/, '.html')); toast('Mode demo: rekap dibuka sebagai halaman siap cetak.', 'info'); }
      else { unduhBlob(blob, r.nama); toast('Rekap PDF diunduh' + (r.url ? ' dan disimpan di folder Laporan Bulanan.' : '.')); }
    }).catch(function (er) { toast(er.message, 'err'); }).then(function () { tombolSibuk(btn, false); });
  }

  // ============================ HALAMAN: CATATAN KEGIATAN ============================
  var STV = { 'Diajukan': 'info', 'Terverifikasi': 'ok', 'Ditolak': 'bad' };
  Router.daftar('kegiatan', {
    judul: ['Catatan Kegiatan', 'Pencatatan realisasi sementara tingkat unit kerja'], kerangka: 'tabel',
    muat: function () { return [['keg.list', {}], ['dash.data', {}]]; },
    render: function (ctx) {
      return Promise.all([Q('keg.list', {}), Q('dash.data', {})]).then(function (h) {
        if (ctx.basi()) return;
        var list = h[0], M = siapkanModel(h[1]), f = HST.kegiatan || (HST.kegiatan = { bulan: '', status: '', cari: '' }), sa = Sesi.adalah(R_SA), pim = Sesi.bacaSaja();
        var bulanOps = [['', 'Semua bulan']]; for (var i = 1; i <= 12; i++) bulanOps.push([i, BULAN[i - 1] + ' ' + M.ta]);
        ctx.el.innerHTML = '<section class="card pagehd"><div><h2>Catatan Kegiatan Unit</h2><p>Pencatatan realisasi sementara tingkat unit kerja. Catatan ini bersifat internal dan <b>tidak dijumlahkan</b> ke angka serapan resmi SAKTI.</p></div><span class="sp"></span><span class="pill dot" id="kgN"></span></section>' +
          '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-funnel"></i>Filter Catatan Kegiatan</h3></div><div class="panel-b"><div class="filt" style="align-items:end">' +
          '<div class="fld"><label class="lbl">Bulan</label><select class="sel" name="bulan">' + opsi(bulanOps, f.bulan) + '</select></div>' +
          '<div class="fld"><label class="lbl">Status verifikasi</label><select class="sel" name="status">' + opsi([['', 'Semua status'], 'Diajukan', 'Terverifikasi', 'Ditolak'], f.status) + '</select></div>' +
          '<div class="fld"><label class="lbl">Pencarian</label><div class="ico-inp"><i class="bi bi-search"></i><input class="inp" type="search" name="cari" value="' + esc(f.cari) + '" placeholder="Uraian, kode, atau no. SP2D"></div></div>' +
          '<div class="fld">' + (!pim ? '<button class="btn btn-g" data-b="tambah" style="min-height:42px"><i class="bi bi-plus-circle"></i>Tambah Data</button>' : '') + '</div>' +
          '</div></div></section><section class="card panel"><div class="panel-h"><h3><i class="bi bi-table"></i>Daftar Catatan Kegiatan Unit</h3><span class="sp"></span><span class="meta" id="kgMeta"></span></div><div id="kgTbl"></div></section>';
        var gambar = function () {
          var q = f.cari.toLowerCase(), rows = list.filter(function (r) { return (!f.bulan || Number(r.bulan) === Number(f.bulan)) && (!f.status || r.status_verifikasi === f.status) && (!q || (r.uraian + ' ' + r.sub_key + ' ' + r.no_sp2d + ' ' + r.akun).toLowerCase().indexOf(q) >= 0); });
          var tot = rows.reduce(function (a, r) { return a + Number(r.nilai || 0); }, 0);
          $('#kgN', ctx.el).textContent = list.length + ' data';
          $('#kgMeta', ctx.el).textContent = 'Menampilkan ' + rows.length + ' dari ' + list.length + ' catatan';
          $('#kgTbl', ctx.el).innerHTML = '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Bulan</th><th>Sub komponen</th><th>Uraian</th><th class="r">Nilai</th><th>Status bayar</th><th>Verifikasi</th><th>Input oleh</th><th class="r">Aksi</th></tr></thead><tbody>' +
            (rows.map(function (r) {
              var s = M._subBy[r.sub_key], milik = r.input_by === Sesi.me.email, bisaUbah = sa || (milik && r.status_verifikasi !== 'Terverifikasi');
              return '<tr><td>' + BULAN[r.bulan - 1] + '</td><td><b>' + esc(r.sub_key) + '</b><small>' + esc(r.bidang) + (s ? ' · ' + esc(s.n) : '') + '</small>' + (r.akun ? '<small>Akun ' + esc(r.akun) + '</small>' : '') + '</td><td style="min-width:220px">' + esc(r.uraian) + '</td><td class="r"><b>' + Fmt.rp(r.nilai) + '</b></td><td><span class="pill ' + (r.status_bayar === 'Sudah SP2D' ? 'ok' : 'warn') + '">' + esc(r.status_bayar) + '</span>' + (r.no_sp2d ? '<small>' + esc(r.no_sp2d) + '</small>' : '') + '</td><td><span class="pill ' + STV[r.status_verifikasi] + '">' + esc(r.status_verifikasi) + '</span>' + (r.catatan ? '<small title="' + esc(r.catatan) + '">' + esc(r.catatan.slice(0, 60)) + '</small>' : '') + '</td><td>' + esc(r.input_by) + '<small>' + tglId(r.created_at) + '</small></td><td><div class="aksi">' +
                (sa && r.status_verifikasi !== 'Terverifikasi' ? '<button class="btn btn-sm btn-t btn-ic" data-b="ok" data-id="' + r.id + '" title="Verifikasi" aria-label="Verifikasi"><i class="bi bi-check-lg"></i></button>' : '') +
                (sa && r.status_verifikasi !== 'Ditolak' ? '<button class="btn btn-sm btn-d btn-ic" data-b="tolak" data-id="' + r.id + '" title="Tolak" aria-label="Tolak"><i class="bi bi-x-lg"></i></button>' : '') +
                (bisaUbah ? '<button class="btn btn-sm btn-ic" data-b="ubah" data-id="' + r.id + '" title="Ubah" aria-label="Ubah"><i class="bi bi-pencil"></i></button><button class="btn btn-sm btn-ic btn-d" data-b="hapus" data-id="' + r.id + '" title="Hapus" aria-label="Hapus"><i class="bi bi-trash"></i></button>' : '') +
                '</div></td></tr>';
            }).join('') || '<tr><td colspan="8"><div class="kosong"><i class="bi bi-journal-x"></i><b>Belum ada catatan</b>' + (pim ? '' : 'Klik Tambah Data untuk mencatat kegiatan yang sudah dilaksanakan.') + '</div></td></tr>') +
            '</tbody><tfoot><tr><td colspan="3">TOTAL CATATAN DITAMPILKAN</td><td class="r">' + Fmt.rp(tot) + '</td><td colspan="4">Tidak dijumlahkan ke serapan resmi</td></tr></tfoot></table></div>';
        };
        gambar();
        var cariD = debounce(gambar, 160);
        ctx.el.addEventListener('input', function (e) { if (e.target.name === 'cari') { f.cari = e.target.value; cariD(); } });
        ctx.el.addEventListener('change', function (e) { if (e.target.name && e.target.name !== 'cari') { f[e.target.name] = e.target.value; gambar(); } });
        ctx.el.addEventListener('click', function (e) {
          var b = e.target.closest('[data-b]'); if (!b) return;
          var act = b.getAttribute('data-b'), id = b.getAttribute('data-id'), r = list.filter(function (x) { return x.id === id; })[0];
          if (act === 'tambah') modalKegiatan(M, null);
          else if (act === 'ubah') modalKegiatan(M, r);
          else if (act === 'hapus') Modal.konfirmasi('Hapus catatan', 'Hapus catatan <b>' + esc(r.uraian) + '</b> (' + Fmt.rp(r.nilai) + ')?', 'Hapus', true).then(function (ya) { if (!ya) return; T('keg.hapus', { id: id }, { sesudah: [['keg.list', {}]] }).then(function () { toast('Catatan dihapus.'); Router.muatUlang(); }, function (er) { toast(er.message, 'err'); }); });
          else if (act === 'ok') { tombolSibuk(b, true, ''); T('keg.verif', { id: id, status: 'Terverifikasi' }, { sesudah: [['keg.list', {}]] }).then(function () { toast('Catatan terverifikasi.'); Router.muatUlang(); }, function (er) { tombolSibuk(b, false); toast(er.message, 'err'); }); }
          else if (act === 'tolak') modalTolak(r);
        });
      });
    }
  });
  function modalTolak(r) {
    var m = Modal.buka({ judul: 'Tolak catatan kegiatan', ikon: 'bi-x-octagon', lebar: 520, isi: '<form id="fTolak"><p class="muted" style="margin-top:0">' + esc(r.uraian) + ' · ' + Fmt.rp(r.nilai) + '</p><div class="fld"><label class="lbl" for="tlCat">Catatan penolakan (wajib)</label><textarea class="inp" id="tlCat" name="catatan" rows="3" placeholder="Jelaskan yang perlu diperbaiki operator"></textarea></div></form>', kaki: '<button class="btn" data-tutup>Batal</button><button class="btn btn-d" id="tlOk"><i class="bi bi-x-lg"></i>Tolak</button>' });
    $('#tlOk', m.el).onclick = function () { var b = this, form = $('#fTolak', m.el); tombolSibuk(b, true, 'Menyimpan'); T('keg.verif', { id: r.id, status: 'Ditolak', catatan: $('#tlCat', m.el).value }, { sesudah: [['keg.list', {}]] }).then(function () { m.tutup(); toast('Catatan ditolak dan dikembalikan ke operator.', 'warn'); Router.muatUlang(); }, function (er) { tombolSibuk(b, false); tampilSalah(form, er); }); };
  }
  function opsiSub(M, val) {
    var grup = {}; M.subs.forEach(function (s) { if (!s.b) return; (grup[s.b] = grup[s.b] || []).push(s); });
    return '<option value="">Pilih sub komponen…</option>' + Object.keys(grup).sort().map(function (b) { return '<optgroup label="' + esc(b + ' — ' + (Sesi.boot.bidangNama[b] || '')) + '">' + grup[b].map(function (s) { return '<option value="' + esc(s.k) + '"' + (s.k === val ? ' selected' : '') + '>' + esc(lbl(s.n, s.k)) + '</option>'; }).join('') + '</optgroup>'; }).join('');
  }
  function modalKegiatan(M, r, bulanAwal) {
    siapkanModel(M); r = r || {};
    var bln = r.bulan || bulanAwal || M.bulanData || (new Date().getMonth() + 1), ops = []; for (var i = 1; i <= 12; i++) ops.push([i, BULAN[i - 1]]);
    var m = Modal.buka({ judul: r.id ? 'Ubah Data Kegiatan' : 'Tambah Data Kegiatan', ikon: 'bi-journal-plus', lebar: 760,
      isi: (r.status_verifikasi === 'Ditolak' ? '<div class="note bad" style="margin-bottom:14px"><i class="bi bi-x-octagon"></i><div><b>Ditolak:</b> ' + esc(r.catatan) + '<br>Perbaiki lalu simpan untuk mengajukan ulang.</div></div>' : '') +
        '<form id="fKeg" novalidate><div class="g2f">' +
        '<div class="fld"><label class="lbl" for="kgBl">Bulan</label><select class="sel" id="kgBl" name="bulan">' + opsi(ops, bln) + '</select></div>' +
        '<div class="fld"><label class="lbl" for="kgSb">Status bayar</label><select class="sel" id="kgSb" name="status_bayar">' + opsi(['Belum SP2D', 'Sudah SP2D'], r.status_bayar || 'Belum SP2D') + '</select></div>' +
        '<div class="fld"><label class="lbl" for="kgSub">Sub komponen</label><select class="sel" id="kgSub" name="sub_key">' + opsiSub(M, r.sub_key) + '</select></div>' +
        '<div class="fld"><label class="lbl" for="kgAk">Akun (opsional)</label><select class="sel" id="kgAk" name="akun"></select></div></div>' +
        '<div class="sisa-box" id="kgSisa"><span><i class="bi bi-info-circle"></i> Sisa pagu SAKTI pada sub komponen &amp; akun terpilih:</span><b>—</b></div>' +
        '<div class="fld"><label class="lbl" for="kgUr">Uraian</label><textarea class="inp" id="kgUr" name="uraian" rows="2" maxlength="500" placeholder="Contoh: Belanja konsumsi rapat penyusunan kurikulum">' + esc(r.uraian || '') + '</textarea></div>' +
        '<div class="g2f"><div class="fld"><label class="lbl" for="kgNi">Nilai (Rp)</label><input class="inp num r" id="kgNi" name="nilai" inputmode="numeric" autocomplete="off" value="' + (r.nilai ? Fmt.angka(r.nilai) : '') + '" placeholder="0"><div class="hint" id="kgWarn"></div></div>' +
        '<div class="fld"><label class="lbl" for="kgSp">No. SP2D</label><input class="inp" id="kgSp" name="no_sp2d" maxlength="60" value="' + esc(r.no_sp2d || '') + '" placeholder="Opsional jika Belum SP2D"></div></div></form>',
      kaki: '<button class="btn" data-tutup>Batal</button><button class="btn btn-p" id="kgSave"><i class="bi bi-save"></i>Simpan</button>' });
    var form = $('#fKeg', m.el), sub = $('#kgSub', m.el), ak = $('#kgAk', m.el), ni = $('#kgNi', m.el);
    function isiAkun() { var L = M._akunBy[sub.value] || []; ak.innerHTML = '<option value="">(tanpa akun)</option>' + L.map(function (a) { return '<option value="' + a.a + '"' + (a.a === r.akun ? ' selected' : '') + '>' + esc(a.a + ' — ' + a.n) + '</option>'; }).join(''); hitungSisa(); }
    function sisaNow() { var L = (M._akunBy[sub.value] || []).filter(function (a) { return !ak.value || a.a === ak.value; }); return L.length ? L.reduce(function (x, a) { return x + a.sisa; }, 0) : null; }
    function hitungSisa() { var s = sisaNow(); $('#kgSisa b', m.el).textContent = s == null ? '—' : Fmt.rp(s); cekNilai(); }
    function cekNilai() { var v = angkaDari(ni.value), s = sisaNow(); $('#kgWarn', m.el).innerHTML = s != null && v > s ? '<span class="c-warn"><i class="bi bi-exclamation-triangle"></i> Nilai melebihi sisa pagu SAKTI.</span>' : ''; }
    sub.onchange = function () { r.akun = ''; isiAkun(); };
    ak.onchange = hitungSisa;
    ni.addEventListener('input', function () { var v = angkaDari(ni.value); ni.value = v ? Fmt.angka(v) : ''; cekNilai(); });
    isiAkun();
    $('#kgSave', m.el).onclick = function () {
      var b = this, fd = { id: r.id || '', bulan: $('#kgBl', m.el).value, status_bayar: $('#kgSb', m.el).value, sub_key: sub.value, akun: ak.value, uraian: $('#kgUr', m.el).value.trim(), nilai: angkaDari(ni.value), no_sp2d: $('#kgSp', m.el).value.trim() };
      var fe = {}; if (!fd.sub_key) fe.sub_key = 'Pilih sub komponen.'; if (fd.uraian.length < 5) fe.uraian = 'Uraian minimal 5 karakter.'; if (!(fd.nilai > 0)) fe.nilai = 'Nilai harus lebih dari 0.'; if (fd.status_bayar === 'Sudah SP2D' && !fd.no_sp2d) fe.no_sp2d = 'Isi nomor SP2D.';
      if (Object.keys(fe).length) return tampilSalah(form, { fields: fe });
      tombolSibuk(b, true, 'Menyimpan');
      T('keg.simpan', fd, { sesudah: [['keg.list', {}], ['dash.data', {}]] }).then(function (res) {
        m.tutup(); toast(res.peringatan ? 'Tersimpan. ' + res.peringatan : (r.id ? 'Catatan diperbarui.' : 'Catatan kegiatan tersimpan.'), res.peringatan ? 'warn' : 'ok');
        if (Router.cur && Router.cur.id !== 'kegiatan') location.hash = '#/kegiatan'; else Router.muatUlang();
      }, function (er) { tombolSibuk(b, false); tampilSalah(form, er); });
    };
  }

  // ============================ HALAMAN: BERKAS PENDUKUNG ============================
  Router.daftar('berkas', {
    judul: function (r) { return ['Berkas Pendukung', 'Arsip ' + (JENIS_NAMA[r.arg] || '') + ' terhubung ke kode anggaran']; }, kerangka: 'kartu',
    muat: function (q) { return [['dok.list', { jenis: (q && q.arg) || 'LPJ' }], ['dash.data', {}]]; },
    render: function (ctx) {
      var j = JENIS_NAMA[ctx.arg] ? ctx.arg : 'LPJ', nama = JENIS_NAMA[j];
      return Promise.all([Q('dok.list', { jenis: j }), Q('dash.data', {})]).then(function (h) {
        if (ctx.basi()) return;
        var list = h[0], M = siapkanModel(h[1]), st = HST['berkas'] || (HST['berkas'] = { bulan: '', bidang: '', cari: '' }), pim = Sesi.bacaSaja();
        var bOps = [['', 'Semua bulan']]; for (var i = 1; i <= 12; i++) bOps.push([i, BULAN[i - 1] + ' ' + M.ta]);
        ctx.el.innerHTML = '<section class="card pagehd"><div><h2>' + esc(nama) + '</h2><p>Pilih tahun dan bulan, kemudian unggah atau pantau berkas ' + esc(nama) + '.</p></div><span class="sp"></span><span class="pill" id="dkN"><i class="bi bi-file-earmark-check"></i></span></section>' +
          '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-funnel"></i>Filter Dokumen ' + esc(nama) + '</h3><span class="sp"></span><span class="meta">Arsip Berkas Pendukung</span></div><div class="panel-b"><div class="filt" style="grid-template-columns:1fr 1fr 1fr 2fr auto auto;align-items:end">' +
          '<div class="fld"><label class="lbl">Tahun</label><select class="sel" disabled><option>' + esc(M.ta) + '</option></select></div>' +
          '<div class="fld"><label class="lbl">Bulan</label><select class="sel" name="bulan">' + opsi(bOps, st.bulan) + '</select></div>' +
          '<div class="fld"><label class="lbl">Bidang</label><select class="sel" name="bidang">' + opsi(Sesi.boot.bidang, st.bidang, 'Semua bidang') + '</select></div>' +
          '<div class="fld"><label class="lbl">Pencarian</label><div class="ico-inp"><i class="bi bi-search"></i><input class="inp" type="search" name="cari" value="' + esc(st.cari) + '" placeholder="Cari nama file, kode, atau keterangan"></div></div>' +
          '<div class="fld"><button class="btn btn-p" data-b="segar" style="min-height:42px"><i class="bi bi-eye"></i>Tampilkan</button></div>' +
          (!pim ? '<div class="fld"><button class="btn btn-g" data-b="tambah" style="min-height:42px"><i class="bi bi-plus-circle"></i>Tambah Dokumen</button></div>' : '') +
          '</div></div></section><div id="dkGrid"></div>';
        var gambar = function () {
          var q = st.cari.toLowerCase(), rows = list.filter(function (d) { return (!st.bulan || Number(d.bulan) === Number(st.bulan)) && (!st.bidang || d.bidang === st.bidang) && (!q || (d.nama_file + ' ' + d.sub_key + ' ' + d.keterangan + ' ' + d.uploader).toLowerCase().indexOf(q) >= 0); });
          $('#dkN', ctx.el).innerHTML = '<i class="bi bi-file-earmark-check"></i>' + esc(nama) + ' · ' + rows.length + ' file';
          $('#dkGrid', ctx.el).innerHTML = rows.length ? '<div class="docs">' + rows.map(function (d) {
            var img = /^image/.test(d.mime), bisaHapus = Sesi.adalah(R_SA) || d.uploader === Sesi.me.email, s = M._subBy[d.sub_key];
            return '<article class="card doc"><div class="hd"><div class="ic ' + (img ? 'img' : 'pdf') + '"><i class="bi ' + (img ? 'bi-file-earmark-image' : 'bi-file-earmark-pdf') + '"></i></div><div><h4>' + esc(d.nama_file) + '</h4><div class="tags"><span>' + esc(j) + '</span><span>' + BULAN[d.bulan - 1] + ' ' + esc(d.ta) + '</span><span>' + (Number(d.ukuran_kb) >= 1 ? Fmt.angka(d.ukuran_kb) + ' KB' : '&lt; 1 KB') + '</span><span>' + esc(d.bidang) + '</span></div></div></div>' +
              '<div class="kode" title="' + esc(s ? s.n : '') + '"><i class="bi bi-tag"></i>' + esc(d.sub_key || d.bidang) + '</div><p class="ket">' + esc(d.keterangan || (s ? s.n : 'Tanpa keterangan')) + '</p>' +
              '<div class="by"><span><i class="bi bi-person"></i> ' + esc(String(d.uploader).split('@')[0]) + '</span><span>' + tglId(d.created_at) + '</span></div>' +
              '<div class="btns"><button class="btn" data-b="buka" data-id="' + d.id + '"><i class="bi bi-box-arrow-up-right"></i>Buka File</button>' + (bisaHapus && !pim ? '<button class="btn btn-d" data-b="hapus" data-id="' + d.id + '"><i class="bi bi-trash"></i>Hapus</button>' : '') + '</div></article>';
          }).join('') + '</div>' : '<section class="card kosong"><i class="bi bi-folder2-open"></i><b>Belum ada dokumen ' + esc(nama) + '</b>' + (pim ? 'Dokumen akan muncul setelah diunggah operator.' : 'Klik <b>Tambah Dokumen</b> untuk mengunggah PDF/JPG/PNG (maks. 10 MB).') + '</section>';
        };
        gambar();
        var cariD = debounce(gambar, 160);
        ctx.el.addEventListener('input', function (e) { if (e.target.name === 'cari') { st.cari = e.target.value; cariD(); } });
        ctx.el.addEventListener('change', function (e) { if (e.target.name && e.target.name !== 'cari') { st[e.target.name] = e.target.value; gambar(); } });
        ctx.el.addEventListener('click', function (e) {
          var b = e.target.closest('[data-b]'); if (!b) return;
          var act = b.getAttribute('data-b'), d = list.filter(function (x) { return x.id === b.getAttribute('data-id'); })[0];
          if (act === 'tambah') modalUnggah(M, j, st);
          else if (act === 'segar') { tombolSibuk(b, true, 'Memuat'); Q('dok.list', { jenis: j }, { paksa: true }).then(function () { return Router.tampilkan({ diam: true }); }, function (er) { toast(er.message, 'err'); }); }
          else if (act === 'buka') pratinjau(d);
          else if (act === 'hapus') Modal.konfirmasi('Hapus dokumen', 'Hapus <b>' + esc(d.nama_file) + '</b>? Berkas di Drive dipindahkan ke sampah.', 'Hapus', true).then(function (ya) { if (!ya) return; T('dok.hapus', { id: d.id }, { sesudah: [['dok.list', { jenis: j }]] }).then(function () { toast('Dokumen dihapus.'); Router.muatUlang(); }, function (er) { toast(er.message, 'err'); }); });
        });
      });
    }
  });
  function modalUnggah(M, j, st) {
    var ops = []; for (var i = 1; i <= 12; i++) ops.push([i, BULAN[i - 1]]);
    var berkas = null;
    var m = Modal.buka({ judul: 'Tambah Dokumen ' + JENIS_NAMA[j], ikon: 'bi-cloud-arrow-up', lebar: 680,
      isi: '<form id="fDok" novalidate><div class="g2f"><div class="fld"><label class="lbl" for="dkBl">Bulan</label><select class="sel" id="dkBl" name="bulan">' + opsi(ops, st.bulan || M.bulanData || (new Date().getMonth() + 1)) + '</select></div>' +
        '<div class="fld"><label class="lbl" for="dkBd">Bidang</label><select class="sel" id="dkBd" name="bidang">' + opsi(Sesi.boot.bidang, st.bidang || '', 'Pilih bidang…') + '</select></div></div>' +
        '<div class="fld"><label class="lbl" for="dkSub">Sub komponen</label><select class="sel" id="dkSub" name="sub_key">' + opsiSub(M, '') + '</select><span class="hint">Wajib pilih sub komponen atau bidang. Bidang mengikuti sub komponen yang dipilih.</span></div>' +
        '<div class="fld"><label class="lbl" for="dkKet">Keterangan</label><textarea class="inp" id="dkKet" name="keterangan" rows="2" maxlength="300" placeholder="Contoh: LPJ kegiatan Yudisium dan Wisuda"></textarea></div>' +
        '<div class="fld"><span class="lbl">Berkas (PDF/JPG/PNG, maks. 10 MB)</span><label class="filebox" id="dkBox"><input type="file" name="berkas" accept="application/pdf,image/jpeg,image/png"><span class="btn btn-sm"><i class="bi bi-paperclip"></i>Pilih berkas</span><span class="nm" id="dkNm">atau seret berkas ke sini</span></label></div></form>',
      kaki: '<button class="btn" data-tutup>Batal</button><button class="btn btn-p" id="dkSave"><i class="bi bi-cloud-arrow-up"></i>Unggah</button>' });
    var form = $('#fDok', m.el), box = $('#dkBox', m.el), inp = $('input[type=file]', box);
    function pilih(f) {
      if (!f) return;
      if (['application/pdf', 'image/jpeg', 'image/png'].indexOf(f.type) < 0) { berkas = null; return tampilSalah(form, { fields: { berkas: 'Hanya PDF, JPG, atau PNG.' } }); }
      if (f.size > 10 * 1024 * 1024) { berkas = null; return tampilSalah(form, { fields: { berkas: 'Ukuran ' + (f.size / 1048576).toFixed(1) + ' MB melebihi batas 10 MB.' } }); }
      berkas = f; $('#dkNm', m.el).textContent = f.name + ' · ' + (f.size / 1024 < 1024 ? Math.round(f.size / 1024) + ' KB' : (f.size / 1048576).toFixed(1) + ' MB'); tampilSalah(form, null);
    }
    inp.onchange = function () { pilih(inp.files[0]); };
    ['dragover', 'dragenter'].forEach(function (ev) { box.addEventListener(ev, function (e) { e.preventDefault(); box.classList.add('drag'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { box.addEventListener(ev, function (e) { e.preventDefault(); box.classList.remove('drag'); if (ev === 'drop') pilih(e.dataTransfer.files[0]); }); });
    $('#dkSub', m.el).onchange = function () { var s = M._subBy[this.value]; if (s && s.b) $('#dkBd', m.el).value = s.b; };
    $('#dkSave', m.el).onclick = function () {
      var b = this, sub = $('#dkSub', m.el).value, bd = $('#dkBd', m.el).value, fe = {};
      if (!berkas) fe.berkas = 'Pilih berkas.'; if (!sub && !bd) fe.sub_key = 'Pilih sub komponen atau bidang.';
      if (Object.keys(fe).length) return tampilSalah(form, { fields: fe });
      tombolSibuk(b, true, 'Mengunggah');
      bacaBase64(berkas).then(function (data) {
        return T('dok.unggah', { jenis: j, bulan: $('#dkBl', m.el).value, sub_key: sub, bidang: bd, keterangan: $('#dkKet', m.el).value, nama: berkas.name, mime: berkas.type, data: data }, { sesudah: [['dok.list', { jenis: j }], ['dash.data', {}]], batasMs: 180000 });
      }).then(function () { m.tutup(); toast('Dokumen berhasil diunggah.'); Router.muatUlang(); }, function (er) { tombolSibuk(b, false); tampilSalah(form, er); });
    };
  }
  var CACHE_BERKAS = {};
  function pratinjau(d) {
    var m = Modal.buka({ judul: d.nama_file, sub: d.sub || JENIS_NAMA[d.jenis] + ' · ' + (d.sub_key || d.bidang) + ' · ' + BULAN[d.bulan - 1] + ' ' + d.ta, ikon: /^image/.test(d.mime) ? 'bi-file-earmark-image' : 'bi-file-earmark-pdf', lebar: 920,
      isi: '<div class="pdfv" id="pvIsi"><div style="color:#fff;display:flex;gap:10px;align-items:center;align-self:center"><span class="spin"></span>Memuat pratinjau…</div></div>',
      kaki: '<span class="sp">' + esc(d.keterangan || '') + '</span><button class="btn" id="pvDrive" disabled><i class="bi bi-google"></i>Buka di Drive</button><button class="btn btn-p" id="pvUnduh" disabled><i class="bi bi-download"></i>Unduh</button>' });
    var ambil = CACHE_BERKAS[d.id] ? Promise.resolve(CACHE_BERKAS[d.id]) : API.panggil(d.aksi || 'dok.ambil', { id: d.id }).then(function (r) { var ks = Object.keys(CACHE_BERKAS); if (ks.length > 4) delete CACHE_BERKAS[ks[0]]; CACHE_BERKAS[d.id] = r; return r; });
    ambil.then(function (r) {
      var blob = b64keBlob(r.data, r.mime), url = URL.createObjectURL(blob), box = $('#pvIsi', m.el);
      if (!box) return;
      $('#pvUnduh', m.el).disabled = false; $('#pvUnduh', m.el).onclick = function () { unduhBlob(blob, r.nama); };
      if (r.url) { $('#pvDrive', m.el).disabled = false; $('#pvDrive', m.el).onclick = function () { window.open(r.url, '_blank', 'noopener'); }; } else $('#pvDrive', m.el).classList.add('hidden');
      if (/^image/.test(r.mime)) { box.innerHTML = '<img alt="' + esc(r.nama) + '" src="' + url + '">'; return; }
      return lazyScript(PDFJS_SRC).then(function () {
        var lib = window.pdfjsLib; lib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
        return lib.getDocument({ data: atob(r.data) }).promise.then(function (pdf) {
          box.innerHTML = ''; var n = Math.min(pdf.numPages, 20), rantai = Promise.resolve();
          for (var i = 1; i <= n; i++) (function (i) { rantai = rantai.then(function () { return pdf.getPage(i).then(function (pg) { var vp = pg.getViewport({ scale: Math.min(1.6, (box.clientWidth - 28) / pg.getViewport({ scale: 1 }).width) * (window.devicePixelRatio > 1 ? 1.5 : 1) }), c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height; c.style.width = (vp.width / (window.devicePixelRatio > 1 ? 1.5 : 1)) + 'px'; box.appendChild(c); return pg.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise; }); }); })(i);
          return rantai.then(function () { if (pdf.numPages > n) box.insertAdjacentHTML('beforeend', '<div style="color:#fff">Menampilkan 20 dari ' + pdf.numPages + ' halaman. Unduh untuk melihat semuanya.</div>'); });
        });
      }).catch(function () { box.innerHTML = '<iframe title="Pratinjau PDF" src="' + url + '" style="width:100%;height:70vh;border:0;background:#fff;border-radius:6px"></iframe>'; });
    }).catch(function (er) { var box = $('#pvIsi', m.el); if (box) box.innerHTML = '<div style="color:#fff">' + esc(er.message) + '</div>'; });
  }

  // ============================ HALAMAN: IMPORT (Super Admin) ============================
  Router.daftar('import', {
    roles: [R_SA, R_PK, R_PKA], judul: ['Import Database', 'Laporan SAKTI GLP039, realisasi historis, dan RPD'], kerangka: 'tabel',
    muat: function () { return [['imp.riwayat', {}], ['dash.data', {}]]; },
    render: function (ctx) {
      xlsx().catch(function () { });   // muat SheetJS di latar
      return Promise.all([Q('imp.riwayat', {}), Q('dash.data', {})]).then(function (h) {
        if (ctx.basi()) return;
        var log = h[0], M = siapkanModel(h[1]), bulanQ = Number(ctx.q.bulan) || 0, S = { sakti: null, nama: '' };
        var bOps = []; for (var i = 1; i <= 12; i++) bOps.push([i, BULAN[i - 1]]);
        ctx.el.innerHTML = '<section class="card pagehd"><div><h2>Import Database</h2><p>Unggah laporan realisasi bulanan SAKTI GLP039, data historis per bulan, dan Rencana Penarikan Dana (RPD) untuk memperbarui basis data SI-MONA TA ' + esc(M.ta) + '.</p></div><span class="sp"></span><span class="pill"><i class="bi bi-shield-check"></i>Akses Super Admin</span></section>' +
          '<div class="imp-grid"><section class="card panel"><div class="panel-h"><h3><i class="bi bi-file-earmark-arrow-up"></i>1. Laporan SAKTI GLP039 (bulanan)</h3><span class="sp"></span><span class="pill info">Format .xlsx / .xls</span></div><div class="panel-b" style="display:grid;gap:14px">' +
          '<div class="note"><i class="bi bi-info-circle"></i><div><b>Catatan:</b> gunakan file ekspor langsung dari modul GLP039 SAKTI (Laporan Ketersediaan Dana Detail) tanpa mengubah struktur. File dibaca di perangkat Anda; total wajib sama dengan baris <b>JUMLAH SELURUHNYA</b>. Import ulang bulan yang sama akan <b>mengganti</b> data bulan itu.</div></div>' +
          (bulanQ ? '<div class="note warn"><i class="bi bi-calendar-plus"></i><div>Input bulan berikutnya: <b>' + BULAN[bulanQ - 1] + '</b>. Pilih file GLP039 periode ' + BULAN[bulanQ - 1] + '.</div></div>' : '') +
          '<div class="fld" style="margin:0"><span class="lbl">Pilih file Excel laporan SAKTI GLP039</span><label class="filebox" id="skBox"><input type="file" accept=".xlsx,.xls"><span class="btn btn-sm"><i class="bi bi-folder2-open"></i>Pilih file</span><span class="nm" id="skNm">atau seret file ke sini</span></label></div><div id="skPrev"></div></div></section>' +
          '<div style="display:grid;gap:20px"><section class="card panel"><div class="panel-h"><h3><i class="bi bi-clock-history"></i>2. Realisasi historis per bulan (opsional)</h3></div><div class="panel-b"><p class="desc">Rekap realisasi per bulan dari file internal (sheet "Bidang I/II/III"). Hanya dipakai untuk bulan yang belum punya data SAKTI.</p>' +
          '<label class="filebox" id="hsBox"><input type="file" accept=".xlsx,.xls"><span class="btn btn-sm"><i class="bi bi-folder2-open"></i>Pilih file</span><span class="nm">File Excel historis</span></label>' +
          '<label class="cek" style="margin:12px 0"><input type="checkbox" id="hsPeta" checked> Perbarui pemetaan bidang</label><div style="text-align:right"><button class="btn btn-p" id="hsGo" disabled><i class="bi bi-cloud-arrow-up"></i>Unggah Historis</button></div></div></section>' +
          '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-graph-up"></i>3. Rencana Penarikan Dana (RPD)</h3></div><div class="panel-b"><p class="desc">Target RPD bulanan per sub komponen sebagai pembanding grafik tren dan perhitungan deviasi (IKPA).</p>' +
          '<label class="filebox" id="rpBox"><input type="file" accept=".xlsx,.xls"><span class="btn btn-sm"><i class="bi bi-folder2-open"></i>Pilih file</span><span class="nm">File Excel RPD</span></label>' +
          '<div style="display:flex;gap:8px;justify-content:space-between;margin-top:12px"><button class="btn" id="rpTpl"><i class="bi bi-download"></i>Template</button><button class="btn btn-p" id="rpGo" disabled><i class="bi bi-cloud-arrow-up"></i>Unggah RPD</button></div></div></section></div></div>' +
          '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-table"></i>Riwayat import</h3><span class="sp"></span><span class="meta">' + Math.min(30, log.length) + ' aktivitas terbaru</span></div><div class="tbl-wrap"><table class="tbl"><thead><tr><th>Waktu</th><th>Jenis</th><th>File</th><th>Periode</th><th class="r">Baris</th><th class="r">Total</th><th>Status</th><th>Oleh</th></tr></thead><tbody>' +
          (log.map(function (r) { return '<tr><td>' + tglId(r.waktu) + '</td><td><b>' + esc(r.jenis) + '</b></td><td style="max-width:260px;overflow-wrap:anywhere">' + esc(r.nama_file) + '</td><td>' + (r.bulan ? BULAN[r.bulan - 1] + ' ' : '') + esc(r.ta) + '</td><td class="r">' + Fmt.angka(r.jumlah_baris) + '</td><td class="r real">' + (r.total_realisasi !== '' ? Fmt.rp(r.total_realisasi) : Fmt.rp(r.total_pagu)) + '</td><td><span class="pill ok">' + esc(r.status) + '</span></td><td>' + esc(String(r.user).split('@')[0]) + '</td></tr>'; }).join('') || '<tr><td colspan="8"><div class="kosong"><i class="bi bi-inbox"></i><b>Belum ada riwayat import</b></div></td></tr>') + '</tbody></table></div></section>';

        // ---- SAKTI
        siapkanBox($('#skBox', ctx.el), function (file, box) {
          $('.nm', box).textContent = file.name; S.nama = file.name; $('#skPrev', ctx.el).innerHTML = '<div class="sk" style="height:220px"></div>';
          bacaWb(file).then(function (sh) {
            var p = SimonaParser.parseSakti(sh[sh.__urut[0]]); S.sakti = p;
            var peta = {}; M.subs.forEach(function (s) { if (s.b) peta[s.k] = 1; });
            var belum = Object.keys(p.akun.reduce(function (o, a) { o[a.sub_key] = 1; return o; }, {})).filter(function (k) { return !peta[k]; });
            var bulan = bulanQ || p.bulan || M.bulanData || 1;
            $('#skPrev', ctx.el).innerHTML = '<div class="preview"><div style="display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap;align-items:center"><b style="font-family:var(--f-h)">Ringkasan Pratinjau</b>' + (p.cocok ? '<span class="pill ok"><i class="bi bi-check-circle"></i>Total cocok dengan baris JUMLAH SELURUHNYA</span>' : '<span class="pill bad"><i class="bi bi-x-circle"></i>' + (p.total ? 'Total TIDAK cocok dengan JUMLAH SELURUHNYA' : 'Baris JUMLAH SELURUHNYA tidak ditemukan') + '</span>') + '</div>' +
              '<div class="stat4"><div><small>Tahun anggaran</small><b>' + (p.ta || '-') + '</b></div><div><small>Periode (di file)</small><b>' + (p.bulan ? BULAN[p.bulan - 1] : '-') + '</b></div><div><small>' + (p.tanpaAkun ? 'Baris sub komponen' : 'Baris akun · rincian') + '</small><b>' + p.akun.length + (p.tanpaAkun ? '' : ' · ' + (p.detil ? p.detil.length : 0)) + '</b></div><div><small>Total pagu</small><b>' + Fmt.rp(p.cek.pagu) + '</b></div><div><small>Realisasi s.d.</small><b style="color:var(--purple)">' + Fmt.rp(p.cek.sd) + '</b></div><div><small>Realisasi periode ini</small><b style="color:var(--teal)">' + Fmt.rp(p.cek.ini) + '</b></div></div>' +
              (p.tanpaAkun && p.akun.length ? '<div class="note warn"><i class="bi bi-exclamation-triangle"></i><div><b>File ini hanya sampai tingkat Sub Komponen.</b> Pagu dan realisasi per sub komponen tetap bisa diimport, tetapi rincian per akun dan item bulan ini tidak tersedia. Untuk rincian lengkap, unduh GLP039 dengan level sampai <b>Akun</b> dan <b>Item</b>.' + (p.level ? '<br><small>Level di file: ' + esc(p.level) + '</small>' : '') + '</div></div>' : '') +
              (p.total && !p.cocok ? '<div class="note bad"><i class="bi bi-x-octagon"></i><div>JUMLAH SELURUHNYA: pagu ' + Fmt.rp(p.total.pagu) + ', realisasi ' + Fmt.rp(p.total.sd) + '. Selisih dengan jumlah baris akun — pastikan file tidak diubah.</div></div>' : '') +
              (belum.length ? '<div class="note warn"><i class="bi bi-exclamation-triangle"></i><div><b>' + belum.length + ' sub komponen belum dipetakan ke bidang:</b> ' + esc(belum.join(', ')) + '. Data tetap tersimpan; petakan di Pengaturan › Pemetaan bidang.</div></div>' : '') +
              '<div class="g2f" style="align-items:end"><div class="fld" style="margin:0"><label class="lbl" for="skBl">Simpan sebagai bulan</label><select class="sel" id="skBl">' + opsi(bOps, bulan) + '</select></div><div class="fld" style="margin:0"><label class="lbl">Tahun anggaran</label><input class="inp" id="skTa" value="' + esc(p.ta || M.ta) + '" inputmode="numeric" maxlength="4"></div></div>' +
              (p.bulan && bulan !== p.bulan ? '<div class="note warn"><i class="bi bi-exclamation-triangle"></i><div>Bulan yang dipilih berbeda dengan periode di file (' + BULAN[p.bulan - 1] + ').</div></div>' : '') +
              '<div><div style="display:flex;justify-content:space-between;font-size:12.5px;margin-bottom:6px"><b>Pratinjau data akun (8 dari ' + p.akun.length + ' baris)</b><span class="muted">Geser untuk kolom lainnya</span></div><div class="card tbl-wrap" style="box-shadow:none"><table class="tbl"><thead><tr><th>Kode</th><th>Uraian akun / sub komponen</th><th class="r">Pagu</th><th class="r">Realisasi s.d.</th><th class="r">Periode ini</th><th class="r">Sisa</th></tr></thead><tbody>' +
              p.akun.slice(0, 8).map(function (a) { return '<tr><td><b>' + esc(a.akun ? a.sub_key + '.' + a.akun : a.sub_key) + '</b></td><td>' + esc(a.akun_nama) + '<small>' + esc(a.sub_nama) + '</small></td><td class="r">' + Fmt.rp(a.pagu) + '</td><td class="r real">' + Fmt.rp(a.sd) + '</td><td class="r">' + Fmt.rp(a.ini) + '</td><td class="r">' + Fmt.rp(a.sisa) + '</td></tr>'; }).join('') + '</tbody></table></div></div>' +
              '<div style="display:flex;flex-wrap:wrap;justify-content:flex-end;gap:8px;border-top:1px solid var(--line);padding-top:12px"><button class="btn" id="skBatal">Batal</button><button class="btn btn-p" id="skGo"' + (p.cocok && p.akun.length ? '' : ' disabled') + '><i class="bi bi-save"></i>Simpan realisasi bulan</button></div></div>';
            $('#skBatal', ctx.el).onclick = function () { S.sakti = null; $('#skPrev', ctx.el).innerHTML = ''; $('#skNm', ctx.el).textContent = 'atau seret file ke sini'; $('#skBox input', ctx.el).value = ''; };
            $('#skGo', ctx.el).onclick = function () {
              var b = this, bl = Number($('#skBl', ctx.el).value), ta = $('#skTa', ctx.el).value.trim();
              var lanjut = p.bulan && bl !== p.bulan ? Modal.konfirmasi('Periode berbeda', 'File berisi periode <b>' + BULAN[p.bulan - 1] + '</b>, tetapi akan disimpan sebagai <b>' + BULAN[bl - 1] + '</b>. Lanjutkan?', 'Lanjutkan') : Promise.resolve(true);
              lanjut.then(function (ya) {
                if (!ya) return; tombolSibuk(b, true, 'Menyimpan');
                T('imp.sakti', { ta: ta, bulan: bl, akun: p.akun, detil: p.detil || [], total: p.total, nama_file: S.nama }, { sesudah: [['auth.boot', {}], ['dash.data', {}], ['imp.riwayat', {}]], batasMs: 180000 }).then(function (r) {
                  var bootRes = Data.c[Data.kunci('auth.boot', {})]; if (bootRes) { Sesi.terapkanBoot(bootRes.d); Shell.chipSakti(); }
                  toast('Data SAKTI ' + BULAN[bl - 1] + ' tersimpan (' + r.baris + (p.tanpaAkun ? ' sub komponen' : ' akun') + (r.detil ? ', ' + r.detil + ' rincian' : '') + ').' + (r.belumPeta.length ? ' ' + r.belumPeta.length + ' sub komponen belum dipetakan.' : ''), r.belumPeta.length ? 'warn' : 'ok', 6000);
                  if (location.hash.indexOf('?') > 0) location.hash = '#/import'; else Router.muatUlang();
                }, function (er) { tombolSibuk(b, false); toast(er.message, 'err'); });
              });
            };
          }).catch(function (er) { $('#skPrev', ctx.el).innerHTML = '<div class="note bad"><i class="bi bi-x-octagon"></i><div>' + esc(er.message) + '</div></div>'; });
        });
        // ---- Historis
        var hs = null;
        siapkanBox($('#hsBox', ctx.el), function (file, box) {
          $('.nm', box).textContent = file.name; $('#hsGo', ctx.el).disabled = true;
          bacaWb(file).then(function (sh) { delete sh.__urut; hs = SimonaParser.parseHistoris(sh); hs.nama = file.name; if (!hs.map.length) throw new Error('Sheet "Bidang I/II/III" dengan kolom "Kode" tidak ditemukan.'); $('.nm', box).textContent = file.name + ' · ' + hs.map.length + ' sub komponen, ' + hs.bulanan.length + ' nilai bulanan'; $('#hsGo', ctx.el).disabled = false; })
            .catch(function (er) { hs = null; toast(er.message, 'err'); });
        });
        $('#hsGo', ctx.el).onclick = function () { var b = this; tombolSibuk(b, true, 'Mengunggah'); T('imp.historis', { bulanan: hs.bulanan, map: hs.map, perbaruiPeta: $('#hsPeta', ctx.el).checked, nama_file: hs.nama }, { sesudah: [['dash.data', {}], ['imp.riwayat', {}]] }).then(function (r) { toast('Historis tersimpan: ' + r.baris + ' nilai bulanan' + (r.peta ? ', ' + r.peta + ' pemetaan diperbarui' : '') + '.'); Router.muatUlang(); }, function (er) { tombolSibuk(b, false); toast(er.message, 'err'); }); };
        // ---- RPD
        var rp = null;
        siapkanBox($('#rpBox', ctx.el), function (file, box) {
          $('.nm', box).textContent = file.name; $('#rpGo', ctx.el).disabled = true;
          bacaWb(file).then(function (sh) { rp = SimonaParser.parseRpd(sh[sh.__urut[0]]); rp.nama = file.name; if (!rp.length) throw new Error('Tidak ada baris RPD yang valid. Gunakan template dari aplikasi (kolom sub_key, Januari … Desember).'); var t = rp.reduce(function (a, r) { return a + r.nilai; }, 0); $('.nm', box).textContent = file.name + ' · ' + rp.length + ' nilai · ' + Fmt.ringkas(t); $('#rpGo', ctx.el).disabled = false; })
            .catch(function (er) { rp = null; toast(er.message, 'err'); });
        });
        $('#rpGo', ctx.el).onclick = function () { var b = this; tombolSibuk(b, true, 'Mengunggah'); T('imp.rpd', { rows: rp, nama_file: rp.nama }, { sesudah: [['dash.data', {}], ['imp.riwayat', {}]] }).then(function (r) { toast('RPD tersimpan: ' + r.baris + ' nilai, total ' + Fmt.rp(r.total) + '.'); Router.muatUlang(); }, function (er) { tombolSibuk(b, false); toast(er.message, 'err'); }); };
        $('#rpTpl', ctx.el).onclick = function () {
          var b = this; tombolSibuk(b, true, 'Menyiapkan');
          xlsx().then(function (X) {
            var aoa = [['sub_key', 'uraian', 'bidang', 'pagu'].concat(BULAN)];
            M.subs.forEach(function (s) { aoa.push([s.k, s.n, s.b, s.pagu].concat((M.rpd[s.k] || []).length ? M.rpd[s.k] : BULAN.map(function () { return 0; }))); });
            var wb = X.utils.book_new(), ws = X.utils.aoa_to_sheet(aoa); ws['!cols'] = [{ wch: 18 }, { wch: 44 }, { wch: 11 }, { wch: 15 }].concat(BULAN.map(function () { return { wch: 13 }; }));
            X.utils.book_append_sheet(wb, ws, 'RPD'); X.writeFile(wb, 'Template_RPD_TA' + M.ta + '.xlsx');
          }).catch(function (er) { toast(er.message, 'err'); }).then(function () { tombolSibuk(b, false); });
        };
      });
    }
  });

  // ============================ HALAMAN: PENGATURAN (Super Admin) ============================
  Router.daftar('pengaturan', {
    roles: [R_SA], judul: ['Pengaturan', 'Pengguna, pemetaan bidang, dan konfigurasi umum'], kerangka: 'tabel',
    muat: function () { return [['set.users', {}], ['set.map', {}], ['set.umum', {}], ['dash.data', {}]]; },
    render: function (ctx) {
      return Promise.all([Q('set.users', {}), Q('set.map', {}), Q('set.umum', {}), Q('dash.data', {})]).then(function (h) {
        if (ctx.basi()) return;
        var users = h[0], peta = h[1].map(function (r) { return { sub_key: r.sub_key, bidang: r.bidang, uraian: r.uraian }; }), umum = h[2], M = siapkanModel(h[3]);
        var st = HST.pengaturan || (HST.pengaturan = { tab: 'pengguna', cari: '' }); if (ctx.q.tab === 'peta') st.tab = 'peta';
        ctx.el.innerHTML = '<section class="card pagehd"><div><div class="eyebrow"><i class="bi bi-shield-lock"></i>Administrasi sistem · Super Admin</div><h2>Pengaturan</h2><p>Kelola hak akses pengguna, pemetaan bidang &amp; unit kerja, serta konfigurasi umum aplikasi.</p></div><span class="sp"></span><span class="pill ok dot">Sistem aktif</span></section>' +
          '<div class="tabs" role="tablist"><button role="tab" data-tab="pengguna"><i class="bi bi-people"></i>Pengguna</button><button role="tab" data-tab="peta"><i class="bi bi-diagram-3"></i>Pemetaan bidang</button><button role="tab" data-tab="umum"><i class="bi bi-sliders"></i>Umum</button></div><div id="stIsi"></div>';
        function tab(t) {
          st.tab = t; $$('.tabs button', ctx.el).forEach(function (b) { b.classList.toggle('on', b.getAttribute('data-tab') === t); b.setAttribute('aria-selected', b.getAttribute('data-tab') === t); });
          var box = $('#stIsi', ctx.el);
          if (t === 'pengguna') gambarPengguna(box); else if (t === 'peta') gambarPeta(box); else gambarUmum(box);
        }
        function gambarPengguna(box) {
          var q = st.cari.toLowerCase(), L = users.filter(function (u) { return !q || (u.nama + ' ' + u.email + ' ' + u.unit + ' ' + u.role + ' ' + u.bidang).toLowerCase().indexOf(q) >= 0; });
          var rc = { 'Super Admin': 'info', 'Operator': '', 'Pimpinan': 'warn', 'Sekretaris': 'warn', 'Pengelola Keuangan': 'ok', 'Pengelola Keuangan AAKK': 'ok' };
          box.innerHTML = '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-person-gear"></i>Daftar Pengguna &amp; Hak Akses</h3><span class="pill">' + users.length + ' pengguna</span><span class="sp"></span><div class="ico-inp" style="width:min(260px,100%)"><i class="bi bi-search"></i><input class="inp" style="min-height:36px" type="search" id="uCari" placeholder="Cari nama, email, unit…" value="' + esc(st.cari) + '"></div><button class="btn btn-sm btn-g" data-u="tambah"><i class="bi bi-person-plus"></i>Tambah pengguna</button></div>' +
            '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>Nama &amp; jabatan</th><th>Email</th><th>Peran</th><th>Bidang</th><th>Unit</th><th>Status</th><th>Login terakhir</th><th class="r">Aksi</th></tr></thead><tbody>' +
            L.map(function (u) { return '<tr><td><b>' + esc(u.nama) + '</b><small>' + esc(u.jabatan) + '</small></td><td>' + esc(u.email) + '</td><td><span class="pill ' + (rc[u.role] || '') + '">' + esc(u.role) + '</span></td><td>' + esc(u.bidang) + '</td><td>' + (u.unit ? '<span class="pill">' + esc(u.unit) + '</span>' : '-') + '</td><td><span class="pill dot ' + (u.aktif === 'YA' ? 'ok' : 'bad') + '">' + (u.aktif === 'YA' ? 'Aktif' : 'Nonaktif') + '</span></td><td>' + (u.last_login ? tglId(u.last_login) : '<span class="muted">Belum pernah</span>') + '</td><td><div class="aksi"><button class="btn btn-sm btn-ic" data-u="ubah" data-id="' + u.id + '" title="Ubah" aria-label="Ubah ' + esc(u.nama) + '"><i class="bi bi-pencil"></i></button><button class="btn btn-sm btn-ic" data-u="reset" data-id="' + u.id + '" title="Reset sandi" aria-label="Reset sandi ' + esc(u.nama) + '"><i class="bi bi-key"></i></button></div></td></tr>'; }).join('') +
            '</tbody></table></div></section>';
          var cariD = debounce(function () { gambarPengguna(box); var x = $('#uCari', box); x.focus(); x.setSelectionRange(x.value.length, x.value.length); }, 200);
          $('#uCari', box).oninput = function () { st.cari = this.value; cariD(); };
        }
        function gambarPeta(box) {
          var hit = {}; peta.forEach(function (r) { hit[r.bidang] = (hit[r.bidang] || 0) + 1; });
          var ada = {}; peta.forEach(function (r) { ada[r.sub_key] = 1; });
          var belum = M.subs.filter(function (s) { return !s.b && !ada[s.k]; });
          box.innerHTML = '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-diagram-3"></i>Pemetaan Sub Komponen → Bidang</h3><span class="sp"></span><span class="meta">' + (Sesi.boot.bidang || []).map(function (b) { return b + ': ' + (hit[b] || 0); }).join(' · ') + '</span></div><div class="panel-b">' +
            (belum.length ? '<div class="note warn" style="margin-bottom:12px"><i class="bi bi-exclamation-triangle"></i><div><b>' + belum.length + ' sub komponen di data SAKTI belum dipetakan.</b> <button class="btn btn-sm" id="pmTambahBelum" style="margin-left:6px">Tambahkan ke tabel</button></div></div>' : '') +
            '<p class="desc">Format kode: <code>AAA.999.999.XX</code> (RO + komponen + sub komponen), misalnya <code>AEA.001.052.0A</code>. Perubahan berlaku untuk dashboard semua pengguna.</p>' +
            '<div class="tbl-wrap" style="max-height:540px;overflow:auto;border:1px solid var(--line);border-radius:10px"><table class="tbl" id="pmTbl"><thead><tr><th style="width:190px">Sub key</th><th style="width:170px">Bidang</th><th>Uraian</th><th class="r" style="width:60px"></th></tr></thead><tbody>' +
            peta.map(barisPeta).join('') + '</tbody></table></div><div style="display:flex;justify-content:space-between;gap:8px;margin-top:14px;flex-wrap:wrap"><button class="btn" id="pmAdd"><i class="bi bi-plus-lg"></i>Tambah baris</button><button class="btn btn-p" id="pmSave"><i class="bi bi-save"></i>Simpan pemetaan</button></div></div></section>';
          function barisPeta(r) { return '<tr><td><input class="inp" name="sub_key" value="' + esc(r.sub_key) + '" maxlength="14" aria-label="Sub key" style="font-family:monospace;text-transform:uppercase"></td><td><select class="sel" name="bidang" aria-label="Bidang">' + opsi(Sesi.boot.bidang, r.bidang, 'Pilih…') + '</select></td><td><input class="inp" name="uraian" value="' + esc(r.uraian) + '" aria-label="Uraian"></td><td class="r"><button class="btn btn-sm btn-ic btn-d" data-pm="hapus" aria-label="Hapus baris"><i class="bi bi-trash"></i></button></td></tr>'; }
          function baca() { return $$('#pmTbl tbody tr', box).map(function (tr) { return { sub_key: $('[name=sub_key]', tr).value.trim().toUpperCase(), bidang: $('[name=bidang]', tr).value, uraian: $('[name=uraian]', tr).value.trim() }; }); }
          $('#pmAdd', box).onclick = function () { $('#pmTbl tbody', box).insertAdjacentHTML('afterbegin', barisPeta({ sub_key: '', bidang: '', uraian: '' })); $('#pmTbl tbody input', box).focus(); };
          if ($('#pmTambahBelum', box)) $('#pmTambahBelum', box).onclick = function () { peta = baca().concat(belum.map(function (s) { return { sub_key: s.k, bidang: '', uraian: s.n }; })); gambarPeta(box); };
          box.addEventListener('click', function (e) { var b = e.target.closest('[data-pm="hapus"]'); if (b) b.closest('tr').remove(); });
          $('#pmSave', box).onclick = function () {
            var b = this, rows = baca().filter(function (r) { return r.sub_key || r.uraian; }), salah = [];
            rows.forEach(function (r, i) { var tr = $$('#pmTbl tbody tr', box)[i]; var bad = !/^[A-Z]{3}\.\d{3}\.\d{3}\.[0-9A-Z]{2}$/.test(r.sub_key) || !r.bidang; if (tr) tr.style.background = bad ? 'var(--bad-bg)' : ''; if (bad) salah.push(r.sub_key || '(kosong)'); });
            if (salah.length) return toast('Periksa ' + salah.length + ' baris bertanda merah: format kode AAA.999.999.XX dan bidang wajib diisi.', 'err');
            tombolSibuk(b, true, 'Menyimpan');
            T('set.mapSimpan', { rows: rows }, { sesudah: [['set.map', {}], ['dash.data', {}]] }).then(function (r) { toast('Pemetaan tersimpan (' + r.baris + ' sub komponen).'); Router.muatUlang(); }, function (er) { tombolSibuk(b, false); toast(er.message, 'err'); });
          };
        }
        function gambarUmum(box) {
          var v = {}; umum.forEach(function (r) { v[r.key] = r.value; });
          var tgt = String(v.TARGET_BULANAN || '').split(/[,;\s]+/);
          var f = function (k, l, x, hint) { return '<div class="fld"><label class="lbl" for="pg_' + k + '">' + l + '</label>' + (x || '<input class="inp" id="pg_' + k + '" name="' + k + '" value="' + esc(v[k]) + '">') + (hint ? '<span class="hint">' + hint + '</span>' : '') + '</div>'; };
          box.innerHTML = '<form id="fUmum" novalidate><div class="g2"><section class="card panel"><div class="panel-h"><h3><i class="bi bi-building"></i>Identitas</h3></div><div class="panel-b">' +
            f('NAMA_APP', 'Nama aplikasi') + f('INSTANSI', 'Instansi') + f('KEMENTERIAN', 'Kementerian (kop rekap)') + f('ALAMAT', 'Alamat (kop rekap)') +
            '<div class="g2f">' + f('TA_AKTIF', 'Tahun anggaran aktif', '<input class="inp" id="pg_TA_AKTIF" name="TA_AKTIF" value="' + esc(v.TA_AKTIF) + '" inputmode="numeric" maxlength="4">') + f('LOGO_URL', 'URL logo', '<input class="inp" id="pg_LOGO_URL" name="LOGO_URL" value="' + esc(v.LOGO_URL) + '" placeholder="https://…/logo.png">') + '</div></div></section>' +
            '<section class="card panel"><div class="panel-h"><h3><i class="bi bi-bullseye"></i>Parameter serapan</h3></div><div class="panel-b">' +
            f('AMBANG_RENDAH', 'Ambang realisasi rendah bawaan', '<select class="sel" id="pg_AMBANG_RENDAH" name="AMBANG_RENDAH">' + opsi([25, 40, 50, 60, 75].map(function (x) { return [x, x + '%']; }), v.AMBANG_RENDAH) + '</select>') +
            '<div class="fld" style="margin:0"><span class="lbl">Target serapan kumulatif per bulan (%)</span><div style="display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:8px" id="pgTgt">' + BLN3.map(function (b, i) { return '<label style="font-size:11.5px;color:var(--tx2)">' + b + '<input class="inp num r" style="min-height:36px;padding:5px 8px" inputmode="decimal" value="' + esc(tgt[i] || '') + '" aria-label="Target ' + BULAN[i] + '"></label>'; }).join('') + '</div><span class="hint">Nilai bawaan hanya contoh. Ganti dengan target resmi.</span><input type="hidden" name="TARGET_BULANAN"><div class="err"></div></div></div></section></div>' +
            '<section class="card panel" style="margin-top:20px"><div class="panel-h"><h3><i class="bi bi-envelope-paper"></i>Rekap &amp; notifikasi</h3></div><div class="panel-b"><div class="filt">' +
            f('TTD_KOTA', 'Kota tanda tangan') + f('TTD_JABATAN', 'Jabatan penanda tangan') + f('TTD_NAMA', 'Nama penanda tangan') + f('TTD_NIP', 'NIP penanda tangan') + '</div>' +
            f('EMAIL_REKAP', 'Email penerima rekap bulanan', '<input class="inp" id="pg_EMAIL_REKAP" name="EMAIL_REKAP" value="' + esc(v.EMAIL_REKAP) + '" placeholder="direktur@polteknaker.ac.id, wadir1@polteknaker.ac.id">', 'Pisahkan dengan koma. Rekap PDF dikirim otomatis setiap tanggal 5 pukul 07.00 WIB.') +
            '<div class="g2f">' + f('KIRIM_PERINGATAN', 'Kirim email peringatan serapan rendah', '<select class="sel" id="pg_KIRIM_PERINGATAN" name="KIRIM_PERINGATAN">' + opsi(['YA', 'TIDAK'], v.KIRIM_PERINGATAN) + '</select>') + f('KEEP_WARM', 'Hangatkan cache (5 menit)', '<select class="sel" id="pg_KEEP_WARM" name="KEEP_WARM">' + opsi(['YA', 'TIDAK'], v.KEEP_WARM) + '</select>', 'Membuat aplikasi tetap cepat; memakai kuota pemicu.') + '</div>' +
            '<div style="text-align:right"><button type="button" class="btn btn-p" id="pgSave"><i class="bi bi-save"></i>Simpan pengaturan</button></div></div></section></form>';
          $('#pgSave', box).onclick = function () {
            var b = this, form = $('#fUmum', box), kv = {};
            $$('[name]', form).forEach(function (x) { if (x.name !== 'TARGET_BULANAN') kv[x.name] = x.value.trim(); });
            kv.TARGET_BULANAN = $$('#pgTgt input', box).map(function (x) { return x.value.trim().replace(',', '.'); }).join(',');
            tombolSibuk(b, true, 'Menyimpan');
            T('set.umumSimpan', { kv: kv }, { sesudah: [['set.umum', {}], ['auth.boot', {}]] }).then(function () {
              var bt = Data.c[Data.kunci('auth.boot', {})]; if (bt) { Sesi.terapkanBoot(bt.d); Shell.gambar(); Shell.tandai('pengaturan'); }
              HST.beranda = null; toast('Pengaturan tersimpan.'); Router.muatUlang();
            }, function (er) { tombolSibuk(b, false); tampilSalah(form, er); });
          };
        }
        ctx.el.addEventListener('click', function (e) {
          var t = e.target.closest('[data-tab]'); if (t) return tab(t.getAttribute('data-tab'));
          var u = e.target.closest('[data-u]'); if (!u) return;
          var act = u.getAttribute('data-u'), usr = users.filter(function (x) { return x.id === u.getAttribute('data-id'); })[0];
          if (act === 'tambah' || act === 'ubah') modalUser(usr);
          else if (act === 'reset') Modal.konfirmasi('Reset sandi', 'Buat sandi baru untuk <b>' + esc(usr.nama) + '</b>? Sesi aktif pengguna ini akan berakhir.', 'Reset sandi').then(function (ya) { if (!ya) return; T('set.userReset', { id: usr.id }).then(function (r) { tampilSandi(r.email, r.sandiBaru); }, function (er) { toast(er.message, 'err'); }); });
        });
        tab(st.tab);
      });
    }
  });
  function tampilSandi(email, sandi) {
    var m = Modal.buka({ judul: 'Sandi awal pengguna', ikon: 'bi-key', lebar: 500, kunci: true, isi: '<div class="note warn" style="margin-bottom:14px"><i class="bi bi-exclamation-triangle"></i><div>Sandi ini <b>hanya ditampilkan sekali</b>. Sampaikan secara pribadi kepada pengguna dan minta segera menggantinya.</div></div><div class="kv"><div><span>Email</span><b>' + esc(email) + '</b></div><div><span>Sandi</span><b style="font-family:monospace;font-size:16px;letter-spacing:.05em">' + esc(sandi) + '</b></div></div>', kaki: '<button class="btn" id="sdCopy"><i class="bi bi-clipboard"></i>Salin</button><button class="btn btn-p" data-tutup>Selesai</button>' });
    $$('[data-tutup]', m.el).forEach(function (b) { b.onclick = m.tutup; });
    $('#sdCopy', m.el).onclick = function () { var t = 'Email: ' + email + '\nSandi: ' + sandi; (navigator.clipboard ? navigator.clipboard.writeText(t) : Promise.reject()).then(function () { toast('Tersalin.'); }, function () { toast('Salin manual: ' + sandi, 'info'); }); };
  }
  function modalUser(u) {
    u = u || { aktif: 'YA', role: R_OP }; var baru = !u.id;
    var m = Modal.buka({ judul: baru ? 'Tambah pengguna' : 'Ubah pengguna', ikon: 'bi-person-gear', lebar: 680,
      isi: '<form id="fUsr" novalidate><div class="g2f"><div class="fld"><label class="lbl" for="usNm">Nama lengkap</label><input class="inp" id="usNm" name="nama" value="' + esc(u.nama || '') + '"></div><div class="fld"><label class="lbl" for="usJb">Jabatan</label><input class="inp" id="usJb" name="jabatan" value="' + esc(u.jabatan || '') + '"></div></div>' +
        '<div class="fld"><label class="lbl" for="usEm">Email (untuk login)</label><input class="inp" id="usEm" name="email" type="email" value="' + esc(u.email || '') + '" autocomplete="off"></div>' +
        '<div class="g2f"><div class="fld"><label class="lbl" for="usRl">Peran</label><select class="sel" id="usRl" name="role">' + opsi([R_SA, R_OP, R_PIM, R_SEK, R_PK, R_PKA], u.role) + '</select></div><div class="fld"><label class="lbl" for="usBd">Bidang</label><select class="sel" id="usBd" name="bidang">' + opsi(Sesi.boot.bidang, u.bidang, 'Semua bidang') + '</select><span class="hint" id="usHint"></span></div>' +
        '<div class="fld"><label class="lbl" for="usUn">Unit</label><input class="inp" id="usUn" name="unit" list="dlUnit" value="' + esc(u.unit || '') + '" placeholder="AAKK / Subbag Umum / Prodi K3 / Prodi RI / Prodi MSDM"><datalist id="dlUnit"><option>AAKK<option>Subbag Umum<option>Prodi K3<option>Prodi RI<option>Prodi MSDM<option>Unit Penunjang</datalist></div><div class="fld"><label class="lbl" for="usAk">Status</label><select class="sel" id="usAk" name="aktif">' + opsi([['YA', 'Aktif'], ['TIDAK', 'Nonaktif']], u.aktif) + '</select></div></div>' +
        (baru ? '<div class="note"><i class="bi bi-info-circle"></i><div>Sandi awal dibuat otomatis dan ditampilkan sekali setelah disimpan.</div></div>' : '<div class="note"><i class="bi bi-info-circle"></i><div>Perubahan peran, bidang, atau status mengakhiri sesi aktif pengguna ini.</div></div>') + '</form>',
      kaki: '<button class="btn" data-tutup>Batal</button><button class="btn btn-p" id="usSave"><i class="bi bi-save"></i>Simpan</button>' });
    var form = $('#fUsr', m.el), rl = $('#usRl', m.el), hint = function () { $('#usHint', m.el).textContent = rl.value === R_OP ? 'Melihat dan mengisi data semua bidang; bidang utama wajib diisi.' : (rl.value === R_PIM || rl.value === R_SEK) ? 'Hanya lihat; dapat melihat semua bidang tanpa mengisi data.' : rl.value === R_PKA ? 'Melihat semua bidang, mengimpor laporan, dan membuka modul SIBUK.' : rl.value === R_PK ? 'Melihat semua bidang dan dapat mengimpor laporan SAKTI, historis, dan RPD.' : 'Super Admin melihat semua bidang.'; };
    rl.onchange = hint; hint();
    $('#usSave', m.el).onclick = function () {
      var b = this, d = { id: u.id || '' }; $$('[name]', form).forEach(function (x) { d[x.name] = x.value.trim(); });
      tombolSibuk(b, true, 'Menyimpan');
      T('set.userSimpan', d, { sesudah: [['set.users', {}]] }).then(function (r) { m.tutup(); toast(baru ? 'Pengguna ditambahkan.' : 'Pengguna diperbarui.'); Router.muatUlang(); if (r.sandiAwal) tampilSandi(r.user.email, r.sandiAwal); }, function (er) { tombolSibuk(b, false); tampilSalah(form, er); });
    };
  }
  function modalSandi() {
    var m = Modal.buka({ judul: 'Ganti sandi', ikon: 'bi-key', lebar: 480,
      isi: '<form id="fSd" novalidate><div class="fld"><label class="lbl" for="sdL">Sandi lama</label><input class="inp" id="sdL" name="lama" type="password" autocomplete="current-password"></div><div class="fld"><label class="lbl" for="sdB">Sandi baru (minimal 8 karakter)</label><input class="inp" id="sdB" name="baru" type="password" autocomplete="new-password"></div><div class="fld"><label class="lbl" for="sdU">Ulangi sandi baru</label><input class="inp" id="sdU" name="ulang" type="password" autocomplete="new-password"></div></form>',
      kaki: '<button class="btn" data-tutup>Batal</button><button class="btn btn-p" id="sdSave"><i class="bi bi-save"></i>Simpan</button>' });
    var form = $('#fSd', m.el);
    $('#sdSave', m.el).onclick = function () {
      var b = this, l = $('#sdL', m.el).value, n = $('#sdB', m.el).value, u = $('#sdU', m.el).value, fe = {};
      if (!l) fe.lama = 'Isi sandi lama.'; if (n.length < 8) fe.baru = 'Minimal 8 karakter.'; else if (n !== u) fe.ulang = 'Ulangan sandi tidak sama.';
      if (Object.keys(fe).length) return tampilSalah(form, { fields: fe });
      tombolSibuk(b, true, 'Menyimpan');
      API.panggil('auth.gantiSandi', { lama: l, baru: n }).then(function (r) { Sesi.simpanToken(r.token); m.tutup(); toast('Sandi berhasil diganti. Sesi di perangkat lain diakhiri.'); }, function (er) { tombolSibuk(b, false); tampilSalah(form, er); });
    };
    $$('input', form).forEach(function (x) { x.addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); $('#sdSave', m.el).click(); } }); });
  }

  // ============================ MODUL SIBUK (js/sibuk.js) ============================
  if (window.SibukModul) window.SibukModul({
    $: $, $$: $$, esc: esc, debounce: debounce, pct: pct, tglId: tglId, opsi: opsi, angkaDari: angkaDari, toast: toast, Modal: Modal, tampilSalah: tampilSalah, tombolSibuk: tombolSibuk,
    Q: Q, T: T, Data: Data, Router: Router, Sesi: Sesi, BULAN: BULAN, R_SA: R_SA, R_PKA: R_PKA, bacaBase64: bacaBase64, pratinjau: pratinjau, siapkanBox: siapkanBox, bacaWb: bacaWb, xlsxGaya: xlsxGaya, unduhBlob: unduhBlob, hst: function () { return HST; }
  });

  // ============================ LOGIN & BOOT ============================
  var Login = {
    tampil: function () {
      $('#app').classList.add('hidden'); $('#layarMasuk').classList.remove('hidden');
      var f = $('#fMasuk'); f.reset(); $('#lgErr').textContent = ''; tombolSibuk($('#lgBtn'), false);
      setTimeout(function () { $('#lgEmail').focus(); }, 50);
      API.hangatkan('login');
      if (DEMO) $('#demoBox').classList.remove('hidden');
    },
    masuk: function (email, sandi) {
      var btn = $('#lgBtn'); tombolSibuk(btn, true, 'Memeriksa'); $('#lgErr').textContent = '';
      Data.hapusSemua();
      var r = Router.parse(), d = Halaman[r.id] || Halaman.beranda;
      var muat = d.muat ? d.muat({ arg: r.arg }) : [];
      return T('auth.login', { email: email, sandi: sandi }, { lengkap: true, sesudah: [['auth.boot', {}]].concat(muat) }).then(function (res) {
        Sesi.simpan(res.data.token, res.data.me);
        var boot = res.sesudah && res.sesudah[0];
        return (boot && boot.ok ? Promise.resolve(boot.data) : Q('auth.boot', {})).then(function (b) { Sesi.terapkanBoot(b); mulaiApp(); toast('Selamat datang, ' + b.me.nama + '.'); });
      }).catch(function (er) { tombolSibuk(btn, false); $('#lgErr').textContent = er.message; $('#lgSandi').select(); });
    }
  };
  function mulaiApp() {
    $('#layarMasuk').classList.add('hidden'); $('#app').classList.remove('hidden');
    Shell.gambar();
    if (!location.hash || location.hash === '#' || location.hash === '#/') history.replaceState(null, '', '#/beranda');
    Router.tampilkan();
    // prefetch idle: menu teratas milik peran
    var daftar = [['dash.data', {}], ['keg.list', {}], ['dok.list', { jenis: 'LPJ' }]];
    if (Sesi.bolehImpor()) daftar.push(['imp.riwayat', {}]);
    setTimeout(function () { Data.prefetch(daftar); }, 1200);
  }
  function boot() {
    aturTema((function () { try { return localStorage.getItem('simona_tema'); } catch (e) { return null; } })() || (window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));
    $('#fMasuk').addEventListener('submit', function (e) { e.preventDefault(); Login.masuk($('#lgEmail').value.trim(), $('#lgSandi').value); });
    $('#lgEye').onclick = function () { var i = $('#lgSandi'); i.type = i.type === 'password' ? 'text' : 'password'; this.innerHTML = '<i class="bi ' + (i.type === 'password' ? 'bi-eye' : 'bi-eye-slash') + '"></i>'; };
    $$('[data-demo]').forEach(function (b) { b.onclick = function () { $('#lgEmail').value = b.getAttribute('data-demo'); $('#lgSandi').value = 'demo12345'; Login.masuk(b.getAttribute('data-demo'), 'demo12345'); }; });
    window.addEventListener('online', function () { Shell.daring(true); }); window.addEventListener('offline', function () { Shell.daring(false); });
    document.addEventListener('visibilitychange', function () { if (document.visibilityState === 'visible' && Sesi.me && Router.cur) { var d = Halaman[Router.cur.id]; if (d && d.muat) d.muat({ arg: Router.cur.arg }).forEach(function (x) { var e = Data.c[Data.kunci(x[0], x[1])]; if (e && Date.now() - e.t > 60000) Data._jaringan(x[0], x[1], Data.kunci(x[0], x[1]), true); }); } });
    if (!Sesi.pulihkan()) return Login.tampil();
    var bootLama = Sesi.bootTersimpan();
    if (bootLama) {   // F5 tanpa menunggu server
      Sesi.terapkanBoot(bootLama); Data.pulihkanSesi(); mulaiApp();
      API.panggil('auth.boot', {}, { diam: true }).then(function (b) { if (hashData(b) !== hashData(bootLama)) { Sesi.terapkanBoot(b); Shell.gambar(); if (Router.cur) Shell.tandai(Router.cur.path); } }).catch(function (er) { if (er.code === 'AUTH_REQUIRED') Sesi.berakhir(er.message); });
    } else {
      $('#layarMasuk').classList.add('hidden'); $('#app').classList.remove('hidden'); $('#isi').innerHTML = '<div class="isi-hal">' + kerangka('dash') + '</div>';
      var r = Router.parse(), d = Halaman[r.id] || Halaman.beranda;
      (d.muat ? d.muat({ arg: r.arg }) : []).forEach(function (x) { Q(x[0], x[1]); });   // ikut tergabung dalam batch yang sama dengan boot
      Q('auth.boot', {}).then(function (b) { Sesi.terapkanBoot(b); mulaiApp(); }).catch(function (er) { if (er.code !== 'AUTH_REQUIRED') { $('#isi').innerHTML = '<div class="card kosong"><i class="bi bi-wifi-off"></i><b>Tidak dapat terhubung</b>' + esc(er.message) + '<br><br><button class="btn btn-p" onclick="location.reload()">Muat ulang</button></div>'; } });
    }
  }

  // ============================ PWA ============================
  if ('serviceWorker' in navigator && location.protocol === 'https:') window.addEventListener('load', function () { navigator.serviceWorker.register('./sw.js').catch(function () { }); });
  var promptPasang = null;
  window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); promptPasang = e; var b = $('#btnPasang'); if (b) b.classList.remove('hidden'); });
  document.addEventListener('click', function (e) { if (e.target.closest('#btnPasang') && promptPasang) { promptPasang.prompt(); promptPasang.userChoice.then(function () { promptPasang = null; $('#btnPasang').classList.add('hidden'); }); } });

  window.SIMONA = { API: API, Data: Data, Sesi: Sesi, Router: Router, DEMO: DEMO, versi: '2.5.0' };
  function siap() {
    if (!DEMO) return boot();
    var dasar = (document.currentScript && document.currentScript.src) || '', akar = './demo/';
    ['gas-sim.js', 'backend-bundle.js', 'data-demo.js', 'demo.js'].reduce(function (p, f) { return p.then(function () { return lazyScript(akar + f + '?v=' + (CFG.VERSI || '1')); }); }, Promise.resolve())
      .then(function () { return window.DemoServer.siapkan(); }).then(boot)
      .catch(function (er) { document.body.innerHTML = '<p style="padding:24px">Mode demo gagal dimuat: ' + esc(er.message) + '</p>'; });
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', siap); else siap();
})();
