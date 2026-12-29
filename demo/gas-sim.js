/* Simulator layanan Google Apps Script (untuk uji Node & mode demo di browser).
   Meniru SpreadsheetApp, CacheService (batas 100 KB), PropertiesService, LockService, Utilities, DriveApp, dll.
   Menghitung jumlah getValues/setValues agar anggaran kinerja bisa diuji. Tidak dipakai di produksi. */
(function (root) {
  'use strict';
  // ---------- SHA-256 & HMAC murni (sinkron) ----------
  function utf8(s) { var out = [], i, c; s = String(s); for (i = 0; i < s.length; i++) { c = s.charCodeAt(i); if (c >= 0xd800 && c < 0xdc00 && i + 1 < s.length) { c = 0x10000 + ((c - 0xd800) << 10) + (s.charCodeAt(++i) - 0xdc00); } if (c < 128) out.push(c); else if (c < 2048) out.push(192 | c >> 6, 128 | c & 63); else if (c < 65536) out.push(224 | c >> 12, 128 | c >> 6 & 63, 128 | c & 63); else out.push(240 | c >> 18, 128 | c >> 12 & 63, 128 | c >> 6 & 63, 128 | c & 63); } return out; }
  function fromUtf8(b) { var s = '', i = 0; b = b.map(function (x) { return x & 255; }); while (i < b.length) { var c = b[i++]; if (c < 128) s += String.fromCharCode(c); else if (c < 224) s += String.fromCharCode((c & 31) << 6 | b[i++] & 63); else if (c < 240) s += String.fromCharCode((c & 15) << 12 | (b[i++] & 63) << 6 | b[i++] & 63); else { var cp = (c & 7) << 18 | (b[i++] & 63) << 12 | (b[i++] & 63) << 6 | b[i++] & 63; cp -= 0x10000; s += String.fromCharCode(0xd800 + (cp >> 10), 0xdc00 + (cp & 1023)); } } return s; }
  var K = [0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174, 0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da, 0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967, 0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070, 0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
  function sha256(bytes) {
    var H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    var m = bytes.map(function (x) { return x & 255; }), l = m.length * 8; m.push(0x80); while (m.length % 64 !== 56) m.push(0);
    for (var i = 7; i >= 0; i--) m.push(i > 3 ? 0 : (l >>> (i * 8)) & 255);
    var w = new Array(64);
    for (var o = 0; o < m.length; o += 64) {
      for (var t = 0; t < 16; t++) w[t] = (m[o + t * 4] << 24) | (m[o + t * 4 + 1] << 16) | (m[o + t * 4 + 2] << 8) | m[o + t * 4 + 3];
      for (t = 16; t < 64; t++) { var a0 = w[t - 15], a1 = w[t - 2]; var s0 = ((a0 >>> 7) | (a0 << 25)) ^ ((a0 >>> 18) | (a0 << 14)) ^ (a0 >>> 3); var s1 = ((a1 >>> 17) | (a1 << 15)) ^ ((a1 >>> 19) | (a1 << 13)) ^ (a1 >>> 10); w[t] = (w[t - 16] + s0 + w[t - 7] + s1) | 0; }
      var a = H[0], b = H[1], c = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
      for (t = 0; t < 64; t++) { var S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7)); var ch = (e & f) ^ (~e & g); var t1 = (h + S1 + ch + K[t] + w[t]) | 0; var S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10)); var mj = (a & b) ^ (a & c) ^ (b & c); var t2 = (S0 + mj) | 0; h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0; }
      H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0; H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
    }
    var out = []; H.forEach(function (x) { out.push((x >>> 24) & 255, (x >>> 16) & 255, (x >>> 8) & 255, x & 255); }); return out;
  }
  function hmac(msg, key) { var k = key.slice(); if (k.length > 64) k = sha256(k); while (k.length < 64) k.push(0); var ip = k.map(function (x) { return x ^ 0x36; }), op = k.map(function (x) { return x ^ 0x5c; }); return sha256(op.concat(sha256(ip.concat(msg)))); }
  function signed(b) { return b.map(function (x) { x &= 255; return x > 127 ? x - 256 : x; }); }
  var B64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  function b64(bytes) { var s = '', i; bytes = bytes.map(function (x) { return x & 255; }); for (i = 0; i < bytes.length; i += 3) { var n = (bytes[i] << 16) | ((bytes[i + 1] || 0) << 8) | (bytes[i + 2] || 0); s += B64[n >> 18 & 63] + B64[n >> 12 & 63] + (i + 1 < bytes.length ? B64[n >> 6 & 63] : '=') + (i + 2 < bytes.length ? B64[n & 63] : '='); } return s; }
  function unb64(s) { s = String(s).replace(/-/g, '+').replace(/_/g, '/').replace(/[^A-Za-z0-9+/]/g, ''); var out = [], i, buf = 0, bits = 0; for (i = 0; i < s.length; i++) { buf = (buf << 6) | B64.indexOf(s[i]); bits += 6; if (bits >= 8) { bits -= 8; out.push((buf >> bits) & 255); } } return out; }
  function keBytes(x) { return typeof x === 'string' ? utf8(x) : x.map(function (b) { return b & 255; }); }
  function uuid() { var h = '0123456789abcdef', s = ''; for (var i = 0; i < 36; i++) s += [8, 13, 18, 23].indexOf(i) >= 0 ? '-' : i === 14 ? '4' : h[Math.random() * 16 | 0]; return s; }
  function salin(v) { return v instanceof Date ? new Date(v.getTime()) : v; }

  function buat(opsi) {
    opsi = opsi || {};
    var st = { sheets: {}, props: {}, cache: {}, drive: {}, idN: 1 }, hitung = { baca: 0, tulis: 0, eksekusi: 0 }, LOG = [];
    if (opsi.state) { var s0 = opsi.state; st.sheets = s0.sheets || {}; st.props = s0.props || {}; st.drive = s0.drive || {}; st.idN = s0.idN || 1; }
    /** opsi.ketat: tiru Google Sheets yang mengubah teks mirip angka/tanggal menjadi angka/Date bila sel tidak berformat teks (dan angka menjadi teks bila berformat teks). */
    function konversi(x, teks) {
      if (teks) return typeof x === 'number' ? String(x) : x;
      if (typeof x !== 'string') return x;
      if (/^-?\d+(\.\d+)?(e[+-]?\d+)?$/i.test(x) && isFinite(Number(x))) return Number(x);
      var m = x.match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? new Date(+m[1], m[2] - 1, +m[3]) : x;
    }
    function nid(p) { return (p || 'id') + (st.idN++) + uuid().slice(0, 8).replace(/-/g, ''); }

    // ---------- Spreadsheet ----------
    function Range(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
    Range.prototype.getValues = function () { hitung.baca++; var d = this.sh.d, out = []; for (var i = 0; i < this.nr; i++) { var row = d[this.r - 1 + i] || [], o = []; for (var j = 0; j < this.nc; j++) { var v = row[this.c - 1 + j]; o.push(v === undefined || v === null ? '' : salin(v)); } out.push(o); } return out; };
    Range.prototype.setValues = function (v) { hitung.tulis++; if (v.length !== this.nr || (v[0] && v[0].length !== this.nc)) throw new Error('Ukuran data tidak cocok dengan rentang (' + v.length + 'x' + (v[0] || []).length + ' vs ' + this.nr + 'x' + this.nc + ')'); var d = this.sh.d; for (var i = 0; i < this.nr; i++) { var ri = this.r - 1 + i; d[ri] = d[ri] || []; for (var j = 0; j < this.nc; j++) { var x = v[i][j]; if (typeof x === 'string' && x[0] === "'") x = x.slice(1); else if (opsi.ketat) x = konversi(x, (st.sheets[this.sh.ss.id][this.sh.name].teks || {})[this.c + j]); d[ri][this.c - 1 + j] = x; } } return this; };
    Range.prototype.clearContent = function () { var d = this.sh.d; for (var i = 0; i < this.nr; i++) { var row = d[this.r - 1 + i]; if (row) for (var j = 0; j < this.nc; j++) row[this.c - 1 + j] = ''; } return this; };
    Range.prototype.setNumberFormat = function (f) { var t = st.sheets[this.sh.ss.id][this.sh.name]; t.teks = t.teks || {}; for (var j = 0; j < this.nc; j++) t.teks[this.c + j] = f === '@' ? 1 : 0; return this; };
    ['setFontWeight', 'setBackground', 'setFontColor'].forEach(function (m) { Range.prototype[m] = function () { return this; }; });
    function Sheet(ss, name) { this.ss = ss; this.name = name; if (!st.sheets[ss.id][name]) st.sheets[ss.id][name] = { d: [], max: 1000 }; }
    Object.defineProperty(Sheet.prototype, 'd', { get: function () { return st.sheets[this.ss.id][this.name].d; } });
    Sheet.prototype.getName = function () { return this.name; };
    Sheet.prototype.setName = function (n) { var o = st.sheets[this.ss.id]; o[n] = o[this.name]; delete o[this.name]; this.name = n; return this; };
    Sheet.prototype.getLastRow = function () { var d = this.d; for (var i = d.length - 1; i >= 0; i--) if (d[i] && d[i].some(function (x) { return x !== '' && x != null; })) return i + 1; return 0; };
    Sheet.prototype.getLastColumn = function () { var m = 0; this.d.forEach(function (r) { if (r) for (var j = r.length - 1; j >= 0; j--) if (r[j] !== '' && r[j] != null) { m = Math.max(m, j + 1); break; } }); return m; };
    Sheet.prototype.getMaxRows = function () { return Math.max(st.sheets[this.ss.id][this.name].max, this.d.length); };
    Sheet.prototype.insertRowsAfter = function (a, n) { st.sheets[this.ss.id][this.name].max = this.getMaxRows() + n; return this; };
    Sheet.prototype.getMaxColumns = function () { return Math.max(st.sheets[this.ss.id][this.name].maxc || 26, this.getLastColumn()); };
    Sheet.prototype.insertColumnsAfter = function (a, n) { st.sheets[this.ss.id][this.name].maxc = this.getMaxColumns() + n; return this; };
    // Sama seperti Google Sheets: rentang di luar ukuran tab (bawaan 1000 baris x 26 kolom) ditolak.
    Sheet.prototype.getRange = function (r, c, nr, nc) { nr = nr || 1; nc = nc || 1; if (r < 1 || c < 1 || r + nr - 1 > this.getMaxRows() || c + nc - 1 > this.getMaxColumns()) throw new Error('The coordinates of the range are outside the dimensions of the sheet. (' + this.name + ' ' + [r, c, nr, nc] + ')'); return new Range(this, r, c, nr, nc); };
    Sheet.prototype.getDataRange = function () { return new Range(this, 1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); };
    Sheet.prototype.setFrozenRows = function () { return this; };
    function SS(id) { this.id = id; }
    SS.prototype.getId = function () { return this.id; };
    SS.prototype.getUrl = function () { return 'https://docs.google.com/spreadsheets/d/' + this.id + '/edit'; };
    SS.prototype.getSheetByName = function (n) { return st.sheets[this.id][n] ? new Sheet(this, n) : null; };
    SS.prototype.getSheets = function () { var s = this; return Object.keys(st.sheets[this.id]).map(function (n) { return new Sheet(s, n); }); };
    SS.prototype.insertSheet = function (n) { return new Sheet(this, n); };
    var SpreadsheetApp = {
      create: function (nama) { var id = nid('ss'); st.sheets[id] = {}; new Sheet(new SS(id), 'Sheet1'); st.drive[id] = { id: id, name: nama, folder: true === false, mime: 'application/vnd.google-apps.spreadsheet' }; return new SS(id); },
      openById: function (id) { if (!st.sheets[id]) throw new Error('Spreadsheet tidak ditemukan: ' + id); return new SS(id); }
    };

    // ---------- Cache ----------
    var BATAS = 100 * 1024;
    function cacheHidup(k) { var e = st.cache[k]; if (!e) return null; if (e.x < Date.now()) { delete st.cache[k]; return null; } return e.v; }
    var cacheObj = {
      get: function (k) { return cacheHidup(k); },
      getAll: function (ks) { var o = {}; ks.forEach(function (k) { var v = cacheHidup(k); if (v != null) o[k] = v; }); return o; },
      put: function (k, v, ttl) { v = String(v); if (v.length > BATAS) throw new Error('Argumen terlalu besar: value'); st.cache[k] = { v: v, x: Date.now() + (ttl || 600) * 1000 }; },
      putAll: function (m, ttl) { Object.keys(m).forEach(function (k) { cacheObj.put(k, m[k], ttl); }); },
      remove: function (k) { delete st.cache[k]; }, removeAll: function (ks) { ks.forEach(function (k) { delete st.cache[k]; }); }
    };
    var CacheService = { getScriptCache: function () { return cacheObj; } };
    // ---------- Properties ----------
    var propObj = {
      getProperty: function (k) { return st.props[k] === undefined ? null : st.props[k]; },
      setProperty: function (k, v) { st.props[k] = String(v); return propObj; },
      setProperties: function (o) { Object.keys(o).forEach(function (k) { st.props[k] = String(o[k]); }); return propObj; },
      getProperties: function () { return JSON.parse(JSON.stringify(st.props)); },
      deleteProperty: function (k) { delete st.props[k]; return propObj; }
    };
    var PropertiesService = { getScriptProperties: function () { return propObj; } };
    // ---------- Lock (non-reentrant) ----------
    var terkunci = false;
    var LockService = { getScriptLock: function () { var punya = false; return { tryLock: function () { if (terkunci) return false; terkunci = punya = true; return true; }, waitLock: function () { if (terkunci) throw new Error('Lock timeout'); terkunci = punya = true; }, releaseLock: function () { if (punya) { terkunci = false; punya = false; } }, hasLock: function () { return punya; } }; } };
    // ---------- Blob ----------
    function Blob(bytes, mime, name) { this.b = bytes || []; this.mime = mime || 'application/octet-stream'; this.name = name || ''; }
    Blob.prototype.getBytes = function () { return signed(this.b); };
    Blob.prototype.getDataAsString = function () { return fromUtf8(this.b); };
    Blob.prototype.getContentType = function () { return this.mime; };
    Blob.prototype.getName = function () { return this.name; };
    Blob.prototype.setName = function (n) { this.name = n; return this; };
    Blob.prototype.getAs = function (m) { if (m === 'application/pdf' && this.mime === 'text/html') return new Blob(this.b, 'text/html', this.name); return new Blob(this.b, m, this.name); }; // demo: PDF dikirim sebagai HTML siap cetak
    // ---------- Utilities ----------
    function pad(n) { return ('0' + n).slice(-2); }
    var Utilities = {
      DigestAlgorithm: { SHA_256: 'SHA_256', MD5: 'MD5' }, Charset: { UTF_8: 'UTF_8' },
      getUuid: uuid, sleep: function () { },
      computeDigest: function (alg, v) { return signed(sha256(keBytes(v))); },
      computeHmacSha256Signature: function (v, k) { return signed(hmac(keBytes(v), keBytes(k))); },
      base64Encode: function (x) { return b64(keBytes(x)); },
      base64EncodeWebSafe: function (x) { return b64(keBytes(x)).replace(/\+/g, '-').replace(/\//g, '_'); },
      base64Decode: function (s) { return signed(unb64(s)); }, base64DecodeWebSafe: function (s) { return signed(unb64(s)); },
      newBlob: function (d, mime, name) { return new Blob(typeof d === 'string' ? utf8(d) : (d || []).map(function (x) { return x & 255; }), mime, name); },
      formatDate: function (d, tz, f) {
        var t = new Date(d.getTime() + 7 * 3600e3), Y = t.getUTCFullYear(), M = t.getUTCMonth() + 1, D = t.getUTCDate(), h = t.getUTCHours(), m = t.getUTCMinutes(), s = t.getUTCSeconds();
        return f.replace(/'([^']*)'|yyyy|MM|dd|HH|mm|ss|M|d/g, function (x, lit) { if (lit !== undefined) return lit; return { yyyy: Y, MM: pad(M), dd: pad(D), HH: pad(h), mm: pad(m), ss: pad(s), M: M, d: D }[x]; });
      }
    };
    var Session = { getScriptTimeZone: function () { return 'Asia/Jakarta'; }, getEffectiveUser: function () { return { getEmail: function () { return opsi.email || 'admin@demo.polteknaker.id'; } }; } };
    var ContentService = { MimeType: { JSON: 'json' }, createTextOutput: function (s) { var o = { s: s, getContent: function () { return o.s; }, setMimeType: function () { return o; } }; return o; } };
    // ---------- Drive ----------
    function File(id) { this.id = id; }
    File.prototype.getId = function () { return this.id; };
    File.prototype.getUrl = function () { return 'https://drive.google.com/file/d/' + this.id + '/view'; };
    File.prototype.getName = function () { return st.drive[this.id].name; };
    File.prototype.getBlob = function () { var f = st.drive[this.id]; return new Blob(f.b ? unb64(f.b) : [], f.mime, f.name); };
    File.prototype.setTrashed = function () { delete st.drive[this.id]; return this; };
    File.prototype.moveTo = function (fd) { st.drive[this.id].parent = fd.id; return this; };
    function Folder(id) { this.id = id; }
    Folder.prototype.getId = function () { return this.id; };
    Folder.prototype.getUrl = function () { return 'https://drive.google.com/drive/folders/' + this.id; };
    Folder.prototype.getName = function () { return st.drive[this.id].name; };
    Folder.prototype.createFolder = function (n) { var id = nid('fd'); st.drive[id] = { id: id, name: n, folder: true, parent: this.id }; return new Folder(id); };
    Folder.prototype.getFoldersByName = function (n) { var me = this.id, l = Object.keys(st.drive).filter(function (k) { var f = st.drive[k]; return f.folder && f.parent === me && f.name === n; }), i = 0; return { hasNext: function () { return i < l.length; }, next: function () { return new Folder(l[i++]); } }; };
    Folder.prototype.createFile = function (blob) { var id = nid('fl'); st.drive[id] = { id: id, name: blob.name, mime: blob.mime, parent: this.id, b: b64(blob.b) }; return new File(id); };
    var DriveApp = {
      createFolder: function (n) { var id = nid('fd'); st.drive[id] = { id: id, name: n, folder: true }; return new Folder(id); },
      getFolderById: function (id) { if (!st.drive[id] || !st.drive[id].folder) throw new Error('Folder tidak ditemukan'); return new Folder(id); },
      getFileById: function (id) { if (!st.drive[id]) throw new Error('Berkas tidak ditemukan'); return new File(id); }
    };
    var EMAIL = [];
    var MailApp = { sendEmail: function (o) { EMAIL.push(o); }, getRemainingDailyQuota: function () { return 100; } };
    var UrlFetchApp = { fetch: function () { throw new Error('UrlFetch tidak tersedia di simulator'); } };
    var trig = [];
    var ScriptApp = { getProjectTriggers: function () { return trig.slice(); }, deleteTrigger: function (t) { trig = trig.filter(function (x) { return x !== t; }); }, newTrigger: function (fn) { var b = { timeBased: function () { return b; }, onMonthDay: function () { return b; }, atHour: function () { return b; }, inTimezone: function () { return b; }, everyMinutes: function () { return b; }, create: function () { var t = { getHandlerFunction: function () { return fn; } }; trig.push(t); return t; } }; return b; } };
    var Logger = { log: function (s) { LOG.push(String(s)); if (opsi.verbose) console.log('[GAS] ' + s); } };
    var cons = { log: function () { }, warn: function () { if (opsi.verbose) console.warn.apply(console, arguments); }, error: function () { if (opsi.verbose || opsi.tampilError) console.error.apply(console, arguments); } };

    return {
      globals: { SpreadsheetApp: SpreadsheetApp, CacheService: CacheService, PropertiesService: PropertiesService, LockService: LockService, Utilities: Utilities, Session: Session, ContentService: ContentService, DriveApp: DriveApp, MailApp: MailApp, UrlFetchApp: UrlFetchApp, ScriptApp: ScriptApp, Logger: Logger, console: cons },
      hitung: hitung, LOG: LOG, EMAIL: EMAIL, state: st,
      kosongkanCache: function () { st.cache = {}; },
      simpanState: function (tanpaBerkas) { var d = st.drive; if (tanpaBerkas) { d = {}; Object.keys(st.drive).forEach(function (k) { var f = st.drive[k], c = {}; for (var x in f) if (x !== 'b' || f.b.length < 400000) c[x] = f[x]; d[k] = c; }); } return JSON.stringify({ sheets: st.sheets, props: st.props, drive: d, idN: st.idN }); }
    };
  }
  var api = { buat: buat, sha256: sha256 };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.GasSim = api;
})(this);
