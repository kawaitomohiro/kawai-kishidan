// KAWAI騎士団 Web版：google.script.run の かわり（この端末の localStorage に きろくする）
//   おうち版の サーバーの 関数（server_web.js＝extract_server.js で 取り出した 物）を そのまま ブラウザで 動かす。
//   シートは 表（2次元の配列）として localStorage に 入れる。管理・先生の 関数は 入っていない。
(function () {
  'use strict';
  var DB_KEY = 'kk_web_db_v1';
  var LOG_KEEP = 300;               // プレイログは だれも 読まないので さいごの 300回 だけ のこす（容量）

  // ---------- SHA-256（同期・GAS の computeDigest と同じ 符号つきバイト列） ----------
  function sha256Bytes(str) {
    var K = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
    var bytes = Array.from(new TextEncoder().encode(String(str)));
    var bitLen = bytes.length * 8;
    bytes.push(0x80);
    while (bytes.length % 64 !== 56) bytes.push(0);
    for (var s = 7; s >= 0; s--) bytes.push(s >= 4 ? 0 : (bitLen >>> (s * 8)) & 0xff);
    var H = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
    var W = new Array(64);
    function r(x, n) { return (x >>> n) | (x << (32 - n)); }
    for (var i = 0; i < bytes.length; i += 64) {
      for (var t = 0; t < 16; t++) W[t] = (bytes[i + t * 4] << 24) | (bytes[i + t * 4 + 1] << 16) | (bytes[i + t * 4 + 2] << 8) | bytes[i + t * 4 + 3];
      for (t = 16; t < 64; t++) {
        var s0 = r(W[t - 15], 7) ^ r(W[t - 15], 18) ^ (W[t - 15] >>> 3);
        var s1 = r(W[t - 2], 17) ^ r(W[t - 2], 19) ^ (W[t - 2] >>> 10);
        W[t] = (W[t - 16] + s0 + W[t - 7] + s1) | 0;
      }
      var a = H[0], b = H[1], c = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
      for (t = 0; t < 64; t++) {
        var S1 = r(e, 6) ^ r(e, 11) ^ r(e, 25), ch = (e & f) ^ (~e & g);
        var t1 = (h + S1 + ch + K[t] + W[t]) | 0;
        var S0 = r(a, 2) ^ r(a, 13) ^ r(a, 22), mj = (a & b) ^ (a & c) ^ (b & c);
        var t2 = (S0 + mj) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
      H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
    }
    var out = [];
    H.forEach(function (x) { for (var k = 3; k >= 0; k--) { var v = (x >>> (k * 8)) & 0xff; out.push(v > 127 ? v - 256 : v); } });
    return out;
  }

  // ---------- シート（2次元の配列）と 保存 ----------
  function revive(k, v) { return (v && typeof v === 'object' && typeof v.$d === 'string') ? new Date(v.$d) : v; }
  function load() {
    try { var raw = localStorage.getItem(DB_KEY); if (raw) return JSON.parse(raw, revive) || {}; } catch (e) {}
    return {};
  }
  var DB = load();   // { シート名: [[...], ...] }
  function save() {
    try {
      var log = DB['プレイログ'];
      if (log && log.length > LOG_KEEP + 1) DB['プレイログ'] = [log[0]].concat(log.slice(log.length - LOG_KEEP));
      var s = JSON.stringify(DB, function (k, v) { return (this[k] instanceof Date) ? { $d: this[k].toISOString() } : v; });
      localStorage.setItem(DB_KEY, s);
      return true;
    } catch (e) { return false; }
  }
  var chain = function () { return new Proxy(function () {}, { get: function (t, k) { return k === 'then' ? undefined : chain(); }, apply: function () { return chain(); } }); };
  function mkSheet(name) {
    var rows = function () { return DB[name]; };
    var sh = {
      getName: function () { return name; },
      getDataRange: function () {
        return { getValues: function () {
          var R = rows(); var w = 1; R.forEach(function (r) { if (r.length > w) w = r.length; });
          return (R.length ? R : [[]]).map(function (r) { var c = r.slice(); while (c.length < w) c.push(''); return c; });
        } };
      },
      getRange: function (a, b, h, w) {
        if (typeof a === 'string') return chain();
        var R = rows();
        var base = {
          getValue: function () { var v = (R[a - 1] || [])[b - 1]; return v == null ? '' : v; },
          setValue: function (v) { while (R.length < a) R.push([]); while (R[a - 1].length < b - 1) R[a - 1].push(''); R[a - 1][b - 1] = v; return base; },
          getValues: function () { var out = []; for (var i = 0; i < (h || 1); i++) { var r = R[a - 1 + i] || []; var o = []; for (var j = 0; j < (w || 1); j++) o.push(r[b - 1 + j] == null ? '' : r[b - 1 + j]); out.push(o); } return out; },
          setValues: function (vs) { vs.forEach(function (r, i) { while (R.length < a + i) R.push([]); var row = R[a - 1 + i]; while (row.length < b - 1) row.push(''); r.forEach(function (v, j) { row[b - 1 + j] = v; }); }); return base; },
        };
        return new Proxy(base, { get: function (t, k) { return (k in t) ? t[k] : function () { return base; }; } });
      },
      appendRow: function (r) { rows().push(r.slice()); },
      getLastRow: function () { return rows().length; },
      getLastColumn: function () { var m = 0; rows().forEach(function (r) { if (r.length > m) m = r.length; }); return m; },
      getMaxColumns: function () { return 30; }, getMaxRows: function () { return 100000; },
    };
    return new Proxy(sh, { get: function (t, k) { return (k in t) ? t[k] : function () { return chain(); }; } });
  }
  var ss = new Proxy({
    getSheetByName: function (n) { return DB[n] ? mkSheet(n) : null; },
    insertSheet: function (n) { DB[n] = DB[n] || []; return mkSheet(n); },
    getSheets: function () { return Object.keys(DB).map(mkSheet); },
    deleteSheet: function (s) { delete DB[s.getName()]; },
  }, { get: function (t, k) { return (k in t) ? t[k] : function () { return chain(); }; } });

  var CACHE = {};   // あいことばの まちがい回数（ひらいている 間だけ）
  var ENV = {
    SpreadsheetApp: { getActiveSpreadsheet: function () { return ss; } },
    LockService: { getScriptLock: function () { return { waitLock: function () {}, tryLock: function () { return true; }, releaseLock: function () {} }; } },
    CacheService: { getScriptCache: function () { return {
      get: function (k) { var e = CACHE[k]; if (!e) return null; if (e.t < Date.now()) { delete CACHE[k]; return null; } return e.v; },
      put: function (k, v, sec) { CACHE[k] = { v: String(v), t: Date.now() + (sec || 600) * 1000 }; },
      remove: function (k) { delete CACHE[k]; } }; } },
    PropertiesService: { getScriptProperties: function () { return { getProperty: function () { return null; }, setProperty: function () {} }; } },
    Utilities: {
      formatDate: function (d, tz, f) {
        var p = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Tokyo', year: 'numeric', month: 'numeric', day: 'numeric' }).formatToParts(d);
        var o = {}; p.forEach(function (x) { o[x.type] = x.value; });
        var y = o.year, m = Number(o.month), dd = Number(o.day);
        if (f === 'yyyy-MM-dd') return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + dd).slice(-2);
        if (f === 'M-d') return m + '-' + dd;
        return y + '-' + m + '-' + dd;
      },
      computeDigest: function (alg, s) { return sha256Bytes(s); },
      DigestAlgorithm: { SHA_256: 'sha256' },
      getUuid: function () {
        if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
        var a = new Uint8Array(16); crypto.getRandomValues(a);
        return Array.from(a).map(function (b) { return ('0' + b.toString(16)).slice(-2); }).join('');
      },
    },
    Session: { getScriptTimeZone: function () { return 'Asia/Tokyo'; } },
  };
  var SERVER = window.__KK_SERVER__(ENV);   // server_web.js を build で 関数に つつんで 先に 置く
  delete window.__KK_SERVER__;

  function plain(v) { return v === undefined ? null : JSON.parse(JSON.stringify(v)); }
  function runner(ok, ng) {
    return new Proxy({}, {
      get: function (t, k) {
        if (k === 'withSuccessHandler') return function (f) { return runner(f, ng); };
        if (k === 'withFailureHandler') return function (f) { return runner(ok, f); };
        if (k === 'withUserObject') return function () { return runner(ok, ng); };
        if (typeof SERVER[k] !== 'function') return undefined;
        return function () {
          var args = plain(Array.prototype.slice.call(arguments));
          setTimeout(function () {
            var res, err = null;
            try { res = plain(SERVER[k].apply(null, args || [])); } catch (e) { err = e; }
            if (!err && !save()) err = new Error('この端末に 保存できませんでした（容量がいっぱい か、保存が 止められています）');
            if (err) { if (ng) ng(err); return; }
            if (ok) ok(res);
          }, 30);
        };
      },
    });
  }
  window.google = { script: { run: runner(null, null) } };
  window.__KK_WEB__ = { DB_KEY: DB_KEY, db: function () { return DB; } };
})();
