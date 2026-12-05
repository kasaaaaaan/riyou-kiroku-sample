/**
 * GASの代わり（ブラウザ・Node用）
 * gas/Code.gs を書きかえずに動かすため、使っている分だけ SpreadsheetApp・DriveApp などを再現する。
 * データは store（ブラウザでは localStorage）に保存する。
 * shortcut: 時刻は日本時間（+9時間）固定。夏時間のある地域では使わない前提。
 */
(function (root) {
  function makeGasRuntime(store, who) {
    const getJ = k => { const v = store.get(k); return v ? JSON.parse(v) : null; };
    const setJ = (k, v) => store.set(k, JSON.stringify(v));

    /* ---------- スプレッドシート ---------- */
    const sheets = {};
    const saveSheets = () => { const o = {}; Object.keys(sheets).forEach(n => { o[n] = sheets[n].d; }); setJ('nk_sheets', o); };
    const cell = x => x == null ? '' : x === true ? 'TRUE' : x === false ? 'FALSE' : String(x);
    function Sheet(d) { this.d = d || []; }
    Sheet.prototype = {
      getDataRange() { const d = this.d; return { getDisplayValues: () => d.length ? d.map(r => r.map(cell)) : [[]] }; },
      getRange(r, c) {
        const me = this;
        const grow = n => { while (me.d.length < n) me.d.push([]); };
        return {
          setValues(v) { v.forEach((row, i) => { grow(r + i); row.forEach((x, j) => { me.d[r - 1 + i][c - 1 + j] = cell(x); }); }); saveSheets(); return this; },
          setValue(x) { grow(r); me.d[r - 1][c - 1] = cell(x); saveSheets(); return this; },
          setNumberFormat() { return this; }, setFontWeight() { return this; }
        };
      },
      getLastRow() { return this.d.length; },
      appendRow(r) { this.d.push(r.map(cell)); saveSheets(); },
      setFrozenRows() {}, getMaxRows() { return 1000; }
    };
    const saved = getJ('nk_sheets') || {};
    Object.keys(saved).forEach(n => { sheets[n] = new Sheet(saved[n]); });
    const SpreadsheetApp = { getActive: () => ({
      getSheetByName: n => sheets[n] || null,
      insertSheet: n => { sheets[n] = new Sheet(); saveSheets(); return sheets[n]; }
    }) };

    /* ---------- Utilities ---------- */
    const p2 = n => String(n).padStart(2, '0');
    const utf8 = s => Array.from(unescape(encodeURIComponent(s)), ch => ch.charCodeAt(0));
    const Utilities = {
      DigestAlgorithm: { SHA_256: 'SHA_256' }, Charset: { UTF_8: 'UTF_8' },
      formatDate(d, tz, f) {
        const t = new Date(d.getTime() + 9 * 3600e3);
        return f.replace('yyyy', t.getUTCFullYear()).replace('MM', p2(t.getUTCMonth() + 1)).replace('dd', p2(t.getUTCDate()))
          .replace('HH', p2(t.getUTCHours())).replace('mm', p2(t.getUTCMinutes())).replace('ss', p2(t.getUTCSeconds()));
      },
      getUuid: () => (root.crypto && root.crypto.randomUUID) ? root.crypto.randomUUID()
        : 'xxxxxxxx-xxxx'.replace(/x/g, () => (Math.random() * 16 | 0).toString(16)),
      // GASと同じく -128〜127 の数の配列で返す
      computeDigest: (alg, text) => sha256(utf8(text)).map(b => b > 127 ? b - 256 : b),
      base64Decode: b64 => Array.from(atob(b64), ch => ch.charCodeAt(0)),
      base64Encode: bytes => btoa(bytes.map(b => String.fromCharCode(b & 255)).join('')),
      newBlob: (bytes, type, name) => ({ bytes: bytes, type: type, name: name, getBytes: () => bytes })
    };

    /* ---------- ドライブ（画像は store に base64 で置く） ---------- */
    const folder = id => ({
      getId: () => id,
      createFile(blob) {
        const fid = 'local-' + Utilities.getUuid().slice(0, 12);
        setJ('nk_file_' + fid, { folder: id, name: blob.name, type: blob.type, b64: Utilities.base64Encode(blob.bytes) });
        return { getId: () => fid };
      }
    });
    const DriveApp = {
      createFolder: () => folder('local-folder'),
      getFolderById: id => folder(id),
      getFileById(id) {
        const f = getJ('nk_file_' + id);
        if (!f) throw new Error('ファイルが見つかりません: ' + id);
        return { getBlob: () => ({ getBytes: () => Utilities.base64Decode(f.b64) }) };
      }
    };

    const props = getJ('nk_props') || {};
    return {
      SpreadsheetApp, Utilities, DriveApp,
      PropertiesService: { getScriptProperties: () => ({
        getProperty: k => props[k] || null,
        setProperty: (k, v) => { props[k] = v; setJ('nk_props', props); }
      }) },
      LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
      Session: { getActiveUser: () => ({ getEmail: () => who() }) },
      _sheets: sheets
    };
  }

  /* SHA-256（同期で計算する必要があるため自前。テストでNodeのcryptoと照合している） */
  const K = [0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3,
    0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174, 0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967, 0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13,
    0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208,
    0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
  function sha256(bytes) {
    const m = bytes.slice(), bitLen = bytes.length * 8;
    m.push(0x80);
    while (m.length % 64 !== 56) m.push(0);
    for (let i = 7; i >= 0; i--) m.push(i >= 4 ? 0 : (bitLen >>> (i * 8)) & 255);
    const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    const r = (x, n) => (x >>> n) | (x << (32 - n));
    const w = new Array(64);
    for (let o = 0; o < m.length; o += 64) {
      for (let i = 0; i < 16; i++) w[i] = (m[o + i * 4] << 24) | (m[o + i * 4 + 1] << 16) | (m[o + i * 4 + 2] << 8) | m[o + i * 4 + 3];
      for (let i = 16; i < 64; i++) {
        const s0 = r(w[i - 15], 7) ^ r(w[i - 15], 18) ^ (w[i - 15] >>> 3), s1 = r(w[i - 2], 17) ^ r(w[i - 2], 19) ^ (w[i - 2] >>> 10);
        w[i] = (w[i - 16] + s0 + w[i - 7] + s1) | 0;
      }
      let [a, b, c, d, e, f, g, h] = H;
      for (let i = 0; i < 64; i++) {
        const t1 = (h + (r(e, 6) ^ r(e, 11) ^ r(e, 25)) + ((e & f) ^ (~e & g)) + K[i] + w[i]) | 0;
        const t2 = ((r(a, 2) ^ r(a, 13) ^ r(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
      H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
    }
    const out = [];
    H.forEach(x => { for (let i = 3; i >= 0; i--) out.push((x >>> (i * 8)) & 255); });
    return out;
  }

  root.makeGasRuntime = makeGasRuntime;
  if (typeof module !== 'undefined') module.exports = { makeGasRuntime, sha256 };
})(typeof window !== 'undefined' ? window : globalThis);
