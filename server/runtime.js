/* =====================================================================
 * 마을NOTE — Cloudflare 런타임
 * Code.gs(구글 Apps Script 서버 코드)를 거의 그대로 돌리기 위해
 * SpreadsheetApp · PropertiesService · CacheService · LockService · Utilities 를
 * Cloudflare Durable Object 저장소 위에 흉내 낸다.
 * 데이터는 '시트(표)' 모양 그대로 메모리에 두고, 바뀐 시트만 저장소에 다시 쓴다.
 * ===================================================================== */

/* ---------- 상태 (Durable Object 하나에 하나) ---------- */
const __RT = {
  books: null,        // { id: { id, name, sheets: [Sheet] } }
  props: null,        // { key: string }
  dirtyProps: new Set(),
  deletedProps: new Set(),
  metaDirty: false,
  seq: 0,
};

function __newUid() { return 's' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }

/* ---------- 날짜 형식 (Asia/Seoul) ---------- */
const __fmtCache = {};
function __parts(d, tz) {
  tz = tz || 'Asia/Seoul';
  const f = __fmtCache[tz] || (__fmtCache[tz] = new Intl.DateTimeFormat('en-US', {
    timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23',
  }));
  const o = {};
  f.formatToParts(d).forEach(p => { o[p.type] = p.value; });
  if (o.hour === '24') o.hour = '00';
  return o;
}
function __formatDate(d, tz, fmt) {
  if (!(d instanceof Date)) d = new Date(d);
  const p = __parts(d, tz);
  return String(fmt).replace(/yyyy|yy|MM|dd|HH|mm|ss|M|d/g, t => ({
    yyyy: p.year, yy: p.year.slice(2), MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, ss: p.second,
    M: String(+p.month), d: String(+p.day),
  })[t]);
}

/* ---------- SHA-256 (동기) ---------- */
function __sha256(str) {
  const bytes = new TextEncoder().encode(str);
  const K = [0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174, 0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da, 0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967, 0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070, 0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
  const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
  const l = bytes.length, nBlocks = ((l + 9 + 63) >> 6);
  const m = new Uint8Array(nBlocks * 64); m.set(bytes); m[l] = 0x80;
  const bits = l * 8, dv = new DataView(m.buffer);
  dv.setUint32(m.length - 4, bits >>> 0); dv.setUint32(m.length - 8, Math.floor(bits / 4294967296));
  const w = new Uint32Array(64);
  for (let b = 0; b < nBlocks; b++) {
    for (let i = 0; i < 16; i++) w[i] = dv.getUint32(b * 64 + i * 4);
    for (let i = 16; i < 64; i++) {
      const x = w[i - 15], y = w[i - 2];
      const s0 = ((x >>> 7) | (x << 25)) ^ ((x >>> 18) | (x << 14)) ^ (x >>> 3);
      const s1 = ((y >>> 17) | (y << 15)) ^ ((y >>> 19) | (y << 13)) ^ (y >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }
    let [a, bb, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) {
      const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
      const ch = (e & f) ^ (~e & g);
      const t1 = (h + S1 + ch + K[i] + w[i]) >>> 0;
      const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
      const mj = (a & bb) ^ (a & c) ^ (bb & c);
      const t2 = (S0 + mj) >>> 0;
      h = g; g = f; f = e; e = (d + t1) >>> 0; d = c; c = bb; bb = a; a = (t1 + t2) >>> 0;
    }
    H[0] = (H[0] + a) >>> 0; H[1] = (H[1] + bb) >>> 0; H[2] = (H[2] + c) >>> 0; H[3] = (H[3] + d) >>> 0;
    H[4] = (H[4] + e) >>> 0; H[5] = (H[5] + f) >>> 0; H[6] = (H[6] + g) >>> 0; H[7] = (H[7] + h) >>> 0;
  }
  const out = [];
  H.forEach(v => { out.push((v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255); });
  return out.map(b => (b > 127 ? b - 256 : b));   // Apps Script처럼 -128~127 바이트
}
function __b64(bytes) {
  let s = '';
  bytes.forEach(b => { s += String.fromCharCode(b & 255); });
  return btoa(s);
}

/* ---------- 시트 ---------- */
function __cellOut(v) {
  if (v instanceof Date) return __formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  if (v === undefined || v === null) return '';
  return v;
}
class Sheet {
  constructor(name, data, uid) { this.name = name; this.data = data || []; this.uid = uid || __newUid(); this.dirty = false; }
  _touch() { this.dirty = true; }
  getName() { return this.name; }
  setName(n) { this.name = n; __RT.metaDirty = true; return this; }
  getSheetId() { return this.uid; }
  getLastRow() { let n = this.data.length; while (n && !(this.data[n - 1] || []).some(v => v !== '' && v != null)) n--; return n; }
  getLastColumn() { return this.data.reduce((m, r) => Math.max(m, (r || []).length), 0); }
  getMaxRows() { return Math.max(1000, this.data.length); }
  getMaxColumns() { return Math.max(26, this.getLastColumn()); }
  appendRow(row) { this.data.length = this.getLastRow(); this.data.push(row.map(__cellOut)); this._touch(); return this; }
  deleteRows(start, n) { this.data.splice(start - 1, n); this._touch(); return this; }
  deleteRow(r) { return this.deleteRows(r, 1); }
  insertRowsAfter(r, n) { this.data.splice(r, 0, ...Array.from({ length: n }, () => [])); this._touch(); return this; }
  insertRowBefore(r) { this.data.splice(r - 1, 0, []); this._touch(); return this; }
  insertRowsBefore(r, n) { this.data.splice(r - 1, 0, ...Array.from({ length: n }, () => [])); this._touch(); return this; }
  deleteColumns(c, n) { this.data.forEach(r => r && r.splice(c - 1, n)); this._touch(); return this; }
  insertColumnsAfter(c, n) { this.data.forEach(r => r && r.splice(c, 0, ...Array(n).fill(''))); this._touch(); return this; }
  insertColumnBefore(c) { this.data.forEach(r => r && r.splice(c - 1, 0, '')); this._touch(); return this; }
  insertColumnAfter(c) { return this.insertColumnsAfter(c, 1); }
  clear() { this.data = []; this._touch(); return this; }
  clearContents() { return this.clear(); }
  getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  getRange(r, c, nr, nc) {
    if (typeof r === 'string') return __a1Range(this, r);
    return __rangeP(new Range(this, r, c, nr || 1, nc || 1));
  }
  createTextFinder(text) { return __textFinder(this, text); }
  setFrozenRows() { return this; } setColumnWidth() { return this; } setColumnWidths() { return this; }
  autoResizeColumns() { return this; } hideColumns() { return this; } setTabColor() { return this; }
  protect() { return __chainSelf({}); } activate() { return this; } showSheet() { return this; } hideSheet() { return this; }
  getParent() { return __bookOfSheet(this); }
}
class Range {
  constructor(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  setValues(vals) {
    const sh = this.sh;
    for (let i = 0; i < this.nr; i++) {
      while (sh.data.length < this.r + i) sh.data.push([]);
      const row = sh.data[this.r + i - 1] || (sh.data[this.r + i - 1] = []);
      for (let j = 0; j < this.nc; j++) row[this.c + j - 1] = __cellOut(vals[i][j]);
    }
    sh._touch(); return this.__p || this;
  }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = this.sh.data[this.r + i - 1] || [], o = [];
      for (let j = 0; j < this.nc; j++) { const v = row[this.c + j - 1]; o.push(v === undefined || v === null ? '' : v); }
      out.push(o);
    }
    return out;
  }
  getDisplayValues() { return this.getValues().map(r => r.map(v => String(v))); }
  setValue(v) { return this.setValues([[v]]); }
  getValue() { return this.getValues()[0][0]; }
  clearContent() { return this.setValues(Array.from({ length: this.nr }, () => Array(this.nc).fill(''))); }
  clear() { return this.clearContent(); }
  getRow() { return this.r; } getColumn() { return this.c; } getNumRows() { return this.nr; } getNumColumns() { return this.nc; }
  getLastRow() { return this.r + this.nr - 1; }
  getSheet() { return this.sh; }
  sort(spec) {
    // sort({column, ascending}) 또는 [{...}] 또는 열 번호
    const specs = (Array.isArray(spec) ? spec : [spec]).map(s => (typeof s === 'number' ? { column: s, ascending: true } : s));
    const rows = this.getValues();
    rows.sort((a, b) => {
      for (const s of specs) {
        const k = s.column - this.c, x = a[k], y = b[k];
        if (x === y) continue;
        const cmp = (typeof x === 'number' && typeof y === 'number') ? x - y : String(x).localeCompare(String(y));
        if (cmp) return s.ascending === false ? -cmp : cmp;
      }
      return 0;
    });
    return this.setValues(rows);
  }
}
function __rangeP(rg) { const p = __chainSelf(rg); rg.__p = p; return p; }
function __chainSelf(o) {
  const p = new Proxy(o, { get: (t, k) => (k in t ? (typeof t[k] === 'function' ? t[k].bind(t) : t[k]) : k === 'then' ? undefined : () => p) });
  return p;
}
function __colNum(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function __a1Range(sh, a1) {
  // 'A:B' 같은 열 범위 → 서식 지정용 (값은 다루지 않음)
  const m = /^([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?$/i.exec(a1);
  if (!m) return __chainSelf({});
  const c1 = __colNum(m[1]), r1 = m[2] ? +m[2] : 1, c2 = m[3] ? __colNum(m[3]) : c1, r2 = m[4] ? +m[4] : (m[2] ? +m[2] : Math.max(1, sh.getLastRow()));
  return __rangeP(new Range(sh, r1, c1, Math.max(1, r2 - r1 + 1), c2 - c1 + 1));
}
function __textFinder(sh, text) {
  let whole = false;
  const f = {
    matchEntireCell(b) { whole = !!b; return f; }, matchCase() { return f; }, useRegularExpression() { return f; },
    replaceAllWith(rep) {
      let n = 0;
      sh.data.forEach(row => row && row.forEach((v, j) => {
        const s = String(v == null ? '' : v);
        if (whole ? s === text : s.indexOf(text) >= 0) { row[j] = whole ? rep : s.split(text).join(rep); n++; }
      }));
      if (n) sh._touch();
      return n;
    },
    findAll() { return []; }, findNext() { return null; },
  };
  return f;
}

/* ---------- 스프레드시트(파일) ---------- */
function __bookOfSheet(sh) {
  for (const id in __RT.books) if (__RT.books[id].sheets.indexOf(sh) >= 0) return __bookApi(__RT.books[id]);
  return null;
}
function __bookApi(b) {
  return {
    getId: () => b.id,
    getUrl: () => '',
    getName: () => b.name,
    rename(n) { b.name = n; __RT.metaDirty = true; },
    getSheetByName: n => b.sheets.find(s => s.name === n) || null,
    insertSheet(n) { const s = new Sheet(n || '시트' + (b.sheets.length + 1)); s.dirty = true; b.sheets.push(s); __RT.metaDirty = true; return s; },
    getSheets: () => b.sheets.slice(),
    deleteSheet(s) { const i = b.sheets.indexOf(s); if (i >= 0) { b.sheets.splice(i, 1); __RT.metaDirty = true; } },
    getActiveSheet: () => b.sheets[0], setActiveSheet: s => s,
    getSpreadsheetTimeZone: () => 'Asia/Seoul',
    addEditor() {}, getEditors: () => [], removeEditor() {},
  };
}
function __newBook(name, extra) {
  const id = 'B' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  const b = Object.assign({ id, name, sheets: [] }, extra || {});
  __RT.books[id] = b; __RT.metaDirty = true;
  return b;
}

/* ---------- Apps Script 서비스 흉내 ---------- */
const SpreadsheetApp = {
  getActive: () => __bookApi(__RT.books.ACTIVE),
  getActiveSpreadsheet: () => __bookApi(__RT.books.ACTIVE),
  flush() {},
  create(name) { const b = __newBook(name); const s = new Sheet('Sheet1'); s.dirty = true; b.sheets.push(s); return __bookApi(b); },
  openById(id) { const b = __RT.books[id]; if (!b) throw new Error('없는 스프레드시트예요.'); return __bookApi(b); },
  newDataValidation: () => __chainSelf({ build: () => ({}) }),
  DataValidationCriteria: {},
};
const PropertiesService = {
  getScriptProperties: () => ({
    getProperty: k => (Object.prototype.hasOwnProperty.call(__RT.props, k) ? __RT.props[k] : null),
    setProperty(k, v) { __RT.props[k] = String(v); __RT.dirtyProps.add(k); __RT.deletedProps.delete(k); return this; },
    deleteProperty(k) { delete __RT.props[k]; __RT.deletedProps.add(k); __RT.dirtyProps.delete(k); return this; },
    getProperties: () => Object.assign({}, __RT.props),
    getKeys: () => Object.keys(__RT.props),
    setProperties(o) { Object.keys(o).forEach(k => this.setProperty(k, o[k])); return this; },
  }),
};
// 캐시: Durable Object가 깨어 있는 동안 메모리에 둔다 (Apps Script 캐시와 같은 방식으로 쓰이고 지워진다)
const __CACHE = new Map();
const __cacheApi = {
  get(k) { const e = __CACHE.get(k); if (!e) return null; if (e.exp < Date.now()) { __CACHE.delete(k); return null; } return e.v; },
  put(k, v, sec) { __CACHE.set(k, { v: String(v), exp: Date.now() + (sec || 600) * 1000 }); },
  remove(k) { __CACHE.delete(k); },
  removeAll(ks) { (ks || []).forEach(k => __CACHE.delete(k)); },
  getAll(ks) { const o = {}; (ks || []).forEach(k => { const v = __cacheApi.get(k); if (v != null) o[k] = v; }); return o; },
  putAll(o, sec) { Object.keys(o || {}).forEach(k => __cacheApi.put(k, o[k], sec)); },
};
const CacheService = { getScriptCache: () => __cacheApi };
// Durable Object는 요청을 하나씩 처리하므로 잠금이 필요 없다
const LockService = { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {}, hasLock: () => true }) };
const Utilities = {
  formatDate: (d, tz, f) => __formatDate(d, tz, f),
  getUuid: () => crypto.randomUUID(),
  computeDigest: (alg, s) => __sha256(String(s)),
  base64Encode: b => (Array.isArray(b) ? __b64(b) : btoa(unescape(encodeURIComponent(String(b))))),
  base64EncodeWebSafe: b => Utilities.base64Encode(b).replace(/\+/g, '-').replace(/\//g, '_'),
  DigestAlgorithm: { SHA_256: 'SHA_256' }, Charset: { UTF_8: 'UTF_8' },
  sleep() {},
};
const DriveApp = {
  // 백업: 지금 데이터를 통째로 복사해 '백업' 파일로 보관한다 (관리 → 데이터 편집에서 볼 수 있음)
  getFileById(id) {
    return {
      getId: () => id, getUrl: () => '', getName: () => id,
      makeCopy(name) {
        const src = __RT.books[id === 'ACTIVE' || !__RT.books[id] ? 'ACTIVE' : id];
        const b = __newBook(name, { backup: true, at: __formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') });
        src.sheets.forEach(s => { const c = new Sheet(s.name, JSON.parse(JSON.stringify(s.data))); c.dirty = true; b.sheets.push(c); });
        return { getId: () => b.id, getUrl: () => '#backups', getName: () => name };
      },
      moveTo() {}, setTrashed() {}, getParents: () => ({ hasNext: () => false }),
    };
  },
  getFoldersByName: () => ({ hasNext: () => false, next: () => null }),
  createFolder: () => ({ getId: () => 'F', getUrl: () => '', createFile: () => ({ getUrl: () => '' }), addFile() {} }),
  getRootFolder: () => ({}),
};
const Session = { getScriptTimeZone: () => 'Asia/Seoul', getActiveUser: () => ({ getEmail: () => '' }), getEffectiveUser: () => ({ getEmail: () => '' }) };
const ScriptApp = { getProjectTriggers: () => [], deleteTrigger() {}, newTrigger: () => __chainSelf({}), getOAuthToken: () => '', getService: () => ({ getUrl: () => '' }) };
const HtmlService = { XFrameOptionsMode: {}, createHtmlOutputFromFile: () => __chainSelf({}) };
const UrlFetchApp = { fetch() { throw new Error('이 기능은 Cloudflare 버전에서 쓰지 않아요.'); } };
const Logger = { log() {} };
const MimeType = {};
