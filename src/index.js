// 자동 생성 파일 — server/ 폴더의 runtime.js + Code.gs + tail.js 를 합친 것 (node tools/build.mjs)
import { DurableObject } from 'cloudflare:workers';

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
  openById(id) { const b = __RT.books[id]; if (!b) throw new Error('없는 스프레드시트입니다.'); return __bookApi(b); },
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
        if (src === __RT.books.ACTIVE) {   // 출석 시트 백업 = 전체 백업 (기도제목 · 설정까지 함께)
          const fb = __fullSnapshot(name);
          return { getId: () => fb.id, getUrl: () => '#backups', getName: () => name };
        }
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
const UrlFetchApp = { fetch() { throw new Error('이 기능은 Cloudflare 버전에서 쓰지 않습니다.'); } };
const Logger = { log() {} };
const MimeType = {};


/* ===================== Code.gs ===================== */
/**
 * 2027 청년교구 마을NOTE — Google Apps Script 서버 코드
 * 구조: 청년교구(청년명단) > 공동체 > 마을
 * 시트: 계정 / 청년명단 / 마을원 / 출석 / 주간기록 / 공지
 */
const DEFAULT_YEAR = 2027;
/** 앱이 쓰는 연도 — 관리자가 [관리] 탭에서 바꿀 수 있다 (스크립트 속성 'year') */
function yearOf_() {
  if (MEMO_.year) return MEMO_.year;
  const y = parseInt(PropertiesService.getScriptProperties().getProperty('year'), 10);
  return (MEMO_.year = (y >= 2020 && y <= 2100) ? y : DEFAULT_YEAR);
}
const TZ = 'Asia/Seoul';
const SH = { ACC: '계정', YOUTH: '청년명단', MEM: '마을원', ATT: '출석', WEEK: '주간기록', NOTICE: '공지', EVENT: '일정' };
const YOUTH_HEAD = ['청년ID', '이름', '성별', '생년', '생일', '연락처', '비고', '회원구분', '성경공부'];
/** 성경공부 이수 과정 (기초 → 심화 순서) */
const COURSES = ['확신반', '성장반', '제자반', '사역자반'];
const courses_ = v => { const t = String(v == null ? '' : v); return COURSES.filter(c => t.indexOf(c) >= 0); };
const MEMBER_TYPES = ['정회원', '준회원'];
/** 회원구분은 자동: 어느 마을에든 속해 있으면 정회원, 아니면 준회원 (청년명단 H열에 맞춰 적는다) */
function syncMemberTypes_(ids) {
  const act = {}; memRows_(true).filter(active_).forEach(m => { act[m.id] = true; });
  const sh = sheet_(SH.YOUTH), only = ids ? new Set(ids.map(String)) : null;
  let n = 0;
  youthRows_(true).forEach(y => {
    if (only && !only.has(y.id)) return;
    const t = act[y.id] ? '정회원' : '준회원';
    if (y.type !== t) { sh.getRange(y.row, 8).setValue(t); n++; }
  });
  if (n) cDel_('youth');
  return n;
}
/** [스크립트 편집기용] 지금 마을 소속에 맞춰 모든 청년의 회원구분을 한 번에 맞춤 — 함수 목록에서 syncAllMemberTypes ▶실행 */
function syncAllMemberTypes() { const n = withLock_(() => syncMemberTypes_()); Logger.log('회원구분 맞춤: ' + n + '명 변경'); return n; }
const memberType_ = v => { v = str_(v).replace(/\s+/g, ''); return v.indexOf('정') === 0 ? '정회원' : v.indexOf('준') === 0 ? '준회원' : ''; };
const NOTICE_HEAD = ['공지ID', '대상', '제목', '내용', '작성자', '작성자아이디', '작성시각', '고정', '공감', '수정시각'];   // 공감: 하트 누른 계정 아이디(쉼표로 구분) · 수정시각: 마지막으로 고친 시각
const EVENT_HEAD = ['일정ID', '날짜', '끝나는날', '시간', '제목', '장소', '메모', '작성자', '작성자아이디', '작성시각'];
const TOKEN_DAYS = 365; // 로그인 유지 기간 (비밀번호를 바꾸면 즉시 해제)
const ROLE = { ADMIN: '관리자', COMM: '공동체리더', LEADER: '마을리더', PASTOR: '목회자', EXEC: '임원' };
/** 마을부리더: 따로 고를 수 있는 권한 이름. 지금은 할 수 있는 일이 마을리더와 똑같다 (권한 판단은 마을리더로) */
const SUB_LEADER = '마을부리더';
/** 화면에 보여 줄 권한 이름 — 마을부리더는 그대로, 나머지는 권한 이름 */
const roleTitle_ = v => {
  const t = String(v || '').replace(/\s+/g, '');
  const ce = roleTable_().roles.filter(r => !r.builtin && r.name.replace(/\s+/g, '') === t)[0];
  if (ce) return ce.name;
  return /부리더/.test(t) ? SUB_LEADER : roleOf_(v);
};

/* ================= 웹앱 진입점 ================= */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('마을NOTE · ' + yearOf_() + ' 청년교구')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // 홈 화면용 포장 페이지(GitHub Pages) 안에서 열 수 있게
}

/* ================= 최초 1회: 시트 만들기 ================= */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ensureSheet_(ss, SH.ACC, ['아이디', '비밀번호', '이름', '권한', '공동체', '마을'], [
    ['admin', 'change-me-2027', '관리자', ROLE.ADMIN, '', ''],
    ['comm1', '1111', '김공동체리더', ROLE.COMM, '1공동체', ''],
    ['leader1', '2222', '이마을리더', ROLE.LEADER, '1공동체', '믿음마을'],
  ], ['A:B']);
  ensureSheet_(ss, SH.YOUTH, YOUTH_HEAD, [
    ['Y0001', '홍길동', '남', '1998', '03-15', '', '', '정회원'],
    ['Y0002', '김철수', '남', '2000', '', '', '', '정회원'],
    ['Y0003', '이영희', '여', '1999', '11-02', '', '', '준회원'],
    ['Y0004', '박민지', '여', '2001', '', '', '', '준회원'],
  ], ['A:A', 'D:F']);
  ensureSheet_(ss, SH.MEM, ['공동체', '마을', '이름', '상태', '청년ID', '시작일'], [
    ['1공동체', '믿음마을', '홍길동', '재적', 'Y0001', ''],
    ['1공동체', '믿음마을', '김철수', '재적', 'Y0002', ''],
    ['1공동체', '소망마을', '이영희', '재적', 'Y0003', ''],
  ], ['E:F']);
  ensureSheet_(ss, SH.ATT, ['날짜', '공동체', '마을', '이름', '출석여부', '저장자', '저장시각', '청년ID'], [], ['A:A', 'G:H']);
  ensureSheet_(ss, SH.WEEK, ['날짜', '공동체', '마을', '출석', '재적', '저장자', '저장시각'], [], ['A:A', 'G:G']);
  ensureSheet_(ss, SH.NOTICE, NOTICE_HEAD, [], ['A:A', 'F:G']);
  ensureSheet_(ss, SH.EVENT, EVENT_HEAD, [], ['A:D', 'I:J']);
  CacheService.getScriptCache().remove('schema_v12');
  ensureSchema_();
  clearCache();
  memRows_(true); // 청년ID가 비어 있는 마을원을 청년명단과 연결
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (s1 && ss.getSheets().length > 6 && s1.getLastRow() === 0) ss.deleteSheet(s1);
}

function ensureSheet_(ss, name, headers, samples, textCols) {
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  (textCols || []).forEach(a1 => sh.getRange(a1).setNumberFormat('@'));
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e2efe7');
  sh.setFrozenRows(1);
  if (samples.length) sh.getRange(2, 1, samples.length, headers.length).setValues(samples);
  return sh;
}

/** 이전 버전 시트를 새 형식으로 맞춘다(한 번만, 결과는 1시간 캐시). */
function ensureSchema_() {
  const cache = CacheService.getScriptCache();
  if (MEMO_.schema || cache.get('schema_v12')) { MEMO_.schema = 1; return; }
  const ss = SpreadsheetApp.getActive();
  ensureSheet_(ss, SH.YOUTH, YOUTH_HEAD, [], ['A:A', 'D:F']);
  migrateYouthCols_(ss.getSheetByName(SH.YOUTH));
  addHeader_(ss.getSheetByName(SH.YOUTH), 8, '회원구분');
  addHeader_(ss.getSheetByName(SH.YOUTH), 9, '성경공부');
  memberTypeDropdown_(ss.getSheetByName(SH.YOUTH));
  const week = ss.getSheetByName(SH.WEEK);
  if (week && str_(week.getRange(1, 6, 1, 1).getValues()[0][0]) === '새친구') week.deleteColumns(6, 2);
  addHeader_(ss.getSheetByName(SH.MEM), 5, '청년ID');
  addHeader_(ss.getSheetByName(SH.MEM), 6, '시작일');
  addHeader_(ss.getSheetByName(SH.ATT), 8, '청년ID');
  ensureSheet_(ss, SH.NOTICE, NOTICE_HEAD, [], ['A:A', 'F:G']);
  ensureSheet_(ss, SH.EVENT, EVENT_HEAD, [], ['A:D', 'I:J']);
  addHeader_(ss.getSheetByName(SH.NOTICE), 9, '공감');
  renameLeaderRole_(ss.getSheetByName(SH.ACC));
  cache.put('schema_v12', '1', 3600);
}
/** 계정 시트 권한 칸의 예전 이름 '마을장'을 '마을리더'로 바꾼다 */
function renameLeaderRole_(sh) {
  if (!sh || sh.getLastRow() < 2) return;
  const rg = sh.getRange(2, 4, sh.getLastRow() - 1, 1), vals = rg.getValues();
  let changed = false;
  vals.forEach(r => { if (str_(r[0]).replace(/\s+/g, '') === '마을장') { r[0] = ROLE.LEADER; changed = true; } });
  if (changed) { rg.setValues(vals); cDel_('acc'); }
}
/** 청년명단 열 순서를 [청년ID, 이름, 성별, 생년, 생일, 연락처, 비고]로 맞춘다 (생일 칸이 없거나 G열에 있던 예전 시트 변환) */
function migrateYouthCols_(sh) {
  if (!sh) return;
  const width = Math.max(sh.getLastColumn(), 1);
  const head = sh.getRange(1, 1, 1, width).getValues()[0].map(str_);
  const at = head.indexOf('생일') + 1; // 1부터, 없으면 0
  if (at === 5) return;
  const rows = Math.max(sh.getLastRow(), 1);
  sh.insertColumnBefore(5);
  if (at > 0) {
    const from = at >= 5 ? at + 1 : at; // 끼워 넣은 열 때문에 한 칸 밀림
    sh.getRange(1, 5, rows, 1).setNumberFormat('@').setValues(sh.getRange(1, from, rows, 1).getValues());
    sh.deleteColumn(from);
  } else {
    sh.getRange(1, 5, rows, 1).setNumberFormat('@');
    sh.getRange(1, 5, 1, 1).setValues([['생일']]);
  }
  sh.getRange(1, 5, 1, 1).setFontWeight('bold').setBackground('#e2efe7');
}
/** 청년명단 H열(회원구분)에 정회원/준회원 드롭다운 */
function memberTypeDropdown_(sh) {
  if (!sh || typeof SpreadsheetApp.newDataValidation !== 'function') return;
  try {
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(MEMBER_TYPES, true).setAllowInvalid(true).build();
    sh.getRange(2, 8, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(rule);
  } catch (e) { /* 드롭다운은 편의 기능 — 실패해도 진행 */ }
}
function addHeader_(sh, col, title) {
  if (!sh) return;
  const cell = sh.getRange(1, col, 1, 1);
  if (str_(cell.getValues()[0][0]) === title) return;
  cell.setValues([[title]]).setFontWeight('bold').setBackground('#e2efe7');
  sh.getRange(1, col, Math.max(sh.getMaxRows ? sh.getMaxRows() : 1000, 2), 1).setNumberFormat('@');
}

/* ================= 공통 도우미 ================= */
const str_ = v => String(v == null ? '' : v).trim();
const dateStr_ = v => (v instanceof Date) ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : str_(v);
const now_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
const nowSec_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
const vkey_ = (c, v) => c + '|' + v;
const place_ = (c, v) => [c, v].filter(Boolean).join(' '); // '1공동체 믿음마을' / 단독 마을은 '병구마을'
function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('"' + name + '" 시트가 없습니다. 스크립트 편집기에서 setup을 먼저 실행해 주세요.');
  return sh;
}
function rows_(name) {
  ensureSchema_();
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), 1)).getValues();
}
function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8));
}
function validDate_(d) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || +d.slice(0, 4) !== yearOf_()) throw new Error('날짜가 올바르지 않습니다.');
}
let LOCK_DEPTH_ = 0;
/** 저장은 한 번에 하나씩. 30초 안에 차례가 안 오면 BUSY → 화면이 알아서 다시 시도한다. */
function withLock_(fn) {
  if (LOCK_DEPTH_ > 0) return fn(); // 이미 잠금 안에서 호출된 경우
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('BUSY: 저장이 몰려 있습니다. 잠시 후 다시 시도해 주세요.');
  LOCK_DEPTH_++;
  try { return fn(); } finally { LOCK_DEPTH_--; lock.releaseLock(); }
}

/* ================= 캐시 (속도) =================
 * 시트를 매번 통째로 읽지 않도록 자주 쓰는 데이터를 잠시 기억해 둔다.
 * - 계정·청년명단·마을원: 2분 (시트를 손으로 고쳐도 2분 안에 반영)
 * - 날짜별 출석·주간기록: 30분 (앱에서 저장하면 즉시 갱신)
 * 시트를 손으로 크게 고쳤다면 스크립트 편집기에서 clearCache를 실행하면 바로 반영된다.
 */
const CACHE_SEC = 120, DAY_CACHE_SEC = 1800;
const MEMO_ = {}; // 한 번의 요청 안에서 같은 데이터를 다시 읽지 않도록
function cGet_(k) {
  if (k in MEMO_) return MEMO_[k];
  try { const v = CacheService.getScriptCache().get(k); if (v) return (MEMO_[k] = JSON.parse(v)); } catch (e) {}
  return null;
}
function cPut_(k, v, sec) {
  MEMO_[k] = v;
  try { CacheService.getScriptCache().put(k, JSON.stringify(v), sec || CACHE_SEC); } catch (e) {} // 100KB가 넘으면 캐시 없이 동작
}
function cDel_(keys) {
  [].concat(keys).forEach(k => delete MEMO_[k]);
  try { CacheService.getScriptCache().removeAll([].concat(keys)); } catch (e) {}
}
function sundays_() {
  const Y = yearOf_(), a = [], d = new Date(Y, 0, 1);
  while (d.getDay() !== 0) d.setDate(d.getDate() + 1);
  while (d.getFullYear() === Y) { a.push(Utilities.formatDate(d, TZ, 'yyyy-MM-dd')); d.setDate(d.getDate() + 7); }
  return a;
}
/** [스크립트 편집기용] 시트를 손으로 고친 내용을 앱에 바로 반영 */
function clearCache() {
  cDel_(['acc', 'youth', 'mem', 'schema_v12'].concat(sundays_().map(d => 'att_' + d), sundays_().map(d => 'wk_' + d)));
}

/** [스크립트 편집기용] 마을 이름 바꾸기 — 계정·마을원·출석·주간기록·기도제목의 마을 이름을 한 번에 변경
 *  편집기 위쪽 함수 목록에서 renameChanyangVillage 를 고르고 ▶실행 (한 번만) */
function renameChanyangVillage() { return renameVillage_('찬양마을', '병구마을'); }
function renameVillage_(from, to) {
  from = str_(from); to = str_(to);
  if (!from || !to || from === to) throw new Error('바꿀 이름을 확인해 주세요.');
  return withLock_(() => {
    const ss = SpreadsheetApp.getActive(), log = [];
    const fix = (sh, col, list) => {           // list=true: 쉼표로 여러 마을을 적는 칸(계정)
      if (!sh || sh.getLastRow() < 2) return;
      const rg = sh.getRange(2, col, sh.getLastRow() - 1, 1), vals = rg.getValues();
      let n = 0;
      const out = vals.map(([v]) => {
        const t = String(v == null ? '' : v);
        const nv = list ? t.split(',').map(x => x.trim() === from ? to : x.trim()).join(', ') : (t.trim() === from ? to : t);
        if (list ? t.split(',').some(x => x.trim() === from) : t.trim() === from) { n++; return [nv]; }
        return [v];
      });
      if (n) { rg.setValues(out); log.push(sh.getName() + ' ' + n + '칸'); }
    };
    fix(ss.getSheetByName(SH.ACC), 6, true);
    fix(ss.getSheetByName(SH.MEM), 2);
    fix(ss.getSheetByName(SH.ATT), 3);
    fix(ss.getSheetByName(SH.WEEK), 3);
    try { prayerSheet_().getParent().getSheets().forEach(sh => fix(sh, 3)); } catch (e) {}
    // 기도제목 '읽음' 표시도 새 이름으로 옮김
    const props = PropertiesService.getScriptProperties(), all = props.getProperties();
    Object.keys(all).forEach(k => { if (k.indexOf('ps_') === 0 && all[k].indexOf(from) >= 0) props.setProperty(k, all[k].split(from).join(to)); });
    clearCache();
    Logger.log('마을 이름 변경: ' + from + ' → ' + to + ' / ' + (log.join(', ') || '바뀐 칸 없음'));
    return log;
  });
}

/* ================= 청년명단 ================= */
function nextYouthId_(list) {
  let max = 0;
  list.forEach(y => { const m = /^Y(\d+)$/.exec(y.id); if (m) max = Math.max(max, +m[1]); });
  return 'Y' + String(max + 1).padStart(4, '0');
}
/** 청년명단 전체. 시트에 직접 입력해 ID가 비어 있는 행은 ID를 붙여 준다. */
/** 생일을 'MM-DD'로 맞춘다. 시트에 3/15, 03-15, 3월 15일, 1998-03-15, 날짜 형식 등 무엇으로 적어도 된다. */
function bday_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'MM-dd');
  const s = str_(v); if (!s) return '';
  let m = s.match(/(\d{1,2})\s*[\/\-.월]\s*(\d{1,2})\s*일?\s*$/);
  if (!m && /^\d{3,4}$/.test(s)) m = [s, s.slice(0, s.length - 2), s.slice(-2)];   // 0310, 1216 (앞 0이 빠진 310도)
  if (!m && /^\d{8}$/.test(s)) m = [s, s.slice(4, 6), s.slice(6)];                // 19980310
  if (!m) return '';
  const mm = +m[1], dd = +m[2];
  if (mm < 1 || mm > 12 || dd < 1 || dd > 31) return '';
  return String(mm).padStart(2, '0') + '-' + String(dd).padStart(2, '0');
}
/** 시트 저장 형식: 생일 '0310', 연락처 '01089873792'(숫자만) */
const bdaySheet_ = b => b ? b.replace('-', '') : '';
const phoneDigits_ = v => { let d = str_(v).replace(/\D/g, ''); if (/^1\d{8,9}$/.test(d)) d = '0' + d; return d; };   // 숫자로 저장돼 앞 0이 빠진 것도 복구
function youthRows_(fresh) {
  if (!fresh) { const v = cGet_('youth'); if (v) return v; }
  const sh = sheet_(SH.YOUTH);
  const raw = rows_(SH.YOUTH);
  const list = raw.map((r, i) => ({ id: str_(r[0]), name: str_(r[1]), gender: str_(r[2]), birth: dateStr_(r[3]), bday: bday_(r[4]), phone: phoneDigits_(r[5]), note: str_(r[6]), type: memberType_(r[7]), course: courses_(r[8]), row: i + 2 }))
    .filter(y => y.name);
  const missing = list.filter(y => !y.id);
  if (missing.length) {
    withLock_(() => missing.forEach(y => { y.id = nextYouthId_(list); sh.getRange(y.row, 1, 1, 1).setValues([[y.id]]); }));
  }
  cPut_('youth', list);
  return list;
}
function youthMap_(fresh) { const m = {}; youthRows_(fresh).forEach(y => m[y.id] = y); return m; }

/** 마을원 전체. 청년ID가 비어 있으면 청년명단에서 이름으로 찾아 연결하고, 없으면 명단에 새로 올린다. */
function memRows_(fresh) {
  if (!fresh) { const v = cGet_('mem'); if (v) return v; }
  const read = () => rows_(SH.MEM).map((r, i) => ({ comm: str_(r[0]), village: str_(r[1]), name: str_(r[2]), status: str_(r[3]) || '재적', id: str_(r[4]), start: dateStr_(r[5]), row: i + 2 }))
    .filter(m => m.village && m.name); // 공동체가 비어 있으면 청년교구 직속(단독) 마을
  let list = read();
  if (list.some(m => !m.id)) {
    withLock_(() => {
      const mem = sheet_(SH.MEM), ysh = sheet_(SH.YOUTH);
      const youth = youthRows_(true);
      read().filter(m => !m.id).forEach(m => {
        let y = youth.find(x => x.name === m.name);
        if (!y) {
          y = { id: nextYouthId_(youth), name: m.name, gender: '', birth: '', phone: '', note: '' };
          youth.push(y);
          ysh.appendRow([y.id, y.name, '', '', '', '', '', '']);
        }
        mem.getRange(m.row, 5, 1, 1).setValues([[y.id]]);
      });
      cDel_('youth');
    });
    list = read();
  }
  cPut_('mem', list);
  return list;
}
const active_ = m => m.status !== '제외';
/** 그 주일에 마을원인지: 재적이고, 시작일이 비었거나 그 주일 이전 */
const activeOn_ = (m, date) => active_(m) && (!m.start || m.start <= date);

/* ================= 계정 & 로그인 ================= */
function accounts_(fresh) {
  if (!fresh) { const cached = cGet_('acc'); if (cached) return cached; }
  const list = rows_(SH.ACC).map((r, i) => ({
    row: i + 2,
    id: str_(r[0]), pw: str_(r[1]), name: str_(r[2]) || str_(r[0]),
    role: roleOf_(str_(r[3])),
    title: roleTitle_(str_(r[3])),
    comm: str_(r[4]),
    villages: str_(r[5]).split(/[,，]/).map(str_).filter(Boolean),
  })).filter(a => a.id);
  cPut_('acc', list);
  return list;
}
/* ===== 권한표 (System 관리자가 권한별로 기능을 켜고 끔) =====
   각 권한은 '바탕'(목사·임원·공동체리더·마을리더 중 하나)을 가진다. 바탕이 볼 수 있는 범위(전체·공동체·마을)를 정한다. */
const PERM_KEYS = ['att', 'special', 'pray_write', 'pray_view', 'pray_po', 'notice', 'event', 'youth_search', 'youth_edit', 'member_add', 'stats', 'excel'];
const PERM_DEF_ = {   // 지금까지의 권한 그대로
  '목회자':     { att: 1, special: 0, pray_write: 1, pray_view: 1, pray_po: 1, notice: 1, event: 1, youth_search: 1, youth_edit: 1, member_add: 1, stats: 1, excel: 1 },
  '임원':       { att: 0, special: 1, pray_write: 0, pray_view: 0, pray_po: 0, notice: 1, event: 1, youth_search: 1, youth_edit: 1, member_add: 0, stats: 1, excel: 1 },
  '공동체리더': { att: 1, special: 0, pray_write: 1, pray_view: 1, pray_po: 0, notice: 1, event: 0, youth_search: 1, youth_edit: 0, member_add: 1, stats: 1, excel: 1 },
  '마을리더':   { att: 1, special: 0, pray_write: 1, pray_view: 1, pray_po: 1, notice: 0, event: 0, youth_search: 0, youth_edit: 0, member_add: 0, stats: 1, excel: 0 },
};
const BUILTIN_ROLES_ = [['목회자', '목회자'], ['임원', '임원'], ['공동체리더', '공동체리더'], ['마을리더', '마을리더'], ['마을부리더', '마을리더']];
/** 권한표 { roles: [{ name, base, builtin, perms: {키: true/false} }] } — 저장된 게 없으면 지금 권한 그대로 */
function roleTable_() {
  if (MEMO_.__roles) return MEMO_.__roles;
  let saved = null;
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty('roletable') || 'null'); } catch (e) {}
  const roles = [], byName = {};
  ((saved && saved.roles) || []).forEach(r => {
    if (!r || !r.name) return;
    if (r.base === '목사') r.base = '목회자';                       // 예전 이름 '목사' → '목회자'
    if (r.name === '목사') { r.name = '목회자'; r.base = '목회자'; }
    byName[r.name] = r;
  });
  const fill = (name, base, builtin) => {
    const s = byName[name] || {}, def = PERM_DEF_[base], perms = {};
    PERM_KEYS.forEach(k => { perms[k] = s.perms && k in s.perms ? !!s.perms[k] : !!def[k]; });
    roles.push({ name, base, builtin, perms });
  };
  BUILTIN_ROLES_.forEach(([n, b]) => fill(n, b, true));
  ((saved && saved.roles) || []).forEach(r => { if (r && r.name && !BUILTIN_ROLES_.some(x => x[0] === r.name) && PERM_DEF_[r.base]) fill(r.name, r.base, false); });
  MEMO_.__roles = { roles };
  return MEMO_.__roles;
}
const roleEntry_ = title => roleTable_().roles.filter(r => r.name === title)[0] || null;
/** 이 계정이 이 기능을 쓸 수 있나 (System 관리자는 항상 가능) */
function can_(a, key) {
  if (!a) return false;
  if (a.role === ROLE.ADMIN) return true;
  const e = roleEntry_(a.title || a.role) || roleEntry_(a.role);
  return !!(e && e.perms[key]);
}
function permsOf_(a) { const o = {}; PERM_KEYS.forEach(k => { o[k] = can_(a, k); }); return o; }
/** (System 관리자) 권한표 보기 */
function getRoleTable(token) {
  requireAdmin_(auth_(token));
  const t = roleTable_(), used = {};
  accounts_().forEach(a => { const k = a.title || a.role; used[k] = (used[k] || 0) + 1; });
  return { keys: PERM_KEYS, roles: t.roles.map(r => Object.assign({}, r, { count: used[r.name] || 0 })) };
}
/** (System 관리자) 권한표 저장 — 기본 권한은 이름·바탕을 바꿀 수 없고 지울 수 없다. 추가한 권한은 쓰는 계정이 없을 때만 지울 수 있다 */
function saveRoleTable(token, p) {
  requireAdmin_(auth_(token));
  const list = (p && p.roles) || [], seen = {}, out = [];
  list.forEach(r => {
    const name = str_(r && r.name).replace(/\s+/g, ' ');
    if (!name) throw new Error('권한 이름을 적어 주세요.');
    if (name.length > 20) throw new Error('권한 이름은 20자 이하로 적어 주세요.');
    if (name === ROLE.ADMIN || /관리자/.test(name)) throw new Error('"관리자"는 권한 이름으로 쓸 수 없습니다.');
    if (seen[name]) throw new Error('같은 이름의 권한이 있습니다: ' + name);
    seen[name] = 1;
    const bi = BUILTIN_ROLES_.filter(x => x[0] === name)[0];
    const base = bi ? bi[1] : (str_(r.base) === '목사' ? '목회자' : str_(r.base));
    if (!PERM_DEF_[base]) throw new Error('권한의 바탕이 올바르지 않습니다: ' + name);
    const perms = {};
    PERM_KEYS.forEach(k => { perms[k] = !!(r.perms && r.perms[k]); });
    out.push({ name, base, perms });
  });
  BUILTIN_ROLES_.forEach(([n]) => { if (!seen[n]) throw new Error('기본 권한은 지울 수 없습니다: ' + n); });
  return withLock_(() => {
    const used = {};
    accounts_().forEach(a => { used[a.title || a.role] = 1; });
    roleTable_().roles.forEach(r => { if (!r.builtin && !seen[r.name] && used[r.name]) throw new Error('"' + r.name + '" 권한을 쓰는 계정이 있어 지울 수 없습니다. 계정의 권한을 먼저 바꿔 주세요.'); });
    PropertiesService.getScriptProperties().setProperty('roletable', JSON.stringify({ roles: out }));
    delete MEMO_.__roles; cDel_('acc');
    return getRoleTable(token);
  });
}
/** 권한 칸 읽기 — 예전 이름 '공동체장'도 공동체리더로 인정 */
/** 시트의 권한 칸을 읽는다 — 띄어쓰기나 '목사님', '담당목사'처럼 적어도 알아본다 */
function roleOf_(v) {
  v = String(v == null ? '' : v).replace(/\s+/g, '');
  if (v === ROLE.ADMIN) return ROLE.ADMIN;
  const ce = roleTable_().roles.filter(r => !r.builtin && r.name.replace(/\s+/g, '') === v)[0];   // 추가한 권한은 바탕을 따른다
  if (ce) return { '목회자': ROLE.PASTOR, '목사': ROLE.PASTOR, '임원': ROLE.EXEC, '공동체리더': ROLE.COMM, '마을리더': ROLE.LEADER }[ce.base];
  if (/공동체(리더|장)/.test(v)) return ROLE.COMM;
  if (v.indexOf('목사') >= 0 || v.indexOf('목회') >= 0) return ROLE.PASTOR;   // 예전 이름 '목사'도 목회자로
  if (v.indexOf('임원') >= 0) return ROLE.EXEC;
  return ROLE.LEADER;
}
/** 아이디는 대소문자를 구분하지 않는다 (Admin = admin). 비밀번호는 구분한다. */
const sameId_ = (x, y) => str_(x).toLowerCase() === str_(y).toLowerCase();
function findAccount_(id, fresh) { const l = accounts_(fresh); return l.find(a => a.id === id) || l.find(a => sameId_(a.id, id)) || null; }
function publicUser_(a) { return { id: a.id, name: a.name, role: a.role, title: a.title || a.role, comm: a.comm, perms: permsOf_(a) }; }

function login(id, pw) {
  id = str_(id); pw = str_(pw);
  const a = findAccount_(id, true); // 로그인은 항상 시트에서 최신으로 확인 (방금 추가한 계정도 바로 로그인)
  if (!a || !a.pw || a.pw !== pw) throw new Error('아이디 또는 비밀번호가 맞지 않습니다.');
  if (badAdmin_(a)) throw new Error('이 계정은 쓸 수 없습니다. 관리자 권한은 System 관리자만 쓸 수 있습니다.');
  const token = Utilities.getUuid();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('t_' + token, JSON.stringify({ id: a.id, pw: hash_(a.pw), exp: Date.now() + TOKEN_DAYS * 864e5 }));
  cleanupTokens_(props);
  return { token: token, user: publicUser_(a) };
}
function logout(token) {
  if (token) PropertiesService.getScriptProperties().deleteProperty('t_' + token);
  return true;
}
/** (System 관리자 = 'admin' 계정) 모든 계정 로그아웃 — 지금 쓰는 내 기기만 빼고 저장된 로그인을 모두 지운다 */
/* ================= 시즌 테마 ================= */
// 관리자가 기간을 정해 두면 그 기간에만 모든 사람의 앱 색이 바뀌고(크리스마스·부활절 등), 끝나면 기본 색으로 돌아온다.
// 스크립트 속성 'seasons'에 [{ id, theme, start, end }]로 저장
function seasons_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('seasons') || '[]') || []; } catch (e) { return []; }
}
function activeSeason_() {
  const t = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  return seasons_().find(x => x.start <= t && t <= x.end) || null;
}
/** (관리자) 시즌 테마 추가 · 수정 */
function saveSeason(token, p) {
  requireAdmin_(auth_(token));
  const theme = str_(p.theme), start = str_(p.start), end = str_(p.end), id = str_(p.id);
  if (!/^[a-z]{2,12}$/.test(theme)) throw new Error('테마를 골라 주세요.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start) || !/^\d{4}-\d{2}-\d{2}$/.test(end)) throw new Error('시작일과 끝나는 날을 골라 주세요.');
  if (end < start) throw new Error('끝나는 날이 시작일보다 빠릅니다.');
  return withLock_(() => {
    const list = seasons_().filter(x => x.id !== id);
    const hit = list.find(x => !(end < x.start || x.end < start));
    if (hit) throw new Error('기간이 겹치는 테마가 있습니다 (' + hit.start.slice(5).replace('-', '/') + '~' + hit.end.slice(5).replace('-', '/') + ').');
    list.push({ id: id || Utilities.getUuid().slice(0, 8), theme: theme, start: start, end: end });
    list.sort((a, b) => (a.start < b.start ? -1 : 1));
    PropertiesService.getScriptProperties().setProperty('seasons', JSON.stringify(list));
    return { seasons: list, season: activeSeason_() };
  });
}
/** (관리자) 시즌 테마 삭제 */
function deleteSeason(token, id) {
  requireAdmin_(auth_(token));
  return withLock_(() => {
    const list = seasons_().filter(x => x.id !== str_(id));
    PropertiesService.getScriptProperties().setProperty('seasons', JSON.stringify(list));
    return { seasons: list, season: activeSeason_() };
  });
}

function logoutAll(token) {
  const a = auth_(token);
  if (a.role !== ROLE.ADMIN || str_(a.id).toLowerCase() !== SUPER_ID) throw new Error("System 관리자 계정만 할 수 있습니다.");
  return withLock_(() => {
    const props = PropertiesService.getScriptProperties();
    let n = 0;
    Object.keys(props.getProperties()).forEach(k => {
      if (k.indexOf('t_') === 0 && k !== 't_' + token) { props.deleteProperty(k); n++; }
    });
    return n;
  });
}
function auth_(token) {
  const props = PropertiesService.getScriptProperties();
  const raw = token && props.getProperty('t_' + token);
  if (!raw) throw new Error('AUTH');
  const t = JSON.parse(raw);
  let a = findAccount_(t.id);
  if (!a || hash_(a.pw) !== t.pw) a = findAccount_(t.id, true); // 캐시가 오래됐을 수 있으니 한 번 더 확인
  if (t.exp < Date.now() || !a || hash_(a.pw) !== t.pw || badAdmin_(a)) { props.deleteProperty('t_' + token); throw new Error('AUTH'); }
  return a;
}
/** 연도 관리·초기화는 System 관리자('admin' 아이디) 계정만 */
const SUPER_ID = 'admin';
function requireSuper_(a) { if (a.role !== ROLE.ADMIN || str_(a.id).toLowerCase() !== SUPER_ID) throw new Error("연도 관리와 초기화는 System 관리자 계정만 할 수 있습니다."); }
function requireAdmin_(a) { if (!isSuperAcc_(a)) throw new Error('관리자만 할 수 있습니다.'); }
/** 관리자 권한은 System 관리자('admin') 계정만 가질 수 있다 */
function isSuperAcc_(a) { return !!a && a.role === ROLE.ADMIN && str_(a.id).toLowerCase() === SUPER_ID; }
function badAdmin_(a) { return !!a && a.role === ROLE.ADMIN && !isSuperAcc_(a); }
/** 모든 공동체를 볼 수 있는 권한: 관리자·목사·임원 */
function viewAll_(a) { return a.role === ROLE.ADMIN || a.role === ROLE.PASTOR || a.role === ROLE.EXEC; }
function requireAdminOrComm_(a) { if (a.role !== ROLE.ADMIN && a.role !== ROLE.COMM) throw new Error('관리자와 공동체리더만 할 수 있습니다.'); }
function cleanupTokens_(props) {
  if (Math.random() > 0.1) return;
  const all = props.getProperties(), now = Date.now();
  Object.keys(all).forEach(k => {
    if (k.indexOf('t_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}

/* ================= 공동체·마을과 권한 ================= */
function allVillages_(mems) {
  const seen = {}, list = [];
  const add = (c, v) => { if (!v) return; const k = vkey_(c, v); if (!seen[k]) { seen[k] = 1; list.push({ comm: c, village: v }); } };
  (mems || memRows_()).forEach(m => add(m.comm, m.village));
  // 계정의 마을 칸으로 새 마을을 만드는 건 마을리더·목사만. 공동체리더의 마을 칸은 '추가로 체크할 단독 마을'(이미 있는 마을)로만 쓴다.
  accounts_().forEach(a => { if (a.role === ROLE.LEADER || a.role === ROLE.PASTOR) a.villages.forEach(v => add(a.comm, v)); });
  // 단독 마을(병구마을 등)을 모든 공동체보다 앞으로
  return list.filter(x => !x.comm).concat(list.filter(x => x.comm));
}
/** 볼 수 있는 마을 */
/** 공동체리더: 자기 공동체 마을 + 계정 마을 칸에 적은 단독 마을(예: 병구마을) */
function commVillages_(a, all) {
  return all.filter(x => x.comm === a.comm || (!x.comm && a.villages.indexOf(x.village) >= 0));
}
function allowedVillages_(a, mems) {
  const all = allVillages_(mems);
  if (viewAll_(a)) return all;
  if (a.role === ROLE.COMM) return commVillages_(a, all);
  return all.filter(x => x.comm === a.comm && a.villages.indexOf(x.village) >= 0);
}
/** 출석체크·기도제목을 쓸 수 있는 마을 (목사: 계정에 적힌 마을만, 임원: 없음)
 *  공동체리더: 계정 마을 칸에 적은 자기 마을만 (예: 병구마을) — 자기 공동체의 다른 마을은 확인만 */
function editableVillages_(a, mems) {
  const all = allVillages_(mems);
  if (a.role === ROLE.ADMIN) return all;
  if (a.role === ROLE.EXEC) return [];
  if (a.role === ROLE.COMM) return all.filter(x => a.villages.indexOf(x.village) >= 0 && (!x.comm || x.comm === a.comm));
  return all.filter(x => x.comm === a.comm && a.villages.indexOf(x.village) >= 0);
}
/** 마을원을 추가할 수 있는 마을 (공동체리더는 자기 공동체 마을 전체 + 자기 마을) */
function manageVillages_(a, mems) {
  if (a.role === ROLE.COMM) return commVillages_(a, allVillages_(mems));
  return editableVillages_(a, mems);
}
function checkManageVillage_(a, comm, village, mems) {
  if (!manageVillages_(a, mems).some(x => x.comm === comm && x.village === village)) throw new Error('이 마을에 마을원을 추가할 권한이 없습니다.');
}
function checkVillage_(a, comm, village, mems) {
  if (!allowedVillages_(a, mems).some(x => x.comm === comm && x.village === village)) throw new Error('이 마을에 대한 권한이 없습니다.');
}
function checkEditVillage_(a, comm, village, mems) {
  if (!editableVillages_(a, mems).some(x => x.comm === comm && x.village === village)) throw new Error('이 마을은 출석체크 권한이 없습니다.');
}

/* ================= 날짜별 출석·주간기록 (캐시) ================= */
/** 그 날짜의 출석 기록 [공동체, 마을, 이름, 출석여부, 청년ID] */
function attByDate_(date) { return dayRows_('att_', date); }
/** 그 날짜의 주간기록 [공동체, 마을, 출석, 재적, 저장자, 저장시각] */
function weekByDate_(date) { return dayRows_('wk_', date); }
function dayRows_(prefix, date) {
  const v = cGet_(prefix + date);
  if (v) return v;
  buildDayCache_(prefix);
  return MEMO_[prefix + date] || [];
}
/** 시트를 한 번 읽어 모든 주일의 캐시를 만든다 (저장과 겹치지 않게 잠금 안에서) */
function buildDayCache_(prefix) {
  withLock_(() => {
    const by = {};
    sundays_().forEach(d => by[d] = []);
    if (prefix === 'att_') rows_(SH.ATT).forEach(r => { const d = dateStr_(r[0]); (by[d] = by[d] || []).push([str_(r[1]), str_(r[2]), str_(r[3]), str_(r[4]), str_(r[7])]); });
    else rows_(SH.WEEK).forEach(r => { const d = dateStr_(r[0]); (by[d] = by[d] || []).push([str_(r[1]), str_(r[2]), Number(r[3]) || 0, Number(r[4]) || 0, str_(r[5]), dateStr_(r[6])]); });
    const put = {};
    Object.keys(by).forEach(d => { MEMO_[prefix + d] = by[d]; put[prefix + d] = JSON.stringify(by[d]); });
    try { CacheService.getScriptCache().putAll(put, DAY_CACHE_SEC); }
    catch (e) { Object.keys(by).forEach(d => cPut_(prefix + d, by[d], DAY_CACHE_SEC)); }
  });
}
/** 저장 후 그 날짜 캐시에서 해당 마을 줄만 바꿔 끼운다 (캐시가 없으면 다음에 새로 만든다) */
function patchDayCache_(prefix, date, comm, village, newRows) {
  let v = null;
  try { const s = CacheService.getScriptCache().get(prefix + date); if (s) v = JSON.parse(s); } catch (e) {}
  if (!v) { delete MEMO_[prefix + date]; return; }
  cPut_(prefix + date, v.filter(r => !(r[0] === comm && r[1] === village)).concat(newRows), DAY_CACHE_SEC);
}

/* ================= 청년별 출석 기록 · 장기결석 ================= */
const LONG_ABSENT_WEEKS = 3;   // 이 주 수 이상 연속 결석이면 장기결석
/** 모든 주일의 출석 캐시를 한 번에 가져온다 { 날짜: [[공동체, 마을, 이름, 출석여부, 청년ID], ...] } */
function attAll_() {
  const ds = sundays_(), out = {}, need = [];
  ds.forEach(d => { if (('att_' + d) in MEMO_) out[d] = MEMO_['att_' + d]; else need.push('att_' + d); });
  if (need.length) {
    let got = {};
    try { got = CacheService.getScriptCache().getAll(need) || {}; } catch (e) {}
    need.forEach(k => { if (got[k]) { try { out[k.slice(4)] = MEMO_[k] = JSON.parse(got[k]); } catch (e) {} } });
    if (ds.some(d => !out[d])) { buildDayCache_('att_'); ds.forEach(d => out[d] = MEMO_['att_' + d] || []); }
  }
  return out;
}
/** 청년ID별 출석 기록 { id: [[날짜, 'P'|'A'], ...] } (날짜 오름차순, 마을을 옮겨도 이어진다) */
function historyById_(mems) {
  const all = attAll_(), nameToId = {}, hist = {};
  mems.forEach(m => { const k = vkey_(m.comm, m.village) + '|' + m.name; if (!(k in nameToId)) nameToId[k] = m.id; });
  const am = allMeet_();
  sundays_().forEach(d => !am[d] && (all[d] || []).forEach(r => {   // 전체모임 · 프리데이 주일은 출석률·연속 결석에서 뺀다
    const id = r[4] || nameToId[vkey_(r[0], r[1]) + '|' + r[2]];
    if (id) (hist[id] = hist[id] || []).push([d, r[3] === '출석' ? 'P' : 'A']);
  }));
  return hist;
}
/** before 날짜 전까지, 가장 최근부터 이어진 연속 결석 주 수 (출석하면 0부터 다시) */
function absentStreak_(h, before) {
  let n = 0;
  for (let i = (h || []).length - 1; i >= 0; i--) {
    if (before && h[i][0] >= before) continue;
    if (h[i][1] === 'P') break;
    n++;
  }
  return n;
}

/* ================= 전체모임 · 프리데이 주일 ================= */
// 관리자 · 임원이 '전체모임' 또는 '프리데이'로 지정한 주일: 모든 마을이 출석체크를 하지 않고, 출석률 · 연속 결석 계산에서 빠진다.
// 스크립트 속성 'special'에 { 날짜: 종류 }로 저장 (이미 체크한 기록은 지우지 않고 계산에서만 뺀다)
const SPECIAL_TYPES = ['전체모임', '프리데이'];
function special_() {
  if (MEMO_.special) return MEMO_.special;
  const P = PropertiesService.getScriptProperties();
  let m = {};
  try { m = JSON.parse(P.getProperty('special') || '{}') || {}; } catch (e) {}
  try { JSON.parse(P.getProperty('allmeet') || '[]').forEach(d => { if (!m[d]) m[d] = '전체모임'; }); } catch (e) {}   // 예전 방식으로 저장된 전체모임
  return (MEMO_.special = m);
}
const allMeet_ = () => special_();   // 출석에서 빼는 주일 { 날짜: 종류 }
function specialYear_() {
  const m = special_(), out = {};
  Object.keys(m).filter(d => +d.slice(0, 4) === yearOf_()).sort().forEach(d => { out[d] = m[d]; });
  return out;
}
const allMeetList_ = () => Object.keys(specialYear_());
/** (관리자 · 임원) 주일을 전체모임 / 프리데이로 지정하거나(type) 해제(type '') → 올해 지정 목록 { 날짜: 종류 } */
function setSpecialSunday(token, date, type) {
  const a = auth_(token);
  if (!can_(a, 'special')) throw new Error('전체모임 · 프리데이 지정 권한이 없습니다.');
  date = str_(date); validDate_(date); type = str_(type);
  if (sundays_().indexOf(date) < 0) throw new Error('주일만 지정할 수 있습니다.');
  if (type && SPECIAL_TYPES.indexOf(type) < 0) throw new Error('지정할 수 없는 종류입니다.');
  return withLock_(() => {
    MEMO_.special = null;
    const m = Object.assign({}, special_());
    if (type) m[date] = type; else delete m[date];
    const P = PropertiesService.getScriptProperties();
    P.setProperty('special', JSON.stringify(m));
    P.deleteProperty('allmeet');
    MEMO_.special = null;
    return specialYear_();
  });
}

/* ================= 화면용 API ================= */
/** fresh: 화면의 새로고침 버튼 — 시트에서 손으로 고친 계정·명단·마을원을 바로 반영 */
function bootstrap(token, fresh) {
  if (fresh) cDel_(['acc', 'youth', 'mem']);
  const a = auth_(token);
  const mems = memRows_();
  const comms = viewAll_(a) ? allVillages_(mems).map(x => x.comm).filter((c, i, arr) => c && arr.indexOf(c) === i) : [a.comm].filter(Boolean);
  return { user: publicUser_(a), villages: allowedVillages_(a, mems), editable: editableVillages_(a, mems).map(x => vkey_(x.comm, x.village)), manage: manageVillages_(a, mems).map(x => vkey_(x.comm, x.village)), comms: comms, year: yearOf_(), special: specialYear_(), winOv: winOvYear_(),
    season: activeSeason_(), seasons: a.role === ROLE.ADMIN ? seasons_() : null };
}

function getWeek(token, date, comm, village) {
  const a = auth_(token);
  const mems = memRows_();
  validDate_(date); checkVillage_(a, comm, village, mems);
  const ym = youthMap_();
  const inVillage = mems.filter(m => m.comm === comm && m.village === village);
  const hist = historyById_(mems);
  const members = inVillage.filter(m => activeOn_(m, date)).map(m => ({ id: m.id, name: (ym[m.id] && ym[m.id].name) || m.name, birth: (ym[m.id] && ym[m.id].birth) || '', bday: (ym[m.id] && ym[m.id].bday) || '', streak: absentStreak_(hist[m.id], date) }));
  // 이 날짜의 출석 기록: 마을별로 체크(출석/결석)된 청년ID 모으기
  const nameToIdAll = {};
  mems.forEach(m => { const k = vkey_(m.comm, m.village) + '|' + m.name; if (!(k in nameToIdAll)) nameToIdAll[k] = m.id; });
  const checked = {}, status = {};
  attByDate_(date).forEach(r => {
    const c = r[0], v = r[1], k = vkey_(c, v);
    const id = r[4] || nameToIdAll[k + '|' + r[2]];
    if (!id) return;
    (checked[k] = checked[k] || {})[id] = 1;
    if (c === comm && v === village) status[id] = r[3] === '출석' ? 'P' : 'A';
  });
  // 완료 = 재적 마을원 모두 출석 또는 결석이 체크된 마을
  const done = {};
  allowedVillages_(a, mems).forEach(x => {
    const k = vkey_(x.comm, x.village);
    const act = mems.filter(m => m.comm === x.comm && m.village === x.village && activeOn_(m, date));
    if (act.every(m => checked[k] && checked[k][m.id])) done[k] = 1;
  });
  let week = null;
  weekByDate_(date).forEach(r => { if (r[0] === comm && r[1] === village) week = { savedBy: r[4], savedAt: r[5] }; });
  const sp = allMeet_()[date] || '';
  const win = isSuperAcc_(a) ? '' : attWindow_(date);   // 출석체크 기간 밖이면 확인만
  const editable = !sp && !win && editableVillages_(a, mems).some(x => x.comm === comm && x.village === village);
  return { members: members, status: status, week: week, done: Object.keys(done), editable: editable, allMeet: !!sp, special: sp, attWin: win, winOv: winOv_()[date] || '' };
}

function saveWeek(token, p) {
  const a = auth_(token);
  const date = str_(p.date), comm = str_(p.comm), village = str_(p.village);
  validDate_(date);
  if (allMeet_()[date]) throw new Error(allMeet_()[date] + ' 주일이라 출석체크를 할 수 없습니다.');
  if (!can_(a, 'att')) throw new Error('출석체크 권한이 없습니다.');
  attWindowCheck_(a, date);
  // 잠금 밖에서 미리 계산 (기다리는 시간을 줄이려고)
  const mems = memRows_();
  checkEditVillage_(a, comm, village, mems);
  const ym = youthMap_();
  const members = mems.filter(m => m.comm === comm && m.village === village && activeOn_(m, date));
  const status = p.status || {};
  const ts = now_();
  const attRows = members.filter(m => status[m.id] === 'P' || status[m.id] === 'A')
    .map(m => [date, comm, village, (ym[m.id] && ym[m.id].name) || m.name, status[m.id] === 'P' ? '출석' : '결석', a.name, ts, m.id]);
  const present = attRows.filter(r => r[4] === '출석').length;
  const weekRow = [date, comm, village, present, members.length, a.name, ts];
  // 잠금 안에서는 지우고 쓰기만
  return withLock_(() => {
    const att = sheet_(SH.ATT), week = sheet_(SH.WEEK);
    deleteMatching_(att, date, comm, village);
    deleteMatching_(week, date, comm, village);
    if (attRows.length) att.getRange(att.getLastRow() + 1, 1, attRows.length, 8).setValues(attRows);
    week.getRange(week.getLastRow() + 1, 1, 1, 7).setValues([weekRow]);
    SpreadsheetApp.flush();
    patchDayCache_('att_', date, comm, village, attRows.map(r => [r[1], r[2], r[3], r[4], r[7]]));
    patchDayCache_('wk_', date, comm, village, [[comm, village, present, members.length, a.name, ts]]);
    return { savedAt: ts, savedBy: a.name, present: present, total: members.length };
  });
}

/** 같은 날짜·공동체·마을의 기존 기록을 지운다. 날짜 칸을 '찾기'로 바로 찾아서 시트 전체를 읽지 않는다. */
function deleteMatching_(sh, date, comm, village) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const found = sh.getRange(2, 1, last - 1, 1).createTextFinder(date).matchEntireCell(true).findAll();
  if (!found.length) return;
  const rows = found.map(r => r.getRow());
  const lo = Math.min.apply(null, rows), hi = Math.max.apply(null, rows);
  const vals = sh.getRange(lo, 1, hi - lo + 1, 3).getValues();
  const hits = rows.filter(r => str_(vals[r - lo][1]) === comm && str_(vals[r - lo][2]) === village).sort((x, y) => y - x);
  // 아래쪽부터 연속 구간 단위로 삭제
  for (let i = 0; i < hits.length;) {
    let start = hits[i], j = i;
    while (j + 1 < hits.length && hits[j + 1] === start - 1) { start--; j++; }
    sh.deleteRows(start, hits[i] - start + 1);
    i = j + 1;
  }
}

/** 마을원 추가용 청년 검색 (연락처는 내보내지 않음) */
function searchYouth(token, q) {
  auth_(token);
  q = str_(q).replace(/\s+/g, '');
  if (!q) return [];
  const mems = memRows_().filter(active_);
  const where = {};
  mems.forEach(m => { (where[m.id] = where[m.id] || []).push(place_(m.comm, m.village)); });
  return youthRows_()
    .filter(y => y.name.replace(/\s+/g, '').indexOf(q) >= 0 || (y.birth && y.birth.indexOf(q) >= 0))
    .slice(0, 30)
    .map(y => ({ id: y.id, name: y.name, gender: y.gender, birth: y.birth, type: y.type, where: where[y.id] || [] }));
}

/** 청년명단의 사람을 마을원으로 추가 */
function addMember(token, comm, village, youthId, date) {
  const a = auth_(token);
  if (!can_(a, 'member_add')) throw new Error('마을원 추가 권한이 없습니다.');
  comm = str_(comm); village = str_(village); youthId = str_(youthId);
  date = str_(date); if (date) validDate_(date);   // 이 주일부터 마을원 (그 전 주일 명단에는 안 나옴)
  return withLock_(() => {
    const mems = memRows_(true);
    checkManageVillage_(a, comm, village, mems);
    const y = youthMap_(true)[youthId];
    if (!y) throw new Error('청년명단에서 찾을 수 없습니다.');
    const mine = mems.filter(m => m.id === youthId);
    const here = mine.find(m => m.comm === comm && m.village === village);
    const elsewhere = mine.find(m => active_(m) && !(m.comm === comm && m.village === village));
    if (elsewhere) throw new Error(y.name + ' 님은 이미 ' + place_(elsewhere.comm, elsewhere.village) + ' 소속입니다. 마을 이동은 관리자에게 요청해 주세요.');
    if (here && active_(here)) throw new Error('이미 이 마을 마을원입니다.');
    const sh = sheet_(SH.MEM);
    if (here) sh.getRange(here.row, 4, 1, 3).setValues([['재적', y.id, date]]);
    else sh.appendRow([comm, village, y.name, '재적', y.id, date]);
    cDel_('mem');
    syncMemberTypes_([y.id]);   // 마을에 들어가면 정회원
    return { id: y.id, name: y.name, birth: y.birth, bday: y.bday };
  });
}

/** 청년명단 검색 (관리자·공동체리더·목사·임원) — 최대 50명. 연락처·비고는 관리자·목사·임원에게만 보인다. */
function listYouth(token, q) {
  const a = auth_(token);
  if (!can_(a, 'youth_search')) throw new Error('청년명단을 볼 권한이 없습니다.');
  const admin = viewAll_(a);
  // 띄어쓰기 · 쉼표로 나눈 낱말이 모두 들어 있으면 찾는다 (예: "찬호 89" → 이름에 '찬호', 생년에 '89')
  const terms = str_(q).split(/[\s,]+/).map(t => t.replace(/-/g, '')).filter(Boolean);
  if (!terms.length) return { total: 0, items: [] };
  const where = {};
  memRows_().filter(active_).forEach(m => { (where[m.id] = where[m.id] || []).push(place_(m.comm, m.village)); });
  const hay = y => [y.name.replace(/\s+/g, ''), y.birth || '', admin ? y.phone.replace(/-/g, '') : ''];
  const hits = youthRows_().filter(y => { const h = hay(y); return terms.every(t => h.some(f => f && f.indexOf(t) >= 0)); });
  return { total: hits.length, items: hits.slice(0, 50).map(y => ({ id: y.id, name: y.name, gender: y.gender, birth: y.birth, bday: y.bday, type: y.type, course: y.course || [], phone: admin ? y.phone : '', note: admin ? y.note : '', where: where[y.id] || [] })) };
}

/** (관리자·목사·공동체리더·임원) 청년명단에 새 사람 등록.
 *  이름·성별·생일이 같은 청년이 이미 있으면 등록하지 않고 { dup: [...] }를 돌려준다 → 화면에서 '그래도 등록'(p.force)을 누르면 등록 */
function addYouth(token, p) {
  const a = auth_(token);
  if (!can_(a, 'youth_edit')) throw new Error('청년 등록 권한이 없습니다.');   // 공동체리더는 검색만
  const name = str_(p.name).slice(0, 20), gender = ['남', '여'].indexOf(str_(p.gender)) >= 0 ? str_(p.gender) : '';
  const birth = str_(p.birth).slice(0, 10), phone = phoneDigits_(p.phone).slice(0, 20), note = str_(p.note).slice(0, 100), bday = bday_(p.bday), type = '준회원', course = courses_([].concat(p.course || []).join(','));   // 마을에 들어가면 자동으로 정회원
  if (!name) throw new Error('이름을 입력해 주세요.');
  return withLock_(() => {
    const list = youthRows_(true);
    if (!p.force) {
      const nm = name.replace(/\s+/g, '');
      const same = list.filter(y => y.name.replace(/\s+/g, '') === nm && y.gender === gender && y.bday === bday);
      if (same.length) {
        const where = {};
        memRows_().filter(active_).forEach(m => { (where[m.id] = where[m.id] || []).push(place_(m.comm, m.village)); });
        return { dup: same.slice(0, 5).map(y => ({ name: y.name, gender: y.gender, birth: y.birth, bday: y.bday, type: y.type, where: where[y.id] || [] })) };
      }
    }
    const id = nextYouthId_(list);
    const sh = sheet_(SH.YOUTH), row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 9).setNumberFormat('@')   // 0310, 010… 앞자리 0이 사라지지 않게 글자 형식으로
      .setValues([[id, name, gender, birth, bdaySheet_(bday), phone, note, type, course.join(', ')]]);
    cDel_('youth');
    return { id: id, name: name, gender: gender, birth: birth, bday: bday, type: type, course: course, phone: phone, note: note, where: [] };
  });
}

/** (관리자·목사·공동체리더·임원) 청년 정보 수정. 연락처·비고는 관리자·임원만 바꿀 수 있다. 이름을 바꾸면 마을원 시트의 이름도 맞춘다. */
function updateYouth(token, p) {
  const a = auth_(token);
  if (!can_(a, 'youth_edit')) throw new Error('청년 정보 수정 권한이 없습니다.');   // 공동체리더는 검색만
  const full = a.role === ROLE.ADMIN || a.role === ROLE.EXEC;   // 연락처·비고 수정: 관리자 · 임원
  const id = str_(p.id);
  const name = str_(p.name).slice(0, 20), gender = ['남', '여'].indexOf(str_(p.gender)) >= 0 ? str_(p.gender) : '';
  const birth = str_(p.birth).slice(0, 10), bday = bday_(p.bday), course = courses_([].concat(p.course || []).join(','));
  if (!name) throw new Error('이름을 입력해 주세요.');
  return withLock_(() => {
    const list = youthRows_(true);
    const y = list.find(x => x.id === id);
    if (!y) throw new Error('청년명단에서 찾을 수 없습니다. 새로고침해 주세요.');
    if (list.some(x => x.id !== id && x.name === name && x.birth === birth)) throw new Error('같은 이름' + (birth ? '·생년' : '') + '의 청년이 이미 있습니다.');
    const phone = full ? phoneDigits_(p.phone).slice(0, 20) : y.phone;
    const note = full ? str_(p.note).slice(0, 100) : y.note;
    const sh = sheet_(SH.YOUTH);
    sh.getRange(y.row, 2, 1, 6).setNumberFormat('@')
      .setValues([[name, gender, birth, bdaySheet_(bday), phone, note]]);   // 회원구분(H열)은 마을 소속에 따라 자동
    sh.getRange(y.row, 9).setValue(course.join(', '));   // 성경공부 이수 과정
    if (name !== y.name) {
      const mem = sheet_(SH.MEM);
      memRows_(true).filter(m => m.id === id).forEach(m => mem.getRange(m.row, 3, 1, 1).setValues([[name]]));
      cDel_('mem');
    }
    cDel_('youth');
    const where = memRows_(true).filter(m => m.id === id && active_(m)).map(m => place_(m.comm, m.village));
    const type = where.length ? '정회원' : '준회원';
    if (y.type !== type) { sh.getRange(y.row, 8).setValue(type); cDel_('youth'); }
    return { id: id, name: name, gender: gender, birth: birth, bday: bday, type: type, course: course, phone: full ? phone : '', note: full ? note : '', where: where };
  });
}

/** 현황: 권한 안의 마을들의 주간기록(해당 월) */
function getStats(token, month) {
  const a = auth_(token);
  if (!can_(a, 'stats')) throw new Error('현황을 볼 권한이 없습니다.');
  const mems = memRows_();
  const villages = allowedVillages_(a, mems);
  const allowed = {};
  villages.forEach(x => allowed[vkey_(x.comm, x.village)] = 1);
  const m = ('0' + month).slice(-2);
  const rows = [];
  const am = allMeet_();
  sundays_().filter(d => d.slice(5, 7) === m && !am[d]).forEach(d => weekByDate_(d).forEach(r => {   // 전체모임 주일은 빼고
    if (allowed[vkey_(r[0], r[1])]) rows.push({ date: d, comm: r[0], village: r[1], present: r[2], total: r[3] });
  }));
  const memberCount = {};
  mems.filter(active_).forEach(x => { const k = vkey_(x.comm, x.village); memberCount[k] = (memberCount[k] || 0) + 1; });
  return { villages: villages, rows: rows, memberCount: memberCount, special: specialYear_() };
}

/** (System 관리자) 관리 홈 요약: 계정 수 · 청년 수 */
function adminSummary(token) {
  requireSuper_(auth_(token));
  return { accounts: accounts_().length, youth: youthRows_().length };
}

/** 청년명단 탭 '마을원 정보': 볼 수 있는 마을의 마을원 정보 + 올해 출석률 + 연속 결석 주 수 */
/** (System 관리자) 마을원을 마을에서 해제 — 마을원 시트 상태를 '제외'로 (지난 출석 기록은 그대로) */
function removeMember(token, comm, village, youthId) {
  const a = auth_(token);
  if (a.role !== ROLE.ADMIN) throw new Error('마을원 해제는 System 관리자만 할 수 있습니다.');
  comm = str_(comm); village = str_(village); youthId = str_(youthId);
  return withLock_(() => {
    const mems = memRows_(true);
    const rows = mems.filter(m => m.id === youthId && m.comm === comm && m.village === village && active_(m));
    if (!rows.length) throw new Error('이미 이 마을 마을원이 아닙니다.');
    const sh = sheet_(SH.MEM);
    rows.forEach(m => sh.getRange(m.row, 4).setValue('제외'));
    cDel_('mem');
    syncMemberTypes_([youthId]);   // 어느 마을에도 없으면 준회원
    return { id: youthId, name: rows[0].name };
  });
}

function getVillageMembers(token, comm, village) {
  const a = auth_(token);
  const mems = memRows_();
  comm = str_(comm); village = str_(village);
  if (!allowedVillages_(a, mems).some(x => x.comm === comm && x.village === village)) throw new Error('이 마을을 볼 권한이 없습니다.');
  const hist = historyById_(mems), ym = youthMap_(), seen = {}, out = [], full = viewAll_(a);
  mems.filter(x => active_(x) && x.comm === comm && x.village === village).forEach(x => {
    if (seen[x.id]) return; seen[x.id] = 1;
    const y = ym[x.id] || {}, h = hist[x.id] || [];
    let p = 0, ab = 0; h.forEach(([, s]) => { if (s === 'P') p++; else ab++; });
    out.push({ id: x.id, name: y.name || x.name, type: y.type || '', course: y.course || [], gender: y.gender || '', birth: y.birth || '', bday: y.bday || '',
      phone: y.phone || '', note: full ? (y.note || '') : '', start: x.start || '', p: p, a: ab, streak: absentStreak_(h) });
  });
  return out.sort((x, y) => x.name.localeCompare(y.name, 'ko'));
}

/** 현황에서 마을을 눌렀을 때: 그 마을 청년들의 이 달 / 올해 출석·결석 수와 지금 연속 결석 주 수 */
function getVillageYouth(token, comm, village, month) {
  const a = auth_(token);
  const mems = memRows_();
  comm = str_(comm); village = str_(village);
  if (!allowedVillages_(a, mems).some(x => x.comm === comm && x.village === village)) throw new Error('이 마을을 볼 권한이 없습니다.');
  const m = ('0' + month).slice(-2);
  const hist = historyById_(mems), ym = youthMap_(), seen = {}, youth = [];
  mems.filter(x => active_(x) && x.comm === comm && x.village === village).forEach(x => {
    if (seen[x.id]) return; seen[x.id] = 1;
    const h = hist[x.id] || [];
    let mp = 0, ma = 0, yp = 0, ya = 0;
    h.forEach(([d, s]) => { if (s === 'P') yp++; else ya++; if (d.slice(5, 7) === m) { if (s === 'P') mp++; else ma++; } });
    youth.push({ id: x.id, name: (ym[x.id] && ym[x.id].name) || x.name, type: (ym[x.id] && ym[x.id].type) || '', mp: mp, ma: ma, yp: yp, ya: ya, streak: absentStreak_(h) });
  });
  return youth;
}

/** 엑셀용 데이터 (관리자: 전체, 공동체리더: 자기 공동체) */
function getExport(token) {
  const a = auth_(token);
  if (!can_(a, 'excel')) throw new Error('엑셀 다운로드 권한이 없습니다.');
  const mems = memRows_();
  const villages = allowedVillages_(a, mems);
  const allowed = {};
  villages.forEach(x => allowed[vkey_(x.comm, x.village)] = 1);
  const ok = r => allowed[vkey_(str_(r[1]), str_(r[2]))];
  const ym = youthMap_();
  const nameToId = {};
  mems.forEach(m => { const k = vkey_(m.comm, m.village) + '|' + m.name; if (!(k in nameToId)) nameToId[k] = m.id; });
  return {
    allMeet: allMeetList_(),   // 엑셀에서도 전체모임 · 프리데이 주일은 뺀다
    villages: villages,
    members: mems.filter(m => allowed[vkey_(m.comm, m.village)]).map(m => [m.comm, m.village, (ym[m.id] && ym[m.id].name) || m.name, m.status, m.id, m.start, (ym[m.id] && ym[m.id].type) || '']),
    att: rows_(SH.ATT).filter(ok).map(r => [dateStr_(r[0]), str_(r[1]), str_(r[2]), str_(r[3]), str_(r[4]), str_(r[7]) || nameToId[vkey_(str_(r[1]), str_(r[2])) + '|' + str_(r[3])] || '']),
    week: rows_(SH.WEEK).filter(ok).map(r => [dateStr_(r[0]), str_(r[1]), str_(r[2]), Number(r[3]) || 0, Number(r[4]) || 0, str_(r[5]), dateStr_(r[6])]),
  };
}

/* ================= 공지 ================= */
const NOTICE_ALL = '전체';
function noticeRows_() {
  const list = rows_(SH.NOTICE).map((r, i) => ({
    id: str_(r[0]), target: str_(r[1]) || NOTICE_ALL, title: str_(r[2]), body: String(r[3] == null ? '' : r[3]),
    author: str_(r[4]), authorId: str_(r[5]), at: dateStr_(r[6]), pinned: /^(Y|y|예|O|o|TRUE|true|고정)$/.test(str_(r[7])), row: i + 2,
    likes: str_(r[8]).split(',').map(str_).filter(Boolean), editedAt: r[9] ? dateStr_(r[9]) : '',
  })).filter(n => n.id && n.title);
  // 고정 공지는 앱 전체에서 하나만: 여러 개 표시돼 있으면 가장 최근 것만 고정으로 본다
  list.forEach(n => { if (n.target !== NOTICE_ALL) n.pinned = false; }); // 고정은 전체 공지만
  const pins = list.filter(n => n.pinned).sort((x, y) => (x.at < y.at ? 1 : x.at > y.at ? -1 : 0) || (x.id < y.id ? 1 : -1));
  pins.slice(1).forEach(n => { n.pinned = false; });
  return list;
}
function canPost_(a) { return can_(a, 'notice'); }   // 공지 올리기: 관리자 · 공동체리더 · 목사 · 임원
function canEditNotice_(a, n) { return a.role === ROLE.ADMIN || (canPost_(a) && n.authorId === a.id); }   // 관리자는 모두, 나머지는 내가 쓴 공지만

/* 읽음 표시: 계정별로 읽은 공지ID를 스크립트 속성에 저장 (기기를 바꿔도 유지) */
function readSet_(a) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('r_' + a.id) || '{}'); } catch (e) { return {}; }
}
function saveReadSet_(a, set) {
  const ids = Object.keys(set);
  if (ids.length > 200) { // 오래된 기록 정리: 지금 있는 공지만 남김 (스크립트 속성 하나는 9KB까지라 넉넉히)
    const live = {}; noticeRows_().forEach(n => live[n.id] = 1);
    ids.forEach(id => { if (!live[id]) delete set[id]; });
  }
  PropertiesService.getScriptProperties().setProperty('r_' + a.id, JSON.stringify(set));
}
function markNoticeRead(token, id) {
  const a = auth_(token);
  return withLock_(() => { const s = readSet_(a); s[str_(id)] = nowSec_(); saveReadSet_(a, s); return true; });   // 읽은 시각을 남긴다 (나중에 수정되면 다시 '새 글')
}

/** 내가 볼 수 있는 공지 (고정 공지 전부 + 일반 공지 최신 200개) */
function listNotices(token) {
  const a = auth_(token);
  const read = readSet_(a);
  let count = 0;
  return noticeRows_()
    .filter(n => viewAll_(a) || n.target === NOTICE_ALL || n.target === a.comm)
    .sort((x, y) => (y.pinned - x.pinned) || (x.at < y.at ? 1 : x.at > y.at ? -1 : 0) || (x.id < y.id ? 1 : -1))
    .filter(n => n.pinned || ++count <= 200)
    .map(n => ({ id: n.id, target: n.target, title: n.title, body: n.body, author: n.author, at: n.at, editedAt: n.editedAt, pinned: n.pinned, canEdit: canEditNotice_(a, n), unread: n.authorId !== a.id && (!read[n.id] || (!!n.editedAt && String(read[n.id]) < n.editedAt)), ...likeInfo_(a, n) }));
}

/* 공감(하트): 공지 시트 I열에 누른 계정 아이디를 쉼표로 모아 둔다 */
function likeInfo_(a, n) {
  const names = {}; accounts_().forEach(x => { names[x.id] = x.name; });
  return { likes: n.likes.length, liked: n.likes.indexOf(a.id) >= 0, likers: n.likes.map(id => names[id] || '').filter(Boolean) };
}
/** 공지에 공감 누르기 / 취소 (공지를 볼 수 있는 사람 누구나) */
function toggleNoticeLike(token, id) {
  const a = auth_(token);
  return withLock_(() => {
    const n = noticeRows_().find(x => x.id === str_(id));
    if (!n) throw new Error('공지를 찾을 수 없습니다. 새로고침해 주세요.');
    if (!(viewAll_(a) || n.target === NOTICE_ALL || n.target === a.comm)) throw new Error('이 공지를 볼 권한이 없습니다.');
    const i = n.likes.indexOf(a.id);
    if (i >= 0) n.likes.splice(i, 1); else n.likes.push(a.id);
    const sh = sheet_(SH.NOTICE);
    if (str_(sh.getRange(1, 9, 1, 1).getValues()[0][0]) !== '공감') addHeader_(sh, 9, '공감');
    sh.getRange(n.row, 9, 1, 1).setValues([[n.likes.join(',')]]);
    return likeInfo_(a, n);
  });
}

/** 공지 작성·수정 (관리자: 전체/모든 공동체, 공동체리더: 전체/자기 공동체) */
function saveNotice(token, p) {
  const a = auth_(token);
  if (!canPost_(a)) throw new Error('공지 작성 권한이 없습니다.');
  const title = str_(p.title).slice(0, 60), body = String(p.body == null ? '' : p.body).trim().slice(0, 3000);
  if (!title) throw new Error('제목을 입력해 주세요.');
  let target = str_(p.target) || NOTICE_ALL;
  if (a.role === ROLE.COMM) { if (target !== NOTICE_ALL) target = a.comm; }
  else if (target !== NOTICE_ALL && !allVillages_().some(x => x.comm === target)) throw new Error('없는 공동체입니다.');
  const pinned = p.pinned && target === NOTICE_ALL ? 'Y' : '';
  return withLock_(() => {
    const sh = sheet_(SH.NOTICE);
    if (p.id) {
      const n = noticeRows_().find(x => x.id === str_(p.id));
      if (!n) throw new Error('공지를 찾을 수 없습니다.');
      if (!canEditNotice_(a, n)) throw new Error('이 공지를 수정할 권한이 없습니다.');
      if (pinned) unpinAll_(sh, n.id);
      sh.getRange(n.row, 2, 1, 3).setValues([[target, title, body]]);
      sh.getRange(n.row, 8, 1, 1).setValues([[pinned]]);
      addHeader_(sh, 9, '공감'); addHeader_(sh, 10, '수정시각');
      sh.getRange(n.row, 10, 1, 1).setValues([[nowSec_()]]);   // 수정한 시각 (읽은 사람에게 다시 N 표시)
      return true;
    }
    const id = 'N' + Date.now().toString(36);
    if (pinned) unpinAll_(sh, id);
    sh.appendRow([id, target, title, body, a.name, a.id, now_(), pinned]);
    return true;
  });
}

/** 고정 공지는 하나만: 다른 공지들의 고정을 모두 푼다 */
function unpinAll_(sh, exceptId) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const vals = sh.getRange(2, 1, last - 1, 8).getValues();
  vals.forEach((r, i) => { if (str_(r[0]) !== exceptId && str_(r[7])) sh.getRange(i + 2, 8, 1, 1).setValues([['']]); });
}

function deleteNotice(token, id) {
  const a = auth_(token);
  return withLock_(() => {
    const n = noticeRows_().find(x => x.id === str_(id));
    if (!n) return true;
    if (!canEditNotice_(a, n)) throw new Error('이 공지를 삭제할 권한이 없습니다.');
    sheet_(SH.NOTICE).deleteRows(n.row, 1);
    return true;
  });
}

/* ================= 매달 자동 백업 (구글 드라이브) ================= */
const BACKUP_FOLDER = '청년교구 출석 백업';

/**
 * [최초 1회] 스크립트 편집기에서 직접 실행하세요.
 * 매일 밤 11시쯤 확인해서, 그날이 그 달의 마지막 날이면 시트 전체를 엑셀로 드라이브에 저장합니다.
 */
function setupBackup() {
  requireEditor_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'monthlyBackupCheck') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('monthlyBackupCheck').timeBased().everyDays(1).atHour(23).inTimezone(TZ).create();
  backupFolder_(); // 폴더를 미리 만들어 둠
  Logger.log('자동 백업 예약 완료: 매달 마지막 날 밤 11시쯤 "' + BACKUP_FOLDER + '" 폴더에 저장됩니다.');
}

/** [선택] 지금 바로 백업 한 번 (스크립트 편집기에서 실행해 확인용) */
function backupNow() {
  requireEditor_();
  const url = backupToDrive_();
  Logger.log('백업 완료: ' + url);
}

/** (자동 실행용) 오늘이 마지막 날이고 이번 달 백업이 아직이면 백업 */
function monthlyBackupCheck() {
  const now = new Date();
  const tomorrowDay = Utilities.formatDate(new Date(now.getTime() + 24 * 3600 * 1000), TZ, 'd');
  if (tomorrowDay !== '1') return;                                // 마지막 날이 아니면 아무것도 안 함
  const month = Utilities.formatDate(now, TZ, 'yyyy-MM');
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('lastBackupMonth') === month) return;      // 이번 달은 이미 백업함
  backupToDrive_();
  props.setProperty('lastBackupMonth', month);
}

/** 시트 전체를 .xlsx로 내보내 드라이브 백업 폴더에 저장하고 파일 주소를 돌려준다 */
function backupToDrive_() {
  const ss = SpreadsheetApp.getActive();
  SpreadsheetApp.flush();
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('엑셀 내보내기 실패 (' + res.getResponseCode() + ')');
  const name = yearOf_() + '_청년교구_출석백업_' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') + '.xlsx';
  return backupFolder_().createFile(res.getBlob().setName(name)).getUrl();
}

function backupFolder_() {
  const it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
}

/** 웹앱(리더 화면)에서는 실행되지 않도록: 스크립트 편집기에서 시트 주인이 직접 실행할 때만 허용 */
function requireEditor_() {
  const me = Session.getEffectiveUser().getEmail();
  if (!me || Session.getActiveUser().getEmail() !== me) throw new Error('스크립트 편집기에서 직접 실행해 주세요.');
}

/* ================= 계정 관리 (관리자) ================= */
const ROLES_ = [ROLE.ADMIN, ROLE.COMM, ROLE.PASTOR, ROLE.EXEC, ROLE.LEADER, SUB_LEADER];
const roleNames_ = () => [ROLE.ADMIN].concat(roleTable_().roles.map(r => r.name));

/** (관리자) 계정 목록 — 비밀번호는 보내지 않는다 */
function listAccounts(token) {
  requireAdmin_(auth_(token));
  return accounts_(true).map(a => ({ id: a.id, name: a.name, role: a.title || a.role, comm: a.comm, villages: a.villages }));
}

/** (관리자) 계정 만들기·수정. origId가 있으면 수정, 비밀번호를 비워 두면 그대로 둔다. */
/** 비밀번호 규칙: 8~30자, 영문 · 숫자 · 특수문자를 모두 포함 (공백 불가). 맞지 않으면 안내 문구, 맞으면 '' */
function pwRuleMsg_(pw, label) {
  label = label || '비밀번호';
  if (/\s/.test(pw)) return label + '에는 띄어쓰기를 넣을 수 없습니다.';
  if (pw.length < 8 || pw.length > 30) return label + '는 8~30자로 정해 주세요.';
  if (/[^\x21-\x7e]/.test(pw)) return label + '에는 영문 · 숫자 · 특수문자만 쓸 수 있습니다.';
  if (!/[A-Za-z]/.test(pw) || !/[0-9]/.test(pw) || !/[\x21-\x2f\x3a-\x40\x5b-\x60\x7b-\x7e]/.test(pw)) return label + '는 영문 · 숫자 · 특수문자를 모두 넣어 주세요.';
  return '';
}
function saveAccount(token, p) {
  const me = auth_(token);
  requireAdmin_(me);
  const origId = str_(p.origId), id = str_(p.id), name = str_(p.name).slice(0, 20) || id, pw = str_(p.pw);
  const title = roleNames_().indexOf(str_(p.role)) >= 0 ? str_(p.role) : '';   // 시트에 적는 이름 (마을부리더 · 추가한 권한 포함)
  const role = title ? roleOf_(title) : '';                                     // 권한 판단용 (바탕)
  let comm = str_(p.comm).slice(0, 30);
  let villages = (Array.isArray(p.villages) ? p.villages : str_(p.villages).split(/[,，]/)).map(str_).filter(Boolean);
  if (!/^[A-Za-z0-9._-]{2,30}$/.test(id)) throw new Error('아이디는 영문·숫자·._- 로 2~30자여야 합니다.');
  if (!role) throw new Error('권한을 골라 주세요.');
  if (role === ROLE.ADMIN && id.toLowerCase() !== SUPER_ID) throw new Error('관리자 권한은 System 관리자만 쓸 수 있습니다. 다른 권한을 골라 주세요.');
  if (str_(origId).toLowerCase() === SUPER_ID && (id.toLowerCase() !== SUPER_ID || role !== ROLE.ADMIN)) throw new Error('System 관리자 계정의 아이디와 권한은 바꿀 수 없습니다.');
  if (role === ROLE.ADMIN || role === ROLE.EXEC) { comm = ''; villages = []; }
  if (role === ROLE.COMM && !comm) throw new Error('공동체리더는 공동체를 골라 주세요.');
  if ((role === ROLE.LEADER || role === ROLE.PASTOR) && !villages.length) throw new Error('체크할 마을을 적어 주세요.');
  if (pw && pwRuleMsg_(pw)) throw new Error(pwRuleMsg_(pw));
  return withLock_(() => {
    const list = accounts_(true), sh = sheet_(SH.ACC);
    const other = list.find(a => sameId_(a.id, id) && a.id !== origId);   // 대소문자만 다른 아이디도 같은 아이디로 본다
    if (other) throw new Error('이미 있는 아이디입니다.');
    if (origId) {
      const a = list.find(x => x.id === origId);
      if (!a) throw new Error('계정을 찾을 수 없습니다.');
      if (a.id === me.id && role !== ROLE.ADMIN) throw new Error('내 계정의 관리자 권한은 뺄 수 없습니다.');
      sh.getRange(a.row, 1, 1, 6).setValues([[id, pw || a.pw, name, title, comm, villages.join(', ')]]);
    } else {
      if (!pw) throw new Error('비밀번호를 정해 주세요.');
      sh.appendRow([id, pw, name, title, comm, villages.join(', ')]);
    }
    cDel_('acc');
    return true;
  });
}

/** (관리자) 계정 삭제 — 내 계정은 지울 수 없다. 지우면 그 계정은 바로 로그아웃된다. */
function deleteAccount(token, id) {
  const me = auth_(token);
  requireAdmin_(me);
  id = str_(id);
  if (id === me.id) throw new Error('내 계정은 지울 수 없습니다.');
  return withLock_(() => {
    const a = accounts_(true).find(x => x.id === id);
    if (!a) return true;
    sheet_(SH.ACC).deleteRows(a.row, 1);
    cDel_('acc');
    return true;
  });
}

/* ================= 내 비밀번호 바꾸기 (모든 계정) ================= */
/** 현재 비밀번호를 확인하고 새 비밀번호로 바꾼다. 이 기기는 로그인이 유지되고, 다른 기기는 다시 로그인해야 한다. */
function changePassword(token, current, next) {
  const me = auth_(token);
  current = str_(current); next = str_(next);
  if (pwRuleMsg_(next, '새 비밀번호')) throw new Error(pwRuleMsg_(next, '새 비밀번호'));
  return withLock_(() => {
    const a = accounts_(true).find(x => x.id === me.id);
    if (!a) throw new Error('AUTH');
    if (a.pw !== current) throw new Error('현재 비밀번호가 맞지 않습니다.');
    if (next === current) throw new Error('지금과 다른 비밀번호를 정해 주세요.');
    sheet_(SH.ACC).getRange(a.row, 2, 1, 1).setNumberFormat('@').setValues([[next]]);
    cDel_('acc');
    // 지금 쓰는 기기의 로그인은 새 비밀번호에 맞춰 유지
    const props = PropertiesService.getScriptProperties();
    const raw = props.getProperty('t_' + token);
    if (raw) { const t = JSON.parse(raw); t.pw = hash_(next); props.setProperty('t_' + token, JSON.stringify(t)); }
    return true;
  });
}

/* ================= 연도 관리 (관리자) ================= */
/** (관리자) 지금 연도와 시트에 쌓인 기록 수 */
function getYearInfo(token) {
  requireSuper_(auth_(token));
  const n = name => { const sh = SpreadsheetApp.getActive().getSheetByName(name); return sh ? Math.max(sh.getLastRow() - 1, 0) : 0; };
  let prayer = 0; try { prayer = Math.max(prayerSheet_().getLastRow() - 1, 0); } catch (e) {}
  return { year: yearOf_(), att: n(SH.ATT), week: n(SH.WEEK), mem: n(SH.MEM), notice: n(SH.NOTICE), youth: n(SH.YOUTH), acc: n(SH.ACC),
    prayer: prayer, events: eventRows_().filter(e => e.authorId).length };
}

/**
 * (관리자) 새해 시작하기
 * 1) 지금 시트 전체를 드라이브 '청년교구 출석 백업' 폴더에 구글 시트로 통째로 복사
 * 2) 출석·주간기록 비우기 (+ 선택: 마을원 배정, 공지)
 * 3) 새 연도로 전환
 * 청년명단과 계정은 그대로 둔다. 확인 문구('2027년 초기화')가 맞아야 실행된다.
 */
function startNewYear(token, p) {
  requireSuper_(auth_(token));
  const cur = yearOf_(), next = parseInt(p && p.newYear, 10);
  if (next !== cur + 1) throw new Error('새 연도는 ' + (cur + 1) + '년만 고를 수 있습니다.');
  if (str_(p.confirm) !== cur + '년 초기화') throw new Error("확인 문구를 정확히 입력해 주세요: '" + cur + "년 초기화'");
  return withLock_(() => {
    const ss = SpreadsheetApp.getActive();
    SpreadsheetApp.flush();
    // 1) 백업 (실패하면 아무것도 지우지 않고 멈춘다)
    const name = cur + '년_청년교구_출석_백업_' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd_HHmm');
    let copy;
    try { copy = DriveApp.getFileById(ss.getId()).makeCopy(name, backupFolder_()); }
    catch (e) { throw new Error('백업에 실패해서 아무것도 지우지 않았습니다. (' + e.message + ')'); }
    // 2) 고른 것만 비우기 (청년명단 · 계정은 절대 지우지 않음)
    const targets = clearChosen_(ss, p);
    const props = PropertiesService.getScriptProperties();
    // 3) 새 연도로
    clearCache();
    props.setProperty('year', String(next));
    props.deleteProperty('lastBackupMonth');
    MEMO_.year = next;
    clearCache();
    SpreadsheetApp.flush();
    return { year: next, backupName: name, backupUrl: copy.getUrl(), cleared: targets };
  });
}

/**
 * 새해 시작 · 데이터 초기화에서 고른 것만 비운다 (머리글 줄은 남김). 청년명단 · 계정은 여기서 지우지 않는다.
 * resetAttendance(출석·주간기록, 빠지면 기본 켬) · resetMembers(마을원 배정) · resetNotices(공지)
 * resetPrayers(기도제목 · 임시저장) · resetEvents(계정으로 직접 등록한 일정만)
 */
function clearChosen_(ss, p) {
  const wipe = sh => { if (sh && sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), 1)).clearContent(); };
  const done = [];
  if (p.resetAttendance !== false) { wipe(ss.getSheetByName(SH.ATT)); wipe(ss.getSheetByName(SH.WEEK)); done.push(SH.ATT, SH.WEEK); }
  if (p.resetMembers) { wipe(ss.getSheetByName(SH.MEM)); done.push(SH.MEM); }
  if (p.resetNotices) {
    wipe(ss.getSheetByName(SH.NOTICE)); done.push(SH.NOTICE);
    const props = PropertiesService.getScriptProperties();
    Object.keys(props.getProperties()).forEach(k => { if (k.indexOf('r_') === 0) props.deleteProperty(k); });
  }
  if (p.resetPrayers) {
    try { wipe(prayerSheet_()); wipe(prayerDraftSheet_()); done.push('기도제목'); } catch (e) {}
    MEMO_.prayerSh = null; MEMO_.draftSh = null;
  }
  if (p.resetEvents) {   // 계정으로 등록한 일정(작성자아이디가 있는 줄)만 지운다 — 아래 줄부터 지워야 줄 번호가 안 밀린다
    const sh = ss.getSheetByName(SH.EVENT);
    eventRows_().filter(e => e.authorId).map(e => e.row).sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
    done.push(SH.EVENT);
  }
  return done;
}

/**
 * (관리자) 데이터 초기화 — 연도는 그대로 두고 이 해의 기록만 비운다 (테스트 데이터 정리 등)
 * 백업(선택, 기본 켬) → 출석·주간기록 비우기 (+ 선택: 마을원 배정, 공지). 확인 문구 '데이터 초기화'.
 */
function resetYearData(token, p) {
  requireSuper_(auth_(token));
  p = p || {};
  const cur = yearOf_();
  if (str_(p.confirm) !== '데이터 초기화') throw new Error("확인 문구를 정확히 입력해 주세요: '데이터 초기화'");
  return withLock_(() => {
    const ss = SpreadsheetApp.getActive();
    SpreadsheetApp.flush();
    let name = '', url = '';
    if (p.backup !== false) {
      name = cur + '년_청년교구_초기화전_백업_' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd_HHmm');
      try { url = DriveApp.getFileById(ss.getId()).makeCopy(name, backupFolder_()).getUrl(); }
      catch (e) { throw new Error('백업에 실패해서 아무것도 지우지 않았습니다. (' + e.message + ')'); }
    }
    const targets = clearChosen_(ss, p);
    clearCache();
    SpreadsheetApp.flush();
    return { year: cur, backupName: name, backupUrl: url, cleared: targets };
  });
}

/* ================= 기도제목 (비공개 별도 파일) =================
 * 기도제목은 출석 시트가 아니라 소유자만 열 수 있는 별도 구글 시트 파일에 저장한다.
 * (출석 시트를 공유받은 사람도 기도제목 파일은 열 수 없다)
 * 보기: 목사(전체) · 공동체리더(자기 공동체 마을) · 마을리더(자기 마을) — 관리자는 탭만 보이고 내용은 못 본다 / 마을리더는 출석체크 화면에서 자기 마을 것만 쓰고 고친다.
 */
const PRAYER_FILE = '청년교구 기도제목 (비공개)';
const PRAYER_HEAD = ['날짜', '공동체', '마을', '청년ID', '이름', '기도제목', '작성자', '작성시각', '목사님만'];   // 목사님만: Y면 공동체리더에게 안 보임
function prayerSheet_() {
  if (MEMO_.prayerSh) return MEMO_.prayerSh;
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('prayerSsId');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(PRAYER_FILE);
    props.setProperty('prayerSsId', ss.getId());
    const sh0 = ss.getSheets()[0];
    sh0.setName('기도제목');
    sh0.getRange(1, 1, 1, PRAYER_HEAD.length).setValues([PRAYER_HEAD]).setFontWeight('bold');
    sh0.getRange('A:A').setNumberFormat('@');
    sh0.setFrozenRows(1);
  }
  return (MEMO_.prayerSh = ss.getSheetByName('기도제목') || ss.getSheets()[0]);
}
const canViewPrayer_ = a => a.role !== ROLE.ADMIN && can_(a, 'pray_view');   // 마을리더는 자기 마을만. 관리자는 탭만 보이고 내용은 못 본다
/** 출석체크는 그 주일 당일부터 그 주 토요일까지만 제출·수정 (System 관리자는 예외)
 *  '' = 가능, 'before' = 아직 그 주일이 아님, 'after' = 일주일이 지남 */
/** System 관리자가 주일별로 기간을 직접 풀거나(open) 잠근(lock) 목록 { 날짜: 'open' | 'lock' } */
function winOv_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('winov') || '{}') || {}; } catch (e) { return {}; }
}
function winOvYear_() {
  const m = winOv_(), out = {};
  Object.keys(m).filter(d => +d.slice(0, 4) === yearOf_()).forEach(d => { out[d] = m[d]; });
  return out;
}
/** (System 관리자) 주일 기간 풀기 'open' · 잠그기 'lock' · 자동으로 '' → 올해 목록 */
function setWeekWindow(token, date, mode) {
  requireAdmin_(auth_(token));
  date = str_(date); validDate_(date); mode = str_(mode);
  if (sundays_().indexOf(date) < 0) throw new Error('주일만 정할 수 있습니다.');
  if (mode && mode !== 'open' && mode !== 'lock') throw new Error('정할 수 없는 값입니다.');
  return withLock_(() => {
    const m = winOv_();
    if (mode) m[date] = mode; else delete m[date];
    PropertiesService.getScriptProperties().setProperty('winov', JSON.stringify(m));
    return winOvYear_();
  });
}
/** '' = 가능, 'before' = 아직 그 주일이 아님, 'after' = 일주일이 지남, 'lock' = System 관리자가 잠금 */
function attWindow_(date) {
  const ov = winOv_()[date];
  if (ov === 'open') return '';
  if (ov === 'lock') return 'lock';
  const [y, m, d] = date.split('-').map(Number);
  const limit = new Date(Date.UTC(y, m - 1, d + 7)).toISOString().slice(0, 10);
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  return today < date ? 'before' : today >= limit ? 'after' : '';
}
function attWindowCheck_(a, date) {
  if (isSuperAcc_(a)) return;
  const w = attWindow_(date);
  if (w === 'before') throw new Error('아직 출석체크를 할 수 없습니다. 그 주일 당일부터 할 수 있습니다.');
  if (w === 'after') throw new Error('일주일이 지나서 이 주일 출석은 수정할 수 없습니다.');
  if (w === 'lock') throw new Error('이 주일 출석체크는 잠겨 있습니다.');
}
/** 기도제목도 출석처럼 그 주일 당일부터 그 주 토요일까지만 작성·수정 */
function prayerWindowCheck_(date) {
  const w = attWindow_(date);
  if (w === 'before') throw new Error('아직 기도제목을 작성할 수 없습니다. 그 주일 당일부터 할 수 있습니다.');
  if (w === 'after') throw new Error('일주일이 지나서 이 주일 기도제목은 작성·수정할 수 없습니다.');
  if (w === 'lock') throw new Error('이 주일 기도제목은 잠겨 있습니다.');
}
/** 기도제목은 그 주일부터 일주일(토요일)까지만 작성·수정 — 다음 주일부터 마감 */
function prayerClosed_(date) {
  const [y, m, d] = date.split('-').map(Number);
  const limit = new Date(Date.UTC(y, m - 1, d + 7)).toISOString().slice(0, 10);
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') >= limit;
}
function noAdminPrayer_(a) { if (a.role === ROLE.ADMIN) throw new Error('관리자 계정은 기도제목을 볼 수 없습니다.'); }
/** 기도제목을 볼 수 있는 마을: 관리자·목사 전체, 공동체리더 자기 공동체(+계정에 적은 단독 마을), 그 밖에는 출석체크 가능한 마을 */
function prayerVillages_(a, mems) {
  const all = allVillages_(mems);
  if (a.role === ROLE.PASTOR) return all;
  if (a.role === ROLE.COMM) return commVillages_(a, all);
  return editableVillages_(a, mems);
}
function prayerRows_(date) {
  const sh = prayerSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, PRAYER_HEAD.length).getValues()
    .map((r, i) => ({ date: dateStr_(r[0]), comm: str_(r[1]), village: str_(r[2]), id: str_(r[3]), name: str_(r[4]), text: String(r[5] == null ? '' : r[5]), by: str_(r[6]), at: r[7] instanceof Date ? Utilities.formatDate(r[7], TZ, 'yyyy-MM-dd HH:mm:ss') : str_(r[7]), po: str_(r[8]) === 'Y', row: i + 2 }))
    .filter(r => r.date === date);
}

/** 기도제목 '새 글' 표시용: 계정별로 마을·주일마다 마지막으로 본 시각 (최근 10주만 보관) */
function prayerSeen_(a) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('ps_' + a.id) || '{}'); } catch (e) { return {}; } }
function savePrayerSeen_(a, s) {
  const cut = Utilities.formatDate(new Date(Date.now() - 70 * 864e5), TZ, 'yyyy-MM-dd');
  Object.keys(s).forEach(k => { if (k.slice(0, 10) < cut) delete s[k]; });
  PropertiesService.getScriptProperties().setProperty('ps_' + a.id, JSON.stringify(s));
}
const seenKey_ = (date, comm, village) => date + '|' + vkey_(comm, village);
/** [기도제목] 탭에서 마을을 펼치면: 지금까지 올라온 기도제목을 읽은 것으로 */
function markPrayerSeen(token, date, comm, village, at) {
  const a = auth_(token);
  if (!canViewPrayer_(a)) return false;
  return withLock_(() => { const s = prayerSeen_(a), k = seenKey_(str_(date), str_(comm), str_(village)); if (!s[k] || s[k] < str_(at)) { s[k] = str_(at); savePrayerSeen_(a, s); } return true; });
}

/* 임시저장: [완료]를 누르면 여기에만 저장되고, [제출하기]를 눌러야 기도제목 시트로 옮겨져 목사님·공동체리더가 볼 수 있다 */
const DRAFT_HEAD = ['날짜', '공동체', '마을', '청년ID', '기도제목', '저장자', '저장시각', '목사님만'];
function prayerDraftSheet_() {
  if (MEMO_.draftSh) return MEMO_.draftSh;
  const ss = prayerSheet_().getParent();
  let sh = ss.getSheetByName('임시저장');
  if (!sh) {
    sh = ss.insertSheet('임시저장');
    sh.getRange(1, 1, 1, DRAFT_HEAD.length).setValues([DRAFT_HEAD]).setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('@');
  }
  return (MEMO_.draftSh = sh);
}
function draftRows_(date, comm, village) {
  const sh = prayerDraftSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, DRAFT_HEAD.length).getValues()
    .map((r, i) => ({ date: dateStr_(r[0]), comm: str_(r[1]), village: str_(r[2]), id: str_(r[3]), text: String(r[4] == null ? '' : r[4]), po: str_(r[7]) === 'Y', row: i + 2 }))
    .filter(r => r.date === date && r.comm === comm && r.village === village);
}
function prayerWriteCheck_(a, date, comm, village) {
  noAdminPrayer_(a);
  validDate_(date);
  checkEditVillage_(a, comm, village);
}

/** 출석체크 화면 [기도제목] 탭: 제출된 것 { 청년ID: 내용 } + 임시저장한 것 + 마지막 제출 정보 */
function getPrayers(token, date, comm, village) {
  const a = auth_(token);
  comm = str_(comm); village = str_(village);
  prayerWriteCheck_(a, date, comm, village);
  const items = {}, drafts = {}, itemsPo = {}, draftsPo = {}; let at = '', by = '';
  prayerRows_(date).filter(r => r.comm === comm && r.village === village).forEach(r => { items[r.id] = r.text; if (r.po) itemsPo[r.id] = true; if (r.at > at) { at = r.at; by = r.by; } });
  draftRows_(date, comm, village).forEach(r => { drafts[r.id] = r.text; if (r.po) draftsPo[r.id] = true; });
  return { items, drafts, itemsPo, draftsPo, at, by };
}

/** [완료]: 한 사람 기도제목을 임시저장 (아직 목사님·공동체리더에게는 안 보임) */
function savePrayerDraft(token, p) {
  const a = auth_(token);
  if (!can_(a, 'pray_write')) throw new Error('기도제목 작성 권한이 없습니다.');
  const date = str_(p.date), comm = str_(p.comm), village = str_(p.village), id = str_(p.id);
  prayerWriteCheck_(a, date, comm, village);
  prayerWindowCheck_(date);
  if (allMeet_()[date] === '프리데이') throw new Error('프리데이에는 기도제목을 작성하지 않습니다.');
  if (!id) throw new Error('마을원을 찾을 수 없습니다.');
  const text = String(p.text == null ? '' : p.text).trim().slice(0, 1000);
  return withLock_(() => {
    const sh = prayerDraftSheet_(), now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const cur = draftRows_(date, comm, village).find(r => r.id === id);
    const row = [date, comm, village, id, text, a.name, now, p.pastorOnly ? 'Y' : ''];
    addHeader_(sh, 8, '목사님만');
    if (cur) sh.getRange(cur.row, 1, 1, DRAFT_HEAD.length).setNumberFormat('@').setValues([row]);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, DRAFT_HEAD.length).setNumberFormat('@').setValues([row]);
    return true;
  });
}

/** [제출하기]: 임시저장한 것을 기도제목 시트에 반영하고 임시저장은 지운다 */
function submitPrayers(token, p) {
  const a = auth_(token);
  if (!can_(a, 'pray_write')) throw new Error('기도제목 작성 권한이 없습니다.');
  const date = str_(p.date), comm = str_(p.comm), village = str_(p.village);
  prayerWriteCheck_(a, date, comm, village);
  prayerWindowCheck_(date);
  if (allMeet_()[date] === '프리데이') throw new Error('프리데이에는 기도제목을 작성하지 않습니다.');
  return withLock_(() => {
    const items = {}, po = {};
    prayerRows_(date).filter(r => r.comm === comm && r.village === village).forEach(r => { items[r.id] = r.text; po[r.id] = r.po; });
    const drafts = draftRows_(date, comm, village);
    drafts.forEach(r => { items[r.id] = r.text; po[r.id] = r.po; });
    const n = writePrayers_(a, date, comm, village, items, po);
    const dsh = prayerDraftSheet_();
    drafts.map(r => r.row).sort((x, y) => y - x).forEach(r => dsh.deleteRow(r));
    return n;
  });
}

/** 출석체크 화면: 마을원별 기도제목 한 번에 저장 (빈 칸은 지움) — 예전 방식 */
function savePrayers(token, p) {
  const a = auth_(token);
  if (!can_(a, 'pray_write')) throw new Error('기도제목 작성 권한이 없습니다.');
  const date = str_(p.date), comm = str_(p.comm), village = str_(p.village);
  prayerWriteCheck_(a, date, comm, village);
  prayerWindowCheck_(date);
  if (allMeet_()[date] === '프리데이') throw new Error('프리데이에는 기도제목을 작성하지 않습니다.');
  return withLock_(() => { const po = {}; prayerRows_(date).filter(r => r.comm === comm && r.village === village).forEach(r => { po[r.id] = r.po; }); return writePrayers_(a, date, comm, village, p.items || {}, po); });
}
function writePrayers_(a, date, comm, village, items, po) {
  const ym = youthMap_(), sh = prayerSheet_();
  po = po || {};
  addHeader_(sh, 9, '목사님만');
  prayerRows_(date).filter(r => r.comm === comm && r.village === village).map(r => r.row).sort((x, y) => y - x).forEach(r => sh.deleteRow(r));
  const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  const rows = Object.keys(items).map(id => [str_(id), String(items[id] == null ? '' : items[id]).trim().slice(0, 1000)])
    .filter(x => x[0] && x[1])
    .map(([id, text]) => [date, comm, village, id, (ym[id] && ym[id].name) || '', text, a.name, now, po[id] ? 'Y' : '']);
  if (rows.length) {
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, rows.length, PRAYER_HEAD.length).setNumberFormat('@').setValues(rows);
  }
  if (canViewPrayer_(a)) { const s = prayerSeen_(a); s[seenKey_(date, comm, village)] = now; savePrayerSeen_(a, s); }   // 내가 쓴 건 새 글로 안 보이게
  return rows.length;
}

/** 아래 [기도제목] 탭의 빨간 점: 최근 2주 안에 내가 아직 안 본 기도제목이 있으면 true */
function hasNewPrayers(token) {
  const a = auth_(token);
  if (!canViewPrayer_(a)) return false;
  const sh = prayerSheet_();
  if (sh.getLastRow() < 2) return false;
  const allowed = {};
  prayerVillages_(a, memRows_()).forEach(x => allowed[vkey_(x.comm, x.village)] = 1);
  const seen = prayerSeen_(a), cut = Utilities.formatDate(new Date(Date.now() - 15 * 864e5), TZ, 'yyyy-MM-dd');
  return sh.getRange(2, 1, sh.getLastRow() - 1, PRAYER_HEAD.length).getValues().some(r => {
    const date = dateStr_(r[0]); if (!date || date < cut) return false;
    const comm = str_(r[1]), village = str_(r[2]); if (!allowed[vkey_(comm, village)]) return false;
    if (!can_(a, 'pray_po') && str_(r[8]) === 'Y') return false;
    const at = r[7] instanceof Date ? Utilities.formatDate(r[7], TZ, 'yyyy-MM-dd HH:mm:ss') : str_(r[7]);
    return !!at && !(seen[seenKey_(date, comm, village)] >= at);
  });
}

/** [기도제목] 탭: 그 주일의 기도제목을 마을별로 (관리자·목사·공동체리더) */
function listPrayers(token, date) {
  const a = auth_(token);
  if (!canViewPrayer_(a)) throw new Error('기도제목을 볼 권한이 없습니다.');
  validDate_(date);
  const mems = memRows_();
  const vs = prayerVillages_(a, mems), allowed = {};
  vs.forEach(x => allowed[vkey_(x.comm, x.village)] = 1);
  const ym = youthMap_(), by = {}, last = {}, seen = prayerSeen_(a), order = {};
  mems.forEach((m, i) => { const k = vkey_(m.comm, m.village) + '|' + m.id; if (!(k in order)) order[k] = i; });   // 출석체크와 같은 순서 (마을원 시트 순서)
  const hidePo = !can_(a, 'pray_po');   // '목사님만'으로 표시한 기도제목은 공동체리더에게 내용 대신 안내만
  prayerRows_(date).filter(r => allowed[vkey_(r.comm, r.village)]).forEach(r => {
    const k = vkey_(r.comm, r.village), hide = hidePo && r.po;
    (by[k] = by[k] || []).push({ id: r.id, name: (ym[r.id] && ym[r.id].name) || r.name, text: hide ? '' : r.text, by: r.by, pastorOnly: r.po, hidden: hide });
    if (hide) return;   // 내용을 못 보는 기도제목으로는 '새 글' 표시를 하지 않음
    if (!last[k] || r.at > last[k]) last[k] = r.at;
  });
  return vs.map(x => { const k = vkey_(x.comm, x.village), at = last[k] || '';
    return { comm: x.comm, village: x.village, at: at, isNew: !!at && !(seen[seenKey_(date, x.comm, x.village)] >= at),
      items: (by[k] || []).sort((p, q) => (order[k + '|' + p.id] ?? 1e9) - (order[k + '|' + q.id] ?? 1e9) || p.name.localeCompare(q.name, 'ko')) }; });
}

/* ================= 일정 (청년교구 전체 공유 캘린더) =================
 * 모두 볼 수 있고, 관리자 · 목사 · 임원만 올리고 고치고 지울 수 있다.
 */
const canEvent_ = a => can_(a, 'event');
const ymd_ = v => { if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd'); const s = str_(v); return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : ''; };
const hm_ = v => { if (v instanceof Date) return Utilities.formatDate(v, TZ, 'HH:mm'); const s = str_(v); return /^\d{1,2}:\d{2}$/.test(s) ? ('0' + s).slice(-5) : ''; };
function eventRows_() {
  const sh = sheet_(SH.EVENT);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, EVENT_HEAD.length).getValues().map((r, i) => ({
    id: str_(r[0]), date: ymd_(r[1]), end: ymd_(r[2]), time: hm_(r[3]), title: str_(r[4]), place: str_(r[5]), memo: String(r[6] == null ? '' : r[6]),
    author: str_(r[7]), authorId: str_(r[8]), row: i + 2 })).filter(e => e.id && e.date && e.title);
}
/** 모든 일정 (모두 볼 수 있음) */
function listEvents(token) {
  const a = auth_(token), can = canEvent_(a);
  return eventRows_().sort((x, y) => (x.date + x.time < y.date + y.time ? -1 : 1))
    .map(e => ({ id: e.id, date: e.date, end: e.end, time: e.time, title: e.title, place: e.place, memo: e.memo, author: e.author, canEdit: can }));
}
/** 일정 올리기·고치기 (관리자 · 목사 · 임원) */
function saveEvent(token, p) {
  const a = auth_(token);
  if (!canEvent_(a)) throw new Error('일정 등록 권한이 없습니다.');
  const date = ymd_(p.date), end = ymd_(p.end), time = hm_(p.time), title = str_(p.title).slice(0, 60);
  if (!date) throw new Error('날짜를 골라 주세요.');
  if (!title) throw new Error('제목을 입력해 주세요.');
  if (end && end < date) throw new Error('끝나는 날이 시작하는 날보다 빠릅니다.');
  const place = str_(p.place).slice(0, 60), memo = String(p.memo == null ? '' : p.memo).trim().slice(0, 1000);
  return withLock_(() => {
    const sh = sheet_(SH.EVENT), now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    const row = [date, end && end !== date ? end : '', time, title, place, memo, a.name, a.id, now];
    if (p.id) {
      const e = eventRows_().find(x => x.id === str_(p.id));
      if (!e) throw new Error('일정을 찾을 수 없습니다. 새로고침해 주세요.');
      sh.getRange(e.row, 2, 1, row.length).setNumberFormat('@').setValues([row]);
      return e.id;
    }
    const id = 'E' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    const r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, row.length + 1).setNumberFormat('@').setValues([[id].concat(row)]);
    return id;
  });
}
/** 일정 지우기 (관리자 · 목사 · 임원) */
function deleteEvent(token, id) {
  const a = auth_(token);
  if (!canEvent_(a)) throw new Error('일정 등록 권한이 없습니다.');
  return withLock_(() => {
    const e = eventRows_().find(x => x.id === str_(id));
    if (e) sheet_(SH.EVENT).deleteRow(e.row);
    return true;
  });
}

/* ================= 데이터 편집 (System 관리자) =================
 * 구글 시트를 직접 열어 고치던 일을 앱 관리 화면에서 한다.
 * 기도제목은 관리자도 볼 수 없으므로 여기에 나오지 않는다.
 */
const DATA_SHEETS_ = [SH.YOUTH, SH.MEM, SH.ATT, SH.WEEK, SH.NOTICE, SH.EVENT, SH.ACC];
function dataSheet_(name) {
  if (DATA_SHEETS_.indexOf(name) < 0) throw new Error('편집할 수 없는 표입니다.');
  const sh = sheet_(name);
  if (!sh) throw new Error('표를 찾을 수 없습니다.');
  return sh;
}
/** 표 목록 + 행 수 */
function adminDataList(token) {
  requireSuper_(auth_(token));
  return DATA_SHEETS_.map(n => { const sh = sheet_(n); return { name: n, rows: sh ? Math.max(0, sh.getLastRow() - 1) : 0 }; });
}
/** 표 하나 전체 (머리글 + 행). 계정 표의 비밀번호는 가려서 보낸다. */
function adminDataGet(token, name) {
  requireSuper_(auth_(token));
  const sh = dataSheet_(name);
  const last = sh.getLastRow(), cols = Math.max(sh.getLastColumn(), 1);
  const head = sh.getRange(1, 1, 1, cols).getValues()[0].map(v => str_(v));
  const vals = last >= 2 ? sh.getRange(2, 1, last - 1, cols).getValues() : [];
  const mask = name === SH.ACC ? [1] : [];
  const rows = [];
  vals.forEach((r, i) => {
    if (!r.some(v => str_(v) !== '')) return;
    rows.push({ row: i + 2, v: r.map((v, j) => mask.indexOf(j) >= 0 ? '' : (v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm') : String(v == null ? '' : v))) });
  });
  return { name: name, head: head, rows: rows, mask: mask };
}
/** 행 고치기 (row=0이면 맨 아래에 새로 추가). 가린 칸(비밀번호)을 비워 두면 그대로 둔다. */
function adminDataSave(token, name, row, values) {
  requireSuper_(auth_(token));
  const sh = dataSheet_(name);
  row = parseInt(row, 10) || 0;
  return withLock_(() => {
    const cols = Math.max(sh.getLastColumn(), (values || []).length, 1);
    const head = sh.getRange(1, 1, 1, cols).getValues()[0];
    const v = Array.from({ length: cols }, (_, j) => String(values && values[j] != null ? values[j] : '').slice(0, 2000));
    if (name === SH.ACC) {
      if (!/^[A-Za-z0-9._-]{2,30}$/.test(v[0])) throw new Error('아이디는 영문·숫자·._- 로 2~30자여야 합니다.');
      const dup = accounts_(true).find(a => sameId_(a.id, v[0]) && a.row !== row);
      if (dup) throw new Error('이미 있는 아이디입니다.');
    }
    if (row) {
      if (row < 2 || row > sh.getLastRow()) throw new Error('없는 행입니다. 새로고침해 주세요.');
      const cur = sh.getRange(row, 1, 1, cols).getValues()[0];
      if (name === SH.ACC && !v[1]) v[1] = str_(cur[1]);   // 비밀번호를 비워 두면 그대로
      sh.getRange(row, 1, 1, cols).setNumberFormat('@').setValues([v]);
    } else {
      if (name === SH.ACC && !v[1]) throw new Error('새 계정은 비밀번호를 입력해 주세요.');
      sh.appendRow(v);
      row = sh.getLastRow();
    }
    afterDataEdit_(name);
    return { row: row, head: head.map(h => str_(h)) };
  });
}
/** 행 지우기 */
function adminDataDelete(token, name, row) {
  const me = auth_(token);
  requireSuper_(me);
  const sh = dataSheet_(name);
  row = parseInt(row, 10) || 0;
  return withLock_(() => {
    if (row < 2 || row > sh.getLastRow()) throw new Error('없는 행입니다. 새로고침해 주세요.');
    if (name === SH.ACC && sameId_(sh.getRange(row, 1).getValue(), me.id)) throw new Error('지금 로그인한 내 계정은 지울 수 없습니다.');
    sh.deleteRow(row);
    afterDataEdit_(name);
    return true;
  });
}
function afterDataEdit_(name) {
  Object.keys(MEMO_).forEach(k => delete MEMO_[k]);
  clearCache();
}

/* ================= Cloudflare로 옮기기 =================
 * [스크립트 편집기용] 함수 목록에서 exportForCloudflare 를 고르고 ▶실행
 * → 구글 드라이브 '청년교구 출석 백업' 폴더에 '마을NOTE_이전파일_날짜.json' 이 생긴다.
 * 그 파일을 내려받아 새 마을NOTE의 [관리 → 데이터 가져오기]에 올리면 된다.
 */
function exportForCloudflare() {
  requireEditor_();
  const cell = v => {
    if (v instanceof Date) {
      const hms = Utilities.formatDate(v, TZ, 'HH:mm:ss');
      return Utilities.formatDate(v, TZ, hms === '00:00:00' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
    }
    return v == null ? '' : v;
  };
  const dumpBook = ss => ({
    name: ss.getName(),
    sheets: ss.getSheets().map(sh => {
      const r = sh.getLastRow(), c = sh.getLastColumn();
      return { name: sh.getName(), data: r && c ? sh.getRange(1, 1, r, c).getValues().map(row => row.map(cell)) : [] };
    }),
  });
  const books = { ACTIVE: dumpBook(SpreadsheetApp.getActive()) };
  const props = {};
  const all = PropertiesService.getScriptProperties().getProperties();
  Object.keys(all).forEach(k => { if (!/^(t_|r_)/.test(k)) props[k] = all[k]; });
  if (props.prayerSsId) { try { books[props.prayerSsId] = dumpBook(SpreadsheetApp.openById(props.prayerSsId)); } catch (e) {} }
  const dump = { format: 'maeulnote-1', at: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), books: books, props: props };
  const name = '마을NOTE_이전파일_' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd_HHmm') + '.json';
  const file = backupFolder_().createFile(name, JSON.stringify(dump), 'application/json');
  Logger.log('이전 파일을 만들었습니다: ' + name + ' → ' + file.getUrl());
  return file.getUrl();
}


/* =====================================================================
 * Cloudflare 진입점: 화면 요청은 public/ 의 파일, /api 는 Durable Object로
 * ===================================================================== */

const __API = { addMember, addYouth, adminBackupNotice, adminBackups, adminDataDelete, adminDataGet, adminDataList, adminDataSave, adminDeleteBackup, adminImport, adminSummary, bootstrap, changePassword, deleteAccount, deleteEvent, deleteNotice, deleteSeason, getExport, getPrayers, getRoleTable, getStats, getVillageMembers, getVillageYouth, getWeek, getYearInfo, hasNewPrayers, listAccounts, listEvents, listNotices, listPrayers, listYouth, login, logout, logoutAll, markNoticeRead, markPrayerSeen, removeMember, resetYearData, saveAccount, saveEvent, saveNotice, savePrayerDraft, savePrayers, saveRoleTable, saveSeason, saveWeek, searchYouth, setSpecialSunday, setWeekWindow, startNewYear, submitPrayers, toggleNoticeLike, updateYouth };   // 화면에서 부를 수 있는 서버 함수 (빌드할 때 채워짐)
const __CHUNK_CHARS = 30000;           // 저장소 한 칸에 넣는 글자 수 (넉넉히 작게)
const __AUTO_KEEP = 12;                // 월말 자동 백업을 몇 개까지 남길지

export class AppDO extends DurableObject {
  constructor(ctx, env) {
    super(ctx, env);
    this.ready = null;
    this.meta = null;    // { books: { id: { name, backup, at, sheets: [{ uid, name, chunks }] } } }
  }

  /* ---------- 처음 깨어날 때 저장소에서 전부 읽어 메모리에 올린다 ---------- */
  async load() {
    const st = this.ctx.storage;
    const meta = await st.get('meta');
    __RT.books = {}; __RT.props = {}; __CACHE.clear();
    __RT.dirtyProps = new Set(); __RT.deletedProps = new Set(); __RT.metaDirty = false;
    if (!meta) {
      // 빈 저장소: 기본 시트와 관리자 계정을 만든다 (Code.gs setup)
      __RT.books.ACTIVE = { id: 'ACTIVE', name: '마을NOTE', sheets: [] };
      this.meta = { books: {} };
      __resetMemo();
      setup();
      __RT.metaDirty = true;
      await this.persist();
      return;
    }
    this.meta = meta;
    const keys = [];   // 백업 파일은 내려받을 때만 읽는다 (깨어날 때 빠르게)
    for (const id in meta.books) if (!meta.books[id].backup) for (const s of meta.books[id].sheets) for (let k = 0; k < s.chunks; k++) keys.push(`c:${s.uid}:${k}`);
    const got = new Map();
    for (let i = 0; i < keys.length; i += 128) {
      const m = await st.get(keys.slice(i, i + 128));
      m.forEach((v, k) => got.set(k, v));
    }
    for (const id in meta.books) {
      const bm = meta.books[id];
      const b = { id, name: bm.name, backup: bm.backup, at: bm.at, full: !!bm.full, auto: !!bm.auto, sheets: [] };
      for (const s of bm.sheets) {
        if (bm.backup) { const sh = new Sheet(s.name, [], s.uid); sh.lazy = s.chunks; b.sheets.push(sh); continue; }
        let data = [];
        for (let k = 0; k < s.chunks; k++) data = data.concat(JSON.parse(got.get(`c:${s.uid}:${k}`) || '[]'));
        b.sheets.push(new Sheet(s.name, data, s.uid));
      }
      __RT.books[id] = b;
    }
    const props = await st.list({ prefix: 'p:' });
    props.forEach((v, k) => { __RT.props[k.slice(2)] = v; });
  }

  /* ---------- 바뀐 시트·설정만 저장소에 다시 쓴다 ---------- */
  async persist() {
    const st = this.ctx.storage, puts = {}, dels = [];
    const newMeta = { books: {} };
    const oldUids = new Map();
    for (const id in this.meta.books) for (const s of this.meta.books[id].sheets) oldUids.set(s.uid, s.chunks);
    for (const id in __RT.books) {
      const b = __RT.books[id];
      const bm = { name: b.name, backup: !!b.backup, at: b.at || '', full: !!b.full, auto: !!b.auto, sheets: [] };
      for (const sh of b.sheets) {
        const prevChunks = oldUids.get(sh.uid);
        if (sh.dirty || prevChunks === undefined) {
          // 시트를 글자 수 기준으로 잘라 여러 칸에 나눠 저장
          const chunks = []; let cur = [], len = 0;
          for (const row of sh.data) {
            const s = JSON.stringify(row || []);
            if (cur.length && len + s.length > __CHUNK_CHARS) { chunks.push(cur); cur = []; len = 0; }
            cur.push(row || []); len += s.length + 1;
          }
          if (cur.length || !chunks.length) chunks.push(cur);
          chunks.forEach((c, k) => { puts[`c:${sh.uid}:${k}`] = JSON.stringify(c); });
          for (let k = chunks.length; k < (prevChunks || 0); k++) dels.push(`c:${sh.uid}:${k}`);
          bm.sheets.push({ uid: sh.uid, name: sh.name, chunks: chunks.length });
          sh.dirty = false;
          __RT.metaDirty = true;
        } else {
          bm.sheets.push({ uid: sh.uid, name: sh.name, chunks: prevChunks });
        }
        oldUids.delete(sh.uid);
      }
      newMeta.books[id] = bm;
    }
    // 지워진 시트의 칸도 정리
    oldUids.forEach((n, uid) => { for (let k = 0; k < n; k++) dels.push(`c:${uid}:${k}`); __RT.metaDirty = true; });
    __RT.dirtyProps.forEach(k => { puts['p:' + k] = __RT.props[k]; });
    __RT.deletedProps.forEach(k => dels.push('p:' + k));
    __RT.dirtyProps = new Set(); __RT.deletedProps = new Set();
    if (__RT.metaDirty) { puts.meta = newMeta; this.meta = newMeta; __RT.metaDirty = false; }
    const entries = Object.entries(puts);
    for (let i = 0; i < entries.length; i += 128) await st.put(Object.fromEntries(entries.slice(i, i + 128)));
    for (let i = 0; i < dels.length; i += 128) await st.delete(dels.slice(i, i + 128));
  }

  async fetch(request) {
    if (!this.ready) this.ready = this.load().catch(e => { this.ready = null; throw e; });
    await this.ready;
    const url = new URL(request.url);
    if (url.pathname === '/__cron') return Response.json({ r: await this.cron() });   // 예약 실행 (밖에서는 이 주소로 들어올 수 없음)
    if (url.pathname === '/api/backup') return this.backupDownload(url);
    let body;
    try { body = await request.json(); } catch (e) { return Response.json({ e: '잘못된 요청입니다.' }, { status: 400 }); }
    const fn = String(body.fn || ''), args = Array.isArray(body.args) ? body.args : [];
    const f = __API[fn];
    if (!f) return Response.json({ e: `서버에 ${fn} 기능이 없습니다.` });
    let out;
    __resetMemo();
    try {
      const r = f(...args);
      out = { r: r === undefined ? null : r };
    } catch (e) {
      out = { e: (e && e.message) || String(e) };
    }
    try { await this.persist(); }
    catch (e) { return Response.json({ e: '저장 중 문제가 생겼습니다. 잠시 후 다시 시도해 주세요. (' + e.message + ')' }); }
    return Response.json(out);
  }

  /* 매일 밤 11시(한국 시간)에 Cloudflare가 부른다. 그날이 그달 마지막 날이면 전체 백업을 하나 만든다. */
  async cron() {
    __resetMemo();
    const kst = new Date(Date.now() + 9 * 3600e3), tomorrow = new Date(kst.getTime() + 864e5);
    if (tomorrow.getUTCDate() !== 1) return 'skip';
    const month = kst.toISOString().slice(0, 7);
    if (__RT.props.x_bkMonth === month) return 'done';
    const b = __fullSnapshot('월말_자동백업_' + month, { auto: true });
    Object.keys(__RT.books).filter(id => __RT.books[id].auto)
      .sort((x, y) => (__RT.books[x].at < __RT.books[y].at ? 1 : -1))
      .slice(__AUTO_KEEP).forEach(id => { delete __RT.books[id]; });   // 자동 백업은 최근 12개만 남긴다
    __RT.metaDirty = true;
    PropertiesService.getScriptProperties().setProperty('x_bkMonth', month).setProperty('x_bkPending', b.id);
    await this.persist();
    return 'ok';
  }

  /* 관리자 백업 내려받기: /api/backup?t=토큰&id=백업ID (id 없으면 지금 데이터) */
  async backupDownload(url) {
    __resetMemo();
    try {
      requireSuper_(auth_(url.searchParams.get('t') || ''));
    } catch (e) { return new Response('권한이 없습니다.', { status: 403 }); }
    const id = url.searchParams.get('id') || 'ACTIVE';
    const b = __RT.books[id];
    if (!b) return new Response('없는 백업입니다.', { status: 404 });
    for (const sh of b.sheets) if (sh.lazy) {   // 백업 내용은 지금 읽는다
      const m = await this.ctx.storage.get(Array.from({ length: sh.lazy }, (_, k) => `c:${sh.uid}:${k}`));
      let data = []; for (let k = 0; k < sh.lazy; k++) data = data.concat(JSON.parse(m.get(`c:${sh.uid}:${k}`) || '[]'));
      sh.data = data;
    }
    let dump = __dumpAll(id === 'ACTIVE');
    if (b.full) {   // 전체 백업: 모든 표 + 설정
      const books = {}, props = {};
      b.sheets.forEach(sh => {
        if (sh.name === '\u0001props') { sh.data.forEach(r => { props[r[0]] = String(r[1]); }); return; }
        const [bid, bname, sname] = sh.name.split('\u0001');
        (books[bid] = books[bid] || { name: bname, sheets: [] }).sheets.push({ name: sname, data: sh.data });
      });
      dump = { format: 'maeulnote-1', at: b.at, books, props };
      b.sheets.forEach(sh => { if (sh.lazy) sh.data = []; });
      if (__RT.props.x_bkPending === id) { PropertiesService.getScriptProperties().deleteProperty('x_bkPending'); await this.persist(); }   // 월말 백업을 내려받았으면 알림 끄기
    } else if (id !== 'ACTIVE') { dump.books = { ACTIVE: { name: b.name, sheets: b.sheets.map(s => ({ name: s.name, data: s.data })) } }; b.sheets.forEach(sh => { if (sh.lazy) sh.data = []; }); }
    const name = (id === 'ACTIVE' ? '마을NOTE_백업_' + __formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd_HHmm') : b.name) + '.json';
    return new Response(JSON.stringify(dump), {
      headers: { 'content-type': 'application/json; charset=utf-8', 'content-disposition': `attachment; filename*=UTF-8''${encodeURIComponent(name)}` },
    });
  }
}

/** 지금 데이터 전체 (가져오기 파일과 같은 형식) */
function __dumpAll(withProps) {
  const books = {};
  for (const id in __RT.books) {
    const b = __RT.books[id];
    if (b.backup) continue;
    books[id] = { name: b.name, sheets: b.sheets.map(s => ({ name: s.name, data: s.data })) };
  }
  const props = {};
  if (withProps) Object.keys(__RT.props).forEach(k => { if (!/^(t_|r_|x_)/.test(k)) props[k] = __RT.props[k]; });
  return { format: 'maeulnote-1', at: __formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'), books, props };
}

/** 지금 데이터 전체(모든 표 + 설정)를 백업 하나로 보관한다. 기도제목처럼 따로 있는 표도 함께 들어간다. */
function __fullSnapshot(name, extra) {
  const b = __newBook(name, Object.assign({ backup: true, full: true, at: __formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') }, extra || {}));
  for (const id in __RT.books) {
    const src = __RT.books[id];
    if (src.backup) continue;
    src.sheets.forEach(s => { const c = new Sheet(id + '\u0001' + src.name + '\u0001' + s.name, JSON.parse(JSON.stringify(s.data))); c.dirty = true; b.sheets.push(c); });
  }
  const props = Object.keys(__RT.props).filter(k => !/^(t_|r_|x_)/.test(k)).map(k => [k, __RT.props[k]]);
  const ps = new Sheet('\u0001props', props); ps.dirty = true; b.sheets.push(ps);
  return b;
}

function __resetMemo() {
  try { Object.keys(MEMO_).forEach(k => delete MEMO_[k]); } catch (e) {}
  try { LOCK_DEPTH_ = 0; } catch (e) {}
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (url.pathname === '/api' || url.pathname.startsWith('/api/')) {
      if (request.method !== 'POST' && url.pathname === '/api') return new Response('POST only', { status: 405 });
      const stub = env.APP.get(env.APP.idFromName('main'));
      return stub.fetch(request);
    }
    return env.ASSETS.fetch(request);
  },
  /* 예약 실행 (wrangler.jsonc의 crons) → 월말 자동 백업 */
  async scheduled(event, env, ctx) {
    const stub = env.APP.get(env.APP.idFromName('main'));
    ctx.waitUntil(stub.fetch('https://do/__cron', { method: 'POST' }));
  },
};

/* =====================================================================
 * Cloudflare 전용 관리 기능: 데이터 가져오기 · 백업 목록
 * ===================================================================== */
/** 구글 시트에서 만든 이전 파일(또는 백업 파일)로 데이터를 통째로 바꾼다. 바꾸기 전 지금 데이터는 백업해 둔다. */
function adminImport(token, dump) {
  requireSuper_(auth_(token));
  if (!dump || dump.format !== 'maeulnote-1' || !dump.books || !dump.books.ACTIVE) throw new Error('마을NOTE 이전 파일이 아닙니다.');
  const need = [SH.ACC, SH.YOUTH, SH.MEM];
  const names = (dump.books.ACTIVE.sheets || []).map(s => s.name);
  need.forEach(n => { if (names.indexOf(n) < 0) throw new Error('이전 파일에 "' + n + '" 표가 없습니다.'); });
  // 1) 지금 데이터 백업
  __fullSnapshot('가져오기전_백업_' + __formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd_HHmm'));
  // 2) 바꾸기 (백업 파일들은 남긴다)
  Object.keys(__RT.books).forEach(id => { if (!__RT.books[id].backup) delete __RT.books[id]; });
  Object.keys(dump.books).forEach(id => {
    const src = dump.books[id];
    __RT.books[id] = { id, name: String(src.name || id), sheets: (src.sheets || []).map(s => { const sh = new Sheet(String(s.name), (s.data || []).map(r => (r || []).map(v => (v == null ? '' : v)))); sh.dirty = true; return sh; }) };
  });
  const keepTokens = {};
  Object.keys(__RT.props).forEach(k => { if (/^(t_|x_)/.test(k)) keepTokens[k] = __RT.props[k]; else __RT.deletedProps.add(k); });
  __RT.props = Object.assign({}, keepTokens);
  Object.keys(dump.props || {}).forEach(k => { if (!/^(t_|r_|x_)/.test(k)) { __RT.props[k] = String(dump.props[k]); __RT.dirtyProps.add(k); __RT.deletedProps.delete(k); } });
  __RT.metaDirty = true;
  __CACHE.clear();
  __resetMemo();
  ensureSchema_();
  clearCache();
  const sh = s => { const x = SpreadsheetApp.getActive().getSheetByName(s); return x ? Math.max(0, x.getLastRow() - 1) : 0; };
  return { accounts: sh(SH.ACC), youth: sh(SH.YOUTH), members: sh(SH.MEM), attendance: sh(SH.ATT) };
}
/** 백업 목록 */
function adminBackups(token) {
  requireSuper_(auth_(token));
  return Object.keys(__RT.books).filter(id => __RT.books[id].backup).map(id => ({ id, name: __RT.books[id].name, at: __RT.books[id].at || '' }))
    .sort((a, b) => (a.at < b.at ? 1 : -1));
}
/** System 관리자: 아직 내려받지 않은 월말 자동 백업이 있으면 알려 준다 */
function adminBackupNotice(token) {
  requireSuper_(auth_(token));
  const id = __RT.props.x_bkPending, b = id && __RT.books[id];
  return b ? { id, name: b.name, at: b.at || '' } : null;
}
/** 백업 지우기 */
function adminDeleteBackup(token, id) {
  requireSuper_(auth_(token));
  const b = __RT.books[id];
  if (!b || !b.backup) throw new Error('없는 백업입니다.');
  delete __RT.books[id]; __RT.metaDirty = true;
  if (__RT.props.x_bkPending === id) PropertiesService.getScriptProperties().deleteProperty('x_bkPending');
  return true;
}
