
/* =====================================================================
 * Cloudflare 진입점: 화면 요청은 public/ 의 파일, /api 는 Durable Object로
 * ===================================================================== */
import { DurableObject } from 'cloudflare:workers';

const __API = { /*__API_FUNCS__*/ };   // 화면에서 부를 수 있는 서버 함수 (빌드할 때 채워짐)
const __CHUNK_CHARS = 30000;           // 저장소 한 칸에 넣는 글자 수 (넉넉히 작게)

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
      const b = { id, name: bm.name, backup: bm.backup, at: bm.at, sheets: [] };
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
      const bm = { name: b.name, backup: !!b.backup, at: b.at || '', sheets: [] };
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
    if (url.pathname === '/api/backup') return this.backupDownload(url);
    let body;
    try { body = await request.json(); } catch (e) { return Response.json({ e: '잘못된 요청이에요.' }, { status: 400 }); }
    const fn = String(body.fn || ''), args = Array.isArray(body.args) ? body.args : [];
    const f = __API[fn];
    if (!f) return Response.json({ e: `서버에 ${fn} 기능이 없어요.` });
    let out;
    __resetMemo();
    try {
      const r = f(...args);
      out = { r: r === undefined ? null : r };
    } catch (e) {
      out = { e: (e && e.message) || String(e) };
    }
    try { await this.persist(); }
    catch (e) { return Response.json({ e: '저장 중 문제가 생겼어요. 잠시 후 다시 시도해 주세요. (' + e.message + ')' }); }
    return Response.json(out);
  }

  /* 관리자 백업 내려받기: /api/backup?t=토큰&id=백업ID (id 없으면 지금 데이터) */
  async backupDownload(url) {
    __resetMemo();
    try {
      requireSuper_(auth_(url.searchParams.get('t') || ''));
    } catch (e) { return new Response('권한이 없어요.', { status: 403 }); }
    const id = url.searchParams.get('id') || 'ACTIVE';
    const b = __RT.books[id];
    if (!b) return new Response('없는 백업이에요.', { status: 404 });
    for (const sh of b.sheets) if (sh.lazy) {   // 백업 내용은 지금 읽는다
      const m = await this.ctx.storage.get(Array.from({ length: sh.lazy }, (_, k) => `c:${sh.uid}:${k}`));
      let data = []; for (let k = 0; k < sh.lazy; k++) data = data.concat(JSON.parse(m.get(`c:${sh.uid}:${k}`) || '[]'));
      sh.data = data;
    }
    const dump = __dumpAll(id === 'ACTIVE');
    if (id !== 'ACTIVE') { dump.books = { ACTIVE: { name: b.name, sheets: b.sheets.map(s => ({ name: s.name, data: s.data })) } }; b.sheets.forEach(sh => { if (sh.lazy) sh.data = []; }); }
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
  if (withProps) Object.keys(__RT.props).forEach(k => { if (!/^(t_|r_)/.test(k)) props[k] = __RT.props[k]; });
  return { format: 'maeulnote-1', at: __formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'), books, props };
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
};

/* =====================================================================
 * Cloudflare 전용 관리 기능: 데이터 가져오기 · 백업 목록
 * ===================================================================== */
/** 구글 시트에서 만든 이전 파일(또는 백업 파일)로 데이터를 통째로 바꾼다. 바꾸기 전 지금 데이터는 백업해 둔다. */
function adminImport(token, dump) {
  requireSuper_(auth_(token));
  if (!dump || dump.format !== 'maeulnote-1' || !dump.books || !dump.books.ACTIVE) throw new Error('마을NOTE 이전 파일이 아니에요.');
  const need = [SH.ACC, SH.YOUTH, SH.MEM];
  const names = (dump.books.ACTIVE.sheets || []).map(s => s.name);
  need.forEach(n => { if (names.indexOf(n) < 0) throw new Error('이전 파일에 "' + n + '" 표가 없어요.'); });
  // 1) 지금 데이터 백업
  DriveApp.getFileById('ACTIVE').makeCopy('가져오기전_백업_' + __formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd_HHmm'));
  // 2) 바꾸기 (백업 파일들은 남긴다)
  Object.keys(__RT.books).forEach(id => { if (!__RT.books[id].backup) delete __RT.books[id]; });
  Object.keys(dump.books).forEach(id => {
    const src = dump.books[id];
    __RT.books[id] = { id, name: String(src.name || id), sheets: (src.sheets || []).map(s => { const sh = new Sheet(String(s.name), (s.data || []).map(r => (r || []).map(v => (v == null ? '' : v)))); sh.dirty = true; return sh; }) };
  });
  const keepTokens = {};
  Object.keys(__RT.props).forEach(k => { if (/^t_/.test(k)) keepTokens[k] = __RT.props[k]; else __RT.deletedProps.add(k); });
  __RT.props = Object.assign({}, keepTokens);
  Object.keys(dump.props || {}).forEach(k => { if (!/^(t_|r_)/.test(k)) { __RT.props[k] = String(dump.props[k]); __RT.dirtyProps.add(k); __RT.deletedProps.delete(k); } });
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
/** 백업 지우기 */
function adminDeleteBackup(token, id) {
  requireSuper_(auth_(token));
  const b = __RT.books[id];
  if (!b || !b.backup) throw new Error('없는 백업이에요.');
  delete __RT.books[id]; __RT.metaDirty = true;
  return true;
}
