// 서버 코드 합치기: server/runtime.js + server/Code.gs + server/tail.js → src/index.js
// 사용법: node tools/build.mjs   (Code.gs를 고친 뒤 실행하고, 바뀐 src/index.js를 함께 Commit)
import { readFileSync, writeFileSync } from 'node:fs';
const rd = f => readFileSync(new URL('../' + f, import.meta.url), 'utf8');
const code = rd('server/Code.gs'), rt = rd('server/runtime.js');
let tail = rd('server/tail.js').replace("import { DurableObject } from 'cloudflare:workers';\n", '');
const names = [...code.matchAll(/^function ([A-Za-z][A-Za-z0-9]*)\(token\b/gm)].map(m => m[1]);
const api = [...new Set([...names, 'login', 'adminImport', 'adminBackups', 'adminDeleteBackup'])].sort();
tail = tail.replace('/*__API_FUNCS__*/', api.join(', '));
writeFileSync(new URL('../src/index.js', import.meta.url),
  '// 자동 생성 파일 — server/ 폴더의 runtime.js + Code.gs + tail.js 를 합친 것 (node tools/build.mjs)\n' +
  "import { DurableObject } from 'cloudflare:workers';\n\n" + rt + '\n\n/* ===================== Code.gs ===================== */\n' + code + '\n' + tail);
console.log('src/index.js 만들기 완료 · 서버 함수', api.length + '개');
