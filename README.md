# 마을NOTE (Cloudflare 버전)

계산제일교회 청년교구 마을 관리 웹앱. 구글 Apps Script 버전과 기능·권한이 같고, Cloudflare Workers에서 돌아가서 훨씬 빠르다.

## 폴더 구성

| 경로 | 내용 |
|---|---|
| `public/` | 화면 (index.html, 홈 화면 아이콘, manifest.json) |
| `server/Code.gs` | 서버 코드 (Apps Script 버전과 같은 코드) |
| `server/runtime.js` | Code.gs를 Cloudflare에서 돌리기 위한 '시트 흉내' 런타임 |
| `server/tail.js` | Cloudflare 진입점 (API, 저장소, 데이터 가져오기 · 백업) |
| `src/index.js` | 위 세 파일을 합친 실제 서버 파일 (자동 생성) |
| `wrangler.jsonc` | Cloudflare 설정 |

데이터는 Cloudflare **Durable Object** 저장소에 '시트 모양' 그대로 저장된다.

## 처음 배포하기

1. 이 파일들을 GitHub 저장소에 올린다.
2. Cloudflare 대시보드 → **Workers & Pages** → **Create application** → **Import a repository**
3. 이 저장소를 고르고, 이름은 `ksfirst-youth-note` 그대로 둔다.
   - Build command: 비워 둠
   - Deploy command: `npx wrangler deploy` (기본값)
4. 배포가 끝나면 `https://ksfirst-youth-note.<계정>.workers.dev` 주소가 생긴다.
5. 처음 열면 관리자 계정 `admin` / `change-me-2027` 로 로그인할 수 있다.

## 구글 시트 데이터 옮기기

1. 구글 Apps Script 편집기에서 함수 `exportForCloudflare` 를 ▶실행
2. 구글 드라이브 '청년교구 출석 백업' 폴더에 생긴 `마을NOTE_이전파일_날짜.json` 을 내려받기
3. 새 마을NOTE에 `admin`으로 로그인 → **관리 → 데이터 가져오기** → 파일 올리기
4. 가져오면 계정·비밀번호도 구글 시트와 같아진다.

## 코드를 고칠 때

- 화면: `public/index.html` 을 고치고 Commit → 자동 배포
- 서버: `server/Code.gs` 를 고친 뒤 `node tools/build.mjs` 로 `src/index.js` 를 다시 만들고 함께 Commit

## 백업

- **관리 → 지금 데이터 내려받기**: 전체 데이터를 .json 파일로 받기
- **관리 → 백업 목록**: 새해 시작 · 데이터 초기화 · 가져오기 전에 자동으로 만들어진 백업
- 내려받은 파일은 **데이터 가져오기**로 언제든 되돌릴 수 있다.
