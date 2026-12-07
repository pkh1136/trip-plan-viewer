# 여행 보관함 (Trip Plan Viewer)

PPTX·PDF로 만든 여행 계획을 올려두고, 여행 중에 휴대폰으로 바로 꺼내 보는 정적 웹사이트입니다.
서버도 빌드 도구도 없이 바닐라 JS(ES 모듈)로만 만들었고, 파일은 **브라우저(IndexedDB)에만** 저장됩니다. 외부 전송·분석·외부 API 호출은 없습니다.

## 기능

**보기**
- PDF(PDF.js)·PPTX(pptx-preview)를 그대로 넘겨 보기, 페이지 목록(썸네일)
- PDF 글자 선택·복사, 문서 안 링크(URL)·본문 속 주소 클릭(새 탭), PPTX 본문 주소 클릭
- 문서 안 검색(PDF·PPTX): 일치 페이지 목록, 이전/다음 결과, 현재 페이지 강조
- 확대/축소: 핀치, 더블탭, Ctrl+휠, +/− 버튼, 폭 맞춤/페이지 맞춤 (PDF는 배율에 맞게 다시 렌더링)
- 전체 화면(iPhone Safari는 CSS 의사 전체 화면으로 대체), 스와이프·방향키·Home/End
- 단축키: `←` `→` 이동, `Home` `End`, `F` 전체 화면, `/` 찾기, `S` 이 페이지 고정, `+` `-` `0` 확대, `Esc` 닫기

**여행 보관함**
- 목적지·기간·메모 입력, 카드에 `D-n` / `여행 중 n일차` / `다녀옴` 배지
- 여행 중 / 다가오는 여행 / 지난 여행 / 날짜 미정 그룹, 정렬(여행 날짜·업로드·이름), 제목·목적지 검색
- 이어 보기(마지막 페이지 기억), `#/v/{id}/{page}` 링크, 자주 보는 페이지 고정(★)과 카드의 빠른 이동 칩
- 삭제 후 5초 동안 실행 취소

**오프라인·이동**
- PWA(홈 화면에 추가): 서비스 워커가 앱 셸을 캐시해서 오프라인에서도 목록과 뷰어가 열립니다
- 공유(Web Share로 원본 파일 전달, 미지원 시 내려받기), 전체 백업/복원(`.tripbak` 단일 파일), 저장 공간 표시, 영구 저장(persist) 안내
- 다크 모드, `prefers-reduced-motion` 대응

## 알려진 한계
- 파일은 기기별 브라우저 저장소에만 있습니다. 다른 기기로 옮기려면 공유 또는 백업 파일을 사용하세요.
- PPTX의 "텍스트에 걸린 하이퍼링크"는 렌더러가 링크로 그리지 않아 클릭되지 않습니다(본문에 적힌 http(s) 주소는 클릭됩니다). 복잡한 도형·차트·SmartArt는 PowerPoint와 다르게 보일 수 있어요. 이럴 땐 PDF로 내보내 올리면 정확합니다.
- 암호가 걸린 파일은 열 수 없습니다.
- 브라우저가 저장 공간을 정리할 수 있으므로 중요한 일정은 백업 파일로 따로 보관하세요.

## 로컬 실행
```bash
python3 -m http.server 8000
# http://localhost:8000
```
서비스 워커는 `localhost` 또는 HTTPS에서만 동작합니다.

## 배포 (GitHub Pages)
Settings → Pages → Source: `Deploy from a branch`, `main` / `(root)`.
새로 배포할 때는 `sw.js`의 `VERSION`을 올리면 이전 캐시가 정리됩니다. 새 파일을 추가했다면 `SHELL` 목록에도 넣으세요.

## 구조
| 파일 | 역할 |
|---|---|
| `index.html`, `style.css` | 화면, 디자인 토큰(`:root` 변수)·다크 모드 |
| `app.js` | 업로드, 삭제(실행 취소), 백업 연결, 라우팅 |
| `library.js` | 목록 그룹·정렬·검색, 카드 |
| `viewer.js` | 뷰어(렌더링, 확대, 전체 화면, 메뉴, 이어 보기·고정) |
| `layers.js`, `search.js` | PDF 텍스트·링크 레이어, 문서 내 검색 |
| `snapshot.js` | PPTX 슬라이드 → 이미지(표지·썸네일) |
| `backup.js`, `db.js`, `ui.js`, `core.js`, `util.js` | 백업, IndexedDB, 대화상자, 라이브러리 설정, 도우미 |
| `sw.js`, `manifest.webmanifest`, `pwa.js`, `icons/` | PWA |

## 오픈소스 라이선스 (`vendor/`)
| 구성 요소 | 라이선스 |
|---|---|
| [PDF.js](https://github.com/mozilla/pdf.js) 6.5.438 (`pdf.min.mjs`, `pdf.worker.min.mjs`, `pdf_viewer.css`, `cmaps/`, `standard_fonts/`) | Apache-2.0 (`vendor/LICENSE-pdfjs.txt`; 표준 폰트는 `standard_fonts/LICENSE_FOXIT`, `LICENSE_LIBERATION`) |
| [pptx-preview](https://www.npmjs.com/package/pptx-preview) 1.0.7 (`pptx-preview.umd.js`) | ISC |
| Noto Sans KR / Noto Serif KR (`fonts/*.woff2`, KS X 1001 글자만 subset) | SIL OFL 1.1 (`vendor/fonts/OFL-*.txt`) |
