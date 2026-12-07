# 여행 보관함 (Trip Plan Viewer)

PPTX·PDF로 만든 여행 계획을 올리면 브라우저에서 바로 펼쳐 볼 수 있는 정적 웹사이트입니다.

- PDF: [PDF.js](https://mozilla.github.io/pdf.js/) (Apache-2.0)
- PPTX: [pptx-preview](https://github.com/501351981/pptx-preview) (ISC)
- 파일은 브라우저의 IndexedDB에만 저장되며 서버로 전송되지 않습니다.

## 배포
GitHub Pages: Settings → Pages → Source: `main` / `(root)`.

## 로컬 실행
```bash
python3 -m http.server 8000
```
