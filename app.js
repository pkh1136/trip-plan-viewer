import { DB, patch } from './db.js';
import { $, uid, fmtDate, fmtSize, stripExt, typeOf, bandFor } from './util.js';
import { pdfjsLib, pdfOpts, toast, loadPptx } from './core.js';
import { V, openViewer, closeViewer, setLayerHooks, initViewer, onMenu } from './viewer.js';
import { addPdfLayers, linkify, pageText } from './layers.js';

const MAX_BYTES = 100 * 1024 * 1024;
const setStatus = (m) => ($('status').textContent = m || '');

setLayerHooks({ pdf: addPdfLayers, pptx: linkify });
initViewer({ onBack: () => { location.hash = ''; }, getText: pageText });

/* ---------- Library ---------- */
const urls = [];
async function renderLibrary() {
  urls.splice(0).forEach(URL.revokeObjectURL);
  const items = (await DB.all()).sort((a, b) => b.createdAt - a.createdAt);
  const grid = $('grid'); grid.textContent = '';
  $('empty').hidden = items.length > 0;
  $('count').textContent = items.length ? `${items.length}개 · 최근 업로드 순` : '';
  for (const it of items) {
    const card = document.createElement('div'); card.className = 'card';
    const open = document.createElement('button'); open.className = 'card-open'; open.type = 'button';
    open.addEventListener('click', () => { location.hash = '#/v/' + it.id; });
    const th = document.createElement('div'); th.className = 'thumb';
    if (it.cover) {
      const u = URL.createObjectURL(it.cover); urls.push(u);
      th.classList.add('img'); th.style.backgroundImage = `url(${u})`;
    } else {
      th.style.background = bandFor(it.id); th.textContent = stripExt(it.name);
    }
    const badge = document.createElement('span'); badge.className = 'badge'; badge.textContent = it.type.toUpperCase();
    th.append(badge);
    const info = document.createElement('div'); info.className = 'card-info';
    const b = document.createElement('b'); b.textContent = it.title;
    const m = document.createElement('span');
    m.textContent = `${it.type.toUpperCase()} · ${it.pages}페이지 · ${fmtSize(it.size)} · ${fmtDate(it.createdAt)} 업로드`;
    info.append(b, m);
    open.append(th, info);
    const del = document.createElement('button'); del.className = 'del'; del.type = 'button';
    del.setAttribute('aria-label', `${it.title} 삭제`);
    del.innerHTML = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/></svg>';
    del.addEventListener('click', async () => {
      if (!confirm(`"${it.title}" 파일을 삭제할까요?`)) return;
      await DB.del(it.id); toast('삭제했어요'); renderLibrary();
    });
    card.append(open, del); grid.append(card);
  }
}

/* ---------- Upload ---------- */
async function handleFiles(fileList) {
  const files = [...fileList];
  if (!files.length) return;
  let ok = 0, lastId = null;
  for (const f of files) {
    const type = typeOf(f);
    if (!type) { toast(`${f.name}: PPTX 또는 PDF만 올릴 수 있어요`); continue; }
    if (f.size > MAX_BYTES) { toast(`${f.name}: 100MB를 넘어요`); continue; }
    setStatus(`${f.name} 처리 중…`);
    try {
      const buf = await f.arrayBuffer();
      const rec = { id: uid(), name: f.name, title: stripExt(f.name), type, size: f.size, createdAt: Date.now(), file: f, pages: 1, cover: null };
      if (type === 'pdf') {
        const task = pdfjsLib.getDocument(pdfOpts(buf.slice(0)));
        const doc = await task.promise;
        rec.pages = doc.numPages;
        const pg = await doc.getPage(1);
        const vp0 = pg.getViewport({ scale: 1 });
        const cv = document.createElement('canvas');
        const sc = 520 / vp0.width, vp = pg.getViewport({ scale: sc });
        cv.width = vp.width; cv.height = vp.height;
        await pg.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise;
        rec.cover = await new Promise((r) => cv.toBlob(r, 'image/jpeg', 0.8));
        task.destroy();
      } else {
        const host = document.createElement('div');
        host.style.cssText = 'position:fixed;left:-99999px;top:0;width:960px;height:540px';
        document.body.append(host);
        try { const { p, ratio } = await loadPptx(host, buf); rec.pages = p.slideCount || 1; rec.ratio = ratio; }
        finally { host.remove(); }
      }
      await DB.put(rec); ok++; lastId = rec.id;
    } catch (e) {
      console.error(e);
      toast(`${f.name}: 파일을 읽지 못했어요 (손상되었거나 암호가 걸려 있을 수 있어요)`);
    }
  }
  setStatus(ok ? `${ok}개 파일을 저장했어요` : '');
  if (ok) { try { navigator.storage?.persist?.(); } catch {} }
  await renderLibrary();
  if (ok === 1 && files.length === 1) location.hash = '#/v/' + lastId;
}

/* ---------- 이벤트 ---------- */
const pick = $('file-input');
$('pick').addEventListener('click', () => pick.click());
$('nav-upload').addEventListener('click', () => { if (location.hash) location.hash = ''; pick.click(); });
$('nav-library').addEventListener('click', () => { location.hash = ''; });
$('brand').addEventListener('click', (e) => { e.preventDefault(); location.hash = ''; });
pick.addEventListener('change', () => { handleFiles(pick.files); pick.value = ''; });

const dz = $('dropzone');
['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('over'); }));
dz.addEventListener('drop', (e) => handleFiles(e.dataTransfer.files));
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => { if (!dz.contains(e.target)) e.preventDefault(); });

onMenu('download', () => {
  if (!V.rec) return;
  const u = URL.createObjectURL(V.rec.file), a = document.createElement('a');
  a.href = u; a.download = V.rec.name; document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 2000);
});
onMenu('rename', async () => {
  if (!V.rec) return;
  const n = prompt('새 이름', V.rec.title);
  if (!n || !n.trim()) return;
  V.rec = await patch(V.rec.id, { title: n.trim() });
  $('v-name').textContent = V.rec.title; document.title = V.rec.title + ' – 여행 보관함';
});

/* ---------- routing ---------- */
async function route() {
  const m = location.hash.match(/^#\/v\/([\w-]+)(?:\/(\d+))?$/);
  if (m) await openViewer(m[1], m[2] ? +m[2] - 1 : 0);
  else { closeViewer(); $('library').hidden = false; await renderLibrary(); }
}
window.addEventListener('hashchange', route);
route();
