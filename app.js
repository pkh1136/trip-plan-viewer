import * as pdfjsLib from './vendor/pdf.min.mjs';
pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('./vendor/pdf.worker.min.mjs', import.meta.url).href;

const MAX_BYTES = 100 * 1024 * 1024;
const BANDS = ['#1F6F6B', '#2F5D9E', '#9A4B2B', '#5B4B8A', '#7A5C12', '#8A3B55'];
const $ = (id) => document.getElementById(id);

/* ---------- IndexedDB ---------- */
const DB = (() => {
  let dbp;
  const open = () => dbp || (dbp = new Promise((res, rej) => {
    const r = indexedDB.open('trip-viewer', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('files', { keyPath: 'id' });
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  }));
  const tx = async (mode, fn) => {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction('files', mode);
      const out = fn(t.objectStore('files'));
      t.oncomplete = () => res(out && out.result);
      t.onerror = () => rej(t.error);
      t.onabort = () => rej(t.error);
    });
  };
  return {
    all: () => tx('readonly', (s) => s.getAll()),
    get: (id) => tx('readonly', (s) => s.get(id)),
    put: (rec) => tx('readwrite', (s) => s.put(rec)),
    del: (id) => tx('readwrite', (s) => s.delete(id)),
  };
})();

/* ---------- helpers ---------- */
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const fmtDate = (t) => { const d = new Date(t); return `${d.getMonth() + 1}월 ${d.getDate()}일`; };
const fmtSize = (b) => b > 1048576 ? (b / 1048576).toFixed(1) + 'MB' : Math.max(1, Math.round(b / 1024)) + 'KB';
const stripExt = (n) => n.replace(/\.(pdf|pptx)$/i, '');
const typeOf = (f) => /\.pdf$/i.test(f.name) || f.type === 'application/pdf' ? 'pdf'
  : /\.pptx$/i.test(f.name) ? 'pptx' : null;
const bandFor = (id) => BANDS[[...id].reduce((a, c) => a + c.charCodeAt(0), 0) % BANDS.length];
let toastTimer;
function toast(msg) {
  const t = $('toast'); t.textContent = msg; t.hidden = false;
  clearTimeout(toastTimer); toastTimer = setTimeout(() => (t.hidden = true), 3500);
}
const setStatus = (m) => ($('status').textContent = m || '');
const pdfOpts = (data) => ({
  data, cMapUrl: new URL('./vendor/cmaps/', import.meta.url).href, cMapPacked: true,
  standardFontDataUrl: new URL('./vendor/standard_fonts/', import.meta.url).href,
});

/* ---------- PPTX loading (shared) ---------- */
async function loadPptx(host, buf) {
  const p = window.pptxPreview.init(host, { width: 960, height: 540, mode: 'slide' });
  await p.preview(buf);
  let w = 960, h = 540;
  const s = p.pptx;
  if (s && s.width > 0 && s.height > 0) { h = Math.round(960 * s.height / s.width); }
  return { p, w, h };
}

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
  let ok = 0;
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
        try { const { p } = await loadPptx(host, buf); rec.pages = p.slideCount || 1; }
        finally { host.remove(); }
      }
      await DB.put(rec); ok++;
    } catch (e) {
      console.error(e);
      toast(`${f.name}: 파일을 읽지 못했어요 (손상되었거나 암호가 걸려 있을 수 있어요)`);
    }
  }
  setStatus(ok ? `${ok}개 파일을 저장했어요` : '');
  if (ok) { try { navigator.storage?.persist?.(); } catch {} }
  await renderLibrary();
  if (ok === 1 && files.length === 1) {
    const last = (await DB.all()).sort((a, b) => b.createdAt - a.createdAt)[0];
    location.hash = '#/v/' + last.id;
  }
}

/* ---------- Viewer ---------- */
const V = { rec: null, idx: 0, total: 0, doc: null, pptx: null, token: 0, buf: null };

async function openViewer(id) {
  const rec = await DB.get(id);
  if (!rec) { toast('파일을 찾을 수 없어요'); location.hash = ''; return; }
  closeViewer(true);
  V.rec = rec; V.idx = 0; V.total = rec.pages;
  $('v-name').textContent = rec.title;
  $('v-file').textContent = `${rec.name} · ${fmtSize(rec.size)}`;
  document.title = rec.title + ' – 여행 보관함';
  $('library').hidden = true; $('viewer').hidden = false;
  $('loading').hidden = false; $('loading').textContent = '불러오는 중…';
  $('rail').textContent = ''; $('stage-inner').textContent = '';
  const myToken = ++V.token;
  try {
    V.buf = await rec.file.arrayBuffer();
    if (rec.type === 'pdf') {
      V.task = pdfjsLib.getDocument(pdfOpts(V.buf.slice(0)));
      V.doc = await V.task.promise;
      V.total = V.doc.numPages;
    } else {
      const host = document.createElement('div');
      $('stage-inner').append(host);
      V.pptx = await loadPptx(host, V.buf);
      V.pptx.host = host; V.total = V.pptx.p.slideCount || 1;
    }
    if (myToken !== V.token) return;
    buildRail(); await show(0);
    $('loading').hidden = true;
  } catch (e) {
    console.error(e);
    $('loading').textContent = '이 파일을 표시하지 못했어요. 원본 받기로 내려받아 확인해 주세요.';
  }
}

function closeViewer(keepDom) {
  V.token++;
  if (V.task) { try { V.task.destroy(); } catch {} V.task = null; }
  V.doc = null;
  if (V.pptx) { try { V.pptx.p.destroy(); } catch {} V.pptx = null; }
  if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
  V.rec = null;
  if (!keepDom) { $('viewer').hidden = true; $('stage-inner').textContent = ''; document.title = '여행 보관함 – 여행 계획 뷰어'; }
}

function buildRail() {
  const rail = $('rail'); rail.textContent = '';
  for (let i = 0; i < V.total; i++) {
    const b = document.createElement('button'); b.type = 'button';
    b.setAttribute('aria-label', `${i + 1}페이지`);
    b.addEventListener('click', () => show(i));
    if (V.rec.type === 'pdf') {
      const c = document.createElement('canvas'); b.append(c, document.createTextNode(String(i + 1)));
    } else { b.classList.add('num-only'); b.textContent = `${i + 1}`; }
    rail.append(b);
  }
  if (V.rec.type === 'pdf' && V.total <= 80) renderRailThumbs(V.token);
}
async function renderRailThumbs(token) {
  const canvases = $('rail').querySelectorAll('canvas');
  for (let i = 0; i < canvases.length; i++) {
    if (token !== V.token || !V.doc) return;
    try {
      const pg = await V.doc.getPage(i + 1);
      const v0 = pg.getViewport({ scale: 1 }), v = pg.getViewport({ scale: 220 / v0.width });
      const c = canvases[i]; c.width = v.width; c.height = v.height;
      await pg.render({ canvasContext: c.getContext('2d'), viewport: v }).promise;
    } catch { return; }
  }
}

let renderBusy = false, pending = false;
async function show(i) {
  V.idx = Math.max(0, Math.min(V.total - 1, i));
  $('counter').textContent = `${V.idx + 1} / ${V.total}`;
  $('prev').disabled = V.idx === 0; $('next').disabled = V.idx === V.total - 1;
  [...$('rail').children].forEach((b, k) => {
    if (k === V.idx) { b.setAttribute('aria-current', 'true'); b.scrollIntoView?.({ block: 'nearest', inline: 'nearest' }); }
    else b.removeAttribute('aria-current');
  });
  await draw();
}
async function draw() {
  if (!V.rec) return;
  if (renderBusy) { pending = true; return; }
  renderBusy = true;
  try {
    const stage = $('stage'), inner = $('stage-inner');
    const availW = stage.clientWidth || 800;
    const availH = document.fullscreenElement ? window.innerHeight - 32 : Infinity;
    if (V.rec.type === 'pdf' && V.doc) {
      const pg = await V.doc.getPage(V.idx + 1);
      const v0 = pg.getViewport({ scale: 1 });
      const scale = Math.min(availW / v0.width, availH / v0.height);
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const v = pg.getViewport({ scale: scale * dpr });
      const c = document.createElement('canvas');
      c.width = Math.floor(v.width); c.height = Math.floor(v.height);
      c.style.width = Math.floor(v.width / dpr) + 'px'; c.style.height = Math.floor(v.height / dpr) + 'px';
      await pg.render({ canvasContext: c.getContext('2d'), viewport: v }).promise;
      inner.style.cssText = ''; inner.replaceChildren(c);
    } else if (V.pptx) {
      const { p, host, w, h } = V.pptx;
      p.renderSingleSlide(V.idx);
      const scale = Math.min(availW / w, availH / h);
      host.style.cssText = `width:${w}px;height:${h}px;transform:scale(${scale});transform-origin:top left`;
      inner.style.cssText = `width:${Math.floor(w * scale)}px;height:${Math.floor(h * scale)}px;overflow:hidden`;
    }
  } catch (e) { console.error(e); }
  renderBusy = false;
  if (pending) { pending = false; draw(); }
}

/* ---------- events ---------- */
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

$('back').addEventListener('click', () => { location.hash = ''; });
$('prev').addEventListener('click', () => show(V.idx - 1));
$('next').addEventListener('click', () => show(V.idx + 1));
$('fullscreen').addEventListener('click', () => {
  const el = $('viewer');
  (document.fullscreenElement ? document.exitFullscreen() : el.requestFullscreen?.())?.catch(() => toast('전체 화면을 열 수 없어요'));
});
$('download').addEventListener('click', () => {
  if (!V.rec) return;
  const u = URL.createObjectURL(V.rec.file), a = document.createElement('a');
  a.href = u; a.download = V.rec.name; document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 2000);
});
$('rename').addEventListener('click', async () => {
  if (!V.rec) return;
  const n = prompt('새 이름', V.rec.title);
  if (!n || !n.trim()) return;
  V.rec.title = n.trim(); await DB.put(V.rec);
  $('v-name').textContent = V.rec.title; document.title = V.rec.title + ' – 여행 보관함';
});

document.addEventListener('keydown', (e) => {
  if ($('viewer').hidden || e.target.closest('input,textarea')) return;
  if (e.key === 'ArrowRight' || e.key === 'PageDown') { e.preventDefault(); show(V.idx + 1); }
  else if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); show(V.idx - 1); }
});
let sx = null;
$('stage').addEventListener('touchstart', (e) => { sx = e.touches[0].clientX; }, { passive: true });
$('stage').addEventListener('touchend', (e) => {
  if (sx === null) return;
  const dx = e.changedTouches[0].clientX - sx; sx = null;
  if (Math.abs(dx) > 50) show(V.idx + (dx < 0 ? 1 : -1));
}, { passive: true });

let rz; const redraw = () => { clearTimeout(rz); rz = setTimeout(draw, 120); };
window.addEventListener('resize', redraw);
document.addEventListener('fullscreenchange', redraw);

/* ---------- routing ---------- */
async function route() {
  const m = location.hash.match(/^#\/v\/([\w-]+)$/);
  if (m) await openViewer(m[1]);
  else { closeViewer(); $('library').hidden = false; await renderLibrary(); }
}
window.addEventListener('hashchange', route);
route();
