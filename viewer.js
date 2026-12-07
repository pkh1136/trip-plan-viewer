// 뷰어: 페이지 표시, 확대/축소, 전체 화면, 메뉴, 검색 연동
import { DB, patch } from './db.js';
import { $, fmtSize, clamp, fmtPeriod } from './util.js';
import { pdfjsLib, pdfOpts, toast, loadPptx } from './core.js';
import { snapshotSlide } from './snapshot.js';
import { initSearch, openSearch, closeSearch, resetSearch, isOpen as searchOpen, apply as applySearch } from './search.js';

export const V = { rec: null, idx: 0, total: 0, doc: null, task: null, pptx: null, token: 0, buf: null,
  textCache: [], z: 1, fit: 'width', pseudo: false, anchor: null, cache: new Map(), pinch: null };
try { V.fit = localStorage.getItem('fit') === 'page' ? 'page' : 'width'; } catch {}

const MAX_PIXELS = 16e6;
const Z_MIN = 0.5, Z_MAX = 5;
export const isFs = () => !!document.fullscreenElement || V.pseudo;

/* ---------- 열기 / 닫기 ---------- */
export function showTitle() {
  const r = V.rec; if (!r) return;
  $('v-name').textContent = r.title;
  const meta = [r.destination, fmtPeriod(r.startDate, r.endDate)].filter(Boolean).join(' · ');
  $('v-file').textContent = (meta ? meta + ' · ' : '') + `${r.name} · ${fmtSize(r.size)}`;
  document.title = r.title + ' – 여행 보관함';
}
export async function openViewer(id, startPage) {
  // startPage가 없으면(= #/v/{id}) 마지막으로 본 페이지에서 이어서 연다
  const rec = await DB.get(id);
  if (!rec) { toast('파일을 찾을 수 없어요'); location.hash = ''; return; }
  closeViewer(true);
  resetThumbs();
  V.rec = rec; V.idx = 0; V.total = rec.pages; V.textCache = []; V.z = 1; V.anchor = null; V.cache.clear();
  resetSearch(); setMenu(false);
  showTitle();
  $('library').hidden = true; $('viewer').hidden = false; document.body.classList.add('in-viewer');
  $('loading').hidden = false; $('loading').textContent = '불러오는 중…';
  $('rail').textContent = ''; $('stage-inner').textContent = '';
  updateZoomUi();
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
      V.pptx = await loadPptx(host, V.buf, rec.ratio);
      V.pptx.host = host; V.total = V.pptx.p.slideCount || 1;
      if (!(rec.ratio > 0)) patch(rec.id, { ratio: V.pptx.ratio }).catch(() => {});
    }
    if (myToken !== V.token) return;
    buildRail();
    const explicit = startPage != null;
    const start = clamp(explicit ? startPage : rec.lastPage, 0, V.total - 1);
    await show(start, true);
    $('loading').hidden = true;
    if (!explicit && start > 0) toast(`${start + 1}페이지부터 이어서 볼게요`);
    $('v-name').focus({ preventScroll: true });
  } catch (e) {
    if (myToken !== V.token) return;
    console.error(e);
    $('loading').textContent = '이 파일을 표시하지 못했어요. 원본 받기로 내려받아 확인해 주세요.';
  }
}

export function closeViewer(keepDom) {
  flushProgress();
  V.token++;
  if (V.task) { try { V.task.destroy(); } catch {} V.task = null; }
  V.doc = null; V.cache.clear(); resetThumbs();
  if (V.pptx) { try { V.pptx.p.destroy(); } catch {} V.pptx = null; }
  exitFs();
  setMenu(false);
  V.rec = null;
  if (!keepDom) { document.body.classList.remove('in-viewer'); $('viewer').hidden = true; $('stage-inner').textContent = ''; document.title = '여행 보관함 – 여행 계획 뷰어'; }
}

/* ---------- rail ---------- */
const thumbs = new Map(); // 페이지 → 썸네일 canvas (고정 섹션과 전체 목록이 공유)
let thumbObs = null, thumbQueue = [], thumbBusy = false, thumbPptx = null, thumbFail = false;
function railItem(i, pinned) {
  const b = document.createElement('button'); b.type = 'button'; b.dataset.page = i;
  if (pinned) b.classList.add('is-pin');
  b.setAttribute('aria-label', `${i + 1}페이지${pinned ? ' (고정됨)' : ''}`);
  b.addEventListener('click', () => show(i));
  const c = document.createElement('canvas'); c.width = 160; c.height = 90; c.className = 'empty';
  b.append(c, document.createTextNode((pinned ? '★ ' : '') + (i + 1)));
  if (thumbs.has(i)) paintThumb(c, i);
  else if (thumbObs) thumbObs.observe(b);
  return b;
}
function paintThumb(c, i) {
  const src = thumbs.get(i); if (!src) return;
  c.width = src.width; c.height = src.height; c.getContext('2d').drawImage(src, 0, 0); c.classList.remove('empty');
}
function buildRail() {
  const rail = $('rail'); rail.textContent = '';
  thumbObs?.disconnect();
  const token = V.token;
  // 보이는 항목만 썸네일을 만든다
  thumbObs = new IntersectionObserver((entries) => {
    for (const en of entries) {
      if (!en.isIntersecting) continue;
      thumbObs.unobserve(en.target);
      const p = +en.target.dataset.page;
      if (!thumbs.has(p) && !thumbQueue.includes(p)) thumbQueue.push(p);
    }
    pumpThumbs(token);
  }, { root: null, rootMargin: '200px' });
  const pins = [...V.rec.pinnedPages].filter((p) => p < V.total).sort((a, b) => a - b);
  if (pins.length) {
    const h = document.createElement('div'); h.className = 'rail-h'; h.textContent = '고정됨'; rail.append(h);
    pins.forEach((p) => rail.append(railItem(p, true)));
    const h2 = document.createElement('div'); h2.className = 'rail-h'; h2.textContent = '전체 페이지'; rail.append(h2);
  }
  for (let i = 0; i < V.total; i++) rail.append(railItem(i, false));
  markRail();
}
function markRail() {
  let target = null;
  $('rail').querySelectorAll('button').forEach((b) => {
    const on = +b.dataset.page === V.idx;
    if (on) { b.setAttribute('aria-current', 'true'); if (!b.classList.contains('is-pin')) target = b; }
    else b.removeAttribute('aria-current');
  });
  target?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
}
async function makeThumb(i) {
  if (V.rec.type === 'pdf') {
    const pg = await V.doc.getPage(i + 1);
    const v0 = pg.getViewport({ scale: 1 }), v = pg.getViewport({ scale: 220 / v0.width });
    const c = document.createElement('canvas'); c.width = v.width; c.height = v.height;
    await pg.render({ canvasContext: c.getContext('2d'), viewport: v }).promise;
    return c;
  }
  // PPTX: 별도 인스턴스에서 슬라이드를 그려 이미지로 변환 (보고 있는 슬라이드를 건드리지 않음)
  if (!thumbPptx) {
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-99999px;top:0;width:960px;height:540px';
    document.body.append(host);
    thumbPptx = { host, ...(await loadPptx(host, V.buf, V.rec.ratio)) };
  }
  thumbPptx.p.renderSingleSlide(i);
  const blob = await snapshotSlide(thumbPptx.host, thumbPptx.w, thumbPptx.h, 220);
  if (!blob) throw new Error('snapshot');
  const bmp = await createImageBitmap(blob);
  const c = document.createElement('canvas'); c.width = bmp.width; c.height = bmp.height; c.getContext('2d').drawImage(bmp, 0, 0);
  return c;
}
async function pumpThumbs(token) {
  if (thumbBusy) return; thumbBusy = true;
  try {
    while (thumbQueue.length && token === V.token && !thumbFail) {
      // 현재 페이지에 가까운 것부터
      thumbQueue.sort((a, b) => Math.abs(a - V.idx) - Math.abs(b - V.idx));
      const i = thumbQueue.shift();
      if (thumbs.has(i)) continue;
      try {
        const c = await makeThumb(i);
        if (token !== V.token) return;
        thumbs.set(i, c);
        $('rail').querySelectorAll(`button[data-page="${i}"] canvas`).forEach((cv) => paintThumb(cv, i));
      } catch (e) {
        if (V.rec?.type === 'pptx') { thumbFail = true; $('rail').classList.add('no-thumb'); }
      }
      await new Promise((r) => setTimeout(r, 0));
    }
  } finally { thumbBusy = false; }
}
function resetThumbs() {
  thumbs.clear(); thumbQueue = []; thumbFail = false; $('rail').classList.remove('no-thumb');
  thumbObs?.disconnect(); thumbObs = null;
  if (thumbPptx) { thumbPptx.host.remove(); try { thumbPptx.p.destroy(); } catch {} thumbPptx = null; }
}

/* ---------- 진행 저장 · 고정 페이지 ---------- */
let saveTimer;
function syncUrl() {
  if (!V.rec) return;
  try { history.replaceState(null, '', `#/v/${V.rec.id}/${V.idx + 1}`); } catch {}
}
function saveProgress() {
  syncUrl();
  clearTimeout(saveTimer);
  saveTimer = setTimeout(flushProgress, 600);
}
function flushProgress() {
  clearTimeout(saveTimer);
  if (!V.rec) return;
  const id = V.rec.id, p = V.idx;
  if (V.rec.lastPage === p) return;
  V.rec.lastPage = p;
  patch(id, { lastPage: p }).catch(() => {});
}
addEventListener('pagehide', flushProgress);
export function togglePin() {
  if (!V.rec) return;
  const set = new Set(V.rec.pinnedPages);
  const on = !set.has(V.idx);
  on ? set.add(V.idx) : set.delete(V.idx);
  V.rec.pinnedPages = [...set].sort((a, b) => a - b);
  patch(V.rec.id, { pinnedPages: V.rec.pinnedPages }).catch(() => {});
  buildRail(); updatePinUi();
  toast(on ? `${V.idx + 1}페이지를 고정했어요` : '고정을 해제했어요');
}
function updatePinUi() {
  if (!V.rec) return;
  const on = V.rec.pinnedPages.includes(V.idx);
  const b = $('pin-btn');
  b.setAttribute('aria-pressed', on ? 'true' : 'false');
  b.setAttribute('aria-label', on ? '이 페이지 고정 해제' : '이 페이지 고정');
  b.title = b.getAttribute('aria-label');
  b.querySelector('path').setAttribute('fill', on ? 'currentColor' : 'none');
  const m = document.querySelector('#menu [data-act="pin"]'); if (m) m.textContent = on ? '이 페이지 고정 해제' : '이 페이지 고정 (★)';
}

/* ---------- 페이지 이동 ---------- */
export async function show(i, initial) {
  if (!V.rec) return;
  V.idx = clamp(i, 0, V.total - 1);
  if (!initial) saveProgress(); else syncUrl();
  updatePinUi();
  $('counter').textContent = `${V.idx + 1} / ${V.total}`;
  $('prev').disabled = V.idx === 0; $('next').disabled = V.idx === V.total - 1;
  markRail();
  const stage = $('stage'); stage.scrollTop = 0; stage.scrollLeft = 0;
  await draw();
}

/* ---------- 그리기 ---------- */
let drawing = false, again = false, drawP = Promise.resolve();
export function draw() {
  if (!V.rec) return Promise.resolve();
  if (drawing) { again = true; return drawP; }
  drawing = true;
  drawP = (async () => {
    try { do { again = false; await drawOnce(); } while (again && V.rec); }
    catch (e) { console.error(e); }
    finally { drawing = false; }
  })();
  return drawP;
}

function viewportAvail() {
  const wrap = $('stage-wrap');
  const fs = isFs();
  const w = fs ? (window.visualViewport?.width || window.innerWidth) : wrap.clientWidth;
  const innerH = window.visualViewport?.height || window.innerHeight;
  let h;
  if (fs) h = innerH;
  else {
    const absTop = wrap.getBoundingClientRect().top + window.scrollY;
    h = Math.max(240, innerH - absTop - 24);
  }
  return { w: Math.max(120, w), h };
}

async function drawOnce() {
  const stage = $('stage'), inner = $('stage-inner');
  const { w: availW, h: availH } = viewportAvail();
  const fs = isFs();
  const zoomed = V.z > 1.02;
  stage.classList.toggle('zoomed', zoomed);
  const pageFit = fs || V.fit === 'page';
  stage.style.maxHeight = fs || zoomed || pageFit ? availH + 'px' : '';
  const token = V.token, idx = V.idx;

  if (V.rec.type === 'pdf' && V.doc) {
    const pg = await V.doc.getPage(idx + 1);
    const nat = pg.getViewport({ scale: 1 });
    const base = pageFit ? Math.min(availW / nat.width, availH / nat.height) : availW / nat.width;
    const scale = base * V.z;
    const cssW = Math.max(1, Math.floor(nat.width * scale)), cssH = Math.max(1, Math.floor(nat.height * scale));
    let dpr = Math.min(window.devicePixelRatio || 1, 2);
    if (cssW * cssH * dpr * dpr > MAX_PIXELS) dpr = Math.max(0.5, Math.sqrt(MAX_PIXELS / (cssW * cssH)));
    const c = await pdfCanvas(pg, idx, cssW, cssH, nat.width, dpr);
    if (token !== V.token || idx !== V.idx) return;
    const wrap = document.createElement('div'); wrap.className = 'pdfpage';
    wrap.style.cssText = `width:${cssW}px;height:${cssH}px;--scale-factor:${cssW / nat.width};--user-unit:1;--total-scale-factor:${cssW / nat.width}`;
    wrap.append(c);
    inner.style.cssText = ''; inner.replaceChildren(wrap);
    await onPdfLayers(pg, pg.getViewport({ scale: cssW / nat.width }), wrap);
    applySearch(stage, idx);
    applyAnchor();
    prefetch(idx, cssW, cssH, nat.width, dpr);
  } else if (V.pptx) {
    const { p, host, w, h } = V.pptx;
    p.renderSingleSlide(idx);
    const base = pageFit ? Math.min(availW / w, availH / h) : availW / w;
    const scale = base * V.z;
    host.style.cssText = `width:${w}px;height:${h}px;transform:scale(${scale});transform-origin:top left`;
    inner.style.cssText = `width:${Math.floor(w * scale)}px;height:${Math.floor(h * scale)}px;overflow:hidden`;
    onPptxRendered(host);
    applySearch(stage, idx);
    applyAnchor();
  }
}

// 확대 중심 유지: anchor = {fx, fy, cx, cy} (inner 비율 + 화면 좌표)
function applyAnchor() {
  const a = V.anchor; if (!a) return; V.anchor = null;
  const stage = $('stage'), r = $('stage-inner').getBoundingClientRect();
  stage.scrollLeft += r.left + a.fx * r.width - a.cx;
  stage.scrollTop += r.top + a.fy * r.height - a.cy;
}

/* PDF canvas 캐시(현재 + 앞뒤, 최대 3장) */
async function pdfCanvas(pg, idx, cssW, cssH, natW, dpr) {
  const sig = `${cssW}x${cssH}@${dpr.toFixed(2)}`;
  const key = `${idx}|${sig}`;
  let c = V.cache.get(key);
  if (!c) {
    const vp = pg.getViewport({ scale: (cssW / natW) * dpr });
    c = document.createElement('canvas');
    c.width = Math.floor(vp.width); c.height = Math.floor(vp.height);
    c.style.width = cssW + 'px'; c.style.height = cssH + 'px';
    await pg.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
    V.cache.set(key, c);
  }
  for (const k of [...V.cache.keys()]) {
    const [p, s] = k.split('|');
    if (s !== sig || Math.abs(+p - V.idx) > 1) V.cache.delete(k);
  }
  return c;
}
function prefetch(idx, cssW, cssH, natW, dpr) {
  if (V.z > 1.5) return;
  const token = V.token;
  setTimeout(async () => {
    for (const n of [idx + 1, idx - 1]) {
      if (token !== V.token || drawing || n < 0 || n >= V.total || n !== V.idx + 1 && n !== V.idx - 1) continue;
      try {
        const pg = await V.doc.getPage(n + 1);
        const nat = pg.getViewport({ scale: 1 });
        // 앞뒤 페이지 크기가 다르면 같은 폭 기준으로 계산
        const s = cssW / natW;
        await pdfCanvas(pg, n, Math.floor(nat.width * s), Math.floor(nat.height * s), nat.width, dpr);
      } catch {}
    }
  }, 50);
}

/* ---------- 레이어 훅 (app 쪽에서 주입) ---------- */
let onPdfLayers = async () => {}, onPptxRendered = () => {};
export function setLayerHooks(h) { onPdfLayers = h.pdf; onPptxRendered = h.pptx; }

/* ---------- 확대/축소 ---------- */
function updateZoomUi() {
  $('z-label').textContent = Math.round(V.z * 100) + '%';
  $('z-fit').textContent = V.fit === 'page' ? '페이지 맞춤' : '폭 맞춤';
  $('z-fit').setAttribute('aria-pressed', V.fit === 'page' ? 'true' : 'false');
  $('z-out').disabled = V.z <= Z_MIN + 0.001; $('z-in').disabled = V.z >= Z_MAX - 0.001;
}
let zTimer;
export function setZoom(z, cx, cy, immediate) {
  if (!V.rec) return;
  const stage = $('stage'), r = $('stage-inner').getBoundingClientRect(), sr = stage.getBoundingClientRect();
  if (cx == null) { cx = sr.left + sr.width / 2; cy = sr.top + Math.min(sr.height, innerHeight) / 2; }
  if (!V.anchor) V.anchor = { fx: clamp((cx - r.left) / (r.width || 1), 0, 1), fy: clamp((cy - r.top) / (r.height || 1), 0, 1), cx, cy };
  V.z = clamp(Math.round(z * 1000) / 1000, Z_MIN, Z_MAX);
  if (Math.abs(V.z - 1) < 0.04) V.z = 1;
  updateZoomUi();
  clearTimeout(zTimer);
  zTimer = setTimeout(draw, immediate ? 0 : 90);
}
function toggleFit() {
  V.fit = V.fit === 'page' ? 'width' : 'page'; V.z = 1; V.anchor = null;
  try { localStorage.setItem('fit', V.fit); } catch {}
  updateZoomUi(); draw();
}

/* ---------- 전체 화면 (iPhone용 의사 전체 화면 포함) ---------- */
function setPseudo(on) {
  V.pseudo = on;
  $('viewer').classList.toggle('pseudo-fs', on);
  document.body.classList.toggle('pseudo-open', on);
  syncFs();
}
function syncFs() {
  const on = isFs();
  $('fs-close').hidden = !on;
  $('fullscreen').setAttribute('aria-pressed', on ? 'true' : 'false');
  V.z = 1; V.anchor = null; updateZoomUi(); draw();
}
export async function toggleFs() {
  if (isFs()) return exitFs();
  const el = $('viewer');
  if (el.requestFullscreen) {
    try { await el.requestFullscreen(); return; } catch { /* 아래 의사 전체 화면으로 */ }
  }
  setPseudo(true);
}
export function exitFs() {
  if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
  if (V.pseudo) setPseudo(false);
}

/* ---------- ⋯ 메뉴 ---------- */
let menuOpen = false;
export function setMenu(on) {
  menuOpen = on;
  $('menu').hidden = !on; $('menu-scrim').hidden = !on;
  $('more').setAttribute('aria-expanded', on ? 'true' : 'false');
  if (on) {
    const m = $('menu');
    if (matchMedia('(min-width:641px)').matches) {
      const r = $('more').getBoundingClientRect();
      m.style.top = r.bottom + 6 + 'px'; m.style.right = Math.max(8, innerWidth - r.right) + 'px';
    } else { m.style.top = ''; m.style.right = ''; }
    m.querySelector('button:not(.mob-only), button.mob-only')?.focus();
  }
}
const menuActs = {};
export function onMenu(act, fn) { menuActs[act] = fn; }

/* ---------- 이벤트 ---------- */
export function initViewer({ onBack, getText }) {
  initSearch({ pageCount: () => V.total, getText, goTo: (i) => show(i), current: () => V.idx });

  $('back').addEventListener('click', onBack);
  $('search-btn').addEventListener('click', () => (searchOpen() ? closeSearch() : openSearch()));
  $('prev').addEventListener('click', () => show(V.idx - 1));
  $('next').addEventListener('click', () => show(V.idx + 1));
  $('fullscreen').addEventListener('click', toggleFs);
  $('pin-btn').addEventListener('click', togglePin);
  $('fs-close').addEventListener('click', exitFs);
  $('more').addEventListener('click', () => setMenu(!menuOpen));
  $('menu-scrim').addEventListener('click', () => setMenu(false));
  $('menu').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-act]'); if (!b) return;
    setMenu(false);
    const act = b.dataset.act;
    if (act === 'search') openSearch();
    else if (act === 'fullscreen') toggleFs();
    else if (act === 'pin') togglePin();
    else menuActs[act]?.();
  });
  $('z-in').addEventListener('click', () => setZoom(V.z * 1.25, undefined, undefined, true));
  $('z-out').addEventListener('click', () => setZoom(V.z / 1.25, undefined, undefined, true));
  $('z-label').addEventListener('click', () => { V.z = 1; V.anchor = null; updateZoomUi(); draw(); });
  $('z-fit').addEventListener('click', toggleFit);

  document.addEventListener('fullscreenchange', syncFs);
  let rz; window.addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(draw, 120); });
  window.visualViewport?.addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(draw, 120); });

  document.addEventListener('keydown', (e) => {
    if ($('viewer').hidden) return;
    if (e.key === 'Escape') {
      if (menuOpen) setMenu(false);
      else if (searchOpen()) closeSearch();
      else if (V.pseudo) exitFs();
      return;
    }
    if (e.target.closest('input,textarea,select') || e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.key === 'ArrowRight' || e.key === 'PageDown') { e.preventDefault(); show(V.idx + 1); }
    else if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); show(V.idx - 1); }
    else if (e.key === 'Home') { e.preventDefault(); show(0); }
    else if (e.key === 'End') { e.preventDefault(); show(V.total - 1); }
    else if (e.key === '/') { e.preventDefault(); openSearch(); }
    else if (e.key === 's' || e.key === 'S') togglePin();
    else if (e.key === 'f' || e.key === 'F') { e.preventDefault(); toggleFs(); }
    else if (e.key === '+' || e.key === '=') setZoom(V.z * 1.25, undefined, undefined, true);
    else if (e.key === '-' || e.key === '_') setZoom(V.z / 1.25, undefined, undefined, true);
    else if (e.key === '0') { V.z = 1; V.anchor = null; updateZoomUi(); draw(); }
  });

  /* Ctrl+휠 확대 */
  const stage = $('stage');
  stage.addEventListener('wheel', (e) => {
    if (!e.ctrlKey) return;
    e.preventDefault();
    setZoom(V.z * Math.exp(-e.deltaY * 0.0025), e.clientX, e.clientY);
  }, { passive: false });

  /* 터치: 스와이프 / 핀치 / 더블탭 */
  let sx = null, sy = null, lastTap = 0, lastX = 0, lastY = 0, moved = false;
  const dist = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  stage.addEventListener('touchstart', (e) => {
    if (e.touches.length === 2) {
      const r = $('stage-inner').getBoundingClientRect();
      const cx = (e.touches[0].clientX + e.touches[1].clientX) / 2, cy = (e.touches[0].clientY + e.touches[1].clientY) / 2;
      V.pinch = { d0: dist(e.touches), z0: V.z, ratio: 1, cx, cy, ox: cx - r.left, oy: cy - r.top, fx: clamp((cx - r.left) / r.width, 0, 1), fy: clamp((cy - r.top) / r.height, 0, 1) };
      sx = null;
    } else if (e.touches.length === 1) {
      sx = e.touches[0].clientX; sy = e.touches[0].clientY; moved = false;
    }
  }, { passive: true });
  stage.addEventListener('touchmove', (e) => {
    if (V.pinch && e.touches.length === 2) {
      e.preventDefault();
      const P = V.pinch;
      P.ratio = clamp(dist(e.touches) / P.d0, Z_MIN / P.z0, Z_MAX / P.z0);
      const inner = $('stage-inner');
      inner.style.transformOrigin = `${P.ox}px ${P.oy}px`; inner.style.transform = `scale(${P.ratio})`;
    } else if (e.touches.length === 1 && sx !== null) {
      if (Math.hypot(e.touches[0].clientX - sx, e.touches[0].clientY - sy) > 10) moved = true;
    }
  }, { passive: false });
  stage.addEventListener('touchend', (e) => {
    if (V.pinch) {
      if (e.touches.length < 2) {
        const P = V.pinch; V.pinch = null; sx = null;
        const inner = $('stage-inner'); inner.style.transform = ''; inner.style.transformOrigin = '';
        V.anchor = { fx: P.fx, fy: P.fy, cx: P.cx, cy: P.cy };
        setZoom(P.z0 * P.ratio, P.cx, P.cy, true);
      }
      return;
    }
    if (sx === null || !e.changedTouches.length) return;
    const t = e.changedTouches[0], dx = t.clientX - sx, dy = t.clientY - sy; sx = null;
    // 스와이프: 확대하지 않았을 때만 페이지 이동
    if (V.z <= 1.02 && Math.abs(dx) > 50 && Math.abs(dx) > Math.abs(dy) * 1.5) { show(V.idx + (dx < 0 ? 1 : -1)); return; }
    // 더블탭 확대/복귀
    if (!moved && !e.target.closest('a')) {
      const now = Date.now();
      if (now - lastTap < 320 && Math.hypot(t.clientX - lastX, t.clientY - lastY) < 30) {
        lastTap = 0;
        setZoom(V.z > 1.02 ? 1 : 2.5, t.clientX, t.clientY, true);
      } else { lastTap = now; lastX = t.clientX; lastY = t.clientY; }
    }
  }, { passive: true });
  stage.addEventListener('touchcancel', () => { sx = null; if (V.pinch) { const inner = $('stage-inner'); inner.style.transform = ''; V.pinch = null; } }, { passive: true });
  ['gesturestart', 'gesturechange'].forEach((n) => stage.addEventListener(n, (e) => e.preventDefault()));
}
