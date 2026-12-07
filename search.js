// 문서 안 검색: 전체 페이지 텍스트에서 키워드를 찾고, 현재 페이지 DOM(텍스트 레이어/슬라이드)에 강조 표시한다.
import { $ } from './util.js';

const state = { q: '', matches: [], cur: -1, counts: [], cb: null, token: 0 };

/** cb = { pageCount(), getText(i) -> Promise<string>, goTo(i) -> Promise, current() -> index } */
export function initSearch(cb) {
  state.cb = cb;
  const input = $('s-input');
  let timer;
  input.addEventListener('input', () => { clearTimeout(timer); timer = setTimeout(run, 250); });
  input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); step(e.shiftKey ? -1 : 1); }
    if (e.key === 'Escape') { e.preventDefault(); closeSearch(); }
  });
  $('s-next').addEventListener('click', () => step(1));
  $('s-prev').addEventListener('click', () => step(-1));
  $('s-close').addEventListener('click', closeSearch);
}

export const isOpen = () => !$('searchbar').hidden;

export function openSearch() {
  $('searchbar').hidden = false;
  const i = $('s-input'); i.focus(); i.select();
}
export function closeSearch() {
  $('searchbar').hidden = true;
  state.q = ''; state.matches = []; state.cur = -1; $('s-input').value = '';
  render();
  clearHighlights(document.getElementById('stage'));
}
export function resetSearch() {
  state.token++; state.q = ''; state.matches = []; state.cur = -1; state.counts = [];
  $('s-input').value = ''; $('searchbar').hidden = true; render();
}

function findAll(text, q) {
  const out = []; const t = text.toLowerCase();
  let i = 0;
  while ((i = t.indexOf(q, i)) !== -1) { out.push(i); i += q.length; }
  return out.length;
}

async function run() {
  const q = $('s-input').value.trim().toLowerCase();
  const token = ++state.token;
  state.q = q; state.matches = []; state.cur = -1; state.counts = [];
  if (!q) { render(); clearHighlights($('stage')); return; }
  $('s-status').textContent = '찾는 중…';
  const n = state.cb.pageCount();
  for (let p = 0; p < n; p++) {
    const text = await state.cb.getText(p);
    if (token !== state.token) return;
    const c = findAll(text, q);
    state.counts[p] = c;
    for (let k = 0; k < c; k++) state.matches.push({ page: p, k });
  }
  if (!state.matches.length) { render(); clearHighlights($('stage')); return; }
  // 현재 페이지 이후 첫 일치부터
  const cur = state.cb.current();
  let idx = state.matches.findIndex((m) => m.page >= cur);
  if (idx < 0) idx = 0;
  await select(idx);
}

async function step(d) {
  if (!state.matches.length) { if ($('s-input').value.trim()) run(); return; }
  const n = state.matches.length;
  await select((state.cur + d + n) % n);
}

async function select(idx) {
  state.cur = idx;
  const m = state.matches[idx];
  render();
  if (state.cb.current() !== m.page) await state.cb.goTo(m.page);
  else apply($('stage'), m.page);
}

function render() {
  const n = state.matches.length;
  $('s-status').textContent = state.q ? (n ? `${state.cur + 1} / ${n}` : '결과 없음') : '';
  $('s-prev').disabled = $('s-next').disabled = n < 2;
  const box = $('s-pages'); box.textContent = '';
  state.counts.forEach((c, p) => {
    if (!c) return;
    const b = document.createElement('button'); b.type = 'button'; b.className = 'chip-btn';
    b.textContent = `${p + 1}p (${c})`;
    b.addEventListener('click', () => {
      const i = state.matches.findIndex((m) => m.page === p); if (i >= 0) select(i);
    });
    box.append(b);
  });
}

/* ---------- 강조 ---------- */
export function clearHighlights(root) {
  root.querySelectorAll('mark.search-hit').forEach((m) => {
    const parent = m.parentNode; parent.replaceChild(document.createTextNode(m.textContent), m); parent.normalize();
  });
}

/** root 안에서 현재 질의를 강조하고, 현재 일치 항목을 표시한다. page = 지금 표시 중인 페이지(0-base) */
export function apply(root, page) {
  clearHighlights(root);
  if (!state.q || !root) return;
  const marks = [];
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode: (n) => n.parentElement && !n.parentElement.closest('.pdf-link,.pptx-preview-wrapper-pagination') && n.nodeValue.trim() ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT,
  });
  const nodes = []; while (walker.nextNode()) nodes.push(walker.currentNode);
  for (const node of nodes) {
    const text = node.nodeValue, low = text.toLowerCase();
    let i = low.indexOf(state.q); if (i < 0) continue;
    const frag = document.createDocumentFragment(); let last = 0;
    while (i !== -1) {
      if (i > last) frag.append(text.slice(last, i));
      const mk = document.createElement('mark'); mk.className = 'search-hit'; mk.textContent = text.slice(i, i + state.q.length);
      frag.append(mk); marks.push(mk);
      last = i + state.q.length; i = low.indexOf(state.q, last);
    }
    if (last < text.length) frag.append(text.slice(last));
    node.parentNode.replaceChild(frag, node);
  }
  const m = state.matches[state.cur];
  if (m && m.page === page && marks.length) {
    const tgt = marks[Math.min(m.k, marks.length - 1)];
    tgt.classList.add('cur');
    tgt.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
}
