// 목록 화면: 그룹·정렬·검색, 카드 렌더링
import { DB, patch } from './db.js';
import { $, fmtSize, fmtDate, stripExt, bandFor, fmtPeriod, tripStatus } from './util.js';
import { toast } from './core.js';
import { editMeta } from './ui.js';

const urls = [];
const GROUPS = [
  { kind: 'ongoing', title: '여행 중' },
  { kind: 'upcoming', title: '다가오는 여행' },
  { kind: 'past', title: '지난 여행' },
  { kind: 'undated', title: '날짜 미정' },
];
let sortMode = 'date', query = '';
try { sortMode = localStorage.getItem('sort') || 'date'; } catch {}
$('lib-sort').value = sortMode;
$('lib-sort').addEventListener('change', () => { sortMode = $('lib-sort').value; try { localStorage.setItem('sort', sortMode); } catch {} renderLibrary(); });
let qt; $('lib-q').addEventListener('input', () => { clearTimeout(qt); qt = setTimeout(() => { query = $('lib-q').value.trim().toLowerCase(); renderLibrary(); }, 150); });

const cmp = {
  upload: (a, b) => b.createdAt - a.createdAt,
  name: (a, b) => a.title.localeCompare(b.title, 'ko'),
};
function sorter(kind) {
  if (sortMode === 'upload') return cmp.upload;
  if (sortMode === 'name') return cmp.name;
  if (kind === 'undated') return cmp.upload;
  return (a, b) => (kind === 'past' ? b._st.start - a._st.start : a._st.start - b._st.start) || cmp.upload(a, b);
}

export async function renderLibrary(onDelete) {
  urls.splice(0).forEach(URL.revokeObjectURL);
  let items = (await DB.all()).filter((r) => !r.pendingDelete);
  const total = items.length;
  if (query) items = items.filter((r) => [r.title, r.destination, r.name].some((s) => (s || '').toLowerCase().includes(query)));
  items.forEach((r) => (r._st = tripStatus(r)));
  const root = $('groups'); root.textContent = '';
  $('empty').hidden = total > 0;
  $('empty').textContent = '아직 올린 여행이 없어요. 위에 파일을 끌어다 놓아 보세요.';
  document.querySelector('.lib-tools').hidden = total === 0;
  $('count').textContent = total ? (query ? `${items.length}/${total}개` : `${total}개`) : '';
  if (total && !items.length) { $('empty').hidden = false; $('empty').textContent = '찾는 여행이 없어요.'; }
  for (const g of GROUPS) {
    const list = items.filter((r) => r._st.kind === g.kind).sort(sorter(g.kind));
    if (!list.length) continue;
    const sec = document.createElement('section'); sec.className = 'group';
    const h = document.createElement('h3'); h.append(g.title);
    const cn = document.createElement('span'); cn.className = 'count'; cn.textContent = list.length; h.append(cn); sec.append(h);
    const grid = document.createElement('div'); grid.className = 'grid';
    for (const it of list) grid.append(card(it, onDelete));
    sec.append(grid); root.append(sec);
  }
}

function card(it, onDelete) {
  const st = it._st, period = fmtPeriod(it.startDate, it.endDate);
  const el = document.createElement('div'); el.className = 'card';
  const open = document.createElement('button'); open.className = 'card-open'; open.type = 'button';
  open.setAttribute('aria-label', [it.title, it.destination, period, st.label].filter(Boolean).join(', '));
  open.addEventListener('click', () => { location.hash = '#/v/' + it.id; });
  const th = document.createElement('div'); th.className = 'thumb';
  if (it.cover) {
    const u = URL.createObjectURL(it.cover); urls.push(u);
    th.classList.add('img'); th.style.backgroundImage = `url(${u})`;
  } else {
    th.classList.add('band'); th.style.setProperty('--band', bandFor(it.id));
    const t1 = document.createElement('span'); t1.className = 'cover-dest'; t1.textContent = it.destination || stripExt(it.name);
    th.append(t1);
    if (period) { const t2 = document.createElement('span'); t2.className = 'cover-period'; t2.textContent = period; th.append(t2); }
  }
  const badge = document.createElement('span'); badge.className = 'badge'; badge.textContent = it.type.toUpperCase();
  th.append(badge);
  if (st.label) {
    const sb = document.createElement('span'); sb.className = 'status ' + st.kind; sb.textContent = st.label; th.append(sb);
  }
  const info = document.createElement('div'); info.className = 'card-info';
  const b = document.createElement('b'); b.textContent = it.title;
  info.append(b);
  const dest = [it.destination, period].filter(Boolean).join(' · ');
  if (dest) { const d = document.createElement('span'); d.className = 'dest'; d.textContent = dest; info.append(d); }
  const m = document.createElement('span');
  m.textContent = `${it.type.toUpperCase()} · ${it.pages}페이지 · ${fmtSize(it.size)}` + (it.lastPage > 0 ? ` · ${it.lastPage + 1}페이지까지 봤어요` : '');
  info.append(m);
  open.append(th, info);

  const actions = document.createElement('div'); actions.className = 'card-actions';
  const edit = iconBtn('편집', `${it.title} 여행 정보 편집`, '<path d="M4 20h4L19 9l-4-4L4 16v4zM14 6l4 4"/>');
  edit.addEventListener('click', async () => {
    const f = await editMeta(it);
    if (f) { await patch(it.id, f); toast('저장했어요'); renderLibrary(onDelete); }
  });
  const del = iconBtn('삭제', `${it.title} 삭제`, '<path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/>');
  del.classList.add('del');
  del.addEventListener('click', () => onDelete(it));
  actions.append(edit, del);
  const foot = document.createElement('div'); foot.className = 'card-foot';
  el.append(open, foot);

  if (it.pinnedPages.length) {
    const chips = document.createElement('div'); chips.className = 'pin-chips';
    for (const p of [...it.pinnedPages].sort((x, y) => x - y).slice(0, 6)) {
      const a = document.createElement('a'); a.href = `#/v/${it.id}/${p + 1}`; a.textContent = `★ ${p + 1}p`;
      a.setAttribute('aria-label', `${it.title} ${p + 1}페이지로 바로 가기`);
      chips.append(a);
    }
    foot.append(chips);
  }
  foot.append(actions);
  return el;
}
function iconBtn(title, label, path) {
  const b = document.createElement('button'); b.type = 'button'; b.className = 'card-btn'; b.title = title; b.setAttribute('aria-label', label);
  b.innerHTML = `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${path}</svg>`;
  return b;
}
