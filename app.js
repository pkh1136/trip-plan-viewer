import { DB, patch } from './db.js';
import { $, uid, fmtDate, fmtSize, stripExt, typeOf, bandFor } from './util.js';
import { pdfjsLib, pdfOpts, toast, loadPptx } from './core.js';
import { V, showTitle, openViewer, closeViewer, setLayerHooks, initViewer, onMenu } from './viewer.js';
import { addPdfLayers, linkify, pageText } from './layers.js';
import { renderLibrary } from './library.js';
import { editMeta, confirmDialog } from './ui.js';
import { snapshotSlide } from './snapshot.js';
import { exportBackup, importBackup, storageInfo, requestPersist, mimeOf } from './backup.js';

const MAX_BYTES = 100 * 1024 * 1024;
const setStatus = (m) => ($('status').textContent = m || '');

setLayerHooks({ pdf: addPdfLayers, pptx: linkify });
initViewer({ onBack: () => { location.hash = ''; }, getText: pageText });

/* ---------- Library ---------- */
// 지연 삭제: 먼저 숨기고(pendingDelete) 5초 안에 "실행 취소"가 없으면 실제로 지운다
const UNDO_MS = 5000;
async function deleteItem(it) {
  const ok = await confirmDialog({ title: '이 여행을 삭제할까요?', message: `"${it.title}" 파일이 이 브라우저에서 지워져요.`, okText: '삭제', danger: true });
  if (!ok) return;
  await patch(it.id, { pendingDelete: true });
  let undone = false;
  const finalize = async () => { if (!undone) await DB.del(it.id).catch(() => {}); };
  setTimeout(finalize, UNDO_MS + 300);
  toast(`"${it.title}"을(를) 삭제했어요`, {
    ms: UNDO_MS,
    action: { label: '실행 취소', fn: async () => { undone = true; await patch(it.id, { pendingDelete: false }); toast('삭제를 취소했어요'); refresh(); } },
  });
  refresh();
}
async function purgePending() { for (const r of await DB.all()) if (r.pendingDelete) await DB.del(r.id).catch(() => {}); }
const refresh = async () => { await renderLibrary(deleteItem); updateStorage(); backfillCovers(); };
// 예전에 올린 PPTX(표지 없음)의 표지를 한 번씩 만들어 둔다
let backfilling = false;
async function backfillCovers() {
  if (backfilling) return; backfilling = true;
  try {
    for (const r of await DB.all()) {
      if (r.type !== 'pptx' || r.cover || r.coverTried || r.pendingDelete) continue;
      if ($('library').hidden) break;
      const host = document.createElement('div');
      host.style.cssText = 'position:fixed;left:-99999px;top:0;width:960px;height:540px';
      document.body.append(host);
      let cover = null;
      try { const { w, h } = await loadPptx(host, await r.file.arrayBuffer(), r.ratio); cover = await snapshotSlide(host, w, h, 520); } catch {}
      finally { host.remove(); }
      await patch(r.id, { cover, coverTried: true });
      if (!$('library').hidden) await renderLibrary(deleteItem);
    }
  } finally { backfilling = false; }
}
async function updateStorage() {
  const s = await storageInfo();
  $('storage').textContent = s.text;
  $('persist-note').hidden = s.persisted !== false;
}

/* ---------- Upload ---------- */
async function handleFiles(fileList) {
  const files = [...fileList];
  if (!files.length) return;
  const saved = [], failed = [];
  for (let n = 0; n < files.length; n++) {
    const f = files[n];
    const type = typeOf(f);
    if (!type) { failed.push([f.name, 'PPTX·PDF가 아니에요']); continue; }
    if (f.size > MAX_BYTES) { failed.push([f.name, '100MB를 넘어요']); continue; }
    setStatus(files.length > 1 ? `${n + 1}/${files.length} 처리 중… ${f.name}` : `${f.name} 처리 중…`);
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
        try {
          const { p, ratio, w, h } = await loadPptx(host, buf);
          rec.pages = p.slideCount || 1; rec.ratio = ratio;
          rec.cover = await snapshotSlide(host, w, h, 520); rec.coverTried = true;
        }
        finally { host.remove(); }
      }
      await DB.put(rec); saved.push(rec.id);
    } catch (e) {
      console.error(e);
      failed.push([f.name, '읽지 못했어요(손상되었거나 암호가 걸린 파일일 수 있어요)']);
    }
  }
  if (saved.length) await requestPersist();
  // 결과는 한 번에 요약한다
  setStatus(saved.length ? `${saved.length}개 파일을 저장했어요` : '');
  if (failed.length) {
    const detail = failed.map(([n, why]) => `${n}: ${why}`).join(' / ');
    toast(files.length === 1 ? detail : `${saved.length}개 저장, ${failed.length}개 실패 (${detail})`, { ms: 7000 });
  } else if (saved.length > 1) toast(`${saved.length}개를 저장했어요`);
  await refresh();
  if (saved.length === 1 && files.length === 1) {
    const id = saved[0], rec = await DB.get(id);
    const f = await editMeta(rec, { first: true });
    if (f) await patch(id, f);
    location.hash = '#/v/' + id;
  }
}

/* ---------- 이벤트 ---------- */
const pick = $('file-input');
$('pick').addEventListener('click', () => pick.click());
$('nav-upload').addEventListener('click', () => { if (location.hash) location.hash = ''; pick.click(); });
$('nav-library').addEventListener('click', () => { location.hash = ''; });
$('brand').addEventListener('click', (e) => { e.preventDefault(); location.hash = ''; });
pick.addEventListener('change', () => { handleFiles(pick.files); pick.value = ''; });

// 페이지 어디에 놓아도 업로드: 끄는 동안 전면 오버레이 표시
let dragDepth = 0;
const hasFiles = (e) => [...(e.dataTransfer?.types || [])].includes('Files');
window.addEventListener('dragenter', (e) => { if (!hasFiles(e)) return; e.preventDefault(); dragDepth++; $('drop-overlay').hidden = false; });
window.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
window.addEventListener('dragleave', (e) => { if (!hasFiles(e)) return; dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) $('drop-overlay').hidden = true; });
window.addEventListener('drop', (e) => {
  if (!hasFiles(e)) return;
  e.preventDefault(); dragDepth = 0; $('drop-overlay').hidden = true;
  handleFiles(e.dataTransfer.files);
});

function downloadBlob(blob, name) {
  const u = URL.createObjectURL(blob), a = document.createElement('a');
  a.href = u; a.download = name; document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 4000);
}
onMenu('share', async () => {
  if (!V.rec) return;
  const f = new File([V.rec.file], V.rec.name, { type: mimeOf(V.rec.type) });
  if (navigator.canShare?.({ files: [f] })) {
    try { await navigator.share({ files: [f], title: V.rec.title }); return; }
    catch (e) { if (e.name === 'AbortError') return; }
  }
  toast('이 브라우저는 파일 공유를 지원하지 않아 원본을 내려받아요');
  downloadBlob(V.rec.file, V.rec.name);
});
$('backup-export').addEventListener('click', async () => {
  const { blob, count, name } = await exportBackup();
  if (!count) { toast('백업할 여행이 아직 없어요'); return; }
  downloadBlob(blob, name); toast(`${count}개 여행을 백업 파일로 내려받았어요`);
});
$('backup-import').addEventListener('click', () => $('backup-input').click());
$('backup-input').addEventListener('change', async (e) => {
  const f = e.target.files[0]; e.target.value = '';
  if (!f) return;
  try {
    const { added, skipped } = await importBackup(f);
    toast(`${added}개 불러왔어요` + (skipped ? ` (이미 있는 ${skipped}개는 건너뜀)` : ''));
    await refresh();
  } catch (err) { toast(err.message || '백업 파일을 읽지 못했어요'); }
});
onMenu('download', () => {
  if (!V.rec) return;
  const u = URL.createObjectURL(V.rec.file), a = document.createElement('a');
  a.href = u; a.download = V.rec.name; document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 2000);
});
onMenu('rename', async () => {
  if (!V.rec) return;
  const f = await editMeta(V.rec);
  if (!f) return;
  V.rec = await patch(V.rec.id, f);
  showTitle(); toast('저장했어요');
});

/* ---------- routing ---------- */
async function route() {
  const m = location.hash.match(/^#\/v\/([\w-]+)(?:\/(\d+))?$/);
  if (m) await openViewer(m[1], m[2] ? +m[2] - 1 : undefined);
  else { closeViewer(); $('library').hidden = false; await refresh(); }
}
window.addEventListener('hashchange', route);
purgePending().finally(route);
