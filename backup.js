// 전체 백업/복원: 외부 라이브러리 없이 단일 파일(.tripbak)로 묶는다.
// 구조: "TRIPBAK1" (8바이트) | 헤더 길이(uint32 LE) | 헤더 JSON(UTF-8) | 본문 Blob들(헤더의 순서·길이대로)
import { DB } from './db.js';
import { uid } from './util.js';

const MAGIC = 'TRIPBAK1';
const MIME = { pdf: 'application/pdf', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' };
export const mimeOf = (type) => MIME[type] || 'application/octet-stream';

export async function exportBackup() {
  const items = (await DB.all()).filter((r) => !r.pendingDelete);
  const metas = [], parts = [];
  for (const r of items) {
    const { file, cover, ...meta } = r;
    meta.fileLen = file.size;
    meta.coverLen = cover ? cover.size : 0;
    meta.coverType = cover ? cover.type : '';
    metas.push(meta); parts.push(file); if (cover) parts.push(cover);
  }
  const header = new TextEncoder().encode(JSON.stringify({ v: 1, createdAt: Date.now(), items: metas }));
  const len = new Uint8Array(4); new DataView(len.buffer).setUint32(0, header.length, true);
  const blob = new Blob([MAGIC, len, header, ...parts], { type: 'application/octet-stream' });
  const d = new Date(), p = (n) => String(n).padStart(2, '0');
  return { blob, count: items.length, name: `여행보관함-백업-${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}.tripbak` };
}

/** 반환: { added, skipped } — 같은 id가 이미 있으면, 같은 파일(이름·크기 동일)은 건너뛰고 다르면 새 id로 추가 */
export async function importBackup(file) {
  const head = new Uint8Array(await file.slice(0, 12).arrayBuffer());
  if (new TextDecoder().decode(head.slice(0, 8)) !== MAGIC) throw new Error('여행 보관함 백업 파일이 아니에요');
  const hlen = new DataView(head.buffer).getUint32(8, true);
  if (hlen <= 0 || 12 + hlen > file.size) throw new Error('백업 파일이 손상되었어요');
  const data = JSON.parse(new TextDecoder().decode(new Uint8Array(await file.slice(12, 12 + hlen).arrayBuffer())));
  if (!data || !Array.isArray(data.items)) throw new Error('백업 파일이 손상되었어요');
  const existing = new Map((await DB.all()).map((r) => [r.id, r]));
  let pos = 12 + hlen, added = 0, skipped = 0;
  for (const m of data.items) {
    const fileEnd = pos + m.fileLen, coverEnd = fileEnd + (m.coverLen || 0);
    if (coverEnd > file.size) throw new Error('백업 파일이 손상되었어요');
    const clash = existing.get(m.id);
    if (clash && clash.name === m.name && clash.size === m.size) { skipped++; pos = coverEnd; continue; }
    const { fileLen, coverLen, coverType, ...rec } = m;
    rec.file = new File([file.slice(pos, fileEnd)], m.name, { type: mimeOf(m.type) });
    rec.cover = coverLen ? file.slice(fileEnd, coverEnd, coverType || 'image/jpeg') : null;
    if (clash) rec.id = uid();
    rec.pendingDelete = false;
    await DB.put(rec); existing.set(rec.id, rec); added++;
    pos = coverEnd;
  }
  return { added, skipped };
}

/* ---------- 저장 공간 ---------- */
const fmt = (b) => (b >= 1073741824 ? (b / 1073741824).toFixed(1) + ' GB' : Math.max(0.1, b / 1048576).toFixed(b >= 10485760 ? 0 : 1) + ' MB');
export async function storageInfo() {
  let usage = 0, quota = 0, persisted = null;
  try { const e = await navigator.storage.estimate(); usage = e.usage || 0; quota = e.quota || 0; } catch {}
  try { persisted = await navigator.storage.persisted(); } catch {}
  return { text: quota ? `사용 중 ${fmt(usage)} / 약 ${fmt(quota)} 가능` : '', persisted };
}
export async function requestPersist() {
  try { return await navigator.storage.persist(); } catch { return false; }
}
