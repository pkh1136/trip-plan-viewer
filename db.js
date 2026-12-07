// IndexedDB 저장소. 새 필드는 모두 optional이며 normalize()가 기본값을 채운다.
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

export function normalize(r) {
  if (!r) return r;
  r.title = r.title || r.name;
  r.destination = r.destination || '';
  r.startDate = r.startDate || '';
  r.endDate = r.endDate || '';
  r.memo = r.memo || '';
  r.lastPage = Number.isInteger(r.lastPage) ? r.lastPage : 0;
  r.pinnedPages = Array.isArray(r.pinnedPages) ? r.pinnedPages : [];
  return r;
}

export const DB = {
  all: async () => (await tx('readonly', (s) => s.getAll())).map(normalize),
  get: async (id) => normalize(await tx('readonly', (s) => s.get(id))),
  put: (rec) => tx('readwrite', (s) => s.put(rec)),
  del: (id) => tx('readwrite', (s) => s.delete(id)),
};

// 저장된 레코드 일부 필드만 갱신 (읽기 → 병합 → 쓰기)
export async function patch(id, fields) {
  const rec = await DB.get(id);
  if (!rec) return null;
  Object.assign(rec, fields);
  await DB.put(rec);
  return rec;
}
