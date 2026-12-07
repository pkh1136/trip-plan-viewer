export const $ = (id) => document.getElementById(id);
export const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
export const fmtDate = (t) => { const d = new Date(t); return `${d.getMonth() + 1}월 ${d.getDate()}일`; };
export const fmtSize = (b) => b > 1048576 ? (b / 1048576).toFixed(1) + 'MB' : Math.max(1, Math.round(b / 1024)) + 'KB';
export const stripExt = (n) => n.replace(/\.(pdf|pptx)$/i, '');
export const typeOf = (f) => /\.pdf$/i.test(f.name) || f.type === 'application/pdf' ? 'pdf'
  : /\.pptx$/i.test(f.name) ? 'pptx' : null;
export const BANDS = ['#1F6F6B', '#2F5D9E', '#9A4B2B', '#5B4B8A', '#7A5C12', '#8A3B55'];
export const bandFor = (id) => BANDS[[...id].reduce((a, c) => a + c.charCodeAt(0), 0) % BANDS.length];
export const esc = (s) => s.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
export const clamp = (v, a, b) => Math.max(a, Math.min(b, v));

/* ---------- 날짜 도우미 (YYYY-MM-DD, 로컬 기준) ---------- */
export const parseDay = (s) => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ''); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; };
export const dayDiff = (a, b) => Math.round((a - b) / 86400000); // a - b (일)
export const todayStart = () => { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); };
const md = (d, withYear) => (withYear ? `${d.getFullYear()}.` : '') + `${d.getMonth() + 1}.${d.getDate()}`;
export function fmtPeriod(start, end) {
  const s = parseDay(start), e = parseDay(end);
  if (!s && !e) return '';
  const yr = todayStart().getFullYear();
  const a = s || e, b = e || s;
  const withYear = a.getFullYear() !== yr || b.getFullYear() !== yr;
  return +a === +b ? md(a, withYear) : `${md(a, withYear)}–${md(b, withYear)}`;
}
/** 여행 상태: upcoming(D-n) / ongoing(n일차) / past / undated */
export function tripStatus(rec, now = todayStart()) {
  const s = parseDay(rec.startDate) || parseDay(rec.endDate), e = parseDay(rec.endDate) || parseDay(rec.startDate);
  if (!s) return { kind: 'undated', label: '', order: 3 };
  if (now < s) { const n = dayDiff(s, now); return { kind: 'upcoming', label: n === 0 ? '오늘 출발' : `D-${n}`, order: 1, start: s }; }
  if (now <= e) return { kind: 'ongoing', label: `여행 중 ${dayDiff(now, s) + 1}일차`, order: 0, start: s };
  return { kind: 'past', label: '다녀옴', order: 2, start: s };
}
