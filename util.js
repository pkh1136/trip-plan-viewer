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
