// 라이브러리 설정과 공용 도우미 (PDF.js, pptx-preview, 토스트)
import * as pdfjsLib from './vendor/pdf.min.mjs';
import { $ } from './util.js';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('./vendor/pdf.worker.min.mjs', import.meta.url).href;
export { pdfjsLib };

export const pdfOpts = (data) => ({
  data, cMapUrl: new URL('./vendor/cmaps/', import.meta.url).href, cMapPacked: true,
  standardFontDataUrl: new URL('./vendor/standard_fonts/', import.meta.url).href,
});

let toastTimer;
/** 토스트. opts.action = { label, fn } 이면 버튼을 붙인다. opts.ms = 표시 시간 */
export function toast(msg, opts = {}) {
  const t = $('toast'); t.textContent = '';
  const span = document.createElement('span'); span.textContent = msg; t.append(span);
  if (opts.action) {
    const b = document.createElement('button'); b.type = 'button'; b.textContent = opts.action.label;
    b.addEventListener('click', () => { t.hidden = true; clearTimeout(toastTimer); opts.action.fn(); });
    t.append(b);
  }
  t.hidden = false;
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; opts.onExpire?.(); }, opts.ms || 3500);
}

/** PPTX를 host에 올린다. ratio(높이/너비)를 모르면 먼저 읽어서 실제 슬라이드 비율로 init한다. */
export async function loadPptx(host, buf, ratio) {
  const W = 960;
  if (!(ratio > 0)) {
    const probe = window.pptxPreview.init(document.createElement('div'), { width: W, height: 540, mode: 'slide' });
    const pptx = await probe.load(buf);
    ratio = pptx && pptx.width > 0 && pptx.height > 0 ? pptx.height / pptx.width : 9 / 16;
  }
  const h = Math.round(W * ratio);
  const p = window.pptxPreview.init(host, { width: W, height: h, mode: 'slide' });
  await p.preview(buf);
  return { p, w: W, h, ratio };
}
