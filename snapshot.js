// PPTX 슬라이드 DOM을 이미지로 만든다 (SVG foreignObject → canvas). 실패하면 null을 돌려 호출 쪽이 대체 표시를 쓴다.
let fontCssP;
async function toDataUrl(blob) {
  return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(blob); });
}
// 썸네일에서도 한글이 깨지지 않도록 vendor 폰트를 data URI로 넣는다 (한 번만 만들어 재사용)
function fontCss() {
  return fontCssP || (fontCssP = (async () => {
    try {
      const get = async (f) => toDataUrl(await (await fetch(new URL(`./vendor/fonts/${f}`, import.meta.url))).blob());
      const [r, b] = await Promise.all([get('sans-400.woff2'), get('sans-700.woff2')]);
      return `@font-face{font-family:'NSK';font-weight:100 500;src:url(${r}) format('woff2')}` +
             `@font-face{font-family:'NSK';font-weight:600 900;src:url(${b}) format('woff2')}` +
             `.snap,.snap *{font-family:'NSK',sans-serif !important}`;
    } catch { return ''; }
  })());
}
async function inlineUrls(root) {
  const conv = async (u) => { try { return await toDataUrl(await (await fetch(u)).blob()); } catch { return u; } };
  for (const img of root.querySelectorAll('img')) { const s = img.getAttribute('src'); if (s && !s.startsWith('data:')) img.setAttribute('src', await conv(s)); }
  for (const el of root.querySelectorAll('[style*="url("]')) {
    const st = el.getAttribute('style'); const m = st.match(/url\(["']?(blob:[^"')]+)["']?\)/);
    if (m) el.setAttribute('style', st.replace(m[0], `url(${await conv(m[1])})`));
  }
}

/** host 안에 그려진 현재 슬라이드 → JPEG Blob (가로 outW px). w,h = 슬라이드 기준 크기 */
export async function snapshotSlide(host, w, h, outW = 480) {
  try {
    const src = host.querySelector('.pptx-preview-wrapper') || host.firstElementChild;
    if (!src) return null;
    const clone = src.cloneNode(true);
    clone.classList.add('snap');
    clone.setAttribute('xmlns', 'http://www.w3.org/1999/xhtml');
    clone.style.cssText += `;position:relative;margin:0;transform:none;width:${w}px;height:${h}px;`;
    clone.querySelectorAll('[class*="pptx-preview-wrapper-"]').forEach((n) => { if (!n.classList.contains('pptx-preview-wrapper')) n.remove(); });
    await inlineUrls(clone);
    const css = await fontCss();
    const xhtml = new XMLSerializer().serializeToString(clone);
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}"><foreignObject width="100%" height="100%"><div xmlns="http://www.w3.org/1999/xhtml"><style>${css}</style>${xhtml}</div></foreignObject></svg>`;
    const img = new Image();
    img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    await img.decode();
    const c = document.createElement('canvas'); c.width = outW; c.height = Math.round(outW * h / w);
    const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(img, 0, 0, c.width, c.height);
    return await new Promise((res) => { try { c.toBlob((b) => res(b), 'image/jpeg', 0.82); } catch { res(null); } });
  } catch (e) { console.warn('슬라이드 이미지 변환 실패', e); return null; }
}
