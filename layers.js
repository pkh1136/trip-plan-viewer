import { pdfjsLib } from './core.js';
import { V, show } from './viewer.js';

/* ---------- PDF 텍스트 레이어·링크 ---------- */
export async function addPdfLayers(pg, vp, wrap) {
  try {
    const tl = document.createElement('div'); tl.className = 'textLayer'; wrap.append(tl);
    const layer = new pdfjsLib.TextLayer({ textContentSource: pg.streamTextContent(), container: tl, viewport: vp });
    await layer.render();
    linkify(tl);
  } catch (e) { console.warn('텍스트 레이어 실패', e); }
  try {
    const anns = await pg.getAnnotations({ intent: 'display' });
    for (const a of anns) {
      if (a.subtype !== 'Link') continue;
      const url = a.url || a.unsafeUrl;
      if (!url && !a.dest) continue;
      const t = vp.transform;
      const p1 = [a.rect[0], a.rect[1]], p2 = [a.rect[2], a.rect[3]];
      pdfjsLib.Util.applyTransform(p1, t); pdfjsLib.Util.applyTransform(p2, t);
      const [x1, y1] = p1, [x2, y2] = p2;
      const el = document.createElement('a'); el.className = 'pdf-link';
      el.style.cssText = `left:${Math.min(x1, x2)}px;top:${Math.min(y1, y2)}px;width:${Math.abs(x2 - x1)}px;height:${Math.abs(y2 - y1)}px`;
      if (url && /^(https?:|mailto:|tel:)/i.test(url)) {
        el.href = url; el.target = '_blank'; el.rel = 'noopener noreferrer'; el.setAttribute('aria-label', '링크: ' + url);
      } else if (a.dest) {
        el.href = '#'; el.setAttribute('aria-label', '문서 안 이동');
        el.addEventListener('click', async (ev) => {
          ev.preventDefault();
          try {
            const dest = typeof a.dest === 'string' ? await V.doc.getDestination(a.dest) : a.dest;
            const ref = dest && dest[0];
            const page = typeof ref === 'object' ? await V.doc.getPageIndex(ref) : ref;
            if (Number.isInteger(page)) show(page);
          } catch {}
        });
      } else continue;
      wrap.append(el);
    }
  } catch (e) { console.warn('링크 레이어 실패', e); }
}

// 본문 속 http(s) 주소를 눌러서 열 수 있게 한다 (이미 링크인 곳은 건너뜀)
const URL_RE = /https?:\/\/[^\s<>"'”’)\]]+/gi;
export function linkify(root) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode: (n) => !n.parentElement.closest('a,mark') && /https?:\/\//i.test(n.nodeValue) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT,
  });
  const nodes = []; while (walker.nextNode()) nodes.push(walker.currentNode);
  for (const node of nodes) {
    const text = node.nodeValue; const frag = document.createDocumentFragment(); let last = 0, m;
    URL_RE.lastIndex = 0;
    while ((m = URL_RE.exec(text))) {
      const url = m[0].replace(/[.,;:!?]+$/, '');
      if (m.index > last) frag.append(text.slice(last, m.index));
      const a = document.createElement('a'); a.className = 'auto-link'; a.href = url; a.target = '_blank'; a.rel = 'noopener noreferrer'; a.textContent = url;
      a.style.pointerEvents = 'auto';
      frag.append(a); last = m.index + url.length; URL_RE.lastIndex = last;
    }
    if (last < text.length) frag.append(text.slice(last));
    node.parentNode.replaceChild(frag, node);
  }
}

/* ---------- 검색용 텍스트 ---------- */
export async function pageText(i) {
  if (V.textCache[i] != null) return V.textCache[i];
  let t = '';
  if (V.rec.type === 'pdf' && V.doc) {
    const pg = await V.doc.getPage(i + 1); const tc = await pg.getTextContent();
    t = tc.items.map((it) => it.str).join(' ');
  } else if (V.pptx) {
    // 슬라이드를 한 번씩 그려서 텍스트를 읽고, 보던 슬라이드로 되돌린다 (같은 작업 안이라 깜빡이지 않음)
    const { p, host } = V.pptx;
    for (let k = 0; k < V.total; k++) {
      if (V.textCache[k] == null) { p.renderSingleSlide(k); V.textCache[k] = host.textContent.replace(/\s+/g, ' ').trim(); }
    }
    p.renderSingleSlide(V.idx);
    return V.textCache[i];
  }
  return (V.textCache[i] = t);
}
