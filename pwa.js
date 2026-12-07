// 서비스 워커 등록 + 오프라인 배지
if ('serviceWorker' in navigator) {
  addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js').catch((e) => console.warn('서비스 워커 등록 실패', e));
  });
}
const badge = document.getElementById('offline-badge');
const sync = () => { if (badge) badge.hidden = navigator.onLine; };
addEventListener('online', sync);
addEventListener('offline', sync);
sync();
