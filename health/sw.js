// 건강차트는 https://naite2288.github.io/health/ 로 옮겼어요. 예전 서비스 워커를 스스로 지웁니다.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('health-')).map(k => caches.delete(k))))
    .then(() => self.registration.unregister())
    .then(() => self.clients.matchAll()).then(cs => cs.forEach(c => c.navigate('https://naite2288.github.io/health/'))));
});
