// ทำให้ติดตั้งเป็นแอปได้: เก็บหน้าแรกไว้ใช้ตอนออฟไลน์ ส่วนข้อมูลอื่นดึงจากอินเทอร์เน็ตตามปกติ
const CACHE = 'elearning-rson-v1';
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.add('./')).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  if (e.request.mode !== 'navigate') return;   // ไม่ยุ่งกับการเรียกข้อมูลจาก Apps Script
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(x => x.put('./', c)); return r; })
    .catch(() => caches.match('./')));
});
