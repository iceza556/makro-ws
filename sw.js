// Service worker ของแอป: ให้ติดตั้งเป็นแอปได้ และเปิดได้ตอนไม่มีเน็ต
// ใช้ของจากเน็ตก่อนเสมอ (มีเน็ต = ได้เวอร์ชันล่าสุดทันที ไม่ค้างเวอร์ชันเก่า) ไม่มีเน็ตค่อยใช้สำเนาที่เก็บไว้
// เก็บเฉพาะไฟล์ของเว็บนี้เอง ไม่แตะคำขอไป Microsoft/OneDrive (ราคาอยู่ใน IndexedDB ของหน้าเว็บอยู่แล้ว)
const CACHE = 'makro-ws-v1';
const SHELL = ['./', 'manifest.webmanifest', 'vendor/tailwind.css', 'vendor/xlsx.full.min.js', 'vendor/msal-browser.min.js', 'icons/icon-192.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;   // ไฟล์จากที่อื่น (Microsoft, ฟอนต์) ให้เบราว์เซอร์จัดการเอง
  if (/\/(api\/.*|login|logout)$/.test(url.pathname)) return;   // เวอร์ชันเซิร์ฟเวอร์: ไม่เก็บไฟล์ราคา/หน้าใส่รหัสผ่านไว้ในเครื่อง
  const nav = req.mode === 'navigate';
  e.respondWith(fetch(req).then(res => {
    if (res.ok){ const copy = res.clone(); caches.open(CACHE).then(c => c.put(nav ? './' : req, copy)); }   // ทุกหน้าของแอปคือหน้าเดียวกัน เก็บไว้ที่ './'
    return res;
  }).catch(() => caches.match(nav ? './' : req, {ignoreSearch: true}).then(r => r || Response.error())));
});
