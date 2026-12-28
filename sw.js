// Service worker ของแอป: ให้ติดตั้งเป็นแอปได้ และเปิดได้ตอนไม่มีเน็ต
// ใช้ของจากเน็ตก่อน (เน็ตปกติ = ได้เวอร์ชันล่าสุดทันที) ไม่มีเน็ตหรือเน็ตช้าค่อยใช้สำเนาที่เก็บไว้
// เก็บเฉพาะไฟล์ของเว็บนี้เอง ไม่แตะคำขอไป Microsoft/OneDrive (ราคาอยู่ใน IndexedDB ของหน้าเว็บอยู่แล้ว)
const CACHE = 'makro-ws-v1';
const SHELL = ['./', 'manifest.webmanifest', 'vendor/tailwind.css', 'vendor/xlsx.full.min.js', 'vendor/msal-browser.min.js', 'icons/icon-192.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// เน็ตช้า: รอไม่เกิน WAIT_MS แล้วเปิดจากสำเนาในเครื่องไปก่อน ส่วนของใหม่โหลดต่อเบื้องหลังไว้ใช้ครั้งหน้า
const WAIT_MS = 2500;
let slowUntil = 0;   // เพิ่งเจอว่าเน็ตช้า: ไฟล์อื่นของหน้าเดียวกันใช้สำเนาเลย ไม่ต้องรอซ้ำทีละไฟล์
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;   // ไฟล์จากที่อื่น (Microsoft, ฟอนต์) ให้เบราว์เซอร์จัดการเอง
  if (/\/(api\/.*|login|logout)$/.test(url.pathname)) return;   // เวอร์ชันเซิร์ฟเวอร์: ไม่เก็บไฟล์ราคา/หน้าใส่รหัสผ่านไว้ในเครื่อง
  const nav = req.mode === 'navigate', key = nav ? './' : req;
  const home = new URL('./', location.href).pathname, isApp = url.pathname === home || url.pathname === home + 'index.html';
  const net = fetch(req).then(res => {
    if (res.ok && (!nav || isApp)){ const copy = res.clone(); e.waitUntil(caches.open(CACHE).then(c => c.put(key, copy)).catch(() => {})); }   // เก็บที่ './' เฉพาะหน้าแอปจริง
    return res;
  });
  e.waitUntil(net.catch(() => {}));
  const cached = () => caches.match(key, {ignoreSearch: true});
  if (nav && !isApp){ e.respondWith(net.catch(() => cached().then(r => r || Response.error()))); return; }   // เปิดไฟล์อื่นโดยตรง: ไม่เอาหน้าแอปมาแทนเพราะเน็ตช้า
  if (nav) slowUntil = 0;   // เปิดหน้าใหม่: ให้โอกาสเน็ตอีกครั้ง
  const late = new Promise(ok => setTimeout(ok, !nav && Date.now() < slowUntil ? 0 : WAIT_MS)).then(cached).then(r => {
    if (!r) return net;     // ยังไม่มีสำเนา (เปิดครั้งแรก) ต้องรอเน็ต
    slowUntil = Date.now() + 15000; return r;
  });
  e.respondWith(Promise.race([net, late]).catch(cached).then(r => r || Response.error()));
});
