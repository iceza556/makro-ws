// ทดสอบเวอร์ชันเซิร์ฟเวอร์: worker จริงรันในตัวจำลองของ Cloudflare (workerd) + Microsoft ปลอม + เบราว์เซอร์จริง
// ราคาเป็นราคาสมมติจาก tests/make-xlsx.js ไม่แตะไฟล์จริงใน Teams
const { Miniflare, Response, convertV4MiniflareOptions } = require('miniflare');
const { chromium } = require('playwright-core');
const { execSync } = require('child_process');
const fs = require('fs'), path = require('path');
const SERVER = path.resolve(__dirname, '..'), DATA = path.resolve(SERVER, '..', 'tests', 'data');
const BROWSER = process.env.BROWSER_PATH || 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe';
require('../../tests/make-xlsx.js');
const V1 = fs.readFileSync(path.join(DATA, 'prices-v1.xlsx')), V2 = fs.readFileSync(path.join(DATA, 'prices-v2.xlsx'));

let pass = 0, fail = 0;
const ok = (c, name, extra) => { c ? pass++ : fail++; console.log((c ? '  ✔ ' : '  ✘ ') + name + (!c && extra !== undefined ? '  →  ' + JSON.stringify(extra) : '')); };
const section = n => console.log('\n■ ' + n);

// ---------- Microsoft ปลอม ----------
const ms = { file: V1, tag: 't1', mod: '2026-12-01T03:00:00Z', metaStatus: 200, sharesOk: false, tokenOk: true, calls: [] };
const J = (o, status = 200) => new Response(JSON.stringify(o), { status, headers: { 'content-type': 'application/json' } });
async function microsoft(req){
  const u = new URL(req.url), p = decodeURIComponent(u.pathname), auth = req.headers.get('authorization');
  ms.calls.push({ method: req.method, host: u.host, p, auth });
  if (u.host === 'login.microsoftonline.com') return ms.tokenOk ? J({ access_token: 'APP', expires_in: 3600 }) : J({ error: 'invalid_client', error_description: 'AADSTS7000215: Invalid client secret\r\nTrace ID: x' }, 401);
  if (u.host === 'dl.example') return auth ? new Response('no auth allowed', { status: 401 }) : new Response(ms.file);
  if (u.host !== 'graph.microsoft.com' || auth !== 'Bearer APP') return J({ error: { message: 'bad token' } }, 401);
  if (p.includes('/shares/')) return ms.sharesOk ? J({ id: 'ITEM', name: 'ราคา.xlsx', parentReference: { driveId: 'DRV' } }) : J({ error: { message: 'accessDenied' } }, 403);
  if (p === '/v1.0/sites/example.sharepoint.com:/sites/Team') return J({ id: 'SITE' });
  if (p === '/v1.0/sites/SITE/drives') return J({ value: [{ id: 'D0' }, { id: 'DRV' }] });
  if (p.startsWith('/v1.0/drives/D0/root/search')) return J({ value: [{ id: 'x', name: 'สำเนา ราคา.xlsx', file: {} }] });
  if (p.startsWith('/v1.0/drives/DRV/root/search')) return J({ value: [{ id: 'ITEM', name: 'ราคา.xlsx', file: {} }] });
  if (p === '/v1.0/drives/DRV/items/ITEM') return ms.metaStatus === 200 ? J({ name: 'ราคา.xlsx', size: ms.file.length, lastModifiedDateTime: ms.mod, cTag: ms.tag }) : J({ error: { message: 'ล่ม' } }, ms.metaStatus);
  if (p === '/v1.0/drives/DRV/items/ITEM/content') return new Response(null, { status: 302, headers: { location: 'https://dl.example/f?sig=1' } });
  return J({ error: { message: 'not found' } }, 404);
}
const ENV = { TENANT_ID: 'T', CLIENT_ID: 'C', CLIENT_SECRET: 'S', FILE_LINK: 'https://example.sharepoint.com/:x:/s/Team/abc', FILE_NAME: 'ราคา.xlsx', SITE_PASSWORD: 'รหัส 123', SESSION_SECRET: 'x'.repeat(40) };
// ย่อเวลาจำผลเช็กไฟล์จาก 30 วินาทีเหลือ 0 ให้เทสต์ไม่ต้องรอ
const script = fs.readFileSync(path.join(SERVER, 'src/worker.js'), 'utf8').replace('CHECK_MS = 30000', 'CHECK_MS = 0');
const options = (env = ENV, limit = 1000) => convertV4MiniflareOptions({
  modules: true, script, compatibilityDate: '2026-12-01', port: 8791, bindings: env, outboundService: microsoft,
  ratelimits: { LOGIN_LIMIT: { namespace_id: '1001', simple: { limit, period: 60 } } },
  assets: { directory: path.join(SERVER, 'public'), binding: 'ASSETS', assetConfig: { html_handling: 'none' }, routerConfig: { has_user_worker: true, invoke_user_worker_ahead_of_assets: true } } });

// ตัวกลางหน้า worker (พอร์ต 8790 → 8791) ไว้จำลองเน็ตช้า
let slow = 0, slowApi = true, rel = 0;   // rel = จำลองการปล่อยเวอร์ชันใหม่: ใส่เลขเวอร์ชันในหน้าเว็บและ CSS
require('http').createServer(async (q, r) => {
  if (slow && (slowApi || !/^\/(api|login)/.test(q.url))) await new Promise(k => setTimeout(k, slow));
  if (rel) for (const h of ['accept-encoding', 'if-none-match']) delete q.headers[h];
  const up = require('http').request({ port: 8791, host: '127.0.0.1', path: q.url, method: q.method, headers: q.headers }, async u => {
    const css = q.url.startsWith('/vendor/tailwind.css'), page = q.url === '/' && u.statusCode === 200;
    if (!rel || !(css || page)){ r.writeHead(u.statusCode, u.headers); return u.pipe(r); }
    const n = rel; let b = ''; u.setEncoding('utf8'); for await (const c of u) b += c;
    b = css ? b + `:root{--rel:${n}}` : b.replace('<html', `<html data-rel="${n}"`).replace(/tailwind\.css\?v=\w+/, 'tailwind.css?v=rel' + n);
    r.writeHead(200, { 'content-type': u.headers['content-type'], 'cache-control': css ? 'max-age=600' : 'no-store' }); r.end(b); });
  up.on('error', () => r.destroy()); q.pipe(up);
}).listen(8790);

(async () => {
  const toml = fs.readFileSync(path.join(SERVER, 'wrangler.toml'), 'utf8');
  execSync(toml.match(/^command = "(.*)"$/m)[1], { cwd: SERVER, shell: process.platform === 'win32' ? 'bash' : '/bin/sh' });   // คำสั่ง build จริงจาก wrangler.toml
  const mf = new Miniflare(options()); await mf.ready;
  const BASE = 'http://localhost:8790/';
  const get = (p, o = {}) => fetch(BASE + p, { redirect: 'manual', ...o });
  const signIn = pw => get('login', { method: 'POST', body: new URLSearchParams({ password: pw }) });

  section('1. ยังไม่ใส่รหัสผ่าน: ไม่เห็นอะไรที่เป็นราคา');
  for (const p of ['', 'index.html']){ const r = await get(p), t = await r.text(); ok(r.status === 401 && t.includes('type="password"') && !t.includes('mw-server'), `/${p} ได้หน้าใส่รหัสผ่าน`, r.status); }
  for (const p of ['api/meta', 'api/file']) ok((await get(p)).status === 401, `/${p} ตอบ 401`);
  ok(ms.calls.length === 0, 'ไม่มีคำขอไป Microsoft เลย');
  for (const p of ['vendor/tailwind.css', 'vendor/tailwind.css?v=abc', 'vendor/xlsx.full.min.js', 'manifest.webmanifest', 'icons/icon-192.png', 'sw.js']) ok((await get(p)).status === 200, `/${p} โหลดได้`);
  let r = await signIn('ผิด'); ok(r.status === 401 && !r.headers.get('set-cookie') && (await r.text()).includes('ไม่ถูกต้อง'), 'รหัสผิด: ไม่ให้เข้า');
  const future = Date.now() + 1e9;
  ok((await get('api/meta', { headers: { cookie: `mw_s=${future}.ปลอม`.replace('ปลอม', 'x'.repeat(43)) } })).status === 401, 'คุกกี้ปลอม: ไม่ให้เข้า');

  section('2. ใส่รหัสผ่านถูก');
  r = await signIn(ENV.SITE_PASSWORD); const sc = r.headers.get('set-cookie') || '', cookie = sc.split(';')[0];
  ok(r.status === 302 && /HttpOnly; Secure; SameSite=Lax/.test(sc), 'ได้คุกกี้แบบ HttpOnly + Secure', sc);
  const [exp, sig] = cookie.slice(5).split('.');
  ok((await get('api/meta', { headers: { cookie: `mw_s=${+exp + 1}.${sig}` } })).status === 401, 'แก้วันหมดอายุในคุกกี้: ไม่ให้เข้า');
  const H = { headers: { cookie } }, m = await (await get('api/meta', H)).json();
  ok(m.name === 'ราคา.xlsx' && m.cTag === 't1', 'อ่านข้อมูลไฟล์ได้ (หาไฟล์ในไซต์เอง เมื่อเปิดลิงก์แชร์ไม่ได้แบบ Sites.Selected)', m);
  ok(Buffer.from(await (await get('api/file', H)).arrayBuffer()).equals(V1), 'ได้ไฟล์ Excel ครบทุกไบต์');
  ok(ms.calls.filter(c => c.host === 'dl.example').every(c => !c.auth), 'ไม่ส่ง token ไปกับลิงก์ดาวน์โหลด');
  ok((await get('api/file', H)).headers.get('cache-control') === 'private, no-store', 'ไฟล์ราคาห้ามเก็บแคช');

  section('3. หน้าเว็บในเบราว์เซอร์');
  const browser = await chromium.launch({ executablePath: BROWSER, headless: true });
  const ctx = await browser.newContext({ viewport: { width: 1280, height: 900 } });
  await ctx.route(/fonts\.(googleapis|gstatic)\.com/, x => x.abort());
  const page = await ctx.newPage(), errors = [], outside = [];
  page.on('pageerror', e => errors.push(String(e)));
  page.on('request', q => { if (!q.url().startsWith(BASE) && !/fonts\.|^data:|^blob:/.test(q.url())) outside.push(q.url()); });
  const txt = s => page.$eval(s, e => e.textContent.trim());
  const status = t => page.waitForFunction(t => (document.querySelector('#fileStatus')?.textContent || '').includes(t), t, { timeout: 8000 }).then(() => true, () => false);
  const recheck = () => page.evaluate(() => window.dispatchEvent(new Event('focus')));   // เหมือนสลับกลับมาที่แท็บ = เช็กไฟล์ทันที
  const row = n => page.$$eval('#tbody tr', (rs, n) => (rs.find(x => x.textContent.includes(n)) || {}).textContent || '', n);
  const openCart = async () => { if (!(await page.$('body.cart-open'))) await page.click('#cartBtn'); };   // ตะกร้าเปิดจากแถบล่าง
  const enter = async () => { await page.fill('input[type=password]', mfPw); await page.click('button'); };
  let mfPw = ENV.SITE_PASSWORD;
  await page.goto(BASE); await enter();
  ok(await status('เชื่อมกับ ราคา.xlsx บน Teams'), 'ใส่รหัสแล้วราคาโหลดเอง', await txt('#fileStatus'));
  ok((await txt('#count')) === 'แสดง 6 จาก 6 รายการ', 'ตารางมี 6 รายการ', await txt('#count'));
  ok((await row('น้ำมันพืช')).includes('Makro ถูกกว่า ฿5.00'), 'เทียบราคาถูกต้อง');
  ok((await txt('#connectBtn')) === 'โหลดจาก Teams' && await page.$eval('#pickBtn', e => e.classList.contains('hidden')), 'ปุ่มเป็น "โหลดจาก Teams" ไม่มีปุ่มล็อกอิน/เลือกไฟล์', await txt('#connectBtn'));
  ok(!(await page.evaluate(() => document.body.innerText)).includes('Microsoft'), 'ไม่มีข้อความให้ล็อกอิน Microsoft');
  ok(outside.length === 0, 'หน้าเว็บไม่คุยกับที่อื่นนอกจากเซิร์ฟเวอร์นี้', outside);
  await page.click('#tbody [data-act=order][data-id="M1001"]'); await page.click('#tbody [data-act=order][data-id="M1002"]');
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT });

  section('4. ไฟล์ใน Teams เปลี่ยน');
  let n = ms.calls.filter(c => c.host === 'dl.example').length; await recheck(); await page.waitForTimeout(500);
  ok(ms.calls.filter(c => c.host === 'dl.example').length === n, 'ไฟล์ไม่เปลี่ยน: ไม่ดาวน์โหลดซ้ำ');
  ms.file = V2; ms.tag = 't2'; ms.mod = '2026-12-08T03:00:00Z';
  await openCart(); await page.focus('input[data-qty="M1001"]'); await recheck(); await page.waitForTimeout(500);
  ok((await row('น้ำตาลทราย')) !== '', 'กำลังพิมพ์จำนวน: ยังไม่วาดหน้าใหม่ทับ');
  await page.evaluate(() => document.activeElement.blur()); await recheck();
  ok(await page.waitForFunction(() => document.querySelector('#cartGrid').textContent.includes('ไม่มีในไฟล์ Excel'), null, { timeout: 8000 }).then(() => true, () => false), 'ราคาอัปเดตเอง ตะกร้ายังอยู่');
  await page.reload(); await status('เชื่อมกับ');
  ok((await page.$$('#cartMakro input[data-qty]')).length === 1, 'โหลดหน้าใหม่: ไม่ต้องใส่รหัสอีก ตะกร้ายังอยู่');

  section('5. ปัญหาที่อาจเจอ');
  ms.metaStatus = 503; await recheck();
  ok(await status('Microsoft ตอบ 503') && (await txt('#count')).includes('รายการ'), 'Microsoft ล่ม: แจ้งเตือน ราคาเดิมยังใช้ได้', await txt('#fileStatus'));
  ok(!(await page.$eval('#pickBtn', e => e.classList.contains('hidden'))), 'Microsoft ล่ม: เลือกไฟล์ Excel เองได้');
  ms.metaStatus = 200; await recheck(); ok(await status('เชื่อมกับ'), 'กลับมาใช้ได้: ต่อเองอัตโนมัติ');
  ms.file = Buffer.from('ไฟล์เสีย'); ms.tag = 't3'; ms.mod = '2026-12-08T04:00:00Z'; await recheck();
  ok(await status('ยังใช้ราคาเดิมอยู่'), 'ไฟล์เสีย: ใช้ราคาเดิม', await txt('#fileStatus'));
  n = ms.calls.filter(c => c.host === 'dl.example').length; await recheck(); await page.waitForTimeout(500);
  ok(ms.calls.filter(c => c.host === 'dl.example').length === n, 'ไฟล์เสีย: ไม่ดาวน์โหลดซ้ำ');
  ms.file = V1; ms.tag = 't4'; ms.mod = '2026-12-09T03:00:00Z'; await recheck(); ok(await status('เชื่อมกับ'), 'ไฟล์ถูกแก้แล้ว: โหลดใหม่เอง');

  section('6. เปิดเป็นแอป + ไม่มีเน็ต');
  await page.evaluate(() => navigator.serviceWorker.ready); await page.reload(); await status('เชื่อมกับ');
  const cached = await page.evaluate(async () => (await Promise.all((await caches.keys()).map(async k => (await (await caches.open(k)).keys()).map(q => new URL(q.url).pathname)))).flat());
  ok(cached.includes('/') && !cached.some(p => /api|login/.test(p)), 'ไฟล์ราคาและหน้ารหัสผ่านไม่ถูกเก็บในแคชของแอป', cached);
  await ctx.setOffline(true); await page.reload(); await page.waitForTimeout(800);
  ok((await txt('#count')) === 'แสดง 6 จาก 6 รายการ', 'ไม่มีเน็ต: เปิดได้ เห็นราคาล่าสุดที่โหลดไว้', await txt('#count'));
  ok(await status('ไม่มีเน็ต แสดงราคาล่าสุดที่โหลดไว้'), 'ไม่มีเน็ต: บอกเป็นภาษาไทย', await txt('#fileStatus'));
  await ctx.setOffline(false); await page.reload(); await status('เชื่อมกับ');

  section('6b. การแก้จากเว็บหลัก (PR 6) ใช้ได้ในเวอร์ชันเซิร์ฟเวอร์');
  const tab2 = await ctx.newPage(); await tab2.goto(BASE); await tab2.waitForFunction(() => (document.querySelector('#fileStatus')?.textContent || '').includes('เชื่อมกับ'));
  const qty = (pg, id) => pg.$eval(`input[data-qty="${id}"]`, e => e.value).catch(() => null);
  await tab2.click('#tbody [data-act=order][data-id="M1003"]'); await page.waitForTimeout(200);
  await openCart(); await page.click('[data-act=inc][data-id="M1001"]'); await page.waitForTimeout(200);
  ok(await qty(page, 'M1003') === '1' && await qty(tab2, 'M1001') === '2', 'แอปกับแท็บเว็บเปิดพร้อมกัน: ตะกร้าไม่ทับกัน');
  await openCart(); await page.focus('input[data-qty="M1001"]'); await page.keyboard.press('Control+A'); await page.keyboard.type('7');
  ms.file = V2; ms.tag = 't5'; ms.mod = '2026-12-10T03:00:00Z';
  await tab2.evaluate(() => window.dispatchEvent(new Event('focus'))); await tab2.waitForFunction(() => document.querySelector('#cartGrid').textContent.includes('ไม่มีในไฟล์ Excel'));
  ok(await qty(page, 'M1001') === '7', 'อีกหน้าต่างได้ราคาใหม่ระหว่างพิมพ์จำนวน: เลขที่พิมพ์ไม่หาย');
  await page.keyboard.press('Tab'); await page.waitForTimeout(200);
  ok(await qty(tab2, 'M1001') === '7', 'พิมพ์เสร็จ: จำนวนไปถึงอีกหน้าต่าง');
  ms.file = V1; ms.tag = 't6'; ms.mod = '2026-12-11T03:00:00Z';
  if (!(await tab2.$('body.cart-open'))) await tab2.click('#cartBtn'); await tab2.click('[data-act=del][data-id="M1003"]'); await tab2.close();
  await recheck(); await page.waitForFunction(() => !document.querySelector('#cartGrid').textContent.includes('ไม่มีในไฟล์ Excel'));
  // เน็ตช้า: หน่วงคำขอจาก service worker ผ่านตัวกลาง
  slow = 9000; let t0 = Date.now();
  await page.goto(BASE, { waitUntil: 'commit' }); await page.waitForFunction(() => window.__wm, null, { timeout: 30000 });
  ok(Date.now() - t0 < 5000, 'เซิร์ฟเวอร์ตอบช้า 9 วินาที: เปิดได้ภายใน 5 วินาที', Date.now() - t0);
  ok(await page.waitForFunction(() => document.querySelector('#count').textContent === 'แสดง 6 จาก 6 รายการ').then(() => true, () => false), 'เน็ตช้า: เห็นราคาที่โหลดไว้');
  // เน็ตช้า + รหัสผ่านหมดอายุ: ต้องไปหน้าใส่รหัสผ่าน ไม่วนเปิดสำเนาในเครื่องซ้ำ
  await ctx.clearCookies(); let navs = 0; const count = f => { if (f === page.mainFrame()) navs++; }; page.on('framenavigated', count);
  slowApi = false; await page.goto(BASE, { waitUntil: 'commit' });
  ok(await page.waitForSelector('input[type=password]', { timeout: 20000 }).then(() => true, () => false) && navs <= 2, 'เน็ตช้าและรหัสผ่านหมดอายุ: ไปหน้าใส่รหัสผ่านครั้งเดียว ไม่วน', navs);
  page.off('framenavigated', count); slow = 0; slowApi = true; await enter(); await status('เชื่อมกับ');

  section('6c. ปล่อยเวอร์ชันใหม่ (PR 9): หน้าเว็บกับ CSS มาคู่กันในเวอร์ชันเซิร์ฟเวอร์');
  const ctx3 = await browser.newContext(), p3 = await ctx3.newPage();   // ไม่ดักคำขอ เพราะ Playwright จะปิดแคชของเบราว์เซอร์
  const pair = () => p3.evaluate(() => document.documentElement.dataset.rel + '/' + getComputedStyle(document.documentElement).getPropertyValue('--rel').trim());
  const reopen = async () => { await p3.goto('about:blank'); await p3.goto(BASE, { waitUntil: 'commit' }); await p3.waitForFunction(() => window.__wm, null, { timeout: 30000 }); };
  rel = 1; await p3.goto(BASE); await p3.fill('input[type=password]', mfPw); await p3.click('button'); await p3.waitForFunction(() => window.__wm);
  await p3.evaluate(() => navigator.serviceWorker.ready); await reopen();
  ok(await pair() === '1/1', 'เวอร์ชัน 1: คู่กัน', await pair());
  rel = 2; await reopen(); ok(await pair() === '2/2', 'เวอร์ชัน 2 ขณะ CSS เก่าค้างในแคช: ได้คู่ใหม่', await pair());
  rel = 3; slow = 4000; await reopen(); const slowPair = await pair(); slow = 0;
  ok(slowPair === '2/2', 'เน็ตช้า: เปิดคู่เดิม', slowPair);
  const saved = () => p3.evaluate(async () => ((await (await caches.match('./')).text()).match(/data-rel="(\d)"/) || [])[1]);
  for (let i = 0; i < 75 && await saved() !== '3'; i++) await p3.waitForTimeout(200);   // เวอร์ชันใหม่โหลดต่อเบื้องหลัง
  await ctx3.setOffline(true); await reopen();
  ok(await pair() === '3/3' && await p3.evaluate(() => !!document.querySelector('meta[name="mw-server"]')), 'ไม่มีเน็ต: เปิดคู่ใหม่จากสำเนา และยังเป็นโหมดเซิร์ฟเวอร์', await pair());
  rel = 0; await ctx3.close();

  section('6d. รหัสสินค้าใน Excel เลื่อน (PR 12): ของในตะกร้ายังเป็นสินค้าเดิม');
  const XLSX = require('../../vendor/xlsx.full.min.js');
  const edit = f => { const wb = XLSX.read(V1), ws = wb.Sheets['1.12.69']; f(ws); return Buffer.from(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' })); };   // แถว 3 = น้ำมันพืช แถว 4 = น้ำตาลทราย
  const cart = () => page.$$eval('#cartGrid input[data-qty]', xs => xs.map(x => { let e = x; while (!e.querySelector('b')) e = e.parentElement; return e.querySelector('b').textContent.trim() + ' x' + x.value; }).sort().join(', '));
  let ver = 0; const push = async file => { ms.file = file; ms.tag = 'p' + ++ver; ms.mod = `2026-12-12T0${ver}:00:00Z`; await recheck();
    await page.waitForFunction(m => JSON.parse(localStorage.getItem('makroWs.v3')).file.mod === Date.parse(m), ms.mod, { timeout: 8000 }); };
  const before = await cart();
  await push(edit(ws => { for (const c of ['B', 'C']) [ws[c + 3], ws[c + 4]] = [ws[c + 4], ws[c + 3]]; }));
  ok(before.includes('น้ำมันพืช') && before.includes('น้ำตาลทราย') && await cart() === before, 'รหัสสองสินค้าสลับกัน: ชื่อและจำนวนในตะกร้าเหมือนเดิม', [before, await cart()]);
  await push(edit(ws => { for (const c of ['B', 'C']) ws[c + 4] = ws[c + 3]; ws.D3 = { t: 's', v: 'น้ำมันรุ่นใหม่' }; ws.B3 = { t: 'n', v: 1999 }; ws.C3 = { t: 'n', v: 2999 }; }));
  const gone = await txt('#cartGrid');
  ok(gone.includes('ไม่มีในไฟล์ Excel') && gone.includes('น้ำมันพืช') && gone.includes('น้ำตาลทราย') && !gone.includes('น้ำมันรุ่นใหม่'), 'สินค้าหายและรหัสไปอยู่กับสินค้าอื่น: เป็นสีเทา ไม่กลายเป็นสินค้าอื่น', gone);
  await push(V1); ok(await cart() === before, 'ไฟล์กลับมาปกติ: ตะกร้ากลับมาครบ', await cart());

  section('6e. รหัสผ่านหมดอายุ: ทำงานเหมือนเดิมหลังแก้การล็อกอิน Microsoft (PR 12)');
  for (const i of [1, 2]){ await ctx.clearCookies(); await page.goto(BASE + (i === 2 ? 'index.html' : ''));
    ok(!!(await page.waitForSelector('input[type=password]', { timeout: 8000 }).catch(() => null)), `หมดอายุครั้งที่ ${i}: ไปหน้าใส่รหัสผ่าน`);
    await enter(); ok(await status('เชื่อมกับ'), `ใส่รหัสครั้งที่ ${i}: ใช้ต่อได้`); }
  ok(await page.evaluate(() => sessionStorage.getItem('makroWs.odTried')) === null, 'ค่า odTried ของการล็อกอิน Microsoft ไม่ถูกตั้งในโหมดเซิร์ฟเวอร์');

  section('7. เปลี่ยนรหัสผ่านเว็บ');
  mfPw = 'ใหม่'; await mf.setOptions(options({ ...ENV, SITE_PASSWORD: mfPw }));
  await recheck();
  ok(await status('รหัสผ่านหมดอายุ') && (await txt('#connectBtn')) === 'ใส่รหัสผ่านอีกครั้ง', 'เครื่องเดิมต้องใส่ใหม่ แต่ไม่เด้งออกเองกลางคัน', await txt('#fileStatus'));
  await page.click('#connectBtn'); await page.waitForSelector('input[type=password]'); await enter();
  ok(await status('เชื่อมกับ'), 'ใส่รหัสใหม่แล้วใช้ต่อได้');
  ok((await page.$$('#cartGrid input[data-qty]')).length === 2, 'ตะกร้ายังอยู่');
  await page.goto(BASE + 'logout'); ok(!!(await page.$('input[type=password]')), '/logout: กลับไปหน้าใส่รหัสผ่าน');
  ok(errors.length === 0, 'ไม่มี JavaScript error', errors);
  await browser.close();

  section('8. ตั้งค่าผิด / เดารหัส');
  ms.tokenOk = false; await mf.setOptions(options());
  const c2 = { headers: { cookie: (await signIn(ENV.SITE_PASSWORD)).headers.get('set-cookie').split(';')[0] } };
  r = await get('api/meta', c2); const e = await r.json();
  ok(r.status === 502 && e.error.includes('AADSTS7000215') && !e.error.includes('Trace'), 'client secret ผิด: บอกสาเหตุ', e);
  await mf.setOptions(options({ ...ENV, SITE_PASSWORD: '' }));
  ok((await signIn('')).status === 502, 'ลืมตั้งรหัสผ่านเว็บ: ไม่มีใครเข้าได้');
  await mf.setOptions(options(ENV, 3)); const codes = []; for (let i = 0; i < 5; i++) codes.push((await signIn('เดา' + i)).status);
  ok(codes.at(-1) === 429, 'เดารหัสรัวๆ ถูกบล็อก', codes);
  ok(ms.calls.every(c => c.method === 'GET' || c.host === 'login.microsoftonline.com'), 'ทุกคำขอไปที่ไฟล์เป็นแบบอ่านอย่างเดียว (GET)');
  await mf.dispose();
  console.log(`\n==== ผ่าน ${pass} / ${pass + fail} ====`); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
