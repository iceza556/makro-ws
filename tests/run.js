// ทดสอบเว็บ makro-ws ในเบราว์เซอร์จริง (Edge) ด้วยไฟล์ Excel สมมติ + MSAL/Graph ปลอม
const { chromium } = require('playwright-core');
const path = require('path');
const http = require('http'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..'), HERE = __dirname, PORT = 8765, BASE = `http://localhost:${PORT}/makro-ws/`;
require('./make-xlsx.js');   // สร้างไฟล์ Excel ทดสอบใหม่ทุกครั้งที่รัน
const V1 = path.join(HERE, 'data', 'prices-v1.xlsx'), V2 = path.join(HERE, 'data', 'prices-v2.xlsx');
const MAIN_LINK = 'https://absolutian.sharepoint.com/:x:/s/3sOffice-DepartmentofFlame/cQpJ1iIjBFqmQJHM4qLNzrqHEgUCOSXKtRG8NDNTrdTb67G28Q';

// ---------- static server (เสิร์ฟที่ /makro-ws/ เหมือน GitHub Pages) ----------
const types = {'.html':'text/html; charset=utf-8', '.js':'text/javascript', '.css':'text/css', '.webmanifest':'application/manifest+json', '.png':'image/png', '.md':'text/plain; charset=utf-8'};
let lagCss = 0;   // หน่วงเฉพาะไฟล์ CSS
let lag = 0;   // หน่วงเซิร์ฟเวอร์ (มิลลิวินาที) จำลองเน็ตช้า
let over = {};   // แทนที่ไฟล์บางตัว จำลองการปล่อยเวอร์ชันใหม่
const server = http.createServer(async (q, r) => {
  if (lagCss && q.url.includes('tailwind.css')) await new Promise(ok => setTimeout(ok, lagCss));
  if (lag) await new Promise(ok => setTimeout(ok, lag));
  let p = decodeURIComponent(q.url.split('?')[0]).replace(/^\/makro-ws/, ''); if (p.endsWith('/')) p += 'index.html';
  const f = path.join(ROOT, p), rel = p.slice(1);
  if (!f.startsWith(ROOT) || !fs.existsSync(f)) { r.writeHead(404); return r.end(); }
  r.writeHead(200, {'content-type': types[path.extname(f)] || 'application/octet-stream', ...(rel in over && rel.endsWith('.css') ? {'cache-control': 'max-age=600'} : {})}); r.end(rel in over ? over[rel] : fs.readFileSync(f));
}).listen(PORT);

// ---------- tiny test harness ----------
let pass = 0, fail = 0; const fails = [];
const ok = (cond, name, extra) => { if (cond) { pass++; console.log('  ✔ ' + name); } else { fail++; fails.push(name); console.log('  ✘ ' + name + (extra !== undefined ? '  →  ' + JSON.stringify(extra) : '')); } };
const section = n => console.log('\n■ ' + n);
const sleep = ms => new Promise(r => setTimeout(r, ms));

(async () => {
  const browser = await chromium.launch({ executablePath: 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', headless: true });

  async function newPage(opts = {}){
    const ctx = await browser.newContext({ viewport: opts.viewport || {width: 1280, height: 900}, isMobile: !!opts.mobile, hasTouch: !!opts.mobile,
      permissions: ['clipboard-read', 'clipboard-write'], serviceWorkers: opts.sw ? 'allow' : 'block', ...(opts.ua ? { userAgent: opts.ua } : {}) });   // service worker ปิดไว้ ยกเว้นข้อทดสอบแอป (ให้ Graph/MSAL ปลอมดักคำขอได้แน่นอน)
    const page = await ctx.newPage();
    page.errors = [];
    page.on('pageerror', e => page.errors.push(String(e)));
    page.on('console', m => { if (m.type() === 'error' && !/fonts\.g|ERR_FAILED|net::|Failed to load resource/.test(m.text())) page.errors.push(m.text()); });
    await ctx.route(/fonts\.(googleapis|gstatic)\.com/, r => r.abort());
    if (opts.stubMsal) await ctx.route('**/vendor/msal-browser.min.js', r => r.fulfill({ contentType: 'text/javascript', body: fs.readFileSync(path.join(HERE, 'msal-stub.js'), 'utf8') }));
    // Graph ปลอม
    ctx.graph = { tag: 'tag1', file: V1, status: [], mod: '2026-12-01T03:00:00Z', calls: [] };
    await ctx.route(/graph\.microsoft\.com/, async r => {
      const u = r.request().url(); ctx.graph.calls.push(u);
      const st = ctx.graph.status.length ? ctx.graph.status.shift() : 200;
      if (st !== 200) return r.fulfill({ status: st, body: '{}' });
      if (u.includes('/content')) return r.fulfill({ status: 200, body: fs.readFileSync(ctx.graph.file) });
      return r.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify({ name: 'ราคา.xlsx', cTag: ctx.graph.tag, size: 1, lastModifiedDateTime: ctx.graph.mod }) });
    });
    page.ctx = ctx;
    // มือถือ: ปุ่มเลือกไฟล์/เข้าสู่ระบบอาจอยู่ในเมนู ต้องเปิดเมนูก่อน (เหมือนคนใช้จริง)
    for (const k of ['click', 'tap']){ const f = page[k].bind(page); page[k] = async (sel, ...a) => { if (sel === '#connectBtn' && !(await visible(page, sel))) await page.$eval('#menuBtn', b => b.click()); return f(sel, ...a); }; }
    return page;
  }
  const go = async (page, url) => { await page.goto('about:blank'); await page.goto(url); await page.waitForLoadState('networkidle'); };
  const txt = (page, sel) => page.$eval(sel, e => e.textContent.trim()).catch(() => null);
  const visible = (page, sel) => page.$eval(sel, e => !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length) && getComputedStyle(e).visibility !== 'hidden').catch(() => false);
  const msalLog = page => page.evaluate(() => JSON.parse(localStorage.getItem('__msalLog') || '[]'));
  const setCfg = (page, c) => page.evaluate(c => { localStorage.setItem('__msalCfg', JSON.stringify(c)); localStorage.removeItem('__msalLog'); }, c);
  const cartNames = (page, sel) => page.$$eval(sel + ' b', bs => bs.map(b => b.textContent.trim()));
  const qtyOf = (page, id) => page.$eval(`input[data-qty="${id}"]`, e => e.value).catch(() => null);

  // =====================================================================
  section('1. เปิดหน้าแบบ #local + โหลดไฟล์ Excel');
  let page = await newPage();
  await page.goto(BASE + '#local');
  await page.waitForLoadState('networkidle');
  ok(!(await page.evaluate(() => location.hash)), 'ลิงก์ #local ถูกล้างออกจากแถบที่อยู่');
  ok((await txt(page, '#connectBtn')).includes('เลือกไฟล์ Excel'), 'โหมด #local: ปุ่มเป็น "เลือกไฟล์ Excel"', await txt(page, '#connectBtn'));
  ok((await txt(page, '#cartEmpty')).includes('ตะกร้ายังว่าง'), 'ตะกร้าว่างตอนเริ่ม');
  await page.setInputFiles('#fileInput', V1);
  await page.waitForFunction(() => /จาก [1-9]/.test(document.querySelector('#count').textContent));
  ok((await txt(page, '#count')) === 'แสดง 6 จาก 6 รายการ', 'ตาราง Makro/GoWholesale มี 6 รายการ', await txt(page, '#count'));
  ok((await txt(page, '#tabON')) === '3', 'แท็บร้านอื่นมี 3 รายการ (ผักชีตลาด + บรรจุภัณฑ์ 2)', await txt(page, '#tabON'));
  ok((await txt(page, '#lastUpdate')).includes('ราคารอบ 1 ธ.ค.'), 'หัวเว็บบอกราคารอบ 1 ธ.ค.', await txt(page, '#lastUpdate'));
  ok(!(await txt(page, '#tbody')).includes('สินค้าเลิกขาย'), 'สินค้าที่มีแค่รอบเก่า ไม่แสดง');

  section('2. ตาราง: ป้ายร้านที่ถูกกว่า, ลูกศร, ตัวกรอง, ค้นหา, หมวด');
  const row = n => page.$eval(`#tbody tr:has(td:text-is("${n}")), #tbody tr`, () => 0).catch(() => 0);
  const rowText = n => page.$$eval('#tbody tr', (rs, n) => (rs.find(r => r.textContent.includes(n)) || {}).textContent || '', n);
  ok((await rowText('น้ำมันพืช')).includes('Makro ถูกกว่า ฿5.00'), 'น้ำมันพืช: Makro ถูกกว่า ฿5.00');
  ok((await rowText('น้ำมันพืช')).includes('▲ +฿2'), 'น้ำมันพืช: ลูกศร ▲ +฿2 เทียบรอบก่อน');
  ok((await rowText('น้ำตาลทราย')).includes('GoWholesale ถูกกว่า ฿3.00') && (await rowText('น้ำตาลทราย')).includes('▼ -฿1'), 'น้ำตาลทราย: GoWholesale ถูกกว่า ฿3.00 และ ▼ -฿1');
  ok((await rowText('ข้าวสาร')).includes('มีเฉพาะ Makro'), 'ข้าวสาร: มีเฉพาะ Makro');
  ok((await rowText('ไข่ไก่')).includes('มีเฉพาะ GoWholesale'), 'ไข่ไก่: มีเฉพาะ GoWholesale');
  ok((await rowText('ซอสหอย')).includes('ราคาเท่ากัน'), 'ซอสหอย: ราคาเท่ากัน');
  ok((await rowText('ข้าวสาร')).includes('ตก ฿30.00/กก.'), 'ข้าวสาร 5 กก.: แสดงราคาต่อ กก. ฿30.00');
  ok((await rowText('พริกแห้ง')).includes('ตรวจขนาด'), 'หมายเหตุจาก Excel แสดงในตาราง');
  await page.click('[data-f=makro]'); ok((await txt(page, '#count')) === 'แสดง 1 จาก 6 รายการ', 'ตัวกรอง Makro ถูกกว่า = 1', await txt(page, '#count'));
  await page.click('[data-f=ws]'); ok((await txt(page, '#count')) === 'แสดง 2 จาก 6 รายการ', 'ตัวกรอง GoWholesale ถูกกว่า = 2', await txt(page, '#count'));
  await page.click('[data-f=all]');
  await page.fill('#smart', 'น้ำ'); ok((await txt(page, '#count')) === 'แสดง 2 จาก 6 รายการ', 'ค้นหาในตาราง "น้ำ" = 2', await txt(page, '#count'));
  await page.fill('#smart', '2004'); ok((await txt(page, '#count')) === 'แสดง 1 จาก 6 รายการ', 'ค้นหาด้วยรหัส 2004 = 1');
  await page.fill('#smart', '');
  await page.click('[data-cat="ของสด"]'); ok((await txt(page, '#count')) === 'แสดง 1 จาก 6 รายการ', 'กดหมวด ของสด = 1', await txt(page, '#count'));
  await page.click('[data-cat="all"]');

  section('3. กราฟราคา (เอาเมาส์ชี้ช่องราคา)');
  await page.hover('#tbody td[data-chart="M1001"]');
  await sleep(150);
  const tip = await page.evaluate(() => { const t = [...document.querySelectorAll('body > div.fixed')].find(d => d.querySelector('svg') || d.textContent.includes('รอบ')); return t && !t.classList.contains('hidden') ? t.textContent : null; });
  ok(tip && tip.includes('น้ำมันพืช') && tip.includes('2 รอบ'), 'กราฟขึ้นเมื่อชี้ช่องราคา (2 รอบ)', tip);

  section('4. แท็บร้านอื่น');
  await page.click('[data-tab=other]');
  ok(await visible(page, '#oCount'), 'แท็บร้านอื่นเปิดได้');
  ok((await txt(page, '#oCount')) === 'แสดง 3 จาก 3 รายการ', 'ร้านอื่นแสดง 3 รายการ', await txt(page, '#oCount'));
  ok((await txt(page, '#oBody')).includes('109-149 บาท') && (await txt(page, '#oBody')).includes('ตลาด'), 'ร้านอื่น: ช่วงราคา 109-149 และร้าน "ตลาด"');
  await page.click('[data-tab=mw]');

  section('5. ค้นหาด่วน + เพิ่มลงตะกร้า');
  await page.fill('#smart', '1002');
  ok((await txt(page, '#smartList')).includes('น้ำตาลทราย'), 'ค้นหาด่วนเจอ น้ำตาลทราย');
  await page.press('#smart', 'Enter');
  ok((await cartNames(page, '#cartWs')).some(n => n.includes('น้ำตาลทราย')), 'Enter เพิ่มลงตะกร้า GoWholesale (ร้านที่ถูกกว่า)');
  ok((await page.inputValue('#smart')) === '', 'ช่องค้นหาถูกล้างหลังเพิ่ม');
  await page.fill('#smart', 'น้ำ'); await page.press('#smart', 'ArrowDown');
  const activeIdx = await page.$$eval('#smartList [data-pick]', ds => ds.findIndex(d => d.classList.contains('bg-slate-100')));
  ok(activeIdx === 1, 'ลูกศรลงเลื่อนรายการที่เลือก', activeIdx);
  await page.press('#smart', 'Escape'); ok(!(await visible(page, '#smartList')), 'Esc ปิดรายการค้นหา');
  await page.fill('#smart', '');
  await page.click('#tbody [data-act=order][data-id="M1001"]');
  ok((await cartNames(page, '#cartMakro')).some(n => n.includes('น้ำมันพืช')), 'ปุ่ม + สั่งซื้อ เพิ่ม น้ำมันพืช ลงตะกร้า Makro');
  ok((await txt(page, '#grand')) === '฿77', 'ยอดรวม ฿77 (50 + 27)', await txt(page, '#grand'));
  ok((await txt(page, '#saved')) === '฿8', 'ประหยัด ฿8 (5 + 3)', await txt(page, '#saved'));

  section('6. ปุ่ม + / − และช่องจำนวน (หยุดที่ 1)');
  await page.click('[data-act=inc][data-id="M1001"]');
  ok((await qtyOf(page, 'M1001')) === '2', '+ เพิ่มเป็น 2');
  ok((await txt(page, '#grand')) === '฿127', 'ยอดรวมเป็น ฿127', await txt(page, '#grand'));
  ok(!(await page.$eval('[data-act=dec][data-id="M1001"]', b => b.disabled)), 'จำนวน 2: ปุ่ม − กดได้');
  await page.click('[data-act=dec][data-id="M1001"]');
  ok((await qtyOf(page, 'M1001')) === '1', '− ลดเป็น 1');
  ok(await page.$eval('[data-act=dec][data-id="M1001"]', b => b.disabled), 'จำนวน 1: ปุ่ม − กดไม่ได้ (disabled)');
  ok((await page.$eval('[data-act=dec][data-id="M1001"]', b => getComputedStyle(b).opacity)) === '0.4', 'ปุ่ม − ที่กดไม่ได้เป็นสีจาง (CSS ใหม่ทำงาน)');
  await page.$eval('[data-act=dec][data-id="M1001"]', b => b.click());
  ok((await qtyOf(page, 'M1001')) === '1', 'กด − ตอนเป็น 1: สินค้าไม่หาย ยังเป็น 1');
  for (const v of ['0', '-3', '']){
    await page.fill('input[data-qty="M1001"]', v); await page.press('input[data-qty="M1001"]', 'Tab');
    ok((await qtyOf(page, 'M1001')) === '1', `พิมพ์ "${v}" ในช่องจำนวน: เด้งกลับเป็น 1 ไม่ลบสินค้า`, await qtyOf(page, 'M1001'));
  }
  await page.fill('input[data-qty="M1001"]', '0.5'); await page.press('input[data-qty="M1001"]', 'Tab');
  ok((await qtyOf(page, 'M1001')) === '0.5', 'พิมพ์ 0.5 ได้ (ทศนิยม)');
  ok((await txt(page, '#totMakro')) === '฿25', 'ยอด Makro 0.5 × 50 = ฿25', await txt(page, '#totMakro'));
  await page.fill('input[data-qty="M1001"]', '1'); await page.press('input[data-qty="M1001"]', 'Tab');

  section('7. สลับร้าน, ราคาน่าสงสัย, ร้านอื่น, ช่วงราคา');
  await page.click('[data-act=swap][data-id="M1002"]');
  ok((await cartNames(page, '#cartMakro')).some(n => n.includes('น้ำตาลทราย')), 'สลับร้าน: น้ำตาลทราย ย้ายไป Makro');
  ok((await txt(page, '#extraTxt')).includes('จ่ายเพิ่ม ฿3'), 'แสดง "จ่ายเพิ่ม ฿3"', await txt(page, '#extraTxt'));
  ok((await txt(page, '#cartMakro')).includes('แพงกว่า GoWholesale ฿3'), 'รายการบอกว่าแพงกว่า GoWholesale ฿3');
  await page.click('[data-act=swap][data-id="M1002"]');
  await page.click('#tbody [data-act=order][data-id="M1006"]');
  ok((await txt(page, '#suspectTxt')).includes('ไม่นับ 1 รายการ'), 'ราคาต่างกันเกินครึ่ง: ไม่นับในยอดประหยัด', await txt(page, '#suspectTxt'));
  ok((await txt(page, '#cartWs')).includes('ตรวจสอบราคา'), 'ป้าย "ตรวจสอบราคา" ขึ้น');
  await page.click('#tbody [data-act=order][data-id="M1005"]');
  ok((await cartNames(page, '#cartMakro')).some(n => n.includes('ซอสหอย')), 'ราคาเท่ากัน: ลงตะกร้า Makro');
  await page.click('[data-tab=other]');
  await page.click('#oBody tr:has-text("ผักชีตลาด") [data-act=order]');
  await page.click('#oBody tr:has-text("แก้ว 16oz") [data-act=order]');
  await page.click('[data-tab=mw]');
  ok(await visible(page, '#sideO'), 'ตะกร้าร้านอื่นแสดง');
  ok((await txt(page, '#totOther')) === '฿234', 'ร้านอื่น 85 + 149 (ใช้ค่าสูงสุดของช่วง) = ฿234', await txt(page, '#totOther'));

  section('8. คัดลอกข้อความ LINE + ยกเลิก');
  await page.click('[data-act=copyLine]');
  await sleep(300);
  const clip = await page.evaluate(() => navigator.clipboard.readText());
  ok(clip.startsWith('สาขา หัวลำโพง | '), 'ข้อความขึ้นต้นด้วยสาขาและวันที่', clip.split('\n')[0]);
  ok(clip.includes('[ Makro ]') && clip.includes('[ GoWholesale ]') && clip.includes('[ ตลาด ]') && clip.includes('[ ร้านอื่น ]'), 'ข้อความแยกหัวข้อตามร้าน');
  ok(clip.includes('- น้ำมันพืช 1 ล.  x1  ฿50') && clip.includes('- ผักชีตลาด  1 กก.  ฿85'), 'บรรทัดสินค้า: ชื่อ ขนาด จำนวน ราคา', clip);
  ok(/แก้ว 16oz.*~฿149/.test(clip) && clip.includes('รวมทั้งหมด ประมาณ'), 'ช่วงราคา: มี ~ และยอดรวม "ประมาณ"');
  ok(/- น้ำตาลทราย 1 กก\.  1 กก\.|น้ำตาลทราย/.test(clip), 'มีน้ำตาลทราย');
  ok((await txt(page, '#cartEmpty')).includes('ตะกร้ายังว่าง') && await visible(page, '#cartEmpty'), 'คัดลอกแล้วล้างตะกร้า');
  ok(await visible(page, '#undoBar'), 'แถบ "ยกเลิก" ขึ้น');
  await page.click('[data-act=undoClear]');
  ok((await page.$$('#cartGrid input[data-qty]')).length === 6, 'กดยกเลิก: สินค้า 6 รายการกลับมา', (await page.$$('#cartGrid input[data-qty]')).length);

  section('9. ล้างตะกร้า + ยกเลิก, ลบ, สาขา');
  await page.click('[data-act=clearCart]');
  ok(await visible(page, '#cartEmpty'), 'ล้างตะกร้าแล้วว่าง');
  await page.click('[data-act=undoClear]');
  ok((await page.$$('#cartGrid input[data-qty]')).length === 6, 'ยกเลิกล้างตะกร้า: กลับมา 6 รายการ');
  await page.click('[data-act=del][data-id="M1005"]');
  ok(!(await cartNames(page, '#cartMakro')).some(n => n.includes('ซอสหอย')), 'ลบ ซอสหอย ออกจากตะกร้า');
  await page.selectOption('#branch', 'สาขา ตลิ่งชัน');
  ok(await visible(page, '#cartEmpty'), 'เปลี่ยนสาขา: ตะกร้าแยกกัน (ว่าง)');
  await page.click('#tbody [data-act=order][data-id="G2004"]');
  await page.selectOption('#branch', 'สาขา หัวลำโพง');
  ok((await page.$$('#cartGrid input[data-qty]')).length === 5, 'กลับสาขาเดิม: ตะกร้าเดิมยังอยู่ 5 รายการ');

  section('10. ประวัติราคา');
  ok((await txt(page, '#histCount')) === '(เปลี่ยนราคา 2 ครั้ง)', 'ประวัติ: เปลี่ยนราคา 2 ครั้ง', await txt(page, '#histCount'));
  await page.click('[data-act=goHist]');
  ok(await visible(page, '#histBody'), 'กด "ดูประวัติราคา" เปิดประวัติ');
  const hist = await txt(page, '#histBody');
  ok(hist.includes('น้ำมันพืช') && hist.includes('▲ แพงขึ้น 2 บาท') && hist.includes('น้ำตาลทราย') && hist.includes('▼ ถูกลง 1 บาท'), 'ประวัติแสดงขึ้น/ลงถูกต้อง');
  ok(hist.includes('24 พ.ย.') && hist.includes('1 ธ.ค.'), 'ช่วงวันที่รอบ 24 พ.ย. – 1 ธ.ค.', hist.slice(0, 80));

  section('11. โหลดหน้าใหม่: ข้อมูลและตะกร้ายังอยู่');
  await page.reload(); await page.waitForLoadState('networkidle');
  await page.waitForFunction(() => document.querySelectorAll('#cartGrid input[data-qty]').length > 0);
  ok((await page.$$('#cartGrid input[data-qty]')).length === 5, 'ตะกร้า 5 รายการยังอยู่หลังโหลดใหม่');
  ok((await txt(page, '#count')) === 'แสดง 6 จาก 6 รายการ', 'ข้อมูล Excel ยังอยู่ (จาก IndexedDB)');
  ok(!(await txt(page, '#cartGrid')).includes('ไม่มีในไฟล์ Excel'), 'ไม่มีรายการสีเทาหลังโหลดใหม่');

  section('12. ไฟล์ใหม่ที่ไม่มีสินค้าบางตัว → สีเทา แล้วกลับมาเอง');
  await page.setInputFiles('#fileInput', V2);
  await page.waitForFunction(() => document.querySelector('#cartGrid').textContent.includes('ไม่มีในไฟล์ Excel'));
  ok(true, 'น้ำตาลทราย กลายเป็นสีเทา "ไม่มีในไฟล์ Excel"');
  ok((await txt(page, '#toast')).includes('น้ำตาลทราย'), 'ข้อความเด้งบอกชื่อสินค้าที่หาย', await txt(page, '#toast'));
  ok((await txt(page, '#grand')) === '฿291', 'ยอดรวมไม่นับรายการสีเทา (50 + 7 + 85 + 149 = ฿291)', await txt(page, '#grand'));
  const clip2 = await (async () => { await page.click('[data-act=copyLine]'); await sleep(300); return page.evaluate(() => navigator.clipboard.readText()); })();
  ok(!clip2.includes('น้ำตาลทราย'), 'คัดลอก: ไม่ส่งรายการสีเทา');
  ok((await txt(page, '#cartGrid')).includes('น้ำตาลทราย'), 'หลังคัดลอก: รายการสีเทายังเก็บไว้');
  await page.click('[data-act=undoClear]');
  await page.setInputFiles('#fileInput', V1);
  await page.waitForFunction(() => !document.querySelector('#cartGrid').textContent.includes('ไม่มีในไฟล์ Excel'));
  ok((await cartNames(page, '#cartWs')).some(n => n.includes('น้ำตาลทราย')), 'เลือกไฟล์ที่ถูกกลับมา: น้ำตาลทรายกลับมาใช้ได้');
  await page.setInputFiles('#fileInput', V2);
  await page.waitForFunction(() => document.querySelector('[data-act=delMissing]'));
  await page.click('[data-act=delMissing]');
  ok(!(await txt(page, '#cartGrid')).includes('น้ำตาลทราย'), 'ปุ่มลบรายการสีเทาใช้ได้');
  ok(page.errors.length === 0, 'ไม่มี JavaScript error ตลอดการทดสอบส่วนนี้', page.errors);
  await page.ctx.close();

  // =====================================================================
  section('13. มือถือ (390×844)');
  page = await newPage({ viewport: {width: 390, height: 844}, mobile: true });
  await page.goto(BASE + '#local'); await page.waitForLoadState('networkidle');
  await page.setInputFiles('#fileInput', V1);
  await page.waitForFunction(() => document.querySelector('#mobileProducts article'));
  ok(await visible(page, '#mobileProducts'), 'มือถือ: แสดงการ์ดสินค้า');
  ok(!(await visible(page, '#tbody')), 'มือถือ: ซ่อนตาราง');
  await page.tap('#mobileProducts article:has-text("น้ำมันพืช") [data-act=order]');
  ok((await page.$eval('#sumBar', e => getComputedStyle(e).position)) === 'fixed', 'มือถือ: แถบยอดรวมติดด้านล่างจอ');
  const sb = await page.$eval('#sumBar', e => e.getBoundingClientRect().bottom);
  ok(sb <= 844 && sb > 800, 'มือถือ: แถบยอดรวมอยู่ล่างสุดของจอ', sb);
  // แถบยอดรวมต้องไม่บังส่วนท้ายหน้า แม้มีข้อความ "จ่ายเพิ่ม" และ "ไม่นับ" พร้อมกันบนจอแคบ
  const clear = () => page.evaluate(async () => { window.scrollTo(0, 1e7); await new Promise(r => setTimeout(r, 100));
    const bar = document.querySelector('#sumBar').getBoundingClientRect(), up = document.querySelector('#toTop').getBoundingClientRect(), last = document.querySelector('#histSec').getBoundingClientRect();
    return { h: Math.round(bar.height), gap: Math.round(bar.top - last.bottom), up: Math.round(bar.top - up.bottom), wide: document.documentElement.scrollWidth - innerWidth }; });
  let cl = await clear(); ok(cl.gap >= 0 && cl.up >= 0, 'มือถือ: เว้นที่ท้ายหน้าไม่ให้แถบบังรายการ', cl);
  await page.tap('#cartGrid [data-act=swap]'); await page.tap('#mobileProducts article:has-text("พริกแห้ง") [data-act=order]');
  ok(await visible(page, '#extraTxt') && await visible(page, '#suspectTxt'), 'มือถือ: แถบยอดรวมแสดงทั้ง "จ่ายเพิ่ม" และ "ไม่นับ"');
  for (const w of [320, 360, 390, 430]) { await page.setViewportSize({ width: w, height: 844 }); await page.waitForTimeout(100); cl = await clear();
    ok(cl.gap >= 0 && cl.up >= 0 && cl.h <= (w < 360 ? 160 : 120), `มือถือกว้าง ${w}px: แถบยอดรวมที่มีข้อความครบไม่สูงเกินและไม่บังท้ายหน้า`, cl); }
  await page.setViewportSize({ width: 390, height: 844 });
  await page.tap('#cartGrid .p-3:has-text("พริกแห้ง") [data-act=del]'); await page.tap('#cartGrid [data-act=swap]');
  ok(!(await visible(page, '#sideW')), 'มือถือ: ตะกร้าที่ว่าง (GoWholesale) ถูกซ่อน');
  const ov = await page.evaluate(() => document.documentElement.scrollWidth > innerWidth + 1);
  ok(!ov, 'มือถือ: หน้าไม่ล้นแนวนอน');
  await page.tap('#mobileProducts article:has-text("น้ำมันพืช") [data-chart]');
  ok(await page.evaluate(() => [...document.querySelectorAll('body > div.fixed')].some(d => d.querySelector('svg') && !d.classList.contains('hidden'))), 'มือถือ: แตะช่องราคาเปิดกราฟ');
  ok(page.errors.length === 0, 'มือถือ: ไม่มี JavaScript error', page.errors);
  await page.ctx.close();

  // =====================================================================
  section('14. ลิงก์พิเศษ #f= / #c= / #t= (MSAL ปลอม)');
  page = await newPage({ stubMsal: true });
  await page.goto(BASE); await setCfg(page, { accounts: [] });
  await go(page, BASE + '#f=' + encodeURIComponent('https://evil.sharepoint.com/:x:/s/x/abc') + '&c=bad-client&t=bad-tenant');
  ok((await txt(page, '#toast')).includes('ไม่ใช่ไฟล์ใน SharePoint ของบริษัท'), 'ลิงก์ไฟล์นอกบริษัท: ขึ้นข้อความเตือน', await txt(page, '#toast'));
  ok(!(await visible(page, '#odCustom')), 'ลิงก์ไฟล์นอกบริษัท: ไม่ใช้ (ไม่มีป้ายลิงก์พิเศษ)');
  let L = await msalLog(page);
  ok(L.find(x => x[0] === 'ctor' && x[1] === '94f22076-1c9e-4535-bcd2-70d3ac99e23a' && x[2].endsWith('b90fa294-8084-4d8c-852e-e80493693487')), 'c= / t= ในลิงก์ไม่มีผล: ใช้ client ID / tenant ในโค้ด', L);
  ok(!(await page.evaluate(() => location.hash)), 'ลิงก์ถูกล้างออกจากแถบที่อยู่');
  for (const [name, link] of [['ชื่อเว็บหลอก absolutian.sharepoint.com.evil.com', 'https://absolutian.sharepoint.com.evil.com/x'], ['http:// (ไม่ใช่ https)', 'http://absolutian.sharepoint.com/x'], ['javascript:', 'javascript:alert(1)']]){
    await go(page, BASE + '#f=' + encodeURIComponent(link));
    ok(!(await visible(page, '#odCustom')) && (await txt(page, '#toast')).includes('ไม่ใช่ไฟล์'), 'ไม่ยอมรับ ' + name);
  }
  await setCfg(page, { accounts: [{ username: 'test' }] });
  const COMPANY = 'https://absolutian.sharepoint.com/:x:/s/Other/abcdef';
  await go(page, BASE + '#f=' + encodeURIComponent(COMPANY));
  await page.waitForFunction(() => document.querySelector('#fileStatus').textContent.includes('OneDrive'));
  ok(await visible(page, '#odCustom'), 'ลิงก์ไฟล์บริษัท: ขึ้นป้าย "ใช้ไฟล์ Excel จากลิงก์พิเศษ"');
  ok((await page.$eval('#odCustom', e => e.title)) === COMPANY, 'ชี้ที่ป้ายเห็นลิงก์ไฟล์');
  const shareOf = u => { const m = u.match(/shares\/u!([^/]+)\//); return m && Buffer.from(m[1].replace(/_/g, '/').replace(/-/g, '+'), 'base64').toString(); };
  ok(page.ctx.graph.calls.some(u => shareOf(u) === COMPANY), 'โหลดไฟล์จากลิงก์พิเศษจริง', page.ctx.graph.calls.map(shareOf));
  page.ctx.graph.calls = [];
  await Promise.all([page.waitForNavigation(), page.click('[data-act=odReset]')]);
  await page.waitForLoadState('networkidle');
  ok(!(await visible(page, '#odCustom')), 'กด "กลับไปใช้ไฟล์หลัก": ป้ายหายไป');
  ok(page.ctx.graph.calls.some(u => shareOf(u) === MAIN_LINK), 'กลับไปโหลดไฟล์หลัก', page.ctx.graph.calls.map(shareOf));
  await page.evaluate(() => localStorage.setItem('makroWs.od', JSON.stringify({f: 'https://evil.sharepoint.com/x', c: 'old', t: 'old'})));
  await setCfg(page, { accounts: [] });
  await page.reload(); await page.waitForLoadState('networkidle');
  ok((await page.evaluate(() => localStorage.getItem('makroWs.od'))) === '{}', 'เครื่องที่จำค่าเก่า (c/t/ไฟล์นอกบริษัท): ล้างทิ้งเอง', await page.evaluate(() => localStorage.getItem('makroWs.od')));
  L = await msalLog(page); ok(L.some(x => x[0] === 'ctor' && x[1] === '94f22076-1c9e-4535-bcd2-70d3ac99e23a'), 'หลังล้าง: ใช้ client ID ในโค้ด');
  await page.evaluate(() => { location.hash = '#local'; });
  await page.waitForLoadState('networkidle'); await sleep(500);
  ok(/ไฟล์ Excel/.test(await txt(page, '#connectBtn')) && !(await txt(page, '#connectBtn')).includes('Microsoft'), 'วาง #local ในแท็บที่เปิดอยู่: โหลดใหม่เป็นโหมดเลือกไฟล์เอง', await txt(page, '#connectBtn'));
  await go(page, BASE + '#f=');
  ok((await txt(page, '#connectBtn')).includes('Microsoft'), 'เปิด #f= (ว่าง): กลับมาใช้โหมด Microsoft', await txt(page, '#connectBtn'));
  ok(page.errors.length === 0, 'ไม่มี JavaScript error', page.errors);
  await page.ctx.close();

  // =====================================================================
  section('15. OneDrive: ล็อกอินอยู่แล้ว โหลดไฟล์, อัปเดต, กันพิมพ์ทับ');
  page = await newPage({ stubMsal: true });
  await page.goto(BASE); await setCfg(page, { accounts: [{ username: 'test' }] });
  await page.reload(); await page.waitForLoadState('networkidle');
  await page.waitForFunction(() => document.querySelector('#fileStatus').textContent.includes('OneDrive'));
  ok((await txt(page, '#fileStatus')).includes('เชื่อมกับ ราคา.xlsx บน OneDrive'), 'โหลดไฟล์จาก OneDrive สำเร็จ', await txt(page, '#fileStatus'));
  ok((await txt(page, '#connectBtn')).includes('โหลดจาก OneDrive'), 'ปุ่มเป็น "โหลดจาก OneDrive"');
  ok((await txt(page, '#count')) === 'แสดง 6 จาก 6 รายการ', 'ข้อมูลจาก OneDrive ครบ 6 รายการ');
  await page.click('#tbody [data-act=order][data-id="M1002"]');
  page.ctx.graph.tag = 'tag2'; page.ctx.graph.file = V2; page.ctx.graph.mod = '2026-12-02T03:00:00Z';
  await page.focus('input[data-qty="M1002"]');
  await page.evaluate(() => window.dispatchEvent(new Event('focus')));
  await sleep(500);
  ok(!(await txt(page, '#cartGrid')).includes('ไม่มีในไฟล์ Excel'), 'กำลังพิมพ์จำนวน: ไม่โหลดไฟล์ใหม่ทับ');
  ok((await page.evaluate(() => document.activeElement && document.activeElement.dataset.qty)) === 'M1002', 'ช่องที่กำลังพิมพ์ยังมีเคอร์เซอร์อยู่');
  await page.click('h1');
  await page.evaluate(() => window.dispatchEvent(new Event('focus')));
  await page.waitForFunction(() => document.querySelector('#cartGrid').textContent.includes('ไม่มีในไฟล์ Excel'), null, {timeout: 4000}).catch(() => {});
  ok((await txt(page, '#cartGrid')).includes('ไม่มีในไฟล์ Excel'), 'เลิกพิมพ์แล้ว: รอบถัดไปโหลดไฟล์ใหม่');
  page.ctx.graph.calls = [];
  await page.evaluate(() => window.dispatchEvent(new Event('focus'))); await sleep(400);
  ok(!page.ctx.graph.calls.some(u => u.includes('/content')), 'ไฟล์ไม่เปลี่ยน: ไม่ดาวน์โหลดซ้ำ', page.ctx.graph.calls);

  section('16. OneDrive: เน็ตหลุด / 401 / 403');
  await setCfg(page, { accounts: [{ username: 'test' }], silent: 'net' });
  await page.evaluate(() => window.dispatchEvent(new Event('focus'))); await sleep(400);
  L = await msalLog(page);
  ok((await txt(page, '#fileStatus')).includes('ต่อ OneDrive ไม่ได้') && (await txt(page, '#fileStatus')).includes('แสดงราคาล่าสุดที่โหลดไว้'), 'เน็ตหลุด: บอกเป็นภาษาไทยในป้ายสถานะ', await txt(page, '#fileStatus'));
  ok(!L.some(x => x[0] === 'acquireTokenRedirect'), 'เน็ตหลุด: ไม่พาไปหน้าล็อกอิน', L);
  ok(page.url().startsWith(BASE), 'ยังอยู่หน้าเดิม');
  await setCfg(page, { accounts: [{ username: 'test' }] });
  page.ctx.graph.status = [401];
  await page.evaluate(() => window.dispatchEvent(new Event('focus'))); await sleep(500);
  L = await msalLog(page);
  ok(L.some(x => x[0] === 'silent' && x[2] === true), '401: ขอ token ใหม่ (forceRefresh)', L);
  ok((await txt(page, '#fileStatus')).includes('เชื่อมกับ'), '401 แล้วลองใหม่สำเร็จ', await txt(page, '#fileStatus'));
  page.ctx.graph.status = [403];
  await page.evaluate(() => window.dispatchEvent(new Event('focus'))); await sleep(400);
  ok((await txt(page, '#fileStatus')).includes('ไม่มีสิทธิ์เปิดไฟล์'), '403: บอกว่าไม่มีสิทธิ์', await txt(page, '#fileStatus'));
  ok(await visible(page, '#pickBtn'), '403: มีปุ่มเลือกไฟล์ Excel เองให้กด');
  await page.setInputFiles('#fileInput', V1); await sleep(300);
  ok((await txt(page, '#fileStatus')).includes('โหลด prices-v1.xlsx แล้ว'), '403: เลือกไฟล์เองแล้วใช้ไฟล์นั้น', await txt(page, '#fileStatus'));
  page.ctx.graph.calls = [];
  await page.evaluate(() => { window.dispatchEvent(new Event('focus')); document.dispatchEvent(new Event('visibilitychange')); }); await sleep(400);
  ok(page.ctx.graph.calls.length === 0, 'เลือกไฟล์เองอยู่: ไม่เช็ก OneDrive อัตโนมัติทับ', page.ctx.graph.calls);
  page.ctx.graph.status = [403];
  await page.click('#connectBtn'); await sleep(400);
  ok((await txt(page, '#toast')).includes('ใช้ไฟล์ที่เลือกเองต่อ'), 'กดโหลดจาก OneDrive แต่ยังไม่มีสิทธิ์: บอกว่าใช้ไฟล์ที่เลือกเองต่อ', await txt(page, '#toast'));
  await page.click('#connectBtn'); await sleep(500);
  ok((await txt(page, '#fileStatus')).includes('บน OneDrive'), 'ได้สิทธิ์แล้วกดโหลดจาก OneDrive: กลับมาใช้ OneDrive', await txt(page, '#fileStatus'));
  ok(!(await visible(page, '#pickBtn')), 'กลับมาใช้ OneDrive: ซ่อนปุ่มเลือกไฟล์อีกครั้ง');
  page.ctx.graph.status = [401, 401];
  await page.evaluate(() => window.dispatchEvent(new Event('focus'))); await sleep(400);
  ok((await txt(page, '#fileStatus')).includes('การเข้าสู่ระบบหมดอายุ'), '401 สองครั้ง: บอกว่าการเข้าสู่ระบบหมดอายุ', await txt(page, '#fileStatus'));

  section('16b. OneDrive: ไฟล์ใน OneDrive เสีย ไม่ดาวน์โหลดซ้ำ');
  await setCfg(page, { accounts: [{ username: 'test' }] });
  const BAD = path.join(path.dirname(V1), 'bad.xlsx'); fs.writeFileSync(BAD, 'not an excel file');
  const nBefore = await txt(page, '#count');
  page.ctx.graph.tag = 'broken'; page.ctx.graph.file = BAD; page.ctx.graph.mod = '2026-12-07T03:00:00Z'; page.ctx.graph.calls = [];
  for (let i = 0; i < 3; i++){ await page.evaluate(() => window.dispatchEvent(new Event('focus'))); await sleep(400); }
  const dls = () => page.ctx.graph.calls.filter(u => u.endsWith('/content')).length;
  ok(dls() === 1, 'ไฟล์เสีย: เช็ก 3 รอบ ดาวน์โหลดแค่ครั้งเดียว', dls());
  ok((await txt(page, '#fileStatus')).includes('อ่านไฟล์ Excel จาก OneDrive ไม่ได้') && (await page.$eval('#fileStatus', e => e.className)).includes('red'), 'ไฟล์เสีย: ป้ายสถานะสีแดงค้างไว้ บอกว่ายังใช้ราคาเดิม', await txt(page, '#fileStatus'));
  ok((await txt(page, '#count')) === nBefore, 'ไฟล์เสีย: ตารางยังแสดงราคาเดิม', await txt(page, '#count'));
  ok(await visible(page, '#pickBtn'), 'ไฟล์เสีย: มีปุ่มเลือกไฟล์ Excel เอง');
  await page.click('#connectBtn'); await sleep(400);
  ok(dls() === 2, 'ไฟล์เสีย: กด "โหลดจาก OneDrive" เอง ดาวน์โหลดใหม่ได้', dls());
  page.ctx.graph.tag = 'fixed'; page.ctx.graph.file = V1; page.ctx.graph.mod = '2026-12-08T03:00:00Z';
  await page.evaluate(() => window.dispatchEvent(new Event('focus'))); await sleep(500);
  ok((await txt(page, '#fileStatus')).includes('บน OneDrive') && (await txt(page, '#count')) === 'แสดง 6 จาก 6 รายการ', 'แก้ไฟล์แล้ว: เช็กอัตโนมัติโหลดไฟล์ใหม่เอง', [await txt(page, '#fileStatus'), await txt(page, '#count')]);

  section('17. OneDrive: การเข้าสู่ระบบหมดอายุระหว่างใช้งาน');
  await setCfg(page, { accounts: [{ username: 'test' }], silent: 'ire' });
  await page.evaluate(() => window.dispatchEvent(new Event('focus'))); await sleep(400);
  L = await msalLog(page);
  ok(!L.some(x => x[0] === 'acquireTokenRedirect'), 'เช็กอัตโนมัติ: ไม่พาไปหน้าล็อกอินเอง', L);
  ok((await txt(page, '#fileStatus')).includes('การเข้าสู่ระบบหมดอายุ'), 'ป้ายสถานะ: การเข้าสู่ระบบหมดอายุ', await txt(page, '#fileStatus'));
  ok((await txt(page, '#connectBtn')).includes('เข้าสู่ระบบ Microsoft อีกครั้ง'), 'ปุ่มเปลี่ยนเป็น "เข้าสู่ระบบ Microsoft อีกครั้ง"', await txt(page, '#connectBtn'));
  const n1 = (await msalLog(page)).filter(x => x[0] === 'silent').length;
  await page.evaluate(() => { window.dispatchEvent(new Event('focus')); document.dispatchEvent(new Event('visibilitychange')); }); await sleep(400);
  ok((await msalLog(page)).filter(x => x[0] === 'silent').length === n1, 'หมดอายุแล้ว: ไม่ลองต่ออายุซ้ำเอง');
  await page.click('#connectBtn'); await sleep(300);
  ok((await msalLog(page)).some(x => x[0] === 'acquireTokenRedirect'), 'กดปุ่มเอง: พาไปหน้าล็อกอิน');
  const redirected = async () => (await msalLog(page)).some(x => x[0] === 'acquireTokenRedirect');
  const reopenExpired = async c => { await setCfg(page, { accounts: [{ username: 'test' }], silent: 'ire', ...c }); await page.reload(); await page.waitForLoadState('networkidle'); await sleep(300); };
  await page.evaluate(() => sessionStorage.clear());   // เหมือนเปิดแท็บใหม่
  await reopenExpired();
  ok(await redirected(), 'เปิดหน้าใหม่ตอนหมดอายุ: พาไปหน้าล็อกอิน');
  await reopenExpired({ redirectThrows: true });
  ok(!(await redirected()), 'กดยกเลิกที่หน้า Microsoft: กลับมาแล้วไม่ถูกพาไปซ้ำ');
  ok((await txt(page, '#count')).startsWith('แสดง ') && !(await txt(page, '#count')).includes('จาก 0'), 'กดยกเลิก: ยังเห็นราคาที่โหลดไว้', await txt(page, '#count'));
  ok((await txt(page, '#connectBtn')).includes('เข้าสู่ระบบ Microsoft อีกครั้ง') && await visible(page, '#pickBtn'), 'กดยกเลิก: มีปุ่มเข้าสู่ระบบอีกครั้ง และปุ่มเลือกไฟล์เอง');
  await reopenExpired();
  ok(!(await redirected()), 'กดย้อนกลับจากหน้า Microsoft: ไม่ถูกพาไปซ้ำ');
  await page.click('#connectBtn'); await sleep(300);
  ok(await redirected(), 'หลังยกเลิก: กดปุ่มเองแล้วไปหน้าล็อกอินได้');
  await setCfg(page, { accounts: [{ username: 'test' }] }); await page.reload(); await page.waitForLoadState('networkidle'); await sleep(300);
  ok((await txt(page, '#fileStatus')).includes('เชื่อมกับ'), 'ล็อกอินสำเร็จ: เชื่อมกับ OneDrive ตามปกติ', await txt(page, '#fileStatus'));
  await reopenExpired();
  ok(await redirected(), 'หมดอายุครั้งต่อไป: พาไปหน้าล็อกอินให้เหมือนเดิม');
  ok(page.errors.length === 0, 'ไม่มี JavaScript error', page.errors);
  await page.ctx.close();

  section('18. OneDrive: กลับจากหน้า Microsoft แบบไม่สำเร็จ / MSAL พัง');
  page = await newPage({ stubMsal: true });
  await page.goto(BASE); await setCfg(page, { accounts: [], redirectThrows: true });
  await page.reload(); await page.waitForLoadState('networkidle');
  ok((await txt(page, '#toast')).includes('เข้าสู่ระบบ Microsoft ไม่สำเร็จ'), 'กดยกเลิกล็อกอิน: ข้อความเด้งบอก', await txt(page, '#toast'));
  ok((await txt(page, '#connectBtn')).includes('เข้าสู่ระบบ Microsoft'), 'กดยกเลิก: ปุ่มเข้าสู่ระบบ Microsoft ยังอยู่', await txt(page, '#connectBtn'));
  ok(await visible(page, '#pickBtn'), 'กดยกเลิก: ปุ่มเลือกไฟล์ Excel เองก็มีให้');
  await page.click('#connectBtn'); await sleep(300);
  ok((await msalLog(page)).some(x => x[0] === 'loginRedirect'), 'กดยกเลิกแล้ว: กดล็อกอินใหม่ได้ทันที');
  await setCfg(page, { accounts: [{ username: 'test' }], redirectThrows: true });
  await page.reload(); await page.waitForLoadState('networkidle');
  await page.waitForFunction(() => document.querySelector('#fileStatus').textContent.includes('OneDrive'), null, {timeout: 4000}).catch(() => {});
  ok((await txt(page, '#fileStatus')).includes('เชื่อมกับ ราคา.xlsx บน OneDrive'), 'กดยกเลิก แต่มีบัญชีค้างอยู่: โหลดไฟล์ต่อได้', await txt(page, '#fileStatus'));
  await setCfg(page, { initThrows: true });
  await page.reload(); await page.waitForLoadState('networkidle');
  ok((await txt(page, '#toast')).includes('ใช้ไม่ได้ในตอนนี้'), 'MSAL พัง: ข้อความเด้งบอก', await txt(page, '#toast'));
  ok((await txt(page, '#connectBtn')).includes('ไฟล์ Excel'), 'MSAL พัง: ปุ่มกลายเป็นเลือกไฟล์ Excel', await txt(page, '#connectBtn'));
  ok(page.errors.length === 0, 'ไม่มี JavaScript error', page.errors);
  await page.ctx.close();

  section('18b. เปิดด้วยลิงก์ .../index.html: ที่อยู่กลับมาหลังล็อกอินเหมือนลิงก์ปกติ');
  page = await newPage({ stubMsal: true });
  await page.goto(BASE); await setCfg(page, { accounts: [] });
  await go(page, BASE + 'index.html');
  L = await msalLog(page);
  ok(L.some(x => x[0] === 'ctor' && x[3] === BASE), 'redirect URI ตัด index.html ออก', L.filter(x => x[0] === 'ctor'));
  await go(page, BASE + '?x=1');
  L = await msalLog(page);
  ok(L.filter(x => x[0] === 'ctor').pop()[3] === BASE, 'ลิงก์ที่มี ?... ต่อท้าย: redirect URI ยังเป็นลิงก์ปกติ', L.filter(x => x[0] === 'ctor'));
  ok(page.errors.length === 0, 'ไม่มี JavaScript error', page.errors);
  await page.ctx.close();

  section('19. MSAL จริง (ไม่ปลอม): หน้าเปิดได้ ไม่ error');
  page = await newPage();
  await page.goto(BASE); await page.waitForLoadState('networkidle'); await sleep(500);
  ok((await txt(page, '#connectBtn')).includes('เข้าสู่ระบบ Microsoft'), 'MSAL จริง: ปุ่มเข้าสู่ระบบ Microsoft', await txt(page, '#connectBtn'));
  ok(page.errors.length === 0, 'MSAL จริง: ไม่มี JavaScript error', page.errors);
  await page.ctx.close();

  section('20. ติดตั้งเป็นแอป (PWA) + เปิดตอนไม่มีเน็ต');
  page = await newPage({ sw: true });
  await go(page, BASE + '#local');
  const man = await page.evaluate(async () => { const l = document.querySelector('link[rel=manifest]'); const r = await fetch(l.href); return { ct: r.headers.get('content-type'), j: await r.json() }; });
  ok(man.j.display === 'standalone' && man.j.start_url === './' && man.j.short_name, 'manifest: เปิดเป็นหน้าต่างแอป, ชื่อแอป, หน้าเริ่ม', man.j);
  const names = await page.evaluate(() => [document.title, document.querySelector('meta[name=apple-mobile-web-app-title]').content]);
  ok(man.j.name === names[0] && man.j.short_name === names[1], 'ชื่อแอปตรงกับชื่อบนแท็บ (แถบบนไม่ขึ้นสองชื่อ) และชื่อใต้ไอคอนตรงกันทุกเครื่อง', JSON.stringify([man.j.name, man.j.short_name, ...names]));
  const icons = await page.evaluate(async list => Promise.all(list.map(async i => { const im = new Image(); im.src = new URL(i.src, location.href); await im.decode().catch(() => {}); return [i.sizes, im.naturalWidth + 'x' + im.naturalHeight]; })), [...man.j.icons, { src: 'icons/apple-touch-icon.png', sizes: '180x180' }]);
  ok(icons.every(([want, got]) => want === got), 'ไอคอนทุกขนาดโหลดได้และขนาดตรง', icons);
  ok(man.j.icons.some(i => i.purpose === 'maskable'), 'มีไอคอนแบบ maskable สำหรับ Android');
  await page.evaluate(() => navigator.serviceWorker.ready);
  await page.reload(); await page.waitForLoadState('networkidle');
  ok(await page.evaluate(() => !!navigator.serviceWorker.controller), 'service worker ทำงานและคุมหน้าเว็บแล้ว');
  ok(!(await visible(page, '#installBtn')), 'คอมที่เบราว์เซอร์ยังไม่พร้อมติดตั้ง: ซ่อนปุ่มติดตั้งแอป');
  await page.evaluate(() => { const e = new Event('beforeinstallprompt', { cancelable: true }); e.prompt = () => { window.__prompted = 1; }; e.userChoice = Promise.resolve({ outcome: 'accepted' }); window.dispatchEvent(e); });
  await page.click('#infoBtn'); ok(await visible(page, '#installBtn'), 'เบราว์เซอร์พร้อมติดตั้ง: ปุ่ม "ติดตั้งแอป" ขึ้น');
  await page.click('#installBtn'); await sleep(200);
  ok(await page.evaluate(() => window.__prompted === 1), 'กดปุ่ม: เปิดหน้าต่างติดตั้งของเบราว์เซอร์');
  ok(!(await visible(page, '#installBtn')), 'กดติดตั้งแล้ว: ซ่อนปุ่ม');
  await page.setInputFiles('#fileInput', V1); await sleep(300);
  await page.click('#tbody [data-act=order][data-id="M1001"]');
  await page.ctx.setOffline(true);
  await page.reload(); await page.waitForLoadState('domcontentloaded'); await sleep(800);
  ok(((await txt(page, 'h1')) || '').includes('เทียบราคา'), 'ไม่มีเน็ต: เปิดแอปได้');
  ok((await txt(page, '#count')) === 'แสดง 6 จาก 6 รายการ', 'ไม่มีเน็ต: ยังเห็นราคาที่โหลดไว้', await txt(page, '#count'));
  ok((await cartNames(page, '#cartMakro')).includes('น้ำมันพืช'), 'ไม่มีเน็ต: ตะกร้ายังอยู่');
  await page.ctx.setOffline(false);
  ok(page.errors.filter(e => !/ERR_INTERNET_DISCONNECTED/.test(e)).length === 0, 'ไม่มี JavaScript error', page.errors);
  await page.ctx.close();
  page = await newPage({ ua: 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_5 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.5 Mobile/15E148 Safari/604.1', viewport: { width: 390, height: 844 }, mobile: true });
  await go(page, BASE + '#local');
  await page.tap('#menuBtn'); ok(await visible(page, '#installBtn'), 'iPhone: ปุ่ม "ติดตั้งแอป" ขึ้น');
  await page.tap('#installBtn'); await sleep(200);
  ok((await txt(page, '#toast')).includes('เพิ่มไปยังหน้าจอโฮม'), 'iPhone: กดแล้วบอกวิธีเพิ่มไปหน้าจอโฮม', await txt(page, '#toast'));
  await page.ctx.close();

  section('21. ตะกร้าเมื่อเปิดสองหน้าต่าง + วันที่ข้ามคืน + รหัสแอป');
  ok(man.j.id === '/makro-ws/', 'รหัสประจำแอปเป็นของเว็บนี้เท่านั้น', man.j.id);
  page = await newPage();
  await go(page, BASE + '#local'); await page.setInputFiles('#fileInput', V1); await sleep(400);
  const tab2 = await page.ctx.newPage(); await tab2.goto(BASE); await tab2.waitForLoadState('networkidle'); await sleep(300);
  for (const id of ['M1001', 'M1002', 'M1003']) await page.click(`#tbody [data-act=order][data-id="${id}"]`);
  await sleep(200);
  ok((await tab2.$$('input[data-qty]')).length === 3, 'เพิ่มในหน้าต่างแรก: อีกหน้าต่างเห็นทันที');
  await tab2.click('#tbody [data-act=order][data-id="M1005"]'); await sleep(200);
  ok((await page.$$('input[data-qty]')).length === 4, 'เพิ่มจากหน้าต่างที่สอง: ของเดิมไม่หาย ทั้งสองหน้าต่างมี 4 รายการ');
  await page.focus('input[data-qty="M1001"]'); await page.keyboard.press('Control+A'); await page.keyboard.type('7');
  await tab2.click('[data-act=inc][data-id="M1002"]'); await sleep(200);
  ok((await qtyOf(page, 'M1001')) === '7', 'กำลังพิมพ์จำนวน: อีกหน้าต่างแก้ตะกร้า ไม่ลบเลขที่พิมพ์');
  await page.keyboard.press('Tab'); await sleep(200);
  ok((await qtyOf(page, 'M1001')) === '7' && (await qtyOf(page, 'M1002')) === '2' && (await qtyOf(tab2, 'M1001')) === '7', 'พิมพ์เสร็จ: จำนวนจากทั้งสองหน้าต่างอยู่ครบ');
  // หน้าต่างที่ไม่ได้รับสัญญาณ (เช่นมือถือพักแท็บไว้) ก็ต้องไม่เขียนทับ
  await tab2.evaluate(() => window.addEventListener('storage', e => e.stopImmediatePropagation(), true));
  await page.evaluate(() => { const k = 'makroWs.v3', o = JSON.parse(localStorage.getItem(k)); const b = o.carts[o.branch]; b.find(i => i.id === 'M1003').qty = 9; const f = document.createElement('iframe'); document.body.appendChild(f); f.contentWindow.localStorage.setItem(k, JSON.stringify(o)); });
  await page.click('[data-act=inc][data-id="M1005"]'); await sleep(200);
  ok((await qtyOf(page, 'M1003')) === '9' && (await qtyOf(page, 'M1005')) === '2', 'กดปุ่มหลังตะกร้าถูกแก้จากที่อื่น: ได้ทั้งสองการแก้');
  ok(page.errors.length === 0, 'ไม่มี JavaScript error', page.errors);
  const themeOf = pg => pg.evaluate(() => [...document.querySelectorAll('meta[name=theme-color]')].find(m => !m.media || matchMedia(m.media).matches).content);   // กติกาเดียวกับเบราว์เซอร์: ตัวแรกที่เงื่อนไขตรง
  ok(!('theme_color' in man.j), 'manifest ไม่กำหนดสีแถบ (ไม่งั้น Android เอาไปทาแถบปุ่มของโทรศัพท์)');
  ok(await themeOf(page) === '#1e293b', 'คอม: แถบชื่อแอปสีกรมเข้ม', await themeOf(page));
  { const mp = await newPage({ viewport: { width: 390, height: 844 }, mobile: true }); await mp.goto(BASE + '#local'); ok(await themeOf(mp) === '#d97706', 'มือถือ: แถบบนยังเป็นสีส้ม', await themeOf(mp)); await mp.ctx.close(); }
  await page.ctx.close();
  page = await newPage(); await page.clock.install({ time: new Date('2026-12-28T05:00:00Z') });
  await page.goto(BASE + '#local'); const day1 = await txt(page, '#today');
  await page.clock.runFor(24 * 3600e3);
  ok((await txt(page, '#today')) !== day1, 'เปิดทิ้งไว้ข้ามคืน: วันที่บนหัวเปลี่ยนตาม', [day1, await txt(page, '#today')]);
  await page.ctx.close();

  section('22. เน็ตช้า: เปิดจากสำเนาในเครื่อง');
  page = await newPage({ sw: true });
  await go(page, BASE + '#local'); await page.evaluate(() => navigator.serviceWorker.ready); await page.reload(); await page.waitForLoadState('networkidle');
  await page.goto(BASE + 'README.md');
  const cdp = await page.ctx.newCDPSession(page); await cdp.send('Network.clearBrowserCache');
  lag = 9000; const t0 = Date.now();
  await page.goto(BASE, { waitUntil: 'commit' }); await page.waitForFunction(() => window.__wm, null, { timeout: 30000 });
  const took = Date.now() - t0;
  ok(took < 5000, 'เซิร์ฟเวอร์ตอบช้า 9 วินาที: เปิดใช้ได้ภายใน 5 วินาที', took);
  ok(((await txt(page, 'h1')) || '').includes('เทียบราคา'), 'สำเนาที่เก็บไว้เป็นหน้าแอป ไม่ใช่ไฟล์อื่นที่เคยเปิด');
  lag = 0; await page.ctx.close();

  section('23. เลือกไฟล์บนมือถือ (Android / iPhone)');
  const phone = { viewport: { width: 412, height: 900 }, mobile: true };
  const b64 = fs.readFileSync(V1).toString('base64');
  const pickWith = (page, mode) => page.addInitScript(([mode, b64]) => {
    const bytes = Uint8Array.from(atob(b64), c => c.charCodeAt(0)); window.__mode = mode; window.__reads = 0;
    window.showOpenFilePicker = async () => { const m = window.__mode; return [{ getFile: async () => { window.__reads++;
      if (m === 'never') return new Promise(() => {});
      const f = new File([bytes], 'a.xlsx', { lastModified: 1 });
      if (m === 'bad') f.arrayBuffer = async () => { throw new DOMException('x', 'NotReadableError'); };
      if (m === 'slow') f.arrayBuffer = async () => { await new Promise(r => setTimeout(r, 1500)); return bytes.buffer.slice(0); };
      return f; } }]; };
  }, [mode, b64]);
  page = await newPage(phone); await pickWith(page, 'bad'); await go(page, BASE + '#local');
  await page.click('#connectBtn'); await sleep(1500);
  ok((await txt(page, '#fileStatus')).includes('ดาวน์โหลดไฟล์ลงเครื่องก่อน'), 'อ่านไฟล์ไม่ได้: บอกให้ดาวน์โหลดลงเครื่องก่อน', await txt(page, '#fileStatus'));
  const reads = await page.evaluate(() => window.__reads); await sleep(2500);
  ok(await page.evaluate(() => window.__reads) === reads && (await txt(page, '#fileStatus')).includes('ดาวน์โหลดไฟล์ลงเครื่องก่อน'), 'อ่านไฟล์ไม่ได้: ไม่วนลองใหม่ ข้อความไม่เปลี่ยน');
  await page.evaluate(() => { window.__mode = 'never'; }); await page.click('#connectBtn'); await sleep(200);
  ok((await txt(page, '#fileStatus')).includes('กำลังเปิดไฟล์'), 'ไฟล์เปิดค้าง: บอกว่ากำลังเปิดอยู่', await txt(page, '#fileStatus'));
  await page.evaluate(() => { window.__mode = 'slow'; }); await page.click('#connectBtn'); await sleep(500);
  ok((await txt(page, '#fileStatus')).includes('กำลังอ่าน a.xlsx'), 'เลือกไฟล์ใหม่ได้ทันที และแสดงว่ากำลังอ่าน', await txt(page, '#fileStatus'));
  await sleep(1700);
  ok((await txt(page, '#count')) === 'แสดง 6 จาก 6 รายการ' && (await txt(page, '#fileStatus')).includes('เชื่อมกับ a.xlsx'), 'อ่านเสร็จ: ราคาขึ้นครบ', await txt(page, '#fileStatus'));
  await page.evaluate(() => { window.__mode = 'bad'; }); await page.click('#connectBtn'); await sleep(1500);
  ok((await txt(page, '#toast')).includes('ดาวน์โหลดไฟล์ลงเครื่องก่อน') && (await txt(page, '#count')) === 'แสดง 6 จาก 6 รายการ', 'เลือกไฟล์ที่อ่านไม่ได้ภายหลัง: เตือน และราคาเดิมยังอยู่');
  ok(page.errors.length === 0, 'ไม่มี JavaScript error', page.errors);
  await page.ctx.close();
  page = await newPage(phone); await page.addInitScript(() => { delete window.showOpenFilePicker; File.prototype.arrayBuffer = Blob.prototype.arrayBuffer = async () => { throw new DOMException('x', 'NotReadableError'); }; });
  await go(page, BASE + '#local'); await page.setInputFiles('#fileInput', V1); await sleep(1400);
  ok((await txt(page, '#fileStatus')).includes('ดาวน์โหลดไฟล์ลงเครื่องก่อน'), 'เลือกไฟล์แบบธรรมดา (iPhone): บอกเหมือนกัน', await txt(page, '#fileStatus'));
  await page.ctx.close();

  section('24. ปล่อยเวอร์ชันใหม่: หน้าเว็บกับ CSS ต้องมาคู่กัน');
  const srcHtml = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8'), srcCss = fs.readFileSync(path.join(ROOT, 'vendor/tailwind.css'), 'utf8');
  const cssV = require('crypto').createHash('sha256').update(srcCss.replace(/\r\n/g, '\n')).digest('hex').slice(0, 8);
  ok(srcHtml.includes(`href="vendor/tailwind.css?v=${cssV}"`), 'รหัส ?v= ตรงกับไฟล์ CSS (ถ้าไม่ผ่าน ให้รัน node build-css.js)', cssV);
  // จำลองเวอร์ชัน n: หน้าเว็บมี data-rel=n และ CSS มี --rel:n (CSS ค้างในแคชได้ 10 นาทีเหมือน GitHub Pages)
  const release = n => { over = { 'index.html': srcHtml.replace('<html', `<html data-rel="${n}"`).replace('?v=' + cssV, '?v=rel' + n), 'vendor/tailwind.css': srcCss + `:root{--rel:${n}}` }; };
  const pair = p => p.evaluate(() => document.documentElement.dataset.rel + '/' + getComputedStyle(document.documentElement).getPropertyValue('--rel').trim());
  const reopen = async p => { await p.goto('about:blank'); await p.goto(BASE, { waitUntil: 'commit' }); await p.waitForFunction(() => window.__wm, null, { timeout: 30000 }); };
  page = await newPage({ sw: true }); const cdp2 = await page.ctx.newCDPSession(page);
  await page.ctx.unrouteAll();   // Playwright ปิดแคชของเบราว์เซอร์เมื่อดักคำขอ ข้อนี้ต้องใช้แคชจริง
  release(1); await go(page, BASE + '#local'); await page.evaluate(() => navigator.serviceWorker.ready); await page.reload(); await page.waitForLoadState('networkidle');
  ok((await pair(page)) === '1/1', 'เวอร์ชัน 1: หน้าเว็บกับ CSS คู่กัน', await pair(page));
  release(2); await reopen(page);
  ok((await pair(page)) === '2/2', 'ปล่อยเวอร์ชัน 2 ขณะ CSS เก่ายังค้างในแคช: ได้หน้าใหม่พร้อม CSS ใหม่', await pair(page));
  // เน็ตช้าแค่ไฟล์ CSS: หน้าใหม่ต้องรอ CSS ใหม่ ไม่หยิบของเก่า
  release(3); await page.goto('about:blank'); await cdp2.send('Network.clearBrowserCache');
  lagCss = 4000; await reopen(page); lagCss = 0;
  ok((await pair(page)) === '3/3', 'CSS มาช้า 4 วินาที: รอของใหม่ ไม่ใช้ CSS เก่ากับหน้าใหม่', await pair(page));
  // เน็ตช้าทั้งหมด: เปิดคู่เดิมก่อน แล้วค่อยเก็บคู่ใหม่ไว้เบื้องหลัง
  release(4); await page.goto('about:blank'); await cdp2.send('Network.clearBrowserCache');
  lag = 4000; await reopen(page); const slowPair = await pair(page); lag = 0;
  ok(slowPair === '3/3', 'เน็ตช้าทั้งหมด: เปิดเวอร์ชันเดิมทั้งคู่', slowPair);
  for (let i = 0; i < 75 && !(await page.evaluate(async () => (await (await caches.match('./')).text()).includes('data-rel="4"'))); i++) await sleep(200);
  await page.goto('about:blank'); await cdp2.send('Network.clearBrowserCache'); await page.ctx.setOffline(true); await reopen(page);
  ok((await pair(page)) === '4/4', 'ไม่มีเน็ตหลังจากนั้น: เปิดเวอร์ชันใหม่ทั้งคู่จากสำเนา', await pair(page));
  over = {}; await page.ctx.close();

  section('25. รหัสใน Excel เลื่อนไปอยู่กับสินค้าอื่น: ของในตะกร้าต้องเป็นสินค้าเดิม');
  const XLSX = require('../vendor/xlsx.full.min.js');
  const HD = ['หมวด', 'รหัส Makro', 'รหัส Wholesale', 'รายการ', 'ยี่ห้อ', 'ขนาด', 'ราคา Makro', 'ราคา Go Wholesale'];
  const book = (...rounds) => { const wb = XLSX.utils.book_new(); rounds.forEach((rows, i) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([HD, ...rows.map(x => ['ของแห้ง', x[0], x[1], x[2], '', x[3], x[4], x[4] + 5])]), `${i + 1}.12.69`)); return Buffer.from(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' })); };
  const OIL = (mk, gw) => [mk, gw, 'น้ำมันงา', '1 ล.', 100], VIN = (mk, gw) => [mk, gw, 'น้ำส้มสายชู', '1 ล.', 30], SALT = (mk, gw) => [mk, gw, 'เกลือ', '1 กก.', 9];
  const base = [OIL(1001, 2001), VIN(1002, 2002)];
  // ใส่ของชื่อ name ลงตะกร้าจากไฟล์แรก แล้วโหลดไฟล์ที่เหลือตามลำดับ คืนข้อความในตะกร้า
  const cartAfter = async (name, first, ...next) => {
    page = await newPage(); await page.goto(BASE + '#local'); await page.waitForLoadState('networkidle');
    const load = async buf => { await page.evaluate(() => { document.querySelector('#fileStatus').textContent = ''; }); await page.setInputFiles('#fileInput', { name: 'x.xlsx', mimeType: 'application/octet-stream', buffer: buf }); await page.waitForFunction(() => /แล้ว/.test(document.querySelector('#fileStatus').textContent)); };
    await load(first);
    await page.fill('#smart', name); await page.press('#smart', 'Enter');
    for (const b of next) await load(b);
    const t = await txt(page, '#cartGrid'), errs = page.errors.length; await page.ctx.close(); return errs ? 'JS ERROR' : t;
  };
  const gray = 'ไม่มีในไฟล์ Excel';
  let ct = await cartAfter('น้ำมันงา', book(base), book(base, [SALT(1000, 2000), OIL(1002, 2002), VIN(1001, 2001)]));
  ok(ct.includes('น้ำมันงา') && ct.includes('฿100') && !ct.includes('น้ำส้มสายชู') && !ct.includes(gray), 'รหัสสลับกัน: น้ำมันงายังเป็นน้ำมันงา ราคาเดิม', ct);
  ct = await cartAfter('น้ำมันงา', book(base), book(base, [VIN(1001, 2001)]));
  ok(ct.includes('น้ำมันงา') && ct.includes(gray) && !ct.includes('น้ำส้มสายชู'), 'สินค้าหายไปและรหัสไปอยู่กับสินค้าอื่น: เป็นสีเทา ไม่กลายเป็นสินค้าอื่น', ct);
  ct = await cartAfter('น้ำมันงา', book(base), book(base, [VIN(1001, 2001)]), book(base, [VIN(1001, 2001)], [VIN(1001, 2001)]));
  ok(ct.includes('น้ำมันงา') && ct.includes(gray) && !ct.includes('น้ำส้มสายชู'), 'รอบถัดไปก็ยังเป็นสีเทา', ct);
  ct = await cartAfter('น้ำมันงา', book(base), book(base, [[1001, 2001, 'น้ำมันงาแท้', '1 ล.', 100], VIN(1002, 2002)]));
  ok(ct.includes('น้ำมันงาแท้') && !ct.includes(gray), 'เปลี่ยนชื่อจริง (รหัสเดิม): ตามไปชื่อใหม่ได้เหมือนเดิม', ct);
  const big = (mk, gw) => [mk, gw, 'น้ำมันงา', '5 ล.', 450];
  ct = await cartAfter('1001', book([OIL(1001, 2001), big(1003, 2003)]), book([OIL(1001, 2001), big(1003, 2003)], [OIL(1003, 2003), big(1001, 2001)]));
  ok(ct.includes('1 ล.') && ct.includes('฿100') && !ct.includes('5 ล.'), 'ชื่อเดียวกันคนละขนาด รหัสสลับกัน: ยังเป็นขนาดเดิม', ct);

  section('26. ย่อหน้าต่างบนคอม: ตารางต้องพอดีจอ ปุ่มสั่งซื้อต้องเห็นและกดได้');
  page = await newPage(); await page.goto(BASE + '#local'); await page.waitForLoadState('networkidle');
  await page.setInputFiles('#fileInput', { name: 'x.xlsx', mimeType: 'application/octet-stream', buffer: book([OIL(1001, 2001)], [[175361, 10005188, 'น้ำมันงา', '4 กก.', 1251]]) });
  await page.waitForSelector('#tbody button');
  for (const w of [768, 810, 900, 1000, 1023, 1024, 1280]) {
    await page.setViewportSize({ width: w, height: 900 });
    const r = await page.evaluate(() => { const b = document.querySelector('#tbody button'), box = b.closest('table').parentElement, x = b.getBoundingClientRect(), y = box.getBoundingClientRect();
      const pill = b.closest('tr').children[5], ps = pill.firstElementChild.getBoundingClientRect();
      return { over: box.scrollWidth - box.clientWidth, btn: x.width > 0 && x.right <= y.right, pill: ps.right <= x.left }; });
    ok(r.over <= 0 && r.btn && r.pill, `กว้าง ${w}px: ไม่มีส่วนที่ถูกตัด`, r);
  }
  await page.setViewportSize({ width: 768, height: 900 }); await page.click('#tbody button');
  ok((await txt(page, '#cartGrid')).includes('น้ำมันงา'), 'กว้าง 768px: กดปุ่มสั่งซื้อในตารางแล้วลงตะกร้า');

  section('27. คอม: แถบยอดรวมติดด้านล่างจอ เห็นตลอดตอนเลื่อนตาราง');
  await page.setInputFiles('#fileInput', { name: 'y.xlsx', mimeType: 'application/octet-stream', buffer: book([OIL(1001, 2001)], Array.from({ length: 40 }, (_, i) => [1001 + i, 2001 + i, i ? 'สินค้า ' + i : 'น้ำมันงา', '1 ล.', 100 + i])) });
  await page.waitForFunction(() => document.querySelectorAll('#tbody button').length === 40);
  for (const w of [768, 1024, 1280, 1920]) {
    await page.setViewportSize({ width: w, height: 800 });
    const m = await page.evaluate(async () => { const q = s => document.querySelector(s).getBoundingClientRect(), out = {};
      for (const [k, y] of [['top', 0], ['mid', 900], ['end', 1e7]]) { window.scrollTo(0, y); await new Promise(r => setTimeout(r, 60)); const b = q('#sumBar'); out[k] = b.top > 0 && b.bottom <= innerHeight && b.bottom > innerHeight - 30; }
      const b = q('#sumBar'), sec = q('#histSec'), up = q('#toTop');
      return { ...out, align: Math.abs(b.left - sec.left) < 1 && Math.abs(b.right - sec.right) < 1, clear: sec.bottom <= b.top, up: up.bottom <= b.top }; });
    ok(Object.values(m).every(Boolean), `กว้าง ${w}px: แถบยอดรวมอยู่ล่างจอตลอด ตรงแนวกับหน้า และไม่บังท้ายหน้า`, m);
  }
  { const g = await txt(page, '#grand'); await page.evaluate(() => document.querySelectorAll('#tbody button')[39].click()); ok((await txt(page, '#grand')) !== g, 'กดสั่งซื้อท้ายตาราง ยอดในแถบเปลี่ยนทันที'); }
  await page.click('[data-act=clearCart]'); ok(!(await visible(page, '#sumBar')) && await visible(page, '#undoBar'), 'ล้างตะกร้า: แถบหายไป ปุ่มยกเลิกยังอยู่');
  await page.ctx.close();

  section('28. เปิดแอป: หน้าขึ้นทันที ไม่เป็นหน้าว่างรอไฟล์ใหญ่หรือฟอนต์');
  page = await newPage();
  { let free; const gate = new Promise(r => { free = r; });   // ค้างไฟล์ใหญ่และฟอนต์ไว้ แล้วดูว่าหน้าขึ้นหรือยัง
    await page.ctx.route(/fonts\.googleapis\.com|xlsx\.full|msal-browser/, async r => { await gate; await (r.request().url().includes('fonts.') ? r.abort() : r.continue()); });
    const nav = page.goto(BASE + '#local'); await page.waitForFunction(() => performance.getEntriesByName('first-contentful-paint').length, null, { timeout: 5000 }).catch(() => {});
    ok(await visible(page, 'h1') && await visible(page, '#smart'), 'ชื่อแอปและช่องค้นหาขึ้นก่อนไฟล์ใหญ่โหลดเสร็จ');
    ok(!(await visible(page, '#sumBar')) && !(await visible(page, '#cartGrid')), 'ระหว่างนั้นไม่มีแถบยอดรวม/ตะกร้าเปล่าแวบขึ้นมา');
    free(); await nav; await page.waitForFunction(() => /ยังว่าง/.test(document.querySelector('#cartEmpty').textContent));
    ok((await txt(page, '#fileStatus')) !== 'กำลังโหลด...' && page.errors.length === 0, 'โหลดเสร็จแล้วใช้งานได้ตามปกติ', [await txt(page, '#fileStatus'), page.errors]); }
  await page.ctx.close();

  section('29. โครงหน้า: กรอบหัว ช่องค้นหาเดียว ตะกร้าอยู่เหนือตาราง');
  for (const w of [320, 390, 768, 1024, 1100, 1280, 1440]) {
    const phone = w < 768; page = await newPage({ viewport: { width: w, height: 800 }, mobile: phone });
    const head = () => page.evaluate(() => { const els = [...document.querySelectorAll('.topbar .logo,.topbar h1,.topbar .upd,#branch,.tools>.btn,#menuBtn')].filter(e => e.offsetWidth).map(e => [e.id || e.className || e.tagName, e.getBoundingClientRect()]), bad = [];
      els.forEach(([n, a], i) => { if (a.left < 0 || a.right > innerWidth) bad.push('ล้น ' + n);
        els.slice(i + 1).forEach(([k, b]) => { if (a.left < b.right - 1 && b.left < a.right - 1 && a.top < b.bottom - 1 && b.top < a.bottom - 1) bad.push(n + ' ทับ ' + k); }); });
      const h = document.querySelector('h1'); if (h.scrollWidth > h.clientWidth) bad.push('ชื่อถูกตัด'); if (h.offsetHeight > 60) bad.push('ชื่อถูกบีบหลายบรรทัด'); if (document.documentElement.scrollWidth > innerWidth) bad.push('หน้าล้น'); return bad; });
    await page.goto(BASE); await page.waitForFunction(() => !document.querySelector('#pickBtn').classList.contains('hidden')); let m = await head(); ok(m.length === 0 && await visible(page, '#connectBtn') && await visible(page, '#pickBtn'), `กว้าง ${w}px ก่อนเข้าสู่ระบบ: กรอบหัวไม่ล้น ไม่ทับกัน ชื่อครบ`, m); await page.goto('about:blank');
    await page.goto(BASE + '#local'); await page.setInputFiles('#fileInput', V1); await page.waitForFunction(() => /จาก 6/.test(document.querySelector('#count').textContent));
    m = await head(); ok(m.length === 0, `กว้าง ${w}px: กรอบหัวไม่ล้น ไม่ทับกัน ชื่อครบ`, m);
    if (w === 390 || w === 1280) { const tap = s => phone ? page.tap(s) : page.click(s);
      await page.fill('#smart', 'น้ำ'); ok((await txt(page, '#count')) === 'แสดง 2 จาก 6 รายการ' && await visible(page, '#smartList'), 'พิมพ์ในช่องค้นหา: กรองตารางและขึ้นรายการให้เลือก');
      await page.press('#smart', 'Enter'); ok((await txt(page, '#count')) === 'แสดง 6 จาก 6 รายการ' && (await page.$$('input[data-qty]')).length === 1, 'กด Enter: ลงตะกร้าและตารางกลับมาครบ');
      ok(await page.evaluate(() => { const r = s => document.querySelector(s).getBoundingClientRect(); return r('#cartGrid').height > 0 && r('.topbar').bottom <= r('#cartGrid').top && r('#cartGrid').bottom <= r('#list').top; }) && await visible(page, '#sumBar'), 'ตะกร้าอยู่ใต้กรอบหัว เหนือตาราง และมีแถบยอดรวม');
      { const b = await page.$$eval('.order', bs => bs.filter(b => b.offsetWidth).map(b => { const box = b.closest('tr,article'); return [b.classList.contains('w'), /GoWholesale (ถูกกว่า|\d)|มีเฉพาะ GoWholesale/.test(box.textContent), getComputedStyle(b).backgroundColor]; }));
        ok(phone ? new Set(b.map(x => x[2])).size === 2 : b.every(([w, t, c]) => w === t && c === (w ? 'rgb(37, 99, 235)' : 'rgb(220, 38, 38)')), 'ปุ่มสั่งซื้อ: แดง = Makro น้ำเงิน = GoWholesale', b); }
      await tap('#cartGrid [data-act=del]'); ok(!(await visible(page, '#cartGrid')) && !(await visible(page, '#sumBar')), 'ลบชิ้นสุดท้าย: ตะกร้าและแถบหายไปเอง');
      if (phone) ok(await page.$eval('#branch', e => { const c = getComputedStyle(e); return e.offsetHeight >= 34 && c.backgroundColor === 'rgb(255, 255, 255)' && parseFloat(c.borderTopWidth) >= 1; }), 'มือถือ: ช่องเลือกสาขาเป็นปุ่มมีกรอบ กดง่าย');
      if (phone) ok(await page.$$eval('#mobileProducts article', as => as.every(a => { const r = a.getBoundingClientRect(), b = a.querySelector('.order').getBoundingClientRect(), txt = [...a.querySelectorAll('.nm,.pr>div')].every(e => e.getBoundingClientRect().right <= b.left); return txt && Math.abs((r.top + r.bottom) / 2 - (b.top + b.bottom) / 2) <= 1; })), 'มือถือ: ปุ่ม + อยู่กึ่งกลางรายการ ไม่ทับข้อความ');
      if (phone) { ok(await visible(page, '#connectBtn'), 'มือถือ: ตอนไฟล์ยังไม่เชื่อมอัตโนมัติ เห็นปุ่มเลือกไฟล์โดยไม่ต้องเปิดเมนู');
        await page.tap('#menuBtn'); ok(await visible(page, '#today') && await visible(page, '[data-act=goHist]'), 'มือถือ: เมนูมีวันที่และประวัติราคา');
        await page.$eval('#histSec', e => e.click()); await page.tap('#fltBtn'); await page.tap('[data-f=ws]'); ok((await txt(page, '#count')) === 'แสดง 2 จาก 6 รายการ' && await page.$('#fltBtn.on'), 'มือถือ: ตัวกรองร้านใช้ได้ และปุ่มบอกว่ากำลังกรอง'); }
      else { await page.click('#infoBtn'); ok(await visible(page, '#today') && (await txt(page, '#statusNote')).includes('prices-v1'), 'ปุ่ม i: วันที่และสถานะไฟล์'); await page.keyboard.press('Escape'); ok(!(await visible(page, '#today')), 'Esc: ปิดข้อมูลเพิ่มเติม'); }
      ok(page.errors.length === 0, 'ไม่มี JavaScript error', page.errors); }
    await page.ctx.close();
  }

  await browser.close(); server.close();
  console.log(`\n==== ผ่าน ${pass} / ${pass + fail} ====`);
  if (fails.length) console.log('ไม่ผ่าน:\n - ' + fails.join('\n - '));
  process.exit(fail ? 1 : 0);
})().catch(e => { console.error('TEST CRASH', e); server.close(); process.exit(2); });
