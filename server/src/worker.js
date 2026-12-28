// เซิร์ฟเวอร์เทียบราคา M/W (Cloudflare Workers)
// - ดึงไฟล์ Excel ราคาจาก Teams/SharePoint ด้วยบัญชีแอปของบริษัท (Microsoft Graph, app-only, อ่านอย่างเดียว)
// - ผู้ใช้ไม่ต้องล็อกอิน Microsoft ใส่แค่รหัสผ่านเว็บ
// - ห้ามเขียนกลับไฟล์ Excel: โค้ดนี้มีแต่คำสั่ง GET ไปที่ Graph
//
// ตั้งค่า (Cloudflare > Worker > Settings > Variables and Secrets) ไม่ต้องใส่ในโค้ด เพราะ repo เป็นสาธารณะ
//   TENANT_ID       Directory (tenant) ID ของบริษัท
//   CLIENT_ID       Application (client) ID ของแอปที่ IT สร้าง
//   CLIENT_SECRET   (Secret) client secret ของแอป
//   FILE_LINK       ลิงก์แชร์ไฟล์ Excel ใน Teams
//   FILE_NAME       ชื่อไฟล์ Excel (ใช้หาไฟล์ในไซต์ ถ้าเปิดลิงก์แชร์ไม่ได้ เช่น ตอนใช้สิทธิ์ Sites.Selected)
//   FILE_PATH       (ไม่บังคับ) ที่อยู่ไฟล์ในไลบรารีเอกสารของไซต์ เช่น Procurement/ราคา.xlsx
//   SITE_URL        (ไม่บังคับ) เช่น https://xxx.sharepoint.com/sites/ชื่อไซต์ ถ้าไม่ใส่จะเดาจาก FILE_LINK
//   SITE_PASSWORD   (Secret) รหัสผ่านเข้าเว็บ
//   SESSION_SECRET  (Secret) ข้อความสุ่มยาวๆ ใช้เซ็นคุกกี้ล็อกอิน

const GRAPH = 'https://graph.microsoft.com/v1.0';
const COOKIE = 'mw_s', COOKIE_OPT = 'HttpOnly; Secure; SameSite=Lax';
const SESSION_DAYS = 30;
const CHECK_MS = 30000;   // เช็กไฟล์กับ Microsoft อย่างมากทุก 30 วินาที (ผู้ใช้หลายคนใช้ผลเดียวกัน)

let tok = null;        // {value, exp}
let loc = null;        // {drive, item}
let meta = null;       // {at, item}

export default { fetch: handle };

export async function handle(request, env){
  const url = new URL(request.url), p = url.pathname;
  try {
    if (p === '/login') return request.method === 'POST' ? await login(request, env) : await checkSession(request, env) ? go('/') : html(loginPage(''), 401);
    if (p === '/logout') return go('/', `${COOKIE}=; Path=/; Max-Age=0; ${COOKIE_OPT}`);
    if (p.startsWith('/api/')){
      if (!await checkSession(request, env)) return json({error: 'ต้องใส่รหัสผ่าน'}, 401);
      if (p === '/api/meta') return json(await getMeta(env));
      if (p === '/api/file') return await getFile(env);
      return json({error: 'not found'}, 404);
    }
    if (p === '/' || p === '/index.html')   // ยังไม่ใส่รหัสผ่าน = ตอบ 401 (service worker ของแอปจะไม่เก็บหน้านี้ไว้แทนหน้าเว็บ)
      return await checkSession(request, env) ? await page(request, env) : html(loginPage(''), 401);
    return await env.ASSETS.fetch(request);   // ไลบรารี ไอคอน manifest sw.js: ไม่มีราคา ไม่ต้องใส่รหัสผ่าน
  } catch(e){
    console.error(e && e.stack || e);
    return json({error: e && e.message || String(e)}, 502);
  }
}

// ---------- หน้าเว็บ ----------
async function page(request, env){
  const r = await env.ASSETS.fetch(new Request(new URL('/index.html', request.url)));
  if (!r.ok) throw new Error('ไม่พบ index.html (' + r.status + ')');
  let s = await r.text();
  s = s.replace('</head>', '<meta name="mw-server" content="1">\n</head>');   // บอกหน้าเว็บว่าให้ดึงราคาจากเซิร์ฟเวอร์นี้
  return html(s);
}
const SEC = {'x-content-type-options': 'nosniff', 'referrer-policy': 'no-referrer', 'x-frame-options': 'DENY'};
const html = (s, status = 200, h = {}) => new Response(s, {status, headers: {'content-type': 'text/html; charset=utf-8', 'cache-control': 'no-store', ...SEC, ...h}});
const go = (location, cookie) => new Response(null, {status: 302, headers: {location, 'cache-control': 'no-store', ...(cookie ? {'set-cookie': cookie} : {})}});
const json = (o, status = 200) => new Response(JSON.stringify(o), {status, headers: {'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...SEC}});

// ---------- รหัสผ่าน / คุกกี้ ----------
const enc = new TextEncoder();
const b64u = buf => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
async function hmac(env, msg){
  if (!env.SESSION_SECRET || !env.SITE_PASSWORD) throw new Error('ยังไม่ได้ตั้ง SITE_PASSWORD / SESSION_SECRET');
  const key = await crypto.subtle.importKey('raw', enc.encode(env.SESSION_SECRET + '\n' + env.SITE_PASSWORD), {name: 'HMAC', hash: 'SHA-256'}, false, ['sign']);
  return b64u(await crypto.subtle.sign('HMAC', key, enc.encode(msg)));   // เปลี่ยนรหัสผ่าน = ทุกเครื่องต้องใส่ใหม่
}
function same(a, b){ if (a.length !== b.length) return false; let d = 0; for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0; }
async function checkSession(request, env){
  const c = (request.headers.get('cookie') || '').split(/;\s*/).find(x => x.startsWith(COOKIE + '='));
  if (!c) return false;
  const [exp, sig] = c.slice(COOKIE.length + 1).split('.');
  if (!exp || !sig || Number(exp) < Date.now()) return false;
  return same(sig, await hmac(env, 'session:' + exp));
}
async function login(request, env){
  if (env.LOGIN_LIMIT){   // กันการเดารหัสผ่านรัวๆ
    const {success} = await env.LOGIN_LIMIT.limit({key: request.headers.get('cf-connecting-ip') || 'x'});
    if (!success) return html(loginPage('ลองหลายครั้งเกินไป รอ 1 นาทีแล้วลองใหม่'), 429);
  }
  const form = await request.formData(), pw = String(form.get('password') || '');
  const ok = same(await hmac(env, 'pw:' + pw), await hmac(env, 'pw:' + env.SITE_PASSWORD));
  if (!ok){ await new Promise(r => setTimeout(r, 800)); return html(loginPage('รหัสผ่านไม่ถูกต้อง'), 401); }
  const exp = Date.now() + SESSION_DAYS * 864e5, v = exp + '.' + await hmac(env, 'session:' + exp);
  return go('/', `${COOKIE}=${v}; Path=/; Max-Age=${SESSION_DAYS * 86400}; ${COOKIE_OPT}`);
}
function loginPage(err){
  return `<!doctype html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>สั่งซื้อและเทียบราคา Makro / GoWholesale</title>
<style>body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#f1f5f9;font-family:system-ui,-apple-system,"Segoe UI",sans-serif;color:#0f172a}
form{background:#fff;padding:28px;border-radius:16px;box-shadow:0 1px 3px rgba(0,0,0,.08);width:min(320px,88vw)}h1{font-size:18px;margin:0 0 16px}
input{width:100%;box-sizing:border-box;padding:10px 12px;border:1px solid #cbd5e1;border-radius:10px;font-size:16px}button{margin-top:12px;width:100%;padding:10px;border:0;border-radius:10px;background:#0f172a;color:#fff;font-size:16px;cursor:pointer}
.e{color:#b91c1c;font-size:14px;margin:10px 0 0}</style></head><body>
<form method="post" action="/login"><h1>เทียบราคา Makro / GoWholesale</h1>
<input type="password" name="password" placeholder="รหัสผ่าน" autocomplete="current-password" autofocus required>
<button type="submit">เข้าใช้งาน</button>${err ? `<p class="e">${err}</p>` : ''}</form></body></html>`;
}

// ---------- Microsoft Graph (อ่านอย่างเดียว) ----------
async function token(env){
  if (tok && tok.exp > Date.now() + 60000) return tok.value;
  for (const k of ['TENANT_ID', 'CLIENT_ID', 'CLIENT_SECRET']) if (!env[k]) throw new Error('ยังไม่ได้ตั้ง ' + k);
  const r = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(env.TENANT_ID)}/oauth2/v2.0/token`, {method: 'POST',
    body: new URLSearchParams({grant_type: 'client_credentials', client_id: env.CLIENT_ID, client_secret: env.CLIENT_SECRET, scope: 'https://graph.microsoft.com/.default'})});
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error('ขอสิทธิ์ Microsoft ไม่สำเร็จ: ' + (j.error_description || j.error || r.status).toString().split('\r\n')[0]);
  tok = {value: j.access_token, exp: Date.now() + (j.expires_in || 3600) * 1000};
  return tok.value;
}
async function graph(env, path){
  const r = await fetch(GRAPH + path, {headers: {authorization: 'Bearer ' + await token(env)}, redirect: 'manual'});
  if (r.status >= 300 && r.status < 400) return r.headers.get('location');   // /content ตอบเป็นลิงก์ดาวน์โหลดชั่วคราว
  const j = await r.json().catch(() => ({}));
  if (!r.ok){
    if (r.status === 401) tok = null;   // token ใช้ไม่ได้แล้ว: ขอใหม่ครั้งหน้า
    const e = new Error(`Microsoft ตอบ ${r.status}: ${j.error && j.error.message || ''}`); e.status = r.status; throw e;
  }
  return j;
}
const shareId = link => 'u!' + b64u(enc.encode(link));
function siteFromLink(env){
  if (env.SITE_URL) return new URL(env.SITE_URL);
  const u = new URL(env.FILE_LINK), m = u.pathname.match(/\/(s|sites|teams)\/([^/]+)/);
  if (!m) throw new Error('ใส่ SITE_URL ด้วย (เดาไซต์จากลิงก์ไม่ได้)');
  return new URL(`https://${u.host}/${m[1] === 'teams' ? 'teams' : 'sites'}/${m[2]}`);
}
async function locate(env){
  if (loc) return loc;
  const errs = [];
  if (env.FILE_LINK){   // 1) ลิงก์แชร์ (ใช้ได้ถ้าแอปได้สิทธิ์ Files.Read.All / Sites.Read.All)
    try { const it = await graph(env, `/shares/${shareId(env.FILE_LINK)}/driveItem?$select=id,name,parentReference`); return loc = {drive: it.parentReference.driveId, item: it.id}; }
    catch(e){ errs.push(e.message); }
  }
  if (env.FILE_LINK || env.SITE_URL){   // 2) หาในไซต์ (ใช้ได้กับ Sites.Selected)
    const s = siteFromLink(env), site = await graph(env, `/sites/${s.host}:${s.pathname}?$select=id`);
    if (env.FILE_PATH){
      const it = await graph(env, `/sites/${site.id}/drive/root:/${env.FILE_PATH.split('/').map(encodeURIComponent).join('/')}?$select=id,parentReference`);
      return loc = {drive: it.parentReference.driveId, item: it.id};
    }
    if (!env.FILE_NAME) throw new Error('ใส่ FILE_NAME หรือ FILE_PATH ด้วย (' + errs.join('; ') + ')');
    const drives = await graph(env, `/sites/${site.id}/drives?$select=id`);
    for (const d of drives.value || []){
      const q = env.FILE_NAME.replace(/'/g, "''");
      const res = await graph(env, `/drives/${d.id}/root/search(q='${encodeURIComponent(q)}')?$select=id,name,file`);
      const hit = (res.value || []).find(x => x.file && x.name === env.FILE_NAME);
      if (hit) return loc = {drive: d.id, item: hit.id};
    }
    throw new Error('ไม่พบไฟล์ ' + env.FILE_NAME + ' ในไซต์');
  }
  throw new Error('ยังไม่ได้ตั้ง FILE_LINK');
}
async function getMeta(env){
  if (meta && Date.now() - meta.at < CHECK_MS) return meta.item;
  const l = await locate(env);
  let it;
  try { it = await graph(env, `/drives/${l.drive}/items/${l.item}?$select=name,size,lastModifiedDateTime,eTag,cTag`); }
  catch(e){ if (e.status === 404){ loc = null; meta = null; } throw e; }   // ไฟล์ถูกย้าย: หาใหม่ครั้งหน้า
  // รูปแบบเดียวกับ driveItem ของ Graph: หน้าเว็บใช้โค้ดชุดเดียวกับโหมด OneDrive
  meta = {at: Date.now(), item: {name: it.name, size: it.size, lastModifiedDateTime: it.lastModifiedDateTime, cTag: it.cTag || it.eTag}};
  return meta.item;
}
// ส่งไฟล์ต่อให้เบราว์เซอร์ทันที ไม่เก็บทั้งไฟล์ไว้ในหน่วยความจำ (ไฟล์ใหญ่ได้ และแผนฟรีจำกัด 128 MB / CPU 10 ms)
async function getFile(env){
  const l = await locate(env), link = await graph(env, `/drives/${l.drive}/items/${l.item}/content`);
  if (typeof link !== 'string') throw new Error('Microsoft ไม่ได้ให้ลิงก์ดาวน์โหลดไฟล์');
  const r = await fetch(link);   // ลิงก์นี้มีสิทธิ์ในตัว ห้ามส่ง token ไปด้วย
  if (!r.ok) throw new Error('ดาวน์โหลดไฟล์ไม่สำเร็จ (' + r.status + ')');
  return new Response(r.body, {headers: {'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'cache-control': 'private, no-store', ...SEC}});
}
