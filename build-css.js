// สร้าง vendor/tailwind.css ใหม่ แล้วใส่รหัสของไฟล์ต่อท้ายลิงก์ใน index.html (tailwind.css?v=...)
// CSS เปลี่ยน = ลิงก์เปลี่ยน หน้าเว็บใหม่จึงไม่มีทางไปหยิบ CSS เก่าที่ค้างในเครื่อง   วิธีใช้: node build-css.js
const fs = require('fs'), path = require('path'), { execSync } = require('child_process');
const at = f => path.join(__dirname, f);
execSync('npx -y tailwindcss@3.4.17 -i vendor/tailwind.src.css -o vendor/tailwind.css --minify', { cwd: __dirname, stdio: 'inherit' });
const v = require('crypto').createHash('sha256').update(fs.readFileSync(at('vendor/tailwind.css'), 'utf8').replace(/\r\n/g, '\n')).digest('hex').slice(0, 8);
const html = fs.readFileSync(at('index.html'), 'utf8'), link = /href="vendor\/tailwind\.css(\?v=\w+)?"/;
if (!link.test(html)) throw new Error('ไม่พบลิงก์ vendor/tailwind.css ใน index.html');
fs.writeFileSync(at('index.html'), html.replace(link, `href="vendor/tailwind.css?v=${v}"`));
console.log('tailwind.css?v=' + v);
