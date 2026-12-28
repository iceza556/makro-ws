# makro-ws
## ไฟล์ในโฟลเดอร์ vendor/

เว็บโหลดไลบรารีจากไฟล์ในเว็บเอง ไม่พึ่ง CDN ภายนอก (ยกเว้นฟอนต์ Sarabun จาก Google Fonts)

- `vendor/tailwind.css` สร้างจาก Tailwind CSS 3.4.17 ตามคลาสที่ใช้ใน `index.html`
- `vendor/xlsx.full.min.js` SheetJS 0.20.3 (จาก cdn.sheetjs.com)
- `vendor/msal-browser.min.js` @azure/msal-browser 3.30.0 (จาก npm)

**ถ้าแก้ `index.html` แล้วใส่คลาส Tailwind ใหม่ ต้องสร้าง CSS ใหม่** ไม่งั้นคลาสใหม่จะไม่มีผล:

```
npx tailwindcss@3.4.17 -i vendor/tailwind.src.css -o vendor/tailwind.css --minify
```

ย้อนกลับไปใช้ CDN แบบเดิม: `git revert 73a66f1`

## ทดสอบหลังแก้โค้ด

ชุดทดสอบอยู่ใน `tests/` จะเปิด Edge แบบไม่แสดงหน้าต่าง แล้วกดทุกส่วนของเว็บเอง (146 ข้อ) ใช้ไฟล์ Excel ที่สร้างขึ้นใหม่ทุกครั้ง ราคาเป็นราคาสมมติทั้งหมด ส่วนการล็อกอิน Microsoft และ OneDrive เป็นของปลอม ไม่แตะไฟล์จริงใน Teams

```
cd tests
npm install   # ครั้งแรกครั้งเดียว
npm test
```

ต้องมี Node.js และ Microsoft Edge ในเครื่อง ถ้าผ่านหมด บรรทัดสุดท้ายจะเป็น `==== ผ่าน 146 / 146 ====`
