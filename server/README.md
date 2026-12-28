# เซิร์ฟเวอร์ดึงราคาจาก Teams อัตโนมัติ

> เวอร์ชันนี้แยกอยู่ใน branch `server-version` (ชื่อเดิม `claude/project-thread-h7hpqh`) เว็บปัจจุบัน (GitHub Pages) ใช้ `main` จึงไม่เปลี่ยนตาม

เว็บเดิม + เซิร์ฟเวอร์เล็กๆ บน Cloudflare Workers (ฟรี) ที่อ่านไฟล์ Excel ราคาใน Teams ให้เอง
- ผู้ใช้เปิดเว็บ ใส่รหัสผ่านครั้งเดียว (จำไว้ 30 วัน) ไม่ต้องล็อกอิน Microsoft ไม่ต้องเลือกไฟล์
- ราคาอัปเดตเองภายในประมาณ 1 นาทีครึ่งหลังไฟล์ใน Teams เปลี่ยน
- เซิร์ฟเวอร์ **อ่านอย่างเดียว** ไม่แก้ไฟล์ Excel (โค้ดมีแต่คำสั่งอ่าน และ IT ให้สิทธิ์แค่ Read)
- ราคาและรหัสต่างๆ ไม่อยู่ใน GitHub (repo เป็นสาธารณะ) ตั้งไว้ใน Cloudflare เท่านั้น

---

## ส่วนของ IT (admin ของ Microsoft 365) ประมาณ 10 นาที

1. **สร้างแอป:** Entra admin center > App registrations > New registration
   ชื่อ `เทียบราคา M/W (server)` เลือก *Single tenant* ไม่ต้องใส่ Redirect URI
2. **ให้สิทธิ์:** API permissions > Add > Microsoft Graph > **Application permissions** > `Sites.Selected`
   แล้วกด **Grant admin consent** (ลบ `User.Read` ออกได้)
3. **สร้างรหัสแอป:** Certificates & secrets > New client secret (อายุ 24 เดือน) คัดลอกช่อง *Value*
4. **ให้แอปอ่านได้เฉพาะไซต์นี้ (Read อย่างเดียว):** ใช้ PnP PowerShell
   ```powershell
   Connect-PnPOnline -Url https://absolutian.sharepoint.com/sites/3sOffice-DepartmentofFlame -Interactive -ClientId <แอป PnP ของบริษัท>
   Grant-PnPAzureADAppSitePermission -AppId <Client ID จากข้อ 1> -DisplayName "เทียบราคา M/W (server)" -Site https://absolutian.sharepoint.com/sites/3sOffice-DepartmentofFlame -Permissions Read
   ```
   (หรือใช้ Graph: `POST /sites/{site-id}/permissions` ด้วย `roles: ["read"]`)
5. ส่งให้ผู้ดูแลเว็บ: **Application (client) ID** และ **client secret** (ส่งทางที่ปลอดภัย)

> ถ้าทำข้อ 4 ไม่ได้ ใช้ `Files.Read.All` (Application) แทน `Sites.Selected` ได้ แต่แอปจะอ่านไฟล์ได้ทั้งบริษัท

## ส่วนของผู้ดูแลเว็บ ประมาณ 10 นาที

1. สมัคร https://dash.cloudflare.com (ฟรี)
2. **Workers & Pages > Create > Import a repository** > เลือก GitHub `iceza556/makro-ws`
   - Production branch: `server-version` (ถ้ายังไม่ได้เปลี่ยนชื่อ ใช้ `claude/project-thread-h7hpqh`)
   - Root directory: `server`
   - ถ้าชื่อโปรเจกต์ไม่ใช่ `makro-ws` ให้แก้เป็น `makro-ws` ให้ตรงกับ `wrangler.toml`
   - กด Deploy จะได้ลิงก์ประมาณ `https://makro-ws.<ชื่อ>.workers.dev`
3. **Settings > Variables and Secrets** เพิ่ม (กด *Encrypt* ให้ช่องที่เป็นความลับ)

   | ชื่อ | ใส่อะไร |
   |---|---|
   | `TENANT_ID` | Directory (tenant) ID ของบริษัท |
   | `CLIENT_ID` | Client ID จาก IT |
   | `CLIENT_SECRET` 🔒 | client secret จาก IT |
   | `FILE_LINK` | ลิงก์แชร์ไฟล์ Excel ใน Teams |
   | `FILE_NAME` | ชื่อไฟล์ Excel เต็มๆ รวม `.xlsx` |
   | `SITE_PASSWORD` 🔒 | รหัสผ่านเข้าเว็บที่จะบอกทีม |
   | `SESSION_SECRET` 🔒 | ตัวอักษรมั่วๆ ยาว 40 ตัวขึ้นไป |

4. กด Deploy อีกครั้ง เปิดลิงก์ ใส่รหัสผ่าน ถ้าเห็นราคาก็ส่งลิงก์ + รหัสผ่านให้ทีมใน Teams ได้เลย

เปลี่ยน `SITE_PASSWORD` เมื่อไหร่ ทุกเครื่องต้องใส่รหัสใหม่
ค่าใช้จ่าย: แผนฟรีของ Cloudflare ใช้ได้ 100,000 ครั้งต่อวัน เกินพอ ถ้าอยากใช้โดเมนบริษัท ให้ IT ชี้โดเมน (เช่น prices.absolutian.com) มาที่ Worker ใน Settings > Domains & Routes

## ทดสอบหลังแก้โค้ด

ใช้ตัวจำลองของ Cloudflare กับ Microsoft ปลอมและราคาสมมติ ไม่แตะไฟล์จริง ต้องมี Node.js และ Microsoft Edge

```
cd server/test
npm install   # ครั้งแรกครั้งเดียว
npm test
```

สิ่งที่ทดสอบแบบนี้ไม่ได้: สิทธิ์จริงจาก IT และการดึงไฟล์จริงจาก Teams

## เอาการแก้ไขจากเว็บหลักมาใส่

รวม `main` เข้า branch นี้ (`git merge main`) แล้วรันทดสอบทั้ง `tests/` และ `server/test/` ส่วนของเซิร์ฟเวอร์ใน `index.html` คือจุดที่มีคำว่า `SV` และ `svGet` เท่านั้น ถ้าเพิ่มโฟลเดอร์หรือไฟล์ใหม่ที่หน้าเว็บต้องโหลด ให้เพิ่มใน `command` ของ `server/wrangler.toml` ด้วย

## ปัญหาที่เจอบ่อย
- **ขอสิทธิ์ Microsoft ไม่สำเร็จ:** CLIENT_ID / CLIENT_SECRET / TENANT_ID ผิด หรือ secret หมดอายุ
- **Microsoft ตอบ 403:** IT ยังไม่ได้ทำข้อ 4 (หรือยังไม่กด Grant admin consent)
- **ไม่พบไฟล์:** FILE_NAME ไม่ตรงชื่อไฟล์ หรือใส่ `FILE_PATH` (เช่น `Procurement/ชื่อไฟล์.xlsx`) แทน
