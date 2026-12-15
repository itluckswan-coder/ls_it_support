# LUX FO — ระบบตรวจปิดเวร Front Office

ระบบแยกจากระบบงานขาย (worker/ + sales-app/) แต่ใช้โครงสร้างเดียวกัน: Cloudflare Worker + ฐานข้อมูล D1 + หน้าเว็บในโฟลเดอร์ `fo-app/`

| ส่วน | ที่อยู่ |
|---|---|
| เว็บแอป | `https://luckswan-fo.<subdomain>.workers.dev` (subdomain เดียวกับระบบงานขาย เช่น `it-luckswan`) |
| Worker | Cloudflare › Workers & Pages › `luckswan-fo` |
| ฐานข้อมูล | Cloudflare › D1 › `luckswan-fo` (ผู้ใช้ รอบปิดเวร การใช้ AI บันทึกการใช้งาน) |
| อัปเดตระบบ | GitHub › Actions › **Deploy LUX FO to Cloudflare** (ทำงานเองเมื่อ merge ไฟล์ใน `fo-worker/` หรือ `fo-app/` เข้า `main`) |

## ตั้งค่าครั้งแรก
1. GitHub › Settings › Secrets and variables › Actions › เพิ่ม `ANTHROPIC_API_KEY` (จาก console.anthropic.com › API Keys) ถ้าไม่ใส่ ระบบตรวจ PDF ได้ แต่ AI อ่านรูปไม่ได้
   ใช้ `CLOUDFLARE_API_TOKEN` และ `CLOUDFLARE_ACCOUNT_ID` ตัวเดิมของระบบงานขาย
2. merge PR หรือกด Actions › Deploy LUX FO to Cloudflare › Run workflow
3. เปิดเว็บแอป คนแรกที่เข้าจะได้หน้า **ตั้งค่าระบบครั้งแรก** สร้างบัญชีผู้ดูแลระบบ (IT)
4. เมนู **ผู้ใช้งาน** › เพิ่มพนักงาน ตั้งบทบาท สาขา และรหัสผ่านชั่วคราว (ผู้ใช้ต้องตั้งรหัสใหม่ตอนเข้าครั้งแรก)

## บทบาท
| บทบาท | ทำอะไรได้ |
|---|---|
| พนักงาน FO | ปิดเวรสาขาที่ได้รับสิทธิ์ |
| หัวหน้า FO | ปิดเวร · ตรวจหมายเหตุ · Dashboard |
| ผู้บริหาร / GM | ตรวจหมายเหตุ · Dashboard |
| บัญชี | Dashboard |
| ผู้ดูแลระบบ (IT) | ทุกอย่าง + จัดการผู้ใช้ |

สิทธิ์ตรวจที่เซิร์ฟเวอร์ (`PERM` ใน `src/index.js`) หน้าเว็บแค่ซ่อนเมนูตาม `/api/me`

## Dashboard ผู้บริหาร 4 หมวด
ตามสาขาและกะ · การเงิน (ช่องทางรับชำระจาก Hotel Posting Journal, Settlement EDC) · หมวดตรวจ (A–E) · พนักงาน

## ค่าใช้จ่าย AI อ่านรูป
เรียก Anthropic API ผ่านเซิร์ฟเวอร์เท่านั้น (คีย์ไม่ถึงเครื่องผู้ใช้) จำกัด 400 รูป/คน/วัน รุ่นที่ใช้ตั้งที่ `AI_MODEL` ใน `wrangler.toml`
ดูยอดใช้งานที่ console.anthropic.com › Usage

## นักพัฒนา
- ตัวตรวจเอกสารอยู่ใน `fo-app/js/parse.js` (อ่าน PDF) และ `fo-app/js/checks.js` (กติกา) · หน้าปิดเวร `fo-app/index.html`
- เข้าสู่ระบบ เมนู และตัวเชื่อม API: `fo-app/js/core.js` · Dashboard: `js/dash.js` · ผู้ใช้งาน: `js/users.js`
- ทดสอบ API: `cd fo-worker && npm test` (ใช้ฐานข้อมูลในหน่วยความจำของ Node 22)
- repo เป็นสาธารณะ: ห้ามใส่ไฟล์รายงานจริง รูปเอกสาร หรือรหัสผ่านใน repo
