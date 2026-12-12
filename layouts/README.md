# Layouts

`dry-operation-dashboard.json` คือ layout ของ Dashboard สำหรับไฟล์ **Performance for dry operation** (ตำแหน่ง cell ตามไฟล์เดือน December 2026) มี 5 หน้า:

| หน้า | เนื้อหา |
|---|---|
| Overview | Performance Dry (Plan / Pending), KPI ของ Receiving / Picking / Loading, Full/Half, Boom, Infeed, Non Con, ASRS, Productivity เทียบ Target |
| Receiving | รับสินค้ารายชั่วโมงเทียบ Plan, Productivity, ตารางตามกะ, สัดส่วนตามประเภท |
| Pick | Pick รายชั่วโมงเทียบ Plan, Productivity ตามประเภท, ตารางตามกะ |
| Loading | Case ที่โหลดรายชั่วโมง (PL / LL), สถานะการโหลด, ตารางตามกะ, Productivity |
| Hourly Flow | รับ → Pick → โหลด รายชั่วโมง, Pallet on floor, จำนวนรถที่โหลด |

Widget ทุกตัวใช้ฟอนต์ Sarabun และผูกกับไฟล์ Excel ที่ Server sync อยู่ ส่วน sheet ระบบเลือกตามวันที่ให้เอง

## อัปเดตเครื่อง Server (แนะนำ)
ดับเบิลคลิก `layouts\update-dashboard.bat` บนเครื่อง Server ทำให้ครบในครั้งเดียว:
1. ตรวจว่าไม่มีไฟล์จาก git ถูกแก้บน server (ถ้ามีจะหยุดก่อน ไม่ทับไฟล์)
2. ตรวจว่ามีใบรับรอง HTTPS ใน `certs\` (ถ้าไม่มีจะเตือนว่าเว็บจะเปิดเป็น HTTP)
3. `git pull` แล้ว `docker compose up -d --build` และรอจน backend พร้อม
4. ถามว่าจะนำเข้า layout ใหม่ไหม (กด N เพื่อใช้ layout ที่อยู่บนจอตอนนี้ต่อ)

`.env`, `certs\` (ใบรับรอง HTTPS) และโฟลเดอร์ Excel ไม่อยู่ใน git จึงไม่ถูกแก้หรือลบตอนอัปเดต

## นำเข้าเฉพาะ Layout
1. ต้องมีไฟล์ Excel ในโฟลเดอร์กลางและ sync แล้วอย่างน้อย 1 ครั้ง (หน้าเว็บ Settings ต้องเห็นชื่อไฟล์)
2. ดับเบิลคลิก `layouts\import-layout.bat` บนเครื่อง Server แล้วใส่ Edit PIN
   หรือรันเอง: `powershell -ExecutionPolicy Bypass -File layouts\import-layout.ps1`

สคริปต์สำรอง layout ปัจจุบันไว้ที่ `layouts\backup-<วันเวลา>.json` ก่อนทุกครั้ง (ไฟล์สำรองไม่ถูก commit) ถ้าต้องการย้อนกลับ:
```powershell
powershell -ExecutionPolicy Bypass -File layouts\import-layout.ps1 -LayoutFile layouts\backup-20261211-223000.json
```
สคริปต์คุยกับ backend ที่ `http://127.0.0.1:8000` จึงต้องรันบนเครื่อง Server เท่านั้น (เปลี่ยนได้ด้วย `-ApiBase`)
