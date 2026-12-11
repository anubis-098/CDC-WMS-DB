# CJ WMS Dashboard

หน้าจอ Dashboard สำหรับคลังสินค้า CJ Logistics แสดงบนจอ TV (Samsung Smart TV / Kiosk) โดยอ่านข้อมูลจากไฟล์ Excel `.xlsx`

- **หน้าเดียว:** เปิด `/` ใช้ได้ทั้งจอ TV และ PC การแก้ layout และการจัดการไฟล์ต้องใส่ Edit PIN
- **ข้อมูล Excel:** ไฟล์ล่าสุดในโฟลเดอร์กลางบนเครื่อง Server เป็นข้อมูลของ Dashboard ส่งไฟล์เข้าได้ 2 ทาง:
  - อัปโหลดผ่านหน้าเว็บ (Settings → ปลดล็อกด้วย PIN → Central folder)
  - ให้โปรแกรม `CJWmsAgent.exe` บนเครื่อง User ส่งให้อัตโนมัติ (ดู [`client-agent/README.md`](client-agent/README.md))

## โครงสร้าง
| โฟลเดอร์ | เนื้อหา |
|---|---|
| `frontend/` | React + Vite + Tailwind + ApexCharts, ให้บริการด้วย nginx (`frontend/nginx/`) |
| `backend/` | FastAPI + SQLAlchemy อ่าน Excel ด้วย openpyxl/pandas |
| `database/init.sql` | ตารางของ MySQL 8.4 (`app_settings` เก็บ layout, `excel_uploads` เก็บไฟล์) |
| `client-agent/` | โปรแกรมลูกข่ายส่ง Excel อัตโนมัติ (C#, build ด้วย compiler ที่มากับ Windows) |
| `certs/` | ใบรับรอง HTTPS ของ nginx (ไม่ถูก commit) |
| `IMPORTAN_DO_NOT_DELETE/CJWMSDashboard` | โฟลเดอร์กลางของ Excel (ตั้งด้วย `FILE_SERVER_HOST_PATH`) |

## ติดตั้งบนเครื่อง Server
```powershell
copy .env.example .env      # แก้ค่าใน .env
docker compose up -d --build
```
เปิด `http(s)://<server-ip>:<FRONTEND_PORT>` จากเครื่องอื่น ส่วน backend (8000) และ MySQL (3306) เปิดให้เฉพาะเครื่อง Server เองเท่านั้น

## HTTPS
nginx เปิด HTTPS เองเมื่อเจอไฟล์ใบรับรองใน `certs/` ถ้าไม่มีจะทำงานเป็น HTTP ตามเดิม ใช้ port เดียวกัน (`FRONTEND_PORT`) และถ้าพิมพ์ `http://` จะถูกส่งต่อไป `https://` ให้เอง

1. วางไฟล์ใน `certs/`:
   - `server.crt`: ใบรับรองแบบ PEM ถ้าออกโดย intermediate CA ให้ต่อใบ intermediate ไว้ท้ายไฟล์
   - `server.key`: private key แบบ PEM ที่ไม่มีรหัสผ่าน
2. ถ้ามีแต่ไฟล์ `.pfx` แปลงได้ด้วย (ระบบถามรหัสผ่านของ `.pfx`):
   ```powershell
   docker run --rm -it -v "${PWD}\certs:/certs" alpine/openssl pkcs12 -in /certs/server.pfx -nokeys -out /certs/server.crt
   docker run --rm -it -v "${PWD}\certs:/certs" alpine/openssl pkcs12 -in /certs/server.pfx -nocerts -nodes -out /certs/server.key
   ```
3. `docker compose up -d frontend` แล้วตรวจด้วย `docker compose logs frontend` ต้องเห็น `cj-wms: HTTPS on`
4. ตั้ง `HTTPS_REQUIRED=true` ใน `.env` เมื่อใช้งานจริง ระบบจะไม่ยอมเปิดเป็น HTTP ถ้าไฟล์ใบรับรองหาย

ใบรับรองต้องมี IP หรือชื่อที่ใช้เปิดเว็บ (เช่น `10.84.185.1`) ในช่อง Subject Alternative Name และทุกเครื่องที่เปิดเว็บ (PC, จอ TV, เครื่องที่รัน agent) ต้องเชื่อถือ CA ที่ออกใบนี้ ไม่อย่างนั้นเบราว์เซอร์จะขึ้นคำเตือน และ agent จะเชื่อมต่อไม่ได้

## ความปลอดภัย
- **ทุกการแก้ไขต้องใช้ PIN:** อัปโหลด, แทนที่, ลบ, sync, บันทึก layout และเปลี่ยน sheet ต้องใช้ token จาก Edit PIN (อายุ 8 ชั่วโมง) ส่วนการอ่านข้อมูลสำหรับจอ TV ไม่ต้องใช้
- **ล็อกเมื่อใส่ PIN ผิด:** ผิด 5 ครั้งจาก IP เดียว ล็อก IP นั้น 15 นาที
- **สำรองไฟล์ชื่อซ้ำ:** ไฟล์ชื่อซ้ำในโฟลเดอร์กลางถูกสำรองไว้ที่ `_history` ก่อน เก็บไว้ล่าสุด 30 ไฟล์
- **Agent ใช้ key แยก:** ใช้ `AGENT_API_KEY` (จำกัด IP ได้ด้วย `AGENT_ALLOWED_IPS`) ส่งได้แค่ไฟล์ Excel แก้ layout ไม่ได้

## ทดสอบ
```powershell
cd backend; python -m unittest test_central_folder_upload test_file_server_force_sync
cd ..\frontend; npx tsc --noEmit
```
