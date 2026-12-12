# CJ WMS Excel Agent (โปรแกรมลูกข่าย)

โปรแกรมที่ทำงานเบื้องหลังบนเครื่อง Client: อ่านไฟล์ `.xlsx` ล่าสุดในโฟลเดอร์ที่เลือก แล้วส่งไปยัง Dashboard ตามรอบเวลาที่ตั้งไว้ (ค่าเริ่มต้นทุก 30 นาที) แสดงเป็นไอคอนข้างนาฬิกา ดับเบิลคลิกเพื่อเปิดหน้าตั้งค่า

| สีไอคอน | ความหมาย |
|---|---|
| เขียว | ส่งสำเร็จ หรือไฟล์ยังไม่เปลี่ยน |
| น้ำเงิน | กำลังส่ง |
| ส้ม | ยังไม่ได้ตั้งค่า หรือรอไฟล์บันทึกเสร็จ |
| แดง | ผิดพลาด (มีแจ้งเตือนเด้งขึ้นมา และดูรายละเอียดได้ใน log) |

## ⚠️ ก่อนติดตั้ง: ต้องให้ IT อนุญาตไฟล์ .exe
ตอนทดสอบบนเครื่อง CJLHDCNB023 ซอฟต์แวร์ความปลอดภัยขององค์กรบล็อก `CJWmsAgent.exe` หลังจากโปรแกรมทำงานไปหนึ่งรอบ และหลังจากนั้นทุกไฟล์ที่ build ใหม่ก็ถูกบล็อกด้วย เพราะเป็น exe ที่ไม่มีลายเซ็นดิจิทัล และอ่านไฟล์แล้วส่งออกไปทางเครือข่าย เครื่อง Client น่าจะเจอแบบเดียวกัน ต้องขอให้ IT ทำอย่างใดอย่างหนึ่ง:
- เซ็นไฟล์ด้วยใบรับรอง code signing ขององค์กร (ดีที่สุด) หรือ
- เพิ่มไฟล์ (hash หรือ path) เข้า allow list ของ endpoint protection

ถ้าทำไม่ได้ ระหว่างนี้ให้ใช้การอัปโหลดผ่านหน้าเว็บ Dashboard (Settings → Central Excel folder) ไปก่อน

## เซ็นไฟล์ด้วยใบรับรองที่สร้างเอง (กรณีมีเครื่อง Client เครื่องเดียว)
ทำทุกขั้นบน**เครื่อง Client เครื่องที่จะรันโปรแกรม** ด้วยบัญชี Windows ที่จะใช้งาน private key จะอยู่ในเครื่องนั้นเท่านั้นและ export ออกไม่ได้

```powershell
cd C:\CJWMSAgent\client-agent
# 1) สร้างใบรับรองสำหรับเซ็นโค้ด (อายุ 3 ปี) แล้วจดค่า thumbprint ไว้
powershell -ExecutionPolicy Bypass -File .\new-signing-cert.ps1
# 2) เปิด PowerShell แบบ Run as Administrator แล้วติดตั้งให้เครื่องนี้เชื่อถือใบรับรอง
powershell -ExecutionPolicy Bypass -File .\trust-signing-cert.ps1 -CerPath .\CJWmsAgent-signing.cer
# 3) กลับมาที่ PowerShell ปกติ แล้ว build พร้อมเซ็นในขั้นตอนเดียว
powershell -ExecutionPolicy Bypass -File .\build.ps1 -SigningThumbprint <thumbprint>
```

ข้อ 3 ต้องขึ้น `Signature status on this computer: Valid` ตรวจซ้ำได้ด้วย `Get-AuthenticodeSignature .\dist\CJWmsAgent.exe`

- **อาจยังโดนบล็อก:** ใบรับรองทำให้ Windows เชื่อถือลายเซ็น แต่ endpoint protection บางยี่ห้อตัดสินจาก allow list ของตัวเอง ถ้ายังโดนบล็อก ต้องให้ IT เพิ่มไฟล์หรือ publisher นี้เข้า allow list
- **เมื่อใบรับรองหมดอายุ:** ลายเซ็นที่ไม่มี timestamp จะใช้ไม่ได้ ให้รันข้อ 1–3 ใหม่ หรือใส่ `-TimestampServer` ตอน build ถ้าเครื่องออกอินเทอร์เน็ตได้
- **ยกเลิกการเชื่อถือ:** รัน `trust-signing-cert.ps1 -CerPath ... -Remove` ด้วยสิทธิ์ Administrator
- **ความปลอดภัย:** สคริปต์ยอมติดตั้งเฉพาะใบรับรองที่ใช้เซ็นโค้ดได้อย่างเดียว อย่านำ `.cer` ไปติดตั้งในเครื่องอื่นโดยไม่จำเป็น

## Build (ไม่ต้องติดตั้ง SDK)
ใช้ C# compiler ที่มากับ Windows (.NET Framework 4.x) IT ตรวจ source ใน `src/` แล้ว build เองบนเครื่องได้:
```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1     # ได้ไฟล์ dist\CJWmsAgent.exe
```

## ตั้งค่าฝั่ง Server
ใส่ `FRONTEND_PORT`, `FILE_SERVER_SYNC_ENABLED=true`, `AGENT_API_KEY` และ `AGENT_ALLOWED_IPS` ใน `.env` ข้าง `docker-compose.yml` (ตัวอย่างและวิธีสร้าง key อยู่ใน `.env.example`) แล้วสั่ง `docker compose up -d`
ถ้าจะใช้ `https://` ให้ตั้ง HTTPS ตามหัวข้อ HTTPS ใน README หลักก่อน

## ติดตั้งที่เครื่อง Client
0. **เตรียมไฟล์ Root CA ของ server:** โปรแกรมตรวจใบรับรองตามมาตรฐาน Windows อย่างเดียว ไม่มีการข้ามหรือ pin เอง
   - วาง `hdc-root-ca.cer` (คัดลอกจาก `D:\HDC-Certificates` บน server **เฉพาะไฟล์ .cer ห้ามคัดลอกไฟล์ .key**) ไว้ในโฟลเดอร์ `client-agent\` ก่อน build แล้ว `build.ps1` จะใส่ไฟล์นี้ใน `dist\` ให้เอง ไฟล์ `.cer` ไม่ถูก commit
   - ใบรับรอง HTTPS ของ server (`certs\server.crt`) ต้องออกจาก Root CA นี้ และมี IP ที่ใช้เชื่อมต่อ (เช่น `10.84.185.1`) ในช่อง Subject Alternative Name
   - ทดสอบด้วยการเปิด `https://10.84.185.1:8085` ใน Edge หลังติดตั้ง ต้องไม่มีคำเตือนเรื่องใบรับรอง
1. คัดลอก**ทั้งโฟลเดอร์ `dist\`** จากเครื่องที่ build ไปไว้ที่ `C:\CJWMSAgent\` (`build.ps1` ใส่ไฟล์ที่ต้องใช้ไว้ให้ครบแล้ว: `CJWmsAgent.exe`, `CJWmsAgent-signing.cer`, `hdc-root-ca.cer`, `trust-signing-cert.ps1`, `trust-server-cert.ps1`, `install-trust-cert.bat`, `install-startup-task.bat`)
   - ดับเบิลคลิก **`install-trust-cert.bat`** แล้วกด Yes ที่หน้าต่างขอสิทธิ์ Administrator ติดตั้ง 2 อย่างในครั้งเดียว (ไฟล์ไหนไม่มีในโฟลเดอร์จะข้ามไป):
     1. `CJWmsAgent-signing.cer`: เครื่องเชื่อถือลายเซ็นของโปรแกรม (ลง Root และ Trusted Publishers)
     2. `hdc-root-ca.cer`: เครื่องเชื่อถือ HTTPS ของ server (ลง Trusted Root Certification Authorities) สคริปต์ยอมติดตั้งเฉพาะใบที่เป็น Root CA และไม่มี private key
   - ถอนทั้งสองใบด้วย `install-trust-cert.bat remove`
   - เปิด `CJWmsAgent.exe` หน้าตั้งค่าจะขึ้นมาเองในครั้งแรก
2. กรอกค่าในหน้าตั้งค่า:
   - **Server address**: เช่น `https://10.84.185.1:8085` (เปลี่ยนเป็น IP หรือ port อื่นได้ทุกเมื่อ)
   - **Excel folder**: กด Browse เลือกโฟลเดอร์ที่เก็บ Excel
   - **Agent key**: ค่า `AGENT_API_KEY` จาก server เก็บแบบเข้ารหัสด้วย DPAPI อ่านได้เฉพาะบัญชี Windows นี้
   - **Send every**: รอบเวลาส่ง (5–240 นาที)
3. กด **Test connection** ต้องขึ้น `OK: server reached and agent key accepted.` ถ้าขึ้นว่า Windows ไม่เชื่อถือใบรับรอง ให้กลับไปทำข้อ 0
4. กด **Save**

### ให้โปรแกรมเริ่มทำงานเอง (Task Scheduler)
โปรแกรมไม่ได้ตั้งค่าให้ตัวเองเริ่มทำงานพร้อม Windows ใช้ Task Scheduler แทน

**แบบ A (แนะนำ): เปิดไอคอนใน tray ทุกครั้งที่ผู้ใช้ sign in**
- sign in ด้วย**บัญชีเดียวกับที่กรอกค่าในหน้าตั้งค่า** (key ผูกกับบัญชีนั้น) แล้วดับเบิลคลิก **`install-startup-task.bat`**
- กด Yes ที่หน้าต่างขอสิทธิ์ Administrator แล้วตรวจชื่อบัญชีที่ขึ้น กด `Y`
- ถ้ากรอกรหัส admin ของบัญชีอื่นตอนขอสิทธิ์ งานก็ยังผูกกับบัญชีที่ดับเบิลคลิก ไม่ใช่บัญชี admin
- งานไม่มีเวลาหมด (ค่าปกติของ Task Scheduler จะหยุดโปรแกรมหลัง 72 ชั่วโมง) และทำงานแม้ใช้แบตเตอรี่
- ลบงานด้วย `install-startup-task.bat remove`

**แบบ B: ส่งทุก 30 นาทีแม้ไม่มีใคร sign in** (ไม่มีไอคอน ระบบจะถามรหัสผ่านของบัญชี) ใช้ PowerShell แบบ Administrator:
```powershell
schtasks /Create /F /TN "CJ WMS Excel Agent" /SC MINUTE /MO 30 /RU "$env:USERDOMAIN\$env:USERNAME" /RP * `
  /TR "\"C:\CJWMSAgent\CJWmsAgent.exe\" --once"
```
ใช้ทั้ง A และ B พร้อมกันได้ เพราะโปรแกรมกันไม่ให้ส่งซ้อนกันอยู่แล้ว

## ที่เก็บข้อมูล
`%LOCALAPPDATA%\CJWmsAgent\`: `config.json` (ตั้งค่า), `state.json` (ไฟล์ที่ส่งล่าสุด), `agent.log` (ประวัติ เกิน 1 MB จะย้ายไปเป็น `.old`)
