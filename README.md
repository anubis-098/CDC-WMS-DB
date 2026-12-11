# CJ WMS Dashboard

CJ WMS Dashboard คือเว็บแสดงข้อมูลสถานะงานในคลังสินค้า CJ Logistics สำหรับติดตามงานหลักในคลังสินค้า ได้แก่

1. Inbound
2. Pick
3. Outbound

ระบบถูกออกแบบให้ User สามารถอัปโหลดไฟล์ Excel `.xlsx` เพื่อให้ระบบอ่านข้อมูลและนำไปแสดงผลบน Dashboard ได้ โดยมี 2 รูปแบบการใช้งานหลัก

- TV Display Mode: ใช้แสดงผลบน Samsung Smart TV / Kiosk Mode
- PC Admin Mode: ใช้สำหรับอัปโหลดไฟล์, ตั้งค่า Dashboard, และ Custom Layout โดยต้อง Login ก่อนใช้งาน

---

## Tech Stack

### Frontend

- React + Vite
- ApexCharts
- TailwindCSS

### Backend

- FastAPI
- Python
- Pandas / OpenPyXL สำหรับอ่านไฟล์ Excel

### Database

- MySQL

### Container

- Docker Compose
- ยังไม่ใช้ในช่วงแรก แต่เตรียมโครงสร้างไว้สำหรับอนาคต

### Target Display

- Samsung Smart TV
- Kiosk Mode
- Browser Full Screen

---

## Main Features

### 1. Excel Upload

User สามารถอัปโหลดไฟล์ Excel `.xlsx` ผ่านหน้าเว็บ

ระบบจะอ่านข้อมูลจากไฟล์ Excel และแยกข้อมูลตามหมวดงาน เช่น

- Inbound
- Pick
- Outbound

ข้อมูลที่อ่านได้จะถูกบันทึกลง MySQL เพื่อใช้แสดงผลบน Dashboard

---

### 2. Dashboard Display

Dashboard แสดงภาพรวมสถานะงานในคลังสินค้า เช่น

- จำนวนงานทั้งหมด
- จำนวนงานที่เสร็จแล้ว
- จำนวนงานคงค้าง
- เปอร์เซ็นต์ความคืบหน้า
- สถานะตามช่วงเวลา
- กราฟเปรียบเทียบ Inbound / Pick / Outbound

---

### 3. TV Display Mode

หน้าจอสำหรับ Samsung Smart TV จะเน้น

- ตัวอักษรใหญ่
- สีชัดเจน
- อ่านง่ายจากระยะไกล
- Auto Refresh
- Full Screen
- ไม่ต้อง Login
- ใช้ URL เฉพาะสำหรับเปิดบน TV

ตัวอย่าง URL:

```txt
http://server-ip:8000/tv
```

## Central Excel folder (upload from the web)

SMB (TCP 445) is blocked from the user VLAN, so users can no longer copy files into `\\10.84.194.51\CJWMSDashboard`. The dashboard page is now the way in: the folder lives on the dashboard server itself, and users upload into it over the same HTTPS port they already use to open the dashboard.

1. Open the dashboard, click **Settings**, then **Unlock** and enter the Edit PIN.
2. Drop an `.xlsx` file on **Central Excel folder** (or click it to choose a file).
3. The backend checks that the file is a real workbook, saves it into the central folder, and loads it into the dashboard right away. TVs refresh by themselves.

A file with the same name as one already in the folder is first copied to `_history\<time>_<name>.xlsx` (the newest 30 are kept). The PIN unlock lasts up to 8 hours and locks again 10 seconds after Settings and Edit mode are closed. Five wrong PINs from one address block that address for 15 minutes.

Server set-up (Docker, `.env` next to `docker-compose.yml`):

```env
FILE_SERVER_SYNC_ENABLED=true
FILE_SERVER_PATH=/smd
FILE_SERVER_HOST_PATH=./IMPORTAN_DO_NOT_DELETE/CJWMSDashboard
FILE_SERVER_MIRROR_URL=
EDIT_MODE_PIN=<your 4-digit PIN>
```

`FILE_SERVER_HOST_PATH` mounts the central folder into the backend directly, so `scripts/smd-mirror-service.py` is no longer needed; stop it and leave `FILE_SERVER_MIRROR_URL` empty (uploads are refused while it is set). Every change (upload, replace, delete, sync, layout save, sheet switch, settings) now requires the PIN token; reading data for the TV stays open.

### Automatic upload from a user PC

To send the newest Excel every 30 minutes without anyone uploading by hand, install `CJWmsAgent.exe` from `client-agent/` on a PC that stays on. It uses the same URL as the dashboard, so no new firewall port is needed. Build, signing and setup steps (Thai) are in `client-agent/README.md`.

## Automatic Excel sync from SMD File Server

The Backend can keep one managed Excel upload synchronized with the newest `.xlsx` file in a directory. Widgets keep using the same upload ID when the source file changes.

```env
FILE_SERVER_SYNC_ENABLED=true
FILE_SERVER_PATH=\\10.84.194.51\CJWMSDashboard
FILE_SERVER_SYNC_SECONDS=1800
FILE_SERVER_MAX_FILE_MB=25
```

The Windows account running the Backend must have read permission on the UNC share. When the Backend runs in a Linux Docker container, mount the SMB share on the Docker host and set `FILE_SERVER_PATH` to that mounted container path, such as `/smd`. Do not put File Server credentials in Git.

The **Sync latest Excel now** button forces a fresh copy and import even when the filename, size, and modification time are unchanged. It preserves the managed upload ID, clears the Excel cache, updates the last successful sync time, and refreshes connected widgets. Scheduled syncs still skip unchanged files. When using `scripts/smd-mirror-service.py`, update and restart that service together with the backend so manual sync also forces a fresh copy from the share.
