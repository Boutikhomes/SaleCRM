# Sale Marketing Apps Script

ชุดไฟล์นี้พร้อมเอาขึ้น GitHub และใช้กับ Google Apps Script ผ่าน clasp หรือคัดลอกไฟล์เข้า Apps Script Editor ได้โดยตรง

## Files

- `Code.gs` - server-side Apps Script และ route ของ Web App
- `Index.html` - หน้า Sales & Walk-in Tracking หลัก
- `Dashboard.html` - หน้าแผนขาย & การตลาด
- `Permissions.html` - หน้าจัดการสิทธิ์ Dashboard
- `appsscript.json` - Apps Script manifest

## URLs

หลัง deploy เป็น Web App แล้ว URL หลักจะหน้าตาประมาณนี้:

```text
https://script.google.com/macros/s/{DEPLOYMENT_ID}/exec
```

หน้า Dashboard:

```text
https://script.google.com/macros/s/{DEPLOYMENT_ID}/exec?page=dashboard
```

หน้าจัดการสิทธิ์ Dashboard:

```text
https://script.google.com/macros/s/{DEPLOYMENT_ID}/exec?page=permissions
```

## Permission

วิธีที่แนะนำคือเปิดหน้า `?page=permissions` แล้วใส่รหัสผู้บริหารเพื่อเพิ่ม/ลบอีเมลได้จากหน้าเว็บโดยตรง รายชื่อจะถูกเก็บใน `PropertiesService` ของ Apps Script

ถ้ายังไม่มีอีเมลในระบบเลย Dashboard จะเปิดให้ทุกคนที่เข้า Web App ได้ พอเพิ่มอีเมลแรก ระบบจะล็อกให้เฉพาะอีเมลในรายการเท่านั้น

ถ้าต้องการล็อกรายชื่อถาวรในโค้ดด้วย ให้แก้ใน `Code.gs`:

```js
const DASHBOARD_VIEWERS = [
  "name@company.com"
];
```

รหัสผู้บริหารอยู่ใน `Code.gs`:

```js
const ADMIN_PASSWORD = "Winer@5905576";
```

หมายเหตุ: `Session.getActiveUser().getEmail()` จะคืนค่าอีเมลได้ชัดเจนที่สุดเมื่อใช้งานใน Google Workspace/โดเมนเดียวกัน และตั้ง deployment ให้ผู้ใช้ต้องล็อกอิน

## จุดที่ต้องแก้หลังสร้าง Repo

- `{DEPLOYMENT_ID}` ใน URL: ได้หลัง Deploy เป็น Web App ใน Apps Script
- Permission: เพิ่มอีเมลผ่านหน้า `?page=permissions`
- ถ้าต้องการเปลี่ยนรหัสผู้บริหาร: แก้ `ADMIN_PASSWORD` ใน `Code.gs`

## GitHub + Apps Script Workflow

1. สร้าง repo ใหม่บน GitHub
2. เพิ่มไฟล์ทั้งหมดในโฟลเดอร์นี้เข้า repo
3. ถ้าใช้ clasp ให้รัน `clasp login`, `clasp create --type webapp` หรือผูกกับโปรเจกต์เดิมด้วย `.clasp.json`
4. Push ไฟล์ขึ้น Apps Script ด้วย `clasp push`
5. Deploy เป็น Web App จาก Apps Script
