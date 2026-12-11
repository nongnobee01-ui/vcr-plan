# Coach API (Google Apps Script)

Backend สำหรับ "ส่งการบ้านให้โค้ช" ของหน้า vcr-plan
- `Code.gs` — API (`doPost`: submit / feedback) + ฟังก์ชันแดชบอร์ดโค้ช
- `Dashboard.html` — หน้าแดชบอร์ดโค้ช (เปิดได้เฉพาะเจ้าของสคริปต์)

ติดตั้ง: สร้างโปรเจกต์ Apps Script → วางไฟล์ทั้งสอง → รัน `setup` → Deploy เป็น Web app (Execute as: Me, Who has access: Anyone) → นำ URL /exec ไปใส่ `COACH_API` ใน index.html
