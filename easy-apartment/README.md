# Easy Apartment (prototype)

แอปบริหารห้องเช่า โรงแรม และ Airbnb — สำเนาแรกที่แยกออกมาจากระบบวิไลเพลส
ระบบวิไลเพลสเดิม (`../Code.gs`, `../index.html`) ไม่ถูกแก้ไข ลูกค้าใช้งานต่อได้ตามปกติ

## ต่างจากวิไลเพลสอย่างไร

- เปลี่ยนชื่อแบรนด์เป็น Easy Apartment ทั้งหน้าแอปและใบแจ้งหนี้
- ชื่อที่พัก ที่อยู่ เบอร์โทร ชื่อบัญชี และอักษรนำหน้าเลขเอกสาร อ่านจากชีต `ตั้งค่า` (ไม่ hard-code แล้ว)
- QR PromptPay สร้างจาก `promptpay_id` ในชีต `ตั้งค่า` และฝังยอดค้างของบิล (ผ่าน promptpay.io)
- ไม่มีข้อมูลผู้เช่าจริง ใช้ห้องตัวอย่าง 6 ห้อง (รายเดือน 3, รายวัน 2, Airbnb 1)

## ติดตั้ง

1. สร้าง Google Sheets ใหม่ → Extensions → Apps Script
2. วางไฟล์ `Code.gs` และสร้างไฟล์ HTML ชื่อ `index` แล้ววาง `index.html`
3. รันฟังก์ชัน `setupEasyApartment` หนึ่งครั้ง
4. กรอก `property_name`, `property_phone`, `property_address`, `promptpay_id`, `account_name` ในชีต `ตั้งค่า`
5. Deploy → New deployment → Web app

ฟีเจอร์ห้องรายวัน/โรงแรม/Airbnb (จองตามวัน, ปฏิทิน, ซิงก์ Airbnb) ยังไม่ได้ทำ ดู requirement doc
