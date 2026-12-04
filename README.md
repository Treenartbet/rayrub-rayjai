# แอพรายรับ-รายจ่าย

แอพบันทึกรายรับรายจ่ายรายเดือน หน้าตาตามชีต "รายรับ-รายจ่าย"

## ดาวน์โหลดไปติดตั้ง (Android)
ไปที่หน้า **Releases → latest** แล้วดาวน์โหลด `rayrub-rayjai.apk`

## เปิดเป็นเว็บ
https://treenartbet.github.io/rayrub-rayjai/

## โครงสร้าง
- `www/` ตัวแอพ (ไฟล์ index.html ไฟล์เดียว) + ไอคอน + ไฟล์สำหรับใช้ออฟไลน์
- `android-icons/` ไอคอนแอพ Android
- `capacitor.config.json` ตั้งค่าแอพ Android (Capacitor)
- `.github/workflows/build.yml` ทุกครั้งที่ push เข้า main GitHub จะสร้าง APK และอัปเดตเว็บให้อัตโนมัติ

## แก้แอพ
แก้ `www/index.html` แล้ว push ขึ้น main รอประมาณ 5–10 นาที APK ตัวใหม่จะอยู่ใน Releases → latest

## กุญแจเซ็นแอพ
`signing/debug.keystore` ใช้เซ็น APK ทุกเวอร์ชันด้วยกุญแจเดียวกัน เพื่อให้ติดตั้งทับของเดิมได้โดยข้อมูลไม่หาย ห้ามลบไฟล์นี้
