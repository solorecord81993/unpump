# Unpump Decision Studio

เว็บแอปสำหรับประเมินและจำลองการลด Tank Unpumpable ตั้งแต่ระดับถัง, Material, Plant จนถึงภาพรวมบริษัท โดยใช้ข้อมูลตั้งต้นจาก `tank_data.xlsx` และข้อมูลยอดจ่าย/ช่องจ่ายจาก Loading Bay Analytics

## ความสามารถหลัก

- Executive dashboard เปรียบเทียบ Current baseline กับ Scenario
- เปิด/ปิดถังใน Scenario และเห็นผลต่อ Unpumpable กับ Legal Capacity ทันที
- คำนวณจุด LSLL รายถังจาก NPSH, suction loss, submergence, dead stock, rundown และ instrument/wave margin
- เปรียบเทียบจำนวนปั๊มและงวงจ่ายด้วยแบบจำลองคิว Erlang-C (M/M/c)
- สรุปผลราย Material และราย Plant
- อัปโหลดไฟล์ `tank_data.xlsx` รูปแบบเดิมแบบ Merge/Update หรือ Replace master
- Export ฐานข้อมูลที่ใช้งานกลับเป็น Excel

## สูตร Hydraulic หลัก

```text
NPSHA = (Psurface - Pvapor) / (rho × g) + (ZL - Zpump) - hf
hf_proposed = hf_current × (Q_proposed / Q_current)^2
```

ระดับขั้นต่ำก่อน margin ใช้ค่าที่สูงที่สุดระหว่างข้อจำกัด NPSH, minimum submergence และ dead stock จากนั้นบวก rundown กับ instrument/wave margin เพื่อหา Proposed LSLL

หากไม่มี Strapping factor (L/mm) ระบบสามารถประมาณจาก `Capacity 100% / Full height` และจะแสดงสถานะ Estimate

## ข้อมูลและความเป็นส่วนตัว

ไฟล์ Excel ที่อัปโหลดและ Scenario ถูกประมวลผลและเก็บใน `localStorage` ของเบราว์เซอร์เท่านั้น ไม่มีการส่งข้อมูลไปยัง backend ดังนั้นฐานข้อมูลที่แก้ไขจะเป็นรายอุปกรณ์/รายเบราว์เซอร์ ผู้ใช้ควร Export ไฟล์ไว้เมื่อต้องการสำรองหรือส่งต่อ

การ Merge ใช้ `Plant + Sloc. + Material` เป็น key และยังคงเก็บแถวซ้ำเป็นคนละรายการเพื่อไม่ให้ข้อมูลต้นทางสูญหาย

## การทดสอบ

```bash
node --test tests/core.test.mjs
```

## Deployment

Static web app deploy บน Vercel จาก branch `main`
