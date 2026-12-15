## แชทบอทบริหารหนี้ (เพิ่มเข้า README ของ Debt)

**สิ่งที่เพิ่ม:** ปุ่ม "💬 ถามบอท" มุมขวาล่าง → `index.html` (CSS/HTML/script แชทต่อท้ายไฟล์เดิม ไม่แตะโค้ด Dashboard เดิม) + `Debt-Chat.gs` (Apps Script โปรเจกต์ใหม่ "Debt-Chatbot")

**ความเป็นส่วนตัว:** ข้อมูลอยู่ในเบราว์เซอร์ ส่งให้ Gemini เฉพาะตัวเลขสรุปตามกอง/สาขา/โครงการ/สถานะ ไม่ส่งรหัสลูกหนี้ บ้านเลขที่ หรือรายสัญญา กลุ่มน้อยกว่า 5 รายแสดงเฉพาะจำนวนราย ไม่แสดงยอดเงิน

**เครื่องมือ:** data_info, sum_by (จัดกลุ่ม/จัดอันดับ, include_due), compare (พ.ย. เทียบ ต.ค. แยกสาเหตุ N/U/E/D/X), transitions (เปลี่ยนสถานะ), export_table (Excel/PDF ตารางสรุป)

**ความหมายที่ฝังในบอท:** เดือนนี้ = พ.ย. 2569 (ปิดงวด) เดือนก่อน = ต.ค. 2569; due_price = ธ.ค. 2569 ไม่รวมในหนี้ค้าง; ยอดต้องจ่าย = หนี้ค้าง + due (เดือนนี้เท่านั้น); หนี้ตัวชี้วัด = หนี้อายุเกิน 3 เดือน ยกเว้นรายที่ถูกฟ้องปีก่อน; สถานะว่าง = "ไม่มีสถานะบริหารหนี้"

**เปลี่ยนเดือนครั้งหน้า:** แก้ `CHAT_MONTHS` ใน script แชทของ index.html และข้อความ "พ.ย. 2569 / ต.ค. 2569 / ธ.ค. 2569" ใน `SYSTEM_PROMPT` ของ Debt-Chat.gs แล้ว Deploy New version

**ติดตั้ง:** สร้างโปรเจกต์ Apps Script ใหม่ → วาง Debt-Chat.gs → Script Properties: GEMINI_API_KEY, CHAT_PASSWORD → Run testGemini → Deploy Web app (Execute as Me / Anyone) → วาง URL ที่ `const CHAT_URL=''` ใน index.html
