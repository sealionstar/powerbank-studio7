# 🔋 Power Bank Challenge · Studio7

Dashboard ไล่ยอด **%ATT Power Bank** ทั้งบริษัท (เป้า 10%) และยอดเงิน Power Bank รวม (เป้า ฿6M) เดือน ธ.ค. 2569
แบ่งตามโครงสร้างทีม RM → AM → สาขา (จาก `data/zoning.csv` ชุดเดียวกับระบบ Trade-in)
+ Incentive AM ฿1,500 เมื่อ %ATT ทั้งเดือนของ AM ถึง 10%

## อัปเดตยอดทุกวัน
1. เปิด repo บน GitHub → โฟลเดอร์ `data/sales/`
2. **Add file → Upload files** → ลากไฟล์ Excel ยอดขายรายวันทั้งบริษัท (.xlsx) ใส่ → Commit
   (จะวางไฟล์เดียวทั้งเดือน หรือหลายไฟล์รายวันก็ได้ ระบบรวมให้และตัดแถวซ้ำ)
3. GitHub Actions จะสร้าง `data.json` ใหม่อัตโนมัติ (~1 นาที) → หน้าเว็บอัปเดตเอง

## หลักการนับ (ตรง Sealions Dashboard)
- **เครื่อง iPhone** = Category (Name) = iPhone และราคาขายตามบิลต่อแถว ≥ 5,000 บาท
- **Power Bank** = Category / Sub Category มีคำว่า "power bank" หรือชื่อสินค้ามี "powerbank" / "แบตสำรอง"
- **%ATT** = ชิ้น Power Bank ÷ เครื่อง iPhone × 100
- **ยอดเงิน** = ราคาขายตามบิลของแถว Power Bank

## ปรับเป้า / เดือน
แก้ไฟล์ `config.json` (เดือน, เป้า %ATT, เป้ายอดเงิน, Incentive AM)

## ไฟล์
- `index.html` หน้า Dashboard
- `scripts/build.py` แปลงไฟล์ยอดขาย → `data.json`
- `data/zoning.csv` โครงสร้างทีม (ID, Name, RM, AM, Channel)
