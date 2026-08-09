# Fleet Ops Dashboard — Truck Day Performance

Dashboard แสดงผล %TA, %TU และ Var. รายได้ (Act./Plan) จากไฟล์ `Truck-day.xlsx`
พร้อมตัวกรอง เดือน/ปี, truck_size_id, กิจการ, ภาค, แผนก, โรงงาน และผู้รับเหมา

## โครงสร้างไฟล์

```
truck-dashboard/
├── index.html      ← ตัวแดชบอร์ด (ข้อมูลฝังอยู่ในไฟล์นี้แล้ว) เปิดไฟล์นี้ไฟล์เดียวเพื่อดูผล
├── Truck-day.xlsx  ← ไฟล์ต้นฉบับ (เก็บไว้อ้างอิง / อัปเดตข้อมูล)
└── README.md
```

`index.html` เป็นไฟล์เดี่ยวจบในตัว (ข้อมูลทั้งหมดฝังอยู่ในไฟล์ ไม่ได้แยกเป็น data.js
หรือใช้ fetch โหลดไฟล์ภายนอก) จึงเปิดได้ทันทีด้วยการดับเบิลคลิก ไม่ต้องมี web server
ไม่มีปัญหา CORS และใช้งานได้แน่นอนไม่ว่าจะเปิดแบบ `file://`, อัปโหลดขึ้น GitHub Pages,
หรือแชร์ไฟล์เดี่ยว ๆ ให้คนอื่นเปิดดู

## วิธีใช้งานบน GitHub

1. สร้าง repository ใหม่ (หรือโฟลเดอร์ย่อยในโปรเจกต์เดิม) แล้วอัปโหลดไฟล์ทั้ง 4 ไฟล์ในโฟลเดอร์นี้ขึ้นไปด้วยกัน
2. เปิดใช้งาน **GitHub Pages**: ไปที่ Settings → Pages → Branch เลือก `main` และโฟลเดอร์ที่เก็บไฟล์ (เช่น `/` หรือ `/truck-dashboard`) → Save
3. รอสักครู่ GitHub จะให้ลิงก์ เช่น `https://<username>.github.io/<repo>/` — เปิดลิงก์นี้เพื่อดูแดชบอร์ดออนไลน์ แชร์ให้ทีมได้ทันที
4. หรือถ้าต้องการใช้งานแบบออฟไลน์/ในเครื่อง เพียง `git clone` แล้วดับเบิลคลิกไฟล์ `index.html`

## วิธีอัปเดตข้อมูลเมื่อมีไฟล์ Excel ใหม่

ข้อมูลฝังอยู่ใน `index.html` เอง (ในบรรทัด `const TRUCK_DATA=[...]` ใกล้ต้นไฟล์)
เบราว์เซอร์อ่าน `.xlsx` ตรง ๆ ไม่ได้ ดังนั้นทุกครั้งที่ `Truck-day.xlsx` มีข้อมูลใหม่
ต้องรันสคริปต์ Python นี้เพื่อสร้างก้อนข้อมูลใหม่ แล้วนำไปแทนที่บรรทัด `const TRUCK_DATA=...;`
เดิมใน `index.html`:

```python
import openpyxl, json

wb = openpyxl.load_workbook('Truck-day.xlsx', data_only=True)
ws = wb['Sheet1']
rows = list(ws.iter_rows(min_row=2, values_only=True))

out = []
for r in rows:
    (division, kijkarn, vendor_id, vendor, truck_no, truck_size, month, year,
     yod_prod, trip, work_day, revenue, phak, dept, factory, ta, tu, var_rev,
     total_workday, plan_ta, plan_rev) = r
    out.append({
        'kj': kijkarn, 'vd': vendor, 'tn': str(truck_no), 'ts': truck_size,
        'mo': str(month).zfill(2), 'yr': str(year),
        'prod': round(float(yod_prod), 2), 'trip': int(trip), 'wd': int(work_day),
        'rev': round(float(revenue), 2), 'ph': phak, 'dp': dept, 'fc': factory,
        'ta': round(float(ta), 4), 'tu': round(float(tu), 4), 'var': round(float(var_rev), 2),
        'twd': int(total_workday), 'pta': int(plan_ta), 'prev': int(plan_rev),
    })

# พิมพ์บรรทัดนี้ออกมา แล้วคัดลอกไปแทนที่ "const TRUCK_DATA=...;" ตัวเดิมใน index.html
print('const TRUCK_DATA=' + json.dumps(out, ensure_ascii=False, separators=(',', ':')) + ';')
```

หมายเหตุ: สคริปต์นี้อ่านข้อมูลตามลำดับคอลัมน์เดิมของ `Truck-day.xlsx`
(21 คอลัมน์ เริ่มจาก `division` ถึง `Plan รายได้ (บาท/เดือน)`) — ถ้ามีการเพิ่ม/ลบ/สลับคอลัมน์
ต้องปรับลำดับตัวแปรในบรรทัด `for r in rows:` ให้ตรงกันด้วย

ถ้าอัปเดตข้อมูลบ่อย แจ้งได้ครับ จะจัดให้ `index.html` แยกโหลดจากไฟล์ `data.js`
ภายนอกแทน (สลับกลับได้ง่าย) เพื่อให้แก้ข้อมูลได้โดยไม่ต้องแตะไฟล์หลัก — แต่ต้องรันผ่าน
web server เท่านั้น (เช่น GitHub Pages หรือ `python -m http.server`) เพราะเปิดแบบ `file://`
เดี่ยว ๆ จะโหลดไฟล์แยกไม่ได้เนื่องจากข้อจำกัด CORS ของเบราว์เซอร์

## นิยามตัวชี้วัดในตาราง/กราฟ

| ตัวชี้วัด | สูตร | ความหมาย |
|---|---|---|
| **%TA** | `work_day ÷ วันทำงาน(ทั้งเดือน)` | Truck Availability — สัดส่วนวันที่รถวิ่งงานจริง เทียบวันทำงานทั้งหมดในเดือน |
| **%TU** | `ยอดผลิต(คิว) ÷ Plan TA(คิว/เดือน)` | Target Utilization — ผลผลิตจริงเทียบเป้าหมายที่วางแผนไว้ |
| **Var. รายได้ (Act./Plan)** | `รายได้(บาท) − Plan รายได้(บาท/เดือน)` | ผลต่างรายได้จริงเทียบแผน (บวก = เกินแผน, ลบ = ต่ำกว่าแผน) |

ค่าทั้งหมดคำนวณไว้แล้วในไฟล์ Excel ต้นฉบับ — `data.js` เพียงคัดลอกค่ามาแสดงผล ไม่ได้คำนวณซ้ำ
