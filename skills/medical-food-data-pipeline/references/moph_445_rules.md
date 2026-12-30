# มาตรฐานประกาศกระทรวงสาธารณสุข (ฉบับที่ 445) พ.ศ. 2566 — คู่มืออ้างอิงการแปลงหน่วย

คู่มืออ้างอิงทางเทคนิคและกฎหมายสำหรับการปรับหน่วยสารอาหารของผลิตภัณฑ์อาหารทางการแพทย์ให้เป็นมาตรฐานเดียวกันต่อ **1,000 kcal** ตาม **ประกาศกระทรวงสาธารณสุข (ฉบับที่ ๔๔๕) พ.ศ. ๒๕๖๖ เรื่อง ฉลากโภชนาการ** (ราชกิจจานุเบกษา เล่ม ๑๔๑ ตอนพิเศษ ๓ ง หน้า ๒๖, ๔ มกราคม ๒๕๖๗)

---

## 1. บัญชีหมายเลข 3: Thai RDIs ทั้ง 33 รายการ (ASCII-Safe Standard Units)

| ลำดับ | Canonical Key | ชื่อภาษาไทย | ชื่อภาษาอังกฤษ | Thai RDI | หน่วยมาตรฐาน (ASCII) |
|:---:|:---|:---|:---|---:|:---:|
| 1 | `total_fat` | ไขมันทั้งหมด | Total Fat | 65 | `g` |
| 2 | `saturated_fat` | ไขมันอิ่มตัว | Saturated Fat | 20 | `g` |
| 3 | `cholesterol` | คอเลสเตอรอล | Cholesterol | 300 | `mg` |
| 4 | `protein` | โปรตีน | Protein | 50 | `g` |
| 5 | `total_carbohydrate` | คาร์โบไฮเดรตทั้งหมด | Total Carbohydrate | 300 | `g` |
| 6 | `dietary_fiber` | ใยอาหาร | Dietary Fiber | 25 | `g` |
| 7 | `vitamin_a` | วิตามินเอ | Vitamin A | 800 | `mcg RAE` |
| 8 | `vitamin_d` | วิตามินดี | Vitamin D | 15 | `mcg` |
| 9 | `vitamin_e` | วิตามินอี | Vitamin E | 9 | `mg alpha-TE` |
| 10 | `vitamin_k` | วิตามินเค | Vitamin K | 60 | `mcg` |
| 11 | `vitamin_b1` | วิตามินบี 1/ไธอะมิน | Vitamin B1/Thiamin | 1.2 | `mg` |
| 12 | `vitamin_b2` | วิตามินบี 2/ไรโบฟลาวิน | Vitamin B2/Riboflavin | 1.2 | `mg` |
| 13 | `niacin` | ไนอะซิน | Niacin | 15 | `mg NE` |
| 14 | `pantothenic_acid` | กรดแพนโทธีนิค | Pantothenic Acid | 5 | `mg` |
| 15 | `vitamin_b6` | วิตามินบี 6 | Vitamin B6 | 1.3 | `mg` |
| 16 | `biotin` | ไบโอติน | Biotin | 30 | `mcg` |
| 17 | `folate` | โฟเลต | Folate | 400 | `mcg DFE` |
| 18 | `vitamin_b12` | วิตามินบี 12 | Vitamin B12 | 2.4 | `mcg` |
| 19 | `vitamin_c` | วิตามินซี | Vitamin C | 100 | `mg` |
| 20 | `calcium` | แคลเซียม | Calcium | 1,000 | `mg` |
| 21 | `phosphorus` | ฟอสฟอรัส | Phosphorus | 700 | `mg` |
| 22 | `magnesium` | แมกนีเซียม | Magnesium | 310 | `mg` |
| 23 | `iron` | เหล็ก | Iron | 22 | `mg` |
| 24 | `iodine` | ไอโอดีน | Iodine | 150 | `mcg` |
| 25 | `zinc` | สังกะสี | Zinc | 11 | `mg` |
| 26 | `selenium` | ซีลีเนียม | Selenium | 60 | `mcg` |
| 27 | `copper` | ทองแดง | Copper | 900 | `mcg` |
| 28 | `manganese` | แมงกานีส | Manganese | 3 | `mg` |
| 29 | `molybdenum` | โมลิบดินัม | Molybdenum | 45 | `mcg` |
| 30 | `chromium` | โครเมียม | Chromium | 35 | `mcg` |
| 31 | `sodium` | โซเดียม | Sodium | 2,000 | `mg` |
| 32 | `potassium` | โพแทสเซียม | Potassium | 3,500 | `mg` |
| 33 | `chloride` | คลอไรด์ | Chloride | 2,300 | `mg` |

---

## 2. เกณฑ์การแปลงหน่วยตามบัญชีหมายเลข 1 ข้อ 2.5 และ SI Scaling

### 2.1 การปรับสเกลหน่วยมวล (SI Mass Scaling & Unicode Normalization)
- `1 g = 1,000 mg = 1,000,000 mcg`
- รองรับการแปลงหน่วยภาษาไทยและอักขระ Unicode อัตโนมัติใน `unit_normalizer.py`:
  - `µg` (`U+00B5`), `μg` (`U+03BC`), `ไมโครกรัม`, `มคก.` → `mcg`
  - `มิลลิกรัม`, `มก.` → `mg`
  - `กรัม`, `ก.`, `g (กรัม)`, `กรัม (g)` → `g`
  - `มิลลิลิตร`, `มล.` → `mL`

### 2.2 เกณฑ์เฉพาะวิตามิน (Section 2.5 Equivalents)

| สารอาหาร | หน่วยปลายทาง | ค่าการแปลงตามข้อ 2.5 | ค่า `nutrient_forms` ใน SSOT |
|:---|:---:|:---|:---|
| **วิตามินเอ** | `mcg RAE` | `1 mcg RAE = 1 mcg retinol = 3.33 IU retinol` (`× 0.3`)<br>`= 12 mcg beta-carotene = 20 IU beta-carotene` (`× 0.05`)<br>`1 mcg RE ≈ 1 mcg RAE` (กรณี preformed) | `"vitamin_a": "preformed"` (ค่าเริ่มต้น)<br>`"vitamin_a": "beta_carotene"` |
| **วิตามินดี** | `mcg` | `1 mcg cholecalciferol = 40 IU vitamin D` (`÷ 40`) | — |
| **วิตามินอี** | `mg alpha-TE` | ธรรมชาติ (`d-alpha` / `RRR`): `1 mg alpha-TE = 1 mg = 1.5 IU` (`IU ÷ 1.5`, `mg × 1.0`)<br>สังเคราะห์ (`dl-alpha` / `all-rac`): `1 mg alpha-TE = 2 mg = 2.22 IU` (`IU ÷ 2.22`, `mg × 0.5`) | `"vitamin_e": "d-alpha"`<br>`"vitamin_e": "dl-alpha"` |
| **ไนอะซิน** | `mg NE` | `1 mg NE = 1 mg niacin = 60 mg tryptophan` (`1,000 mcg = 1 mg NE`) | — |
| **โฟเลต** | `mcg DFE` | กรดโฟลิกสังเคราะห์ที่เติมในอาหาร: `1 mcg DFE = 0.6 mcg folic acid` (`÷ 0.6` หรือ `× 1.6667`)<br>โฟเลตธรรมชาติในอาหาร / ฉลากระบุ DFE แล้ว: `× 1.0` | `"folate": "folic_acid"` (ค่าเริ่มต้น)<br>`"folate": "food_folate"` หรือ `"dfe_stated"` |

---

## 3. กฎการยกเว้นและข้อยกเว้นทางคลินิก (`clinical_exemptions`)

1. **แถวที่ไม่ใช่สารอาหาร 33 รายการหลัก (Exclusions):**
   - สารออกฤทธิ์เฉพาะทาง เช่น `CaHMB` / `HMB` (ห้าม map เป็น `calcium`), `Beta-carotene` ที่แยกแถว, `MCT`, `MUFA`, `PUFA`, `Omega 3/6/9`, `Trans fat`, `Energy from fat`, และแถวย่อยของใยอาหาร (`soluble`/`insoluble`) จะคืนค่า `canonical_key = None`
   - แถวใยอาหารหลักที่มีชื่อแหล่งในวงเล็บ เช่น `ใยอาหาร (FOS)` หรือ `ใยอาหารทั้งหมด (Total Fiber / FOS)` จะ map เป็น `dietary_fiber` (ลำดับที่ 6) ตามปกติ
2. **แนวทางการกำหนด `clinical_exemptions` สำหรับสูตรเฉพาะโรค:**
   - **สูตรโรคไตระยะก่อนฟอกเลือด (Low-Protein / Low-Electrolyte Renal):** มักจำกัด `["potassium", "phosphorus", "sodium", "vitamin_a"]`
   - **สูตรโรคไตฟอกเลือด (Dialysis High-Protein Renal):** อาจมี `["vitamin_a", "potassium", "phosphorus"]` แตกต่างจากค่ามัธยฐานกลุ่ม
   - **สูตรโรคตับ (Hepatic / BCAA-enriched):** มักมี `["sodium", "potassium", "copper", "manganese"]` แตกต่างจากสูตรมาตรฐาน
   - **สูตรเสริมภูมิคุ้มกัน (Immune-enhancing) หรือสูตรเฉพาะทางมะเร็ง:** อาจมี `["vitamin_c", "vitamin_e", "selenium", "zinc"]` สูงกว่าสูตรทั่วไป
   - **สูตรทารก/เด็กเล็ก (Pediatric / Infant):** ค่า RDI อ้างอิงตามบัญชีหมายเลข 3 เป็นเกณฑ์ผู้ใหญ่ จึงอาจมีแร่ธาตุบางตัวต่ำกว่าช่วง 2% ของผู้ใหญ่ในสูตรเฉพาะทาง
