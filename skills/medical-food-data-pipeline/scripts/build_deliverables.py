# -*- coding: utf-8 -*-
"""
Universal Deliverables Generator for Medical Food & Enteral Nutrition Pipelines.

Consumes a single Canonical SSOT Brand Data file (.py or .json conforming to
assets/brand_data_schema.json) and atomically generates all standardized deliverables:
  1. Set 1 Markdown: 01_<id>_Label.md (360° label + clinical contraindications)
  2. Set 2 Markdown: 02_<id>_Ingredients_Nutrition_1000kcal.md (normalized under MOPH 445)
  3. Standalone Product Excel: <id>_Nutrition_1000kcal.xlsx (100% dynamic =ROUND(...) formulas)
  4. Brand Master Excel: <master_excel> (all products linked via dynamic cell coordinates)
  5. Optional Brand README.md with portable relative links
  6. Optional automated audit verification (default or --strict)
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from apply_unit_normalization import process_excel_workbook, process_set2_markdown
from pipeline_audit import audit_products
from unit_normalizer import canonicalize_nutrient_name


def load_brand_data(data_path: str | Path) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    """
    Load and validate canonical BRAND_META and PRODUCTS from a .py or .json file.
    """
    path = Path(data_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Brand data file not found: {path}")

    suffix = path.suffix.lower()
    if suffix == ".json":
        raw = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(raw, dict):
            raise ValueError(f"JSON brand data must be an object: {path}")
        meta = raw.get("BRAND_META") if "BRAND_META" in raw else raw.get("brand_meta")
        products = raw.get("PRODUCTS") if "PRODUCTS" in raw else raw.get("products")
    elif suffix == ".py":
        spec = importlib.util.spec_from_file_location("universal_brand_data_module", str(path))
        if spec is None or spec.loader is None:
            raise ValueError(f"Unable to load Python module spec from {path}")
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        meta = getattr(mod, "BRAND_META", None)
        products = getattr(mod, "PRODUCTS", None)
    else:
        raise ValueError(f"Unsupported data file extension '{suffix}'. Use .py or .json.")

    if not isinstance(meta, dict) or not meta.get("brand_name") or not meta.get("master_excel"):
        raise ValueError("BRAND_META must be a dict containing 'brand_name' and 'master_excel'.")
    if not str(meta["master_excel"]).endswith(".xlsx"):
        raise ValueError("BRAND_META['master_excel'] must end with '.xlsx'.")
    if not isinstance(products, list) or len(products) == 0:
        raise ValueError("PRODUCTS must be a non-empty list of product dictionaries.")

    required_keys = (
        "id",
        "folder",
        "trade_th",
        "trade_en",
        "base_type",
        "base_value",
        "base_kcal",
        "serving_kcal",
        "nominal_pcf",
        "ingredients",
        "nutrients",
    )
    seen_ids: set[str] = set()
    for idx, p in enumerate(products):
        if not isinstance(p, dict):
            raise ValueError(f"PRODUCTS[{idx}] must be a dict.")
        missing = [k for k in required_keys if k not in p or p[k] is None]
        if missing:
            raise ValueError(f"PRODUCTS[{idx}] ({p.get('id', '?')}) missing required keys: {missing}")
        pid = str(p["id"])
        if pid in seen_ids:
            raise ValueError(f"Duplicate product id: '{pid}'")
        if len(pid) > 31:
            raise ValueError(f"Product id '{pid}' exceeds Excel 31-character sheet name limit.")
        seen_ids.add(pid)
        if p["base_type"] not in ("powder", "rtd_liquid"):
            raise ValueError(f"Product '{pid}' has invalid base_type '{p['base_type']}'.")
        if p.get("serving_size") is None and p.get("serving_g") is None:
            raise ValueError(f"Product '{pid}' requires 'serving_g' or 'serving_size'.")
        if float(p["base_value"]) <= 0 or float(p["base_kcal"]) <= 0 or float(p["serving_kcal"]) <= 0:
            raise ValueError(f"Product '{pid}' numeric base/serving values must be > 0.")

    return meta, products


def _product_units(p: Dict[str, Any]) -> Tuple[str, str, str]:
    """Return (base_unit, serving_unit, qty_label) for powder vs rtd_liquid."""
    if p.get("base_type") == "rtd_liquid":
        s_unit = str(p.get("serving_unit") or "mL")
        return ("mL", s_unit, "ปริมาตรของเหลวต่อ 1,000 kcal")
    s_unit = str(p.get("serving_unit") or "g")
    return ("g", s_unit, "น้ำหนักผงต่อ 1,000 kcal")


def _serving_size(p: Dict[str, Any]) -> float:
    val = p.get("serving_size") if p.get("serving_size") is not None else p.get("serving_g")
    return float(val)


def _net_weight_info(p: Dict[str, Any]) -> Tuple[float, str]:
    """Resolve package net weight and descriptive label (supports multi-pack sachets)."""
    base_unit, _, _ = _product_units(p)
    sachet_count = p.get("sachet_count")
    sachet_g = p.get("sachet_g")
    if sachet_count and sachet_g:
        total = float(sachet_count) * float(sachet_g)
        total_kcal = total * (float(p["base_kcal"]) / float(p["base_value"]))
        return (
            total,
            f"กล่อง {int(sachet_count)} ซอง x {float(sachet_g):.1f} {base_unit} = **{total:,.1f} {base_unit}** (พลังงานรวม {total_kcal:,.1f} kcal)",
        )
    if p.get("net_weight_g") is not None:
        total = float(p["net_weight_g"])
        total_kcal = total * (float(p["base_kcal"]) / float(p["base_value"]))
        return (total, f"**{total:,.1f} {base_unit}** (พลังงานรวม {total_kcal:,.1f} kcal)")
    base_val = float(p["base_value"])
    return (base_val, f"{base_val:,.0f} {base_unit} (ค่าฐานบรรจุภัณฑ์อ้างอิง)")


def _sheet_name(p: Dict[str, Any]) -> str:
    return str(p.get("sheet_name") or p["id"])[:31]


def _filenames(p: Dict[str, Any]) -> Tuple[str, str, str]:
    """Return (set1_file, set2_file, standalone_excel) honoring optional v2.1 overrides."""
    pid = str(p["id"])
    return (
        str(p.get("set1_file") or f"01_{pid}_Label.md"),
        str(p.get("set2_file") or f"02_{pid}_Ingredients_Nutrition_1000kcal.md"),
        str(p.get("standalone_excel") or f"{pid}_Nutrition_1000kcal.xlsx"),
    )


def _secondary_col_label(p: Dict[str, Any]) -> str:
    if p.get("secondary_col_label"):
        return str(p["secondary_col_label"])
    _, serv_unit, _ = _product_units(p)
    serv_size = _serving_size(p)
    return f"ต่อ 1 หน่วยบริโภค ({serv_size:.1f} {serv_unit})"


def _get_styles(font_name: str = "TH Sarabun New") -> Dict[str, Any]:
    """Generate Corporate Blue styling palette keyed to the specified font family."""
    thin_side = Side(border_style="thin", color="D3D3D3")
    double_side = Side(border_style="double", color="1B365D")
    return {
        "title": Font(name=font_name, size=16, bold=True, color="1B365D"),
        "subtitle": Font(name=font_name, size=13, italic=True, color="555555"),
        "section": Font(name=font_name, size=14, bold=True, color="1B365D"),
        "hdr": Font(name=font_name, size=13, bold=True, color="FFFFFF"),
        "data": Font(name=font_name, size=12, color="000000"),
        "bold": Font(name=font_name, size=12, bold=True, color="000000"),
        "total": Font(name=font_name, size=13, bold=True, color="000000"),
        "fill_hdr": PatternFill("solid", fgColor="1B365D"),
        "fill_sub": PatternFill("solid", fgColor="D9E1F2"),
        "fill_zebra": PatternFill("solid", fgColor="F9FBFD"),
        "fill_total": PatternFill("solid", fgColor="E2EFDA"),
        "border_data": Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side),
        "border_hdr": Border(
            left=thin_side,
            right=thin_side,
            top=thin_side,
            bottom=Side(border_style="medium", color="1B365D"),
        ),
        "border_total": Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side),
    }


def _autofit_columns(ws: Any, min_col: int = 1, max_col: Optional[int] = None, padding: float = 5.0) -> None:
    """UTF-8 glyph-aware column width calculation (1.6x for non-ASCII Thai + padding)."""
    if max_col is None:
        max_col = ws.max_column
    for col in range(min_col, max_col + 1):
        max_len = 0.0
        col_letter = get_column_letter(col)
        for row in range(1, ws.max_row + 1):
            val = ws.cell(row=row, column=col).value
            if val is not None:
                s_val = str(val)
                if s_val.startswith("="):
                    s_val = "123,456.78"
                for line in s_val.split("\n"):
                    w = sum(1.6 if ord(ch) > 127 else 1.0 for ch in line)
                    if w > max_len:
                        max_len = w
        ws.column_dimensions[col_letter].width = min(max(round(max_len + padding, 1), 12.0), 62.0)


def generate_set1_markdown(product: Dict[str, Any], output_path: Path) -> None:
    """Generate Set 1 Markdown (01_<id>_Label.md) full 360-degree label."""
    p = product
    base_unit, serv_unit, _ = _product_units(p)
    serv_size = _serving_size(p)
    base_val = float(p["base_value"])
    base_kcal = float(p["base_kcal"])
    serv_kcal = float(p["serving_kcal"])
    _, net_wt_desc = _net_weight_info(p)
    if p.get("net_weight_text"):
        net_wt_desc = str(p["net_weight_text"])

    pkg_type = p.get("pkg_type") or ("กล่องพร้อมดื่ม (RTD Liquid)" if p["base_type"] == "rtd_liquid" else "กระป๋องชนิดผง (Powder Can)")
    generic = p.get("generic") or "อาหารทางการแพทย์ (Medical Food)"
    flavor = p.get("flavor") or "ไม่ระบุ/ตามฉลากผลิตภัณฑ์"
    fda = p.get("fda") or "ไม่ระบุบนข้อมูลนำเข้า"
    ad_license = p.get("ad_license") or "ไม่ระบุบนบรรจุภัณฑ์ (อาหารทางการแพทย์)"
    mit_code = p.get("mit_code") or "N/A (สินค้านำเข้าหรือยังไม่ระบุรหัส MiT)"
    halal = p.get("halal") or "ตรวจสอบเครื่องหมายบนบรรจุภัณฑ์จริง"
    barcode = p.get("barcode") or "N/A"
    manufacturer = p.get("manufacturer") or "ไม่ระบุ"
    importer_line = f"\n* **ผู้นำเข้า/ผู้จัดจำหน่าย:** {p['importer']}" if p.get("importer") else ""
    doc_code_line = f"\n* **รหัสเอกสารกำกับฉลาก:** `{p['doc_code']}`" if p.get("doc_code") else ""
    product_code_line = f"\n* **รหัสสินค้า:** `{p['product_code']}`" if p.get("product_code") else ""
    consumer_line = f"\n* **ศูนย์บริการผู้บริโภค:** {p['consumer_service']}" if p.get("consumer_service") else ""
    osmo_line = f"\n   * **ออสโมแลลิตี (Osmolality):** {p['osmolality']}" if p.get("osmolality") else ""
    allergens = p.get("allergens") or "ตรวจสอบข้อมูลผู้แพ้อาหารบนฉลากจริง"
    additives_line = f"\n* **วัตถุเจือปนอาหาร (Food Additives):** {p['additives_ins']}" if p.get("additives_ins") else ""
    sec_label = _secondary_col_label(p)

    extra_contras = [str(c) for c in (p.get("contraindications") or []) if str(c).strip()]
    contra_lines = [
        "   * **ห้ามให้ทางหลอดเลือดดำ (Not for intravenous use):** สำหรับรับประทานหรือให้อาหารทางสายยางเท่านั้น",
        *[f"   * {c}" for c in extra_contras],
        "   * ใช้ตามคำแนะนำของแพทย์ นักกำหนดอาหาร หรือเภสัชกร",
    ]
    contra_block = "\n".join(contra_lines)

    ing_rows: List[str] = []
    tot_pct = 0.0
    for idx, (name, pct, role) in enumerate(p["ingredients"], 1):
        pct_f = float(pct)
        tot_pct += pct_f
        ing_rows.append(f"| {idx} | **{name}** | **{pct_f:.2f}%** | {pct_f:.2f} | {role} |")
    ing_rows.append(
        f"| **รวม** | **ส่วนประกอบทั้งหมดของสูตร** | **{tot_pct:.2f}%** | **{tot_pct:.2f}** | **รวมสัดส่วนตามฉลากผลิตภัณฑ์** |"
    )
    ing_table = "\n".join(ing_rows)

    nut_rows: List[str] = []
    for item in p["nutrients"]:
        name, unit, v_base, v_serv = item[0], item[1], item[2], item[3]
        base_str = f"{float(v_base):.2f}" if v_base is not None else "-"
        serv_str = f"{float(v_serv):.2f}" if v_serv is not None else "-"
        nut_rows.append(f"| {name} | {unit} | {base_str} | {serv_str} |")
    nut_table = "\n".join(nut_rows)

    if p["base_type"] == "rtd_liquid":
        prep_block = (
            f"* ผลิตภัณฑ์ชนิดน้ำพร้อมดื่ม เปิดกล่อง/ขวดและเขย่าให้เข้ากันก่อนใช้ "
            f"(1 หน่วยบริโภค **{serv_size:.1f} {serv_unit}** ให้พลังงาน **{serv_kcal:.0f} กิโลแคลอรี**)"
        )
    else:
        recon_ml = p.get("reconstituted_ml_per_serving")
        water_ml = p.get("water_ml_per_serving")
        scoops_txt = f" ({p['serving_scoops']})" if p.get("serving_scoops") else ""
        water_txt = f"กับน้ำสะอาด **{float(water_ml):.0f} มล.**" if water_ml else "กับน้ำสะอาดอุ่นหรือน้ำอุณหภูมิห้องตามอัตราส่วนฉลาก"
        vol_txt = f" จะได้สารอาหารปริมาตรประมาณ **{float(recon_ml):.0f} มล.**" if recon_ml else ""
        prep_block = (
            f"* ผสมผง **{serv_size:.1f} {serv_unit}**{scoops_txt} {water_txt} คนให้ละลาย{vol_txt} "
            f"ให้พลังงาน **{serv_kcal:.0f} กิโลแคลอรี**"
        )
    if p.get("preparation_note"):
        prep_block += f"\n* {p['preparation_note']}"

    dilution_block = ""
    if isinstance(p.get("dilution_table"), list) and p["dilution_table"]:
        d_rows = [
            "\n#### 4.2 ตารางการเตรียมความเข้มข้นทางคลินิก (Clinical Dilution Table)\n",
            "| ความเข้มข้น | ปริมาณผง | จำนวนช้อนตวง | น้ำที่เติม | ปริมาตรสุทธิ | พลังงาน |",
            "|:---:|:---:|:---:|:---:|:---:|:---:|",
        ]
        for row in p["dilution_table"]:
            if isinstance(row, (list, tuple)) and len(row) >= 6:
                d_rows.append(f"| {row[0]} | {row[1]} | {row[2]} | {row[3]} | {row[4]} | {row[5]} |")
        dilution_block = "\n".join(d_rows) + "\n"

    storage_text = (
        str(p["storage_note"])
        if p.get("storage_note")
        else "เมื่อเปิดบรรจุภัณฑ์แล้ว ปิดฝาให้สนิท เก็บในที่แห้งและเย็น หลีกเลี่ยงแสงแดด และควรใช้ให้หมดภายใน 1 เดือน (สำหรับสูตรน้ำพร้อมดื่มหลังเปิดควรแช่เย็นและใช้ให้หมดภายใน 24 ชั่วโมง)"
    )

    content = f"""# ข้อมูลฉลากผลิตภัณฑ์ฉบับสมบูรณ์ 360 องศา (Full Product Label 360°)
## {p['trade_th']} ({p['trade_en']})
### {pkg_type} | ค่าฐานอ้างอิง {base_val:.0f} {base_unit}
*{manufacturer}*

---

### 1. ข้อมูลทั่วไปและเอกลักษณ์ผลิตภัณฑ์ (General Information & Regulatory Identity)

* **ชื่อทางการค้า (ภาษาไทย):** {p['trade_th']}
* **ชื่อทางการค้า (ภาษาอังกฤษ):** {p['trade_en']}
* **ชื่อสามัญ/ประเภทอาหาร:** {generic}
* **กลิ่น/รสชาติ:** {flavor}
* **ชนิดและขนาดบรรจุภัณฑ์:** {pkg_type} — {net_wt_desc} (ให้พลังงาน **{base_kcal:.0f} kcal / {base_val:.0f} {base_unit}**, **{serv_kcal:.0f} kcal ต่อหน่วยบริโภค {serv_size:.1f} {serv_unit}**)
* **เลขสารบบอาหาร (อย.):** `{fda}`
* **เลขที่โฆษณา (ฆอ.):** {ad_license}
* **รหัส Made in Thailand (MiT):** {mit_code}
* **บาร์โค้ด (Barcode):** {barcode}
* **การรับรองเครื่องหมายฮาลาล:** {halal}
* **ผู้ผลิต (Manufacturer):** {manufacturer}{importer_line}{doc_code_line}{product_code_line}{consumer_line}

---

### 2. คุณสมบัติ ข้อบ่งใช้ และข้อห้ามใช้ทางคลินิก (Key Clinical Features, Indications & Contraindications)

1. **คุณลักษณะทางโภชนาการ:**
   * ให้พลังงาน **{base_kcal:.0f} กิโลแคลอรีต่อ {base_val:.0f} {base_unit}**{osmo_line}
2. **การกระจายพลังงานตามฉลาก:** โปรตีน **{float(p['nominal_pcf'][0]):.0f}%** : ไขมัน **{float(p['nominal_pcf'][1]):.0f}%** : คาร์โบไฮเดรต **{float(p['nominal_pcf'][2]):.0f}%**
3. **คำเตือนและข้อห้ามใช้เด็ดขาด (Strict Contraindications):**
{contra_block}

---

### 3. ส่วนประกอบที่สำคัญเชิงปริมาณ (Quantitative Ingredients & Additives)

| ลำดับ | ส่วนประกอบที่สำคัญ | สัดส่วน (% w/w) | ปริมาณต่อ {base_val:.0f} {base_unit} | บทบาทหน้าที่ทางคลินิกและสูตรตำรับ |
|:---:|:---|:---:|:---:|:---|
{ing_table}

* **ข้อมูลสำหรับผู้แพ้อาหาร (Allergen Information):** {allergens}{additives_line}

---

### 4. วิธีการเตรียมและการให้ทางสายให้อาหาร (Preparation & Administration Protocol)

#### 4.1 การเตรียมสำหรับดื่มเสริมมื้ออาหาร (Oral Feeding)
{prep_block}
{dilution_block}
#### 4.2 โปรโตคอลการบริหารทางสายให้อาหาร (Tube Administration Protocol)
* ปรับอัตราการไหลแบบหยดต่อเนื่อง (Continuous Drip เช่น 20–50 mL/h) หรือการให้เป็นมื้อ (Intermittent/Bolus Feeding) ตามคำสั่งแพทย์และนักกำหนดอาหาร
* **การล้างสายยาง (Water Flush Invariant):** ต้อง Flush สายให้อาหารด้วยน้ำต้มสุกสะอาด **20–30 มล.** ก่อนและหลังให้อาหารทุกครั้ง หรือทุก 4 ชั่วโมงกรณีให้แบบหยดต่อเนื่อง เพื่อป้องกันสายยางอุดตันและรักษาความสะอาด

#### 4.3 การเก็บรักษา (Storage Guidelines)
* {storage_text}

---

### 5. ตารางข้อมูลโภชนาการฉบับเต็มตามฉลากจริง (Full Nutrition Facts)

| รายการสารอาหาร | หน่วยตามฉลาก | ต่อ {base_val:.0f} {base_unit} | {sec_label} |
|:---|:---:|:---:|:---:|
{nut_table}
"""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(content, encoding="utf-8")


def generate_set2_markdown(product: Dict[str, Any], output_path: Path) -> None:
    """Generate Set 2 Markdown (02_<id>_Ingredients_Nutrition_1000kcal.md) per 1,000 kcal."""
    p = product
    base_unit, serv_unit, qty_label = _product_units(p)
    base_val = float(p["base_value"])
    base_kcal = float(p["base_kcal"])
    serv_size = _serving_size(p)
    serv_kcal = float(p["serving_kcal"])

    scale_base = 1000.0 / base_kcal
    scale_serv = 1000.0 / serv_kcal
    qty_1000 = base_val * scale_base

    recon_line = ""
    if p["base_type"] == "rtd_liquid":
        recon_line = f"\n> * **ปริมาตรสารละลายพร้อมดื่มต่อ 1,000 kcal:** **{qty_1000:.2f} mL**"
    elif p.get("reconstituted_ml_per_serving"):
        vol_1000 = float(p["reconstituted_ml_per_serving"]) * scale_serv
        recon_line = f"\n> * **ปริมาตรสารละลายที่ผสมได้ต่อ 1,000 kcal:** **~{vol_1000:.1f} mL**"

    ing_rows: List[str] = []
    tot_pct = 0.0
    tot_g = 0.0
    for idx, (name, pct, role) in enumerate(p["ingredients"], 1):
        pct_f = float(pct)
        g_val = round(qty_1000 * pct_f / 100.0, 2)
        tot_pct += pct_f
        tot_g += g_val
        ing_rows.append(f"| {idx} | **{name}** | {pct_f:.2f}% | **{g_val:.2f} {base_unit}** | {role} |")
    ing_rows.append(
        f"| **รวม** | **ปริมาณมาตรฐานต่อ 1,000 kcal** | **{tot_pct:.2f}%** | **{tot_g:.2f} {base_unit}** | *เทียบเคียงพลังงาน 1,000 kcal* |"
    )
    ing_table = "\n".join(ing_rows)

    p_1000 = c_1000 = f_1000 = None
    nut_rows: List[str] = []
    for idx, item in enumerate(p["nutrients"], 1):
        name, unit, v_base, v_serv = item[0], item[1], item[2], item[3]
        v1000 = round(float(v_base) * scale_base, 2) if v_base is not None else 0.0
        canon = canonicalize_nutrient_name(str(name))
        if p_1000 is None and canon == "protein":
            p_1000 = v1000
        elif f_1000 is None and canon == "total_fat":
            f_1000 = v1000
        elif c_1000 is None and canon == "total_carbohydrate":
            c_1000 = v1000
        base_str = f"{float(v_base):.2f}" if v_base is not None else "-"
        serv_str = f"{float(v_serv):.2f}" if v_serv is not None else "-"
        nut_rows.append(f"| {idx} | {name} | {unit} | {base_str} | {serv_str} | **{v1000:,.2f}** |")
    nut_table = "\n".join(nut_rows)

    p_num = p_1000 or 0.0
    c_num = c_1000 or 0.0
    f_num = f_1000 or 0.0
    p_kcal = p_num * 4.0
    c_kcal = c_num * 4.0
    f_kcal = f_num * 9.0
    tot_kcal = p_kcal + c_kcal + f_kcal
    p_pct = (p_kcal / tot_kcal) * 100.0 if tot_kcal > 0 else 0.0
    c_pct = (c_kcal / tot_kcal) * 100.0 if tot_kcal > 0 else 0.0
    f_pct = (f_kcal / tot_kcal) * 100.0 if tot_kcal > 0 else 0.0

    custom_systems = p.get("special_systems")
    sys_name_line = f"**{p['special_system_name']}**\n\n" if p.get("special_system_name") else ""
    if isinstance(custom_systems, list) and custom_systems:
        sys_block = sys_name_line + "\n".join(f"* {s}" for s in custom_systems)
    else:
        sys_block = sys_name_line + "\n".join(
            [
                f"* **Macronutrient Distribution ({float(p['nominal_pcf'][0]):.0f}% P : {float(p['nominal_pcf'][1]):.0f}% F : {float(p['nominal_pcf'][2]):.0f}% C):** สัดส่วนพลังงานตามข้อกำหนดฉลากผลิตภัณฑ์",
                f"* **Protein ({float(p['nominal_pcf'][0]):.0f}% Energy = {p_num:.2f} g / 1,000 kcal):** แหล่งโปรตีนหลักตามสูตรตำรับ",
                f"* **Fat ({float(p['nominal_pcf'][1]):.0f}% Energy = {f_num:.2f} g / 1,000 kcal):** แหล่งไขมันและกรดไขมันจำเป็น",
                f"* **Carbohydrate ({float(p['nominal_pcf'][2]):.0f}% Energy = {c_num:.2f} g / 1,000 kcal):** แหล่งพลังงานหลักจากคาร์โบไฮเดรต",
            ]
        )
    sec_label = _secondary_col_label(p)

    content = f"""# ข้อมูลส่วนประกอบและสารอาหารฉบับเฉพาะต่อ 1,000 กิโลแคลอรี
## {p['trade_th']} ({p['trade_en']})
### มาตรฐานการเทียบเคียงเชิงคลินิกสำหรับบุคลากรทางการแพทย์ (Clinical Nutrition Reference per 1,000 kcal)

---

### 1. กรอบมาตรฐานการคำนวณ (Calculation Standard Box)

> [!IMPORTANT]
> **ตัวคูณและค่าฐานการคำนวณ (Conversion Standards — {p['trade_en']}):**
> * **พลังงานต่อ {base_val:.0f} {base_unit}:** **{base_kcal:.2f} kcal**
> * **พลังงานต่อ 1 หน่วยบริโภค ({serv_size:.1f} {serv_unit}):** **{serv_kcal:.2f} kcal**
> * **{qty_label}:** $\\frac{{1,000}}{{{base_kcal:.2f}}} \\times {base_val:.2f} = \\mathbf{{{qty_1000:.2f}\\text{{ {base_unit}}}}}$
> * **ตัวคูณจากต่อ {base_val:.0f} {base_unit} เป็นต่อ 1,000 kcal:** $\\times \\mathbf{{{scale_base:.6f}}}$
> * **ตัวคูณจากต่อ 1 หน่วยบริโภค ({serv_size:.1f} {serv_unit}) เป็นต่อ 1,000 kcal:** $\\times \\mathbf{{{scale_serv:.6f}}}${recon_line}

---

### 2. ตารางส่วนประกอบสำคัญเชิงปริมาณต่อ 1,000 กิโลแคลอรี (Ingredients per 1,000 kcal)

| ลำดับ | ส่วนประกอบที่สำคัญ | สัดส่วนสูตร (% w/w) | ปริมาณเทียบเคียงต่อ 1,000 kcal ({qty_1000:.2f} {base_unit}) | บทบาทหน้าที่ทางคลินิก |
|:---:|:---|:---:|:---:|:---|
{ing_table}

---

### 3. ระบบสารอาหารเฉพาะทางคลินิก (Special Nutritional Systems)

{sys_block}

---

### 4. ตารางสารอาหารฉบับสมบูรณ์ต่อ 1,000 กิโลแคลอรี (Full Nutrition Facts per 1,000 kcal)

| ลำดับ | รายการสารอาหาร | หน่วย | ต่อ {base_val:.0f} {base_unit} | {sec_label} | **ต่อ 1,000 kcal (คำนวณ)** |
|:---:|:---|:---:|:---:|:---:|:---:|
{nut_table}

---

### 5. ตารางตรวจสอบสัดส่วนการกระจายพลังงาน (Macronutrient Distribution Verification)

| สารอาหารหลัก | ปริมาณต่อ 1,000 kcal (g) | ตัวคูณพลังงาน (kcal/g) | พลังงานที่ได้ (kcal) | สัดส่วนพลังงานจริง (% Energy) | สัดส่วนอ้างอิงตามฉลาก (Nominal %) |
|:---|:---:|:---:|:---:|:---:|:---:|
| **โปรตีน (Protein)** | {p_num:.2f} g | 4 kcal/g | {p_kcal:.2f} kcal | **{p_pct:.2f}%** | **{float(p['nominal_pcf'][0]):.0f}%** |
| **คาร์โบไฮเดรต (Carbohydrate)** | {c_num:.2f} g | 4 kcal/g | {c_kcal:.2f} kcal | **{c_pct:.2f}%** | **{float(p['nominal_pcf'][2]):.0f}%** |
| **ไขมัน (Fat)** | {f_num:.2f} g | 9 kcal/g | {f_kcal:.2f} kcal | **{f_pct:.2f}%** | **{float(p['nominal_pcf'][1]):.0f}%** |
| **รวมทั้งหมด** | - | - | **{tot_kcal:,.2f} kcal** | **100.00%** | **{float(p['nominal_pcf'][0]):.0f} : {float(p['nominal_pcf'][1]):.0f} : {float(p['nominal_pcf'][2]):.0f}** |
"""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(content, encoding="utf-8")


def _build_product_sheet(ws: Any, product: Dict[str, Any], styles: Dict[str, Any]) -> Dict[str, int]:
    """
    Populate a product worksheet with Corporate Blue styling and 100% dynamic =ROUND(...) formulas.

    Returns a dictionary of exact Excel row coordinates so overview/summary sheets never hardcode rows.
    """
    p = product
    sname = _sheet_name(p)
    base_unit, serv_unit, qty_label = _product_units(p)
    base_val = float(p["base_value"])
    base_kcal = float(p["base_kcal"])
    serv_size = _serving_size(p)
    net_wt, _ = _net_weight_info(p)

    ws.title = sname
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "C5"

    ws.cell(1, 1, f"{p['trade_th']} ({p['trade_en']}) - ข้อมูลฉลากโภชนาการและการคำนวณต่อ 1,000 กิโลแคลอรี").font = styles["title"]
    subtitle_fda = f"อย. {p['fda']}" if p.get("fda") else "ข้อมูลมาตรฐาน SSOT"
    ws.cell(2, 1, f"{p.get('manufacturer', '')} | {subtitle_fda}".strip(" |")).font = styles["subtitle"]

    # 1. Calculation Standards (Rows 5..12)
    ws.cell(4, 1, "1. ข้อมูลมาตรฐานการคำนวณและข้อกำหนดบรรจุภัณฑ์ (Calculation Standards & Packaging)").font = styles["section"]
    r_net = 5
    r_base_val = 6
    r_base_kcal = 7
    r_serv_size = 8
    r_serv_kcal = 9
    r_qty_1000 = 10
    r_scale_base = 11
    r_scale_serv = 12

    spec_rows = [
        (f"น้ำหนัก/ปริมาตรสุทธิต่อบรรจุภัณฑ์ (Net Content)", net_wt, base_unit, "#,##0.00"),
        (f"ปริมาณอ้างอิงฐานฉลาก (Base Quantity)", base_val, base_unit, "#,##0.00"),
        (f"พลังงานต่อฐานฉลาก ({base_val:.0f} {base_unit})", base_kcal, "kcal", "#,##0.00"),
        ("ปริมาณต่อ 1 หน่วยบริโภค (Serving Size)", serv_size, serv_unit, "#,##0.00"),
        ("พลังงานต่อ 1 หน่วยบริโภค (Energy per Serving)", f"=ROUND((B{r_serv_size}/B{r_base_val})*B{r_base_kcal}, 2)", "kcal", "#,##0.00"),
        (f"{qty_label} (Qty per 1,000 kcal)", f"=ROUND((1000/B{r_base_kcal})*B{r_base_val}, 2)", base_unit, "#,##0.00"),
        (f"ตัวคูณปรับสัดส่วนจาก {base_val:.0f} {base_unit} (Scale Factor)", f"=ROUND(1000/B{r_base_kcal}, 6)", "เท่า", "0.000000"),
        ("ตัวคูณปรับสัดส่วนจาก 1 หน่วยบริโภค (Scale Factor Serving)", f"=ROUND(1000/B{r_serv_kcal}, 6)", "เท่า", "0.000000"),
    ]
    for idx, (lbl, val, unit, fmt) in enumerate(spec_rows, start=5):
        c1 = ws.cell(idx, 1, lbl)
        c2 = ws.cell(idx, 2, val)
        c3 = ws.cell(idx, 3, unit)
        c1.font = styles["data"]
        c1.border = styles["border_data"]
        c2.font = styles["bold"] if idx in (r_serv_kcal, r_qty_1000) else styles["data"]
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c2.number_format = fmt
        c2.border = styles["border_data"]
        if idx in (r_serv_kcal, r_qty_1000):
            c2.fill = styles["fill_sub"]
        c3.font = styles["data"]
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c3.border = styles["border_data"]

    # 2. Ingredients Breakdown
    ws.cell(14, 1, "2. ส่วนประกอบที่สำคัญเชิงปริมาณและการแปลงค่าต่อ 1,000 กิโลแคลอรี (Ingredients Breakdown)").font = styles["section"]
    ing_headers = [
        "ลำดับ",
        "รายการส่วนประกอบสำคัญ",
        "สัดส่วนตามฉลาก (% w/w)",
        f"ต่อ {base_val:.0f} {base_unit}",
        f"ต่อ 1,000 kcal ({base_unit})",
        "บทบาทและหน้าที่ทางสรีรวิทยา",
    ]
    for c_idx, h in enumerate(ing_headers, 1):
        cell = ws.cell(15, c_idx, h)
        cell.font = styles["hdr"]
        cell.fill = styles["fill_hdr"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = styles["border_hdr"]

    start_ing = 16
    for idx, (name, pct, role) in enumerate(p["ingredients"], 1):
        r = start_ing + idx - 1
        ws.cell(r, 1, idx).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 2, name).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c3 = ws.cell(r, 3, round(float(pct) / 100.0, 6))
        c3.alignment = Alignment(horizontal="right", vertical="center")
        c3.number_format = "0.00%"
        c4 = ws.cell(r, 4, f"=ROUND(C{r}*$B${r_base_val}, 2)")
        c4.alignment = Alignment(horizontal="right", vertical="center")
        c4.number_format = "#,##0.00"
        c5 = ws.cell(r, 5, f"=ROUND(C{r}*$B${r_qty_1000}, 2)")
        c5.alignment = Alignment(horizontal="right", vertical="center")
        c5.number_format = "#,##0.00"
        ws.cell(r, 6, role).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for c in range(1, 7):
            ws.cell(r, c).font = styles["data"]
            ws.cell(r, c).border = styles["border_data"]
            if idx % 2 == 0:
                ws.cell(r, c).fill = styles["fill_zebra"]

    end_ing = start_ing + len(p["ingredients"]) - 1
    tot_ing_r = end_ing + 1
    ws.cell(tot_ing_r, 1, "รวม").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(tot_ing_r, 2, "รวมส่วนประกอบสำคัญทั้งหมดของสูตร (Total Formula)").alignment = Alignment(horizontal="left", vertical="center")
    c_t3 = ws.cell(tot_ing_r, 3, f"=ROUND(SUM(C{start_ing}:C{end_ing}), 4)")
    c_t3.alignment = Alignment(horizontal="right", vertical="center")
    c_t3.number_format = "0.00%"
    c_t4 = ws.cell(tot_ing_r, 4, f"=ROUND(SUM(D{start_ing}:D{end_ing}), 2)")
    c_t4.alignment = Alignment(horizontal="right", vertical="center")
    c_t4.number_format = "#,##0.00"
    c_t5 = ws.cell(tot_ing_r, 5, f"=ROUND(SUM(E{start_ing}:E{end_ing}), 2)")
    c_t5.alignment = Alignment(horizontal="right", vertical="center")
    c_t5.number_format = "#,##0.00"
    ws.cell(tot_ing_r, 6, "รวมตามสูตรฉลากผลิตภัณฑ์").alignment = Alignment(horizontal="left", vertical="center")
    for c in range(1, 7):
        cell = ws.cell(tot_ing_r, c)
        cell.font = styles["total"]
        cell.fill = styles["fill_total"]
        cell.border = styles["border_total"]

    # 3. Nutrition Facts
    nut_sec_r = tot_ing_r + 2
    ws.cell(nut_sec_r, 1, "3. ตารางข้อมูลโภชนาการฉบับเต็มและการคำนวณต่อ 1,000 กิโลแคลอรี (Full Nutrition Facts)").font = styles["section"]
    nut_hdr_r = nut_sec_r + 1
    sec_label = _secondary_col_label(p)
    nut_headers = [
        "ลำดับ",
        "รายการสารอาหาร",
        "หน่วย",
        f"ต่อ {base_val:.0f} {base_unit}",
        sec_label,
        "ต่อ 1,000 kcal (คำนวณ)",
    ]
    for c_idx, h in enumerate(nut_headers, 1):
        cell = ws.cell(nut_hdr_r, c_idx, h)
        cell.font = styles["hdr"]
        cell.fill = styles["fill_hdr"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = styles["border_hdr"]

    sec_kcal = p.get("secondary_kcal")
    sec_val = p.get("secondary_value")
    if sec_kcal:
        sec_formula_tpl = f"=ROUND(D{{row}}*({float(sec_kcal)}/$B${r_base_kcal}), 2)"
    elif sec_val:
        sec_formula_tpl = f"=ROUND(D{{row}}*({float(sec_val)}/$B${r_base_val}), 2)"
    else:
        sec_formula_tpl = f"=ROUND(D{{row}}*($B${r_serv_size}/$B${r_base_val}), 2)"

    cur_r = nut_hdr_r + 1
    r_energy = r_p = r_c = r_f = None
    for idx_n, item in enumerate(p["nutrients"], 1):
        name, unit, v_base, _ = item[0], item[1], item[2], item[3]
        ws.cell(cur_r, 1, idx_n).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(cur_r, 2, name).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(cur_r, 3, unit).alignment = Alignment(horizontal="center", vertical="center")
        c4 = ws.cell(cur_r, 4, float(v_base) if v_base is not None else 0.0)
        c4.alignment = Alignment(horizontal="right", vertical="center")
        c4.number_format = "#,##0.00"
        c5 = ws.cell(cur_r, 5, sec_formula_tpl.format(row=cur_r))
        c5.alignment = Alignment(horizontal="right", vertical="center")
        c5.number_format = "#,##0.00"
        c6 = ws.cell(cur_r, 6, f"=ROUND(D{cur_r}*$B${r_scale_base}, 2)")
        c6.alignment = Alignment(horizontal="right", vertical="center")
        c6.number_format = "#,##0.00"
        for c in range(1, 7):
            ws.cell(cur_r, c).font = styles["bold"] if c == 6 else styles["data"]
            ws.cell(cur_r, c).border = styles["border_data"]
            if idx_n % 2 == 0:
                ws.cell(cur_r, c).fill = styles["fill_zebra"]

        canon = canonicalize_nutrient_name(str(name))
        if (
            r_energy is None
            and ("พลังงาน" in str(name) or "energy" in str(name).lower())
            and "จากไขมัน" not in str(name)
            and "kcal" in str(unit).lower()
        ):
            r_energy = cur_r
        elif r_p is None and canon == "protein":
            r_p = cur_r
        elif r_c is None and canon == "total_carbohydrate":
            r_c = cur_r
        elif r_f is None and canon == "total_fat":
            r_f = cur_r
        cur_r += 1

    if r_p is None or r_c is None or r_f is None:
        raise ValueError(f"Product '{p['id']}' nutrients missing protein, total_fat, or total_carbohydrate row.")

    # 4. Macronutrient Distribution Verification
    mac_sec_r = cur_r + 1
    ws.cell(mac_sec_r, 1, "4. การตรวจสอบสัดส่วนการกระจายพลังงาน (Macronutrient Distribution Verification)").font = styles["section"]
    mac_hdr_r = mac_sec_r + 1
    mac_headers = [
        "สารอาหารหลัก",
        "ปริมาณต่อ 1,000 kcal (g)",
        "ตัวคูณพลังงาน (kcal/g)",
        "พลังงานที่ได้ (kcal)",
        "สัดส่วนพลังงานจริง (%)",
        "สัดส่วนอ้างอิงฉลาก",
    ]
    for c_idx, h in enumerate(mac_headers, 1):
        cell = ws.cell(mac_hdr_r, c_idx, h)
        cell.font = styles["hdr"]
        cell.fill = styles["fill_hdr"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = styles["border_hdr"]

    r_mac_start = mac_hdr_r + 1
    r_mac_p = r_mac_start
    r_mac_c = r_mac_start + 1
    r_mac_f = r_mac_start + 2
    r_mac_tot = r_mac_start + 3

    macro_items = [
        ("โปรตีน (Protein)", f"=ROUND(F{r_p}, 2)", 4, f"{float(p['nominal_pcf'][0]):.0f}%"),
        ("คาร์โบไฮเดรต (Carbohydrate)", f"=ROUND(F{r_c}, 2)", 4, f"{float(p['nominal_pcf'][2]):.0f}%"),
        ("ไขมัน (Fat)", f"=ROUND(F{r_f}, 2)", 9, f"{float(p['nominal_pcf'][1]):.0f}%"),
    ]
    for idx_m, (m_name, m_ref, mult, nom_pct) in enumerate(macro_items):
        rm = r_mac_start + idx_m
        ws.cell(rm, 1, m_name).alignment = Alignment(horizontal="left", vertical="center")
        cm2 = ws.cell(rm, 2, m_ref)
        cm2.alignment = Alignment(horizontal="right", vertical="center")
        cm2.number_format = "#,##0.00"
        ws.cell(rm, 3, mult).alignment = Alignment(horizontal="center", vertical="center")
        cm4 = ws.cell(rm, 4, f"=ROUND(B{rm}*C{rm}, 2)")
        cm4.alignment = Alignment(horizontal="right", vertical="center")
        cm4.number_format = "#,##0.00"
        cm5 = ws.cell(rm, 5, f"=ROUND(D{rm}/$D${r_mac_tot}*100, 2)")
        cm5.alignment = Alignment(horizontal="right", vertical="center")
        cm5.number_format = "#,##0.00"
        ws.cell(rm, 6, nom_pct).alignment = Alignment(horizontal="center", vertical="center")
        for c in range(1, 7):
            ws.cell(rm, c).font = styles["data"]
            ws.cell(rm, c).border = styles["border_data"]

    ws.cell(r_mac_tot, 1, "รวมพลังงานทั้งหมด (Total Macronutrient Energy)").alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(r_mac_tot, 2, "-").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(r_mac_tot, 3, "-").alignment = Alignment(horizontal="center", vertical="center")
    ct4 = ws.cell(r_mac_tot, 4, f"=ROUND(SUM(D{r_mac_start}:D{r_mac_tot-1}), 2)")
    ct4.alignment = Alignment(horizontal="right", vertical="center")
    ct4.number_format = "#,##0.00"
    ct5 = ws.cell(r_mac_tot, 5, f"=ROUND(SUM(E{r_mac_start}:E{r_mac_tot-1}), 2)")
    ct5.alignment = Alignment(horizontal="right", vertical="center")
    ct5.number_format = "#,##0.00"
    ws.cell(
        r_mac_tot,
        6,
        f"{float(p['nominal_pcf'][0]):.0f} : {float(p['nominal_pcf'][1]):.0f} : {float(p['nominal_pcf'][2]):.0f}",
    ).alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, 7):
        cell = ws.cell(r_mac_tot, c)
        cell.font = styles["total"]
        cell.fill = styles["fill_total"]
        cell.border = styles["border_total"]

    _autofit_columns(ws, min_col=1, max_col=6)

    return {
        "row_net_wt": r_net,
        "row_base_val": r_base_val,
        "row_base_kcal": r_base_kcal,
        "row_serving_size": r_serv_size,
        "row_serving_kcal": r_serv_kcal,
        "row_qty_1000": r_qty_1000,
        "row_scale_base": r_scale_base,
        "row_scale_serv": r_scale_serv,
        "row_energy": r_energy or nut_hdr_r + 1,
        "row_protein": r_p,
        "row_fat": r_f,
        "row_carb": r_c,
        "row_mac_p": r_mac_p,
        "row_mac_c": r_mac_c,
        "row_mac_f": r_mac_f,
        "row_mac_tot": r_mac_tot,
    }


def generate_standalone_excel(
    product_or_group: Dict[str, Any] | List[Dict[str, Any]],
    output_path: Path,
    font_name: str = "TH Sarabun New",
) -> None:
    """
    Generate Standalone Product Excel workbook with sheet '00_ภาพรวมผลิตภัณฑ์'
    followed by one worksheet per product/flavor variant sharing this workbook.
    """
    products_group = product_or_group if isinstance(product_or_group, list) else [product_or_group]
    wb = openpyxl.Workbook()
    ws_ov = wb.active
    ws_ov.title = "00_ภาพรวมผลิตภัณฑ์"
    ws_ov.views.sheetView[0].showGridLines = True
    ws_ov.freeze_panes = "B5"
    styles = _get_styles(font_name)

    coords_map: List[Tuple[Dict[str, Any], str, Dict[str, int]]] = []
    for p in products_group:
        sname = _sheet_name(p)
        ws_prod = wb.create_sheet(title=sname)
        coords = _build_product_sheet(ws_prod, p, styles)
        coords_map.append((p, sname, coords))

    title_name = products_group[0]["trade_th"] if len(products_group) == 1 else f"{products_group[0]['trade_en']} ({len(products_group)} สูตร/กลิ่น)"
    ws_ov.cell(1, 1, f"ภาพรวมผลิตภัณฑ์: {title_name}").font = styles["title"]
    ws_ov.cell(2, 1, "สรุปพารามิเตอร์ฐานและสัดส่วนพลังงานต่อ 1,000 กิโลแคลอรี (สูตรไดนามิก 100%)").font = styles["subtitle"]

    ov_headers = [
        "รหัส/ชีต",
        "ชื่อผลิตภัณฑ์",
        "ชนิดสูตร",
        "พลังงาน/ฐาน (kcal)",
        "ขนาด 1 หน่วยบริโภค",
        "พลังงาน/หน่วยบริโภค (kcal)",
        "ปริมาณต่อ 1,000 kcal",
        "%P จริง",
        "%C จริง",
        "%F จริง",
    ]
    for c_idx, h in enumerate(ov_headers, 1):
        cell = ws_ov.cell(4, c_idx, h)
        cell.font = styles["hdr"]
        cell.fill = styles["fill_hdr"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = styles["border_hdr"]

    for idx, (p, sname, cr) in enumerate(coords_map):
        r = 5 + idx
        t_lbl = "น้ำพร้อมดื่ม" if p["base_type"] == "rtd_liquid" else "ผงชง"
        vals = [
            sname,
            p["trade_th"],
            t_lbl,
            f"=ROUND('{sname}'!B{cr['row_base_kcal']}, 2)",
            f"=ROUND('{sname}'!B{cr['row_serving_size']}, 2)",
            f"=ROUND('{sname}'!B{cr['row_serving_kcal']}, 2)",
            f"=ROUND('{sname}'!B{cr['row_qty_1000']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_p']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_c']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_f']}, 2)",
        ]
        for c_idx, v in enumerate(vals, 1):
            cell = ws_ov.cell(r, c_idx, v)
            cell.font = styles["bold"] if c_idx == 1 else styles["data"]
            cell.border = styles["border_data"]
            if idx % 2 == 1:
                cell.fill = styles["fill_zebra"]
            if c_idx in (1, 3):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 2:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0.00"
    _autofit_columns(ws_ov, min_col=1, max_col=len(ov_headers))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))


def generate_master_excel(
    brand_meta: Dict[str, Any],
    products: List[Dict[str, Any]],
    output_path: Path,
    font_name: str = "TH Sarabun New",
) -> None:
    """Generate multi-product Brand Master Excel workbook linking every product dynamically."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    styles = _get_styles(font_name)

    ws_ov = wb.create_sheet(title="00_ภาพรวมเปรียบเทียบ_1000kcal")
    ws_en = wb.create_sheet(title="01_สรุปพลังงาน_1000kcal")

    # Build product sheets first to capture exact dynamic row coordinates
    coords_map: List[Tuple[Dict[str, Any], str, Dict[str, int]]] = []
    for p in products:
        sname = _sheet_name(p)
        ws_prod = wb.create_sheet(title=sname)
        coords = _build_product_sheet(ws_prod, p, styles)
        coords_map.append((p, sname, coords))

    # Populate 00_ภาพรวมเปรียบเทียบ_1000kcal
    ws_ov.views.sheetView[0].showGridLines = True
    ws_ov.freeze_panes = "C6"
    ws_ov.cell(1, 1, f"สรุปภาพรวมเปรียบเทียบผลิตภัณฑ์อาหารทางการแพทย์: {brand_meta['brand_name']}").font = styles["title"]
    ws_ov.cell(2, 1, f"{brand_meta['brand_name']} | เปรียบเทียบพารามิเตอร์บรรจุภัณฑ์และสารอาหารหลักต่อ 1,000 kcal ({len(products)} รายการ)").font = styles["subtitle"]

    ws_ov.cell(4, 1, "1. ตารางเปรียบเทียบผลิตภัณฑ์และการกระจายพลังงานต่อ 1,000 kcal").font = styles["section"]
    ov_headers = [
        "รหัส",
        "ชื่อผลิตภัณฑ์",
        "ชนิดสูตร",
        "ขนาดบรรจุ (g/mL)",
        "พลังงาน/ฐาน (kcal)",
        "พลังงาน/หน่วยบริโภค (kcal)",
        "ผงหรือปริมาตร/1,000 kcal",
        "โปรตีน/1,000 kcal (g)",
        "คาร์บ/1,000 kcal (g)",
        "ไขมัน/1,000 kcal (g)",
        "%P จริง",
        "%C จริง",
        "%F จริง",
        "สัดส่วน P:F:C",
    ]
    for c_idx, h in enumerate(ov_headers, 1):
        cell = ws_ov.cell(5, c_idx, h)
        cell.font = styles["hdr"]
        cell.fill = styles["fill_hdr"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = styles["border_hdr"]

    for idx, (p, sname, cr) in enumerate(coords_map):
        r = 6 + idx
        type_label = "น้ำพร้อมดื่ม" if p["base_type"] == "rtd_liquid" else "ผงชง"
        ov_vals = [
            sname,
            p["trade_th"],
            type_label,
            f"=ROUND('{sname}'!B{cr['row_net_wt']}, 2)",
            f"=ROUND('{sname}'!B{cr['row_base_kcal']}, 2)",
            f"=ROUND('{sname}'!B{cr['row_serving_kcal']}, 2)",
            f"=ROUND('{sname}'!B{cr['row_qty_1000']}, 2)",
            f"=ROUND('{sname}'!F{cr['row_protein']}, 2)",
            f"=ROUND('{sname}'!F{cr['row_carb']}, 2)",
            f"=ROUND('{sname}'!F{cr['row_fat']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_p']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_c']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_f']}, 2)",
            f"{float(p['nominal_pcf'][0]):.0f} : {float(p['nominal_pcf'][1]):.0f} : {float(p['nominal_pcf'][2]):.0f}",
        ]
        for c_idx, val in enumerate(ov_vals, 1):
            cell = ws_ov.cell(r, c_idx, val)
            cell.font = styles["bold"] if c_idx == 1 else styles["data"]
            cell.border = styles["border_data"]
            if idx % 2 == 1:
                cell.fill = styles["fill_zebra"]
            if c_idx in (1, 3, 14):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 2:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0.00"
    _autofit_columns(ws_ov, min_col=1, max_col=len(ov_headers))

    # Populate 01_สรุปพลังงาน_1000kcal
    ws_en.views.sheetView[0].showGridLines = True
    ws_en.freeze_panes = "C5"
    ws_en.cell(1, 1, f"สรุปสัดส่วนการกระจายพลังงานสารอาหารหลัก: {brand_meta['brand_name']}").font = styles["title"]
    ws_en.cell(2, 1, "การกระจายพลังงาน โปรตีน : คาร์โบไฮเดรต : ไขมัน เทียบเคียงมาตรฐานต่อ 1,000 kcal").font = styles["subtitle"]

    en_headers = [
        "รหัสผลิตภัณฑ์",
        "ชื่อทางการค้า",
        "พลังงานเป้าหมาย (kcal)",
        "โปรตีน (g)",
        "พลังงานจากโปรตีน (kcal)",
        "% พลังงานโปรตีน",
        "คาร์บ (g)",
        "พลังงานจากคาร์บ (kcal)",
        "% พลังงานคาร์บ",
        "ไขมัน (g)",
        "พลังงานจากไขมัน (kcal)",
        "% พลังงานไขมัน",
        "รวมพลังงาน (kcal)",
        "รวมสัดส่วน (%)",
    ]
    for c_idx, h in enumerate(en_headers, 1):
        cell = ws_en.cell(4, c_idx, h)
        cell.font = styles["hdr"]
        cell.fill = styles["fill_hdr"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = styles["border_hdr"]

    for idx, (p, sname, cr) in enumerate(coords_map):
        r = 5 + idx
        en_vals = [
            sname,
            p["trade_th"],
            1000.0,
            f"=ROUND('{sname}'!B{cr['row_mac_p']}, 2)",
            f"=ROUND('{sname}'!D{cr['row_mac_p']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_p']}, 2)",
            f"=ROUND('{sname}'!B{cr['row_mac_c']}, 2)",
            f"=ROUND('{sname}'!D{cr['row_mac_c']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_c']}, 2)",
            f"=ROUND('{sname}'!B{cr['row_mac_f']}, 2)",
            f"=ROUND('{sname}'!D{cr['row_mac_f']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_f']}, 2)",
            f"=ROUND('{sname}'!D{cr['row_mac_tot']}, 2)",
            f"=ROUND('{sname}'!E{cr['row_mac_tot']}, 2)",
        ]
        for c_idx, val in enumerate(en_vals, 1):
            cell = ws_en.cell(r, c_idx, val)
            cell.font = styles["bold"] if c_idx in (1, 13, 14) else styles["data"]
            cell.border = styles["border_data"]
            if idx % 2 == 1:
                cell.fill = styles["fill_zebra"]
            if c_idx == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 2:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0.00"
    _autofit_columns(ws_en, min_col=1, max_col=len(en_headers))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))


def generate_brand_readme(
    brand_meta: Dict[str, Any],
    products: List[Dict[str, Any]],
    output_dir: Path,
) -> Path:
    """Generate a Brand README.md with portable relative links to every deliverable."""
    master_name = brand_meta["master_excel"]
    desc = brand_meta.get("description") or f"สารบัญเอกสารและสมุดงาน Excel มาตรฐาน 1,000 kcal (ประกาศ สธ. ฉบับที่ 445) สำหรับ **{brand_meta['brand_name']}**"
    rows = []
    for idx, p in enumerate(products, 1):
        folder = str(p["folder"]).strip("/")
        s1_name, s2_name, xl_name = _filenames(p)
        s1_rel = f"{folder}/{s1_name}"
        s2_rel = f"{folder}/{s2_name}"
        xl_rel = f"{folder}/{xl_name}"
        p_type = "น้ำพร้อมดื่ม" if p["base_type"] == "rtd_liquid" else "ผงชง"
        pcf = f"{float(p['nominal_pcf'][0]):.0f}:{float(p['nominal_pcf'][1]):.0f}:{float(p['nominal_pcf'][2]):.0f}"
        rows.append(
            f"| {idx} | **{p['trade_th']}** ({p['trade_en']}) | {p_type} | {pcf} | "
            f"[Set 1]({s1_rel}) | [Set 2]({s2_rel}) | [Excel]({xl_rel}) |"
        )
    table = "\n".join(rows)
    readme_text = f"""# {brand_meta['brand_name']} — Medical Food Data Pipeline Deliverables

{desc}

- **Brand Master Excel:** [{master_name}]({master_name})
- **จำนวนผลิตภัณฑ์:** {len(products)} รายการ

| ลำดับ | ผลิตภัณฑ์ | รูปแบบ | P:F:C | ฉลาก 360° | 1,000 kcal | Standalone Excel |
|:---:|:---|:---:|:---:|:---:|:---:|:---:|
{table}
"""
    readme_path = output_dir / "README.md"
    readme_path.write_text(readme_text, encoding="utf-8")
    return readme_path


def build_brand_deliverables(
    data_path: str | Path,
    output_dir: str | Path,
    font_name: str = "TH Sarabun New",
    with_readme: bool = False,
    run_audit: bool = False,
    strict_audit: bool = False,
    cohort_min: int = 5,
) -> Dict[str, Any]:
    """
    Generate and normalize all deliverables for a brand from a single .py or .json SSOT file.
    """
    meta, products = load_brand_data(data_path)
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    created_files: List[Path] = []
    excel_groups: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}

    for p in products:
        p_dir = out_dir / p["folder"]
        p_dir.mkdir(parents=True, exist_ok=True)

        s1_name, s2_name, xl_name = _filenames(p)
        set1_path = p_dir / s1_name
        set2_path = p_dir / s2_name

        generate_set1_markdown(p, set1_path)
        generate_set2_markdown(p, set2_path)
        process_set2_markdown(set2_path, nutrient_forms=p.get("nutrient_forms"))
        created_files.extend([set1_path, set2_path])

        excel_groups.setdefault((str(p["folder"]), xl_name), []).append(p)

    for (folder, xl_name), group_products in excel_groups.items():
        standalone_path = out_dir / folder / xl_name
        generate_standalone_excel(group_products, standalone_path, font_name=font_name)
        g_forms = group_products[0].get("nutrient_forms") if len(group_products) == 1 else None
        process_excel_workbook(standalone_path, font_name=font_name, nutrient_forms=g_forms)
        created_files.append(standalone_path)

    master_path = out_dir / meta["master_excel"]
    generate_master_excel(meta, products, master_path, font_name=font_name)
    master_forms = products[0].get("nutrient_forms") if len(products) == 1 else None
    process_excel_workbook(master_path, font_name=font_name, nutrient_forms=master_forms)
    created_files.append(master_path)

    if with_readme:
        created_files.append(generate_brand_readme(meta, products, out_dir))

    audit_result: Optional[Dict[str, Any]] = None
    if run_audit or strict_audit:
        audit_result = audit_products(
            products,
            workspace_root=out_dir,
            cohort_min=cohort_min,
            strict=strict_audit,
        )

    return {
        "brand_name": meta["brand_name"],
        "output_dir": out_dir,
        "product_count": len(products),
        "master_excel": master_path,
        "files": created_files,
        "audit": audit_result,
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Universal Deliverables Generator for Medical Food SSOT Data (.py or .json)"
    )
    parser.add_argument("--data", required=True, help="Path to canonical brand data (.py or .json)")
    parser.add_argument("--output-dir", required=True, help="Target output directory for generated deliverables")
    parser.add_argument("--font", default="TH Sarabun New", help="Excel font name (default: 'TH Sarabun New')")
    parser.add_argument("--with-readme", action="store_true", help="Generate Brand README.md with relative links")
    parser.add_argument("--audit", action="store_true", help="Run pipeline_audit after generation")
    parser.add_argument("--strict", action="store_true", help="Run strict pipeline_audit after generation")
    parser.add_argument("--cohort-min", type=int, default=5, help="Minimum cohort size for outlier detection (default: 5)")
    args = parser.parse_args(argv)

    res = build_brand_deliverables(
        data_path=args.data,
        output_dir=args.output_dir,
        font_name=args.font,
        with_readme=args.with_readme,
        run_audit=args.audit,
        strict_audit=args.strict,
        cohort_min=args.cohort_min,
    )
    print(
        f"=== Generated {len(res['files'])} deliverable(s) for {res['brand_name']} "
        f"({res['product_count']} product(s)) at: {res['output_dir']} ==="
    )
    if res["audit"] is not None:
        audit = res["audit"]
        print(f"Audit Status: {'PASSED' if audit['passed'] else 'FAILED'}")
        for key in ("ratio_errors", "macro_errors", "rdi_errors", "outlier_errors", "parity_errors"):
            for err in audit[key]:
                print(f"  * [{key}] {err}", file=sys.stderr)
        return 0 if audit["passed"] else 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
