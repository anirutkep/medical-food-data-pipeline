# -*- coding: utf-8 -*-
"""
Unit & Integration tests for Phase 2 (v0.3.0):
  - Canonical Schema v2 (assets/brand_data_schema.json)
  - MOPH 445 Reference (references/moph_445_rules.md)
  - Universal Deliverables Generator (scripts/build_deliverables.py)
"""

from __future__ import annotations

import json
import re
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

PKG_ROOT = Path(__file__).resolve().parent.parent
SKILL_ROOT = PKG_ROOT / "skills" / "medical-food-data-pipeline"
SCRIPTS_DIR = SKILL_ROOT / "scripts"
ASSETS_DIR = SKILL_ROOT / "assets"
REFS_DIR = SKILL_ROOT / "references"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from build_deliverables import build_brand_deliverables, main as build_main
from unit_normalizer import THAI_RDI_445_STANDARDS


def _sample_multi_type_brand_payload() -> dict:
    return {
        "BRAND_META": {
            "brand_name": "NutriSample_Multi",
            "master_excel": "NutriSample_Multi_Nutrition_1000kcal.xlsx",
            "description": "Synthetic two-product brand covering multi-pack sachet powder and RTD liquid.",
        },
        "PRODUCTS": [
            {
                "id": "Formula_Powder_Sachet",
                "folder": "Formula_Powder_Sachet",
                "trade_th": "นิวทริแซมเปิล ซาเช่",
                "trade_en": "NutriSample Sachet Powder",
                "base_type": "powder",
                "base_value": 100.0,
                "base_kcal": 410.0,
                "sachet_count": 5,
                "sachet_g": 74.0,
                "serving_g": 74.0,
                "serving_kcal": 303.4,
                "reconstituted_ml_per_serving": 250.0,
                "nominal_pcf": [18, 31, 51],
                "clinical_exemptions": [],
                "nutrient_forms": {"vitamin_e": "dl-alpha"},
                "contraindications": ["ห้ามใช้ในผู้ป่วยที่มีภาวะกาแลคโตซีเมีย (Galactosemia)"],
                "ingredients": [
                    ["มอลโทเดกซ์ทริน (Maltodextrin)", 47.0, "Complex carbohydrate"],
                    ["โปรตีนนม (Milk protein)", 22.0, "High-quality protein"],
                    ["น้ำมันพืชรวม (Vegetable oil blend)", 14.0, "MUFA & PUFA"],
                    ["ซูโครส (Sucrose)", 9.0, "Fast carbohydrate"],
                    ["ใยอาหารพรีไบโอติก (FOS)", 4.0, "Prebiotic fiber"],
                    ["วิตามินและเกลือแร่พรีมิกซ์ (Premix)", 4.0, "Micronutrients"],
                ],
                "nutrients": [
                    ["พลังงาน (Energy)", "kcal", 410.0, 303.4],
                    ["โปรตีน (Protein)", "g", 18.0, 13.32],
                    ["ไขมันทั้งหมด (Total Fat)", "g", 14.0, 10.36],
                    ["คาร์โบไฮเดรตทั้งหมด (Total Carbohydrate)", "g", 53.0, 39.22],
                    ["ใยอาหาร (FOS)", "g", 4.0, 2.96],
                    ["แคลเซียม (Calcium)", "mg", 350.0, 259.0],
                    ["โพแทสเซียม (Potassium)", "mg", 550.0, 407.0],
                    ["วิตามินอี (Vitamin E)", "mg", 6.0, 4.44],
                ],
            },
            {
                "id": "Formula_RTD_Renal",
                "folder": "Formula_RTD_Renal",
                "trade_th": "นิวทริแซมเปิล อาร์ทีดี สูตรไต",
                "trade_en": "NutriSample RTD Renal",
                "base_type": "rtd_liquid",
                "base_value": 237.0,
                "base_kcal": 425.0,
                "serving_g": 237.0,
                "serving_size": 237.0,
                "serving_unit": "mL",
                "serving_kcal": 425.0,
                "nominal_pcf": [18, 48, 34],
                "clinical_exemptions": ["potassium"],
                "osmolality": "580 mOsm/kg",
                "ingredients": [
                    ["น้ำบริสุทธิ์ (Purified water)", 62.0, "Solvent base"],
                    ["คอร์นไซรัปโซลิด (Corn syrup solid)", 15.0, "Carbohydrate"],
                    ["น้ำมันพืชรวม (Vegetable oil blend)", 10.0, "Healthy fats"],
                    ["เคซีเนต (Caseinate)", 9.0, "Protein source"],
                    ["วิตามิน เกลือแร่ และวัตถุเจือปนอาหาร", 4.0, "Micronutrients & stabilizers"],
                ],
                "nutrients": [
                    ["พลังงาน (Energy)", "kcal", 425.0, 425.0],
                    ["โปรตีน (Protein)", "g", 19.1, 19.1],
                    ["ไขมันทั้งหมด (Total Fat)", "g", 22.7, 22.7],
                    ["คาร์โบไฮเดรตทั้งหมด (Total Carbohydrate)", "g", 36.1, 36.1],
                    ["แคลเซียม (Calcium)", "mg", 250.0, 250.0],
                    ["โพแทสเซียม (Potassium)", "mg", 250.0, 250.0],
                    ["วิตามินอี (Vitamin E)", "mg alpha-TE", 5.0, 5.0],
                ],
            },
        ],
    }


class TestBuildDeliverablesV030(unittest.TestCase):
    """Validate Schema v2, MOPH 445 reference, and universal generator across .json and .py inputs."""

    def test_schema_v2_and_moph_445_reference(self):
        schema_path = ASSETS_DIR / "brand_data_schema.json"
        self.assertTrue(schema_path.is_file(), "Missing assets/brand_data_schema.json")
        schema = json.loads(schema_path.read_text(encoding="utf-8"))
        self.assertIn("BRAND_META", schema.get("required", []))
        self.assertIn("PRODUCTS", schema.get("required", []))
        prod_req = set(schema["properties"]["PRODUCTS"]["items"]["required"])
        for key in ("id", "folder", "base_type", "base_value", "base_kcal", "nutrients", "ingredients"):
            self.assertIn(key, prod_req)
        self.assertEqual(schema["properties"]["PRODUCTS"]["items"]["properties"]["id"]["maxLength"], 31)

        ref_path = REFS_DIR / "moph_445_rules.md"
        self.assertTrue(ref_path.is_file(), "Missing references/moph_445_rules.md")
        ref_text = ref_path.read_text(encoding="utf-8")
        self.assertIn("เรื่อง ฉลากโภชนาการ", ref_text)
        for canon_key in THAI_RDI_445_STANDARDS:
            self.assertIn(canon_key, ref_text, f"moph_445_rules.md missing canonical key: {canon_key}")

    def test_build_multi_type_brand_from_json_and_strict_audit(self):
        payload = _sample_multi_type_brand_payload()
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = Path(tmpdir)
            data_json = tmp_path / "brand_data.json"
            data_json.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            out_dir = tmp_path / "out"

            res = build_brand_deliverables(
                data_path=data_json,
                output_dir=out_dir,
                with_readme=True,
                run_audit=True,
                strict_audit=True,
            )
            self.assertEqual(res["product_count"], 2)
            self.assertTrue(res["audit"]["passed"], f"Strict audit failed: {res['audit']}")

            # Verify sachet accounting (5 x 74g = 370g, 1,517 kcal) & IV warning in Set 1
            s1_sachet = (out_dir / "Formula_Powder_Sachet" / "01_Formula_Powder_Sachet_Label.md").read_text(encoding="utf-8")
            self.assertIn("370.0 g", s1_sachet)
            self.assertIn("1,517.0 kcal", s1_sachet)
            self.assertIn("ห้ามให้ทางหลอดเลือดดำ", s1_sachet)
            self.assertIn("Galactosemia", s1_sachet)
            self.assertIn("100.00%", s1_sachet)

            # Verify Set 2 dl-alpha conversion for Vitamin E (6.0 mg -> 14.63 mg/1000kcal -> x0.5 = 7.32 mg alpha-TE)
            s2_sachet = (out_dir / "Formula_Powder_Sachet" / "02_Formula_Powder_Sachet_Ingredients_Nutrition_1000kcal.md").read_text(encoding="utf-8")
            self.assertIn("หน่วยมาตรฐาน (Thai RDI 445)", s2_sachet)
            self.assertIn("7.32", s2_sachet)
            self.assertIn("ใยอาหาร (FOS)", s2_sachet)

            # Verify RTD liquid volume per 1,000 kcal = (1000/425)*237 = 557.65 mL
            s2_rtd = (out_dir / "Formula_RTD_Renal" / "02_Formula_RTD_Renal_Ingredients_Nutrition_1000kcal.md").read_text(encoding="utf-8")
            self.assertIn("557.65", s2_rtd)

            # Verify Master Excel contains both products dynamically + 02_Normalized_445 with freeze panes
            wb_m = openpyxl.load_workbook(str(out_dir / "NutriSample_Multi_Nutrition_1000kcal.xlsx"), data_only=False)
            for sname in (
                "00_ภาพรวมเปรียบเทียบ_1000kcal",
                "01_สรุปพลังงาน_1000kcal",
                "Formula_Powder_Sachet",
                "Formula_RTD_Renal",
                "02_Normalized_445",
            ):
                self.assertIn(sname, wb_m.sheetnames)
            self.assertEqual(wb_m["00_ภาพรวมเปรียบเทียบ_1000kcal"]["A6"].value, "Formula_Powder_Sachet")
            self.assertEqual(wb_m["00_ภาพรวมเปรียบเทียบ_1000kcal"]["A7"].value, "Formula_RTD_Renal")
            self.assertIn("'Formula_RTD_Renal'!", str(wb_m["00_ภาพรวมเปรียบเทียบ_1000kcal"]["G7"].value))
            self.assertEqual(wb_m["02_Normalized_445"].freeze_panes, "D5")

            # Verify Brand README relative links resolve cleanly
            readme_path = out_dir / "README.md"
            self.assertTrue(readme_path.is_file())
            readme_text = readme_path.read_text(encoding="utf-8")
            for match in re.finditer(r"\[[^\]]+\]\(([^)]+)\)", readme_text):
                target = match.group(1)
                self.assertTrue((out_dir / target).is_file(), f"Broken README link: {target}")

    def test_cli_build_from_py_with_strict_audit(self):
        payload = _sample_multi_type_brand_payload()
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = Path(tmpdir)
            data_py = tmp_path / "sample_brand_data.py"
            data_py.write_text(
                f"BRAND_META = {payload['BRAND_META']!r}\nPRODUCTS = {payload['PRODUCTS']!r}\n",
                encoding="utf-8",
            )
            out_dir = tmp_path / "cli_out"
            rc = build_main([
                "--data", str(data_py),
                "--output-dir", str(out_dir),
                "--with-readme",
                "--audit",
                "--strict",
            ])
            self.assertEqual(rc, 0)
            self.assertTrue((out_dir / "README.md").is_file())
            self.assertTrue((out_dir / "NutriSample_Multi_Nutrition_1000kcal.xlsx").is_file())


if __name__ == "__main__":
    unittest.main()
