# -*- coding: utf-8 -*-
"""
Pipeline Audit Engine for Medical Food & Enteral Nutrition Deliverables.

Validates canonical data.py products and filesystem deliverables against clinical
and regulatory constraints:
  1. Dual-column (v1, v2) consistency (base vs serving ratio)
  2. Macronutrient caloric consistency (4*P + 9*F + 4*C vs base_kcal within 6%,
     supporting dietary fiber and optional polyol/MCT energy adjustments)
  3. Thai RDI 445 plausibility bounds [2.0%, 1000.0%] for micronutrients
     (with ingredients_text & optional nutrient_forms chemical-form awareness)
  4. Cross-product cohort outlier detection (ratio > 10.0 or < 0.1 vs cohort median)
  5. Deliverables parity: Set 2 Markdown (02_*.md), Standalone Excel (*_Nutrition_1000kcal.xlsx),
     Excel formula error detection (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!),
     and optional --strict Set 1 clinical invariants / ingredients sum / normalized sheet checks.
"""

from __future__ import annotations
import argparse
import importlib.util
import json
import re
import statistics
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from unit_normalizer import (
    THAI_RDI_445_STANDARDS,
    canonicalize_nutrient_name,
    normalize_nutrient,
)

_EXCEL_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")


def load_canonical_products(data_py_path: str | Path) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    """
    Dynamically load canonical BRAND_META and PRODUCTS from a .py or .json brand data file.

    Raises ValueError if the file does not conform to the canonical schema contract.
    """
    p_path = Path(data_py_path).resolve()
    if not p_path.is_file():
        raise FileNotFoundError(f"Canonical data file not found: {p_path}")

    suffix = p_path.suffix.lower()
    if suffix == ".json":
        try:
            raw = json.loads(p_path.read_text(encoding="utf-8"))
        except Exception as exc:
            raise ValueError(f"Error parsing JSON module {p_path}: {exc}") from exc
        if not isinstance(raw, dict):
            raise ValueError("JSON brand data root must be an object")
        brand_meta = raw.get("BRAND_META") if "BRAND_META" in raw else raw.get("brand_meta")
        products = raw.get("PRODUCTS") if "PRODUCTS" in raw else raw.get("products")
    else:
        spec = importlib.util.spec_from_file_location("brand_data_module", str(p_path))
        if spec is None or spec.loader is None:
            raise ValueError(f"Unable to load Python module from {p_path}")

        mod = importlib.util.module_from_spec(spec)
        try:
            spec.loader.exec_module(mod)
        except Exception as exc:
            raise ValueError(f"Error executing module {p_path}: {exc}") from exc
        brand_meta = getattr(mod, "BRAND_META", None)
        products = getattr(mod, "PRODUCTS", None)

    if not isinstance(brand_meta, dict):
        raise ValueError("Missing or invalid 'BRAND_META' dict in data module")

    if not isinstance(products, list) or len(products) == 0:
        raise ValueError("Missing or empty 'PRODUCTS' list in data module")

    for idx, prod in enumerate(products):
        if not isinstance(prod, dict):
            raise ValueError(f"Item at index {idx} in PRODUCTS is not a dict")
        if not prod.get("id"):
            raise ValueError(f"Product at index {idx} missing required 'id'")
        if not prod.get("folder"):
            raise ValueError(f"Product '{prod.get('id')}' missing required 'folder'")
        base_kcal = prod.get("base_kcal")
        if not isinstance(base_kcal, (int, float)) or base_kcal <= 0:
            raise ValueError(f"Product '{prod.get('id')}' missing or invalid 'base_kcal' > 0")

        nutrients = prod.get("nutrients")
        if not isinstance(nutrients, list) or len(nutrients) == 0:
            raise ValueError(f"Product '{prod.get('id')}' missing or invalid 'nutrients' list")
        for n_idx, nut in enumerate(nutrients):
            if not isinstance(nut, (list, tuple)) or len(nut) < 4:
                raise ValueError(
                    f"Nutrient {n_idx} in '{prod.get('id')}' must be a 4-tuple (name, unit, val_base, val_serving)"
                )

        exemptions = prod.get("clinical_exemptions")
        if exemptions is not None:
            if not isinstance(exemptions, list) or any(not isinstance(e, str) for e in exemptions):
                raise ValueError(f"Product '{prod.get('id')}' 'clinical_exemptions' must be a list of strings")

        nutrient_forms = prod.get("nutrient_forms")
        if nutrient_forms is not None:
            if not isinstance(nutrient_forms, dict):
                raise ValueError(f"Product '{prod.get('id')}' 'nutrient_forms' must be a dict")

    return brand_meta, products


def _product_ingredients_text(p: Dict[str, Any]) -> str:
    """Join ingredient names and clinical roles into a single context string."""
    parts: List[str] = []
    for ing in p.get("ingredients") or []:
        if isinstance(ing, (list, tuple)):
            parts.extend(str(x) for x in ing if isinstance(x, str))
        elif isinstance(ing, str):
            parts.append(ing)
    return " ".join(parts)


def audit_products(
    products: List[Dict[str, Any]],
    workspace_root: str | Path,
    cohort_min: int = 5,
    strict: bool = False,
) -> Dict[str, Any]:
    """
    Run 5 audit checks across the canonical product list and workspace deliverables.

    Parameters:
      products: List of canonical product dicts
      workspace_root: Root directory containing product folders
      cohort_min: Minimum cohort size before cross-product outlier detection activates
      strict: If True, also enforces Set 1 clinical contraindications, ingredients % sum,
              Set 2 normalized columns, and Excel Normalized sheet + freeze panes.

    Returns dictionary containing pass/fail flag, warnings, and detailed error lists.
    """
    ws_root = Path(workspace_root).resolve()

    ratio_errors: List[str] = []
    macro_errors: List[str] = []
    rdi_errors: List[str] = []
    outlier_errors: List[str] = []
    outlier_skipped: bool = False
    parity_errors: List[str] = []
    warnings: List[str] = []

    macro_keys = {"total_fat", "saturated_fat", "cholesterol", "protein", "total_carbohydrate", "dietary_fiber"}
    excluded_outlier_keys = {"saturated_fat", "cholesterol", "dietary_fiber"}

    # 1. Ratio Errors (Dual-column consistency)
    for p in products:
        p_id = p.get("id", "Unknown")
        expected_ratio: Optional[float] = None
        serving_size = p.get("serving_size") if p.get("serving_size") is not None else p.get("serving_g")
        if p.get("secondary_kcal") and p.get("base_kcal") and float(p["base_kcal"]) > 0:
            expected_ratio = float(p["secondary_kcal"]) / float(p["base_kcal"])
        elif p.get("secondary_value") and p.get("base_value") and float(p["base_value"]) > 0:
            expected_ratio = float(p["secondary_value"]) / float(p["base_value"])
        elif p.get("base_value") and serving_size and float(p["base_value"]) > 0:
            expected_ratio = float(serving_size) / float(p["base_value"])
        elif p.get("base_kcal") and p.get("serving_kcal") and float(p["base_kcal"]) > 0:
            expected_ratio = float(p["serving_kcal"]) / float(p["base_kcal"])

        if expected_ratio is not None and expected_ratio > 0:
            for item in p.get("nutrients", []):
                name, unit, val_base, val_serving = item[0], item[1], item[2], item[3]
                name_str = str(name).strip()
                if "น้ำ" in name_str or "water" in name_str.lower():
                    continue
                if val_base is None or val_serving is None or float(val_base) <= 0:
                    continue

                v_base = float(val_base)
                v_serving = float(val_serving)
                expected_val2 = v_base * expected_ratio
                abs_err = abs(v_serving - expected_val2)
                rel_err = abs_err / expected_val2 if expected_val2 > 0 else 0.0

                if rel_err > 0.08 and abs_err > 0.25:
                    ratio_errors.append(
                        f"[{p_id}] {name_str}: base={v_base}, serving={v_serving}, expected={expected_val2:.2f} "
                        f"(rel_err={rel_err:.3f} > 0.08, abs_err={abs_err:.3f} > 0.25)"
                    )

    # 2. Macronutrient Caloric Consistency & Nominal P:F:C Verification
    for p in products:
        p_id = p.get("id", "Unknown")
        ener = float(p["base_kcal"])
        p_val: Optional[float] = None
        f_val: Optional[float] = None
        c_val: Optional[float] = None
        fiber_val: Optional[float] = None

        for item in p.get("nutrients", []):
            name, unit, val_base, _ = item[0], item[1], item[2], item[3]
            if val_base is None:
                continue
            name_str = str(name).strip()
            canon = canonicalize_nutrient_name(name_str)
            # First-match-wins prevents sub-rows (e.g. secondary fiber rows) from overwriting totals
            if p_val is None and (canon == "protein" or "โปรตีน" in name_str or "protein" in name_str.lower()):
                p_val = float(val_base)
            elif f_val is None and (canon == "total_fat" or "ไขมันทั้งหมด" in name_str or "total fat" in name_str.lower()):
                f_val = float(val_base)
            elif c_val is None and (canon == "total_carbohydrate" or "คาร์โบไฮเดรต" in name_str or "carbohydrate" in name_str.lower()):
                c_val = float(val_base)
            elif fiber_val is None and (canon == "dietary_fiber" or "ใยอาหาร" in name_str or "fiber" in name_str.lower()):
                fiber_val = float(val_base)

        fiber_num = fiber_val if fiber_val is not None else 0.0

        if p_val is not None and f_val is not None and c_val is not None:
            calc_gross = 4.0 * p_val + 9.0 * f_val + 4.0 * c_val
            calc_net = 4.0 * p_val + 9.0 * f_val + 4.0 * max(0.0, c_val - fiber_num) + 2.0 * fiber_num
            candidates = [calc_gross, calc_net]

            # Specialized formulas with MCT (8.3 kcal/g), polyols/maltitol (~2.4 kcal/g), or fermentable fibers
            ing_low = _product_ingredients_text(p).lower()
            if any(
                kw in ing_low
                for kw in (
                    "mct",
                    "maltitol",
                    "มอลทิทอล",
                    "polydextrose",
                    "inulin",
                    "isomaltulose",
                    "sucromalt",
                    "fos",
                    "ใยอาหาร",
                    "fiber",
                )
            ):
                calc_special = 4.0 * p_val + 8.3 * f_val + 4.0 * max(0.0, c_val - fiber_num) + 2.0 * fiber_num
                candidates.append(calc_special)

            min_rel = min(abs(c - ener) / ener for c in candidates)
            if min_rel > 0.06:
                macro_errors.append(
                    f"[{p_id}] Macro energy mismatch: gross={calc_gross:.1f} kcal, net={calc_net:.1f} kcal vs "
                    f"base_kcal={ener:.1f} kcal (min rel_err={min_rel*100:.1f}% > 6%)"
                )

            # Check nominal P:F:C distribution when specified
            nom = p.get("nominal_pcf")
            if isinstance(nom, (tuple, list)) and len(nom) == 3 and calc_gross > 0:
                act_p = (4.0 * p_val / calc_gross) * 100.0
                act_f = (9.0 * f_val / calc_gross) * 100.0
                act_c = (4.0 * c_val / calc_gross) * 100.0
                max_pcf_diff = max(
                    abs(act_p - float(nom[0])),
                    abs(act_f - float(nom[1])),
                    abs(act_c - float(nom[2])),
                )
                if max_pcf_diff > 5.0:
                    msg = (
                        f"[{p_id}] Nominal P:F:C {tuple(nom)} diverges from calculated "
                        f"({act_p:.1f}:{act_f:.1f}:{act_c:.1f}, max_diff={max_pcf_diff:.1f} pp > 5.0 pp)"
                    )
                    if strict:
                        macro_errors.append(msg)
                    else:
                        warnings.append(msg)

    # 3. Thai RDI 445 Micronutrient Plausibility [2.0%, 1000.0%]
    for p in products:
        p_id = p.get("id", "Unknown")
        base_kcal = float(p["base_kcal"])
        exemptions = set(p.get("clinical_exemptions") or [])
        ing_text = _product_ingredients_text(p)
        n_forms = p.get("nutrient_forms")

        for item in p.get("nutrients", []):
            name, unit, val_base, _ = item[0], item[1], item[2], item[3]
            if val_base is None or float(val_base) <= 0:
                continue
            name_str = str(name).strip()
            canon = canonicalize_nutrient_name(name_str)
            if not canon or canon in macro_keys:
                continue
            if canon in exemptions:
                continue
            if canon in THAI_RDI_445_STANDARDS:
                val_1000 = float(val_base) * (1000.0 / base_kcal)
                res = normalize_nutrient(
                    name_str,
                    str(unit),
                    val_1000,
                    ingredients_text=ing_text,
                    nutrient_forms=n_forms,
                )
                norm_val = res["normalized_1000kcal"]
                rdi = float(THAI_RDI_445_STANDARDS[canon]["rdi"])
                if norm_val is not None and rdi > 0:
                    pct_rdi = (norm_val / rdi) * 100.0
                    if pct_rdi < 2.0 or pct_rdi > 1000.0:
                        rdi_errors.append(
                            f"[{p_id}] {name_str} ({canon}): normalized={norm_val:.2f} {res['target_unit']}, "
                            f"rdi={rdi}, %rdi={pct_rdi:.1f}% outside plausible bounds [2.0%, 1000.0%]"
                        )

    # 4. Cross-product Cohort Outlier Detection
    if len(products) < cohort_min:
        outlier_skipped = True
        outlier_errors = []
    else:
        outlier_skipped = False
        cohort_values: Dict[str, List[Tuple[Dict[str, Any], float]]] = {}

        for p in products:
            base_kcal = float(p["base_kcal"])
            ing_text = _product_ingredients_text(p)
            n_forms = p.get("nutrient_forms")
            seen_in_prod: set[str] = set()
            for item in p.get("nutrients", []):
                name, unit, val_base, _ = item[0], item[1], item[2], item[3]
                if val_base is None or float(val_base) <= 0:
                    continue
                name_str = str(name).strip()
                canon = canonicalize_nutrient_name(name_str)
                if not canon or canon in excluded_outlier_keys or canon in seen_in_prod:
                    continue
                seen_in_prod.add(canon)
                val_1000 = float(val_base) * (1000.0 / base_kcal)
                res = normalize_nutrient(
                    name_str,
                    str(unit),
                    val_1000,
                    ingredients_text=ing_text,
                    nutrient_forms=n_forms,
                )
                norm_val = res["normalized_1000kcal"]
                if norm_val is not None and norm_val > 0:
                    cohort_values.setdefault(canon, []).append((p, norm_val))

        for canon, entries in cohort_values.items():
            if len(entries) >= 5:
                vals = [v for _, v in entries]
                med = statistics.median(vals)
                if med > 0:
                    for p, val in entries:
                        p_id = p.get("id", "Unknown")
                        exemptions = set(p.get("clinical_exemptions") or [])
                        if canon in exemptions:
                            continue
                        ratio = val / med
                        if ratio > 10.0 or ratio < 0.1:
                            outlier_errors.append(
                                f"[{p_id}] Outlier for {canon}: val={val:.2f}, cohort_median={med:.2f}, "
                                f"ratio={ratio:.2f} (outside [0.1, 10.0])"
                            )

    # 5. Deliverables Parity & Clinical Invariants Checks
    for p in products:
        p_id = p.get("id", "Unknown")
        folder = p.get("folder", "")
        p_dir = ws_root / folder

        # Ingredients % w/w sum check (strict error, non-strict warning)
        ings = p.get("ingredients")
        if isinstance(ings, list) and len(ings) > 0:
            pct_vals = [float(i[1]) for i in ings if isinstance(i, (list, tuple)) and len(i) >= 2 and isinstance(i[1], (int, float))]
            if pct_vals:
                ing_sum = sum(pct_vals)
                if ing_sum < 98.0 or ing_sum > 101.0:
                    msg = f"[{p_id}] Ingredients % w/w sum is {ing_sum:.2f}% (expected ~100%)"
                    if strict:
                        parity_errors.append(msg)
                    else:
                        warnings.append(msg)

        if not p_dir.is_dir():
            parity_errors.append(f"[{p_id}] Product directory not found: {p_dir}")
            continue

        # Set 1 Markdown verification (strict mode enforces clinical contraindications)
        if p.get("set1_file"):
            s1_cand = p_dir / str(p["set1_file"])
            set1_files = [s1_cand] if s1_cand.is_file() else []
        else:
            set1_files = sorted(p_dir.glob("01_*.md"))
        if strict:
            if not set1_files:
                parity_errors.append(f"[{p_id}] Missing Set 1 Label Markdown ({p.get('set1_file') or '01_*.md'}) in {p_dir}")
            else:
                for s1 in set1_files:
                    try:
                        s1_txt = s1.read_text(encoding="utf-8")
                        s1_low = s1_txt.lower()
                        if "ห้ามให้ทางหลอดเลือดดำ" not in s1_txt and "not for intravenous" not in s1_low:
                            parity_errors.append(
                                f"[{p_id}] Set 1 Markdown {s1.name} missing mandatory IV contraindication warning"
                            )
                    except Exception as exc:
                        parity_errors.append(f"[{p_id}] Error reading Set 1 Markdown {s1.name}: {exc}")

        # Set 2 Markdown verification (explicit file override or all 02_*.md files)
        if p.get("set2_file"):
            s2_cand = p_dir / str(p["set2_file"])
            md_files = [s2_cand] if s2_cand.is_file() else []
        else:
            md_files = sorted(p_dir.glob("02_*.md"))
        if not md_files:
            parity_errors.append(f"[{p_id}] Missing Set 2 Markdown ({p.get('set2_file') or '02_*.md'}) in {p_dir}")
        else:
            for md_f in md_files:
                try:
                    md_content = md_f.read_text(encoding="utf-8")
                    if "1,000" not in md_content and "1000" not in md_content:
                        parity_errors.append(f"[{p_id}] Set 2 Markdown {md_f.name} missing '1,000' or '1000'")
                    if strict:
                        if "หน่วยมาตรฐาน (Thai RDI 445)" not in md_content or "ปริมาณมาตรฐานต่อ 1,000 kcal" not in md_content:
                            parity_errors.append(
                                f"[{p_id}] Set 2 Markdown {md_f.name} missing MOPH 445 normalized columns"
                            )
                except Exception as exc:
                    parity_errors.append(f"[{p_id}] Error reading Markdown file {md_f.name}: {exc}")

        # Standalone Excel verification (explicit file override or all workbooks in product folder)
        if p.get("standalone_excel"):
            xf_cand = p_dir / str(p["standalone_excel"])
            xlsx_files = [xf_cand] if xf_cand.is_file() else []
        else:
            xlsx_files = sorted([f for f in p_dir.glob("*_Nutrition_1000kcal.xlsx") if not f.name.startswith("~$")])
        if not xlsx_files:
            parity_errors.append(f"[{p_id}] Missing {p.get('standalone_excel') or '*_Nutrition_1000kcal.xlsx'} in {p_dir}")
        else:
            for xf in xlsx_files:
                try:
                    wb = openpyxl.load_workbook(str(xf), data_only=False)
                    has_round = False
                    formula_errors: List[str] = []
                    for ws in wb.worksheets:
                        for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
                            for c_idx, cell_val in enumerate(row, 1):
                                if isinstance(cell_val, str):
                                    upper_val = cell_val.upper()
                                    if "=ROUND(" in upper_val:
                                        has_round = True
                                    for err_tok in _EXCEL_ERROR_TOKENS:
                                        if err_tok in upper_val:
                                            formula_errors.append(f"{ws.title}!R{r_idx}C{c_idx}={cell_val}")
                    if not has_round:
                        parity_errors.append(
                            f"[{p_id}] Excel workbook {xf.name} missing '=ROUND(' dynamic formulas"
                        )
                    if formula_errors:
                        parity_errors.append(
                            f"[{p_id}] Excel workbook {xf.name} contains formula errors: {', '.join(formula_errors[:5])}"
                        )
                    if strict:
                        norm_sheet = next(
                            (s for s in wb.sheetnames if s in ("Normalized_1000kcal_445", "02_Normalized_445")),
                            None,
                        )
                        if norm_sheet is None:
                            parity_errors.append(
                                f"[{p_id}] Excel workbook {xf.name} missing Normalized_1000kcal_445 sheet"
                            )
                        elif not wb[norm_sheet].freeze_panes:
                            parity_errors.append(
                                f"[{p_id}] Excel workbook {xf.name} sheet '{norm_sheet}' missing freeze_panes"
                            )
                except Exception as exc:
                    parity_errors.append(f"[{p_id}] Failed parsing Excel workbook {xf.name}: {exc}")

    passed = (
        len(ratio_errors) == 0
        and len(macro_errors) == 0
        and len(rdi_errors) == 0
        and len(outlier_errors) == 0
        and len(parity_errors) == 0
    )

    return {
        "passed": passed,
        "strict": strict,
        "product_count": len(products),
        "ratio_errors": ratio_errors,
        "macro_errors": macro_errors,
        "rdi_errors": rdi_errors,
        "outlier_errors": outlier_errors,
        "outlier_skipped": outlier_skipped,
        "parity_errors": parity_errors,
        "warnings": warnings,
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Pipeline Audit Engine for Medical Food Products")
    parser.add_argument("--data", required=True, help="Path to data.py containing BRAND_META and PRODUCTS")
    parser.add_argument("--workspace", required=True, help="Path to workspace root directory")
    parser.add_argument("--cohort-min", type=int, default=5, help="Minimum cohort size for outlier check (default: 5)")
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Enforce strict clinical & deliverables checks (Set 1 IV warning, ingredients ~100%, normalized columns/sheets, freeze panes)",
    )
    parser.add_argument(
        "--json-report",
        default=None,
        help="Optional path to write a structured JSON audit report",
    )
    args = parser.parse_args(argv)

    try:
        meta, products = load_canonical_products(args.data)
    except Exception as exc:
        print(f"Error loading canonical products: {exc}", file=sys.stderr)
        return 1

    res = audit_products(products, args.workspace, cohort_min=args.cohort_min, strict=args.strict)
    brand_name = meta.get("brand_name", "Unknown")

    if args.json_report:
        report_payload = {"brand_name": brand_name, **res}
        out_path = Path(args.json_report)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(report_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    mode_label = " [STRICT]" if args.strict else ""
    print(f"=== Pipeline Audit Report: {brand_name} ({res['product_count']} product(s)){mode_label} ===")
    print(f"Status: {'PASSED' if res['passed'] else 'FAILED'}")
    if res["outlier_skipped"]:
        print("Cohort Outlier Check: SKIPPED (cohort size < cohort_min)")
    else:
        err_count = len(res["outlier_errors"])
        print(f"Cohort Outlier Check: {'PASSED' if err_count == 0 else f'FAILED ({err_count} errors)'}")

    for err_type in ("ratio_errors", "macro_errors", "rdi_errors", "outlier_errors", "parity_errors"):
        errs = res[err_type]
        if errs:
            print(f"\n--- {err_type.upper()} ({len(errs)}) ---")
            for e in errs:
                print(f"  * {e}")

    if res["warnings"]:
        print(f"\n--- WARNINGS ({len(res['warnings'])}) ---")
        for w in res["warnings"]:
            print(f"  ! {w}")

    return 0 if res["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
