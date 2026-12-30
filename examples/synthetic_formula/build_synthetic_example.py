# -*- coding: utf-8 -*-
"""
Builder for Synthetic Formula Worked Example Deliverables.

Delegates atomically to the universal generator `scripts/build_deliverables.py`:
  1. Set 1 Markdown (01_Formula_Alpha_Label.md)
  2. Set 2 Markdown (02_Formula_Alpha_Ingredients_Nutrition_1000kcal.md)
  3. Standalone Excel (Formula_Alpha_Nutrition_1000kcal.xlsx) with 100% dynamic =ROUND(...) formulas
  4. Brand Master Excel (NutriSample_Co_Nutrition_1000kcal.xlsx) with 100% dynamic =ROUND(...) formulas
  5. MOPH 445 normalized columns & sheets
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import List, Optional

THIS_DIR = Path(__file__).resolve().parent
SKILL_ROOT = THIS_DIR.parent.parent
SCRIPTS_DIR = SKILL_ROOT / "skills" / "medical-food-data-pipeline" / "scripts"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from build_deliverables import build_brand_deliverables


def build_all(output_dir: Optional[Path | str] = None) -> Path:
    """
    Build all 4 synthetic deliverables using the universal generator and return output Path.
    """
    target_dir = (THIS_DIR / "output" / "NutriSample_Co") if output_dir is None else Path(output_dir).resolve()
    res = build_brand_deliverables(
        data_path=THIS_DIR / "synthetic_brand_data.py",
        output_dir=target_dir,
        font_name="TH Sarabun New",
        with_readme=False,
    )
    return Path(res["output_dir"])


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Builder for Synthetic Formula Worked Example")
    parser.add_argument("--output-dir", default=None, help="Output directory for synthetic deliverables")
    args = parser.parse_args(argv)

    out_p = build_all(args.output_dir)
    print(f"=== Synthetic Formula Deliverables Generated Successfully at: {out_p} ===")
    return 0


if __name__ == "__main__":
    sys.exit(main())
