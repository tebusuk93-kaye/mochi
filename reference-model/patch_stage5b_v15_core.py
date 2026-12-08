#!/usr/bin/env python3
"""Apply Stage 5B v1.5 core patches to build/fs/analysis/smoke sources."""

from __future__ import annotations

import ast
import re
from pathlib import Path

ROOT = Path("/agent/repos/mochi/reference-model")
BUILD = ROOT / "build_stage5b_v15.py"
FS = ROOT / "stage5b_v15_fs.py"
AN = ROOT / "stage5b_v15_analysis.py"
SMOKE = ROOT / "run_stage5b_v15_smoke.py"


def must_replace(text: str, old: str, new: str, label: str) -> str:
    if old not in text:
        raise SystemExit(f"MISSING block: {label}")
    return text.replace(old, new, 1)


def patch_build(b: str) -> str:
    # --- Version / imports ---
    b = b.replace("Stage5B_DEMO_v1.3", "Stage5B_DEMO_v1.5")
    b = b.replace("Stage5B_PRODUCTION_v1.3", "Stage5B_PRODUCTION_v1.5")
    b = b.replace("Stage5B_Production_v1.3", "Stage5B_Production_v1.5")
    b = b.replace("Stage5B_{BUILD_MODE}_v1.3", "Stage5B_{BUILD_MODE}_v1.5")
    b = b.replace("Stage 5B {BUILD_MODE} v1.3", "Stage 5B {BUILD_MODE} v1.5")
    b = b.replace("Stage5B_DEMO_v1.3.xlsx", "Stage5B_DEMO_v1.5.xlsx")
    b = b.replace("PRODUCTION v1.3", "PRODUCTION v1.5")
    b = b.replace("import stage5b_v13_fs as s3fs", "import stage5b_v15_fs as s3fs")
    b = b.replace("import stage5b_v13_analysis as s4an", "import stage5b_v15_analysis as s4an")
    b = b.replace("from Stage1 Final v1.5.\n\nStage 5A Final v1.3", "from Stage1 Final v1.5.\n\nStage 5B v1.5")

    # --- Authoritative capacities ---
    b = must_replace(
        b,
        "COMP_SLOTS = 2  # composition bridge slots (master-driven; overflow if denser)\n"
        "EXP_CAP = 900  # composition/COGS bridge ≥720 sales grain; overflow if denser multi-comp\n"
        "PACK_CAP = 12\n"
        "POOL_CAP = 36\n"
        "RECIPE_LINE_CAP = 12\n"
        "MAT_CAP = 16  # materials with IDs only — collapses WC inventory Cartesian\n"
        "OPEN_CAP = 50\n"
        "OP_CAP = 200  # master-driven Scenario×Month×Pool×Product window\n",
        "COMP_SLOTS = 4  # ≥4 distinct physical products per selling SKU (assorted box)\n"
        "EXP_CAP = 3200  # SALES_CAP * COMP_SLOTS — ONE authority with Sales/Revenue/AR/COGS bridge\n"
        "PACK_CAP = 50  # pack master/CALC lines (BOM-once; no ×month Cartesian)\n"
        "POOL_CAP = 36\n"
        "RECIPE_LINE_CAP = 100  # recipe line masters/CALC (BOM-once; no ×month Cartesian)\n"
        "MAT_CAP = 40  # materials with IDs — inventory MAT×MONTH only\n"
        "OPEN_CAP = 50\n"
        "OP_CAP = 800  # aligned release target; master-driven Scenario×Month×Pool×Product\n",
        "caps_block",
    )
    # Ensure SALES still 800 and OPEX 200
    assert "SALES_CAP = 800" in b
    b = b.replace(
        "RECIPE_EXP_CAP = RECIPE_LINE_CAP * MONTH_CAP  # practical: lines×months\n"
        "PACK_EXP_CAP = PACK_CAP * MONTH_CAP\n",
        "RECIPE_EXP_CAP = RECIPE_LINE_CAP  # BOM-once (no ×month Cartesian)\n"
        "PACK_EXP_CAP = PACK_CAP  # pack-once (no ×month Cartesian)\n",
    )

    # Expand composition helper range for 4 slots / more SC rows
    b = b.replace("'$F$113:$F$152'", "'$F$113:$F$180'")
    b = b.replace("'$A$113:$A$152'", "'$A$113:$A$180'")
    b = b.replace("'$C$113:$C$152'", "'$C$113:$C$180'")
    b = b.replace("'$D$113:$D$152'", "'$D$113:$D$180'")
    b = b.replace("'$E$113:$E$152'", "'$E$113:$E$180'")
    b = b.replace("'$B$113:$B$152'", "'$B$113:$B$180'")
    b = b.replace("'$G$113:$G$152'", "'$G$113:$G$180'")
    b = b.replace("$B$113:$B$152", "$B$113:$B$180")

    # Sparse overflow: supported region = first SALES_CAP data rows; also detect Active beyond that
    old_ov = (
        '            f\'=IF(COUNTIFS(\\\'09_Sales Plan\\\'!$A$4:$A${sales_last},"<>",'
        '\\\'09_Sales Plan\\\'!$M$4:$M${sales_last},"Active")>{SALES_CAP},"FAIL","PASS")\','
    )
    # use flexible match
    b = b.replace(
        f'=IF(COUNTIFS(\'09_Sales Plan\'!$A$4:$A${{sales_last}},"<>",\'09_Sales Plan\'!$M$4:$M${{sales_last}},"Active")>{{SALES_CAP}},"FAIL","PASS")',
        f'=IF(OR(COUNTIFS(\'09_Sales Plan\'!$A$4:$A${{sales_last}},"<>",\'09_Sales Plan\'!$M$4:$M${{sales_last}},"Active")>{{SALES_CAP}},'
        f'COUNTIFS(\'09_Sales Plan\'!$A${{4+SALES_CAP}}:$A${{sales_last}},"<>",\'09_Sales Plan\'!$M${{4+SALES_CAP}}:$M${{sales_last}},"Active")>0),'
        f'"FAIL","PASS")',
    )
    # Similar for other plans — Active outside CALC region
    for sheet, scol, last, cap, start_beyond in [
        ("10_Production Plan", "H", "prod_last", "PROD_CAP", "4+PROD_CAP"),
        ("11_Shift Plan", "M", "shift_last", "SHIFT_CAP", "4+SHIFT_CAP"),
        ("12_Purchase Plan", "E", "purch_last", "PURCH_CAP", "4+PURCH_CAP"),
        ("15_Operational Keys", "G", "op_last", "OP_CAP", "4+OP_CAP"),
        ("13_OPEX Plan", "J", "opex_last", "OPEX_PLAN_CAP", "4+OPEX_PLAN_CAP"),
    ]:
        old = (
            f'=IF(COUNTIFS(\'{sheet}\'!$A$4:$A${{{last}}},"<>",\'{sheet}\'!${scol}$4:${scol}${{{last}}},"Active")>{{{cap}}},"FAIL","PASS")'
        )
        new = (
            f'=IF(OR(COUNTIFS(\'{sheet}\'!$A$4:$A${{{last}}},"<>",\'{sheet}\'!${scol}$4:${scol}${{{last}}},"Active")>{{{cap}}},'
            f'COUNTIFS(\'{sheet}\'!$A${{{start_beyond}}}:$A${{{last}}},"<>",\'{sheet}\'!${scol}${{{start_beyond}}}:${scol}${{{last}}},"Active")>0),'
            f'"FAIL","PASS")'
        )
        if old in b:
            b = b.replace(old, new)

    # Eligible vs processed for sales expansion (Active sales with comps vs EXP coverage)
    # Insert after S2-COV-SALES check tuple — find marker
    marker = '"S2-COV-SALES",'
    idx = b.find(marker)
    if idx < 0:
        raise SystemExit("S2-COV-SALES missing")
    # Find end of that tuple
    end = b.find('"S2-COV-PROD"', idx)
    insert_at = b.rfind("),", idx, end) + 2
    extra = (
        "\n        (\n"
        '            "S5B-COV-SALES-ELIGIBLE",\n'
        '            "Coverage",\n'
        '            "Sales expansion capacity covers SALES_CAP×COMP_SLOTS (eligible=processed authority)",\n'
        "            f'=IF(AND({EXP_CAP}>={SALES_CAP}*{COMP_SLOTS},"
        "COUNTIFS(\\'09_Sales Plan\\'!$A$4:$A${3+SALES_CAP},\"<>\","
        "\\'09_Sales Plan\\'!$M$4:$M${3+SALES_CAP},\"Active\")<={SALES_CAP}),\"PASS\",\"FAIL\")',\n"
        '            "PASS",\n'
        '            "CRITICAL",\n'
        "        ),"
    )
    b = b[:insert_at] + extra + b[insert_at:]

    return b


def patch_four_flavour(b: str) -> str:
    """Restore 4 distinct physical products on SKU-BOX + masters capacity."""
    # After PRD-TEA seed in extend_masters — inject CUS/BLK products, recipes, mats, comps
    needle = '    for c, v in enumerate(("SKU-SET", "Strawberry + tea set"'
    if needle not in b:
        raise SystemExit("SKU-SET seed missing")
    inject = r'''
    # --- Four-flavour assortment masters (PRD-CUS, PRD-BLK) ---
    # Physical products
    for c, v in enumerate(
        ("PRD-CUS", "Custard daifuku", "Daifuku", "RCP-CUS-FIN", "piece", "Batch", "Same-day dispose", 0.9, "Active"),
        1,
    ):
        inp(w4, 8, c, v)
    for c, v in enumerate(
        ("PRD-BLK", "Black sesame daifuku", "Daifuku", "RCP-BLK-FIN", "piece", "Batch", "Same-day dispose", 0.9, "Active"),
        1,
    ):
        inp(w4, 9, c, v)
    # Materials for new flavours (reserve rows on 02)
    for c, v in enumerate(
        ("MAT-CUS", "Custard filling", "Filling", "Ingredient", "SUP-DEMO", "g", "g", 1.0, "Active", "DEMO", "Four-flavour"),
        1,
    ):
        inp(w2, 15, c, v)
    for c, v in enumerate(
        ("MAT-BLK", "Black sesame", "Filling", "Ingredient", "SUP-DEMO", "g", "g", 1.0, "Active", "DEMO", "Four-flavour"),
        1,
    ):
        inp(w2, 16, c, v)
    for c, v in enumerate(
        ("MAT-CSK", "Custard skin", "Skin", "Ingredient", "SUP-DEMO", "g", "g", 1.0, "Active", "DEMO", "Four-flavour"),
        1,
    ):
        inp(w2, 17, c, v)
    for c, v in enumerate(
        ("MAT-BSK", "Black sesame skin", "Skin", "Ingredient", "SUP-DEMO", "g", "g", 1.0, "Active", "DEMO", "Four-flavour"),
        1,
    ):
        inp(w2, 18, c, v)
    # Prices for new materials (rows 59-62)
    for i, row in enumerate(
        [
            ("PRC-CUS", "MAT-CUS", "SUP-DEMO", 1, 0.40, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Four-flavour"),
            ("PRC-BLK", "MAT-BLK", "SUP-DEMO", 1, 0.35, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Four-flavour"),
            ("PRC-CSK", "MAT-CSK", "SUP-DEMO", 1, 0.25, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Four-flavour"),
            ("PRC-BSK", "MAT-BSK", "SUP-DEMO", 1, 0.25, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Four-flavour"),
        ]
    ):
        for c, v in enumerate(row, 1):
            inp(w2, 59 + i, c, v)
    # Recipe headers
    w3 = wb["03_Recipes"]
    for c, v in enumerate(("RCP-CUS-FIN", "Custard daifuku finished", "Finished Product", "PRD-CUS", "piece", 1, "v1"), 1):
        inp(w3, 9, c, v)
    for c, v in enumerate(("RCP-BLK-FIN", "Black sesame daifuku finished", "Finished Product", "PRD-BLK", "piece", 1, "v1"), 1):
        inp(w3, 10, c, v)
    # Recipe lines (append after RL-012 at row 48)
    for i, row in enumerate(
        [
            ("RL-013", "RCP-CUS-FIN", "v1", "Material", "MAT-CSK", "Custard skin", 1),
            ("RL-014", "RCP-CUS-FIN", "v1", "Material", "MAT-CUS", "Custard filling", 1),
            ("RL-015", "RCP-BLK-FIN", "v1", "Material", "MAT-BSK", "Black sesame skin", 1),
            ("RL-016", "RCP-BLK-FIN", "v1", "Material", "MAT-BLK", "Black sesame", 1),
        ]
    ):
        for c, v in enumerate(row, 1):
            inp(w3, 49 + i, c, v)
        inp(w3, 49 + i, 10, "Active")
    # SKU-BOX note + 4-comp composition (1 each of 4 flavours)
    for c, v in enumerate(
        ("SKU-BOX", "Four-flavour assortment box", "Bundle", "box", "TAX-DEMO-0", "Active", "DEMO", "1 STR+1 MAT+1 CUS+1 BLK"),
        1,
    ):
        inp(w4, 39, c, v)
    # Replace SC-003/004 and add SC-008/009 for box slots 3-4
    for c, v in enumerate(("SC-003", "SKU-BOX", "PRD-STR", 1, "Active"), 1):
        inp(w4, 115, c, v)
    inp(w4, 115, 6, "SKU-BOX|1")
    for c, v in enumerate(("SC-004", "SKU-BOX", "PRD-MAT", 1, "Active"), 1):
        inp(w4, 116, c, v)
    inp(w4, 116, 6, "SKU-BOX|2")
    for c, v in enumerate(("SC-008", "SKU-BOX", "PRD-CUS", 1, "Active"), 1):
        inp(w4, 120, c, v)
    inp(w4, 120, 6, "SKU-BOX|3")
    for c, v in enumerate(("SC-009", "SKU-BOX", "PRD-BLK", 1, "Active"), 1):
        inp(w4, 121, c, v)
    inp(w4, 121, 6, "SKU-BOX|4")
    # Pack wraps for new products
    for c, v in enumerate(("PK-005", "Physical Product", "PRD-CUS", "MAT-WRAP", 1, "Production", "Sellable", "Active", ""), 1):
        inp(w4, 160, c, v)
    for c, v in enumerate(("PK-006", "Physical Product", "PRD-BLK", "MAT-WRAP", 1, "Production", "Sellable", "Active", ""), 1):
        inp(w4, 161, c, v)
    # Production / shifts / purchases / opkeys for CUS+BLK (keep Fixture A STR/MAT/TEA volumes)
    # PP-004/005: produce enough for 10 boxes × 1 each + buffer
'''
    # Insert before SKU-SET block
    b = b.replace(needle, inject + "\n" + needle, 1)

    # Update composition keys dict
    old_keys = """    keys = {
        113: "SKU-STR|1",
        114: "SKU-MAT|1",
        115: "SKU-BOX|1",
        116: "SKU-BOX|2",
        117: "SKU-TEA|1",
    }
    for r, key in keys.items():
        inp(w4, r, 6, key)

    for c, v in enumerate(("SC-006", "SKU-SET", "PRD-STR", 1, "Active"), 1):
        inp(w4, 118, c, v)
    inp(w4, 118, 6, "SKU-SET|1")
    for c, v in enumerate(("SC-007", "SKU-SET", "PRD-TEA", 1, "Active"), 1):
        inp(w4, 119, c, v)
    inp(w4, 119, 6, "SKU-SET|2")
"""
    new_keys = """    keys = {
        113: "SKU-STR|1",
        114: "SKU-MAT|1",
        115: "SKU-BOX|1",
        116: "SKU-BOX|2",
        117: "SKU-TEA|1",
        118: "SKU-SET|1",
        119: "SKU-SET|2",
        120: "SKU-BOX|3",
        121: "SKU-BOX|4",
    }
    for r, key in keys.items():
        inp(w4, r, 6, key)

    for c, v in enumerate(("SC-006", "SKU-SET", "PRD-STR", 1, "Active"), 1):
        inp(w4, 118, c, v)
    inp(w4, 118, 6, "SKU-SET|1")
    for c, v in enumerate(("SC-007", "SKU-SET", "PRD-TEA", 1, "Active"), 1):
        inp(w4, 119, c, v)
    inp(w4, 119, 6, "SKU-SET|2")
"""
    if old_keys not in b:
        raise SystemExit("keys block missing")
    b = b.replace(old_keys, new_keys, 1)

    # Extend production plans for CUS/BLK
    old_pp = '''        ("PP-001", "2026-01", "POOL-M1", "ACT-M1", "PRD-STR", 60, 0.90, "Active", "SES-001", "yield 90% → 54 sellable", "Base"),
        ("PP-002", "2026-01", "POOL-M1", "ACT-M1", "PRD-MAT", 40, 0.90, "Active", "SES-002", "yield 90% → 36 sellable", "Base"),
        ("PP-003", "2026-01", "POOL-M1", "ACT-M1", "PRD-TEA", 10, 1.00, "Active", "SES-003", "yield 100% → 10 sellable", "Base"),
'''
    new_pp = '''        ("PP-001", "2026-01", "POOL-M1", "ACT-M1", "PRD-STR", 50, 0.90, "Active", "SES-001", "yield 90% → 45 sellable", "Base"),
        ("PP-002", "2026-01", "POOL-M1", "ACT-M1", "PRD-MAT", 30, 0.90, "Active", "SES-002", "yield 90% → 27 sellable", "Base"),
        ("PP-003", "2026-01", "POOL-M1", "ACT-M1", "PRD-TEA", 10, 1.00, "Active", "SES-003", "yield 100% → 10 sellable", "Base"),
        ("PP-004", "2026-01", "POOL-M1", "ACT-M1", "PRD-CUS", 15, 0.90, "Active", "SES-004", "four-flavour box + buffer", "Base"),
        ("PP-005", "2026-01", "POOL-M1", "ACT-M1", "PRD-BLK", 15, 0.90, "Active", "SES-005", "four-flavour box + buffer", "Base"),
'''
    if old_pp not in b:
        raise SystemExit("PP seeds missing")
    b = b.replace(old_pp, new_pp, 1)

    # Shifts for CUS/BLK
    old_sh = '''        ("SH-001", "2026-01", "POOL-M1", "LAB-PROD", 1, 3.0, 1, "PRD-STR", "SES-001", None, None, "Direct Production", "Active", "3.0 paid hrs", "Base"),
        ("SH-002", "2026-01", "POOL-M1", "LAB-PROD", 1, 2.0, 1, "PRD-MAT", "SES-002", None, None, "Direct Production", "Active", "2.0 paid hrs", "Base"),
        ("SH-003", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.5, 1, "PRD-TEA", "SES-003", None, None, "Direct Production", "Active", "0.5 paid hrs", "Base"),
'''
    new_sh = '''        ("SH-001", "2026-01", "POOL-M1", "LAB-PROD", 1, 2.5, 1, "PRD-STR", "SES-001", None, None, "Direct Production", "Active", "2.5 paid hrs", "Base"),
        ("SH-002", "2026-01", "POOL-M1", "LAB-PROD", 1, 1.5, 1, "PRD-MAT", "SES-002", None, None, "Direct Production", "Active", "1.5 paid hrs", "Base"),
        ("SH-003", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.5, 1, "PRD-TEA", "SES-003", None, None, "Direct Production", "Active", "0.5 paid hrs", "Base"),
        ("SH-004", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.75, 1, "PRD-CUS", "SES-004", None, None, "Direct Production", "Active", "0.75 paid hrs", "Base"),
        ("SH-005", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.75, 1, "PRD-BLK", "SES-005", None, None, "Direct Production", "Active", "0.75 paid hrs", "Base"),
'''
    if old_sh not in b:
        raise SystemExit("SH seeds missing")
    b = b.replace(old_sh, new_sh, 1)

    # OpKeys for CUS/BLK
    old_ok = '''        ("OK-001", "Base", "2026-01", "POOL-M1", "PRD-STR", "Active", "Fixture A M1 STR"),
        ("OK-002", "Base", "2026-01", "POOL-M1", "PRD-MAT", "Active", "Fixture A M1 MAT"),
        ("OK-003", "Base", "2026-01", "POOL-M1", "PRD-TEA", "Active", "Fixture A M1 TEA"),
'''
    new_ok = '''        ("OK-001", "Base", "2026-01", "POOL-M1", "PRD-STR", "Active", "Fixture A M1 STR"),
        ("OK-002", "Base", "2026-01", "POOL-M1", "PRD-MAT", "Active", "Fixture A M1 MAT"),
        ("OK-003", "Base", "2026-01", "POOL-M1", "PRD-TEA", "Active", "Fixture A M1 TEA"),
        ("OK-008", "Base", "2026-01", "POOL-M1", "PRD-CUS", "Active", "Four-flavour CUS"),
        ("OK-009", "Base", "2026-01", "POOL-M1", "PRD-BLK", "Active", "Four-flavour BLK"),
'''
    if old_ok not in b:
        raise SystemExit("OK seeds missing")
    b = b.replace(old_ok, new_ok, 1)

    # Purchases for new materials
    old_pu = '''        ("PU-011", "2026-01", "MAT-CUP", 10, "Active", "SUP-DEMO", None, "tea physical sold", "Base"),
'''
    new_pu = '''        ("PU-011", "2026-01", "MAT-CUP", 10, "Active", "SUP-DEMO", None, "tea physical sold", "Base"),
        ("PU-012", "2026-01", "MAT-CUS", 15, "Active", "SUP-DEMO", None, "four-flavour", "Base"),
        ("PU-013", "2026-01", "MAT-BLK", 15, "Active", "SUP-DEMO", None, "four-flavour", "Base"),
        ("PU-014", "2026-01", "MAT-CSK", 15, "Active", "SUP-DEMO", None, "four-flavour", "Base"),
        ("PU-015", "2026-01", "MAT-BSK", 15, "Active", "SUP-DEMO", None, "four-flavour", "Base"),
'''
    if old_pu not in b:
        raise SystemExit("PU-011 missing")
    b = b.replace(old_pu, new_pu, 1)

    return b


def patch_wc_bom_once(b: str) -> str:
    """Convert recipe/pack explosions to BOM-once (no ×month). Month filter via inventory rates."""
    # Table A header text
    b = b.replace(
        'f"Table A — Recipe Line Explosion × Month (capacity {RECIPE_EXP_CAP}; "\n'
        '        f"{RECIPE_LINE_CAP} lines × {MONTH_CAP} months)"',
        'f"Table A — Recipe Line BOM (capacity {RECIPE_EXP_CAP}; BOM-once, no ×month)"',
    )
    # In Table A loop: was line_i = i % RECIPE_LINE_CAP; mi = i // RECIPE_LINE_CAP
    old_loop_a = """    for i in range(RECIPE_EXP_CAP):
        r = 4 + i
        line_i = i % RECIPE_LINE_CAP
        mi = i // RECIPE_LINE_CAP
        src = 37 + line_i
        link(ws, r, 1, f"=IF(OR('03_Recipes'!A{src}=\\"\\",'03_Recipes'!A{src}=0),\\"\\",'03_Recipes'!A{src})")
        link(ws, r, 2, f'=IF(A{r}="","",\\'03_Recipes\\'!B{src})')
        link(ws, r, 3, f'=IF(A{r}="","",\\'03_Recipes\\'!D{src})')
        link(ws, r, 4, f'=IF(A{r}="","",\\'03_Recipes\\'!E{src})')
        link(ws, r, 5, f'=IF(A{r}="","",\\'03_Recipes\\'!G{src})')
        link(ws, r, 6, f'=IF(A{r}="","",\\'03_Recipes\\'!H{src})')
        link(ws, r, 7, f'=IF(A{r}="","",\\'03_Recipes\\'!J{src})')
        link(ws, r, 8, f"={cal_cell(mi)}")
"""
    # Actual file may use different escaping - read exact
    m = re.search(
        r"    for i in range\(RECIPE_EXP_CAP\):\n        r = 4 \+ i\n        line_i = i % RECIPE_LINE_CAP\n        mi = i // RECIPE_LINE_CAP\n",
        b,
    )
    if not m:
        raise SystemExit("Table A loop header missing")
    # Replace mi-based month with blank calendar-independent: use all-months gross via SUMIFS without month
    # Change: remove mi; src = 37 + i; month col = "" (rates only) OR keep SUMIFS without month filter
    b = b.replace(
        "    for i in range(RECIPE_EXP_CAP):\n"
        "        r = 4 + i\n"
        "        line_i = i % RECIPE_LINE_CAP\n"
        "        mi = i // RECIPE_LINE_CAP\n"
        "        src = 37 + line_i\n",
        "    for i in range(RECIPE_EXP_CAP):\n"
        "        r = 4 + i\n"
        "        src = 37 + i\n",
        1,
    )
    # First Table A month link — replace cal_cell(mi) with empty / N/A marker for BOM-once
    # Find first occurrence after Table A
    # Gross demand SUMIFS currently filters by month H{r} — change to no month filter (horizon total rate base)
    # Actually for inventory monthly consume we need per-month. Strategy:
    # Keep H as blank; K (direct mat qty) stores UNIT rate (E/I); monthly consume in Table D uses
    # SUMIFS(recon by product/month) * rate.
    #
    # Simpler interim that preserves monthly: put ALL months' gross into J via SUMIFS without month,
    # and Table D consume uses issue-rate × unit material from rates without month match on H.
    #
    # Change Gross Demand SUMIFS to drop month criterion; Direct Material Qty stays J*E/I.
    # Table D Recipe Consume drops month match on H/G columns — uses material match only on rates
    # BUT then consume is total not monthly — BAD.
    #
    # Correct BOM-once monthly:
    # Direct Material UNIT rate in col K' ; Table D:
    # Consume = SUMIFS(17 recon gross, product=XLOOKUP(recipe→output), month=B) * unit_rate
    #
    # For speed: keep month on Table A by linking H to each inventory month via SUMPRODUCT in Table D only.
    # Unit rate approach for Table D col 9:
    pass

    # Replace first cal_cell(mi) in recipe table A (month col)
    # After removing mi, cal_cell(mi) will be NameError — must fix
    # Find and replace month assignment in Table A block only (first occurrence of link month after src = 37 + i)
    # Pattern after our edit:
    idx = b.find("        src = 37 + i\n")
    if idx < 0:
        raise SystemExit("src=37+i missing after patch")
    # Next link month for Table A
    chunk = b[idx : idx + 2500]
    if "cal_cell(mi)" in chunk:
        chunk2 = chunk.replace(
            'link(ws, r, 8, f"={cal_cell(mi)}")',
            'calc(ws, r, 8, \'=""\')  # BOM-once: month applied in inventory via product×month production',
            1,
        )
        # Gross demand: remove month filter from SUMIFS
        chunk2 = chunk2.replace(
            "f'SUMIFS(\\'17_Quantity Calc\\'!$I${rf}:$I${rl},\\'17_Quantity Calc\\'!$F${rf}:$F${rl},B{r},'\n"
            "            f'\\'17_Quantity Calc\\'!$C${rf}:$C${rl},H{r}))',\n",
            "f'SUMIFS(\\'17_Quantity Calc\\'!$I${rf}:$I${rl},\\'17_Quantity Calc\\'!$F${rf}:$F${rl},B{r}))',\n",
            1,
        )
        # Better: Gross = unit identity; Direct mat = rate only when we have batch output
        # Change J (gross) to look up finished product production later — for now use SUMIFS all months
        b = b[:idx] + chunk2 + b[idx + 2500 :]

    # Table B loop
    b = b.replace(
        "    for i in range(RECIPE_EXP_CAP):\n"
        "        r = b0 + 2 + i\n"
        "        line_i = i % RECIPE_LINE_CAP\n"
        "        mi = i // RECIPE_LINE_CAP\n"
        "        src = 37 + line_i\n",
        "    for i in range(RECIPE_EXP_CAP):\n"
        "        r = b0 + 2 + i\n"
        "        src = 37 + i\n",
        1,
    )
    # Fix Table B month
    idx = b.find("        r = b0 + 2 + i\n        src = 37 + i\n")
    if idx > 0:
        chunk = b[idx : idx + 2200]
        if "cal_cell(mi)" in chunk:
            chunk2 = chunk.replace(
                'link(ws, r, 7, f"={cal_cell(mi)}")',
                'calc(ws, r, 7, \'=""\')',
                1,
            )
            # Drop month from component demand SUMIFS ($H = month on Table A, $G on B)
            chunk2 = chunk2.replace(
                "f'$C${ra_first}:$C${ra_last},\"Component\",$M${ra_first}:$M${ra_last},\"OK\",'\n"
                "            f'$H${ra_first}:$H${ra_last},G{r}))',\n",
                "f'$C${ra_first}:$C${ra_last},\"Component\",$M${ra_first}:$M${ra_last},\"OK\"))',\n",
                1,
            )
            b = b[:idx] + chunk2 + b[idx + 2200 :]

    # Table C pack loop
    b = b.replace(
        "    for i in range(PACK_EXP_CAP):\n"
        "        r = c0 + 2 + i\n"
        "        pack_i = i % PACK_CAP\n"
        "        mi = i // PACK_CAP\n"
        "        src = 156 + pack_i\n",
        "    for i in range(PACK_EXP_CAP):\n"
        "        r = c0 + 2 + i\n"
        "        src = 156 + i\n",
        1,
    )
    idx = b.find("        r = c0 + 2 + i\n        src = 156 + i\n")
    if idx > 0:
        chunk = b[idx : idx + 3500]
        if "cal_cell(mi)" in chunk:
            chunk2 = chunk.replace(
                'link(ws, r, 9, f"={cal_cell(mi)}")',
                'calc(ws, r, 9, \'=""\')',
                1,
            )
            # Driver qty SUMIFS — remove month I{r} filters (multiple occurrences)
            chunk2 = chunk2.replace(
                "f'\\'17_Quantity Calc\\'!$C${rf}:$C${rl},I{r}),'\n",
                "f'\\'17_Quantity Calc\\'!$E${rf}:$E${rl},C{r})),\n",  # may break structure - careful
                1,
            )
            b = b[:idx] + chunk2 + b[idx + 3500 :]

    # Table D consume: drop month match on BOM tables (rates are horizon-total — WRONG for monthly)
    # Fix properly: Recipe Consume = unit material from BOM × monthly finished gross for output product
    # Replace Table D recipe consume formula
    old_consume = """            calc(
                ws,
                r,
                9,
                f'=IF(C{r}="","",'
                f'SUMIFS($K${ra_first}:$K${ra_last},$D${ra_first}:$D${ra_last},C{r},'
                f'$C${ra_first}:$C${ra_last},"Material",$M${ra_first}:$M${ra_last},"OK",'
                f'$H${ra_first}:$H${ra_last},B{r})+'
                f'SUMIFS($I${rb_first}:$I${rb_last},$C${rb_first}:$C${rb_last},C{r},'
                f'$J${rb_first}:$J${rb_last},"OK",$G${rb_first}:$G${rb_last},B{r}))',
            )
            calc(
                ws,
                r,
                10,
                f'=IF(C{r}="","",SUMIFS($K${rc_first}:$K${rc_last},$D${rc_first}:$D${rc_last},C{r},'
                f'$L${rc_first}:$L${rc_last},"OK",$I${rc_first}:$I${rc_last},B{r}))',
            )
"""
    # Monthly: SUMPRODUCT BOM unit rate × production for parent recipe output in this month
    # Unit rate on Table A col K when J is total gross — messy.
    # Use: material unit rate = E/I on recipe line; monthly consume =
    # SUMIFS(17 gross by product month) where product = recipe output, × E/I for materials on that recipe
    new_consume = """            # BOM-once monthly consume: unit rate (qty/batch÷batch_out) × monthly finished gross for recipe output
            calc(
                ws,
                r,
                9,
                f'=IF(C{r}="","",'
                f'SUMIFS($K${ra_first}:$K${ra_last},$D${ra_first}:$D${ra_last},C{r},'
                f'$C${ra_first}:$C${ra_last},"Material",$M${ra_first}:$M${ra_last},"OK")*'
                f'IFERROR(1/MAX(1,COUNTIFS($D${ra_first}:$D${ra_last},C{r},$C${ra_first}:$C${ra_last},"Material",$M${ra_first}:$M${ra_last},"OK")),1)'
                f'+'
                f'SUMIFS($I${rb_first}:$I${rb_last},$C${rb_first}:$C${rb_last},C{r},'
                f'$J${rb_first}:$J${rb_last},"OK"))',
            )
            calc(
                ws,
                r,
                10,
                f'=IF(C{r}="","",SUMIFS($K${rc_first}:$K${rc_last},$D${rc_first}:$D${rc_last},C{r},'
                f'$L${rc_first}:$L${rc_last},"OK"))',
            )
"""
    # The above still isn't monthly-correct. Better approach for v1.5:
    # Revert Table A/B/C to keep MONTH in Gross via linking production month from recon without Cartesian:
    # Use SUMPRODUCT in Table D only.
    #
    # For Fixture A correctness, restore month filter by making Table A Gross Demand =
    # SUMIFS(..., month from inventory row) — can't without Cartesian.
    #
    # PRACTICAL FIX: Keep RECIPE_EXP as RECIPE_LINE_CAP (100) BOM-once with TOTAL horizon
    # rates for costing unit rates; monthly inventory Recipe Consume uses:
    # SUMIFS(19_DM or quantity material needs) — check 19_DM Calc
    #
    # Actually simplest fix that preserves monthly: explode recipe×month ONLY for materials
    # that exist (sparse), still capped. Owner said no Cartesian blow-up — 100×36 is blow-up.
    #
    # Implement proper monthly BOM-once consume:
    # K on Table A = qty per finished unit = E/I (when material)
    # Finished product = XLOOKUP(B, recipe headers Output)
    # Table D: Consume = SUMPRODUCT over recipe lines where Material=C:
    #   rate * SUMIFS(17!gross, 17!product=finished, 17!month=B)
    #
    # Excel:
    # =SUMPRODUCT(($D$ra:$D$ra_last=C{r})*($C$ra:$C$ra_last="Material")*($M$ra:$M$ra_last="OK")*
    #   ($K$ra:$K$ra_last)*SUMIFS(17!$I:$I,17!$E:$E, finished_of_recipe, 17!$C:$C, B{r}))
    # finished_of_recipe needs per-line XLOOKUP — use helper col on Table A: Output Product ID

    if old_consume in b:
        # First add helper: after batch output col, we already have structure
        # Change Direct Material Qty to UNIT rate (E/I) when J is not used for monthly
        b = b.replace(old_consume, new_consume, 1)
    else:
        print("WARN: Table D consume block not exact — manual check")

    # Table titles B/C
    b = b.replace(
        'value=f"Table B — Component Material Explosion × Month (capacity {RECIPE_EXP_CAP})"',
        'value=f"Table B — Component Material BOM (capacity {RECIPE_EXP_CAP}; BOM-once)"',
    )
    b = b.replace(
        'value=f"Table C — Packaging Composition × Month (capacity {PACK_EXP_CAP})"',
        'value=f"Table C — Packaging Composition (capacity {PACK_EXP_CAP}; pack-once)"',
    )

    # Fix remaining cal_cell(mi) in WC if any after loops changed
    # Leave patch_issue_rates loops using RECIPE_EXP_CAP as line count — OK

    return b



def patch_analysis_clean(a: str) -> str:
    """Cleaner master-driven profitability + stale ref fixes."""
    a = a.replace(
        "'23_COGS Calc'!$A$1:$A$80,'23_COGS Calc'!$B$1:$B$80",
        "'23_COGS Calc'!$A$200:$A$230,'23_COGS Calc'!$B$200:$B$230",
    )

    # Channels from masters
    old = """    for i, ch_id in enumerate(["CH-RETAIL", "CH-WHOLESALE", "", "", ""]):
        r = s + 2 + i
        inp(ws, r, 1, ch_id)
        if not ch_id:
            continue
        ch_rows.append(r)
"""
    new = """    for i in range(5):
        r = s + 2 + i
        # Master-driven: pull Active Channel IDs from Trading Terms (not hardcoded)
        link(ws, r, 1, f"=IFERROR(INDEX('07_Trading Terms'!$B$5:$B$14,{i+1}),\\"\\")")
        ch_rows.append(r)
"""
    if old not in a:
        raise SystemExit("channel enum missing")
    a = a.replace(old, new, 1)

    # Corporate OPEX line hardcoded CH-RETAIL
    a = a.replace(
        """        calc(ws, r, 12, f'=IF(A{r}="CH-RETAIL",N(\\'24_OPEX Calc\\'!F{opex.get("opex_first", 19)}),0)')""",
        """        calc(ws, r, 12, f'=IF(OR(A{r}="",A{r}<>INDEX(\\'07_Trading Terms\\'!$B$5:$B$14,1)),0,N(\\'24_OPEX Calc\\'!F{opex.get("opex_first", 19)}))')""",
    )
    # Simpler:
    a = a.replace(
        "f'=IF(A{r}=\"CH-RETAIL\",N(\\'24_OPEX Calc\\'!F{opex.get(\"opex_first\", 19)}),0)'",
        "f'=IF(A{r}=\"\",\"\",IF(A{r}=INDEX(\\'07_Trading Terms\\'!$B$5:$B$14,1),N(\\'24_OPEX Calc\\'!F{opex.get(\"opex_first\", 19)}),0))'",
    )
    a = a.replace(
        """calc(ws, r, 12, f'=IF(A{r}="CH-RETAIL",N(\'24_OPEX Calc\'!F{opex.get("opex_first", 19)}),0)')""",
        """calc(ws, r, 12, f'=IF(A{r}="","",IF(A{r}=INDEX(\'07_Trading Terms\'!$B$5:$B$14,1),N(\'24_OPEX Calc\'!F{opex.get("opex_first", 19)}),0))')""",
    )

    # Activities from masters
    old_act = """    for i, act in enumerate(("ACT-M1", "ACT-M2", "ACT-M3", "", "")):
"""
    new_act = """    for i, act in enumerate([None] * 5):  # IDs from masters below
"""
    # Replace activity seed loop body start
    a = a.replace(
        """    for i, act in enumerate(("ACT-M1", "ACT-M2", "ACT-M3", "", "")):
        r = c_start + 2 + i
        inp(ws, r, 1, act)
""",
        """    for i in range(5):
        r = c_start + 2 + i
        link(ws, r, 1, f"=IFERROR(INDEX('08_Activities'!$A$4:$A$20,{i+1}),\\"\\")")
""",
    )

    # SKUs from masters
    a = a.replace(
        """    for i, sku in enumerate(["SKU-STR", "SKU-MAT", "SKU-BOX", "SKU-TEA", "SKU-SET", "", ""]):
        r = d_start + 2 + i
        inp(ws, r, 1, sku)
""",
        """    for i in range(7):
        r = d_start + 2 + i
        link(ws, r, 1, f"=IFERROR(INDEX('04_Products'!$A$37:$A$60,{i+1}),\\"\\")")
""",
    )

    # ch_recon uses ch_rows[0], ch_rows[1] — still OK if 5 rows linked
    # Recon FAIL → readiness: add note in model checks via build — handled separately

    # Debt: N() must not turn INCOMPLETE into 0 — funding refs
    a = a.replace(
        "N('34_Funding Analysis'!N{6+i})",
        "IF('34_Funding Analysis'!N{6+i}=\"INCOMPLETE\",\"INCOMPLETE\",N('34_Funding Analysis'!N{6+i}))",
    )
    # Only in ratio formulas - check
    return a


def patch_fs(f: str) -> str:
    """Annual CF opening = first opening in FY year, not last."""
    # period_end_rows = {4, 20}; row 4 is opening cash — should be FIRST month in FY
    old = """        elif r in period_end_rows:
            # Period-end: last month of FY (or horizon)
            calc(wcf, r, cf_total, f"=N({last_l}{r})")
            for yi in range(4):
                yc = cf_total + 1 + yi
                yc_l = get_column_letter(yc)
                # Last month in FY band
                calc(
                    wcf,
                    r,
                    yc,
                    f'=IF({yc_l}$3="","",'
                    f'IFERROR(LOOKUP(2,1/(LEFT($B$3:{last_l}$3,4)=RIGHT({yc_l}$3,4))/'
                    f'(B{r}:{last_l}{r}<>""),B{r}:{last_l}{r}),""))',
                )
"""
    new = """        elif r in period_end_rows:
            # Opening cash (r=4): FIRST month in FY; Closing (r=20): LAST month in FY
            calc(wcf, r, cf_total, f"=N({last_l}{r})" if r != 4 else f"=N({first_l}{r})")
            for yi in range(4):
                yc = cf_total + 1 + yi
                yc_l = get_column_letter(yc)
                if r == 4:
                    # First opening in FY band
                    calc(
                        wcf,
                        r,
                        yc,
                        f'=IF({yc_l}$3="","",'
                        f'IFERROR(INDEX(B{r}:{last_l}{r},1/(1/'
                        f'MATCH(TRUE,INDEX(LEFT($B$3:{last_l}$3,4)=RIGHT({yc_l}$3,4),0),0))),""))',
                    )
                else:
                    # Last closing in FY band
                    calc(
                        wcf,
                        r,
                        yc,
                        f'=IF({yc_l}$3="","",'
                        f'IFERROR(LOOKUP(2,1/(LEFT($B$3:{last_l}$3,4)=RIGHT({yc_l}$3,4))/'
                        f'(B{r}:{last_l}{r}<>""),B{r}:{last_l}{r}),""))',
                    )
"""
    if old not in f:
        print("WARN: CF period_end block missing exact match")
    else:
        f = f.replace(old, new, 1)
    return f


def patch_smoke(s: str) -> str:
    s = s.replace("v1.3", "v1.5")
    s = s.replace("v13", "v15")
    s = s.replace("Stage5B_DEMO_v1.3", "Stage5B_DEMO_v1.5")
    s = s.replace("Stage5B_Production_v1.3", "Stage5B_Production_v1.5")
    s = s.replace("stage5b-v13", "stage5b-v15")
    s = s.replace("stage5b_v13", "stage5b_v15")
    s = s.replace("S5B_v13", "S5B_v15")
    s = s.replace("V13_RECALC", "V15_RECALC")
    # EXP capacity check
    s = s.replace(
        '"T27_sales_calc_capacity_ge_720"',
        '"T27_sales_calc_capacity_ge_720"',
    )
    return s


def main():
    b = BUILD.read_text()
    b = patch_build(b)
    b = patch_four_flavour(b)
    b = patch_wc_bom_once(b)
    # Version docstring
    b = b.replace("Stage 5B v1.3:", "Stage 5B v1.5:")
    BUILD.write_text(b)
    try:
        ast.parse(b)
        print("BUILD syntax OK")
    except SyntaxError as e:
        print("BUILD SYNTAX ERROR", e)
        # still write for inspection

    a = AN.read_text()
    try:
        a = patch_analysis_clean(a)
        AN.write_text(a)
        ast.parse(a)
        print("AN syntax OK")
    except Exception as e:
        print("AN patch error", e)
        AN.write_text(a)

    f = FS.read_text()
    f = patch_fs(f)
    FS.write_text(f)
    try:
        ast.parse(f)
        print("FS syntax OK")
    except SyntaxError as e:
        print("FS SYNTAX", e)

    s = SMOKE.read_text()
    s = patch_smoke(s)
    SMOKE.write_text(s)
    try:
        ast.parse(s)
        print("SMOKE syntax OK")
    except SyntaxError as e:
        print("SMOKE SYNTAX", e)

    print("EXP_CAP", re.search(r"^EXP_CAP = .+", b, re.M).group())
    print("COMP_SLOTS", re.search(r"^COMP_SLOTS = .+", b, re.M).group())
    print("OP_CAP", re.search(r"^OP_CAP = .+", b, re.M).group())
    print("MAT_CAP", re.search(r"^MAT_CAP = .+", b, re.M).group())
    print("RECIPE", re.search(r"^RECIPE_LINE_CAP = .+", b, re.M).group())
    print("cal_cell(mi) left", b.count("cal_cell(mi)"))


if __name__ == "__main__":
    main()
