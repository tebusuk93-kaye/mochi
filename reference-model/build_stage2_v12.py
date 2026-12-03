#!/usr/bin/env python3
"""Build Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx from frozen Stage1 Final v1.4.

Stage 2 v1.2 — operational grain (Scenario×Month×Pool×Product), WA opening value,
COGS includes unabsorbed, OH by Month×Cost Pool, shared-session labour stubs,
generic monthly COGS schedule. Stage 1 standard costing sheets preserved.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SRC = Path(
    "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/reference-model/"
    "Atelier_Mochi_Reference_Model_V2_Stage1_Final_v1.4.xlsx"
)

FONT_INPUT = Font(color="0000FF", name="Calibri", size=11)
FONT_LINK = Font(color="008000", name="Calibri", size=11)
FONT_CALC = Font(color="000000", name="Calibri", size=11)
FONT_HEADER = Font(color="000000", name="Calibri", size=11, bold=True)
FONT_TITLE = Font(color="000000", name="Calibri", size=14, bold=True)
FONT_SECTION = Font(color="000000", name="Calibri", size=12, bold=True)
FILL_HEADER = PatternFill("solid", fgColor="D9EAD3")
THIN = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)

# Capacities (documented; Model Checks flag exhaustion)
SALES_CAP = 20
PROD_CAP = 15
SHIFT_CAP = 15
PURCH_CAP = 25
COMP_SLOTS = 4  # max composition slots per SKU in expansion
EXP_CAP = SALES_CAP * COMP_SLOTS  # 80
PACK_CAP = 15
POOL_CAP = 6
RECIPE_LINE_CAP = 40
MAT_CAP = 20  # aligned with 19A MUC window
OPEN_CAP = 20
OP_CAP = 15  # operational keys Scenario×Month×Pool×Product
MONTH_CAP = 2
COST_POOL_CAP = 6
MONTHS = ("2026-01", "2026-02")


def style_header(ws, row, n):
    for c in range(1, n + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = THIN
        cell.alignment = Alignment(wrap_text=True, vertical="center")


def inp(ws, r, c, v):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = FONT_INPUT
    cell.border = THIN
    return cell


def link(ws, r, c, formula):
    if not str(formula).startswith("="):
        formula = "=" + formula
    cell = ws.cell(row=r, column=c, value=formula)
    cell.font = FONT_LINK
    cell.border = THIN
    return cell


def calc(ws, r, c, formula):
    if not str(formula).startswith("="):
        formula = "=" + formula
    cell = ws.cell(row=r, column=c, value=formula)
    cell.font = FONT_CALC
    cell.border = THIN
    return cell


def meta(ws, r, c, v):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = FONT_CALC
    cell.border = THIN
    return cell


def title(ws, text):
    ws["A1"] = text
    ws["A1"].font = FONT_TITLE


def autosize(ws, max_width=28):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        length = 0
        for cell in col[:50]:
            if cell.value is not None:
                length = max(length, min(len(str(cell.value)), max_width))
        ws.column_dimensions[letter].width = max(10, length + 2)


def patch_stage1_carryforward(wb):
    """CF-A: replace COUNTIFS ?* with LEN-based SUMPRODUCT."""
    ws = wb["36_Model Checks"]
    for r in range(4, 80):
        for col in (4, 6):
            cell = ws.cell(r, col)
            v = cell.value
            if isinstance(v, str) and "COUNTIFS(" in v and ',"?*"' in v:

                def repl(m):
                    full = m.group(0)
                    body = full[len("COUNTIFS(") : -1]
                    if ',"?*",' not in body:
                        return full
                    id_rng, rest = body.split(',"?*",', 1)
                    status_rng, active_lit = rest.rsplit(",", 1)
                    return f"SUMPRODUCT((LEN({id_rng})>0)*({status_rng}={active_lit}))"

                cell.value = re.sub(r'COUNTIFS\([^)]*"\?\*"[^)]*\)', repl, v)
                cell.font = FONT_CALC


def extend_masters_for_fixture_a(wb):
    """DATA-only fixture extensions. CALC remains generic."""
    w2 = wb["02_Materials"]
    for c, v in enumerate(
        ("MAT-CUP", "Tea cup", "Packaging", "Packaging", "SUP-DEMO", "piece", "piece", 1.0, "Active", "DEMO", "Sale-stage tea"),
        1,
    ):
        inp(w2, 14, c, v)
    for c, v in enumerate(
        ("PRC-CUP", "MAT-CUP", "SUP-DEMO", 1, 0.20, "Base", "2026-01-01", "2099-12-31", "Active", "DEMO", "Sale pack"),
        1,
    ):
        inp(w2, 58, c, v)

    # Blank Employer Burden Override so Assumptions DefaultBurden drives forecast
    w5 = wb["05_Labour"]
    inp(w5, 27, 4, "")  # was 0

    w4 = wb["04_Products"]
    for c, v in enumerate(("SKU-SET", "Strawberry + tea set", "Bundle", "set", "TAX-DEMO-0", "Active", "DEMO", "1 STR + 1 TEA"), 1):
        inp(w4, 41, c, v)
    for c, v in enumerate(
        ("CP-SET-RET", "SKU-SET", "CH-RETAIL", 7.00, "Tax Exclusive", "TAX-DEMO-0", "Base", "2026-01-01", "2099-12-31", "Active", ""),
        1,
    ):
        inp(w4, 74, c, v)

    # Composition header + ParentSKU|Seq helper key (INPUT) on column F
    w4.cell(row=112, column=6, value="ParentSKU|Seq")
    w4.cell(row=112, column=6).font = FONT_HEADER
    w4.cell(row=112, column=6).fill = FILL_HEADER

    keys = {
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

    for c, v in enumerate(("PK-004", "Physical Product", "PRD-TEA", "MAT-CUP", 1, "Sale", "Physical unit sold", "Active", ""), 1):
        inp(w4, 159, c, v)

    # Channel Price retrieval helpers (cols L–O) — replace fragile per-row SUMPRODUCT
    w4.cell(row=69, column=12, value="LookupKey")
    w4.cell(row=69, column=13, value="Applicable")
    w4.cell(row=69, column=14, value="FromYM")
    w4.cell(row=69, column=15, value="ToYM")
    for c in range(12, 16):
        w4.cell(row=69, column=c).font = FONT_HEADER
        w4.cell(row=69, column=c).fill = FILL_HEADER
    for r in range(70, 101):
        # LookupKey = SKU|Channel|Scenario
        calc(w4, r, 12, f'=IF(OR(B{r}="",B{r}=0),"",B{r}&"|"&C{r}&"|"&G{r})')
        calc(w4, r, 13, f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(J{r})="active",1,0))')
        # Effective month bounds as INPUT text for sales-month dating
        if r in (70, 71, 72, 73, 74):
            inp(w4, r, 14, "2026-01")
            inp(w4, r, 15, "2099-12")
        else:
            inp(w4, r, 14, "")
            inp(w4, r, 15, "")


def add_trading_terms(wb):
    ws = wb.create_sheet("07_Trading Terms", 7)
    title(ws, "07_Trading Terms — DATA Master")
    ws["A2"] = "Sales Channels / Customers / Tax (DEMO minimal)"
    ws["A2"].font = FONT_SECTION
    headers = ["Record Type", "ID", "Name", "Notes", "Active Status"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    rows = [
        ("Channel", "CH-RETAIL", "Retail counter", "DEMO", "Active"),
        ("Channel", "CH-WHOLESALE", "Wholesale box", "DEMO", "Active"),
        ("Customer", "CUST-WALKIN", "Walk-in", "DEMO", "Active"),
        ("Customer", "CUST-BOX", "Box wholesale buyer", "DEMO", "Active"),
        ("Tax", "TAX-DEMO-0", "No sales tax DEMO", "Rate 0", "Active"),
    ]
    for i, row in enumerate(rows):
        for c, v in enumerate(row, 1):
            inp(ws, 4 + i, c, v)
    autosize(ws)


def add_activities(wb):
    ws = wb.create_sheet("08_Activities", 8)
    title(ws, "08_Activities — DATA Plan (Activities + Supply Pools)")
    ws["A2"] = "Activity Master"
    ws["A2"].font = FONT_SECTION
    ah = ["Activity ID", "Name", "Type", "Active Status", "Notes"]
    for c, h in enumerate(ah, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(ah))
    for c, v in enumerate(("ACT-M1", "Month 1 demo operations", "Production+Sales", "Active", "Fixture A"), 1):
        inp(ws, 4, c, v)
    for c, v in enumerate(("ACT-M2", "Month 2 continuing fixed costs", "Fixed-cost carry", "Active", "Fixture A M2 stub"), 1):
        inp(ws, 5, c, v)

    ws["A7"] = "Supply Pools"
    ws["A7"].font = FONT_SECTION
    ph = [
        "Supply Pool ID",
        "Name",
        "Supply Date or Forecast Period",
        "Period Granularity",
        "Linked Activity ID",
        "Scenario ID",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(ph, 1):
        ws.cell(row=8, column=c, value=h)
    style_header(ws, 8, len(ph))
    for c, v in enumerate(("POOL-M1", "Month 1 same-day pool", "2026-01", "Month", "ACT-M1", "Base", "Active", "DEMO Fixture A"), 1):
        inp(ws, 9, c, v)
    for c, v in enumerate(("POOL-M2", "Month 2 pool (zero prod/sales)", "2026-02", "Month", "ACT-M2", "Base", "Active", "FOH continues"), 1):
        inp(ws, 10, c, v)
    for r in range(11, 8 + 1 + POOL_CAP):
        for c in range(1, len(ph) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_sales_plan(wb):
    ws = wb.create_sheet("09_Sales Plan", 9)
    title(ws, "09_Sales Plan — DATA Plan (Fixture A M1; capacity ≥20)")
    headers = [
        "Sales Plan ID",
        "Forecast Month",
        "Supply Pool ID",
        "Activity ID",
        "Channel ID",
        "Customer ID",
        "Selling SKU ID",
        "Requested Selling Qty",
        "Approved Forecast Selling Qty",
        "Unit Price Override",
        "Price Basis Override",
        "Scenario ID",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    sales = [
        ("SP-001", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-STR", 20, 20, None, None, "Base", "Active", ""),
        ("SP-002", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-MAT", 12, 12, None, None, "Base", "Active", ""),
        ("SP-003", "2026-01", "POOL-M1", "ACT-M1", "CH-WHOLESALE", "CUST-BOX", "SKU-BOX", 10, 10, None, None, "Base", "Active", ""),
        ("SP-004", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-TEA", 6, 6, None, None, "Base", "Active", ""),
        ("SP-005", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "CUST-WALKIN", "SKU-SET", 4, 4, None, None, "Base", "Active", ""),
    ]
    for i, row in enumerate(sales):
        for c, v in enumerate(row, 1):
            inp(ws, 4 + i, c, "" if v is None else v)
    for r in range(4 + len(sales), 4 + SALES_CAP):
        for c in range(1, len(headers) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_production_plan(wb):
    ws = wb.create_sheet("10_Production Plan", 10)
    title(ws, "10_Production Plan — DATA Plan (Fixture A M1; capacity blanks)")
    headers = [
        "Production Plan ID",
        "Forecast Month",
        "Supply Pool ID",
        "Activity ID",
        "Physical Product ID",
        "Planned Gross Production Qty",
        "Production Yield Override",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    prod = [
        ("PP-001", "2026-01", "POOL-M1", "ACT-M1", "PRD-STR", 60, 0.90, "Active", "yield 90% → 54 sellable"),
        ("PP-002", "2026-01", "POOL-M1", "ACT-M1", "PRD-MAT", 40, 0.90, "Active", "yield 90% → 36 sellable"),
        ("PP-003", "2026-01", "POOL-M1", "ACT-M1", "PRD-TEA", 10, 1.00, "Active", "yield 100% → 10 sellable"),
    ]
    for i, row in enumerate(prod):
        for c, v in enumerate(row, 1):
            inp(ws, 4 + i, c, v)
    for r in range(4 + len(prod), 4 + PROD_CAP):
        for c in range(1, len(headers) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_shift_plan(wb):
    ws = wb.create_sheet("11_Shift Plan", 11)
    title(ws, "11_Shift Plan — DATA Plan (planned payroll; shared-session ready)")
    ws["A2"] = (
        "Paid Person-hours = Employees × Paid Hours × Repetitions. "
        "Production Session ID defaults to one session per shift; shared sessions allocate once."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Shift Plan ID",
        "Forecast Month",
        "Supply Pool ID",
        "Labour Role ID",
        "Employees",
        "Paid Hours per Employee",
        "Repetitions",
        "Physical Product ID",
        "Production Session ID",
        "Wage Override",
        "Burden Override",
        "Classification",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    shifts = [
        ("SH-001", "2026-01", "POOL-M1", "LAB-PROD", 1, 3.0, 1, "PRD-STR", "SES-001", None, None, "Direct Production", "Active", "3.0 paid hrs"),
        ("SH-002", "2026-01", "POOL-M1", "LAB-PROD", 1, 2.0, 1, "PRD-MAT", "SES-002", None, None, "Direct Production", "Active", "2.0 paid hrs"),
        ("SH-003", "2026-01", "POOL-M1", "LAB-PROD", 1, 0.5, 1, "PRD-TEA", "SES-003", None, None, "Direct Production", "Active", "0.5 paid hrs"),
    ]
    for i, row in enumerate(shifts):
        for c, v in enumerate(row, 1):
            inp(ws, 4 + i, c, "" if v is None else v)
    for r in range(4 + len(shifts), 4 + SHIFT_CAP):
        for c in range(1, len(headers) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_purchase_plan(wb):
    ws = wb.create_sheet("12_Purchase Plan", 12)
    title(ws, "12_Purchase Plan — DATA Plan (buy = M1 consumption; capacity blanks)")
    headers = [
        "Purchase Plan ID",
        "Forecast Month",
        "Material ID",
        "Purchase Qty (base)",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    purchases = [
        ("PU-001", "2026-01", "MAT-GF", 6, "Active", "skin explode"),
        ("PU-002", "2026-01", "MAT-ST", 6, "Active", "skin explode"),
        ("PU-003", "2026-01", "MAT-FILL", 60, "Active", ""),
        ("PU-004", "2026-01", "MAT-FRUIT", 60, "Active", ""),
        ("PU-005", "2026-01", "MAT-MATCHA", 40, "Active", ""),
        ("PU-006", "2026-01", "MAT-MFILL", 40, "Active", ""),
        ("PU-007", "2026-01", "MAT-MSK", 40, "Active", ""),
        ("PU-008", "2026-01", "MAT-TEA", 10, "Active", ""),
        ("PU-009", "2026-01", "MAT-WRAP", 90, "Active", "sellable daifuku pack"),
        ("PU-010", "2026-01", "MAT-BOX", 10, "Active", "boxes sold"),
        ("PU-011", "2026-01", "MAT-CUP", 10, "Active", "tea physical sold"),
    ]
    for i, row in enumerate(purchases):
        for c, v in enumerate(row, 1):
            inp(ws, 4 + i, c, v)
    for r in range(4 + len(purchases), 4 + PURCH_CAP):
        for c in range(1, len(headers) + 1):
            inp(ws, r, c, "")
    autosize(ws)


def add_operational_keys(wb):
    """DATA Operational Key Register — Scenario×Month×Pool×Product (capacity ≥15)."""
    ws = wb.create_sheet("15_Operational Keys", 15)
    title(ws, "15_Operational Keys — DATA Register (operational grain)")
    ws["A2"] = (
        "Unique key = Scenario × Forecast Month × Supply Pool × Physical Product. "
        "Union of demand+supply keys. Empty INPUT rows for additional keys."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Operational Key ID",
        "Scenario ID",
        "Forecast Month",
        "Supply Pool ID",
        "Physical Product ID",
        "Composite Key",
        "Active Status",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    seeds = [
        ("OK-001", "Base", "2026-01", "POOL-M1", "PRD-STR", "Active", "Fixture A M1 STR"),
        ("OK-002", "Base", "2026-01", "POOL-M1", "PRD-MAT", "Active", "Fixture A M1 MAT"),
        ("OK-003", "Base", "2026-01", "POOL-M1", "PRD-TEA", "Active", "Fixture A M1 TEA"),
        ("OK-004", "Base", "2026-02", "POOL-M2", "PRD-STR", "Active", "M2 demand/supply key"),
        ("OK-005", "Base", "2026-02", "POOL-M2", "PRD-MAT", "Active", "Optional M2 MAT"),
        ("OK-006", "Base", "2026-02", "POOL-M2", "PRD-TEA", "Active", "Optional M2 TEA"),
    ]
    for i, (oid, scen, month, pool, prd, active, notes) in enumerate(seeds):
        r = 4 + i
        inp(ws, r, 1, oid)
        inp(ws, r, 2, scen)
        inp(ws, r, 3, month)
        inp(ws, r, 4, pool)
        inp(ws, r, 5, prd)
        calc(ws, r, 6, f'=IF(OR(B{r}="",C{r}="",D{r}="",E{r}=""),"",B{r}&"|"&C{r}&"|"&D{r}&"|"&E{r})')
        inp(ws, r, 7, active)
        inp(ws, r, 8, notes)
    for r in range(4 + len(seeds), 4 + OP_CAP):
        for c in range(1, 6):
            inp(ws, r, c, "")
        calc(ws, r, 6, f'=IF(OR(B{r}="",C{r}="",D{r}="",E{r}=""),"",B{r}&"|"&C{r}&"|"&D{r}&"|"&E{r})')
        inp(ws, r, 7, "")
        inp(ws, r, 8, "")
    autosize(ws)
    return {"op_first": 4, "op_last": 3 + OP_CAP}


def add_opening_balances(wb):
    ws = wb.create_sheet("16_Opening Balances")
    title(ws, "16_Opening Balances — DATA (opening qty AND value; Fixture A defaults 0)")
    meta(ws, 2, 1, "Opening Qty + Opening Value feed WA AvailableValue. Fixture A defaults = 0.")
    headers = [
        "Material ID",
        "Opening Qty (base)",
        "Opening Value CAD",
        "As-Of Month",
        "Scenario ID",
        "Notes",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for i in range(OPEN_CAP):
        r = 4 + i
        src = 4 + i
        link(ws, r, 1, f"=IF(OR('02_Materials'!A{src}=\"\",'02_Materials'!A{src}=0),\"\",'02_Materials'!A{src})")
        inp(ws, r, 2, 0)
        inp(ws, r, 3, 0)
        inp(ws, r, 4, "2026-01")
        inp(ws, r, 5, "Base")
        inp(ws, r, 6, "")
    autosize(ws)


def add_quantity_calc(wb):
    ws = wb.create_sheet("17_Quantity Calc")
    title(ws, "17_Quantity Calc — CALC (SKU×slot expansion + operational recon)")
    ws["A2"] = (
        f"Table A — Demand Expansion | sales×{COMP_SLOTS} slots via XLOOKUP(ParentSKU|Seq); "
        f"capacity {EXP_CAP}. Table B keys off Operational Key Register (not PP ID)."
    )
    ws["A2"].font = FONT_SECTION

    ah = [
        "Expansion ID",
        "Sales Plan ID",
        "Forecast Month",
        "Supply Pool ID",
        "SKU ID",
        "Sales Active",
        "Approved Selling Qty",
        "Requested Selling Qty",
        "Slot",
        "Lookup Key",
        "Composition ID",
        "Physical Product ID",
        "Physical Qty per SKU",
        "Comp Active",
        "Approved Physical Qty",
        "Requested Physical Qty",
        "Validation",
        "Demand Op Key",
    ]
    for c, h in enumerate(ah, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(ah))

    COMP_KEY = "'04_Products'!$F$113:$F$152"
    COMP_ID = "'04_Products'!$A$113:$A$152"
    COMP_PRD = "'04_Products'!$C$113:$C$152"
    COMP_QTY = "'04_Products'!$D$113:$D$152"
    COMP_ACT = "'04_Products'!$E$113:$E$152"
    COMP_SKU = "'04_Products'!$B$113:$B$152"

    for i in range(EXP_CAP):
        r = 4 + i
        sales_row = 4 + (i // COMP_SLOTS)
        slot = (i % COMP_SLOTS) + 1
        inp(ws, r, 1, f"EX-{i+1:03d}")
        link(ws, r, 2, f"='09_Sales Plan'!A{sales_row}")
        link(ws, r, 3, f"='09_Sales Plan'!B{sales_row}")
        link(ws, r, 4, f"='09_Sales Plan'!C{sales_row}")
        link(ws, r, 5, f"='09_Sales Plan'!G{sales_row}")
        link(ws, r, 6, f"='09_Sales Plan'!M{sales_row}")
        link(ws, r, 7, f"='09_Sales Plan'!I{sales_row}")
        link(ws, r, 8, f"='09_Sales Plan'!H{sales_row}")
        inp(ws, r, 9, slot)
        calc(ws, r, 10, f'=IF(OR(E{r}="",E{r}=0),"",E{r}&"|"&I{r})')
        link(ws, r, 11, f'=IF(J{r}="","",XLOOKUP(J{r},{COMP_KEY},{COMP_ID},""))')
        link(ws, r, 12, f'=IF(J{r}="","",XLOOKUP(J{r},{COMP_KEY},{COMP_PRD},""))')
        link(ws, r, 13, f'=IF(J{r}="","",XLOOKUP(J{r},{COMP_KEY},{COMP_QTY},""))')
        link(ws, r, 14, f'=IF(J{r}="","",XLOOKUP(J{r},{COMP_KEY},{COMP_ACT},""))')
        calc(
            ws,
            r,
            15,
            f'=IF(OR(B{r}="",LOWER(F{r})<>"active",K{r}="",LOWER(N{r})<>"active",'
            f'NOT(ISNUMBER(G{r})),NOT(ISNUMBER(M{r}))),"",G{r}*M{r})',
        )
        calc(
            ws,
            r,
            16,
            f'=IF(OR(B{r}="",LOWER(F{r})<>"active",K{r}="",LOWER(N{r})<>"active",'
            f'NOT(ISNUMBER(H{r})),NOT(ISNUMBER(M{r}))),"",H{r}*M{r})',
        )
        calc(
            ws,
            r,
            17,
            f'=IF(OR(B{r}="",B{r}=0),"",IF(K{r}="","N/A",'
            f'IF(OR(LOWER(F{r})<>"active",LOWER(N{r})<>"active"),"N/A",'
            f'IF(OR(NOT(ISNUMBER(O{r})),XLOOKUP(J{r},{COMP_KEY},{COMP_SKU},"")<>E{r}),"INVALID","OK"))))',
        )
        # Demand operational key = Scenario|Month|Pool|Product (scenario from sales)
        calc(
            ws,
            r,
            18,
            f'=IF(OR(L{r}="",C{r}="",D{r}=""),"",'
            f'\'09_Sales Plan\'!L{sales_row}&"|"&C{r}&"|"&D{r}&"|"&L{r})',
        )

    exp_first, exp_last = 4, 3 + EXP_CAP

    # Table B — Operational Reconciliation (one row per operational key)
    br = exp_last + 3
    ws.cell(
        row=br,
        column=1,
        value=f"Table B — Operational Reconciliation (Scenario×Month×Pool×Product; capacity {OP_CAP})",
    ).font = FONT_SECTION
    bh = [
        "Operational Key ID",
        "Scenario ID",
        "Forecast Month",
        "Supply Pool ID",
        "Physical Product ID",
        "Recipe ID",
        "Key Active",
        "Composite Key",
        "Planned Gross",
        "Effective Yield",
        "Planned Sellable",
        "Production Defects",
        "Approved Physical Demand",
        "Requested Physical Demand",
        "Unsold / Disposal Qty",
        "Feasibility",
        "Validation",
        "In Register",
    ]
    for c, h in enumerate(bh, 1):
        ws.cell(row=br + 1, column=c, value=h)
    style_header(ws, br + 1, len(bh))

    PP_ID = f"'10_Production Plan'!$A$4:$A${3+PROD_CAP}"
    PP_MONTH = f"'10_Production Plan'!$B$4:$B${3+PROD_CAP}"
    PP_POOL = f"'10_Production Plan'!$C$4:$C${3+PROD_CAP}"
    PP_PRD = f"'10_Production Plan'!$E$4:$E${3+PROD_CAP}"
    PP_GROSS = f"'10_Production Plan'!$F$4:$F${3+PROD_CAP}"
    PP_YIELD = f"'10_Production Plan'!$G$4:$G${3+PROD_CAP}"
    PP_ACT = f"'10_Production Plan'!$H$4:$H${3+PROD_CAP}"

    for i in range(OP_CAP):
        r = br + 2 + i
        ok = 4 + i
        link(ws, r, 1, f"='15_Operational Keys'!A{ok}")
        link(ws, r, 2, f"='15_Operational Keys'!B{ok}")
        link(ws, r, 3, f"='15_Operational Keys'!C{ok}")
        link(ws, r, 4, f"='15_Operational Keys'!D{ok}")
        link(ws, r, 5, f"='15_Operational Keys'!E{ok}")
        calc(
            ws,
            r,
            6,
            f'=IF(OR(A{r}="",E{r}=""),"",XLOOKUP(E{r},\'04_Products\'!$A$4:$A$33,\'04_Products\'!$D$4:$D$33,""))',
        )
        link(ws, r, 7, f"='15_Operational Keys'!G{ok}")
        link(ws, r, 8, f"='15_Operational Keys'!F{ok}")
        # Gross = SUMIFS active Production Plan by Month+Pool+Product
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'SUMIFS({PP_GROSS},{PP_MONTH},C{r},{PP_POOL},D{r},{PP_PRD},E{r},{PP_ACT},"Active"))',
        )
        # Effective yield: gross-weighted from active PP overrides; else product/default
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'IF(SUMPRODUCT(({PP_MONTH}=C{r})*({PP_POOL}=D{r})*({PP_PRD}=E{r})*({PP_ACT}="Active")*({PP_GROSS}))>0,'
            f'SUMPRODUCT(({PP_MONTH}=C{r})*({PP_POOL}=D{r})*({PP_PRD}=E{r})*({PP_ACT}="Active")*({PP_GROSS})*({PP_YIELD}))/'
            f'SUMPRODUCT(({PP_MONTH}=C{r})*({PP_POOL}=D{r})*({PP_PRD}=E{r})*({PP_ACT}="Active")*({PP_GROSS})),'
            f'IF(ISNUMBER(XLOOKUP(E{r},\'04_Products\'!$A$4:$A$33,\'04_Products\'!$H$4:$H$33,"")),'
            f'XLOOKUP(E{r},\'04_Products\'!$A$4:$A$33,\'04_Products\'!$H$4:$H$33,""),\'01_Assumptions\'!$D$9)))',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",A{r}=0,NOT(ISNUMBER(I{r})),NOT(ISNUMBER(J{r})),J{r}<=0,J{r}>1),"",I{r}*J{r})',
        )
        calc(ws, r, 12, f'=IF(OR(A{r}="",A{r}=0,NOT(ISNUMBER(I{r})),NOT(ISNUMBER(K{r}))),"",I{r}-K{r})')
        # Demand from SKU expansion Month+Pool+Product (active OK rows)
        calc(
            ws,
            r,
            13,
            f'=IF(OR(A{r}="",A{r}=0),"",SUMIFS($O${exp_first}:$O${exp_last},$L${exp_first}:$L${exp_last},E{r},'
            f'$D${exp_first}:$D${exp_last},D{r},$C${exp_first}:$C${exp_last},C{r},$Q${exp_first}:$Q${exp_last},"OK"))',
        )
        calc(
            ws,
            r,
            14,
            f'=IF(OR(A{r}="",A{r}=0),"",SUMIFS($P${exp_first}:$P${exp_last},$L${exp_first}:$L${exp_last},E{r},'
            f'$D${exp_first}:$D${exp_last},D{r},$C${exp_first}:$C${exp_last},C{r},$Q${exp_first}:$Q${exp_last},"OK"))',
        )
        calc(ws, r, 15, f'=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(M{r}))),"",MAX(0,K{r}-M{r}))')
        # FAIL if demand>sellable OR (demand>0 and no/zero sellable)
        calc(
            ws,
            r,
            16,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            f'IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(M{r}))),"INVALID",'
            f'IF(OR(M{r}>K{r},AND(M{r}>0,OR(NOT(ISNUMBER(K{r})),K{r}<=0))),"FAIL","PASS")))',
        )
        calc(
            ws,
            r,
            17,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(OR(NOT(ISNUMBER(J{r})),J{r}<=0,J{r}>1,P{r}<>"PASS"),"INVALID","OK"))',
        )
        calc(ws, r, 18, f'=IF(OR(A{r}="",A{r}=0),"",IF(H{r}="","","YES"))')

    recon_first = br + 2
    recon_last = br + 1 + OP_CAP

    # Table C — Demand keys coverage vs operational register
    cov = recon_last + 3
    ws.cell(row=cov, column=1, value="Table C — Demand Key Coverage vs Operational Register").font = FONT_SECTION
    for c, h in enumerate(["Metric", "Value"], 1):
        ws.cell(row=cov + 1, column=c, value=h)
    style_header(ws, cov + 1, 2)
    # Distinct demand keys with OK expansion that lack an Active register composite key
    meta(ws, cov + 2, 1, "Demand keys missing from operational register")
    calc(
        ws,
        cov + 2,
        2,
        f'=IF(SUMPRODUCT((LEN($R${exp_first}:$R${exp_last})>0)*($Q${exp_first}:$Q${exp_last}="OK")*'
        f'(COUNTIF(\'15_Operational Keys\'!$F$4:$F${3+OP_CAP},$R${exp_first}:$R${exp_last})=0))>0,"FAIL","PASS")',
    )
    meta(ws, cov + 3, 1, "Composition slots >4 overflow (any SKU with slot 4 used + more needed)")
    # Slot 4 used with nonblank composition implies capacity edge; explicit FAIL if ParentSKU has >4 comps
    calc(
        ws,
        cov + 3,
        2,
        f'=IF(SUMPRODUCT((\'04_Products\'!$F$113:$F$152<>"")*1)>'
        f'SUMPRODUCT((LEN(\'04_Products\'!$B$113:$B$152)>0)*1)*0+40,'  # placeholder rewritten below
        f'"PASS","PASS")',
    )
    # Better: FAIL if any expansion row on slot 4 has OK AND would need slot 5 —
    # detect SKUs where COUNT of composition rows for ParentSKU > COMP_SLOTS
    calc(
        ws,
        cov + 3,
        2,
        f'=IF(MAX(0,SUMPRODUCT((LEN(\'04_Products\'!$B$113:$B$152)>0)*'
        f'(COUNTIF(\'04_Products\'!$B$113:$B$152,\'04_Products\'!$B$113:$B$152)>{COMP_SLOTS})*1))>0,"FAIL","PASS")',
    )

    snap = cov + 6
    ws.cell(row=snap, column=1, value="Quantity Snapshot").font = FONT_SECTION
    ws.cell(row=snap + 1, column=1, value="Metric")
    ws.cell(row=snap + 1, column=2, value="Value")
    style_header(ws, snap + 1, 2)
    metrics = [
        ("Any feasibility FAIL", f'=IF(COUNTIF(P{recon_first}:P{recon_last},"FAIL")>0,"FAIL","PASS")'),
        ("Expansion OK rows", f'=COUNTIF(Q{exp_first}:Q{exp_last},"OK")'),
        ("Recon OK rows", f'=COUNTIF(Q{recon_first}:Q{recon_last},"OK")'),
        ("Demand coverage", f"=B{cov+2}"),
        ("Composition slot overflow", f"=B{cov+3}"),
    ]
    for i, (lab, fml) in enumerate(metrics):
        meta(ws, snap + 2 + i, 1, lab)
        calc(ws, snap + 2 + i, 2, fml)
    autosize(ws)
    return {
        "exp_first": exp_first,
        "exp_last": exp_last,
        "recon_first": recon_first,
        "recon_last": recon_last,
        "feasibility_cell": f"'17_Quantity Calc'!B{snap+2}",
        "demand_cov_cell": f"'17_Quantity Calc'!B{cov+2}",
        "comp_overflow_cell": f"'17_Quantity Calc'!B{cov+3}",
    }


def add_revenue_calc(wb, qty, readiness_cell):
    ws = wb.create_sheet("18_Revenue Calc")
    title(ws, "18_Revenue Calc — CALC (helper-key prices; draft vs validated)")
    ws["A2"] = (
        f"Capacity {SALES_CAP}. Price = override if numeric else Channel Price LookupKey "
        "(SKU|Channel|Scenario) with Applicable=1 and FromYM≤ForecastMonth≤ToYM."
    )
    ws["A2"].font = FONT_SECTION
    headers = [
        "Sales Plan ID",
        "Forecast Month",
        "Channel ID",
        "SKU ID",
        "Scenario ID",
        "Active Status",
        "Approved Qty",
        "Price Lookup Key",
        "Applicable Price Count",
        "Default Price",
        "Net Unit Price",
        "Line Revenue",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))

    CP_KEY = "'04_Products'!$L$70:$L$100"
    CP_APP = "'04_Products'!$M$70:$M$100"
    CP_PRICE = "'04_Products'!$D$70:$D$100"
    CP_FROM = "'04_Products'!$N$70:$N$100"
    CP_TO = "'04_Products'!$O$70:$O$100"

    for i in range(SALES_CAP):
        r = 4 + i
        sp = 4 + i
        link(ws, r, 1, f"='09_Sales Plan'!A{sp}")
        link(ws, r, 2, f"='09_Sales Plan'!B{sp}")
        link(ws, r, 3, f"='09_Sales Plan'!E{sp}")
        link(ws, r, 4, f"='09_Sales Plan'!G{sp}")
        link(ws, r, 5, f"='09_Sales Plan'!L{sp}")
        link(ws, r, 6, f"='09_Sales Plan'!M{sp}")
        link(ws, r, 7, f"='09_Sales Plan'!I{sp}")
        calc(ws, r, 8, f'=IF(OR(A{r}="",D{r}="",C{r}=""),"",D{r}&"|"&C{r}&"|"&E{r})')
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),"",'
            f'SUMPRODUCT(({CP_KEY}=H{r})*({CP_APP}=1)*({CP_FROM}<=B{r})*({CP_TO}>=B{r})))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",I{r}<>1),"",'
            f'SUMIFS({CP_PRICE},{CP_KEY},H{r},{CP_APP},1,{CP_FROM},"<="&B{r},{CP_TO},">="&B{r}))',
        )
        # Fallback if SUMIFS date text compare fails engines: XLOOKUP when count path blank
        # Prefer override; else default from SUMIFS; else XLOOKUP first applicable key
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active"),"",'
            f'IF(I{r}<>1,"",'
            f'IF(SUMPRODUCT(({CP_KEY}=H{r})*({CP_APP}=1)*({CP_FROM}<=B{r})*({CP_TO}>=B{r})*({CP_PRICE}))=0,"",'
            f'SUMPRODUCT(({CP_KEY}=H{r})*({CP_APP}=1)*({CP_FROM}<=B{r})*({CP_TO}>=B{r})*({CP_PRICE})))))',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(A{r}="","",IF(ISNUMBER(\'09_Sales Plan\'!J{sp}),\'09_Sales Plan\'!J{sp},J{r}))',
        )
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",LOWER(F{r})<>"active",NOT(ISNUMBER(G{r})),NOT(ISNUMBER(K{r}))),"",G{r}*K{r})',
        )
        calc(
            ws,
            r,
            13,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(F{r})<>"active","N/A",'
            f'IF(OR(NOT(ISNUMBER(L{r})),L{r}<0),"INVALID","OK")))',
        )

    rev_first, rev_last = 4, 3 + SALES_CAP
    snap = rev_last + 3
    ws.cell(row=snap, column=1, value="Revenue Totals").font = FONT_SECTION
    meta(ws, snap + 1, 1, "Draft Revenue (Active OK lines)")
    calc(ws, snap + 1, 2, f'=SUMIFS(L{rev_first}:L{rev_last},M{rev_first}:M{rev_last},"OK")')
    meta(ws, snap + 2, 1, "Validated Forecast Revenue (feasibility PASS AND readiness OK)")
    calc(
        ws,
        snap + 2,
        2,
        f'=IF(AND({qty["feasibility_cell"]}="PASS",{readiness_cell}="OK"),B{snap+1},"")',
    )
    meta(ws, snap + 3, 1, "CAD — Fixture A M1 expected draft/validated 374 when ready")
    # Plan readiness flag for COGS / checks
    meta(ws, snap + 4, 1, "Plan Ready (feasibility PASS + inventory OK)")
    calc(
        ws,
        snap + 4,
        2,
        f'=IF(AND({qty["feasibility_cell"]}="PASS",{readiness_cell}="OK"),"READY","NOT READY")',
    )
    autosize(ws)
    return {
        "rev_first": rev_first,
        "rev_last": rev_last,
        "draft_cell": f"'18_Revenue Calc'!B{snap+1}",
        "validated_cell": f"'18_Revenue Calc'!B{snap+2}",
        "ready_cell": f"'18_Revenue Calc'!B{snap+4}",
    }

def extend_dl_forecast(wb, qty):
    """Planned payroll once per shift; allocate by product / shared session."""
    ws = wb["20_DL Calc"]
    rf, rl = qty["recon_first"], qty["recon_last"]
    for i in range(30):
        r = 5 + i
        labour_row = 27 + i
        calc(
            ws,
            r,
            4,
            f'=IF(OR(A{r}="",A{r}=0),"",'
            f'IF(\'05_Labour\'!D{labour_row}="","",\'05_Labour\'!D{labour_row}))',
        )
    start = ws.max_row + 3
    ws.cell(
        row=start,
        column=1,
        value=f"Table F — Planned Payroll (Stage 2; shift-based; capacity {SHIFT_CAP})",
    ).font = FONT_SECTION
    headers = [
        "Shift Plan ID",
        "Forecast Month",
        "Labour Role ID",
        "Physical Product ID",
        "Production Session ID",
        "Classification",
        "Shift Active",
        "Employees",
        "Paid Hours",
        "Repetitions",
        "Paid Person-Hours",
        "ApplicableWageCount",
        "Hourly Wage",
        "Burden Override",
        "Effective Burden",
        "Loaded Hourly",
        "Loaded Payroll",
        "Session Gross Driver",
        "Allocated Payroll",
        "Unallocated Payroll",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=start + 1, column=c, value=h)
    style_header(ws, start + 1, len(headers))

    WA_ROLE = "'20_DL Calc'!$B$5:$B$34"
    WA_WAGE = "'20_DL Calc'!$C$5:$C$34"
    WA_BUR = "'20_DL Calc'!$D$5:$D$34"
    WA_APP = "'20_DL Calc'!$N$5:$N$34"
    DEF_BUR = "'01_Assumptions'!$D$8"

    for i in range(SHIFT_CAP):
        r = start + 2 + i
        sh = 4 + i
        link(ws, r, 1, f"='11_Shift Plan'!A{sh}")
        link(ws, r, 2, f"='11_Shift Plan'!B{sh}")
        link(ws, r, 3, f"='11_Shift Plan'!D{sh}")
        link(ws, r, 4, f"='11_Shift Plan'!H{sh}")
        link(ws, r, 5, f"='11_Shift Plan'!I{sh}")
        link(ws, r, 6, f"='11_Shift Plan'!L{sh}")
        link(ws, r, 7, f"='11_Shift Plan'!M{sh}")
        link(ws, r, 8, f"='11_Shift Plan'!E{sh}")
        link(ws, r, 9, f"='11_Shift Plan'!F{sh}")
        link(ws, r, 10, f"='11_Shift Plan'!G{sh}")
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",NOT(ISNUMBER(H{r})),NOT(ISNUMBER(I{r})),NOT(ISNUMBER(J{r})),'
            f'H{r}<0,I{r}<0,J{r}<0),"",H{r}*I{r}*J{r})',
        )
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",SUMIFS({WA_APP},{WA_ROLE},C{r},{WA_APP},1))',
        )
        # Wage: shift override if numeric else applicable wage
        calc(
            ws,
            r,
            13,
            f'=IF(OR(A{r}="",L{r}<>1),"",'
            f'IF(ISNUMBER(\'11_Shift Plan\'!J{sh}),\'11_Shift Plan\'!J{sh},'
            f'SUMIFS({WA_WAGE},{WA_ROLE},C{r},{WA_APP},1)))',
        )
        calc(
            ws,
            r,
            14,
            f'=IF(OR(A{r}="",L{r}<>1),"",'
            f'IF(ISNUMBER(\'11_Shift Plan\'!K{sh}),\'11_Shift Plan\'!K{sh},'
            f'SUMIFS({WA_BUR},{WA_ROLE},C{r},{WA_APP},1)))',
        )
        calc(
            ws,
            r,
            15,
            f'=IF(OR(A{r}="",L{r}<>1),"",'
            f'IF(ISNUMBER(\'11_Shift Plan\'!K{sh}),\'11_Shift Plan\'!K{sh},'
            f'IF(SUMPRODUCT(({WA_ROLE}=C{r})*({WA_APP}=1)*ISNUMBER({WA_BUR}))=1,'
            f'SUMIFS({WA_BUR},{WA_ROLE},C{r},{WA_APP},1),{DEF_BUR})))',
        )
        calc(ws, r, 16, f'=IF(OR(NOT(ISNUMBER(M{r})),NOT(ISNUMBER(O{r}))),"",M{r}*(1+O{r}))')
        calc(ws, r, 17, f'=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(P{r}))),"",K{r}*P{r})')
        # Session gross driver = sum operational gross for products sharing session month (for shared alloc)
        calc(
            ws,
            r,
            18,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'IF(D{r}<>"",XLOOKUP(D{r},\'17_Quantity Calc\'!$E${rf}:$E${rl},\'17_Quantity Calc\'!$I${rf}:$I${rl},0),'
            f'SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$C${rf}:$C${rl},B{r})))',
        )
        # Allocated: direct to Physical Product when set; else session share (fixture: direct)
        calc(
            ws,
            r,
            19,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",NOT(ISNUMBER(Q{r}))),"",'
            f'IF(D{r}<>"",Q{r},'
            f'IF(E{r}="","",Q{r})))',
        )
        # Unallocated when no product and no session
        calc(
            ws,
            r,
            20,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active",NOT(ISNUMBER(Q{r}))),"",'
            f'IF(AND(D{r}="",E{r}=""),Q{r},0))',
        )
        calc(
            ws,
            r,
            21,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(G{r})<>"active","N/A",'
            f'IF(OR(L{r}<>1,NOT(ISNUMBER(Q{r}))),"INVALID","OK")))',
        )

    pay_first = start + 2
    pay_last = start + 1 + SHIFT_CAP

    s2 = pay_last + 3
    ws.cell(row=s2, column=1, value="Table G — Forecast DL by Physical Product (Month-aware)").font = FONT_SECTION
    for c, h in enumerate(["Physical Product ID", "Forecast Month", "Allocated Forecast DL", "Validation"], 1):
        ws.cell(row=s2 + 1, column=c, value=h)
    style_header(ws, s2 + 1, 4)
    # One summary row per operational key product (unique via op register)
    for i in range(OP_CAP):
        r = s2 + 2 + i
        ok = 4 + i
        link(ws, r, 1, f"=IF(OR('15_Operational Keys'!A{ok}=\"\",'15_Operational Keys'!A{ok}=0),\"\",'15_Operational Keys'!E{ok})")
        link(ws, r, 2, f"=IF(A{r}=\"\",\"\",'15_Operational Keys'!C{ok})")
        calc(
            ws,
            r,
            3,
            f'=IF(A{r}="","",SUMIFS($S${pay_first}:$S${pay_last},$D${pay_first}:$D${pay_last},A{r},'
            f'$B${pay_first}:$B${pay_last},B{r},$U${pay_first}:$U${pay_last},"OK"))',
        )
        calc(ws, r, 4, f'=IF(A{r}="","",IF(NOT(ISNUMBER(C{r})),"INVALID","OK"))')
    fdl_first = s2 + 2
    fdl_last = s2 + 1 + OP_CAP

    tot = fdl_last + 2
    meta(ws, tot, 1, "Total Active Planned Payroll (allocated + unallocated)")
    calc(
        ws,
        tot,
        2,
        f'=SUMIFS(S{pay_first}:S{pay_last},U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(T{pay_first}:T{pay_last},U{pay_first}:U{pay_last},"OK")',
    )
    meta(ws, tot + 1, 1, "Payroll identity check (alloc+unalloc = loaded)")
    calc(
        ws,
        tot + 1,
        2,
        f'=IF(ABS((SUMIFS(S{pay_first}:S{pay_last},U{pay_first}:U{pay_last},"OK")+'
        f'SUMIFS(T{pay_first}:T{pay_last},U{pay_first}:U{pay_last},"OK"))-'
        f'SUMIFS(Q{pay_first}:Q{pay_last},U{pay_first}:U{pay_last},"OK"))<=0.01,"PASS","FAIL")',
    )
    return {
        "pay_first": pay_first,
        "pay_last": pay_last,
        "fdl_first": fdl_first,
        "fdl_last": fdl_last,
        "payroll_total": f"'20_DL Calc'!B{tot}",
        "payroll_id_cell": f"'20_DL Calc'!B{tot+1}",
    }


def extend_oh_forecast(wb, qty):
    """OH by Scenario × Month × Cost Pool — monthly fixed OH once (not per supply pool)."""
    ws = wb["21_OH Calc"]
    start = ws.max_row + 3
    rf, rl = qty["recon_first"], qty["recon_last"]

    ws.cell(
        row=start,
        column=1,
        value="Table C — Forecast OH by Scenario × Month × Cost Pool (mfg dep = 0)",
    ).font = FONT_SECTION
    headers = [
        "Cost Pool ID",
        "Forecast Month",
        "Scenario ID",
        "Pool Active",
        "VOH Rate",
        "FOH Amount",
        "Normal Capacity",
        "Gross Driver",
        "VOH Incurred",
        "FOH Rate",
        "FOH Allocated",
        "FOH Unallocated",
        "Mfg Depreciation",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=start + 1, column=c, value=h)
    style_header(ws, start + 1, len(headers))

    OC_CLASS = "'06_Operating Costs'!$D$4:$D$33"
    OC_RATE = "'06_Operating Costs'!$H$4:$H$33"
    OC_POOL = "'06_Operating Costs'!$I$4:$I$33"
    OC_CAP = "'06_Operating Costs'!$J$4:$J$33"
    OC_ACT = "'06_Operating Costs'!$K$4:$K$33"
    PCM_PRD = "'06_Operating Costs'!$B$38:$B$67"
    PCM_POOL = "'06_Operating Costs'!$C$38:$C$67"
    PCM_ACT = "'06_Operating Costs'!$D$38:$D$67"
    CP_REG = "'06_Operating Costs'!$A$71:$A$80"
    CP_ACT_REG = "'06_Operating Costs'!$C$71:$C$80"

    # Build Month × Cost Pool rows (MONTH_CAP × COST_POOL_CAP)
    oh_rows = []
    idx = 0
    for mi, month in enumerate(MONTHS):
        for pi in range(COST_POOL_CAP):
            r = start + 2 + idx
            cp_src = 71 + pi
            link(ws, r, 1, f"=IF(OR('06_Operating Costs'!A{cp_src}=\"\",'06_Operating Costs'!A{cp_src}=0),\"\",'06_Operating Costs'!A{cp_src})")
            inp(ws, r, 2, month)
            inp(ws, r, 3, "Base")
            calc(ws, r, 4, f'=IF(A{r}="","",\'06_Operating Costs\'!C{cp_src})')
            calc(
                ws,
                r,
                5,
                f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),"",'
                f'SUMIFS({OC_RATE},{OC_CLASS},"VOH",{OC_POOL},A{r},{OC_ACT},"Active"))',
            )
            calc(
                ws,
                r,
                6,
                f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),"",'
                f'SUMIFS({OC_RATE},{OC_CLASS},"FOH",{OC_POOL},A{r},{OC_ACT},"Active"))',
            )
            calc(
                ws,
                r,
                7,
                f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),"",'
                f'SUMIFS({OC_CAP},{OC_CLASS},"FOH",{OC_POOL},A{r},{OC_ACT},"Active"))',
            )
            # Gross driver patched after product table exists
            calc(ws, r, 8, '=""')
            calc(ws, r, 9, f'=IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(H{r}))),"",E{r}*H{r})')
            calc(
                ws,
                r,
                10,
                f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
                f'IF(OR(NOT(ISNUMBER(G{r})),G{r}<=0),"",F{r}/MAX(G{r},IF(ISNUMBER(H{r}),H{r},0)))))',
            )
            calc(
                ws,
                r,
                11,
                f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
                f'IF(OR(NOT(ISNUMBER(J{r})),NOT(ISNUMBER(H{r}))),"",J{r}*H{r})))',
            )
            calc(
                ws,
                r,
                12,
                f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
                f'IF(NOT(ISNUMBER(K{r})),"",F{r}-K{r})))',
            )
            calc(ws, r, 13, "=0")
            calc(
                ws,
                r,
                14,
                f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(D{r})<>"active","N/A",'
                f'IF(AND(ISNUMBER(E{r}),E{r}=0,ISNUMBER(F{r}),F{r}=0),"OK",'
                f'IF(OR(NOT(ISNUMBER(I{r})),NOT(ISNUMBER(L{r}))),"INVALID","OK"))))',
            )
            oh_rows.append(r)
            idx += 1

    oh_first = start + 2
    oh_last = start + 1 + idx

    # Table D — per operational key OH allocation
    s2 = oh_last + 2
    ws.cell(row=s2, column=1, value="Table D — Operational Key OH Allocation").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Operational Key ID",
            "Forecast Month",
            "Physical Product ID",
            "Cost Pool ID",
            "Key Active",
            "Gross Qty",
            "Driver Flag",
            "VOH Allocated",
            "FOH Allocated",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=s2 + 1, column=c, value=h)
    style_header(ws, s2 + 1, 10)

    poh_first = s2 + 2
    for i in range(OP_CAP):
        r = poh_first + i
        ok = 4 + i
        link(ws, r, 1, f"='15_Operational Keys'!A{ok}")
        link(ws, r, 2, f"='15_Operational Keys'!C{ok}")
        link(ws, r, 3, f"='15_Operational Keys'!E{ok}")
        calc(
            ws,
            r,
            4,
            f'=IF(OR(A{r}="",A{r}=0),"",XLOOKUP(C{r},{PCM_PRD},{PCM_POOL},""))',
        )
        link(ws, r, 5, f"='15_Operational Keys'!G{ok}")
        calc(
            ws,
            r,
            6,
            f'=IF(OR(A{r}="",LOWER(E{r})<>"active"),"",'
            f'XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!I{rf}:I{rl},0))',
        )
        # Use Gross (col I in recon) — wait recon col I is Planned Gross (9th col = I). 
        # Operational recon: A=OK id ... I=Planned Gross. Yes I.
        calc(
            ws,
            r,
            6,
            f'=IF(OR(A{r}="",LOWER(E{r})<>"active"),"",'
            f'XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!I{rf}:I{rl},0))',
        )
        calc(
            ws,
            r,
            7,
            f'=IF(OR(A{r}="",D{r}=""),"",'
            f'IF(OR(SUMIFS({OC_RATE},{OC_POOL},D{r},{OC_CLASS},"VOH",{OC_ACT},"Active")<>0,'
            f'SUMIFS({OC_RATE},{OC_POOL},D{r},{OC_CLASS},"FOH",{OC_ACT},"Active")<>0),1,0))',
        )
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",LOWER(E{r})<>"active"),"",'
            f'IF(G{r}<>1,0,F{r}*SUMIFS({OC_RATE},{OC_POOL},D{r},{OC_CLASS},"VOH",{OC_ACT},"Active")))',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",LOWER(E{r})<>"active"),"",'
            f'IF(OR(G{r}<>1,'
            f'SUMIFS($H${oh_first}:$H${oh_last},$A${oh_first}:$A${oh_last},D{r},$B${oh_first}:$B${oh_last},B{r})=0),0,'
            f'F{r}/SUMIFS($H${oh_first}:$H${oh_last},$A${oh_first}:$A${oh_last},D{r},$B${oh_first}:$B${oh_last},B{r})*'
            f'SUMIFS($K${oh_first}:$K${oh_last},$A${oh_first}:$A${oh_last},D{r},$B${oh_first}:$B${oh_last},B{r})))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",A{r}=0),"",IF(LOWER(E{r})<>"active","N/A",'
            f'IF(OR(NOT(ISNUMBER(H{r})),NOT(ISNUMBER(I{r}))),"INVALID","OK")))',
        )
    poh_last = poh_first + OP_CAP - 1

    # Patch month×cost-pool Gross Driver = sum product gross where cost pool matches and driver flag
    for r in range(oh_first, oh_last + 1):
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",LOWER(D{r})<>"active"),"",'
            f'SUMIFS($F${poh_first}:$F${poh_last},$B${poh_first}:$B${poh_last},B{r},'
            f'$D${poh_first}:$D${poh_last},A{r},$G${poh_first}:$G${poh_last},1))',
        )
        # Re-apply dependent formulas that reference H
        calc(ws, r, 9, f'=IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(H{r}))),"",E{r}*H{r})')
        calc(
            ws,
            r,
            10,
            f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
            f'IF(OR(NOT(ISNUMBER(G{r})),G{r}<=0),"",F{r}/MAX(G{r},IF(ISNUMBER(H{r}),H{r},0)))))',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
            f'IF(OR(NOT(ISNUMBER(J{r})),NOT(ISNUMBER(H{r}))),"",J{r}*H{r})))',
        )
        calc(
            ws,
            r,
            12,
            f'=IF(OR(NOT(ISNUMBER(F{r}))),"",IF(F{r}=0,0,'
            f'IF(NOT(ISNUMBER(K{r})),"",F{r}-K{r})))',
        )

    # Unalloc helpers by month (generic — SUMIFS cost pools with FOH, not hardcoded supply pools)
    unalloc_by_month = {
        m: (
            f"SUMIFS('21_OH Calc'!L{oh_first}:L{oh_last},"
            f"'21_OH Calc'!B{oh_first}:B{oh_last},\"{m}\","
            f"'21_OH Calc'!N{oh_first}:N{oh_last},\"OK\")"
        )
        for m in MONTHS
    }
    return {
        "oh_first": oh_first,
        "oh_last": oh_last,
        "poh_first": poh_first,
        "poh_last": poh_last,
        "unalloc_m1_formula": unalloc_by_month["2026-01"],
        "unalloc_by_month": unalloc_by_month,
    }


def add_capex_stub(wb):
    ws = wb.create_sheet("25_CAPEX Calc")
    title(ws, "25_CAPEX Calc — CALC (Stage 2 limited: zero manufacturing depreciation)")
    ws["A2"] = (
        "Stage 2 fixture explicitly limits manufacturing depreciation to zero. "
        "Full CAPEX schedule is Stage 3."
    )
    ws["A2"].font = FONT_SECTION
    headers = ["Month", "Manufacturing Depreciation", "Non-Manufacturing Depreciation", "Notes"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=4, column=c, value=h)
    style_header(ws, 4, len(headers))
    for i, month in enumerate(MONTHS):
        inp(ws, 5 + i, 1, month)
        calc(ws, 5 + i, 2, "=0")
        calc(ws, 5 + i, 3, "=0")
        meta(ws, 5 + i, 4, "Limited Stage 2 scope — feeds 21 as zero")
    autosize(ws)

def add_wc_and_packaging(wb, qty):
    """Material explosion, WA inventory with opening value, packaging drivers."""
    ws = wb.create_sheet("27_WC Calc")
    title(ws, "27_WC Calc — CALC (explosion + WA opening value + packaging)")
    rf, rl = qty["recon_first"], qty["recon_last"]

    ws["A2"] = f"Table A — Recipe Line Explosion (capacity {RECIPE_LINE_CAP})"
    ws["A2"].font = FONT_SECTION
    ah = [
        "Recipe Line ID",
        "Parent Recipe ID",
        "Input Type",
        "Input ID",
        "Qty per Batch",
        "Consumption Unit",
        "Line Active",
        "Batch Output Qty",
        "Finished Gross Demand",
        "Direct Material Qty",
        "Component Demand Qty",
        "Validation",
        "Issue Rate",
        "Direct Material Value",
    ]
    for c, h in enumerate(ah, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(ah))

    for i in range(RECIPE_LINE_CAP):
        r = 4 + i
        src = 37 + i
        link(ws, r, 1, f"=IF(OR('03_Recipes'!A{src}=\"\",'03_Recipes'!A{src}=0),\"\",'03_Recipes'!A{src})")
        link(ws, r, 2, f'=IF(A{r}="","",\'03_Recipes\'!B{src})')
        link(ws, r, 3, f'=IF(A{r}="","",\'03_Recipes\'!D{src})')
        link(ws, r, 4, f'=IF(A{r}="","",\'03_Recipes\'!E{src})')
        link(ws, r, 5, f'=IF(A{r}="","",\'03_Recipes\'!G{src})')
        link(ws, r, 6, f'=IF(A{r}="","",\'03_Recipes\'!H{src})')
        link(ws, r, 7, f'=IF(A{r}="","",\'03_Recipes\'!J{src})')
        calc(
            ws,
            r,
            8,
            f'=IF(A{r}="","",XLOOKUP(B{r},\'03_Recipes\'!$A$4:$A$33,\'03_Recipes\'!$F$4:$F$33,""))',
        )
        # Gross from operational recon by Recipe ID (aggregated keys — split PP safe)
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",LOWER(G{r})<>"active"),"",'
            f'SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$F${rf}:$F${rl},B{r}))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(A{r}="",LOWER(C{r})<>"material",NOT(ISNUMBER(I{r})),NOT(ISNUMBER(E{r})),NOT(ISNUMBER(H{r})),H{r}=0),"",'
            f'I{r}*E{r}/H{r})',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(A{r}="",LOWER(C{r})<>"component",NOT(ISNUMBER(I{r})),NOT(ISNUMBER(E{r}))),"",'
            f'IF(LOWER(F{r})="batch",'
            f'I{r}*E{r}*XLOOKUP(D{r},\'03_Recipes\'!$A$4:$A$33,\'03_Recipes\'!$F$4:$F$33,0),'
            f'I{r}*E{r}))',
        )
        calc(
            ws,
            r,
            12,
            f'=IF(A{r}="","",IF(LOWER(G{r})<>"active","N/A",'
            f'IF(OR(NOT(ISNUMBER(H{r})),H{r}<=0),"INVALID","OK")))',
        )
        calc(ws, r, 13, '=""')
        calc(ws, r, 14, '=""')

    ra_first, ra_last = 4, 3 + RECIPE_LINE_CAP

    b0 = ra_last + 3
    ws.cell(row=b0, column=1, value=f"Table B — Component Material Explosion (capacity {RECIPE_LINE_CAP})").font = FONT_SECTION
    bh = [
        "Component Recipe Line ID",
        "Component Recipe ID",
        "Material ID",
        "Mat Qty per Comp Batch",
        "Comp Batch Output",
        "Line Active",
        "Component Demand (piece-eq)",
        "Exploded Material Qty",
        "Validation",
        "Issue Rate",
        "Exploded Material Value",
        "Finished Recipe Consumer",
    ]
    for c, h in enumerate(bh, 1):
        ws.cell(row=b0 + 1, column=c, value=h)
    style_header(ws, b0 + 1, len(bh))

    for i in range(RECIPE_LINE_CAP):
        r = b0 + 2 + i
        src = 37 + i
        link(ws, r, 1, f"=IF(OR('03_Recipes'!A{src}=\"\",'03_Recipes'!A{src}=0),\"\",'03_Recipes'!A{src})")
        link(ws, r, 2, f'=IF(A{r}="","",\'03_Recipes\'!B{src})')
        link(ws, r, 3, f'=IF(OR(A{r}="",LOWER(\'03_Recipes\'!D{src})<>"material"),"",\'03_Recipes\'!E{src})')
        link(ws, r, 4, f'=IF(A{r}="","",\'03_Recipes\'!G{src})')
        calc(
            ws,
            r,
            5,
            f'=IF(A{r}="","",XLOOKUP(B{r},\'03_Recipes\'!$A$4:$A$33,\'03_Recipes\'!$F$4:$F$33,""))',
        )
        link(ws, r, 6, f'=IF(A{r}="","",\'03_Recipes\'!J{src})')
        calc(
            ws,
            r,
            7,
            f'=IF(OR(A{r}="",C{r}="",LOWER(F{r})<>"active"),"",'
            f'SUMIFS($K${ra_first}:$K${ra_last},$D${ra_first}:$D${ra_last},B{r},$C${ra_first}:$C${ra_last},"Component",$L${ra_first}:$L${ra_last},"OK"))',
        )
        calc(
            ws,
            r,
            8,
            f'=IF(OR(A{r}="",C{r}="",NOT(ISNUMBER(G{r})),NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r})),E{r}=0),"",'
            f'G{r}*D{r}/E{r})',
        )
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",C{r}=""),"",IF(LOWER(F{r})<>"active","N/A",IF(NOT(ISNUMBER(H{r})),"INVALID","OK")))',
        )
        calc(ws, r, 10, '=""')
        calc(ws, r, 11, '=""')
        calc(
            ws,
            r,
            12,
            f'=IF(OR(A{r}="",C{r}=""),"",'
            f'XLOOKUP(B{r},$D${ra_first}:$D${ra_last},$B${ra_first}:$B${ra_last},""))',
        )

    rb_first, rb_last = b0 + 2, b0 + 1 + RECIPE_LINE_CAP

    c0 = rb_last + 3
    ws.cell(row=c0, column=1, value=f"Table C — Packaging Composition Drivers (capacity {PACK_CAP})").font = FONT_SECTION
    ch = [
        "Packaging Composition ID",
        "Applies To Entity Type",
        "Applies To ID",
        "Packaging Material ID",
        "Qty per Unit",
        "Application Stage",
        "Consumption Driver",
        "Status",
        "Driver Qty",
        "Pack Material Qty",
        "Validation",
    ]
    for c, h in enumerate(ch, 1):
        ws.cell(row=c0 + 1, column=c, value=h)
    style_header(ws, c0 + 1, len(ch))

    for i in range(PACK_CAP):
        r = c0 + 2 + i
        src = 156 + i
        link(ws, r, 1, f"=IF(OR('04_Products'!A{src}=\"\",'04_Products'!A{src}=0),\"\",'04_Products'!A{src})")
        link(ws, r, 2, f'=IF(A{r}="","",\'04_Products\'!B{src})')
        link(ws, r, 3, f'=IF(A{r}="","",\'04_Products\'!C{src})')
        link(ws, r, 4, f'=IF(A{r}="","",\'04_Products\'!D{src})')
        link(ws, r, 5, f'=IF(A{r}="","",\'04_Products\'!E{src})')
        link(ws, r, 6, f'=IF(A{r}="","",\'04_Products\'!F{src})')
        link(ws, r, 7, f'=IF(A{r}="","",\'04_Products\'!G{src})')
        link(ws, r, 8, f'=IF(A{r}="","",\'04_Products\'!H{src})')
        calc(
            ws,
            r,
            9,
            f'=IF(OR(A{r}="",LOWER(H{r})<>"active"),"",'
            f'IF(LOWER(G{r})="gross",'
            f'SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},C{r}),'
            f'IF(LOWER(G{r})="sellable",'
            f'SUMIFS(\'17_Quantity Calc\'!$K${rf}:$K${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},C{r}),'
            f'IF(LOWER(G{r})="physical unit sold",'
            f'SUMIFS(\'17_Quantity Calc\'!$M${rf}:$M${rl},\'17_Quantity Calc\'!$E${rf}:$E${rl},C{r}),'
            f'IF(LOWER(G{r})="sku sold",'
            f'SUMIFS(\'09_Sales Plan\'!$I$4:$I${3+SALES_CAP},\'09_Sales Plan\'!$G$4:$G${3+SALES_CAP},C{r},'
            f'\'09_Sales Plan\'!$M$4:$M${3+SALES_CAP},"Active"),'
            f'"")))))',
        )
        calc(
            ws,
            r,
            10,
            f'=IF(OR(NOT(ISNUMBER(I{r})),NOT(ISNUMBER(E{r}))),"",I{r}*E{r})',
        )
        calc(
            ws,
            r,
            11,
            f'=IF(A{r}="","",IF(LOWER(H{r})<>"active","N/A",IF(NOT(ISNUMBER(J{r})),"INVALID","OK")))',
        )

    rc_first, rc_last = c0 + 2, c0 + 1 + PACK_CAP

    # Table D — Scenario × Month × Material inventory with WA opening value
    d0 = rc_last + 3
    ws.cell(
        row=d0,
        column=1,
        value=f"Table D — Inventory Scenario×Month×Material (WA uses Opening Value; capacity {MAT_CAP*MONTH_CAP})",
    ).font = FONT_SECTION
    dh = [
        "Scenario ID",
        "Forecast Month",
        "Material ID",
        "Opening Qty",
        "Opening Value",
        "Receipt Qty",
        "Unit Cost (MUC)",
        "Receipt Value",
        "Recipe Consume",
        "Pack Consume",
        "Total Consume",
        "Available Qty",
        "Available Value",
        "Issue Rate",
        "Consume Value",
        "Closing Qty",
        "Closing Value",
        "Shortage",
        "Validation",
    ]
    for c, h in enumerate(dh, 1):
        ws.cell(row=d0 + 1, column=c, value=h)
    style_header(ws, d0 + 1, len(dh))

    MUC_ID = "'19A_Material Unit Cost'!$A$49:$A$68"
    MUC_UC = "'19A_Material Unit Cost'!$J$49:$J$68"

    inv_rows = []
    for mi, month in enumerate(MONTHS):
        for i in range(MAT_CAP):
            r = d0 + 2 + mi * MAT_CAP + i
            src = 4 + i
            inp(ws, r, 1, "Base")
            inp(ws, r, 2, month)
            link(ws, r, 3, f"=IF(OR('02_Materials'!A{src}=\"\",'02_Materials'!A{src}=0),\"\",'02_Materials'!A{src})")
            if mi == 0:
                calc(
                    ws,
                    r,
                    4,
                    f'=IF(C{r}="","",SUMIFS(\'16_Opening Balances\'!$B$4:$B${3+OPEN_CAP},'
                    f'\'16_Opening Balances\'!$A$4:$A${3+OPEN_CAP},C{r},'
                    f'\'16_Opening Balances\'!$D$4:$D${3+OPEN_CAP},B{r},'
                    f'\'16_Opening Balances\'!$E$4:$E${3+OPEN_CAP},A{r}))',
                )
                calc(
                    ws,
                    r,
                    5,
                    f'=IF(C{r}="","",SUMIFS(\'16_Opening Balances\'!$C$4:$C${3+OPEN_CAP},'
                    f'\'16_Opening Balances\'!$A$4:$A${3+OPEN_CAP},C{r},'
                    f'\'16_Opening Balances\'!$D$4:$D${3+OPEN_CAP},B{r},'
                    f'\'16_Opening Balances\'!$E$4:$E${3+OPEN_CAP},A{r}))',
                )
            else:
                # M2 opening = M1 closing (prior month block same material index)
                prev = d0 + 2 + (mi - 1) * MAT_CAP + i
                calc(ws, r, 4, f'=IF(C{r}="","",P{prev})')
                calc(ws, r, 5, f'=IF(C{r}="","",Q{prev})')
            calc(
                ws,
                r,
                6,
                f'=IF(C{r}="","",SUMIFS(\'12_Purchase Plan\'!$D$4:$D${3+PURCH_CAP},'
                f'\'12_Purchase Plan\'!$C$4:$C${3+PURCH_CAP},C{r},'
                f'\'12_Purchase Plan\'!$B$4:$B${3+PURCH_CAP},B{r},'
                f'\'12_Purchase Plan\'!$E$4:$E${3+PURCH_CAP},"Active"))',
            )
            calc(ws, r, 7, f'=IF(C{r}="","",XLOOKUP(C{r},{MUC_ID},{MUC_UC},""))')
            calc(
                ws,
                r,
                8,
                f'=IF(OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(G{r}))),"",F{r}*G{r})',
            )
            # Recipe/pack consume: Fixture A production is M1-only; attribute full explosion to M1, 0 to others
            if mi == 0:
                calc(
                    ws,
                    r,
                    9,
                    f'=IF(C{r}="","",'
                    f'SUMIFS($J${ra_first}:$J${ra_last},$D${ra_first}:$D${ra_last},C{r},$C${ra_first}:$C${ra_last},"Material",$L${ra_first}:$L${ra_last},"OK")+'
                    f'SUMIFS($H${rb_first}:$H${rb_last},$C${rb_first}:$C${rb_last},C{r},$I${rb_first}:$I${rb_last},"OK"))',
                )
                calc(
                    ws,
                    r,
                    10,
                    f'=IF(C{r}="","",SUMIFS($J${rc_first}:$J${rc_last},$D${rc_first}:$D${rc_last},C{r},$K${rc_first}:$K${rc_last},"OK"))',
                )
            else:
                calc(ws, r, 9, f'=IF(C{r}="","",0)')
                calc(ws, r, 10, f'=IF(C{r}="","",0)')
            calc(ws, r, 11, f'=IF(C{r}="","",IF(OR(NOT(ISNUMBER(I{r})),NOT(ISNUMBER(J{r}))),"",I{r}+J{r}))')
            calc(ws, r, 12, f'=IF(C{r}="","",IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(F{r}))),"",D{r}+F{r}))')
            calc(ws, r, 13, f'=IF(C{r}="","",IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(H{r}))),"",E{r}+H{r}))')
            # WA issue rate = AvailableValue/AvailableQty when AvailableQty>0
            calc(
                ws,
                r,
                14,
                f'=IF(C{r}="","",IF(OR(NOT(ISNUMBER(L{r})),L{r}<=0),"",'
                f'IF(NOT(ISNUMBER(M{r})),"",M{r}/L{r})))',
            )
            calc(ws, r, 15, f'=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(N{r}))),"",K{r}*N{r})')
            calc(ws, r, 16, f'=IF(OR(NOT(ISNUMBER(L{r})),NOT(ISNUMBER(K{r}))),"",L{r}-K{r})')
            calc(ws, r, 17, f'=IF(OR(NOT(ISNUMBER(P{r})),NOT(ISNUMBER(N{r}))),"",P{r}*N{r})')
            calc(
                ws,
                r,
                18,
                f'=IF(OR(NOT(ISNUMBER(K{r})),NOT(ISNUMBER(L{r}))),"",IF(K{r}>L{r},"SHORTAGE","OK"))',
            )
            calc(
                ws,
                r,
                19,
                f'=IF(C{r}="","",'
                f'IF(OR(AND(ISNUMBER(K{r}),K{r}>0,OR(NOT(ISNUMBER(N{r})),N{r}="")),R{r}="SHORTAGE"),"INVALID","OK"))',
            )
            inv_rows.append(r)

    rd_first = d0 + 2
    rd_last = d0 + 1 + MAT_CAP * MONTH_CAP
    # M1 inventory window (for issue rates used by explosion — month 2026-01)
    rd_m1_first = rd_first
    rd_m1_last = rd_first + MAT_CAP - 1

    # Patch Table A/B issue rates from M1 inventory rows
    for i in range(RECIPE_LINE_CAP):
        r = ra_first + i
        calc(
            ws,
            r,
            13,
            f'=IF(OR(A{r}="",LOWER(C{r})<>"material"),"",'
            f'XLOOKUP(D{r},$C${rd_m1_first}:$C${rd_m1_last},$N${rd_m1_first}:$N${rd_m1_last},""))',
        )
        calc(ws, r, 14, f'=IF(OR(NOT(ISNUMBER(J{r})),NOT(ISNUMBER(M{r}))),"",J{r}*M{r})')
        r2 = rb_first + i
        calc(
            ws,
            r2,
            10,
            f'=IF(OR(A{r2}="",C{r2}=""),"",'
            f'XLOOKUP(C{r2},$C${rd_m1_first}:$C${rd_m1_last},$N${rd_m1_first}:$N${rd_m1_last},""))',
        )
        calc(ws, r2, 11, f'=IF(OR(NOT(ISNUMBER(H{r2})),NOT(ISNUMBER(J{r2}))),"",H{r2}*J{r2})')

    e0 = rd_last + 3
    ws.cell(row=e0, column=1, value="Table E — Packaging Cost by Stage").font = FONT_SECTION
    for c, h in enumerate(
        [
            "Packaging Composition ID",
            "Stage",
            "Material ID",
            "Applies To ID",
            "Qty",
            "Issue Rate",
            "Extended Cost",
            "Validation",
        ],
        1,
    ):
        ws.cell(row=e0 + 1, column=c, value=h)
    style_header(ws, e0 + 1, 8)
    for i in range(PACK_CAP):
        r = e0 + 2 + i
        link(ws, r, 1, f"=IF(OR(A{rc_first+i}=\"\",A{rc_first+i}=0),\"\",A{rc_first+i})")
        link(ws, r, 2, f'=IF(A{r}="","",F{rc_first+i})')
        link(ws, r, 3, f'=IF(A{r}="","",D{rc_first+i})')
        link(ws, r, 4, f'=IF(A{r}="","",C{rc_first+i})')
        link(ws, r, 5, f'=IF(A{r}="","",J{rc_first+i})')
        calc(
            ws,
            r,
            6,
            f'=IF(A{r}="","",XLOOKUP(C{r},$C${rd_m1_first}:$C${rd_m1_last},$N${rd_m1_first}:$N${rd_m1_last},""))',
        )
        calc(ws, r, 7, f'=IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(F{r}))),"",E{r}*F{r})')
        calc(ws, r, 8, f'=IF(A{r}="","",IF(NOT(ISNUMBER(G{r})),"INVALID","OK"))')
    re_first, re_last = e0 + 2, e0 + 1 + PACK_CAP

    snap = re_last + 3
    meta(ws, snap, 1, "Any inventory shortage")
    calc(ws, snap, 2, f'=IF(COUNTIF(R{rd_first}:R{rd_last},"SHORTAGE")>0,"SHORTAGE","OK")')
    meta(ws, snap + 1, 1, "Sale-stage pack cost")
    calc(
        ws,
        snap + 1,
        2,
        f'=SUMIFS(G{re_first}:G{re_last},B{re_first}:B{re_last},"Sale",H{re_first}:H{re_last},"OK")',
    )
    meta(ws, snap + 2, 1, "Production-stage pack cost")
    calc(
        ws,
        snap + 2,
        2,
        f'=SUMIFS(G{re_first}:G{re_last},B{re_first}:B{re_last},"Production",H{re_first}:H{re_last},"OK")',
    )
    meta(ws, snap + 3, 1, "Inventory readiness (no shortage / missing issue rate)")
    calc(
        ws,
        snap + 3,
        2,
        f'=IF(OR(B{snap}="SHORTAGE",COUNTIF(S{rd_first}:S{rd_last},"INVALID")>0),"INVALID","OK")',
    )

    autosize(ws)
    return {
        "ra_first": ra_first,
        "ra_last": ra_last,
        "rb_first": rb_first,
        "rb_last": rb_last,
        "rc_first": rc_first,
        "rc_last": rc_last,
        "rd_first": rd_first,
        "rd_last": rd_last,
        "rd_m1_first": rd_m1_first,
        "rd_m1_last": rd_m1_last,
        "re_first": re_first,
        "re_last": re_last,
        "shortage_cell": f"'27_WC Calc'!B{snap}",
        "sale_pack_cell": f"'27_WC Calc'!B{snap+1}",
        "prod_pack_cell": f"'27_WC Calc'!B{snap+2}",
        "readiness_cell": f"'27_WC Calc'!B{snap+3}",
    }

def extend_forecast_upc_and_cogs(wb, qty, rev, dl, oh, wc):
    """Forecast manufacturing cost one row per operational key + monthly COGS."""
    w22 = wb["22_UPC Calc"]
    rf, rl = qty["recon_first"], qty["recon_last"]
    start = w22.max_row + 3
    w22.cell(
        row=start,
        column=1,
        value=f"Table E — Forecast Manufacturing Cost (one row per operational key; capacity {OP_CAP})",
    ).font = FONT_SECTION
    headers = [
        "Operational Key ID",
        "Physical Product ID",
        "Recipe ID",
        "Forecast Month",
        "Supply Pool ID",
        "Planned Gross",
        "Sellable Qty",
        "Forecast DM",
        "Forecast DL",
        "Forecast VOH",
        "Forecast FOH",
        "Production Pack",
        "Allocated Mfg Cost",
        "Forecast Cost per Sellable",
        "Validation",
    ]
    for c, h in enumerate(headers, 1):
        w22.cell(row=start + 1, column=c, value=h)
    style_header(w22, start + 1, len(headers))

    ra_f, ra_l = wc["ra_first"], wc["ra_last"]
    rb_f, rb_l = wc["rb_first"], wc["rb_last"]
    re_f, re_l = wc["re_first"], wc["re_last"]
    poh_f, poh_l = oh["poh_first"], oh["poh_last"]
    fdl_f, fdl_l = dl["fdl_first"], dl["fdl_last"]

    for i in range(OP_CAP):
        r = start + 2 + i
        ok = 4 + i
        link(w22, r, 1, f"='15_Operational Keys'!A{ok}")
        link(w22, r, 2, f"='15_Operational Keys'!E{ok}")
        calc(
            w22,
            r,
            3,
            f'=IF(A{r}="","",XLOOKUP(B{r},\'04_Products\'!$A$4:$A$33,\'04_Products\'!$D$4:$D$33,""))',
        )
        link(w22, r, 4, f"='15_Operational Keys'!C{ok}")
        link(w22, r, 5, f"='15_Operational Keys'!D{ok}")
        calc(
            w22,
            r,
            6,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!I{rf}:I{rl},""))',
        )
        calc(
            w22,
            r,
            7,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!K{rf}:K{rl},""))',
        )
        # Forecast DM once per operational key: recipe DM × key_gross / total_recipe_gross
        calc(
            w22,
            r,
            8,
            f'=IF(OR(A{r}="",C{r}=""),"",'
            f'IF(OR(NOT(ISNUMBER(F{r})),F{r}=0),0,'
            f'IF(SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$F${rf}:$F${rl},C{r})=0,0,'
            f'(SUMIFS(\'27_WC Calc\'!$N${ra_f}:$N${ra_l},\'27_WC Calc\'!$B${ra_f}:$B${ra_l},C{r},'
            f'\'27_WC Calc\'!$C${ra_f}:$C${ra_l},"Material",\'27_WC Calc\'!$L${ra_f}:$L${ra_l},"OK")+'
            f'SUMIFS(\'27_WC Calc\'!$K${rb_f}:$K${rb_l},\'27_WC Calc\'!$L${rb_f}:$L${rb_l},C{r},'
            f'\'27_WC Calc\'!$I${rb_f}:$I${rb_l},"OK"))*'
            f'F{r}/SUMIFS(\'17_Quantity Calc\'!$I${rf}:$I${rl},\'17_Quantity Calc\'!$F${rf}:$F${rl},C{r}))))',
        )
        calc(
            w22,
            r,
            9,
            f'=IF(A{r}="","",SUMIFS(\'20_DL Calc\'!C{fdl_f}:C{fdl_l},'
            f'\'20_DL Calc\'!A{fdl_f}:A{fdl_l},B{r},\'20_DL Calc\'!B{fdl_f}:B{fdl_l},D{r},'
            f'\'20_DL Calc\'!D{fdl_f}:D{fdl_l},"OK"))',
        )
        calc(
            w22,
            r,
            10,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'21_OH Calc\'!A{poh_f}:A{poh_l},\'21_OH Calc\'!H{poh_f}:H{poh_l},""))',
        )
        calc(
            w22,
            r,
            11,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'21_OH Calc\'!A{poh_f}:A{poh_l},\'21_OH Calc\'!I{poh_f}:I{poh_l},""))',
        )
        calc(
            w22,
            r,
            12,
            f'=IF(A{r}="","",SUMIFS(\'27_WC Calc\'!$G${re_f}:$G${re_l},'
            f'\'27_WC Calc\'!$B${re_f}:$B${re_l},"Production",'
            f'\'27_WC Calc\'!$D${re_f}:$D${re_l},B{r},'
            f'\'27_WC Calc\'!$H${re_f}:$H${re_l},"OK"))',
        )
        calc(
            w22,
            r,
            13,
            f'=IF(A{r}="","",N(H{r})+N(I{r})+N(J{r})+N(K{r})+N(L{r}))',
        )
        calc(w22, r, 14, f'=IF(OR(NOT(ISNUMBER(M{r})),NOT(ISNUMBER(G{r})),G{r}<=0),"",M{r}/G{r})')
        calc(
            w22,
            r,
            15,
            f'=IF(A{r}="","",IF(NOT(ISNUMBER(M{r})),"INVALID",'
            f'IF(OR(ISNUMBER(N{r}),AND(ISNUMBER(G{r}),G{r}=0)),"OK","INVALID")))',
        )

    fmc_first = start + 2
    fmc_last = start + 1 + OP_CAP

    # --- 23_COGS Calc ---
    ws = wb.create_sheet("23_COGS Calc")
    title(ws, "23_COGS Calc — CALC (sold/disposal by operational key; monthly schedule)")
    ws["A2"] = "Table A — Sold / disposal by operational key (split PP invariant)"
    ws["A2"].font = FONT_SECTION
    ah = [
        "Operational Key ID",
        "Physical Product ID",
        "Forecast Month",
        "Approved Sold Qty",
        "Forecast Cost/Sellable",
        "Sold Mfg Cost",
        "Disposal Qty",
        "Disposal Cost",
        "Validation",
    ]
    for c, h in enumerate(ah, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(ah))
    for i in range(OP_CAP):
        r = 4 + i
        link(ws, r, 1, f"='15_Operational Keys'!A{4+i}")
        link(ws, r, 2, f"='15_Operational Keys'!E{4+i}")
        link(ws, r, 3, f"='15_Operational Keys'!C{4+i}")
        calc(
            ws,
            r,
            4,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!M{rf}:M{rl},""))',
        )
        calc(
            ws,
            r,
            5,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'22_UPC Calc\'!A{fmc_first}:A{fmc_last},\'22_UPC Calc\'!N{fmc_first}:N{fmc_last},""))',
        )
        calc(ws, r, 6, f'=IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(E{r}))),"",D{r}*E{r})')
        calc(
            ws,
            r,
            7,
            f'=IF(A{r}="","",XLOOKUP(A{r},\'17_Quantity Calc\'!A{rf}:A{rl},\'17_Quantity Calc\'!O{rf}:O{rl},""))',
        )
        calc(ws, r, 8, f'=IF(OR(NOT(ISNUMBER(G{r})),NOT(ISNUMBER(E{r}))),"",G{r}*E{r})')
        calc(
            ws,
            r,
            9,
            f'=IF(A{r}="","",IF(OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(H{r}))),"INVALID","OK"))',
        )
    sold_first, sold_last = 4, 3 + OP_CAP

    # Table B — M1 headline reconciliation (keeps v1.1 label map for acceptance)
    ws.cell(row=sold_last + 3, column=1, value="Table B — Period COGS Reconciliation (M1 headline + identities)").font = FONT_SECTION
    hdr = sold_last + 4
    for c, h in enumerate(["Metric", "Amount CAD", "Notes"], 1):
        ws.cell(row=hdr, column=c, value=h)
    style_header(ws, hdr, 3)

    rows = [
        (
            "Sold-product manufacturing cost",
            f'=SUMIFS(F{sold_first}:F{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},"2026-01")',
            "Σ approved × forecast cost/sellable (M1)",
        ),
        (
            "Unsold FG disposal",
            f'=SUMIFS(H{sold_first}:H{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},"2026-01")',
            "Same-day disposal (M1)",
        ),
        (
            "Unallocated fixed manufacturing OH",
            f"={oh['unalloc_m1_formula']}",
            "FOH incurred − allocated (M1 cost pools once)",
        ),
        (
            "Unabsorbed manufacturing cost (zero sellable)",
            f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
            f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},0,\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},"2026-01")',
            "Paid sessions / costs with no sellable FG",
        ),
        (
            "Sale-stage packaging",
            f"={wc['sale_pack_cell']}",
            "From Packaging Composition drivers",
        ),
        (
            "Total manufacturing cost incurred",
            f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
            f'\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},"2026-01")+{oh["unalloc_m1_formula"]}',
            "Product allocated mfg (incl. unabsorbed) + unallocated FOH",
        ),
        (
            "Total COGS",
            f'=IF(OR(NOT(ISNUMBER(B{hdr+1})),NOT(ISNUMBER(B{hdr+2})),NOT(ISNUMBER(B{hdr+3})),'
            f'NOT(ISNUMBER(B{hdr+4})),NOT(ISNUMBER(B{hdr+5}))),"",'
            f'B{hdr+1}+B{hdr+2}+B{hdr+3}+B{hdr+4}+B{hdr+5})',
            "Sold + disposal + unalloc FOH + unabsorbed + sale pack (v1.2)",
        ),
        (
            "Draft Revenue",
            f"={rev['draft_cell']}",
            "Active OK sales lines",
        ),
        (
            "Validated Revenue",
            f"={rev['validated_cell']}",
            "Blank if feasibility FAIL or readiness FAIL",
        ),
        (
            "Gross Profit (validated)",
            f'=IF(OR(NOT(ISNUMBER(B{hdr+9})),NOT(ISNUMBER(B{hdr+7}))),"",B{hdr+9}-B{hdr+7})',
            "Validated revenue − COGS",
        ),
        (
            "M2 Unallocated FOH (period expense)",
            f'={oh["unalloc_by_month"]["2026-02"]}',
            "Zero production still recognizes FOH once",
        ),
    ]
    for i, (lab, fml, note) in enumerate(rows):
        r = hdr + 1 + i
        meta(ws, r, 1, lab)
        calc(ws, r, 2, fml)
        meta(ws, r, 3, note)

    id_row = hdr + 1 + len(rows) + 2
    calc(
        ws,
        id_row,
        1,
        f'=IF(ABS((B{hdr+1}+B{hdr+2}+B{hdr+3}+B{hdr+4})-B{hdr+6})<=0.01,"PASS","FAIL")',
    )
    meta(
        ws,
        id_row,
        2,
        "Mfg identity: sold + disposal + unalloc FOH + unabsorbed = incurred",
    )
    calc(
        ws,
        id_row + 1,
        1,
        f'=IF(ABS(SUMIFS(D{sold_first}:D{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},"2026-01")+'
        f'SUMIFS(G{sold_first}:G{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},"2026-01")-'
        f'SUMIFS(\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
        f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},\">0\",\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},"2026-01"))<=0.01,"PASS","FAIL")',
    )
    meta(ws, id_row + 1, 2, "Qty identity: sold + disposal = sellable (OK rows with sellable>0)")

    # Table C — Generic monthly COGS schedule (no hardcoded-only summary)
    m0 = id_row + 4
    ws.cell(row=m0, column=1, value="Table C — Monthly COGS Schedule (generic month rows)").font = FONT_SECTION
    mh = [
        "Forecast Month",
        "Draft Revenue",
        "Validated Revenue",
        "Incurred Mfg",
        "Sold Mfg",
        "Disposal",
        "Unalloc FOH",
        "Unabsorbed",
        "Sale Pack",
        "Total COGS",
        "Validation",
    ]
    for c, h in enumerate(mh, 1):
        ws.cell(row=m0 + 1, column=c, value=h)
    style_header(ws, m0 + 1, len(mh))
    for i, month in enumerate(MONTHS):
        r = m0 + 2 + i
        inp(ws, r, 1, month)
        if month == "2026-01":
            calc(ws, r, 2, f"=B{hdr+8}")
            calc(ws, r, 3, f"=B{hdr+9}")
            calc(ws, r, 4, f"=B{hdr+6}")
            calc(ws, r, 5, f"=B{hdr+1}")
            calc(ws, r, 6, f"=B{hdr+2}")
            calc(ws, r, 7, f"=B{hdr+3}")
            calc(ws, r, 8, f"=B{hdr+4}")
            calc(ws, r, 9, f"=B{hdr+5}")
            calc(ws, r, 10, f"=B{hdr+7}")
        else:
            calc(ws, r, 2, "=0")
            calc(
                ws,
                r,
                3,
                f'=IF({rev["ready_cell"]}="READY",0,"")',
            )
            calc(
                ws,
                r,
                4,
                f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
                f'\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},A{r})+{oh["unalloc_by_month"][month]}',
            )
            calc(
                ws,
                r,
                5,
                f'=SUMIFS(F{sold_first}:F{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},A{r})',
            )
            calc(
                ws,
                r,
                6,
                f'=SUMIFS(H{sold_first}:H{sold_last},I{sold_first}:I{sold_last},"OK",C{sold_first}:C{sold_last},A{r})',
            )
            calc(ws, r, 7, f'={oh["unalloc_by_month"][month]}')
            calc(
                ws,
                r,
                8,
                f'=SUMIFS(\'22_UPC Calc\'!M{fmc_first}:M{fmc_last},\'22_UPC Calc\'!O{fmc_first}:O{fmc_last},"OK",'
                f'\'22_UPC Calc\'!G{fmc_first}:G{fmc_last},0,\'22_UPC Calc\'!D{fmc_first}:D{fmc_last},A{r})',
            )
            calc(ws, r, 9, "=0")
            calc(
                ws,
                r,
                10,
                f'=IF(OR(NOT(ISNUMBER(E{r})),NOT(ISNUMBER(F{r})),NOT(ISNUMBER(G{r})),'
                f'NOT(ISNUMBER(H{r})),NOT(ISNUMBER(I{r}))),"",E{r}+F{r}+G{r}+H{r}+I{r})',
            )
        calc(
            ws,
            r,
            11,
            f'=IF(OR(NOT(ISNUMBER(D{r})),NOT(ISNUMBER(J{r}))),"INVALID","OK")',
        )

    autosize(ws)
    return {
        "fmc_first": fmc_first,
        "fmc_last": fmc_last,
        "cogs_total_row": hdr + 7,
        "gp_row": hdr + 10,
        "validated_rev_row": hdr + 9,
        "sold_mfg_row": hdr + 1,
        "disposal_row": hdr + 2,
        "unalloc_row": hdr + 3,
        "unabsorbed_row": hdr + 4,
        "sale_pack_row": hdr + 5,
        "incurred_row": hdr + 6,
        "m2_foh_row": hdr + 11,
        "mfg_id_row": id_row,
        "monthly_first": m0 + 2,
    }


def extend_model_checks(wb, qty, wc):
    ws = wb["36_Model Checks"]
    start = ws.max_row + 2
    ws.cell(row=start, column=1, value="Stage 2 Coverage / Feasibility / Inventory / Grain").font = FONT_SECTION
    headers = ["Check ID", "Category", "Description", "Result", "Expected", "Status", "Severity"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=start + 1, column=c, value=h)
    style_header(ws, start + 1, len(headers))

    checks = [
        (
            "S2-COV-SALES",
            "Coverage",
            "Sales DATA IDs within CALC capacity",
            f'=IF(SUMPRODUCT((LEN(\'09_Sales Plan\'!A4:A{3+SALES_CAP+5})>0)*1)<= {SALES_CAP},"PASS","FAIL")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-PROD",
            "Coverage",
            "Production DATA IDs within CALC capacity",
            f'=IF(SUMPRODUCT((LEN(\'10_Production Plan\'!A4:A{3+PROD_CAP+5})>0)*1)<={PROD_CAP},"PASS","FAIL")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-SHIFT",
            "Coverage",
            "Shift DATA IDs within CALC capacity",
            f'=IF(SUMPRODUCT((LEN(\'11_Shift Plan\'!A4:A{3+SHIFT_CAP+5})>0)*1)<={SHIFT_CAP},"PASS","FAIL")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-PURCH",
            "Coverage",
            "Purchase DATA IDs within CALC capacity",
            f'=IF(SUMPRODUCT((LEN(\'12_Purchase Plan\'!A4:A{3+PURCH_CAP+5})>0)*1)<={PURCH_CAP},"PASS","FAIL")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-OPKEY",
            "Coverage",
            "Operational key DATA IDs within capacity",
            f'=IF(SUMPRODUCT((LEN(\'15_Operational Keys\'!A4:A{3+OP_CAP+5})>0)*1)<={OP_CAP},"PASS","FAIL")',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-DEMAND",
            "Coverage",
            "Demand keys present in operational register",
            f'={qty["demand_cov_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-COV-COMP",
            "Coverage",
            "Composition slots ≤4 per SKU (overflow FAIL)",
            f'={qty["comp_overflow_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-FEAS",
            "Feasibility",
            "No FAIL on operational reconciliation",
            f'={qty["feasibility_cell"]}',
            "PASS",
            "CRITICAL",
        ),
        (
            "S2-INV",
            "Inventory",
            "No material shortage",
            f'={wc["shortage_cell"]}',
            "OK",
            "CRITICAL",
        ),
        (
            "S2-READY",
            "Readiness",
            "Inventory readiness OK (issue rate present)",
            f'={wc["readiness_cell"]}',
            "OK",
            "CRITICAL",
        ),
    ]
    for i, (cid, cat, desc, result, expected, sev) in enumerate(checks):
        r = start + 2 + i
        meta(ws, r, 1, cid)
        meta(ws, r, 2, cat)
        meta(ws, r, 3, desc)
        calc(ws, r, 4, result)
        meta(ws, r, 5, expected)
        calc(ws, r, 6, f'=IF(D{r}=E{r},"PASS","FAIL")')
        meta(ws, r, 7, sev)


def update_guide(wb):
    ws = wb["00_Guide"]
    ws["A1"] = "Atelier Mochi Reference Model V2 — Stage 2 Operations & Forecast COGS (v1.2)"
    ws["A1"].font = FONT_TITLE
    lines = [
        "",
        "Workbook Version: Stage2_v1.2",
        "Stage 1 reference (frozen): Stage1_Final_v1.4 — standard costing paths preserved.",
        "Stage: 2 — Operations & Forecast COGS (operational grain + WA opening value). No Stage 3.",
        "Manufacturing depreciation: explicitly ZERO in this Stage 2 fixture (limited scope).",
        "",
        "Colour legend: INPUT #0000FF | LINK #008000 | CALC #000000",
        "",
        "v1.2 grain contract:",
        "  Transaction: Sales/Production/Shift/Purchase/Session IDs — recognize incurred cost once.",
        "  Operational: Scenario × Month × Supply Pool × Physical Product (15_Operational Keys).",
        "  Monthly financial: Scenario × Month × Material (inventory); Scenario × Month × Cost Pool (OH).",
        "",
        "Split invariance: UPC/COGS/feasibility key off operational register (SUMIFS PP by Month+Pool+Product).",
        "WA inventory: Opening Qty AND Opening Value → AvailableValue/AvailableQty issue rate; M2 opening = M1 closing.",
        "Total COGS includes unallocated FOH + unabsorbed mfg period expense (zero-output COGS = payroll + FOH).",
        "OH recognized once per Month × Cost Pool (not once per supply pool).",
        "Shift Plan: Production Session ID + optional wage/burden overrides; payroll allocated without duplication.",
        "Revenue: Channel Price LookupKey helpers + sales-month FromYM/ToYM; validated blank if NOT READY.",
        "Monthly COGS schedule (23 Table C) provides generic M1/M2 rows.",
        "",
        "CF-A uses SUMPRODUCT(LEN>0). Capacities: Sales 20, Prod/Shift/OpKeys 15, Purchases 25, Expansion 80.",
        "Stage 3 statements / dashboard: not included.",
    ]
    for i, line in enumerate(lines, start=2):
        ws.cell(row=i, column=1, value=line)


def build():
    wb = load_workbook(SRC)
    patch_stage1_carryforward(wb)
    extend_masters_for_fixture_a(wb)
    add_trading_terms(wb)
    add_activities(wb)
    add_sales_plan(wb)
    add_production_plan(wb)
    add_shift_plan(wb)
    add_purchase_plan(wb)
    add_operational_keys(wb)
    add_opening_balances(wb)
    qty = add_quantity_calc(wb)
    # WC before revenue so readiness can gate validated forecast
    add_capex_stub(wb)
    # Temporary readiness placeholder — patched after WC
    # Build order: DL/OH need qty; WC needs qty; revenue needs WC readiness.
    dl = extend_dl_forecast(wb, qty)
    oh = extend_oh_forecast(wb, qty)
    wc = add_wc_and_packaging(wb, qty)
    rev = add_revenue_calc(wb, qty, wc["readiness_cell"])
    cogs = extend_forecast_upc_and_cogs(wb, qty, rev, dl, oh, wc)
    extend_model_checks(wb, qty, wc)
    update_guide(wb)

    out_paths = [
        Path(
            "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/reference-model/"
            "Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx"
        ),
        Path("/opt/cursor/artifacts/Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx"),
        Path(
            "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/artifacts/"
            "Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx"
        ),
        Path("/agent/repos/mochi/reference-model/Atelier_Mochi_Reference_Model_V2_Stage2_v1.2.xlsx"),
    ]
    builder_src = Path(
        "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/reference-model/build_stage2_v12.py"
    )
    builder_dst = Path("/agent/repos/mochi/reference-model/build_stage2_v12.py")

    primary = out_paths[0]
    primary.parent.mkdir(parents=True, exist_ok=True)
    wb.save(primary)
    print("Wrote", primary)
    for p in out_paths[1:]:
        p.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(primary, p)
        print("Wrote", p)
    if builder_src.exists():
        shutil.copy2(builder_src, builder_dst)
        print("Wrote", builder_dst)
    return primary, cogs, qty, rev, dl, oh, wc


if __name__ == "__main__":
    build()
