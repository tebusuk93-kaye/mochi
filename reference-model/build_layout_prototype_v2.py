#!/usr/bin/env python3
"""Atelier Mochi — Layout Prototype v2 (ILLUSTRATIVE layout acceptance only).

Not a financial engine. No migration of the 41-sheet V2 model.
Rules: one row per entity; columns = attributes / sequential calc steps;
INPUT #0000FF | LINK #008000 | CALC #000000; real Data Validation dropdowns.
Lookups use INDEX/MATCH (portable + verifiable in LibreOffice 24.2); V2 engine uses XLOOKUP.
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent
STORE = Path("/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244")
OUT_NAME = "Atelier_Mochi_Layout_Prototype_v2.xlsx"

BLUE, GREEN, BLACK = "0000FF", "008000", "000000"
F_INPUT = Font(name="Calibri", size=11, color=BLUE)
F_LINK = Font(name="Calibri", size=11, color=GREEN)
F_CALC = Font(name="Calibri", size=11, color=BLACK)
F_HDR = Font(name="Calibri", size=11, bold=True, color=BLACK)
F_TITLE = Font(name="Calibri", size=14, bold=True, color="1F4E3D")
F_SUB = Font(name="Calibri", size=11, bold=True, color="1F4E3D")
F_UNIT = Font(name="Calibri", size=9, italic=True, color="666666")
F_NOTE = Font(name="Calibri", size=10, italic=True, color="666666")
F_META = Font(name="Calibri", size=11, color=BLACK)
FILL_GROUP = PatternFill("solid", fgColor="D6E8D6")
FILL_HDR = PatternFill("solid", fgColor="E8F0E8")
FILL_ASSUME = PatternFill("solid", fgColor="FFF2CC")
FILL_BANNER = PatternFill("solid", fgColor="FFF8E7")
THIN = Border(*(Side(style="thin", color="CCCCCC"),) * 4)
THIN = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)
FILL_RED = PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")
FILL_AMBER = PatternFill("solid", bgColor="FFEB9C", fgColor="FFEB9C")

FONTS = {"INPUT": F_INPUT, "LINK": F_LINK, "CALC": F_CALC, "META": F_META}

D = dt.date
FAR = D(2099, 12, 31)


# ---------------------------------------------------------------- framework
class Col:
    def __init__(self, key, header, kind, w=14, unit="", group="", fmt=None,
                 dv=None, assume=False, f=None, cf=None, wrap=False):
        self.key, self.header, self.kind, self.w = key, header, kind, w
        self.unit, self.group, self.fmt, self.dv = unit, group, fmt, dv
        self.assume, self.f, self.cf, self.wrap = assume, f, cf, wrap


class Tbl:
    def __init__(self, key, sheet, name, title, cols, cap, rows=None, note=""):
        self.key, self.sheet, self.name, self.title = key, sheet, name, title
        self.cols, self.cap, self.rows, self.note = cols, cap, rows or [], note
        self.top = self.r0 = self.r1 = None
        self.letter = {}

    def place(self, top):
        self.top = top
        self.r0 = top + 5
        self.r1 = self.r0 + self.cap - 1
        for i, c in enumerate(self.cols):
            self.letter[c.key] = get_column_letter(2 + i)
        return self.r1 + 3


TB: dict[str, Tbl] = {}
LST: dict[str, str] = {}


def L(t, k):
    return TB[t].letter[k]


def c(t, k, r):
    return f"{L(t, k)}{r}"


def rg(t, k):
    T = TB[t]
    return f"'{T.sheet}'!${L(t, k)}${T.r0}:${L(t, k)}${T.r1}"


def xc(t, k, r):
    return f"'{TB[t].sheet}'!{L(t, k)}{r}"


def src(t_self, t_src, k, r):
    """Cross-sheet reference to the mirrored row in a source table."""
    return xc(t_src, k, TB[t_src].r0 + (r - TB[t_self].r0))


def lk(val, key, cell, nf='"NOT FOUND"'):
    return f"IFERROR(INDEX({val},MATCH({cell},{key},0)),{nf})"


SS = "'Start Here'"
CTRL = {
    "scen": f"{SS}!$C$5",
    "asof": f"{SS}!$C$6",
    "start": f"{SS}!$C$7",
    "rep": f"{SS}!$C$8",
    "repkey": f"{SS}!$C$9",
}


def LR(name):
    idx = [n for n, _ in SIMPLE_LISTS].index(name)
    col = get_column_letter(7 + idx)
    return f"=Lists!${col}$5:${col}${4 + len(SIMPLE_LISTS[idx][1])}"


def resolve_tokens(f):
    import re
    return re.sub(r"@\{(\w+)\.(\w+)\}", lambda m: rg(m.group(1), m.group(2)), f)


def dvlist(src_range, title="Select from list", msg="Pick a value from the dropdown."):
    return dict(type="list", formula1=src_range, title=title, msg=msg)


def inline(items):
    return dict(type="list", formula1='"' + ",".join(items) + '"', title="Select", msg="Pick a value.")


DV_DATE = dict(type="date", operator="between", formula1="36526", formula2="73415",
               title="Date", msg="Enter a valid date (2000-2100).")
DV_QTY = dict(type="decimal", operator="greaterThanOrEqual", formula1="0",
              title="Quantity", msg="Enter a number >= 0.")
DV_POS = dict(type="decimal", operator="greaterThan", formula1="0",
              title="Positive number", msg="Enter a number > 0.")
DV_PRICE = dict(type="decimal", operator="greaterThanOrEqual", formula1="0",
                title="Price", msg="Blank = price MISSING. 0 = confirmed zero price. Otherwise enter CAD >= 0.")
DV_YIELD = dict(type="decimal", operator="between", formula1="0.01", formula2="1",
                title="Yield", msg="Enter a fraction between 0.01 and 1 (e.g. 0.95 = 95%).")


def write_table(ws, T: Tbl):
    ws.cell(T.top, 2, T.title).font = F_SUB
    if T.note:
        ws.cell(T.top + 1, 2, T.note).font = F_NOTE
    gr, ur, hr = T.top + 2, T.top + 3, T.top + 4
    # group row (merged outside the table)
    i = 0
    while i < len(T.cols):
        g = T.cols[i].group
        j = i
        while j + 1 < len(T.cols) and T.cols[j + 1].group == g:
            j += 1
        a, b = 2 + i, 2 + j
        for cc in range(a, b + 1):
            cell = ws.cell(gr, cc)
            cell.fill, cell.border = FILL_GROUP, THIN
        ws.cell(gr, a, g).font = F_HDR
        ws.cell(gr, a).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if b > a:
            ws.merge_cells(start_row=gr, start_column=a, end_row=gr, end_column=b)
        i = j + 1
    for i, col in enumerate(T.cols):
        cc = 2 + i
        u = ws.cell(ur, cc, col.unit)
        u.font, u.border = F_UNIT, THIN
        u.alignment = Alignment(horizontal="center", wrap_text=True)
        h = ws.cell(hr, cc, col.header)
        h.font, h.fill, h.border = F_HDR, FILL_HDR, THIN
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(cc)].width = max(
            ws.column_dimensions[get_column_letter(cc)].width or 0, col.w)
    ws.row_dimensions[hr].height = 62
    for k in range(T.cap):
        r = T.r0 + k
        row = T.rows[k] if k < len(T.rows) else {}
        for i, col in enumerate(T.cols):
            cell = ws.cell(r, 2 + i)
            cell.font = FONTS[col.kind]
            cell.border = THIN
            if col.kind == "INPUT":
                v = row.get(col.key)
                if v is not None:
                    cell.value = v
                if col.assume:
                    cell.fill = FILL_ASSUME
            elif col.f:
                cell.value = col.f(r)
            if col.fmt:
                cell.number_format = col.fmt
            if col.wrap:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    tab = Table(displayName=T.name, ref=f"B{hr}:{get_column_letter(1 + len(T.cols))}{T.r1}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
    ws.add_table(tab)
    for i, col in enumerate(T.cols):
        letter = get_column_letter(2 + i)
        rng = f"{letter}{T.r0}:{letter}{T.r1}"
        if col.dv:
            d = dict(col.dv)
            f1 = d["formula1"]
            if callable(f1):
                f1 = f1(T)
            f1 = resolve_tokens(f1)
            if not f1.startswith('"'):
                f1 = f1.lstrip("=")
            dv = DataValidation(
                type=d["type"], operator=d.get("operator"), formula1=f1,
                formula2=d.get("formula2"), allow_blank=True,
                showErrorMessage=True, showInputMessage=True,
                errorTitle=d.get("title", "Invalid"), error=d.get("msg", "Invalid entry"),
                promptTitle=d.get("title", ""), prompt=d.get("msg", ""),
            )
            dv.add(rng)
            ws.add_data_validation(dv)
        if col.cf == "val":
            ws.conditional_formatting.add(
                rng, FormulaRule(formula=[f'AND({letter}{T.r0}<>"",{letter}{T.r0}<>"OK",{letter}{T.r0}<>"NONE RECORDED",{letter}{T.r0}<>"INACTIVE")'], fill=FILL_RED))
        elif col.cf == "price":
            ws.conditional_formatting.add(
                rng, FormulaRule(formula=[f'{letter}{T.r0}="CONFIRMED ZERO"'], fill=FILL_AMBER))
            ws.conditional_formatting.add(
                rng, FormulaRule(formula=[f'AND({letter}{T.r0}<>"",{letter}{T.r0}<>"OK",{letter}{T.r0}<>"CONFIRMED ZERO")'], fill=FILL_RED))


def sheet_header(ws, title, layer, purpose, extra=None):
    ws.sheet_view.showGridLines = False
    ws["B1"] = title
    ws["B1"].font = F_TITLE
    ws["B2"] = f"{layer} — {purpose}"
    ws["B2"].font = F_NOTE
    ws["B3"] = ("ILLUSTRATIVE DEMO layout prototype — not a calculation engine. "
                "Blue = input | Green = retrieval | Black = local calculation | Yellow fill = ASSUMPTION.")
    ws["B3"].font = F_NOTE
    if extra:
        ws["B4"] = extra
        ws["B4"].font = F_NOTE
    ws.column_dimensions["A"].width = 2


def kv(ws, r, label, kind, formula_or_val, unit="", note="", fmt=None, assume=False):
    ws.cell(r, 2, label).font = F_META
    cell = ws.cell(r, 3, formula_or_val)
    cell.font = FONTS[kind]
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if assume:
        cell.fill = FILL_ASSUME
    ws.cell(r, 4, unit).font = F_UNIT
    ws.cell(r, 5, note).font = F_NOTE


# ---------------------------------------------------------------- data
SUPPLIERS = [("Hana Wholesale Foods", "SUP-001"), ("Packaging Depot Toronto", "SUP-002")]
CHANNELS = [("Retail counter", "CH-RETAIL"), ("Wholesale and cafes", "CH-WHOLESALE"), ("Online pre-order", "CH-ONLINE")]
ACTS = [
    ("Opening weekend pop-up", "ACT-001", "Pop-up", D(2026, 1, 9), D(2026, 1, 11)),
    ("Cherry blossom market (2 days)", "ACT-002", "Market", D(2026, 2, 21), D(2026, 2, 22)),
    ("Wholesale and cafe orders", "ACT-003", "Wholesale", D(2026, 1, 1), D(2026, 1, 31)),
]
POOLS = [
    ("Opening weekend - January 2026 (monthly approximation)", "POOL-001", "ACT-001", "Month (approximation)", D(2026, 1, 1)),
    ("Cherry blossom market - Day 1 (Sat)", "POOL-002", "ACT-002", "Day", D(2026, 2, 21)),
    ("Cherry blossom market - Day 2 (Sun)", "POOL-003", "ACT-002", "Day", D(2026, 2, 22)),
    ("Wholesale - January 2026 (monthly approximation)", "POOL-004", "ACT-003", "Month (approximation)", D(2026, 1, 1)),
]
MATS = [
    ("Glutinous rice flour", "MAT-001", "Ingredient", "kg", "g", 1000, 1.0, "SUP-001"),
    ("Granulated sugar", "MAT-002", "Ingredient", "kg", "g", 1000, 1.0, "SUP-001"),
    ("White bean paste powder", "MAT-003", "Ingredient", "kg", "g", 1000, 1.0, "SUP-001"),
    ("Strawberry", "MAT-004", "Ingredient", "box", "piece", 12, 0.90, "SUP-001"),
    ("Matcha powder", "MAT-005", "Ingredient", "tin", "g", 100, 1.0, "SUP-001"),
    ("Sencha leaf", "MAT-006", "Ingredient", "bag", "g", 500, 1.0, "SUP-001"),
    ("Filtered water", "MAT-007", "Ingredient", "L", "ml", 1000, 1.0, "SUP-001"),
    ("Black sesame paste", "MAT-008", "Ingredient", "tin", "g", 200, 1.0, "SUP-001"),
    ("Individual wrapper", "MAT-009", "Packaging", "pack", "piece", 100, 1.0, "SUP-002"),
    ("Four-piece gift box", "MAT-010", "Packaging", "case", "piece", 50, 1.0, "SUP-002"),
    ("Paper tea cup", "MAT-011", "Packaging", "sleeve", "piece", 50, 1.0, "SUP-002"),
]
SUP_NAME = dict((i, n) for n, i in SUPPLIERS)
MAT_LABEL = {i: f"{n} [{i}]" for n, i, *_ in MATS}
SUP_LABEL = {i: f"{n} [{i}]" for n, i in SUPPLIERS}
PRICES = [
    ("PRC-001", "MAT-001", "SUP-001", 5, 22.50, D(2026, 1, 1), FAR),
    ("PRC-001-OLD", "MAT-001", "SUP-001", 5, 19.00, D(2024, 1, 1), D(2025, 12, 31)),
    ("PRC-002", "MAT-002", "SUP-001", 10, 18.00, D(2026, 1, 1), FAR),
    ("PRC-003", "MAT-003", "SUP-001", 2, 28.00, D(2026, 1, 1), FAR),
    ("PRC-004", "MAT-004", "SUP-001", 1, 9.60, D(2026, 1, 1), FAR),
    ("PRC-005", "MAT-005", "SUP-001", 1, 18.00, D(2026, 1, 1), FAR),
    ("PRC-006", "MAT-006", "SUP-001", 1, 25.00, D(2026, 1, 1), FAR),
    ("PRC-007", "MAT-007", "SUP-001", 20, 0, D(2026, 1, 1), FAR),
    ("PRC-008", "MAT-008", "SUP-001", 1, None, D(2026, 1, 1), FAR),
    ("PRC-009", "MAT-009", "SUP-002", 1, 8.00, D(2026, 1, 1), FAR),
    ("PRC-010", "MAT-010", "SUP-002", 1, 40.00, D(2026, 1, 1), FAR),
    ("PRC-011", "MAT-011", "SUP-002", 1, 9.00, D(2026, 1, 1), FAR),
]
RECIPES = [
    ("Mochi skin", "RCP-001", "Component", 10, "piece"),
    ("White bean paste filling", "RCP-002", "Component", 10, "piece"),
    ("Strawberry daifuku", "RCP-003", "Finished Product", 10, "piece"),
    ("Matcha daifuku", "RCP-004", "Finished Product", 10, "piece"),
    ("Sencha tea cup", "RCP-005", "Finished Product", 10, "cup"),
]
RCP_LABEL = {i: f"{n} [{i}]" for n, i, *_ in RECIPES}
COMP = [
    ("RL-001", "RCP-001", MAT_LABEL["MAT-001"], 120, "g"),
    ("RL-002", "RCP-001", MAT_LABEL["MAT-002"], 0.04, "kg"),
    ("RL-003", "RCP-001", MAT_LABEL["MAT-007"], 0.1, "L"),
    ("RL-004", "RCP-002", MAT_LABEL["MAT-003"], 150, "g"),
    ("RL-005", "RCP-002", MAT_LABEL["MAT-002"], 0.05, "kg"),
    ("RL-006", "RCP-003", RCP_LABEL["RCP-001"], 10, "piece"),
    ("RL-007", "RCP-003", RCP_LABEL["RCP-002"], 10, "piece"),
    ("RL-008", "RCP-003", MAT_LABEL["MAT-004"], 10, "piece"),
    ("RL-009", "RCP-004", RCP_LABEL["RCP-001"], 10, "piece"),
    ("RL-010", "RCP-004", RCP_LABEL["RCP-002"], 10, "piece"),
    ("RL-011", "RCP-004", MAT_LABEL["MAT-005"], 8, "g"),
    ("RL-012", "RCP-005", MAT_LABEL["MAT-006"], 20, "g"),
    ("RL-013", "RCP-005", MAT_LABEL["MAT-007"], 2, "L"),
]
PRODUCTS = [
    ("Strawberry daifuku", "PRD-001", "RCP-003", 0.95),
    ("Matcha daifuku", "PRD-002", "RCP-004", 0.95),
    ("Sencha tea cup", "PRD-003", "RCP-005", 1.0),
]
PRD_LABEL = {i: f"{n} [{i}]" for n, i, *_ in PRODUCTS}
SKUS = [
    ("Strawberry daifuku - single", "SKU-001", "Single", "piece"),
    ("Matcha daifuku - single", "SKU-002", "Single", "piece"),
    ("Four-piece daifuku box (2 strawberry + 2 matcha)", "SKU-003", "Bundle", "box"),
    ("Sencha tea - cup", "SKU-004", "Single", "cup"),
]
SKU_LABEL = {i: f"{n} [{i}]" for n, i, *_ in SKUS}
SKUC = [
    ("CMP-001", "SKU-001", "PRD-001", 1),
    ("CMP-002", "SKU-002", "PRD-002", 1),
    ("CMP-003", "SKU-003", "PRD-001", 2),
    ("CMP-004", "SKU-003", "PRD-002", 2),
    ("CMP-005", "SKU-004", "PRD-003", 1),
]
APPLIES = {**{k: v for k, v in PRD_LABEL.items()}, **{k: v for k, v in SKU_LABEL.items()}}
PKG = [
    ("PKG-001", "Physical Product", PRD_LABEL["PRD-001"], MAT_LABEL["MAT-009"], 1, "piece", "Production", "Per sellable unit"),
    ("PKG-002", "Physical Product", PRD_LABEL["PRD-002"], MAT_LABEL["MAT-009"], 1, "piece", "Production", "Per sellable unit"),
    ("PKG-003", "Physical Product", PRD_LABEL["PRD-003"], MAT_LABEL["MAT-011"], 1, "piece", "Production", "Per sellable unit"),
    ("PKG-004", "Selling SKU", SKU_LABEL["SKU-003"], MAT_LABEL["MAT-010"], 1, "piece", "Sale", "Per selling unit sold"),
]
ACT_LABEL = {i: f"{n} [{i}]" for n, i, *_ in ACTS}
CH_LABEL = {i: f"{n} [{i}]" for n, i in CHANNELS}
POOL_LABEL = {i: f"{n} [{i}]" for n, i, *_ in POOLS}
JAN, FEB = D(2026, 1, 1), D(2026, 2, 1)
LAB_LABEL = "Production baker [LAB-001]"

UNITS = [  # unit, dimension, factor to dimension base
    ("g", "mass", 1), ("kg", "mass", 1000), ("ml", "volume", 1), ("L", "volume", 1000),
    ("piece", "count-piece", 1), ("cup", "count-cup", 1),
    ("box", "pack", None), ("pack", "pack", None), ("case", "pack", None),
    ("tin", "pack", None), ("bag", "pack", None), ("sleeve", "pack", None),
]
SIMPLE_LISTS = [
    ("Base unit", ["g", "ml", "piece", "cup"]),
    ("Material type", ["Ingredient", "Packaging", "Consumable"]),
    ("Recipe type", ["Component", "Finished Product"]),
    ("Production method", ["Batch", "Made to order"]),
    ("Inventory policy", ["Same-day dispose", "Carry forward"]),
    ("SKU type", ["Single", "Bundle", "Set"]),
    ("Selling unit", ["piece", "box", "cup", "set"]),
    ("Packaging stage", ["Production", "Sale"]),
    ("Applies-to type", ["Physical Product", "Selling SKU"]),
    ("Consumption driver", ["Per sellable unit", "Per selling unit sold"]),
    ("Status", ["Active", "Inactive"]),
    ("Scenario", ["Base", "Downside", "Upside"]),
    ("Data status", ["DEMO", "ESTIMATED", "CONFIRMED", "TBD"]),
    ("Pool granularity", ["Day", "Month (approximation)"]),
    ("Activity type", ["Pop-up", "Market", "Wholesale", "Private event"]),
]


# ---------------------------------------------------------------- table defs
def define_tables():
    # ---------- Ingredients Master
    sh = "Ingredients Master"
    TB["sup"] = Tbl("sup", "Trading and Events Master", "tblSuppliers", "Table A - Suppliers", [
        Col("name", "Supplier name", "INPUT", 30, "text", "Identification"),
        Col("id", "Supplier ID", "INPUT", 12, "ID", "Identification"),
        Col("status", "Active status", "INPUT", 12, "enum", "Control", dv=dvlist(LR("Status"))),
        Col("label", "Pick-list label", "CALC", 40, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("sup","name",r)}="",{c("sup","id",r)}=""),"",{c("sup","name",r)}&" ["&{c("sup","id",r)}&"]")'),
    ], 5, [dict(name=n, id=i, status="Active") for n, i in SUPPLIERS])

    TB["mat"] = Tbl("mat", sh, "tblMaterials", "Table A - Materials entity (one row per material)", [
        Col("name", "Ingredient or material name", "INPUT", 28, "text", "Identification"),
        Col("id", "Material ID", "INPUT", 12, "ID (assigned)", "Identification"),
        Col("type", "Material type", "INPUT", 13, "enum", "Identification", dv=dvlist(LR("Material type"))),
        Col("pu", "Purchase unit", "INPUT", 11, "unit", "Purchase and base units", dv=dvlist("=Lists!$A$5:$A$16")),
        Col("bu", "Base unit", "INPUT", 10, "unit", "Purchase and base units", dv=dvlist(LR("Base unit"))),
        Col("conv", "Base units per purchase unit", "INPUT", 14, "base units / purchase unit", "Purchase and base units",
            fmt="#,##0.####", dv=DV_POS),
        Col("yield", "Usable yield", "INPUT", 10, "% of base unit usable", "Usable yield", fmt="0%", assume=True, dv=DV_YIELD),
        Col("sup", "Default supplier", "INPUT", 34, "select", "Supplier and status", dv=dvlist("@{sup.label}")),
        Col("supid", "Default supplier ID", "LINK", 12, "ID", "Supplier and status",
            f=lambda r: f'=IF({c("mat","sup",r)}="","",{lk(rg("sup","id"), rg("sup","label"), c("mat","sup",r))})'),
        Col("status", "Active status", "INPUT", 10, "enum", "Supplier and status", dv=dvlist(LR("Status"))),
        Col("dstatus", "Data status", "INPUT", 11, "enum", "Supplier and status", dv=dvlist(LR("Data status"))),
        Col("label", "Pick-list label", "CALC", 38, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("mat","name",r)}="",{c("mat","id",r)}=""),"",{c("mat","name",r)}&" ["&{c("mat","id",r)}&"]")'),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("mat","id",r)}="","",IF(COUNTIF({rg("mat","id")},{c("mat","id",r)})>1,"DUPLICATE ID",'
                f'IF(COUNTIF({rg("mat","name")},{c("mat","name",r)})>1,"DUPLICATE NAME",'
                f'IF(OR(NOT(ISNUMBER({c("mat","conv",r)})),{c("mat","conv",r)}<=0),"INVALID CONVERSION",'
                f'IF(OR(NOT(ISNUMBER({c("mat","yield",r)})),{c("mat","yield",r)}<=0,{c("mat","yield",r)}>1),"INVALID YIELD",'
                f'IF({c("mat","supid",r)}="NOT FOUND","SUPPLIER NOT FOUND","OK"))))))')),
    ], 12, [dict(name=n, id=i, type=t, pu=pu, bu=bu, conv=cv, yield_=y, sup=SUP_LABEL[s], status="Active", dstatus="DEMO")
            for n, i, t, pu, bu, cv, y, s in MATS])
    for rw in TB["mat"].rows:
        rw["yield"] = rw.pop("yield_")

    TB["price"] = Tbl("price", sh, "tblPriceRecords", "Table B - Supplier price records (effective-dated; blank price = MISSING, 0 = confirmed zero)", [
        Col("prid", "Price record ID", "INPUT", 14, "ID (assigned)", "Price record"),
        Col("mat", "Material", "INPUT", 36, "select", "Price record", dv=dvlist("@{mat.label}")),
        Col("matid", "Material ID", "LINK", 12, "ID", "Price record",
            f=lambda r: f'=IF({c("price","mat",r)}="","",{lk(rg("mat","id"), rg("mat","label"), c("price","mat",r))})'),
        Col("sup", "Supplier", "INPUT", 34, "select", "Supplier", dv=dvlist("@{sup.label}")),
        Col("supid", "Supplier ID", "LINK", 12, "ID", "Supplier",
            f=lambda r: f'=IF({c("price","sup",r)}="","",{lk(rg("sup","id"), rg("sup","label"), c("price","sup",r))})'),
        Col("qty", "Purchase quantity", "INPUT", 12, "purchase units", "Quantity and price", fmt="#,##0.####", dv=DV_POS),
        Col("pu", "Purchase unit", "LINK", 11, "unit", "Quantity and price",
            f=lambda r: f'=IF({c("price","matid",r)}="","",{lk(rg("mat","pu"), rg("mat","id"), c("price","matid",r))})'),
        Col("price", "Purchase price", "INPUT", 12, "CAD (excl. recoverable tax)", "Quantity and price", fmt="#,##0.00", dv=DV_PRICE),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Effective dating", dv=dvlist(LR("Scenario"))),
        Col("from", "Effective from", "INPUT", 12, "date", "Effective dating", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("to", "Effective to", "INPUT", 12, "date", "Effective dating", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("status", "Active status", "INPUT", 10, "enum", "Effective dating", dv=dvlist(LR("Status"))),
        Col("val", "Validation", "CALC", 24, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("price","prid",r)}="","",IF(COUNTIF({rg("price","prid")},{c("price","prid",r)})>1,"DUPLICATE ID",'
                f'IF(OR({c("price","matid",r)}="NOT FOUND",{c("price","supid",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(NOT(ISNUMBER({c("price","qty",r)})),{c("price","qty",r)}<=0),"INVALID QUANTITY",'
                f'IF(OR(NOT(ISNUMBER({c("price","from",r)})),NOT(ISNUMBER({c("price","to",r)})),{c("price","from",r)}>{c("price","to",r)}),"CHECK DATES","OK")))))')),
    ], 14, [dict(prid=p, mat=MAT_LABEL[m], sup=SUP_LABEL[s], qty=q, price=pr, scen="Base", status="Active", **{"from": f, "to": t})
            for p, m, s, q, pr, f, t in PRICES])

    # ---------- Material Unit Cost
    sh = "Material Unit Cost"
    TB["muc_a"] = Tbl("muc_a", sh, "tblPriceApplicability", "Table A - Price applicability (one row per price record; retrieve green, flags black)", [
        Col("prid", "Price record ID", "LINK", 14, "ID", "Retrieved from price records",
            f=lambda r: f'=IF({src("muc_a","price","prid",r)}="","",{src("muc_a","price","prid",r)})'),
        Col("matid", "Material ID", "LINK", 12, "ID", "Retrieved from price records",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","matid",r)})'),
        Col("supid", "Supplier ID", "LINK", 12, "ID", "Retrieved from price records",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","supid",r)})'),
        Col("qty", "Purchase quantity", "LINK", 12, "purchase units", "Retrieved from price records", fmt="#,##0.####",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","qty",r)})'),
        Col("price", "Purchase price", "LINK", 12, "CAD (blank = missing)", "Retrieved from price records", fmt="#,##0.00",
            f=lambda r: f'=IF(OR({c("muc_a","prid",r)}="",{src("muc_a","price","price",r)}=""),"",{src("muc_a","price","price",r)})'),
        Col("scen", "Scenario", "LINK", 10, "enum", "Retrieved from price records",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","scen",r)})'),
        Col("from", "Effective from", "LINK", 12, "date", "Retrieved from price records", fmt="yyyy-mm-dd",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","from",r)})'),
        Col("to", "Effective to", "LINK", 12, "date", "Retrieved from price records", fmt="yyyy-mm-dd",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","to",r)})'),
        Col("status", "Active status", "LINK", 10, "enum", "Retrieved from price records",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","status",r)})'),
        Col("dsup", "Default supplier ID of material", "LINK", 14, "ID", "Retrieved from material",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",{lk(rg("mat","supid"), rg("mat","id"), c("muc_a","matid",r))})'),
        Col("dateok", "Date OK", "CALC", 8, "1/0", "Applicability flags",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",IF(AND(ISNUMBER({c("muc_a","from",r)}),ISNUMBER({c("muc_a","to",r)}),$C$6>={c("muc_a","from",r)},$C$6<={c("muc_a","to",r)}),1,0))'),
        Col("scenok", "Scenario OK", "CALC", 9, "1/0", "Applicability flags",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",IF({c("muc_a","scen",r)}=$C$5,1,0))'),
        Col("actok", "Active OK", "CALC", 9, "1/0", "Applicability flags",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",IF({c("muc_a","status",r)}="Active",1,0))'),
        Col("supok", "Supplier OK", "CALC", 10, "1/0", "Applicability flags",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",IF(AND({c("muc_a","supid",r)}<>"",{c("muc_a","supid",r)}={c("muc_a","dsup",r)}),1,0))'),
        Col("app", "Applicable", "CALC", 10, "1/0", "Applicability flags",
            f=lambda r: f'=IF({c("muc_a","prid",r)}="","",IF(AND({c("muc_a","dateok",r)}=1,{c("muc_a","scenok",r)}=1,{c("muc_a","actok",r)}=1,{c("muc_a","supok",r)}=1),1,0))'),
        Col("appkey", "Applicable material key", "CALC", 14, "ID or blank", "Applicability flags",
            f=lambda r: f'=IF({c("muc_a","app",r)}=1,{c("muc_a","matid",r)},"")'),
    ], 14)
    TB["muc_b"] = Tbl("muc_b", sh, "tblMaterialUnitCost", "Table B - Applicable material cost (one row per material)", [
        Col("name", "Material name", "LINK", 28, "text", "Identification",
            f=lambda r: f'=IF({src("muc_b","mat","id",r)}="","",{src("muc_b","mat","name",r)})'),
        Col("id", "Material ID", "LINK", 12, "ID", "Identification",
            f=lambda r: f'=IF({src("muc_b","mat","id",r)}="","",{src("muc_b","mat","id",r)})'),
        Col("pu", "Purchase unit", "LINK", 10, "unit", "Units and yield",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",{src("muc_b","mat","pu",r)})'),
        Col("bu", "Base unit", "LINK", 10, "unit", "Units and yield",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",{src("muc_b","mat","bu",r)})'),
        Col("conv", "Base units per purchase unit", "LINK", 14, "base / purchase", "Units and yield", fmt="#,##0.####",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",{src("muc_b","mat","conv",r)})'),
        Col("yield", "Usable yield", "LINK", 10, "%", "Units and yield", fmt="0%",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",{src("muc_b","mat","yield",r)})'),
        Col("cnt", "Applicable price records", "CALC", 12, "count", "Applicable price selection",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",COUNTIF({rg("muc_a","appkey")},{c("muc_b","id",r)}))'),
        Col("idx", "Applicable row position", "CALC", 12, "index", "Applicable price selection",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",IFERROR(MATCH({c("muc_b","id",r)},{rg("muc_a","appkey")},0),""))'),
        Col("qty", "Purchase quantity", "CALC", 12, "purchase units", "Applicable price selection", fmt="#,##0.####",
            f=lambda r: f'=IF({c("muc_b","idx",r)}="","",INDEX({rg("muc_a","qty")},{c("muc_b","idx",r)}))'),
        Col("price", "Purchase price", "CALC", 12, "CAD", "Applicable price selection", fmt="#,##0.00",
            f=lambda r: f'=IF({c("muc_b","idx",r)}="","",INDEX({rg("muc_a","price")},{c("muc_b","idx",r)}))'),
        Col("status", "Price status", "CALC", 18, "status", "Applicable price selection", cf="price",
            f=lambda r: (
                f'=IF({c("muc_b","id",r)}="","",IF({c("muc_b","cnt",r)}=0,"NO PRICE RECORD",'
                f'IF({c("muc_b","cnt",r)}>1,"AMBIGUOUS PRICE",IF(NOT(ISNUMBER({c("muc_b","price",r)})),"MISSING PRICE",'
                f'IF({c("muc_b","price",r)}=0,"CONFIRMED ZERO","OK")))))')),
        Col("cp", "Cost per purchase unit", "CALC", 14, "CAD / purchase unit", "Unit cost chain", fmt="0.000000",
            f=lambda r: (
                f'=IF({c("muc_b","id",r)}="","",IF(AND(OR({c("muc_b","status",r)}="OK",{c("muc_b","status",r)}="CONFIRMED ZERO"),'
                f'ISNUMBER({c("muc_b","qty",r)})),IF({c("muc_b","qty",r)}>0,{c("muc_b","price",r)}/{c("muc_b","qty",r)},"INVALID"),"INVALID"))')),
        Col("cb", "Cost per base unit", "CALC", 14, "CAD / base unit", "Unit cost chain", fmt="0.000000",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",IF(AND(ISNUMBER({c("muc_b","cp",r)}),ISNUMBER({c("muc_b","conv",r)})),IF({c("muc_b","conv",r)}>0,{c("muc_b","cp",r)}/{c("muc_b","conv",r)},"INVALID"),"INVALID"))'),
        Col("cu", "Cost per usable base unit", "CALC", 14, "CAD / usable base unit", "Unit cost chain", fmt="0.000000",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",IF(AND(ISNUMBER({c("muc_b","cb",r)}),ISNUMBER({c("muc_b","yield",r)})),IF({c("muc_b","yield",r)}>0,{c("muc_b","cb",r)}/{c("muc_b","yield",r)},"INVALID"),"INVALID"))'),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",IF(ISNUMBER({c("muc_b","cu",r)}),"OK","INVALID"))'),
    ], 12)

    # ---------- Recipe Register / Composition
    TB["rr"] = Tbl("rr", "Recipe Register", "tblRecipeRegister", "Table A - Recipe Register (one row per recipe; batch output stored once)", [
        Col("name", "Recipe name", "INPUT", 28, "text", "Identification"),
        Col("id", "Recipe ID", "INPUT", 11, "ID (assigned)", "Identification"),
        Col("type", "Recipe type", "INPUT", 17, "enum", "Identification", dv=dvlist(LR("Recipe type"))),
        Col("bqty", "Batch output quantity", "INPUT", 12, "output units / batch", "Batch output", fmt="#,##0.####", dv=DV_POS),
        Col("bunit", "Output unit", "INPUT", 10, "unit", "Batch output", dv=dvlist("=Lists!$A$5:$A$10")),
        Col("ver", "Recipe version", "INPUT", 9, "text", "Version and validity"),
        Col("from", "Effective from", "INPUT", 12, "date", "Version and validity", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("to", "Effective to", "INPUT", 12, "date", "Version and validity", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Version and validity", dv=dvlist(LR("Scenario"))),
        Col("status", "Active status", "INPUT", 10, "enum", "Version and validity", dv=dvlist(LR("Status"))),
        Col("label", "Pick-list label", "CALC", 36, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("rr","name",r)}="",{c("rr","id",r)}=""),"",{c("rr","name",r)}&" ["&{c("rr","id",r)}&"]")'),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("rr","id",r)}="","",IF(COUNTIF({rg("rr","id")},{c("rr","id",r)})>1,"DUPLICATE ID",'
                f'IF(OR(NOT(ISNUMBER({c("rr","bqty",r)})),{c("rr","bqty",r)}<=0),"INVALID BATCH OUTPUT",'
                f'IF(OR(NOT(ISNUMBER({c("rr","from",r)})),NOT(ISNUMBER({c("rr","to",r)})),{c("rr","from",r)}>{c("rr","to",r)}),"CHECK DATES","OK"))))')),
    ], 8, [dict(name=n, id=i, type=t, bqty=q, bunit=u, ver="v1", scen="Base", status="Active", **{"from": D(2026, 1, 1), "to": FAR})
           for n, i, t, q, u in RECIPES])

    unitlk = lambda unit_cell, col: f'IFERROR(INDEX(Lists!${col}$5:${col}$16,MATCH({unit_cell},Lists!$A$5:$A$16,0)),"NOT FOUND")'
    TB["rc"] = Tbl("rc", "Recipe Composition", "tblRecipeComposition", "Table B - Recipe Composition (one row per input line; pick from dropdowns, IDs retrieved)", [
        Col("lineid", "Recipe line ID", "INPUT", 11, "ID (assigned)", "Line"),
        Col("parent", "Parent recipe", "INPUT", 34, "select from register", "Parent recipe", dv=dvlist("@{rr.label}")),
        Col("pid", "Parent recipe ID", "LINK", 11, "ID", "Parent recipe",
            f=lambda r: f'=IF({c("rc","parent",r)}="","",{lk(rg("rr","id"), rg("rr","label"), c("rc","parent",r))})'),
        Col("pver", "Recipe version", "LINK", 9, "text", "Parent recipe",
            f=lambda r: f'=IF({c("rc","parent",r)}="","",{lk(rg("rr","ver"), rg("rr","label"), c("rc","parent",r))})'),
        Col("input", "Ingredient or component recipe", "INPUT", 38, "select", "Input selection", dv=dvlist("=Lists!$W$5:$W$24")),
        Col("iid", "Input ID", "LINK", 11, "ID", "Input selection",
            f=lambda r: f'=IF({c("rc","input",r)}="","",{lk("Lists!$X$5:$X$24","Lists!$W$5:$W$24",c("rc","input",r))})'),
        Col("itype", "Input type", "LINK", 15, "derived", "Input selection",
            f=lambda r: f'=IF({c("rc","input",r)}="","",{lk("Lists!$Y$5:$Y$24","Lists!$W$5:$W$24",c("rc","input",r))})'),
        Col("qty", "Quantity per batch", "INPUT", 11, "in unit chosen", "Quantity", fmt="#,##0.####", dv=DV_POS),
        Col("unit", "Quantity unit", "INPUT", 9, "unit", "Quantity", dv=dvlist("=Lists!$A$5:$A$10")),
        Col("ibase", "Input base or output unit", "LINK", 11, "unit", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("rc","input",r)}="","",{lk("Lists!$Z$5:$Z$24","Lists!$W$5:$W$24",c("rc","input",r))})'),
        Col("udim", "Dimension of chosen unit", "LINK", 12, "dimension", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("rc","unit",r)}="","",{unitlk(c("rc","unit",r),"B")})'),
        Col("ufac", "Factor of chosen unit", "LINK", 10, "to dimension base", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("rc","unit",r)}="","",{unitlk(c("rc","unit",r),"C")})'),
        Col("bdim", "Dimension of base unit", "LINK", 12, "dimension", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("rc","ibase",r)}="","",{unitlk(c("rc","ibase",r),"B")})'),
        Col("bfac", "Factor of base unit", "LINK", 10, "to dimension base", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("rc","ibase",r)}="","",{unitlk(c("rc","ibase",r),"C")})'),
        Col("conv", "Conversion factor", "CALC", 11, "chosen unit -> base", "Unit conversion (retrieve then calculate)", fmt="#,##0.####",
            f=lambda r: (
                f'=IF({c("rc","lineid",r)}="","",IF(AND(ISNUMBER({c("rc","ufac",r)}),ISNUMBER({c("rc","bfac",r)})),'
                f'IF({c("rc","udim",r)}={c("rc","bdim",r)},{c("rc","ufac",r)}/{c("rc","bfac",r)},"INVALID UNIT"),"INVALID UNIT"))')),
        Col("qbase", "Quantity in base or output unit", "CALC", 13, "base / output units", "Unit conversion (retrieve then calculate)", fmt="#,##0.####",
            f=lambda r: f'=IF({c("rc","lineid",r)}="","",IF(AND(ISNUMBER({c("rc","qty",r)}),ISNUMBER({c("rc","conv",r)})),{c("rc","qty",r)}*{c("rc","conv",r)},"INVALID"))'),
        Col("status", "Line status", "INPUT", 10, "enum", "Control", dv=dvlist(LR("Status"))),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("rc","lineid",r)}="","",IF(COUNTIF({rg("rc","lineid")},{c("rc","lineid",r)})>1,"DUPLICATE ID",'
                f'IF({c("rc","pid",r)}="","SELECT PARENT RECIPE",IF({c("rc","pid",r)}="NOT FOUND","PARENT NOT FOUND",'
                f'IF({c("rc","iid",r)}="","SELECT INPUT",IF({c("rc","iid",r)}="NOT FOUND","INPUT NOT FOUND",'
                f'IF({c("rc","iid",r)}={c("rc","pid",r)},"SELF-REFERENCE",IF({c("rc","itype",r)}="Finished Recipe","FINISHED USED AS INPUT",'
                f'IF(NOT(ISNUMBER({c("rc","qbase",r)})),"INVALID UNIT OR QTY","OK")))))))))')),
    ], 20, [dict(lineid=a, parent=RCP_LABEL[b], input=cc, qty=q, unit=u, status="Active") for a, b, cc, q, u in COMP])

    # ---------- Recipe Cost
    TB["rl"] = Tbl("rl", "Recipe Cost", "tblRecipeLineCost", "Table A - Recipe line costing (one row per composition line)", [
        Col("lineid", "Recipe line ID", "LINK", 11, "ID", "Retrieved from composition",
            f=lambda r: f'=IF({src("rl","rc","lineid",r)}="","",{src("rl","rc","lineid",r)})'),
        Col("pid", "Parent recipe ID", "LINK", 11, "ID", "Retrieved from composition",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{src("rl","rc","pid",r)})'),
        Col("iid", "Input ID", "LINK", 11, "ID", "Retrieved from composition",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{src("rl","rc","iid",r)})'),
        Col("itype", "Input type", "LINK", 15, "text", "Retrieved from composition",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{src("rl","rc","itype",r)})'),
        Col("qbase", "Quantity in base or output unit", "LINK", 13, "base / output units", "Retrieved from composition", fmt="#,##0.####",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{src("rl","rc","qbase",r)})'),
        Col("lact", "Line status", "LINK", 10, "enum", "Retrieved from composition",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{src("rl","rc","status",r)})'),
        Col("pact", "Parent status", "LINK", 10, "enum", "Retrieved from register",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{lk(rg("rr","status"), rg("rr","id"), c("rl","pid",r))})'),
        Col("pfrom", "Parent effective from", "LINK", 12, "date", "Retrieved from register", fmt="yyyy-mm-dd",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{lk(rg("rr","from"), rg("rr","id"), c("rl","pid",r))})'),
        Col("pto", "Parent effective to", "LINK", 12, "date", "Retrieved from register", fmt="yyyy-mm-dd",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{lk(rg("rr","to"), rg("rr","id"), c("rl","pid",r))})'),
        Col("pscen", "Parent scenario", "LINK", 10, "enum", "Retrieved from register",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",{lk(rg("rr","scen"), rg("rr","id"), c("rl","pid",r))})'),
        Col("app", "Applicable", "CALC", 10, "1/0", "Applicability",
            f=lambda r: (
                f'=IF({c("rl","lineid",r)}="","",IF(AND({c("rl","lact",r)}="Active",{c("rl","pact",r)}="Active",'
                f'ISNUMBER({c("rl","pfrom",r)}),ISNUMBER({c("rl","pto",r)}),{CTRL["asof"]}>={c("rl","pfrom",r)},'
                f'{CTRL["asof"]}<={c("rl","pto",r)},{c("rl","pscen",r)}={CTRL["scen"]}),1,0))')),
        Col("mcost", "Material cost per usable base unit", "LINK", 14, "CAD / base unit", "Ingredient lines", fmt="0.000000",
            f=lambda r: (
                f'=IF({c("rl","lineid",r)}="","",IF({c("rl","itype",r)}<>"Ingredient","",'
                f'{lk(rg("muc_b","cu"), rg("muc_b","id"), c("rl","iid",r))}))')),
        Col("icost", "Ingredient line cost", "CALC", 13, "CAD / batch", "Ingredient lines", fmt="#,##0.0000",
            f=lambda r: (
                f'=IF({c("rl","lineid",r)}="","",IF({c("rl","app",r)}<>1,"",IF({c("rl","itype",r)}<>"Ingredient","",'
                f'IF(AND(ISNUMBER({c("rl","qbase",r)}),ISNUMBER({c("rl","mcost",r)})),{c("rl","qbase",r)}*{c("rl","mcost",r)},"INVALID"))))')),
        Col("ccu", "Component cost per output unit", "CALC", 14, "CAD / output unit", "Component lines", fmt="0.000000",
            f=lambda r: (
                f'=IF({c("rl","lineid",r)}="","",IF({c("rl","itype",r)}<>"Component Recipe","",'
                f'{lk(rg("rcost","ingpu"), rg("rcost","id"), c("rl","iid",r))}))')),
        Col("ccost", "Component line cost", "CALC", 13, "CAD / batch", "Component lines", fmt="#,##0.0000",
            f=lambda r: (
                f'=IF({c("rl","lineid",r)}="","",IF({c("rl","app",r)}<>1,"",IF({c("rl","itype",r)}<>"Component Recipe","",'
                f'IF(AND(ISNUMBER({c("rl","qbase",r)}),ISNUMBER({c("rl","ccu",r)})),{c("rl","qbase",r)}*{c("rl","ccu",r)},"INVALID"))))')),
        Col("total", "Line total", "CALC", 12, "CAD / batch", "Results", fmt="#,##0.0000",
            f=lambda r: (
                f'=IF({c("rl","lineid",r)}="","",IF({c("rl","app",r)}<>1,"",IF(ISNUMBER({c("rl","icost",r)}),{c("rl","icost",r)},'
                f'IF(ISNUMBER({c("rl","ccost",r)}),{c("rl","ccost",r)},"INVALID"))))')),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",IF({c("rl","app",r)}<>1,"INACTIVE",IF(ISNUMBER({c("rl","total",r)}),"OK","INVALID")))'),
    ], 20)
    TB["rcost"] = Tbl("rcost", "Recipe Cost", "tblRecipeCostSummary", "Table B - Recipe cost summary (one row per recipe; one component nesting level, as in V2 initial scope)", [
        Col("name", "Recipe name", "LINK", 28, "text", "Identification",
            f=lambda r: f'=IF({src("rcost","rr","id",r)}="","",{src("rcost","rr","name",r)})'),
        Col("id", "Recipe ID", "LINK", 11, "ID", "Identification",
            f=lambda r: f'=IF({src("rcost","rr","id",r)}="","",{src("rcost","rr","id",r)})'),
        Col("type", "Recipe type", "LINK", 16, "enum", "Identification",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",{src("rcost","rr","type",r)})'),
        Col("bqty", "Batch output quantity", "LINK", 12, "output units / batch", "Batch output", fmt="#,##0.####",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",{src("rcost","rr","bqty",r)})'),
        Col("bunit", "Output unit", "LINK", 10, "unit", "Batch output",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",{src("rcost","rr","bunit",r)})'),
        Col("nl", "Applicable lines", "CALC", 10, "count", "Line checks",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",COUNTIFS({rg("rl","pid")},{c("rcost","id",r)},{rg("rl","app")},1))'),
        Col("ninv_i", "Invalid ingredient lines", "CALC", 11, "count", "Line checks",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",COUNTIFS({rg("rl","pid")},{c("rcost","id",r)},{rg("rl","icost")},"INVALID"))'),
        Col("ninv", "Invalid lines (all)", "CALC", 10, "count", "Line checks",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",COUNTIFS({rg("rl","pid")},{c("rcost","id",r)},{rg("rl","val")},"INVALID"))'),
        Col("ncomp", "Component lines", "CALC", 10, "count", "Line checks",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",COUNTIFS({rg("rl","pid")},{c("rcost","id",r)},{rg("rl","itype")},"Component Recipe",{rg("rl","app")},1))'),
        Col("ing", "Ingredient cost per batch", "CALC", 13, "CAD / batch", "Batch cost", fmt="#,##0.0000",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",SUMIFS({rg("rl","icost")},{rg("rl","pid")},{c("rcost","id",r)},{rg("rl","app")},1))'),
        Col("comp", "Component cost per batch", "CALC", 13, "CAD / batch", "Batch cost", fmt="#,##0.0000",
            f=lambda r: f'=IF({c("rcost","id",r)}="","",SUMIFS({rg("rl","ccost")},{rg("rl","pid")},{c("rcost","id",r)},{rg("rl","app")},1))'),
        Col("ingpu", "Ingredient-only cost per output unit", "CALC", 15, "CAD / output unit", "Unit cost", fmt="0.000000",
            f=lambda r: (
                f'=IF({c("rcost","id",r)}="","",IF(OR({c("rcost","ninv_i",r)}>0,{c("rcost","nl",r)}=0,NOT(ISNUMBER({c("rcost","bqty",r)}))),"INVALID",'
                f'IF({c("rcost","bqty",r)}>0,{c("rcost","ing",r)}/{c("rcost","bqty",r)},"INVALID")))')),
        Col("batch", "Total cost per batch", "CALC", 13, "CAD / batch", "Unit cost", fmt="#,##0.0000",
            f=lambda r: (
                f'=IF({c("rcost","id",r)}="","",IF(OR({c("rcost","ninv",r)}>0,{c("rcost","nl",r)}=0),"INVALID",'
                f'{c("rcost","ing",r)}+{c("rcost","comp",r)}))')),
        Col("cpu", "Cost per output unit", "CALC", 14, "CAD / output unit", "Unit cost", fmt="0.000000",
            f=lambda r: (
                f'=IF({c("rcost","id",r)}="","",IF(AND(ISNUMBER({c("rcost","batch",r)}),ISNUMBER({c("rcost","bqty",r)})),'
                f'IF({c("rcost","bqty",r)}>0,{c("rcost","batch",r)}/{c("rcost","bqty",r)},"INVALID"),"INVALID"))')),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("rcost","id",r)}="","",IF({c("rcost","nl",r)}=0,"NO ACTIVE LINES",'
                f'IF(AND({c("rcost","type",r)}="Component",{c("rcost","ncomp",r)}>0),"NESTING > 1 LEVEL",'
                f'IF(ISNUMBER({c("rcost","cpu",r)}),"OK","INVALID"))))')),
    ], 8)

    # ---------- Product and SKU Master
    sh = "Product and SKU Master"
    TB["prd"] = Tbl("prd", sh, "tblPhysicalProducts", "Table A - Physical products (one row per product)", [
        Col("name", "Physical product name", "INPUT", 26, "text", "Identification"),
        Col("id", "Physical product ID", "INPUT", 12, "ID (assigned)", "Identification"),
        Col("recipe", "Finished recipe", "INPUT", 34, "select from register", "Recipe link", dv=dvlist("@{rr.label}")),
        Col("rid", "Recipe ID", "LINK", 11, "ID", "Recipe link",
            f=lambda r: f'=IF({c("prd","recipe",r)}="","",{lk(rg("rr","id"), rg("rr","label"), c("prd","recipe",r))})'),
        Col("punit", "Physical unit", "LINK", 10, "unit", "Recipe link",
            f=lambda r: f'=IF({c("prd","recipe",r)}="","",{lk(rg("rr","bunit"), rg("rr","label"), c("prd","recipe",r))})'),
        Col("method", "Production method", "INPUT", 14, "enum", "Production policy", dv=dvlist(LR("Production method"))),
        Col("policy", "Inventory policy", "INPUT", 17, "enum", "Production policy", dv=dvlist(LR("Inventory policy"))),
        Col("yield", "Standard production yield", "INPUT", 12, "% good of gross", "Production policy", fmt="0%", assume=True, dv=DV_YIELD),
        Col("status", "Active status", "INPUT", 10, "enum", "Control", dv=dvlist(LR("Status"))),
        Col("label", "Pick-list label", "CALC", 34, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("prd","name",r)}="",{c("prd","id",r)}=""),"",{c("prd","name",r)}&" ["&{c("prd","id",r)}&"]")'),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("prd","id",r)}="","",IF(COUNTIF({rg("prd","id")},{c("prd","id",r)})>1,"DUPLICATE ID",'
                f'IF({c("prd","rid",r)}="NOT FOUND","RECIPE NOT FOUND",IF({lk(rg("rr","type"), rg("rr","id"), c("prd","rid",r))}<>"Finished Product","RECIPE NOT FINISHED",'
                f'IF(OR(NOT(ISNUMBER({c("prd","yield",r)})),{c("prd","yield",r)}<=0,{c("prd","yield",r)}>1),"INVALID YIELD","OK")))))')),
    ], 6, [dict(name=n, id=i, recipe=RCP_LABEL[rid], method="Batch", policy="Same-day dispose", yield_=y, status="Active")
           for n, i, rid, y in PRODUCTS])
    for rw in TB["prd"].rows:
        rw["yield"] = rw.pop("yield_")

    TB["sku"] = Tbl("sku", sh, "tblSellingSKUs", "Table B - Selling SKUs (what the customer buys; one row per SKU)", [
        Col("name", "Selling SKU name", "INPUT", 44, "text", "Identification"),
        Col("id", "Selling SKU ID", "INPUT", 12, "ID (assigned)", "Identification"),
        Col("type", "SKU type", "INPUT", 10, "enum", "Selling unit", dv=dvlist(LR("SKU type"))),
        Col("sunit", "Selling unit", "INPUT", 10, "unit", "Selling unit", dv=dvlist(LR("Selling unit"))),
        Col("nphys", "Physical units per selling unit", "CALC", 13, "physical units", "Composition check",
            f=lambda r: f'=IF({c("sku","id",r)}="","",SUMIFS({rg("skc","qty")},{rg("skc","skuid")},{c("sku","id",r)},{rg("skc","status")},"Active"))'),
        Col("status", "Active status", "INPUT", 10, "enum", "Control", dv=dvlist(LR("Status"))),
        Col("label", "Pick-list label", "CALC", 50, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("sku","name",r)}="",{c("sku","id",r)}=""),"",{c("sku","name",r)}&" ["&{c("sku","id",r)}&"]")'),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("sku","id",r)}="","",IF(COUNTIF({rg("sku","id")},{c("sku","id",r)})>1,"DUPLICATE ID",'
                f'IF({c("sku","nphys",r)}<=0,"NO COMPOSITION","OK")))')),
    ], 6, [dict(name=n, id=i, type=t, sunit=u, status="Active") for n, i, t, u in SKUS])

    TB["skc"] = Tbl("skc", sh, "tblSKUComposition", "Table C - SKU composition (physical products inside each selling SKU; no hardcoded box multiplier)", [
        Col("cid", "Composition ID", "INPUT", 13, "ID (assigned)", "Line"),
        Col("sku", "Selling SKU", "INPUT", 46, "select", "Parent SKU", dv=dvlist("@{sku.label}")),
        Col("skuid", "Selling SKU ID", "LINK", 12, "ID", "Parent SKU",
            f=lambda r: f'=IF({c("skc","sku",r)}="","",{lk(rg("sku","id"), rg("sku","label"), c("skc","sku",r))})'),
        Col("prd", "Physical product", "INPUT", 32, "select", "Contents", dv=dvlist("@{prd.label}")),
        Col("prdid", "Physical product ID", "LINK", 12, "ID", "Contents",
            f=lambda r: f'=IF({c("skc","prd",r)}="","",{lk(rg("prd","id"), rg("prd","label"), c("skc","prd",r))})'),
        Col("qty", "Physical quantity per selling unit", "INPUT", 14, "physical units / selling unit", "Contents", fmt="#,##0.####", dv=DV_POS),
        Col("punit", "Physical unit", "LINK", 10, "unit", "Contents",
            f=lambda r: f'=IF({c("skc","prd",r)}="","",{lk(rg("prd","punit"), rg("prd","label"), c("skc","prd",r))})'),
        Col("status", "Active status", "INPUT", 10, "enum", "Control", dv=dvlist(LR("Status"))),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("skc","cid",r)}="","",IF(COUNTIF({rg("skc","cid")},{c("skc","cid",r)})>1,"DUPLICATE ID",'
                f'IF(OR({c("skc","skuid",r)}="NOT FOUND",{c("skc","prdid",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR({c("skc","skuid",r)}="",{c("skc","prdid",r)}=""),"SELECT SKU AND PRODUCT","OK"))))')),
    ], 10, [dict(cid=a, sku=SKU_LABEL[b], prd=PRD_LABEL[p], qty=q, status="Active") for a, b, p, q in SKUC])

    TB["pkg"] = Tbl("pkg", sh, "tblPackagingComposition", "Table D - Packaging composition (production-stage on physical product; sale-stage on selling SKU)", [
        Col("pid", "Packaging composition ID", "INPUT", 13, "ID (assigned)", "Line"),
        Col("atype", "Applies to type", "INPUT", 16, "enum", "Applies to", dv=dvlist(LR("Applies-to type"))),
        Col("applies", "Applies to", "INPUT", 46, "select", "Applies to", dv=dvlist("=Lists!$AC$5:$AC$16")),
        Col("aid", "Applies-to ID", "LINK", 12, "ID", "Applies to",
            f=lambda r: f'=IF({c("pkg","applies",r)}="","",{lk("Lists!$AD$5:$AD$16","Lists!$AC$5:$AC$16",c("pkg","applies",r))})'),
        Col("mat", "Packaging material", "INPUT", 36, "select", "Material", dv=dvlist("@{mat.label}")),
        Col("matid", "Material ID", "LINK", 12, "ID", "Material",
            f=lambda r: f'=IF({c("pkg","mat",r)}="","",{lk(rg("mat","id"), rg("mat","label"), c("pkg","mat",r))})'),
        Col("qty", "Quantity per applicable unit", "INPUT", 12, "in unit chosen", "Quantity", fmt="#,##0.####", dv=DV_POS),
        Col("unit", "Quantity unit", "INPUT", 9, "unit", "Quantity", dv=dvlist("=Lists!$A$5:$A$10")),
        Col("stage", "Application stage", "INPUT", 12, "enum", "Policy", dv=dvlist(LR("Packaging stage"))),
        Col("driver", "Consumption driver", "INPUT", 22, "enum", "Policy", dv=dvlist(LR("Consumption driver"))),
        Col("status", "Active status", "INPUT", 10, "enum", "Control", dv=dvlist(LR("Status"))),
        Col("val", "Validation", "CALC", 26, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("pkg","pid",r)}="","",IF(COUNTIF({rg("pkg","pid")},{c("pkg","pid",r)})>1,"DUPLICATE ID",'
                f'IF(OR({c("pkg","aid",r)}="NOT FOUND",{c("pkg","matid",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(AND({c("pkg","stage",r)}="Production",{c("pkg","atype",r)}<>"Physical Product"),AND({c("pkg","stage",r)}="Sale",{c("pkg","atype",r)}<>"Selling SKU")),"STAGE / APPLIES-TO MISMATCH",'
                f'IF({lk(rg("mat","type"), rg("mat","id"), c("pkg","matid",r))}<>"Packaging","NOT A PACKAGING MATERIAL","OK")))))')),
    ], 8, [dict(pid=a, atype=t, applies=ap, mat=m, qty=q, unit=u, stage=st, driver=dr, status="Active")
           for a, t, ap, m, q, u, st, dr in PKG])

    # ---------- Trading and Events Master
    sh = "Trading and Events Master"
    TB["chn"] = Tbl("chn", sh, "tblChannels", "Table B - Sales channels", [
        Col("name", "Channel name", "INPUT", 30, "text", "Identification"),
        Col("id", "Channel ID", "INPUT", 14, "ID", "Identification"),
        Col("status", "Active status", "INPUT", 12, "enum", "Control", dv=dvlist(LR("Status"))),
        Col("label", "Pick-list label", "CALC", 40, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("chn","name",r)}="",{c("chn","id",r)}=""),"",{c("chn","name",r)}&" ["&{c("chn","id",r)}&"]")'),
    ], 5, [dict(name=n, id=i, status="Active") for n, i in CHANNELS])
    TB["act"] = Tbl("act", sh, "tblActivities", "Table C - Events and activities", [
        Col("name", "Event or activity name", "INPUT", 32, "text", "Identification"),
        Col("id", "Activity ID", "INPUT", 12, "ID", "Identification"),
        Col("type", "Activity type", "INPUT", 14, "enum", "Details", dv=dvlist(LR("Activity type"))),
        Col("start", "Start date", "INPUT", 12, "date", "Dates", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("end", "End date", "INPUT", 12, "date", "Dates", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("status", "Active status", "INPUT", 12, "enum", "Control", dv=dvlist(LR("Status"))),
        Col("label", "Pick-list label", "CALC", 44, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("act","name",r)}="",{c("act","id",r)}=""),"",{c("act","name",r)}&" ["&{c("act","id",r)}&"]")'),
    ], 5, [dict(name=n, id=i, type=t, start=s, end=e, status="Active") for n, i, t, s, e in ACTS])
    TB["pool"] = Tbl("pool", sh, "tblSupplyPools", "Table D - Supply pools (physical inventory available for a day / event, or a labelled monthly approximation)", [
        Col("name", "Supply pool name", "INPUT", 54, "text", "Identification"),
        Col("id", "Supply pool ID", "INPUT", 12, "ID", "Identification"),
        Col("act", "Event or activity", "INPUT", 44, "select", "Linked event", dv=dvlist("@{act.label}")),
        Col("actid", "Activity ID", "LINK", 12, "ID", "Linked event",
            f=lambda r: f'=IF({c("pool","act",r)}="","",{lk(rg("act","id"), rg("act","label"), c("pool","act",r))})'),
        Col("gran", "Period granularity", "INPUT", 20, "enum", "Period", dv=dvlist(LR("Pool granularity"))),
        Col("date", "Pool date or month", "INPUT", 12, "date", "Period", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("label", "Pick-list label", "CALC", 62, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("pool","name",r)}="",{c("pool","id",r)}=""),"",{c("pool","name",r)}&" ["&{c("pool","id",r)}&"]")'),
    ], 8, [dict(name=n, id=i, act=ACT_LABEL[a], gran=g, date=d) for n, i, a, g, d in POOLS])

    # ---------- Cost Drivers
    sh = "Cost Drivers"
    TB["lab"] = Tbl("lab", sh, "tblLabourRoles", "Table A - Labour roles (illustrative ASSUMPTION; V2 derives payroll from 05_Labour + 11_Shift Plan)", [
        Col("name", "Labour role name", "INPUT", 28, "text", "Identification"),
        Col("id", "Labour role ID", "INPUT", 12, "ID", "Identification"),
        Col("wage", "Loaded hourly wage", "INPUT", 14, "CAD / paid hour", "Rate", fmt="#,##0.00", assume=True, dv=DV_POS),
        Col("label", "Pick-list label", "CALC", 32, "name [ID]", "Derived label",
            f=lambda r: f'=IF(OR({c("lab","name",r)}="",{c("lab","id",r)}=""),"",{c("lab","name",r)}&" ["&{c("lab","id",r)}&"]")'),
    ], 3, [dict(name="Production baker", id="LAB-001", wage=24.0)])
    TB["mpool"] = Tbl("mpool", sh, "tblMonthlyPools", "Table B - Monthly production pools (illustrative ASSUMPTION; stands in for Shift Plan hours + OH register)", [
        Col("month", "Forecast month", "INPUT", 12, "month", "Period", fmt="mmm yyyy", dv=dvlist("=Lists!$AF$5:$AF$16")),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Period", dv=dvlist(LR("Scenario"))),
        Col("key", "Month-scenario key", "CALC", 18, "text key", "Period",
            f=lambda r: f'=IF({c("mpool","month",r)}="","",{c("mpool","scen",r)}&"|"&YEAR({c("mpool","month",r)})&"-"&TEXT(MONTH({c("mpool","month",r)}),"00"))'),
        Col("role", "Labour role", "INPUT", 28, "select", "Labour", dv=dvlist("@{lab.label}")),
        Col("wage", "Loaded hourly wage", "LINK", 12, "CAD / paid hour", "Labour", fmt="#,##0.00",
            f=lambda r: f'=IF({c("mpool","role",r)}="","",{lk(rg("lab","wage"), rg("lab","label"), c("mpool","role",r))})'),
        Col("hours", "Planned paid production hours", "INPUT", 14, "hours / month", "Labour", fmt="#,##0.00", assume=True, dv=DV_QTY),
        Col("foh", "Fixed manufacturing overhead pool", "INPUT", 14, "CAD / month", "Overhead and capacity", fmt="#,##0.00", assume=True, dv=DV_QTY),
        Col("cap", "Normal capacity", "INPUT", 14, "gross units / month", "Overhead and capacity", fmt="#,##0", assume=True, dv=DV_POS),
    ], 3, [dict(month=JAN, scen="Base", role=LAB_LABEL, hours=5, foh=300, cap=200),
           dict(month=FEB, scen="Base", role=LAB_LABEL, hours=2, foh=300, cap=200)])
    TB["drv"] = Tbl("drv", sh, "tblProductDrivers", "Table C - Standard drivers per physical product (illustrative ASSUMPTION)", [
        Col("prd", "Physical product", "INPUT", 34, "select", "Identification", dv=dvlist("@{prd.label}")),
        Col("pid", "Physical product ID", "LINK", 12, "ID", "Identification",
            f=lambda r: f'=IF({c("drv","prd",r)}="","",{lk(rg("prd","id"), rg("prd","label"), c("drv","prd",r))})'),
        Col("hrs", "Standard labour hours per gross unit", "INPUT", 14, "paid hours / gross unit", "Standard drivers", fmt="0.0000", assume=True, dv=DV_QTY),
        Col("voh", "Standard variable overhead per gross unit", "INPUT", 14, "CAD / gross unit", "Standard drivers", fmt="0.0000", assume=True, dv=DV_QTY),
    ], 6, [dict(prd=PRD_LABEL["PRD-001"], hrs=0.03, voh=0.05), dict(prd=PRD_LABEL["PRD-002"], hrs=0.03, voh=0.05),
           dict(prd=PRD_LABEL["PRD-003"], hrs=0.02, voh=0.02)])

    # ---------- Production Plan
    sh = "Production Plan"
    TB["pp"] = Tbl("pp", sh, "tblProductionPlan", "Production Plan (minimal supporting plan for the COGS demo; gross production by event and product)", [
        Col("month", "Forecast month", "INPUT", 12, "month", "When and what", fmt="mmm yyyy", dv=dvlist("=Lists!$AF$5:$AF$16")),
        Col("act", "Event or activity", "INPUT", 40, "select", "When and what", dv=dvlist("@{act.label}")),
        Col("poolsel", "Supply pool (only if the event has several)", "INPUT", 44, "select", "When and what", dv=dvlist("@{pool.label}")),
        Col("prd", "Physical product", "INPUT", 32, "select", "When and what", dv=dvlist("@{prd.label}")),
        Col("gross", "Planned gross production", "INPUT", 13, "physical units (gross)", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("abn", "Abnormal loss", "INPUT", 12, "gross units beyond normal defects", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Scenario and control", dv=dvlist(LR("Scenario"))),
        Col("status", "Active status", "INPUT", 10, "enum", "Scenario and control", dv=dvlist(LR("Status"))),
        Col("ppid", "Production plan ID", "INPUT", 12, "ID (assigned)", "Technical IDs and retrievals"),
        Col("mkey", "Month key", "CALC", 11, "first of month", "Technical IDs and retrievals", fmt="yyyy-mm",
            f=lambda r: f'=IF({c("pp","month",r)}="","",DATE(YEAR({c("pp","month",r)}),MONTH({c("pp","month",r)}),1))'),
        Col("actid", "Activity ID", "LINK", 11, "ID", "Technical IDs and retrievals",
            f=lambda r: f'=IF({c("pp","act",r)}="","",{lk(rg("act","id"), rg("act","label"), c("pp","act",r))})'),
        Col("pcand", "Pools for this event", "CALC", 10, "count", "Technical IDs and retrievals",
            f=lambda r: f'=IF({c("pp","actid",r)}="","",COUNTIF({rg("pool","actid")},{c("pp","actid",r)}))'),
        Col("pauto", "Pool if only one", "CALC", 11, "ID", "Technical IDs and retrievals",
            f=lambda r: f'=IF({c("pp","pcand",r)}=1,INDEX({rg("pool","id")},MATCH({c("pp","actid",r)},{rg("pool","actid")},0)),"")'),
        Col("psel", "Selected pool ID", "LINK", 11, "ID", "Technical IDs and retrievals",
            f=lambda r: f'=IF({c("pp","poolsel",r)}="","",{lk(rg("pool","id"), rg("pool","label"), c("pp","poolsel",r))})'),
        Col("poolid", "Supply pool ID used", "CALC", 14, "ID", "Technical IDs and retrievals",
            f=lambda r: (
                f'=IF({c("pp","actid",r)}="","",IF({c("pp","pcand",r)}=0,"NO POOL FOR EVENT",IF({c("pp","pcand",r)}=1,{c("pp","pauto",r)},'
                f'IF({c("pp","psel",r)}="","SELECT POOL",IF({lk(rg("pool","actid"), rg("pool","id"), c("pp","psel",r))}={c("pp","actid",r)},{c("pp","psel",r)},"POOL NOT IN EVENT")))))')),
        Col("prdid", "Physical product ID", "LINK", 12, "ID", "Technical IDs and retrievals",
            f=lambda r: f'=IF({c("pp","prd",r)}="","",{lk(rg("prd","id"), rg("prd","label"), c("pp","prd",r))})'),
        Col("opkey", "Operational key (derived)", "CALC", 32, "scenario|month|pool|product", "Technical IDs and retrievals",
            f=lambda r: (
                f'=IF(OR({c("pp","mkey",r)}="",{c("pp","poolid",r)}="",{c("pp","prdid",r)}=""),"",'
                f'{c("pp","scen",r)}&"|"&YEAR({c("pp","mkey",r)})&"-"&TEXT(MONTH({c("pp","mkey",r)}),"00")&"|"&{c("pp","poolid",r)}&"|"&{c("pp","prdid",r)})')),
        Col("val", "Validation", "CALC", 22, "status", "Technical IDs and retrievals", cf="val",
            f=lambda r: (
                f'=IF({c("pp","ppid",r)}="","",IF(COUNTIF({rg("pp","ppid")},{c("pp","ppid",r)})>1,"DUPLICATE ID",'
                f'IF(OR({c("pp","actid",r)}="",{c("pp","prdid",r)}="",{c("pp","mkey",r)}=""),"SELECT MONTH / EVENT / PRODUCT",'
                f'IF(OR({c("pp","actid",r)}="NOT FOUND",{c("pp","prdid",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(NOT(ISNUMBER({c("pp","gross",r)})),NOT(ISNUMBER({c("pp","abn",r)})),{c("pp","abn",r)}>{c("pp","gross",r)}),"INVALID QUANTITIES",'
                f'IF(OR({c("pp","poolid",r)}="SELECT POOL",{c("pp","poolid",r)}="POOL NOT IN EVENT",{c("pp","poolid",r)}="NO POOL FOR EVENT"),{c("pp","poolid",r)},"OK"))))))')),
    ], 10, [
        dict(month=JAN, act=ACT_LABEL["ACT-001"], prd=PRD_LABEL["PRD-001"], gross=62, abn=2, scen="Base", status="Active", ppid="PP-001"),
        dict(month=JAN, act=ACT_LABEL["ACT-001"], prd=PRD_LABEL["PRD-002"], gross=40, abn=0, scen="Base", status="Active", ppid="PP-002"),
        dict(month=JAN, act=ACT_LABEL["ACT-001"], prd=PRD_LABEL["PRD-003"], gross=32, abn=0, scen="Base", status="Active", ppid="PP-003"),
        dict(month=FEB, act=ACT_LABEL["ACT-002"], poolsel=POOL_LABEL["POOL-002"], prd=PRD_LABEL["PRD-001"], gross=30, abn=0, scen="Base", status="Active", ppid="PP-004"),
    ])

    # ---------- Sales Plan
    sh = "Sales Plan"
    TB["sp"] = Tbl("sp", sh, "tblSalesPlan", "Sales Plan (human-readable first; stable IDs retrieved to the right)", [
        Col("month", "Forecast month", "INPUT", 12, "month", "When and what", fmt="mmm yyyy", dv=dvlist("=Lists!$AF$5:$AF$16")),
        Col("act", "Event or activity", "INPUT", 40, "select", "When and what", dv=dvlist("@{act.label}")),
        Col("chn", "Sales channel", "INPUT", 30, "select", "When and what", dv=dvlist("@{chn.label}")),
        Col("sku", "Selling SKU", "INPUT", 50, "select", "When and what", dv=dvlist("@{sku.label}")),
        Col("req", "Requested selling quantity", "INPUT", 12, "selling units (customer demand)", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("appr", "Approved forecast selling quantity", "INPUT", 13, "selling units (management plan)", "Quantities", fmt="#,##0",
            dv=dict(type="custom", formula1=lambda T: f"AND(ISNUMBER({T.letter['appr']}{T.r0}),{T.letter['appr']}{T.r0}>=0,{T.letter['appr']}{T.r0}<={T.letter['req']}{T.r0})", title="Approved quantity",
                    msg="Approved quantity must be a number between 0 and the requested quantity.")),
        Col("unit", "Selling unit", "LINK", 9, "unit", "Quantities",
            f=lambda r: f'=IF({c("sp","sku",r)}="","",{lk(rg("sku","sunit"), rg("sku","label"), c("sp","sku",r))})'),
        Col("poolsel", "Supply pool (only if the event has several)", "INPUT", 44, "select", "Supply pool", dv=dvlist("@{pool.label}")),
        Col("poolname", "Supply pool used", "CALC", 44, "readable", "Supply pool",
            f=lambda r: (
                f'=IF({c("sp","poolid",r)}="","",IF(LEFT({c("sp","poolid",r)},5)="POOL-",{lk(rg("pool","label"), rg("pool","id"), c("sp","poolid",r))},{c("sp","poolid",r)}))')),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Scenario and control", dv=dvlist(LR("Scenario"))),
        Col("status", "Active status", "INPUT", 10, "enum", "Scenario and control", dv=dvlist(LR("Status"))),
        Col("spid", "Sales plan ID", "INPUT", 11, "ID (assigned)", "Technical IDs (retrieved / derived)"),
        Col("mkey", "Month key", "CALC", 10, "first of month", "Technical IDs (retrieved / derived)", fmt="yyyy-mm",
            f=lambda r: f'=IF({c("sp","month",r)}="","",DATE(YEAR({c("sp","month",r)}),MONTH({c("sp","month",r)}),1))'),
        Col("actid", "Activity ID", "LINK", 11, "ID", "Technical IDs (retrieved / derived)",
            f=lambda r: f'=IF({c("sp","act",r)}="","",{lk(rg("act","id"), rg("act","label"), c("sp","act",r))})'),
        Col("chid", "Channel ID", "LINK", 13, "ID", "Technical IDs (retrieved / derived)",
            f=lambda r: f'=IF({c("sp","chn",r)}="","",{lk(rg("chn","id"), rg("chn","label"), c("sp","chn",r))})'),
        Col("skuid", "Selling SKU ID", "LINK", 11, "ID", "Technical IDs (retrieved / derived)",
            f=lambda r: f'=IF({c("sp","sku",r)}="","",{lk(rg("sku","id"), rg("sku","label"), c("sp","sku",r))})'),
        Col("pcand", "Pools for this event", "CALC", 10, "count", "Technical IDs (retrieved / derived)",
            f=lambda r: f'=IF({c("sp","actid",r)}="","",COUNTIF({rg("pool","actid")},{c("sp","actid",r)}))'),
        Col("pauto", "Pool if only one", "CALC", 11, "ID", "Technical IDs (retrieved / derived)",
            f=lambda r: f'=IF({c("sp","pcand",r)}=1,INDEX({rg("pool","id")},MATCH({c("sp","actid",r)},{rg("pool","actid")},0)),"")'),
        Col("psel", "Selected pool ID", "LINK", 11, "ID", "Technical IDs (retrieved / derived)",
            f=lambda r: f'=IF({c("sp","poolsel",r)}="","",{lk(rg("pool","id"), rg("pool","label"), c("sp","poolsel",r))})'),
        Col("poolid", "Supply pool ID used", "CALC", 14, "ID", "Technical IDs (retrieved / derived)",
            f=lambda r: (
                f'=IF({c("sp","actid",r)}="","",IF({c("sp","pcand",r)}=0,"NO POOL FOR EVENT",IF({c("sp","pcand",r)}=1,{c("sp","pauto",r)},'
                f'IF({c("sp","psel",r)}="","SELECT POOL",IF({lk(rg("pool","actid"), rg("pool","id"), c("sp","psel",r))}={c("sp","actid",r)},{c("sp","psel",r)},"POOL NOT IN EVENT")))))')),
        Col("val", "Validation", "CALC", 24, "status", "Technical IDs (retrieved / derived)", cf="val",
            f=lambda r: (
                f'=IF({c("sp","spid",r)}="","",IF(COUNTIF({rg("sp","spid")},{c("sp","spid",r)})>1,"DUPLICATE ID",'
                f'IF(OR({c("sp","mkey",r)}="",{c("sp","actid",r)}="",{c("sp","chid",r)}="",{c("sp","skuid",r)}=""),"SELECT MONTH / EVENT / CHANNEL / SKU",'
                f'IF(OR({c("sp","actid",r)}="NOT FOUND",{c("sp","chid",r)}="NOT FOUND",{c("sp","skuid",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(NOT(ISNUMBER({c("sp","req",r)})),NOT(ISNUMBER({c("sp","appr",r)})),{c("sp","req",r)}<0,{c("sp","appr",r)}<0),"INVALID QUANTITY",'
                f'IF({c("sp","appr",r)}>{c("sp","req",r)},"APPROVED > REQUESTED",'
                f'IF(OR({c("sp","poolid",r)}="SELECT POOL",{c("sp","poolid",r)}="POOL NOT IN EVENT",{c("sp","poolid",r)}="NO POOL FOR EVENT"),{c("sp","poolid",r)},"OK")))))))')),
    ], 15, [
        dict(month=JAN, act=ACT_LABEL["ACT-001"], chn=CH_LABEL["CH-RETAIL"], sku=SKU_LABEL["SKU-001"], req=30, appr=30, scen="Base", status="Active", spid="SP-001"),
        dict(month=JAN, act=ACT_LABEL["ACT-001"], chn=CH_LABEL["CH-RETAIL"], sku=SKU_LABEL["SKU-002"], req=20, appr=18, scen="Base", status="Active", spid="SP-002"),
        dict(month=JAN, act=ACT_LABEL["ACT-003"], chn=CH_LABEL["CH-WHOLESALE"], sku=SKU_LABEL["SKU-003"], req=8, appr=8, scen="Base", status="Active", spid="SP-003"),
        dict(month=JAN, act=ACT_LABEL["ACT-001"], chn=CH_LABEL["CH-RETAIL"], sku=SKU_LABEL["SKU-004"], req=30, appr=30, scen="Base", status="Active", spid="SP-004"),
        dict(month=FEB, act=ACT_LABEL["ACT-002"], chn=CH_LABEL["CH-RETAIL"], sku=SKU_LABEL["SKU-001"], req=25, appr=25, poolsel=POOL_LABEL["POOL-002"], scen="Base", status="Active", spid="SP-005"),
    ])

    # ---------- Unit Production Cost
    sh = "Unit Production Cost"
    pack_stage_sum = lambda pid_cell, stage: (
        f'IF(COUNTIFS({rg("ud","aid")},{pid_cell},{rg("ud","stage")},"{stage}",{rg("ud","status")},"Active")=0,0,'
        f'IF(COUNTIFS({rg("ud","aid")},{pid_cell},{rg("ud","stage")},"{stage}",{rg("ud","ext")},"INVALID")>0,"INVALID",'
        f'SUMIFS({rg("ud","ext")},{rg("ud","aid")},{pid_cell},{rg("ud","stage")},"{stage}",{rg("ud","status")},"Active")))')
    TB["ua"] = Tbl("ua", sh, "tblStandardUPC", "Table A - Standard gross manufacturing UPC (one row per physical product; per gross unit)", [
        Col("name", "Product name", "LINK", 26, "text", "Identification",
            f=lambda r: f'=IF({src("ua","prd","id",r)}="","",{src("ua","prd","name",r)})'),
        Col("id", "Product ID", "LINK", 11, "ID", "Identification",
            f=lambda r: f'=IF({src("ua","prd","id",r)}="","",{src("ua","prd","id",r)})'),
        Col("rid", "Recipe ID", "LINK", 11, "ID", "Retrieved drivers",
            f=lambda r: f'=IF({c("ua","id",r)}="","",{src("ua","prd","rid",r)})'),
        Col("hrs", "Standard labour hours", "LINK", 12, "paid hours / gross unit", "Retrieved drivers", fmt="0.0000",
            f=lambda r: f'=IF({c("ua","id",r)}="","",{lk(rg("drv","hrs"), rg("drv","pid"), c("ua","id",r))})'),
        Col("dm", "Direct materials", "LINK", 12, "CAD / gross unit", "Direct manufacturing costs", fmt="0.0000",
            f=lambda r: f'=IF({c("ua","id",r)}="","",{lk(rg("rcost","cpu"), rg("rcost","id"), c("ua","rid",r))})'),
        Col("dl", "Direct labour", "CALC", 12, "CAD / gross unit", "Direct manufacturing costs", fmt="0.0000",
            f=lambda r: f'=IF({c("ua","id",r)}="","",IF(AND(ISNUMBER({c("ua","hrs",r)}),ISNUMBER($C$10)),{c("ua","hrs",r)}*$C$10,"INVALID"))'),
        Col("voh", "Variable", "LINK", 11, "CAD / gross unit", "Allocated overhead", fmt="0.0000",
            f=lambda r: f'=IF({c("ua","id",r)}="","",{lk(rg("drv","voh"), rg("drv","pid"), c("ua","id",r))})'),
        Col("foh", "Fixed", "CALC", 11, "CAD / gross unit", "Allocated overhead", fmt="0.0000",
            f=lambda r: f'=IF({c("ua","id",r)}="","",IF(AND(ISNUMBER($C$12),ISNUMBER($C$13)),IF($C$13>0,$C$12/$C$13,"INVALID"),"INVALID"))'),
        Col("upc", "Gross manufacturing unit cost (standard)", "CALC", 16, "CAD / gross unit", "Results", fmt="0.0000",
            f=lambda r: (
                f'=IF({c("ua","id",r)}="","",IF(AND(ISNUMBER({c("ua","dm",r)}),ISNUMBER({c("ua","dl",r)}),ISNUMBER({c("ua","voh",r)}),ISNUMBER({c("ua","foh",r)})),'
                f'{c("ua","dm",r)}+{c("ua","dl",r)}+{c("ua","voh",r)}+{c("ua","foh",r)},"INVALID"))')),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ua","id",r)}="","",IF(ISNUMBER({c("ua","upc",r)}),"OK","INVALID"))'),
    ], 6)
    TB["ub"] = Tbl("ub", sh, "tblForecastUPC", "Table B - Forecast gross manufacturing UPC (reporting month; per gross unit)", [
        Col("name", "Product name", "LINK", 26, "text", "Identification",
            f=lambda r: f'=IF({src("ub","prd","id",r)}="","",{src("ub","prd","name",r)})'),
        Col("id", "Product ID", "LINK", 11, "ID", "Identification",
            f=lambda r: f'=IF({src("ub","prd","id",r)}="","",{src("ub","prd","id",r)})'),
        Col("rid", "Recipe ID", "LINK", 11, "ID", "Retrieved drivers",
            f=lambda r: f'=IF({c("ub","id",r)}="","",{src("ub","prd","rid",r)})'),
        Col("hrs", "Standard labour hours", "LINK", 12, "paid hours / gross unit", "Retrieved drivers", fmt="0.0000",
            f=lambda r: f'=IF({c("ub","id",r)}="","",{lk(rg("drv","hrs"), rg("drv","pid"), c("ub","id",r))})'),
        Col("gross", "Planned gross production", "CALC", 12, "gross units", "Retrieved drivers", fmt="#,##0",
            f=lambda r: (
                f'=IF({c("ub","id",r)}="","",SUMIFS({rg("pp","gross")},{rg("pp","prdid")},{c("ub","id",r)},{rg("pp","mkey")},$C$5,'
                f'{rg("pp","scen")},$C$6,{rg("pp","status")},"Active"))')),
        Col("hxg", "Labour hours x gross units", "CALC", 12, "paid hours", "Retrieved drivers", fmt="#,##0.00",
            f=lambda r: f'=IF({c("ub","id",r)}="","",IF(AND(ISNUMBER({c("ub","hrs",r)}),ISNUMBER({c("ub","gross",r)})),{c("ub","hrs",r)}*{c("ub","gross",r)},"INVALID"))'),
        Col("dm", "Direct materials", "LINK", 12, "CAD / gross unit", "Direct manufacturing costs", fmt="0.0000",
            f=lambda r: f'=IF({c("ub","id",r)}="","",{lk(rg("rcost","cpu"), rg("rcost","id"), c("ub","rid",r))})'),
        Col("dl", "Direct labour", "CALC", 12, "CAD / gross unit", "Direct manufacturing costs", fmt="0.0000",
            f=lambda r: f'=IF({c("ub","id",r)}="","",IF(AND(ISNUMBER({c("ub","hrs",r)}),ISNUMBER($C$11),ISNUMBER($C$15)),IF($C$15>0,$C$11*{c("ub","hrs",r)}/$C$15,"INVALID"),"INVALID"))'),
        Col("voh", "Variable", "LINK", 11, "CAD / gross unit", "Allocated overhead", fmt="0.0000",
            f=lambda r: f'=IF({c("ub","id",r)}="","",{lk(rg("drv","voh"), rg("drv","pid"), c("ub","id",r))})'),
        Col("foh", "Fixed", "CALC", 11, "CAD / gross unit", "Allocated overhead", fmt="0.0000",
            f=lambda r: f'=IF({c("ub","id",r)}="","",IF(AND(ISNUMBER($C$12),ISNUMBER($C$16)),IF($C$16>0,$C$12/$C$16,"INVALID"),"INVALID"))'),
        Col("upc", "Gross manufacturing unit cost (forecast)", "CALC", 16, "CAD / gross unit", "Results", fmt="0.0000",
            f=lambda r: (
                f'=IF({c("ub","id",r)}="","",IF(AND(ISNUMBER({c("ub","dm",r)}),ISNUMBER({c("ub","dl",r)}),ISNUMBER({c("ub","voh",r)}),ISNUMBER({c("ub","foh",r)})),'
                f'{c("ub","dm",r)}+{c("ub","dl",r)}+{c("ub","voh",r)}+{c("ub","foh",r)},"INVALID"))')),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ub","id",r)}="","",IF(ISNUMBER({c("ub","upc",r)}),"OK","INVALID"))'),
    ], 6)
    TB["uc"] = Tbl("uc", sh, "tblSellableUnitCost", "Table C - Sellable-unit cost (applicable yield + production-stage packaging; standard and forecast stay separate)", [
        Col("name", "Product name", "LINK", 26, "text", "Identification",
            f=lambda r: f'=IF({src("uc","prd","id",r)}="","",{src("uc","prd","name",r)})'),
        Col("id", "Product ID", "LINK", 11, "ID", "Identification",
            f=lambda r: f'=IF({src("uc","prd","id",r)}="","",{src("uc","prd","id",r)})'),
        Col("yield", "Applicable production yield", "LINK", 12, "% good of gross", "Applicable yield and packaging", fmt="0%",
            f=lambda r: f'=IF({c("uc","id",r)}="","",{src("uc","prd","yield",r)})'),
        Col("pack", "Production-stage packaging", "CALC", 13, "CAD / sellable unit", "Applicable yield and packaging", fmt="0.0000",
            f=lambda r: f'=IF({c("uc","id",r)}="","",{pack_stage_sum(c("uc","id",r),"Production")})'),
        Col("sgross", "Gross manufacturing unit cost (standard)", "CALC", 15, "CAD / gross unit", "Standard", fmt="0.0000",
            f=lambda r: f'=IF({c("uc","id",r)}="","",{lk(rg("ua","upc"), rg("ua","id"), c("uc","id",r))})'),
        Col("ssell", "Standard sellable UPC", "CALC", 14, "CAD / sellable unit", "Standard", fmt="0.0000",
            f=lambda r: (
                f'=IF({c("uc","id",r)}="","",IF(AND(ISNUMBER({c("uc","sgross",r)}),ISNUMBER({c("uc","pack",r)}),ISNUMBER({c("uc","yield",r)})),'
                f'IF({c("uc","yield",r)}>0,{c("uc","sgross",r)}/{c("uc","yield",r)}+{c("uc","pack",r)},"INVALID"),"INVALID"))')),
        Col("gross", "Planned gross production", "CALC", 12, "gross units", "Forecast (reporting month)", fmt="#,##0",
            f=lambda r: f'=IF({c("uc","id",r)}="","",{lk(rg("ub","gross"), rg("ub","id"), c("uc","id",r))})'),
        Col("abn", "Abnormal loss", "CALC", 11, "gross units", "Forecast (reporting month)", fmt="#,##0",
            f=lambda r: (
                f'=IF({c("uc","id",r)}="","",SUMIFS({rg("pp","abn")},{rg("pp","prdid")},{c("uc","id",r)},{rg("pp","mkey")},$C$5,'
                f'{rg("pp","scen")},$C$6,{rg("pp","status")},"Active"))')),
        Col("base", "Good gross base", "CALC", 11, "gross units", "Forecast (reporting month)", fmt="#,##0",
            f=lambda r: f'=IF({c("uc","id",r)}="","",IF(AND(ISNUMBER({c("uc","gross",r)}),ISNUMBER({c("uc","abn",r)})),{c("uc","gross",r)}-{c("uc","abn",r)},"INVALID"))'),
        Col("sellq", "Planned sellable quantity", "CALC", 12, "sellable units", "Forecast (reporting month)", fmt="#,##0",
            f=lambda r: (
                f'=IF({c("uc","id",r)}="","",IF(AND(ISNUMBER({c("uc","base",r)}),ISNUMBER({c("uc","yield",r)})),'
                f'ROUNDDOWN(ROUND({c("uc","base",r)}*{c("uc","yield",r)},6),0),"INVALID"))')),
        Col("fgross", "Gross manufacturing unit cost (forecast)", "CALC", 15, "CAD / gross unit", "Forecast (reporting month)", fmt="0.0000",
            f=lambda r: f'=IF({c("uc","id",r)}="","",{lk(rg("ub","upc"), rg("ub","id"), c("uc","id",r))})'),
        Col("alloc", "Cost allocated to sellable units", "CALC", 14, "CAD", "Forecast (reporting month)", fmt="#,##0.00",
            f=lambda r: f'=IF({c("uc","id",r)}="","",IF(AND(ISNUMBER({c("uc","base",r)}),ISNUMBER({c("uc","fgross",r)})),{c("uc","base",r)}*{c("uc","fgross",r)},"INVALID"))'),
        Col("fmfg", "Manufacturing cost per sellable unit", "CALC", 14, "CAD / sellable unit", "Forecast (reporting month)", fmt="0.0000",
            f=lambda r: f'=IF({c("uc","id",r)}="","",IF({c("uc","gross",r)}=0,"NO PRODUCTION",IF(AND(ISNUMBER({c("uc","alloc",r)}),ISNUMBER({c("uc","sellq",r)})),IF({c("uc","sellq",r)}>0,{c("uc","alloc",r)}/{c("uc","sellq",r)},"INVALID"),"INVALID")))'),
        Col("fsell", "Forecast sellable UPC", "CALC", 14, "CAD / sellable unit", "Forecast (reporting month)", fmt="0.0000",
            f=lambda r: f'=IF({c("uc","id",r)}="","",IF({c("uc","gross",r)}=0,"NO PRODUCTION",IF(AND(ISNUMBER({c("uc","fmfg",r)}),ISNUMBER({c("uc","pack",r)})),{c("uc","fmfg",r)}+{c("uc","pack",r)},"INVALID")))'),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("uc","id",r)}="","",IF(AND(ISNUMBER({c("uc","ssell",r)}),OR(ISNUMBER({c("uc","fsell",r)}),{c("uc","fsell",r)}="NO PRODUCTION")),"OK","INVALID"))'),
    ], 6)
    TB["ud"] = Tbl("ud", sh, "tblPackagingLineCost", "Table D - Packaging line costing (supporting; both stages; one row per packaging composition line)", [
        Col("pid", "Packaging composition ID", "LINK", 13, "ID", "Retrieved from packaging composition",
            f=lambda r: f'=IF({src("ud","pkg","pid",r)}="","",{src("ud","pkg","pid",r)})'),
        Col("aid", "Applies-to ID", "LINK", 11, "ID", "Retrieved from packaging composition",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{src("ud","pkg","aid",r)})'),
        Col("matid", "Material ID", "LINK", 11, "ID", "Retrieved from packaging composition",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{src("ud","pkg","matid",r)})'),
        Col("qty", "Quantity per applicable unit", "LINK", 12, "in unit chosen", "Retrieved from packaging composition", fmt="#,##0.####",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{src("ud","pkg","qty",r)})'),
        Col("unit", "Quantity unit", "LINK", 9, "unit", "Retrieved from packaging composition",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{src("ud","pkg","unit",r)})'),
        Col("stage", "Application stage", "LINK", 11, "enum", "Retrieved from packaging composition",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{src("ud","pkg","stage",r)})'),
        Col("status", "Active status", "LINK", 10, "enum", "Retrieved from packaging composition",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{src("ud","pkg","status",r)})'),
        Col("bu", "Material base unit", "LINK", 10, "unit", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{lk(rg("muc_b","bu"), rg("muc_b","id"), c("ud","matid",r))})'),
        Col("udim", "Dimension of chosen unit", "LINK", 12, "dimension", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{unitlk(c("ud","unit",r),"B")})'),
        Col("ufac", "Factor of chosen unit", "LINK", 10, "to dimension base", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{unitlk(c("ud","unit",r),"C")})'),
        Col("bdim", "Dimension of base unit", "LINK", 12, "dimension", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{unitlk(c("ud","bu",r),"B")})'),
        Col("bfac", "Factor of base unit", "LINK", 10, "to dimension base", "Unit conversion (retrieve then calculate)",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{unitlk(c("ud","bu",r),"C")})'),
        Col("conv", "Conversion factor", "CALC", 11, "chosen unit -> base", "Unit conversion (retrieve then calculate)", fmt="#,##0.####",
            f=lambda r: (
                f'=IF({c("ud","pid",r)}="","",IF(AND(ISNUMBER({c("ud","ufac",r)}),ISNUMBER({c("ud","bfac",r)})),'
                f'IF({c("ud","udim",r)}={c("ud","bdim",r)},{c("ud","ufac",r)}/{c("ud","bfac",r)},"INVALID"),"INVALID"))')),
        Col("qbase", "Quantity in base unit", "CALC", 11, "base units", "Unit conversion (retrieve then calculate)", fmt="#,##0.####",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",IF(AND(ISNUMBER({c("ud","qty",r)}),ISNUMBER({c("ud","conv",r)})),{c("ud","qty",r)}*{c("ud","conv",r)},"INVALID"))'),
        Col("mcost", "Material cost per usable base unit", "LINK", 14, "CAD / base unit", "Cost",
            fmt="0.000000",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",{lk(rg("muc_b","cu"), rg("muc_b","id"), c("ud","matid",r))})'),
        Col("ext", "Packaging cost per applicable unit", "CALC", 14, "CAD / applicable unit", "Cost", fmt="0.0000",
            f=lambda r: (
                f'=IF({c("ud","pid",r)}="","",IF({c("ud","status",r)}<>"Active","",IF(AND(ISNUMBER({c("ud","qbase",r)}),ISNUMBER({c("ud","mcost",r)})),'
                f'{c("ud","qbase",r)}*{c("ud","mcost",r)},"INVALID")))')),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",IF({c("ud","status",r)}<>"Active","INACTIVE",IF(ISNUMBER({c("ud","ext",r)}),"OK","INVALID")))'),
    ], 8)

    # ---------- COGS
    sh = "COGS"
    TB["t0"] = Tbl("t0", sh, "tblCogsComposition", "Table 0 (supporting) - SKU composition expansion: approved selling quantity x SKU composition = physical units sold", [
        Col("skuid", "Selling SKU ID", "LINK", 12, "ID", "Composition line (retrieved)",
            f=lambda r: f'=IF({src("t0","skc","skuid",r)}="","",{src("t0","skc","skuid",r)})'),
        Col("prdid", "Physical product ID", "LINK", 12, "ID", "Composition line (retrieved)",
            f=lambda r: f'=IF({c("t0","skuid",r)}="","",{src("t0","skc","prdid",r)})'),
        Col("qty", "Physical quantity per selling unit", "LINK", 13, "physical units / selling unit", "Composition line (retrieved)", fmt="#,##0.####",
            f=lambda r: f'=IF({c("t0","skuid",r)}="","",{src("t0","skc","qty",r)})'),
        Col("status", "Active status", "LINK", 10, "enum", "Composition line (retrieved)",
            f=lambda r: f'=IF({c("t0","skuid",r)}="","",{src("t0","skc","status",r)})'),
        Col("sq", "Approved selling quantity in month", "CALC", 14, "selling units", "Expansion",
            f=lambda r: (
                f'=IF({c("t0","skuid",r)}="","",SUMIFS({rg("sp","appr")},{rg("sp","skuid")},{c("t0","skuid",r)},{rg("sp","mkey")},$C$5,'
                f'{rg("sp","scen")},$C$6,{rg("sp","status")},"Active"))'), fmt="#,##0"),
        Col("phys", "Physical units sold through this line", "CALC", 14, "physical units", "Expansion", fmt="#,##0",
            f=lambda r: f'=IF({c("t0","skuid",r)}="","",IF({c("t0","status",r)}="Active",{c("t0","sq",r)}*{c("t0","qty",r)},0))'),
    ], 10)
    TB["t1"] = Tbl("t1", sh, "tblCogsQuantity", "Table 1 - Product-level quantity reconciliation (physical units; reporting month)", [
        Col("name", "Product name", "LINK", 26, "text", "Identification",
            f=lambda r: f'=IF({src("t1","prd","id",r)}="","",{src("t1","prd","name",r)})'),
        Col("id", "Product ID", "LINK", 11, "ID", "Identification",
            f=lambda r: f'=IF({src("t1","prd","id",r)}="","",{src("t1","prd","id",r)})'),
        Col("gross", "Planned gross production", "LINK", 12, "gross units", "Production",  fmt="#,##0",
            f=lambda r: f'=IF({c("t1","id",r)}="","",{lk(rg("uc","gross"), rg("uc","id"), c("t1","id",r))})'),
        Col("abn", "Abnormal loss", "LINK", 11, "gross units", "Production", fmt="#,##0",
            f=lambda r: f'=IF({c("t1","id",r)}="","",{lk(rg("uc","abn"), rg("uc","id"), c("t1","id",r))})'),
        Col("sellq", "Planned sellable quantity", "LINK", 12, "sellable units", "Production", fmt="#,##0",
            f=lambda r: f'=IF({c("t1","id",r)}="","",{lk(rg("uc","sellq"), rg("uc","id"), c("t1","id",r))})'),
        Col("ndef", "Normal defects", "CALC", 11, "gross units", "Production", fmt="#,##0",
            f=lambda r: f'=IF({c("t1","id",r)}="","",IF(AND(ISNUMBER({c("t1","gross",r)}),ISNUMBER({c("t1","abn",r)}),ISNUMBER({c("t1","sellq",r)})),{c("t1","gross",r)}-{c("t1","abn",r)}-{c("t1","sellq",r)},"INVALID"))'),
        Col("sold", "Approved sold quantity (from SKU composition)", "CALC", 15, "physical units", "Demand", fmt="#,##0",
            f=lambda r: f'=IF({c("t1","id",r)}="","",SUMIFS({rg("t0","phys")},{rg("t0","prdid")},{c("t1","id",r)}))'),
        Col("disp", "Unsold sellable units disposed", "CALC", 13, "physical units", "Disposal and shortage", fmt="#,##0",
            f=lambda r: f'=IF({c("t1","id",r)}="","",IF(AND(ISNUMBER({c("t1","sellq",r)}),ISNUMBER({c("t1","sold",r)})),MAX({c("t1","sellq",r)}-{c("t1","sold",r)},0),"INVALID"))'),
        Col("short", "Shortage (sold above sellable)", "CALC", 13, "physical units", "Disposal and shortage", fmt="#,##0",
            f=lambda r: f'=IF({c("t1","id",r)}="","",IF(AND(ISNUMBER({c("t1","sellq",r)}),ISNUMBER({c("t1","sold",r)})),MAX({c("t1","sold",r)}-{c("t1","sellq",r)},0),"INVALID"))'),
        Col("val", "Validation", "CALC", 24, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("t1","id",r)}="","",IF(NOT(ISNUMBER({c("t1","short",r)})),"INVALID",IF({c("t1","short",r)}>0,"SHORTAGE: SOLD > SELLABLE","OK")))'),
    ], 6)
    TB["t2"] = Tbl("t2", sh, "tblCogsProductCost", "Table 2 - Product-level sold manufacturing and disposal costs (UPC retrieved per physical product)", [
        Col("name", "Product name", "LINK", 26, "text", "Identification",
            f=lambda r: f'=IF({src("t2","prd","id",r)}="","",{src("t2","prd","name",r)})'),
        Col("id", "Product ID", "LINK", 11, "ID", "Identification",
            f=lambda r: f'=IF({src("t2","prd","id",r)}="","",{src("t2","prd","id",r)})'),
        Col("gupc", "Gross UPC (forecast)", "LINK", 12, "CAD / gross unit", "Retrieved UPC", fmt="0.0000",
            f=lambda r: f'=IF({c("t2","id",r)}="","",{lk(rg("uc","fgross"), rg("uc","id"), c("t2","id",r))})'),
        Col("mfg", "Manufacturing cost per sellable unit", "LINK", 14, "CAD / sellable unit", "Retrieved UPC", fmt="0.0000",
            f=lambda r: f'=IF({c("t2","id",r)}="","",{lk(rg("uc","fmfg"), rg("uc","id"), c("t2","id",r))})'),
        Col("pack", "Production-stage packaging per sellable unit", "LINK", 14, "CAD / sellable unit", "Retrieved UPC", fmt="0.0000",
            f=lambda r: f'=IF({c("t2","id",r)}="","",{lk(rg("uc","pack"), rg("uc","id"), c("t2","id",r))})'),
        Col("gross", "Gross production", "CALC", 11, "gross units", "Quantities (from Table 1)", fmt="#,##0",
            f=lambda r: f'=IF({c("t2","id",r)}="","",{c("t1","gross",TB["t1"].r0 + (r - TB["t2"].r0))})'),
        Col("abn", "Abnormal loss", "CALC", 10, "gross units", "Quantities (from Table 1)", fmt="#,##0",
            f=lambda r: f'=IF({c("t2","id",r)}="","",{c("t1","abn",TB["t1"].r0 + (r - TB["t2"].r0))})'),
        Col("ndef", "Normal defects", "CALC", 10, "gross units", "Quantities (from Table 1)", fmt="#,##0",
            f=lambda r: f'=IF({c("t2","id",r)}="","",{c("t1","ndef",TB["t1"].r0 + (r - TB["t2"].r0))})'),
        Col("sold", "Sold", "CALC", 9, "physical units", "Quantities (from Table 1)", fmt="#,##0",
            f=lambda r: f'=IF({c("t2","id",r)}="","",{c("t1","sold",TB["t1"].r0 + (r - TB["t2"].r0))})'),
        Col("disp", "Disposed", "CALC", 9, "physical units", "Quantities (from Table 1)", fmt="#,##0",
            f=lambda r: f'=IF({c("t2","id",r)}="","",{c("t1","disp",TB["t1"].r0 + (r - TB["t2"].r0))})'),
        Col("absorbed", "Manufacturing cost absorbed", "CALC", 13, "CAD", "Cost", fmt="#,##0.00",
            f=lambda r: f'=IF({c("t2","id",r)}="","",IF(AND(ISNUMBER({c("t2","gross",r)}),ISNUMBER({c("t2","gupc",r)})),{c("t2","gross",r)}*{c("t2","gupc",r)},"INVALID"))'),
        Col("abncost", "Abnormal loss cost (expensed)", "CALC", 13, "CAD", "Cost", fmt="#,##0.00",
            f=lambda r: f'=IF({c("t2","id",r)}="","",IF(AND(ISNUMBER({c("t2","abn",r)}),ISNUMBER({c("t2","gupc",r)})),{c("t2","abn",r)}*{c("t2","gupc",r)},"INVALID"))'),
        Col("soldm", "Sold manufacturing cost", "CALC", 13, "CAD", "Cost", fmt="#,##0.00",
            f=lambda r: f'=IF({c("t2","id",r)}="","",IF({c("t2","sold",r)}=0,0,IF(AND(ISNUMBER({c("t2","sold",r)}),ISNUMBER({c("t2","mfg",r)})),{c("t2","sold",r)}*{c("t2","mfg",r)},"INVALID")))'),
        Col("soldp", "Sold production-stage packaging", "CALC", 13, "CAD", "Cost", fmt="#,##0.00",
            f=lambda r: f'=IF({c("t2","id",r)}="","",IF({c("t2","sold",r)}=0,0,IF(AND(ISNUMBER({c("t2","sold",r)}),ISNUMBER({c("t2","pack",r)})),{c("t2","sold",r)}*{c("t2","pack",r)},"INVALID")))'),
        Col("dispm", "Disposal manufacturing cost", "CALC", 13, "CAD", "Cost", fmt="#,##0.00",
            f=lambda r: f'=IF({c("t2","id",r)}="","",IF({c("t2","disp",r)}=0,0,IF(AND(ISNUMBER({c("t2","disp",r)}),ISNUMBER({c("t2","mfg",r)})),{c("t2","disp",r)}*{c("t2","mfg",r)},"INVALID")))'),
        Col("dispp", "Disposal production-stage packaging", "CALC", 13, "CAD", "Cost", fmt="#,##0.00",
            f=lambda r: f'=IF({c("t2","id",r)}="","",IF({c("t2","disp",r)}=0,0,IF(AND(ISNUMBER({c("t2","disp",r)}),ISNUMBER({c("t2","pack",r)})),{c("t2","disp",r)}*{c("t2","pack",r)},"INVALID")))'),
        Col("defm", "Normal defect cost (memo, already absorbed)", "CALC", 14, "CAD", "Memo", fmt="#,##0.00",
            f=lambda r: f'=IF({c("t2","id",r)}="","",IF(AND(ISNUMBER({c("t2","ndef",r)}),ISNUMBER({c("t2","gupc",r)})),{c("t2","ndef",r)}*{c("t2","gupc",r)},"INVALID"))'),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("t2","id",r)}="","",IF(AND(ISNUMBER({c("t2","absorbed",r)}),ISNUMBER({c("t2","soldm",r)}),ISNUMBER({c("t2","dispm",r)}),'
                f'ISNUMBER({c("t2","soldp",r)}),ISNUMBER({c("t2","dispp",r)}),ISNUMBER({c("t2","abncost",r)})),"OK","INVALID"))')),
    ], 6)
    TB["t3"] = Tbl("t3", sh, "tblCogsSkuPackaging", "Table 3 - Selling-SKU-level sale-stage packaging costs (production-stage packaging is NOT repeated here)", [
        Col("name", "Selling SKU name", "LINK", 46, "text", "Identification",
            f=lambda r: f'=IF({src("t3","sku","id",r)}="","",{src("t3","sku","name",r)})'),
        Col("id", "Selling SKU ID", "LINK", 11, "ID", "Identification",
            f=lambda r: f'=IF({src("t3","sku","id",r)}="","",{src("t3","sku","id",r)})'),
        Col("sq", "Approved selling quantity in month", "CALC", 14, "selling units", "Sales", fmt="#,##0",
            f=lambda r: (
                f'=IF({c("t3","id",r)}="","",SUMIFS({rg("sp","appr")},{rg("sp","skuid")},{c("t3","id",r)},{rg("sp","mkey")},$C$5,'
                f'{rg("sp","scen")},$C$6,{rg("sp","status")},"Active"))')),
        Col("pk", "Sale-stage packaging per selling unit", "CALC", 14, "CAD / selling unit", "Sale-stage packaging", fmt="0.0000",
            f=lambda r: f'=IF({c("t3","id",r)}="","",{pack_stage_sum(c("t3","id",r),"Sale")})'),
        Col("tot", "Sale-stage packaging cost", "CALC", 14, "CAD", "Sale-stage packaging", fmt="#,##0.00",
            f=lambda r: f'=IF({c("t3","id",r)}="","",IF(AND(ISNUMBER({c("t3","sq",r)}),ISNUMBER({c("t3","pk",r)})),{c("t3","sq",r)}*{c("t3","pk",r)},"INVALID"))'),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("t3","id",r)}="","",IF(ISNUMBER({c("t3","tot",r)}),IF({c("t3","pk",r)}=0,"NONE RECORDED","OK"),"INVALID"))'),
    ], 6)


# ---------------------------------------------------------------- sheets
SHEET_ORDER = [
    "Start Here", "ID Dictionary", "Lists", "Ingredients Master", "Material Unit Cost",
    "Recipe Register", "Recipe Composition", "Recipe Cost", "Product and SKU Master",
    "Trading and Events Master", "Cost Drivers", "Production Plan", "Sales Plan",
    "Unit Production Cost", "COGS",
]
TAB_COLORS = {
    "Start Here": "1F4E3D", "ID Dictionary": "1F4E3D", "Lists": "999999",
    "Ingredients Master": "0000FF", "Recipe Register": "0000FF", "Recipe Composition": "0000FF",
    "Product and SKU Master": "0000FF", "Trading and Events Master": "0000FF", "Cost Drivers": "0000FF",
    "Production Plan": "0000FF", "Sales Plan": "0000FF",
    "Material Unit Cost": "000000", "Recipe Cost": "000000", "Unit Production Cost": "000000", "COGS": "000000",
}
LAYER = {
    "Ingredients Master": ("DATA - Master", "Materials entity (units, conversion, usable yield) + supplier price records. Missing price (blank) is NOT zero."),
    "Material Unit Cost": ("CALC", "Selects the applicable effective-dated price, converts to cost per usable base unit."),
    "Recipe Register": ("DATA - Master", "One row per recipe. Batch output stored once. Source of the parent-recipe dropdown."),
    "Recipe Composition": ("DATA - Master", "One row per recipe input line. Parent and input chosen from dropdowns; IDs, types, units retrieved."),
    "Recipe Cost": ("CALC (supporting)", "Costs each composition line, then each recipe (one component nesting level)."),
    "Product and SKU Master": ("DATA - Master", "Physical products, selling SKUs, SKU composition (four-piece box example), packaging composition."),
    "Trading and Events Master": ("DATA - Master (supporting)", "Suppliers, channels, events/activities, supply pools - sources for Sales Plan dropdowns."),
    "Cost Drivers": ("DATA - Plan (supporting, ILLUSTRATIVE ASSUMPTIONS)", "Stands in for V2 Labour / Shift Plan / Operating Costs so UPC and COGS can be demonstrated."),
    "Production Plan": ("DATA - Plan (minimal, supporting)", "Gross production by event and product - needed to demonstrate COGS quantity reconciliation."),
    "Sales Plan": ("DATA - Plan", "Human-readable sales plan. Requested = customer demand; approved = management plan used for forecast."),
    "Unit Production Cost": ("CALC", "One row per physical product. Standard and Forecast gross UPC, then sellable-unit cost, then packaging line costing."),
    "COGS": ("CALC", "Four stacked tables: product quantity, product cost, SKU sale packaging, company reconciliation."),
}


def build_lists(wb):
    ws = wb["Lists"]
    sheet_header(ws, "Lists - dropdown sources (supporting)", "SUPPORT",
                 "Static lists (blue, editable) and dynamic pick-lists (formulas). Data Validation dropdowns point here or at master tables.")
    hdr = lambda col, row, text: (ws.cell(row, col, text), setattr(ws.cell(row, col), "font", F_HDR),
                                  setattr(ws.cell(row, col), "fill", FILL_HDR), setattr(ws.cell(row, col), "border", THIN),
                                  setattr(ws.cell(row, col), "alignment", Alignment(wrap_text=True, horizontal="center")))
    ws.cell(4, 1)
    for ci, h in enumerate(["Unit", "Dimension", "Factor to dimension base"], 1):
        hdr(ci, 4, h)
    for i, (u, d, f) in enumerate(UNITS):
        r = 5 + i
        ws.cell(r, 1, u).font = F_INPUT
        ws.cell(r, 2, d).font = F_INPUT
        if f is not None:
            ws.cell(r, 3, f).font = F_INPUT
        for cc in (1, 2, 3):
            ws.cell(r, cc).border = THIN
    ws["A18"] = "Rows 5-10 = recipe-measurable units; rows 11-16 = purchase pack units (conversion to base units is entered per material)."
    ws["A18"].font = F_NOTE
    col = 7
    names = {}
    for name, items in SIMPLE_LISTS:
        hdr(col, 4, name)
        for i, v in enumerate(items):
            cell = ws.cell(5 + i, col, v)
            cell.font, cell.border = F_INPUT, THIN
        names[name] = col
        col += 1
    # months list (AF = col 32)
    mcol = 32
    hdr(mcol, 4, "Forecast months")
    for i in range(12):
        cell = ws.cell(5 + i, mcol)
        cell.value = f"={CTRL['start']}" if i == 0 else f"=EDATE({get_column_letter(mcol)}{4 + i},1)"
        cell.font = F_LINK if i == 0 else F_CALC
        cell.number_format = "mmm yyyy"
        cell.border = THIN
    # component pick list W..Z (23..26)
    for ci, h in zip(range(23, 27), ["Pick label", "Pick ID", "Pick type", "Pick base or output unit"]):
        hdr(ci, 4, h)
    r = 5
    mat, rr = TB["mat"], TB["rr"]
    for k in range(mat.cap):
        s = mat.r0 + k
        ws.cell(r, 23, f"=IF('{mat.sheet}'!{L('mat','label')}{s}=\"\",\"\",'{mat.sheet}'!{L('mat','label')}{s})").font = F_LINK
        ws.cell(r, 24, f"=IF(W{r}=\"\",\"\",'{mat.sheet}'!{L('mat','id')}{s})").font = F_LINK
        ws.cell(r, 25, f"=IF(W{r}=\"\",\"\",\"Ingredient\")").font = F_CALC
        ws.cell(r, 26, f"=IF(W{r}=\"\",\"\",'{mat.sheet}'!{L('mat','bu')}{s})").font = F_LINK
        r += 1
    for k in range(rr.cap):
        s = rr.r0 + k
        ws.cell(r, 23, f"=IF('{rr.sheet}'!{L('rr','label')}{s}=\"\",\"\",'{rr.sheet}'!{L('rr','label')}{s})").font = F_LINK
        ws.cell(r, 24, f"=IF(W{r}=\"\",\"\",'{rr.sheet}'!{L('rr','id')}{s})").font = F_LINK
        ws.cell(r, 25, f"=IF(W{r}=\"\",\"\",IF('{rr.sheet}'!{L('rr','type')}{s}=\"Component\",\"Component Recipe\",\"Finished Recipe\"))").font = F_CALC
        ws.cell(r, 26, f"=IF(W{r}=\"\",\"\",'{rr.sheet}'!{L('rr','bunit')}{s})").font = F_LINK
        r += 1
    assert r - 1 == 24, r
    # applies-to AC..AE (29..31)
    for ci, h in zip(range(29, 32), ["Applies-to label", "Applies-to ID", "Applies-to type"]):
        hdr(ci, 4, h)
    r = 5
    prd, sku = TB["prd"], TB["sku"]
    for t, kind in ((prd, "Physical Product"), (sku, "Selling SKU")):
        for k in range(t.cap):
            s = t.r0 + k
            ws.cell(r, 29, f"=IF('{t.sheet}'!{L(t.key,'label')}{s}=\"\",\"\",'{t.sheet}'!{L(t.key,'label')}{s})").font = F_LINK
            ws.cell(r, 30, f"=IF(AC{r}=\"\",\"\",'{t.sheet}'!{L(t.key,'id')}{s})").font = F_LINK
            ws.cell(r, 31, f"=IF(AC{r}=\"\",\"\",\"{kind}\")").font = F_CALC
            r += 1
    assert r - 1 == 16, r
    for ci in range(1, 33):
        ws.column_dimensions[get_column_letter(ci)].width = 16
    for ci in (23, 29):
        ws.column_dimensions[get_column_letter(ci)].width = 46
    ws.freeze_panes = "A5"


def start_here(wb):
    ws = wb["Start Here"]
    sheet_header(ws, "Atelier Mochi - Layout Prototype v2 - START HERE", "GUIDE",
                 "Illustrative DEMO layout acceptance prototype. Not a calculation engine; V2 (41 sheets) is NOT migrated.")
    ws["B4"] = "Prototype controls (illustrative assumptions)"
    ws["B4"].font = F_SUB
    kv(ws, 5, "Active scenario", "INPUT", "Base", "enum", "Prices, recipes, plans and drivers for this scenario are applied.")
    kv(ws, 6, "As-of date for effective-dated records", "INPUT", D(2026, 1, 1), "date", "Selects the applicable price / recipe version.", "yyyy-mm-dd", True)
    kv(ws, 7, "Forecast start month", "INPUT", D(2026, 1, 1), "month", "Drives the month dropdown lists (12 months).", "mmm yyyy", True)
    kv(ws, 8, "Reporting month for UPC and COGS", "INPUT", D(2026, 1, 1), "month", "Choose any month in the list; UPC and COGS recalculate.", "mmm yyyy", True)
    kv(ws, 9, "Reporting month key", "CALC", "=DATE(YEAR(C8),MONTH(C8),1)", "first of month", "Derived; used by all month filters.", "yyyy-mm")
    for addr, (ref, title) in {"C5": (LR("Scenario"), "Scenario"), "C8": ("=Lists!$AF$5:$AF$16", "Reporting month")}.items():
        dv = DataValidation(type="list", formula1=ref.lstrip("="), allow_blank=False, showErrorMessage=True,
                            errorTitle=title, error="Pick a value from the list.")
        dv.add(addr)
        ws.add_data_validation(dv)
    for addr in ("C6", "C7"):
        dv = DataValidation(type="date", operator="between", formula1="36526", formula2="73415", showErrorMessage=True,
                            errorTitle="Date", error="Enter a valid date.")
        dv.add(addr)
        ws.add_data_validation(dv)
    ws["B11"] = "Colour legend"
    ws["B11"].font = F_SUB
    for i, (txt, f, note) in enumerate([
        ("Blue  #0000FF", F_INPUT, "INPUT: typed or chosen from a dropdown. Illustrative DEMO values."),
        ("Green  #008000", F_LINK, "LINK: pure retrieval or lookup from another table / sheet (IDs, units, rates)."),
        ("Black  #000000", F_CALC, "CALC: local arithmetic, aggregation, flags and validation on that sheet."),
        ("Yellow fill", F_META, "ASSUMPTION: an illustrative input that stands in for data the real model derives elsewhere."),
    ]):
        r = 12 + i
        ws.cell(r, 2, txt).font = f
        ws.cell(r, 3, note).font = F_NOTE
        if i == 3:
            ws.cell(r, 2).fill = FILL_ASSUME
    ws["B17"] = "Input workflow - follow in this order"
    ws["B17"].font = F_SUB
    heads = ["Step", "Sheet", "What you do", "Dropdowns used", "Retrieved automatically (green)", "Result or check"]
    for i, h in enumerate(heads):
        cell = ws.cell(18, 2 + i, h)
        cell.font, cell.fill, cell.border = F_HDR, FILL_HDR, THIN
    steps = [
        (1, "Start Here", "Set scenario, as-of date, forecast start, reporting month.", "Scenario, month", "-", "Month lists on Lists sheet update."),
        (2, "Ingredients Master", "Register each material once: name, ID, type, purchase unit, base unit, conversion, usable yield, supplier. Then add effective-dated price records. Leave price BLANK if unknown; enter 0 only if confirmed free.", "Type, units, supplier, material, status", "Supplier ID, material ID, purchase unit", "Validation column; Material Unit Cost shows MISSING PRICE vs CONFIRMED ZERO."),
        (3, "Material Unit Cost", "No entry. Review applicable price and cost per usable base unit.", "-", "Everything from Ingredients Master", "Price status + cost chain (purchase unit > base unit > usable base unit)."),
        (4, "Recipe Register", "Create each recipe once: name, ID, type (Component or Finished Product), batch output quantity and unit, version, dates.", "Recipe type, unit, scenario, status", "-", "Pick-list label feeds the next sheets."),
        (5, "Recipe Composition", "One row per input: choose parent recipe, then choose the ingredient or component recipe, type quantity and unit.", "Parent recipe, input, unit, status", "IDs, input type, base unit, conversion factor", "Validation; Recipe Cost totals each recipe."),
        (6, "Product and SKU Master", "Link each physical product to its finished recipe; create selling SKUs; compose SKUs (four-piece box = 2 + 2); add packaging (production-stage on products, sale-stage on SKUs).", "Recipe, SKU, product, packaging material, stage", "Recipe ID, product ID, SKU ID, units", "SKU check: physical units per selling unit."),
        (7, "Trading and Events Master", "Add suppliers, channels, events and supply pools. Multi-day events need one pool per day.", "Event, status", "Activity ID", "-"),
        (8, "Cost Drivers", "ASSUMPTIONS ONLY: wage, planned paid hours (stand-in for Shift Plan), overhead pool, normal capacity, per-product labour hours and variable overhead.", "Labour role, month, product", "Wage, product ID", "-"),
        (9, "Production Plan", "Enter gross production and abnormal loss per event and product.", "Month, event, pool (if needed), product", "Activity, pool, product IDs; operational key", "Validation; pool resolved automatically when unambiguous."),
        (10, "Sales Plan", "Enter month, event, channel, SKU, requested and approved quantity. Requested = what customers asked for; approved = what management plans to fulfil (cannot exceed requested).", "Month, event, channel, SKU, pool (if needed)", "All IDs, selling unit, pool used", "Validation per row."),
        (11, "Unit Production Cost", "No entry. Standard and Forecast UPC (one row per product), sellable-unit cost, packaging line costs.", "-", "Recipe cost, drivers, packaging", "Validation per product."),
        (12, "COGS", "No entry. Four tables: quantity reconciliation, product costs, SKU sale packaging, company reconciliation.", "-", "UPC per product, sales and production plans", "Company reconciliation check = PASS."),
        (13, "(not in prototype)", "Shift Plan, Quantity/Revenue calcs, P&L, Cash Flow, Balance Sheet remain in the V2 engine and are NOT part of this layout prototype.", "-", "-", "-"),
    ]
    for i, row in enumerate(steps):
        for j, v in enumerate(row):
            cell = ws.cell(19 + i, 2 + j, v)
            cell.font, cell.border = F_META, THIN
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    r = 19 + len(steps) + 1
    ws.cell(r, 2, "Illustrative assumptions register (yellow cells)").font = F_SUB
    items = [
        "As-of date, forecast start and reporting month (Start Here).",
        "Usable yield per material (Ingredients Master) and standard production yield per product (Product and SKU Master).",
        "Loaded wage, planned paid hours, fixed overhead pool and normal capacity (Cost Drivers).",
        "Standard labour hours and variable overhead per gross unit (Cost Drivers).",
        "All prices, recipe quantities, plan quantities and IDs are DEMO values, not business data.",
    ]
    for i, t in enumerate(items):
        ws.cell(r + 1 + i, 2, f"- {t}").font = F_NOTE
    r2 = r + len(items) + 2
    ws.cell(r2, 2, "Design notes").font = F_SUB
    notes = [
        "Orientation: each product, material, recipe, SKU, event or transaction is a ROW; columns are attributes or sequential calculation steps.",
        "Lookups use INDEX/MATCH so the file recalculates in Excel and LibreOffice; V2 engine uses XLOOKUP (mechanical swap).",
        "Capacities are prototype-only (12 materials, 14 price records, 8 recipes, 20 composition lines, 6 products, 6 SKUs, 15 sales lines).",
        "ROUNDDOWN(ROUND(x,6),0) is used only for sellable whole units (V2 policy); the ROUND guards binary fractions such as 60 x 0.95.",
        "Normal capacity policy: fixed overhead absorbed = pool / MAX(planned gross units, normal capacity); the rest is unabsorbed and expensed in COGS.",
        "Pick-list dropdowns include blank trailing rows (spare capacity).",
    ]
    for i, t in enumerate(notes):
        ws.cell(r2 + 1 + i, 2, f"- {t}").font = F_NOTE
    for col, w in zip("BCDEFG", (40, 28, 60, 34, 36, 44)):
        ws.column_dimensions[col].width = w
    ws.column_dimensions["C"].width = 28


def id_dictionary(wb):
    ws = wb["ID Dictionary"]
    sheet_header(ws, "ID Dictionary", "GUIDE", "Every ID family: where it is owned, who creates it, how it is used. Stable IDs are never reused; names may change.")
    rows = [
        ("Material (ingredient, packaging, consumable)", "MAT-", "MAT-001 Glutinous rice flour", "Ingredients Master - Table A", "At material registration, before prices or recipes", "User ASSIGNS", "Price records, recipe lines, packaging composition, Material Unit Cost", "Unique; never reused; name may change"),
        ("Supplier price record", "PRC-", "PRC-001, PRC-001-OLD", "Ingredients Master - Table B", "Each time a price / supplier / effective period is agreed", "User ASSIGNS; SELECTS material and supplier", "Material Unit Cost applicability (date x scenario x supplier)", "Unique; one applicable record per material/scenario/date"),
        ("Supplier", "SUP-", "SUP-001", "Trading and Events Master - Table A", "Before first purchase", "User ASSIGNS", "Material default supplier, price records", "Unique; stable"),
        ("Recipe (component or finished)", "RCP-", "RCP-001 Mochi skin; RCP-003 Strawberry daifuku", "Recipe Register", "When a recipe is defined; new version keeps ID", "User ASSIGNS", "Recipe composition, physical products, Recipe Cost", "Unique; version/effective dates distinguish revisions"),
        ("Recipe line", "RL-", "RL-006", "Recipe Composition", "When an input is added to a recipe", "User ASSIGNS; SELECTS parent and input", "Recipe Cost line costing", "Unique within workbook"),
        ("Physical product", "PRD-", "PRD-001 Strawberry daifuku", "Product and SKU Master - Table A", "When a product is made", "User ASSIGNS; SELECTS finished recipe", "Production Plan, UPC, COGS, SKU composition, packaging", "Unique; one finished recipe per product"),
        ("Selling SKU", "SKU-", "SKU-003 Four-piece daifuku box", "Product and SKU Master - Table B", "When customers can buy it", "User ASSIGNS", "Sales Plan, SKU composition, sale-stage packaging, COGS", "Unique; physical product and SKU are different things"),
        ("SKU composition line", "CMP-", "CMP-003 (2 x PRD-001 in SKU-003)", "Product and SKU Master - Table C", "When a SKU contents are defined", "User ASSIGNS; SELECTS SKU and product", "COGS Table 0 expansion (no hardcoded multiplier)", "Unique"),
        ("Packaging composition line", "PKG-", "PKG-001 wrapper per PRD-001", "Product and SKU Master - Table D", "When packaging is specified", "User ASSIGNS; SELECTS applies-to and material", "UPC Table D, sellable-unit cost, COGS Table 3", "Unique; stage must match applies-to type"),
        ("Sales channel", "CH-", "CH-RETAIL", "Trading and Events Master - Table B", "Before sales in that channel", "User ASSIGNS", "Sales Plan", "Unique; stable"),
        ("Event or activity", "ACT-", "ACT-001 Opening weekend pop-up", "Trading and Events Master - Table C", "When an event or standing activity is planned", "User ASSIGNS", "Sales Plan, Production Plan, supply pools", "Unique; stable"),
        ("Supply pool", "POOL-", "POOL-002 Market Day 1", "Trading and Events Master - Table D", "One per selling day, or one labelled monthly approximation", "User ASSIGNS; SELECTS event", "Sales and Production Plan pool matching", "Unique; non-storable daifuku needs one pool per day. Retrieved automatically when an event has exactly one pool"),
        ("Cost pool", "(not instantiated)", "V2 cost pool IDs", "V2 04_Products / 21_OH Calc", "In V2 only", "User ASSIGNS in V2", "V2 overhead allocation", "Prototype uses a single monthly overhead pool in Cost Drivers"),
        ("Production session", "SES-", "SES-001 (V2)", "V2 11_Shift Plan", "In V2 only", "User ASSIGNS in V2", "V2 labour allocation", "Not in prototype; Cost Drivers planned paid hours stands in"),
        ("Labour role", "LAB-", "LAB-001 Production baker", "Cost Drivers - Table A", "When a wage class exists", "User ASSIGNS", "Monthly pools, wage retrieval", "Unique; stable"),
        ("Sales plan line", "SP-", "SP-001", "Sales Plan", "Each planned sale", "User ASSIGNS; SELECTS month, event, channel, SKU", "COGS Tables 0 and 3", "Unique"),
        ("Production plan line", "PP-", "PP-001", "Production Plan", "Each planned production run", "User ASSIGNS; SELECTS month, event, product", "UPC forecast, COGS Table 1", "Unique"),
        ("Operational key", "(derived) scenario|YYYY-MM|pool|product", "Base|2026-01|POOL-001|PRD-001", "Production Plan (derived column)", "Automatically, when month, pool and product are present", "DERIVED - never typed", "Joins production, sales and COGS rows in V2", "Derived from stable IDs; changes only if an underlying ID changes"),
        ("Scenario", "Base / Downside / Upside", "Base", "Lists; Start Here control", "Fixed list; extend deliberately", "User SELECTS", "Prices, recipes, plans, drivers", "Fixed vocabulary"),
        ("Forecast month key", "(derived) first of month", "2026-01-01", "Start Here C9; month key columns", "Automatically", "DERIVED", "All month filters", "Derived from dates"),
        ("Validation flag", "OK / INVALID / MISSING ...", "OK", "Every validation column", "Automatically", "DERIVED", "Readiness", "Never overwritten by hand"),
    ]
    heads = ["Entity", "ID prefix", "Examples", "Owning master table", "When created", "User action (assign / select / retrieve / derived)", "Downstream use", "Uniqueness and stability rule"]
    for i, h in enumerate(heads):
        cell = ws.cell(6, 2 + i, h)
        cell.font, cell.fill, cell.border = F_HDR, FILL_HDR, THIN
        cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    for ri, row in enumerate(rows):
        for ci, v in enumerate(row):
            cell = ws.cell(7 + ri, 2 + ci, v)
            cell.font, cell.border = F_META, THIN
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    tab = Table(displayName="tblIDDictionary", ref=f"B6:I{6 + len(rows)}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
    ws.add_table(tab)
    for col, w in zip("BCDEFGHI", (30, 22, 30, 32, 34, 34, 40, 44)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "C7"
    n = 7 + len(rows) + 1
    ws.cell(n, 2, "Dropdown labels use 'Name [ID]' so duplicate or renamed names never become ambiguous; the ID after the bracket is the stable key.").font = F_NOTE
    ws.cell(n + 1, 2, "Existing V2 stable IDs are preserved. Prototype demo IDs are illustrative numbering (MAT-001 ...); V2 fixtures (MAT-GF, SKU-STR ...) are not renamed.").font = F_NOTE


def upc_block(ws):
    T = TB
    ws["B4"] = "Month drivers (retrieved; reporting month and scenario from Start Here)"
    ws["B4"].font = F_SUB
    kv(ws, 5, "Reporting month key", "LINK", f"={CTRL['repkey']}", "first of month", "From Start Here", "yyyy-mm")
    kv(ws, 6, "Scenario", "LINK", f"={CTRL['scen']}", "enum", "From Start Here")
    kv(ws, 7, "Month-scenario key", "CALC", '=C6&"|"&YEAR(C5)&"-"&TEXT(MONTH(C5),"00")', "text key", "Matches Cost Drivers Table B key")
    key = "$C$7"
    kv(ws, 8, "Planned paid production hours", "LINK", f"=IFERROR(INDEX({rg('mpool','hours')},MATCH({key},{rg('mpool','key')},0)),\"NOT FOUND\")", "hours / month", "Cost Drivers (ASSUMPTION)", "#,##0.00")
    kv(ws, 9, "Labour role", "LINK", f"=IFERROR(INDEX({rg('mpool','role')},MATCH({key},{rg('mpool','key')},0)),\"NOT FOUND\")", "select", "Cost Drivers")
    kv(ws, 10, "Loaded hourly wage", "LINK", f"=IFERROR(INDEX({rg('mpool','wage')},MATCH({key},{rg('mpool','key')},0)),\"NOT FOUND\")", "CAD / paid hour", "Cost Drivers (ASSUMPTION)", "#,##0.00")
    kv(ws, 11, "Planned payroll", "CALC", '=IF(AND(ISNUMBER(C8),ISNUMBER(C10)),C8*C10,"INVALID")', "CAD", "Hours x wage", "#,##0.00")
    kv(ws, 12, "Fixed manufacturing overhead pool", "LINK", f"=IFERROR(INDEX({rg('mpool','foh')},MATCH({key},{rg('mpool','key')},0)),\"NOT FOUND\")", "CAD / month", "Cost Drivers (ASSUMPTION)", "#,##0.00")
    kv(ws, 13, "Normal capacity", "LINK", f"=IFERROR(INDEX({rg('mpool','cap')},MATCH({key},{rg('mpool','key')},0)),\"NOT FOUND\")", "gross units / month", "Cost Drivers (ASSUMPTION)", "#,##0")
    kv(ws, 14, "Total planned gross production", "CALC", f"=SUM({rg('ub','gross')})", "gross units", "Table B", "#,##0")
    kv(ws, 15, "Sum of labour hours x planned gross units", "CALC", f"=SUM({rg('ub','hxg')})", "paid hours", "Table B; allocation base for payroll", "#,##0.00")
    kv(ws, 16, "Fixed overhead absorption base", "CALC", '=IF(AND(ISNUMBER(C14),ISNUMBER(C13)),MAX(C14,C13),"INVALID")', "gross units", "MAX(planned, normal capacity)", "#,##0")
    kv(ws, 17, "Fixed overhead absorbed into production", "CALC", '=IF(AND(ISNUMBER(C12),ISNUMBER(C16)),IF(C16>0,C12/C16*C14,"INVALID"),"INVALID")', "CAD", "Pool / base x planned gross", "#,##0.00")
    kv(ws, 18, "Unabsorbed fixed overhead (expensed in COGS)", "CALC", '=IF(AND(ISNUMBER(C12),ISNUMBER(C17)),C12-C17,"INVALID")', "CAD", "Pool - absorbed", "#,##0.00")


def simple_header_ctrl(ws, label_row=5):
    ws["B4"] = "Retrieved controls"
    ws["B4"].font = F_SUB
    kv(ws, 5, "Reporting month key", "LINK", f"={CTRL['repkey']}", "first of month", "From Start Here", "yyyy-mm")
    kv(ws, 6, "Scenario", "LINK", f"={CTRL['scen']}", "enum", "From Start Here")


def muc_ctrl(ws):
    ws["B4"] = "Retrieved controls"
    ws["B4"].font = F_SUB
    kv(ws, 5, "Active scenario", "LINK", f"={CTRL['scen']}", "enum", "From Start Here")
    kv(ws, 6, "As-of date", "LINK", f"={CTRL['asof']}", "date", "From Start Here", "yyyy-mm-dd")


def cogs_t4(ws, top):
    T4 = {}
    ws.cell(top, 2, "Table 4 - Company-level COGS reconciliation (reporting month; line items vertical)").font = F_SUB
    ws.cell(top + 1, 2, "Normal defects are absorbed in the cost per sellable unit and shown as a memo only. Check lines report differences; there are no balancing plugs.").font = F_NOTE
    heads = ["Line", "Basis", "Amount (CAD)", "Validation"]
    groups = ["Reconciliation line", "Reconciliation line", "Result", "Result"]
    for i, g in enumerate(groups):
        cell = ws.cell(top + 2, 2 + i, g)
        cell.font, cell.fill, cell.border = F_HDR, FILL_GROUP, THIN
    for i, u in enumerate(["text", "text", "CAD", "status"]):
        cell = ws.cell(top + 3, 2 + i, u)
        cell.font, cell.border = F_UNIT, THIN
    for i, h in enumerate(heads):
        cell = ws.cell(top + 4, 2 + i, h)
        cell.font, cell.fill, cell.border = F_HDR, FILL_HDR, THIN
    t2, t3, t1 = TB["t2"], TB["t3"], TB["t1"]
    def S(t, k):
        return f'IF(COUNTIF({rg(t,k)},"INVALID")>0,"INVALID",SUM({rg(t,k)}))'
    s = lambda k: S("t2", k)
    r0 = top + 5
    lines = [
        ("absorbed", "A. Manufacturing cost absorbed into production", "Sum of Table 2: gross production x forecast gross UPC", "CALC", f"={s('absorbed')}"),
        ("abn", "B. Less: abnormal loss expensed", "Sum of Table 2: abnormal units x gross UPC", "CALC", f"={s('abncost')}"),
        ("alloc", "C. Cost allocated to sellable units (A - B)", "Includes the cost of normal defects", "CALC", None),
        ("soldm", "D. Sold manufacturing cost", "Sum of Table 2", "CALC", f"={s('soldm')}"),
        ("dispm", "E. Disposal manufacturing cost (unsold sellable units)", "Sum of Table 2", "CALC", f"={s('dispm')}"),
        ("chk1", "Check: C - (D + E)", "Must be zero", "CALC", None),
        ("soldp", "F. Sold production-stage packaging", "Sum of Table 2", "CALC", f"={s('soldp')}"),
        ("salep", "G. Sale-stage packaging (SKU level)", "Sum of Table 3", "CALC", f"={S('t3','tot')}"),
        ("cous", "H. Cost of units sold (D + F + G)", "Manufacturing + production packaging + sale packaging", "CALC", None),
        ("dispt", "I. Disposal of unsold units (E + disposal packaging)", "Disposal manufacturing + production-stage packaging", "CALC", "=0"),
        ("abnx", "J. Abnormal loss (B)", "Expensed in period", "CALC", None),
        ("unabs", "K. Unabsorbed fixed overhead", "Retrieved from Unit Production Cost month drivers", "LINK", "='Unit Production Cost'!$C$18"),
        ("cogs", "L. Total COGS for the month (H + I + J + K)", "Company level", "CALC", None),
        ("memo", "Memo: normal defect cost already inside C", "Sum of Table 2 memo column; not added again", "CALC", f"={s('defm')}"),
        ("badsales", "Check: active sales lines in month that are not OK", "Count; must be zero", "CALC", None),
        ("badshort", "Check: products with a shortage", "Count; must be zero", "CALC", None),
    ]
    pos = {k: r0 + i for i, (k, *_ ) in enumerate(lines)}
    for i, (k, label, basis, kind, f) in enumerate(lines):
        r = r0 + i
        ws.cell(r, 2, label).font = F_META
        ws.cell(r, 3, basis).font = F_NOTE
        if k == "alloc":
            f = f"=IF(AND(ISNUMBER(D{pos['absorbed']}),ISNUMBER(D{pos['abn']})),D{pos['absorbed']}-D{pos['abn']},\"INVALID\")"
        elif k == "chk1":
            f = f"=IF(AND(ISNUMBER(D{pos['alloc']}),ISNUMBER(D{pos['soldm']}),ISNUMBER(D{pos['dispm']})),D{pos['alloc']}-D{pos['soldm']}-D{pos['dispm']},\"INVALID\")"
        elif k == "cous":
            f = f"=IF(AND(ISNUMBER(D{pos['soldm']}),ISNUMBER(D{pos['soldp']}),ISNUMBER(D{pos['salep']})),D{pos['soldm']}+D{pos['soldp']}+D{pos['salep']},\"INVALID\")"
        elif k == "dispt":
            f = f"=IF(AND(ISNUMBER(D{pos['dispm']}),ISNUMBER({S('t2','dispp')})),D{pos['dispm']}+{S('t2','dispp')},\"INVALID\")"
        elif k == "abnx":
            f = f"=D{pos['abn']}"
        elif k == "cogs":
            f = (f"=IF(AND(ISNUMBER(D{pos['cous']}),ISNUMBER(D{pos['dispt']}),ISNUMBER(D{pos['abnx']}),ISNUMBER(D{pos['unabs']})),"
                 f"D{pos['cous']}+D{pos['dispt']}+D{pos['abnx']}+D{pos['unabs']},\"INVALID\")")
        elif k == "badsales":
            f = (f"=COUNTIFS({rg('sp','mkey')},$C$5,{rg('sp','scen')},$C$6,{rg('sp','status')},\"Active\",{rg('sp','val')},\"<>OK\")")
        elif k == "badshort":
            f = f"=COUNTIF({rg('t1','val')},\"SHORTAGE*\")"
        cell = ws.cell(r, 4, f)
        cell.font = FONTS[kind]
        cell.number_format = "#,##0.00" if k not in ("badsales", "badshort") else "0"
        cell.border = THIN
        ws.cell(r, 2).border = THIN
        ws.cell(r, 3).border = THIN
        # validation
        v = ""
        if k == "chk1":
            v = f'=IF(ISNUMBER(D{r}),IF(ABS(D{r})<0.005,"OK","DIFFERENCE"),"INVALID")'
        elif k in ("badsales", "badshort"):
            v = f'=IF(D{r}=0,"OK","REVIEW")'
        elif k == "cogs":
            v = (f'=IF(AND(ISNUMBER(D{r}),E{pos["chk1"]}="OK",E{pos["badsales"]}="OK",E{pos["badshort"]}="OK"),"OK","NOT READY")')
        else:
            v = f'=IF(ISNUMBER(D{r}),"OK","INVALID")'
        vc = ws.cell(r, 5, v)
        vc.font, vc.border = F_CALC, THIN
    letter = "E"
    ws.conditional_formatting.add(
        f"E{r0}:E{r0+len(lines)-1}",
        FormulaRule(formula=[f'AND(E{r0}<>"",E{r0}<>"OK")'], fill=FILL_RED))
    ws.column_dimensions["B"].width = max(ws.column_dimensions["B"].width or 0, 50)
    return r0 + len(lines) + 1, pos


def build():
    wb = Workbook()
    wb.active.title = "Start Here"
    for name in SHEET_ORDER[1:]:
        wb.create_sheet(name)
    define_tables()
    # placement: sheet -> ordered table keys, start row
    plan = {
        "Ingredients Master": (["mat", "price"], 6),
        "Material Unit Cost": (["muc_a", "muc_b"], 9),
        "Recipe Register": (["rr"], 6),
        "Recipe Composition": (["rc"], 6),
        "Recipe Cost": (["rl", "rcost"], 6),
        "Product and SKU Master": (["prd", "sku", "skc", "pkg"], 6),
        "Trading and Events Master": (["sup", "chn", "act", "pool"], 6),
        "Cost Drivers": (["lab", "mpool", "drv"], 6),
        "Production Plan": (["pp"], 6),
        "Sales Plan": (["sp"], 9),
        "Unit Production Cost": (["ua", "ub", "uc", "ud"], 21),
        "COGS": (["t0", "t1", "t2", "t3"], 9),
    }
    for sheet, (keys, top) in plan.items():
        for k in keys:
            top = TB[k].place(top)
    # fixed-cell anchors used in dropdown ranges / formulas were chosen assuming these layouts; assert them
    expect = {
        ("sup", "label"): ("F", 9, 13), ("mat", "label"): ("M", 9, 20),
        ("rr", "label"): ("L", 9, 16), ("prd", "label"): ("K", 9, 14), ("sku", "label"): ("H", 9, 14),
        ("chn", "label"): ("E", None, None), ("act", "label"): ("H", None, None),
    }
    # (validated dynamically below by printing the mapping)
    wsmap = {n: wb[n] for n in SHEET_ORDER}
    for sheet, (keys, _) in plan.items():
        ws = wsmap[sheet]
        meta = LAYER.get(sheet)
        sheet_header(ws, sheet, meta[0], meta[1])
        if sheet == "Material Unit Cost":
            muc_ctrl(ws)
        if sheet in ("Production Plan",):
            ws["B4"] = "Production for the COGS demo. Gross = units started; abnormal loss = gross units lost beyond the normal yield loss."
            ws["B4"].font = F_NOTE
        if sheet == "Sales Plan":
            ws["B4"] = "Requested vs approved"
            ws["B4"].font = F_SUB
            ws["B5"] = "Requested selling quantity = what customers ask for (demand). Approved forecast selling quantity = what management plans to fulfil and what drives production feasibility and COGS; it can never exceed requested."
            ws["B6"] = "Pick event, channel and SKU from dropdowns; IDs are retrieved to the right. The supply pool is found automatically when the event has exactly one pool; otherwise pick a pool."
            ws["B7"] = "Selling SKU is what the customer buys (single, box, set); physical products inside are defined in Product and SKU Master - Table C."
            for rr_ in (5, 6, 7):
                ws.cell(rr_, 2).font = F_NOTE
        if sheet == "Unit Production Cost":
            upc_block(ws)
            ws.column_dimensions["B"].width = 46
            ws["B19"] = "Tables below: A Standard gross UPC | B Forecast gross UPC | C Sellable-unit cost | D Packaging line costing. Yellow = ASSUMPTION retrieved from Cost Drivers."
            ws["B19"].font = F_NOTE
        if sheet == "COGS":
            simple_header_ctrl(ws)
            ws["B7"] = "Reporting month is chosen on Start Here. Production and sales are matched at month level (monthly approximation); daily pool feasibility is NOT EVALUATED in this prototype."
            ws["B7"].font = F_NOTE
        for k in keys:
            write_table(ws, TB[k])
        ws.sheet_properties.tabColor = TAB_COLORS[sheet]
        ws.freeze_panes = None
    # COGS table 4
    ws = wsmap["COGS"]
    nxt, pos = cogs_t4(ws, TB["t3"].r1 + 3)
    ws.column_dimensions["B"].width = 50
    ws.column_dimensions["C"].width = 48
    build_lists(wb)
    start_here(wb)
    id_dictionary(wb)
    for n in SHEET_ORDER:
        wb[n].sheet_properties.tabColor = TAB_COLORS[n]
    wb.calculation.fullCalcOnLoad = True
    out = ROOT / OUT_NAME
    wb.save(out)
    return out, pos


def main():
    out, pos = build()
    print("Wrote", out)
    for k, t in TB.items():
        print(f"{k:8s} {t.sheet:28s} rows {t.r0}-{t.r1}  cols {t.letter[t.cols[0].key]}-{t.letter[t.cols[-1].key]}")
    print("COGS T4 rows:", pos)


if __name__ == "__main__":
    main()
