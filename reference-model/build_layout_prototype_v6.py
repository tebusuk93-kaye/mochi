#!/usr/bin/env python3
"""Atelier Mochi - Layout Prototype v6: expandable tables, active-only dropdowns, versioned recipes.

ILLUSTRATIVE layout acceptance only. Not a financial engine. No migration of the 41-sheet V2 model.
Changes against v5 (owner brief layout-prototype-v6-brief.md); v5 direction preserved, bounded corrections only:
  * REMOVE compacted Active Rank / ID List columns from every business master (they put another record's ID
    on a deactivated row and violate One Row, One Record). Dropdowns point at the master ID column directly;
    eligibility (Active, type) is enforced by Validation, never by a compacted list inside the master.
  * Recipe Register is SPLIT into Recipe Master (one row per Recipe ID: name, type, output unit, status) +
    Recipe Version Register (one row per version: batch output, dates, scenario, status) + Recipe Composition
    (unchanged role: one row per version + input). Names and invariant attributes are retrieved from Master.
  * CALC tables keep the same approved capacities as v5 and are pre-filled with formulas for every spare row.
    Adding a DATA record inside capacity needs no CALC edit. Coverage Check becomes overflow detection
    (CAPACITY EXCEEDED) when a source has more records than its calculation table can cover. Capacities are
    not raised.
  * Structured references, type-dependent dropdowns, Category/Unit/Calendar masters, versioned composition,
    nesting protection and Coverage Check are preserved.
Framework and DEMO data are reused from v5 (itself built on v3/v4).
Colours: INPUT #0000FF, cross-sheet LINK (retrieval) #008000, local CALC #000000.
Lookups use INDEX/MATCH (verifiable in LibreOffice 24.2; V2 engine uses XLOOKUP).
"""
from __future__ import annotations

import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableFormula, TableStyleInfo

import build_layout_prototype_v3 as V3
from build_layout_prototype_v3 import (  # noqa: F401
    CLASS_TAB, F_NAV, TB, Tbl, dvlist, L, lk,
)
from build_layout_prototype_v2 import (  # noqa: F401
    D, DV_DATE, DV_POS, DV_PRICE, DV_QTY, DV_YIELD, F_NOTE, F_TITLE, FAR, FEB, JAN,
    FILL_AMBER, FILL_ASSUME, FILL_GROUP, FILL_HDR, FILL_RED, F_CALC, F_HDR, F_INPUT, F_LINK, F_META, F_UNIT, THIN,
)

ROOT = Path(__file__).resolve().parent
OUT_NAME = "Atelier_Mochi_Layout_Prototype_v6.xlsx"

CT_SCEN, CT_ASOF, CT_START, CT_REP, CT_KEY = "Ctl_Scenario", "Ctl_AsOf", "Ctl_Start", "Ctl_RepMonth", "Ctl_RepKey"
CT_HOR, CT_FY = "Ctl_Horizon", "Ctl_FYStart"
FONTS = V3.FONTS


# ---------------------------------------------------------------- structured-reference helpers
def hd(t, k):
    for col in TB[t].cols:
        if col.key == k:
            return col.header
    raise KeyError((t, k))


def rg(t, k):
    """Whole data column of a table (expands with the table)."""
    return f"{TB[t].name}[[{hd(t, k)}]]"


def c(t, k, r=None):
    """Same-row cell of a table column (r is ignored: formulas are uniform per column)."""
    return f"{TB[t].name}[[#This Row],[{hd(t, k)}]]"


def hcell(t, k):
    return f"{TB[t].name}[[#Headers],[{hd(t, k)}]]"


def upto(t, k):
    """Range from the header cell to the current row (running counts)."""
    return f"{hcell(t, k)}:{c(t, k)}"


def pos(t):
    """1-based position of the current row inside its own table."""
    return f"ROW()-ROW({hcell(t, TB[t].cols[0].key)})"


def src(t_self, t_src, k, r=None):
    """Positional mirror: row i of this table shows row i of the source table."""
    return f'IFERROR(INDEX({rg(t_src, k)},{pos(t_self)}),"")'


def W(t, idk, r, inner):
    return f'=IF({c(t, idk)}="","",{inner})'


# ---------------------------------------------------------------- column classes
C_MAN = "Manual business input"
C_DD = "Controlled dropdown input"
C_RET = "Cross-sheet retrieval"
C_LOC = "Local calculation"
C_DER = "Automatically derived classification"
C_VAL = "Validation result"
C_STAT = "Static structural data"
CLASSES = [C_MAN, C_DD, C_RET, C_LOC, C_DER, C_VAL, C_STAT]


class Col(V3.Col):
    def __init__(self, *a, cls=None, **k):
        super().__init__(*a, **k)
        self.cls = cls


def col_class(col):
    if col.cls:
        return col.cls
    if col.kind == "INPUT":
        return C_DD if (col.dv and col.dv.get("type") == "list") else C_MAN
    if col.kind == "LINK":
        return C_RET
    if col.kind == "META":
        return C_STAT
    return C_VAL if col.key == "val" else C_LOC


# ---------------------------------------------------------------- data (illustrative DEMO values)
ID_MAP_OLD_TO_NEW = {
    "SUP-001": "SUP-HANA", "SUP-002": "SUP-PKGDEPOT",
    "MAT-001": "MAT-RICEFLOUR", "MAT-002": "MAT-SUGAR", "MAT-003": "MAT-WHITEBEAN", "MAT-004": "MAT-STRAWBERRY",
    "MAT-005": "MAT-MATCHA", "MAT-006": "MAT-SENCHA", "MAT-007": "MAT-WATER", "MAT-008": "MAT-BLACKSESAME",
    "MAT-009": "MAT-WRAPPER", "MAT-010": "MAT-GIFTBOX4", "MAT-011": "MAT-TEACUP",
    "RCP-001": "RCP-MOCHISKIN", "RCP-002": "RCP-WHITEBEAN", "RCP-003": "RCP-STRAWBERRY", "RCP-004": "RCP-MATCHA",
    "RCP-005": "RCP-SENCHA",
    "PRD-001": "PRD-STRAWBERRY", "PRD-002": "PRD-MATCHA", "PRD-003": "PRD-SENCHA",
    "SKU-001": "SKU-STRAWBERRY1", "SKU-002": "SKU-MATCHA1", "SKU-003": "SKU-BOX4", "SKU-004": "SKU-SENCHACUP",
    "ACT-001": "ACT-OPENING", "ACT-002": "ACT-BLOSSOM", "ACT-003": "ACT-WHOLESALE",
    "POOL-001": "POOL-OPENING-JAN", "POOL-002": "POOL-BLOSSOM-D1", "POOL-003": "POOL-BLOSSOM-D2",
    "POOL-004": "POOL-WHOLESALE-JAN", "LAB-001": "LAB-BAKER",
    "CH-RETAIL": "CH-RETAIL", "CH-WHOLESALE": "CH-WHOLESALE", "CH-ONLINE": "CH-ONLINE",
}

# Category Master audit (v5). Only categories that the owner may legitimately extend or relabel stay in the
# Category Master. FIXED-POLICY lists are referenced by literal in formulas, so they are inline dropdown lists
# (single documented definition per use) and are not editable categories. DERIVED values are never listed.
CATS = [
    ("Production Method", [("Batch", "Made in batches"), ("Continuous", "Made continuously"), ("Made to order", "Made when ordered")]),
    ("Inventory Policy", [("Same-day dispose", "Unsold units are disposed the same day"),
                          ("Store", "Unsold units are stored"), ("Made to order", "No finished stock")]),
    ("Scenario", [("Base", "Base case"), ("Upside", "Upside case"), ("Downside", "Downside case")]),
    ("Data Status", [("DEMO", "Illustrative demo value"), ("Confirmed", "Confirmed by the owner"), ("Estimate", "Estimate to be confirmed")]),
    ("Pool Granularity", [("Day", "One supply pool for one selling day"), ("Month (approximation)", "One labelled monthly approximation")]),
    ("Activity Type", [("Pop-up", "Pop-up event"), ("Market", "Market event"), ("Wholesale", "Standing wholesale activity"),
                       ("Online", "Online activity")]),
]
# Fixed-policy value lists (inline dropdowns). value -> how formulas depend on it.
FIXED_LISTS = {
    "Material Type": ["Ingredient", "Packaging", "Consumable"],
    "Recipe Type": ["Component", "Finished Product"],
    "Input Type": ["Ingredient", "Component Recipe"],
    "Target Type": ["Physical Product", "Selling SKU"],
    "Status": ["Active", "Inactive"],
    "Measurement Dimension": ["Mass", "Volume", "Count", "Package"],
}
# category -> (classification, v4 location, v5 treatment, reason)
CAT_AUDIT = [
    ("Material Type", "FIXED POLICY", "Category Master", "Inline dropdown list", 'Formulas test "Ingredient" and "Packaging" literally; adding a value would not change any calculation'),
    ("Recipe Type", "FIXED POLICY", "Category Master", "Inline dropdown list", 'Formulas test "Component" and "Finished Product" literally'),
    ("Input Type", "FIXED POLICY", "Category Master", "Inline dropdown list", 'Formulas test "Ingredient" and "Component Recipe" literally; drives the type-dependent Input ID list'),
    ("Target Type", "FIXED POLICY", "Category Master", "Inline dropdown list", 'Formulas test "Physical Product" and "Selling SKU" literally; drives the type-dependent Target ID list'),
    ("Status", "FIXED POLICY", "Category Master", "Inline dropdown list", 'Every active/inactive test uses "Active" literally'),
    ("Measurement Dimension", "FIXED POLICY", "Category Master", "Inline dropdown list", 'Validation tests the "Package" dimension literally'),
    ("Packaging Stage", "DERIVED", "Category Master", "Removed (derived column)", "Value is calculated from Target Type in Packaging Composition; listing it duplicated the rule"),
    ("Consumption Driver", "DERIVED", "Category Master", "Removed (derived column)", "Value is calculated from Target Type in Packaging Composition; listing it duplicated the rule"),
    ("SKU Type", "DERIVED", "Category Master", "Removed (derived column)", "Single / Bundle is calculated from the SKU composition quantity"),
    ("Production Method", "USER-SELECTABLE", "Category Master", "Kept", "Descriptive classification; no formula depends on a value"),
    ("Inventory Policy", "USER-SELECTABLE", "Category Master", "Kept", "Descriptive classification in this prototype; no formula depends on a value"),
    ("Scenario", "USER-SELECTABLE", "Category Master", "Kept", "Owner may add scenarios; formulas compare to the control, never to a literal"),
    ("Data Status", "USER-SELECTABLE", "Category Master", "Kept", "Descriptive label; no formula depends on a value"),
    ("Pool Granularity", "USER-SELECTABLE", "Category Master", "Kept", "Descriptive label; no formula depends on a value"),
    ("Activity Type", "USER-SELECTABLE", "Category Master", "Kept", "Descriptive classification; no formula depends on a value"),
]
CAT_NAME = {cat: "Cat_" + re.sub(r"\W", "", cat) for cat, _ in CATS}

UNITS_V4 = [("g", "Mass", "g", 1), ("kg", "Mass", "g", 1000), ("ml", "Volume", "ml", 1), ("L", "Volume", "ml", 1000),
            ("piece", "Count", "piece", 1), ("cup", "Count", "cup", 1),
            ("box", "Package", None, None), ("pack", "Package", None, None), ("case", "Package", None, None),
            ("tin", "Package", None, None), ("bag", "Package", None, None), ("sleeve", "Package", None, None)]

SUPPLIERS_V4 = [("Hana Wholesale Foods", "SUP-HANA"), ("Packaging Depot Toronto", "SUP-PKGDEPOT")]
CHANNELS_V4 = [("Retail counter", "CH-RETAIL"), ("Wholesale and cafes", "CH-WHOLESALE"), ("Online pre-order", "CH-ONLINE")]
ACTS_V4 = [("Opening weekend pop-up", "ACT-OPENING", "Pop-up", D(2026, 1, 9), D(2026, 1, 11)),
           ("Cherry blossom market (2 days)", "ACT-BLOSSOM", "Market", D(2026, 2, 21), D(2026, 2, 22)),
           ("Wholesale and cafe orders", "ACT-WHOLESALE", "Wholesale", D(2026, 1, 1), D(2026, 1, 31))]
POOLS_V4 = [("Opening weekend - January 2026 (monthly approximation)", "POOL-OPENING-JAN", "ACT-OPENING", "Month (approximation)", D(2026, 1, 1)),
            ("Cherry blossom market - Day 1 (Sat)", "POOL-BLOSSOM-D1", "ACT-BLOSSOM", "Day", D(2026, 2, 21)),
            ("Cherry blossom market - Day 2 (Sun)", "POOL-BLOSSOM-D2", "ACT-BLOSSOM", "Day", D(2026, 2, 22)),
            ("Wholesale - January 2026 (monthly approximation)", "POOL-WHOLESALE-JAN", "ACT-WHOLESALE", "Month (approximation)", D(2026, 1, 1))]
# name, id, type, purchase unit, package content qty, package content unit, yield, supplier id
MATS_V4 = [
    ("Glutinous rice flour", "MAT-RICEFLOUR", "Ingredient", "kg", None, None, 1.0, "SUP-HANA"),
    ("Granulated sugar", "MAT-SUGAR", "Ingredient", "kg", None, None, 1.0, "SUP-HANA"),
    ("White bean paste powder", "MAT-WHITEBEAN", "Ingredient", "kg", None, None, 1.0, "SUP-HANA"),
    ("Strawberry", "MAT-STRAWBERRY", "Ingredient", "box", 12, "piece", 0.9, "SUP-HANA"),
    ("Matcha powder", "MAT-MATCHA", "Ingredient", "tin", 100, "g", 1.0, "SUP-HANA"),
    ("Sencha leaf", "MAT-SENCHA", "Ingredient", "bag", 500, "g", 1.0, "SUP-HANA"),
    ("Filtered water", "MAT-WATER", "Ingredient", "L", None, None, 1.0, "SUP-HANA"),
    ("Black sesame paste", "MAT-BLACKSESAME", "Ingredient", "tin", 200, "g", 1.0, "SUP-HANA"),
    ("Individual wrapper", "MAT-WRAPPER", "Packaging", "pack", 100, "piece", 1.0, "SUP-PKGDEPOT"),
    ("Four-piece gift box", "MAT-GIFTBOX4", "Packaging", "case", 50, "piece", 1.0, "SUP-PKGDEPOT"),
    ("Paper tea cup", "MAT-TEACUP", "Packaging", "sleeve", 50, "piece", 1.0, "SUP-PKGDEPOT"),
]
# material id, supplier id, quantity, price, from, to
PRICES_V4 = [
    ("MAT-RICEFLOUR", "SUP-HANA", 5, 22.5, D(2026, 1, 1), FAR), ("MAT-RICEFLOUR", "SUP-HANA", 5, 19.0, D(2024, 1, 1), D(2025, 12, 31)),
    ("MAT-SUGAR", "SUP-HANA", 10, 18.0, D(2026, 1, 1), FAR), ("MAT-WHITEBEAN", "SUP-HANA", 2, 28.0, D(2026, 1, 1), FAR),
    ("MAT-STRAWBERRY", "SUP-HANA", 1, 9.6, D(2026, 1, 1), FAR), ("MAT-MATCHA", "SUP-HANA", 1, 18.0, D(2026, 1, 1), FAR),
    ("MAT-SENCHA", "SUP-HANA", 1, 25.0, D(2026, 1, 1), FAR), ("MAT-WATER", "SUP-HANA", 20, 0, D(2026, 1, 1), FAR),
    ("MAT-BLACKSESAME", "SUP-HANA", 1, None, D(2026, 1, 1), FAR), ("MAT-WRAPPER", "SUP-PKGDEPOT", 1, 8.0, D(2026, 1, 1), FAR),
    ("MAT-GIFTBOX4", "SUP-PKGDEPOT", 1, 40.0, D(2026, 1, 1), FAR), ("MAT-TEACUP", "SUP-PKGDEPOT", 1, 9.0, D(2026, 1, 1), FAR),
]
# name, id, version, type, batch qty, unit, effective from, effective to
RECIPES_V5 = [("Mochi skin", "RCP-MOCHISKIN", "v1", "Component", 10, "piece", D(2026, 1, 1), D(2026, 6, 30)),
              ("Mochi skin", "RCP-MOCHISKIN", "v2", "Component", 10, "piece", D(2026, 7, 1), FAR),
              ("White bean paste filling", "RCP-WHITEBEAN", "v1", "Component", 10, "piece", D(2026, 1, 1), FAR),
              ("Strawberry daifuku", "RCP-STRAWBERRY", "v1", "Finished Product", 10, "piece", D(2026, 1, 1), FAR),
              ("Matcha daifuku", "RCP-MATCHA", "v1", "Finished Product", 10, "piece", D(2026, 1, 1), FAR),
              ("Sencha tea cup", "RCP-SENCHA", "v1", "Finished Product", 10, "cup", D(2026, 1, 1), FAR)]
# parent version key, input type, input id, qty, unit
COMP_V5 = [
    ("RCP-MOCHISKIN/v1", "Ingredient", "MAT-RICEFLOUR", 120, "g"), ("RCP-MOCHISKIN/v1", "Ingredient", "MAT-SUGAR", 0.04, "kg"),
    ("RCP-MOCHISKIN/v1", "Ingredient", "MAT-WATER", 0.1, "L"),
    ("RCP-MOCHISKIN/v2", "Ingredient", "MAT-RICEFLOUR", 120, "g"), ("RCP-MOCHISKIN/v2", "Ingredient", "MAT-SUGAR", 0.05, "kg"),
    ("RCP-MOCHISKIN/v2", "Ingredient", "MAT-WATER", 0.1, "L"),
    ("RCP-WHITEBEAN/v1", "Ingredient", "MAT-WHITEBEAN", 150, "g"), ("RCP-WHITEBEAN/v1", "Ingredient", "MAT-SUGAR", 0.05, "kg"),
    ("RCP-STRAWBERRY/v1", "Component Recipe", "RCP-MOCHISKIN", 10, "piece"),
    ("RCP-STRAWBERRY/v1", "Component Recipe", "RCP-WHITEBEAN", 10, "piece"),
    ("RCP-STRAWBERRY/v1", "Ingredient", "MAT-STRAWBERRY", 10, "piece"),
    ("RCP-MATCHA/v1", "Component Recipe", "RCP-MOCHISKIN", 10, "piece"),
    ("RCP-MATCHA/v1", "Component Recipe", "RCP-WHITEBEAN", 10, "piece"),
    ("RCP-MATCHA/v1", "Ingredient", "MAT-MATCHA", 8, "g"),
    ("RCP-SENCHA/v1", "Ingredient", "MAT-SENCHA", 20, "g"), ("RCP-SENCHA/v1", "Ingredient", "MAT-WATER", 2, "L"),
]
PRODUCTS_V4 = [("Strawberry daifuku", "PRD-STRAWBERRY", "RCP-STRAWBERRY", 0.95),
               ("Matcha daifuku", "PRD-MATCHA", "RCP-MATCHA", 0.95), ("Sencha tea cup", "PRD-SENCHA", "RCP-SENCHA", 1.0)]
SKUS_V4 = [("Strawberry daifuku - single", "SKU-STRAWBERRY1", "piece"), ("Matcha daifuku - single", "SKU-MATCHA1", "piece"),
           ("Four-piece daifuku box (2 strawberry + 2 matcha)", "SKU-BOX4", "box"), ("Sencha tea - cup", "SKU-SENCHACUP", "cup")]
SKUC_V4 = [("SKU-STRAWBERRY1", "PRD-STRAWBERRY", 1), ("SKU-MATCHA1", "PRD-MATCHA", 1), ("SKU-BOX4", "PRD-STRAWBERRY", 2),
           ("SKU-BOX4", "PRD-MATCHA", 2), ("SKU-SENCHACUP", "PRD-SENCHA", 1)]
PKG_V4 = [("Physical Product", "PRD-STRAWBERRY", "MAT-WRAPPER", 1, "piece"), ("Physical Product", "PRD-MATCHA", "MAT-WRAPPER", 1, "piece"),
          ("Physical Product", "PRD-SENCHA", "MAT-TEACUP", 1, "piece"), ("Selling SKU", "SKU-BOX4", "MAT-GIFTBOX4", 1, "piece")]
LABOUR_V4 = [("Production baker", "LAB-BAKER", 20.0, 0.2), ("Sales staff", "LAB-SALES", 18.0, 0.2)]

ID_PREFIX = {"sup": "SUP-", "chn": "CH-", "act": "ACT-", "pool": "POOL-", "mat": "MAT-", "rm": "RCP-", "rv": "RCP-", "prd": "PRD-",
             "sku": "SKU-", "lab": "LAB-"}
# ---------------------------------------------------------------- column helpers
def uf(cell):
    return f'IFERROR(INDEX({rg("uni","factor")},MATCH({cell},{rg("uni","unit")},0)),"NOT FOUND")'


def ub_(cell):
    m = f'MATCH({cell},{rg("uni","unit")},0)'
    return f'IFERROR(IF(INDEX({rg("uni","base")},{m})="","",INDEX({rg("uni","base")},{m})),"NOT FOUND")'


def ud_(cell):
    return f'IFERROR(INDEX({rg("uni","dim")},MATCH({cell},{rg("uni","unit")},0)),"NOT FOUND")'


def inline(items):
    return dvlist('"' + ",".join(items) + '"', "Select", "Pick a value.")


def cat_dd(category):
    return dvlist(CAT_NAME[category], category, f"Pick a value of category '{category}' (defined in Category Master).")


def fixed_dd(name):
    return dvlist('"' + ",".join(FIXED_LISTS[name]) + '"', name, f"Pick a {name.lower()} (fixed policy list; formulas depend on these exact values).")


def id_dd(rng_name, what):
    return dvlist(rng_name, f"{what} ID", f"Select the ID of an existing {what} record. Eligibility (Active, type) is checked by Validation; the name is retrieved automatically.")


def if_dd(typecol, v1, rng1, rng2, what):
    return dict(type="list", formula1=lambda T: f'IF(${T.letter[typecol]}{T.r0}="{v1}",{rng1},{rng2})',
                title=f"{what} ID", msg=f"The list depends on the type chosen in the same row (full master ID list). Eligibility is checked by Validation; the name is retrieved automatically.")


def status_col(t, g="Control", w=10):
    return Col("status", "Active status", "INPUT", w, "enum", g, dv=fixed_dd("Status"))


def name_col(w=30, g="Identification", hdr="Name"):
    return Col("name", hdr, "INPUT", w, "text (may change)", g)


def id_col(hdr, w=22, g="Identification"):
    return Col("id", hdr, "INPUT", w, "stable ID (never changes)", g)


def get(t, key, hdr, idkey, master, attr, g, w=30, unit="text", fmt=None, cls=None):
    return Col(key, hdr, "LINK", w, unit, g, fmt=fmt, cls=cls,
               f=lambda r: W(t, idkey, r, lk(rg(master, attr), rg(master, "id"), c(t, idkey))))


def a(k, w, hdr, unit, kind, g, f, fmt=None, cls=None):
    return Col(k, hdr, kind, w, unit, g, fmt=fmt, f=f, cls=cls)


# derived dropdown-support lists: name -> (table, ID list column, rank column)
ELIG: dict = {}
SUPPORT_GROUP = "Dropdown support (derived)"


def lit(v):
    return f'"{v}"' if isinstance(v, str) else str(v)


def elig_cols(t, tag, label, conds, nonblank="id", listkey="id", name=None):
    """Rank + ID-list columns for one eligible set.

    Rank = running count of eligible rows (header..this row); ID List row k = ID of the row whose Rank is k.
    The dropdown name covers rows 1..COUNT(Rank) of the list column, so inactive and blank rows never appear.
    """
    rk, ls = f"rk_{tag}", f"ls_{tag}"

    def rank(r):
        tests = [f'{c(t, nonblank)}<>""'] + [f'{c(t, k)}={lit(v)}' for k, v in conds]
        counts = [f'{upto(t, nonblank)},"<>"'] + [f'{upto(t, k)},{lit(v)}' for k, v in conds]
        return f'=IF(AND({",".join(tests)}),COUNTIFS({",".join(counts)}),"")'

    def lst(r):
        return f'=IFERROR(INDEX({rg(t, listkey)},MATCH({pos(t)},{rg(t, rk)},0)),"")'

    if name:
        ELIG[name] = (t, ls, rk)
    return [
        Col(rk, f"{label} Rank", "CALC", 9, "k-th eligible row", SUPPORT_GROUP, cls=C_DER, f=rank),
        Col(ls, f"{label} ID List", "CALC", 20, "dropdown source", SUPPORT_GROUP, cls=C_DER, f=lst),
    ]


def mval(t, prefix, checks=(), ukey=None, udup="DUPLICATE ID"):
    """Standard master validation: missing / duplicate / format first, then entity-specific checks, else OK."""
    def f(r):
        i, n = c(t, "id"), c(t, "name")
        inner = '"OK"'
        for cond, txt in reversed([ck(r) for ck in checks]):
            inner = f'IF({cond},"{txt}",{inner})'
        if ukey:
            dup = f'AND({c(t, ukey)}<>"",COUNTIF({rg(t, ukey)},{c(t, ukey)})>1)'
        else:
            dup = f'COUNTIF({rg(t, "id")},{i})>1'
        return (f'=IF(AND({i}="",{n}=""),"",IF({i}="","MISSING ID",IF({dup},"{udup}",'
                f'IF(OR(LEFT({i},{len(prefix)})<>"{prefix}",NOT(EXACT({i},UPPER({i}))),ISNUMBER(FIND(" ",{i}))),"BAD ID FORMAT",'
                f'IF({n}="","MISSING NAME",{inner})))))')
    return Col("val", "Validation", "CALC", 24, "status", "Results", cf="val", f=f)


def blocking(x):
    return f'AND({x}<>"OK",LEFT({x},8)<>"INACTIVE")'


def inact(master, idcell):
    if master == "rm":
        return (f'AND({idcell}<>"",COUNTIF({rg("rm","id")},{idcell})>0,COUNTIFS({rg("rm","id")},{idcell},{rg("rm","status")},"Active")=0)')
    return (f'AND({idcell}<>"",IFERROR(INDEX({rg(master,"status")},MATCH({idcell},{rg(master,"id")},0)),"Active")<>"Active")')


def inact_chain(items):
    """Non-blocking INACTIVE flags, nested IF text that ends with "OK" (items = [(master, idcell, text)])."""
    out = '"OK"'
    for m, cell, txt in reversed(items):
        out = f'IF({inact(m, cell)},"{txt}",{out})'
    return out


def line_key(t, parts_cols, r):
    cells = [c(t, p) for p in parts_cols]
    cond = ",".join(f'{x}=""' for x in cells)
    return f'=IF(OR({cond}),"",' + '&"/"&'.join(cells) + ")"


# ---------------------------------------------------------------- table definitions
def define_tables():
    T = TB
    ELIG.clear()
    cat_rows = [dict(cat=cat, value=v, desc=d) for cat, items in CATS for v, d in items]
    T["cat"] = Tbl("cat", "Category Master", "tblCategoryMaster", [
        Col("cat", "Category", "INPUT", 24, "text", "Category value"),
        Col("value", "Allowed Value", "INPUT", 26, "text", "Category value"),
        Col("desc", "Description", "INPUT", 62, "text", "Category value"),
        Col("first", "First Row of Category", "CALC", 12, "position", "Block check (derived)", cls=C_DER,
            f=lambda r: f'=IF({c("cat","cat")}="","",MATCH({c("cat","cat")},{rg("cat","cat")},0))'),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (f'=IF(AND({c("cat","cat")}="",{c("cat","value")}=""),"",IF(OR({c("cat","cat")}="",{c("cat","value")}=""),"INCOMPLETE",'
                         f'IF(COUNTIFS({rg("cat","cat")},{c("cat","cat")},{rg("cat","value")},{c("cat","value")})>1,"DUPLICATE VALUE",'
                         f'IF(OR({pos("cat")}<{c("cat","first")},{pos("cat")}>={c("cat","first")}+COUNTIF({rg("cat","cat")},{c("cat","cat")})),"CATEGORY BLOCK SPLIT","OK"))))')),
    ], len(cat_rows) + 4, cat_rows)
    T["uni"] = Tbl("uni", "Unit Conversion Master", "tblUnitConversion", [
        Col("unit", "Unit", "INPUT", 12, "text", "Unit"),
        Col("dim", "Measurement Dimension", "INPUT", 18, "enum", "Unit", dv=fixed_dd("Measurement Dimension")),
        Col("base", "Base Unit", "INPUT", 12, "unit of the dimension (blank for Package)", "Conversion"),
        Col("factor", "Conversion Factor", "INPUT", 14, "base units per unit (blank for Package)", "Conversion", fmt="#,##0.####"),
        Col("val", "Validation", "CALC", 34, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("uni","unit",r)}="","",IF(COUNTIF({rg("uni","unit")},{c("uni","unit",r)})>1,"DUPLICATE UNIT",'
                f'IF({c("uni","dim",r)}="Package",IF(OR({c("uni","base",r)}<>"",{c("uni","factor",r)}<>""),"PACKAGE HAS NO UNIVERSAL FACTOR","OK"),'
                f'IF(OR(NOT(ISNUMBER({c("uni","factor",r)})),{c("uni","factor",r)}<=0),"INVALID FACTOR",'
                f'IF(COUNTIFS({rg("uni","unit")},{c("uni","base",r)},{rg("uni","dim")},{c("uni","dim",r)},{rg("uni","factor")},1)=0,'
                f'"BASE UNIT MUST BE A FACTOR-1 UNIT OF THE SAME DIMENSION","OK")))))')),
    ], 16, [dict(unit=u, dim=d, base=b, factor=f) for u, d, b, f in UNITS_V4])
    T["cal"] = Tbl("cal", "Forecast Calendar", "tblForecastCalendar", [
        Col("period", "Period Number", "CALC", 10, "1..36", "Period", f=lambda r: f'={pos("cal")}'),
        Col("month", "Forecast Month", "LINK", 16, "first of month", "Period", fmt="mmm yyyy",
            f=lambda r: f'=EDATE(DATE(YEAR({CT_START}),MONTH({CT_START}),1),{c("cal","period")}-1)'),
        Col("fy", "Fiscal Year", "CALC", 11, "year", "Period", fmt="0",
            f=lambda r: (f'=YEAR({c("cal","month")})+IF(AND({CT_FY}>1,MONTH({c("cal","month")})>={CT_FY}),1,0)')),
        Col("active", "Active Period", "CALC", 12, "Yes / No", "Period",
            f=lambda r: f'=IF({c("cal","period")}<={CT_HOR},"Yes","No")'),
    ], 36)

    # ------------------------------------------------ small masters
    T["sup"] = Tbl("sup", "Supplier Master", "tblSuppliers", [
        name_col(32, hdr="Supplier Name"), id_col("Supplier ID"), status_col("sup"),
        mval("sup", "SUP-"),
    ], 5, [dict(name=n, id=i, status="Active") for n, i in SUPPLIERS_V4])
    T["chn"] = Tbl("chn", "Sales Channel Master", "tblChannels", [
        name_col(30, hdr="Channel Name"), id_col("Channel ID"), status_col("chn"), mval("chn", "CH-"),
    ], 5, [dict(name=n, id=i, status="Active") for n, i in CHANNELS_V4])
    T["act"] = Tbl("act", "Activity Master", "tblActivities", [
        name_col(32, hdr="Event or Activity Name"), id_col("Activity ID"),
        Col("type", "Activity Type", "INPUT", 14, "enum", "Details", dv=cat_dd("Activity Type")),
        Col("start", "Start Date", "INPUT", 12, "date", "Dates", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("end", "End Date", "INPUT", 12, "date", "Dates", fmt="yyyy-mm-dd", dv=DV_DATE),
        status_col("act"),
        mval("act", "ACT-", [lambda r: (f'OR(NOT(ISNUMBER({c("act","start",r)})),NOT(ISNUMBER({c("act","end",r)})),{c("act","start",r)}>{c("act","end",r)})', "CHECK DATES")]),
    ], 5,
        [dict(name=n, id=i, type=t, start=s, end=e, status="Active") for n, i, t, s, e in ACTS_V4])
    T["pool"] = Tbl("pool", "Supply Pool Master", "tblSupplyPools", [
        name_col(54, hdr="Supply Pool Name"), id_col("Supply Pool ID"),
        Col("actid", "Activity ID", "INPUT", 20, "select ID", "Linked event", dv=id_dd("Rng_ActivityID", "activity")),
        get("pool", "actname", "Activity Name", "actid", "act", "name", "Linked event", 32),
        Col("gran", "Period Granularity", "INPUT", 20, "enum", "Period", dv=cat_dd("Pool Granularity")),
        Col("date", "Pool Date or Month", "INPUT", 12, "date", "Period", fmt="yyyy-mm-dd", dv=DV_DATE),
        status_col("pool"),
        mval("pool", "POOL-", [lambda r: (f'{c("pool","actname",r)}="NOT FOUND"', "ACTIVITY NOT FOUND"),
                                  lambda r: (inact("act", c("pool","actid",r)), "INACTIVE ACTIVITY")]),
    ], 8, [dict(name=n, id=i, actid=a_, gran=g, date=d, status="Active") for n, i, a_, g, d in POOLS_V4])
    T["lab"] = Tbl("lab", "Labour Master", "tblLabourRoles", [
        name_col(28, hdr="Labour Role Name"), id_col("Labour ID"),
        Col("wage", "Base Wage", "INPUT", 12, "CAD / paid hour", "Rate", fmt="#,##0.00", assume=True, dv=DV_POS),
        Col("burden", "Employer Burden", "INPUT", 12, "% of base wage", "Rate", fmt="0%", assume=True,
            dv=dict(type="decimal", operator="between", formula1="0", formula2="1", title="Employer burden", msg="Enter a fraction between 0 and 1 (0.2 = 20%).")),
        Col("loaded", "Loaded Wage", "CALC", 12, "CAD / paid hour", "Rate", fmt="#,##0.00", cls=C_DER,
            f=lambda r: f'=IF(AND({c("lab","wage",r)}="",{c("lab","burden",r)}=""),"",IF(AND(ISNUMBER({c("lab","wage",r)}),ISNUMBER({c("lab","burden",r)})),{c("lab","wage",r)}*(1+{c("lab","burden",r)}),"INVALID"))'),
        status_col("lab"),
        mval("lab", "LAB-", [lambda r: (f'NOT(ISNUMBER({c("lab","loaded",r)}))', "INVALID WAGE")]),
    ], 3, [dict(name=n, id=i, wage=w, burden=b, status="Active") for n, i, w, b in LABOUR_V4])

    # ------------------------------------------------ materials
    pdim = lambda r: ud_(c("mat", "pu", r))
    T["mat"] = Tbl("mat", "Ingredients Master", "tblMaterials", [
        name_col(28, hdr="Material Name"), id_col("Material ID"),
        Col("type", "Material Type", "INPUT", 13, "enum", "Identification", dv=fixed_dd("Material Type")),
        Col("pu", "Purchase Unit", "INPUT", 11, "unit", "Purchase unit and package content", dv=id_dd("Rng_Unit", "unit")),
        Col("pcq", "Package Content Quantity", "INPUT", 13, "only for package units", "Purchase unit and package content", fmt="#,##0.####", dv=DV_POS),
        Col("pcu", "Package Content Unit", "INPUT", 12, "only for package units", "Purchase unit and package content", dv=id_dd("Rng_Unit", "unit")),
        Col("bu", "Base Unit", "CALC", 10, "unit", "Derived base unit", cls=C_DER,
            f=lambda r: W("mat", "id", r, f'IF({pdim(r)}="Package",{ub_(c("mat","pcu",r))},{ub_(c("mat","pu",r))})')),
        Col("conv", "Base Units per Purchase Unit", "CALC", 14, "base units / purchase unit", "Derived base unit", fmt="#,##0.####", cls=C_DER,
            f=lambda r: W("mat", "id", r, (
                f'IF({pdim(r)}="Package",IF(AND(ISNUMBER({c("mat","pcq",r)}),ISNUMBER({uf(c("mat","pcu",r))})),'
                f'{c("mat","pcq",r)}*{uf(c("mat","pcu",r))},"INVALID"),{uf(c("mat","pu",r))})'))),
        Col("yield", "Usable Yield", "INPUT", 10, "% of base unit usable", "Yield and supplier", fmt="0%", assume=True, dv=DV_YIELD),
        Col("supid", "Default Supplier ID", "INPUT", 20, "select ID", "Yield and supplier", dv=id_dd("Rng_SupplierID", "supplier")),
        get("mat", "supname", "Default Supplier Name", "supid", "sup", "name", "Yield and supplier", 28),
        status_col("mat", "Control"),
        Col("dstatus", "Data Status", "INPUT", 11, "enum", "Control", dv=cat_dd("Data Status")),
        mval("mat", "MAT-", [
            lambda r: (f'ISNA(MATCH({c("mat","pu",r)},{rg("uni","unit")},0))', "PURCHASE UNIT NOT FOUND"),
            lambda r: (f'AND({pdim(r)}="Package",OR(NOT(ISNUMBER({c("mat","pcq",r)})),{c("mat","pcq",r)}<=0,{ud_(c("mat","pcu",r))}="NOT FOUND",{ud_(c("mat","pcu",r))}="Package"))', "PACKAGE CONTENT REQUIRED"),
            lambda r: (f'AND({pdim(r)}<>"Package",OR({c("mat","pcq",r)}<>"",{c("mat","pcu",r)}<>""))', "PACKAGE CONTENT NOT APPLICABLE"),
            lambda r: (f'OR(NOT(ISNUMBER({c("mat","conv",r)})),{c("mat","conv",r)}<=0)', "INVALID CONVERSION"),
            lambda r: (f'OR(NOT(ISNUMBER({c("mat","yield",r)})),{c("mat","yield",r)}<=0,{c("mat","yield",r)}>1)', "INVALID YIELD"),
            lambda r: (f'{c("mat","supid",r)}=""', "SELECT DEFAULT SUPPLIER"),
            lambda r: (f'{c("mat","supname",r)}="NOT FOUND"', "SUPPLIER NOT FOUND"),
            lambda r: (inact("sup", c("mat","supid",r)), "INACTIVE SUPPLIER"),
        ]),
    ], 14, [dict(name=n, id=i, type=t, pu=pu, pcq=pq, pcu=pcu, **{"yield": y}, supid=s, status="Active", dstatus="DEMO")
            for n, i, t, pu, pq, pcu, y, s in MATS_V4])

    T["price"] = Tbl("price", "Supplier Price Master", "tblPriceRecords", [
        Col("matid", "Material ID", "INPUT", 20, "select ID", "Material", dv=id_dd("Rng_MaterialID", "material")),
        get("price", "matname", "Material Name", "matid", "mat", "name", "Material", 26),
        Col("supid", "Supplier ID", "INPUT", 20, "select ID", "Supplier", dv=id_dd("Rng_SupplierID", "supplier")),
        get("price", "supname", "Supplier Name", "supid", "sup", "name", "Supplier", 26),
        Col("qty", "Purchase Quantity", "INPUT", 12, "purchase units", "Quantity and price", fmt="#,##0.####", dv=DV_POS),
        get("price", "pu", "Purchase Unit", "matid", "mat", "pu", "Quantity and price", 10, "unit"),
        Col("price", "Purchase Price", "INPUT", 12, "CAD (excl. recoverable tax)", "Quantity and price", fmt="#,##0.00", dv=DV_PRICE),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Effective dating", dv=cat_dd("Scenario")),
        Col("from", "Effective From", "INPUT", 12, "date", "Effective dating", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("to", "Effective To", "INPUT", 12, "date", "Effective dating", fmt="yyyy-mm-dd", dv=DV_DATE),
        status_col("price", "Effective dating"),
        Col("pkey", "Price Record Key", "CALC", 40, "material / supplier / scenario / from", "Derived key", cls=C_DER,
            f=lambda r: (f'=IF(OR({c("price","matid",r)}="",{c("price","supid",r)}="",{c("price","scen",r)}="",NOT(ISNUMBER({c("price","from",r)}))),"",'
                         f'{c("price","matid",r)}&"/"&{c("price","supid",r)}&"/"&{c("price","scen",r)}&"/"&TEXT({c("price","from",r)},"yyyy-mm-dd"))')),
        Col("val", "Validation", "CALC", 26, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF(AND({c("price","matid",r)}="",{c("price","supid",r)}=""),"",IF({c("price","pkey",r)}="","INCOMPLETE KEY",'
                f'IF(COUNTIF({rg("price","pkey")},{c("price","pkey",r)})>1,"DUPLICATE PRICE RECORD",'
                f'IF(OR({c("price","matname",r)}="NOT FOUND",{c("price","supname",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(NOT(ISNUMBER({c("price","qty",r)})),{c("price","qty",r)}<=0),"INVALID QUANTITY",'
                f'IF(OR(NOT(ISNUMBER({c("price","to",r)})),{c("price","from",r)}>{c("price","to",r)}),"CHECK DATES",{inact_chain([("mat", c("price","matid",r), "INACTIVE MATERIAL"), ("sup", c("price","supid",r), "INACTIVE SUPPLIER")])}))))))')),
    ], 14, [dict(matid=m, supid=s, qty=q, price=p, scen="Base", status="Active", **{"from": f, "to": t})
            for m, s, q, p, f, t in PRICES_V4])

    pa = "Retrieved from price master"
    mir = lambda k, fmt=None: (lambda r: f'=IF({c("muc_a","pkey",r)}="","",{src("muc_a","price",k,r)})')
    T["muc_a"] = Tbl("muc_a", "Price Applicability Calc", "tblPriceApplicability", [
        a("pkey", 40, "Price Record Key", "key", "LINK", pa, lambda r: f'=IF({src("muc_a","price","pkey",r)}="","",{src("muc_a","price","pkey",r)})'),
        a("matid", 18, "Material ID", "ID", "LINK", pa, mir("matid")),
        a("supid", 16, "Supplier ID", "ID", "LINK", pa, mir("supid")),
        a("qty", 12, "Purchase Quantity", "purchase units", "LINK", pa, mir("qty"), "#,##0.####"),
        a("price", 12, "Purchase Price", "CAD (blank = missing)", "LINK", pa,
          lambda r: f'=IF(OR({c("muc_a","pkey",r)}="",{src("muc_a","price","price",r)}=""),"",{src("muc_a","price","price",r)})', "#,##0.00"),
        a("scen", 10, "Scenario", "enum", "LINK", pa, mir("scen")),
        a("from", 12, "Effective From", "date", "LINK", pa, mir("from"), "yyyy-mm-dd"),
        a("to", 12, "Effective To", "date", "LINK", pa, mir("to"), "yyyy-mm-dd"),
        a("status", 10, "Active Status", "enum", "LINK", pa, mir("status")),
        a("dsup", 16, "Default Supplier ID of Material", "ID", "LINK", "Retrieved from material",
          lambda r: f'=IF({c("muc_a","pkey",r)}="","",{lk(rg("mat","supid"), rg("mat","id"), c("muc_a","matid",r))})'),
        a("dateok", 8, "Date OK", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","pkey",r)}="","",IF(AND(ISNUMBER({c("muc_a","from",r)}),ISNUMBER({c("muc_a","to",r)}),{CT_ASOF}>={c("muc_a","from",r)},{CT_ASOF}<={c("muc_a","to",r)}),1,0))'),
        a("scenok", 9, "Scenario OK", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","pkey",r)}="","",IF({c("muc_a","scen",r)}={CT_SCEN},1,0))'),
        a("actok", 9, "Active OK", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","pkey",r)}="","",IF({c("muc_a","status",r)}="Active",1,0))'),
        a("supok", 10, "Supplier OK", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","pkey",r)}="","",IF(AND({c("muc_a","supid",r)}<>"",{c("muc_a","supid",r)}={c("muc_a","dsup",r)}),1,0))'),
        a("app", 10, "Applicable", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","pkey",r)}="","",IF(AND({c("muc_a","dateok",r)}=1,{c("muc_a","scenok",r)}=1,{c("muc_a","actok",r)}=1,{c("muc_a","supok",r)}=1),1,0))'),
        a("appkey", 18, "Applicable Material ID", "ID or blank", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","app",r)}=1,{c("muc_a","matid",r)},"")'),
    ], 14)
    mm = lambda k: (lambda r: W("muc_b", "id", r, src("muc_b", "mat", k, r)))
    T["muc_b"] = Tbl("muc_b", "Material Unit Cost", "tblMaterialUnitCost", [
        a("name", 28, "Material Name", "text", "LINK", "Identification", lambda r: f'=IF({src("muc_b","mat","id",r)}="","",{src("muc_b","mat","name",r)})'),
        a("id", 18, "Material ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("muc_b","mat","id",r)}="","",{src("muc_b","mat","id",r)})'),
        a("mchk", 22, "Material Master Check", "status", "LINK", "Identification", mm("val")),
        a("pu", 10, "Purchase Unit", "unit", "LINK", "Units and yield", mm("pu")),
        a("bu", 10, "Base Unit", "unit", "LINK", "Units and yield", mm("bu")),
        a("conv", 14, "Base Units per Purchase Unit", "base / purchase", "LINK", "Units and yield", mm("conv"), "#,##0.####"),
        a("yield", 10, "Usable Yield", "%", "LINK", "Units and yield", mm("yield"), "0%"),
        a("cnt", 12, "Applicable Price Records", "count", "CALC", "Applicable price selection",
          lambda r: W("muc_b", "id", r, f'COUNTIF({rg("muc_a","appkey")},{c("muc_b","id",r)})')),
        a("idx", 12, "Applicable Row Position", "index", "CALC", "Applicable price selection",
          lambda r: W("muc_b", "id", r, f'IFERROR(MATCH({c("muc_b","id",r)},{rg("muc_a","appkey")},0),"")')),
        a("qty", 12, "Purchase Quantity", "purchase units", "CALC", "Applicable price selection",
          lambda r: f'=IF({c("muc_b","idx",r)}="","",INDEX({rg("muc_a","qty")},{c("muc_b","idx",r)}))', "#,##0.####"),
        a("price", 12, "Purchase Price", "CAD", "CALC", "Applicable price selection",
          lambda r: f'=IF({c("muc_b","idx",r)}="","",INDEX({rg("muc_a","price")},{c("muc_b","idx",r)}))', "#,##0.00"),
        Col("status", "Price status", "CALC", 18, "status", "Applicable price selection", cf="price",
            f=lambda r: (
                f'=IF({c("muc_b","id",r)}="","",IF({c("muc_b","cnt",r)}=0,"NO PRICE RECORD",'
                f'IF({c("muc_b","cnt",r)}>1,"AMBIGUOUS PRICE",IF(NOT(ISNUMBER({c("muc_b","price",r)})),"MISSING PRICE",'
                f'IF({c("muc_b","price",r)}=0,"CONFIRMED ZERO","OK")))))')),
        a("cp", 14, "Cost per purchase unit", "CAD / purchase unit", "CALC", "Unit cost chain",
          lambda r: (f'=IF({c("muc_b","id",r)}="","",IF(AND(OR({c("muc_b","mchk",r)}="OK",LEFT({c("muc_b","mchk",r)},8)="INACTIVE"),OR({c("muc_b","status",r)}="OK",{c("muc_b","status",r)}="CONFIRMED ZERO"),'
                     f'ISNUMBER({c("muc_b","qty",r)})),IF({c("muc_b","qty",r)}>0,{c("muc_b","price",r)}/{c("muc_b","qty",r)},"INVALID"),"INVALID"))'), "0.000000"),
        a("cb", 14, "Cost per base unit", "CAD / base unit", "CALC", "Unit cost chain",
          lambda r: f'=IF({c("muc_b","id",r)}="","",IF(AND(ISNUMBER({c("muc_b","cp",r)}),ISNUMBER({c("muc_b","conv",r)})),IF({c("muc_b","conv",r)}>0,{c("muc_b","cp",r)}/{c("muc_b","conv",r)},"INVALID"),"INVALID"))', "0.000000"),
        a("cu", 14, "Cost per usable base unit", "CAD / usable base unit", "CALC", "Unit cost chain",
          lambda r: f'=IF({c("muc_b","id",r)}="","",IF(AND(ISNUMBER({c("muc_b","cb",r)}),ISNUMBER({c("muc_b","yield",r)})),IF({c("muc_b","yield",r)}>0,{c("muc_b","cb",r)}/{c("muc_b","yield",r)},"INVALID"),"INVALID"))', "0.000000"),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",IF(ISNUMBER({c("muc_b","cu",r)}),"OK","INVALID"))'),
    ], 14)

    # ------------------------------------------------ recipes: Master (identity) + Version Register + Composition
    # Unique recipes for Master (invariant attrs once)
    RECIPES_MASTER = []
    seen = set()
    for n, i, v, t, q, u, f, e in RECIPES_V5:
        if i not in seen:
            seen.add(i)
            RECIPES_MASTER.append((n, i, t, u))

    T["rm"] = Tbl("rm", "Recipe Master", "tblRecipeMaster", [
        name_col(28, hdr="Recipe Name"), id_col("Recipe ID"),
        Col("type", "Recipe Type", "INPUT", 17, "enum", "Identification", dv=fixed_dd("Recipe Type")),
        Col("bunit", "Output Unit", "INPUT", 10, "unit", "Batch output", dv=id_dd("Rng_Unit", "unit")),
        status_col("rm", "Control"),
        mval("rm", "RCP-", [
            lambda r: (f'OR({ud_(c("rm","bunit"))}="NOT FOUND",{ud_(c("rm","bunit"))}="Package")', "OUTPUT UNIT MUST BE MEASURABLE"),
        ]),
    ], 8, [dict(name=n, id=i, type=t, bunit=u, status="Active") for n, i, t, u in RECIPES_MASTER])

    T["rv"] = Tbl("rv", "Recipe Version Register", "tblRecipeVersionRegister", [
        Col("id", "Recipe ID", "INPUT", 20, "stable ID (select from Recipe Master)", "Identification",
            dv=id_dd("Rng_RecipeID", "recipe")),
        Col("name", "Recipe Name", "LINK", 28, "text (from Recipe Master)", "Identification",
            f=lambda r: W("rv", "id", r, lk(rg("rm", "name"), rg("rm", "id"), c("rv", "id")))),
        Col("type", "Recipe Type", "LINK", 17, "enum (from Recipe Master)", "Identification",
            f=lambda r: W("rv", "id", r, lk(rg("rm", "type"), rg("rm", "id"), c("rv", "id")))),
        Col("bunit", "Output Unit", "LINK", 10, "unit (from Recipe Master)", "Batch output",
            f=lambda r: W("rv", "id", r, lk(rg("rm", "bunit"), rg("rm", "id"), c("rv", "id")))),
        Col("ver", "Recipe Version", "INPUT", 9, "text (new version = new row)", "Identification"),
        Col("bqty", "Batch Output Quantity", "INPUT", 12, "output units / batch", "Batch output", fmt="#,##0.####", dv=DV_POS),
        Col("from", "Effective From", "INPUT", 12, "date", "Version validity", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("to", "Effective To", "INPUT", 12, "date", "Version validity", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Version validity", dv=cat_dd("Scenario")),
        status_col("rv", "Version validity"),
        Col("vkey", "Recipe Version Key", "CALC", 22, "recipe ID / version", "Derived key", cls=C_DER,
            f=lambda r: f'=IF(OR({c("rv","id")}="",{c("rv","ver")}=""),"",{c("rv","id")}&"/"&{c("rv","ver")})'),
        Col("nov", "Overlapping Active Versions", "CALC", 11, "count", "Version validity", cls=C_DER,
            f=lambda r: (
                f'=IF(OR({c("rv","id")}="",{c("rv","status")}<>"Active"),0,'
                f'SUMPRODUCT(({rg("rv","id")}={c("rv","id")})*({rg("rv","scen")}={c("rv","scen")})*'
                f'({rg("rv","status")}="Active")*({rg("rv","from")}<={c("rv","to")})*({rg("rv","to")}>={c("rv","from")})))')),
        Col("val", "Validation", "CALC", 28, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF(AND({c("rv","id")}="",{c("rv","ver")}=""),"",'
                f'IF({c("rv","id")}="","MISSING ID",'
                f'IF({c("rv","name")}="NOT FOUND","RECIPE ID NOT IN MASTER",'
                f'IF({c("rv","ver")}="","MISSING VERSION",'
                f'IF(COUNTIF({rg("rv","vkey")},{c("rv","vkey")})>1,"DUPLICATE VERSION",'
                f'IF(OR(NOT(ISNUMBER({c("rv","bqty")})),{c("rv","bqty")}<=0),"INVALID BATCH OUTPUT",'
                f'IF(OR(NOT(ISNUMBER({c("rv","from")})),NOT(ISNUMBER({c("rv","to")})),{c("rv","from")}>{c("rv","to")}),"CHECK DATES",'
                f'IF({c("rv","nov")}>1,"OVERLAPPING VERSIONS","OK"))))))))')),
    ], 8, [dict(id=i, ver=v, bqty=q, scen="Base", status="Active", **{"from": f, "to": e})
           for n, i, v, t, q, u, f, e in RECIPES_V5])

    def cm(mat_attr, rm_attr):
        def f(r):
            if rm_attr == "status":
                comp = lk(rg("rm", "status"), rg("rm", "id"), c("rc", "iid"))
            else:
                comp = lk(rg("rm", rm_attr), rg("rm", "id"), c("rc", "iid"))
            return W("rc", "iid", r, (
                f'IF({c("rc","itype")}="Ingredient",{lk(rg("mat", mat_attr), rg("mat","id"), c("rc","iid"))},'
                f'IF({c("rc","itype")}="Component Recipe",{comp},"SELECT INPUT TYPE"))'))
        return f

    pk_v = lambda attr: (lambda r: W("rc", "parent", r, lk(rg("rv", attr), rg("rv", "vkey"), c("rc", "parent"))))
    pk_m = lambda attr: (lambda r: W("rc", "parent", r, lk(rg("rm", attr), rg("rm", "id"),
                                                           lk(rg("rv", "id"), rg("rv", "vkey"), c("rc", "parent")))))
    T["rc"] = Tbl("rc", "Recipe Composition", "tblRecipeComposition", [
        Col("parent", "Parent Recipe Version Key", "INPUT", 24, "select version key", "Parent recipe version", dv=id_dd("Rng_RecipeVersionKey", "recipe version")),
        Col("pid", "Parent Recipe ID", "LINK", 20, "ID", "Parent recipe version", f=pk_v("id")),
        Col("pver", "Parent Recipe Version", "LINK", 10, "text", "Parent recipe version", f=pk_v("ver")),
        Col("pname", "Parent Recipe Name", "LINK", 26, "text", "Parent recipe version", f=pk_m("name")),
        Col("ptype", "Parent Recipe Type", "LINK", 16, "enum", "Parent recipe version", f=pk_m("type")),
        Col("itype", "Input Type", "INPUT", 16, "enum", "Input", dv=fixed_dd("Input Type")),
        Col("iid", "Input ID", "INPUT", 20, "select ID (list depends on Input Type)", "Input",
            dv=if_dd("itype", "Ingredient", "Rng_MaterialID", "Rng_RecipeID", "input")),
        Col("iname", "Input Name", "LINK", 26, "text", "Input", f=cm("name", "name")),
        Col("ibase", "Input Base or Output Unit", "LINK", 12, "unit", "Input", f=cm("bu", "bunit")),
        Col("mtype", "Master Type of Input", "LINK", 16, "enum", "Input", f=cm("type", "type")),
        Col("istat", "Input Active Status", "CALC", 11, "enum", "Input", f=cm("status", "status")),
        Col("qty", "Quantity", "INPUT", 12, "in unit chosen", "Quantity", fmt="#,##0.####", dv=DV_POS),
        Col("unit", "Unit", "INPUT", 9, "unit", "Quantity", dv=id_dd("Rng_Unit", "unit")),
        a("ubase", 10, "Base Unit of Chosen Unit", "unit", "LINK", "Unit conversion (retrieve then calculate)",
          lambda r: W("rc", "unit", r, ub_(c("rc", "unit")))),
        a("ibbase", 10, "Base Unit of Input Unit", "unit", "LINK", "Unit conversion (retrieve then calculate)",
          lambda r: W("rc", "ibase", r, ub_(c("rc", "ibase")))),
        a("ufac", 10, "Factor of Chosen Unit", "to base unit", "LINK", "Unit conversion (retrieve then calculate)",
          lambda r: W("rc", "unit", r, uf(c("rc", "unit")))),
        a("ifac", 10, "Factor of Input Unit", "to base unit", "LINK", "Unit conversion (retrieve then calculate)",
          lambda r: W("rc", "ibase", r, uf(c("rc", "ibase")))),
        a("conv", 11, "Conversion Factor", "chosen unit -> input unit", "CALC", "Unit conversion (retrieve then calculate)",
          lambda r: (f'=IF({c("rc","lkey")}="","",IF(AND(ISNUMBER({c("rc","ufac")}),ISNUMBER({c("rc","ifac")}),{c("rc","ubase")}<>"",'
                     f'{c("rc","ubase")}<>"NOT FOUND",{c("rc","ubase")}={c("rc","ibbase")}),{c("rc","ufac")}/{c("rc","ifac")},"INVALID UNIT"))'), "#,##0.####"),
        a("qbase", 13, "Quantity in Base or Output Unit", "base / output units", "CALC", "Unit conversion (retrieve then calculate)",
          lambda r: f'=IF({c("rc","lkey")}="","",IF(AND(ISNUMBER({c("rc","qty")}),ISNUMBER({c("rc","conv")})),{c("rc","qty")}*{c("rc","conv")},"INVALID"))', "#,##0.####"),
        status_col("rc", "Control"),
        Col("lkey", "Recipe Line Key", "CALC", 40, "parent version / input", "Derived key", cls=C_DER,
            f=lambda r: line_key("rc", ["parent", "iid"], r)),
        Col("val", "Validation", "CALC", 32, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF(AND({c("rc","parent")}="",{c("rc","iid")}=""),"",IF({c("rc","parent")}="","SELECT PARENT RECIPE VERSION",'
                f'IF({c("rc","pname")}="NOT FOUND","PARENT VERSION NOT FOUND",IF({c("rc","itype")}="","SELECT INPUT TYPE",'
                f'IF({c("rc","iid")}="","SELECT INPUT",IF({c("rc","iname")}="NOT FOUND","INPUT ID NOT FOUND FOR TYPE",'
                f'IF({c("rc","iid")}={c("rc","pid")},"SELF-REFERENCE",'
                f'IF(OR(AND({c("rc","itype")}="Ingredient",{c("rc","mtype")}<>"Ingredient"),AND({c("rc","itype")}="Component Recipe",{c("rc","mtype")}<>"Component")),"INPUT NOT ELIGIBLE",'
                f'IF(AND({c("rc","ptype")}="Component",{c("rc","itype")}="Component Recipe"),"NESTED COMPONENT NOT SUPPORTED",'
                f'IF(NOT(ISNUMBER({c("rc","qbase")})),"INVALID UNIT OR QTY",IF(COUNTIF({rg("rc","lkey")},{c("rc","lkey")})>1,"DUPLICATE LINE",'
                f'IF({c("rc","istat")}<>"Active","INACTIVE INPUT","OK"))))))))))))')),
    ], 22, [dict(parent=p_, itype=it, iid=i, qty=q, unit=u, status="Active") for p_, it, i, q, u in COMP_V5])

    rcl = "Retrieved from composition"
    rm = lambda k: (lambda r: W("rl", "lkey", r, src("rl", "rc", k, r)))
    rrk = lambda k: (lambda r: W("rl", "lkey", r, lk(rg("rv", k), rg("rv", "vkey"), c("rl", "pvk"))))
    T["rl"] = Tbl("rl", "Recipe Line Cost", "tblRecipeLineCost", [
        a("lkey", 40, "Recipe Line Key", "key", "LINK", rcl, lambda r: f'=IF({src("rl","rc","lkey",r)}="","",{src("rl","rc","lkey",r)})'),
        a("pvk", 24, "Parent Recipe Version Key", "key", "LINK", rcl, rm("parent")),
        a("pid", 20, "Parent Recipe ID", "ID", "LINK", rcl, rm("pid")),
        a("iid", 20, "Input ID", "ID", "LINK", rcl, rm("iid")),
        a("itype", 15, "Input Type", "text", "LINK", rcl, rm("itype")),
        a("qbase", 13, "Quantity in Base or Output Unit", "base / output units", "LINK", rcl, rm("qbase"), "#,##0.####"),
        a("lact", 10, "Line Status", "enum", "LINK", rcl, rm("status")),
        a("lchk", 24, "Line Master Check", "status", "LINK", rcl, rm("val")),
        a("pact", 10, "Parent Status", "enum", "LINK", "Retrieved from register", rrk("status")),
        a("pfrom", 12, "Parent Effective From", "date", "LINK", "Retrieved from register", rrk("from"), "yyyy-mm-dd"),
        a("pto", 12, "Parent Effective To", "date", "LINK", "Retrieved from register", rrk("to"), "yyyy-mm-dd"),
        a("pscen", 10, "Parent Scenario", "enum", "LINK", "Retrieved from register", rrk("scen")),
        a("app", 10, "Applicable", "1/0", "CALC", "Applicability",
          lambda r: (f'=IF({c("rl","lkey")}="","",IF(AND({c("rl","lact")}="Active",{c("rl","pact")}="Active",'
                     f'ISNUMBER({c("rl","pfrom")}),ISNUMBER({c("rl","pto")}),{CT_ASOF}>={c("rl","pfrom")},'
                     f'{CT_ASOF}<={c("rl","pto")},{c("rl","pscen")}={CT_SCEN}),1,0))')),
        a("blk", 9, "Line Blocked", "1/0", "CALC", "Applicability",
          lambda r: f'=IF({c("rl","lkey")}="","",IF(OR({c("rl","lchk")}="OK",LEFT({c("rl","lchk")},8)="INACTIVE"),0,1))'),
        a("mcost", 14, "Material Cost per Usable Base Unit", "CAD / base unit", "LINK", "Ingredient lines",
          lambda r: f'=IF({c("rl","lkey")}="","",IF({c("rl","itype")}<>"Ingredient","",{lk(rg("muc_b","cu"), rg("muc_b","id"), c("rl","iid"))}))', "0.000000"),
        a("icost", 13, "Ingredient Line Cost", "CAD / batch", "CALC", "Ingredient lines",
          lambda r: (f'=IF({c("rl","lkey")}="","",IF({c("rl","app")}<>1,"",IF({c("rl","itype")}<>"Ingredient","",'
                     f'IF({c("rl","blk")}=1,"INVALID",IF(AND(ISNUMBER({c("rl","qbase")}),ISNUMBER({c("rl","mcost")})),{c("rl","qbase")}*{c("rl","mcost")},"INVALID")))))'), "#,##0.0000"),
        a("ncv", 11, "Applicable Versions of Input Recipe", "count", "CALC", "Component lines",
          lambda r: f'=IF({c("rl","lkey")}="","",IF({c("rl","itype")}<>"Component Recipe","",COUNTIF({rg("rcost","appid")},{c("rl","iid")})))'),
        a("ccu", 14, "Component Cost per Output Unit", "CAD / output unit", "LINK", "Component lines",
          lambda r: f'=IF({c("rl","lkey")}="","",IF({c("rl","itype")}<>"Component Recipe","",{lk(rg("rcost","ingpu"), rg("rcost","appid"), c("rl","iid"))}))', "0.000000"),
        a("ccost", 13, "Component Line Cost", "CAD / batch", "CALC", "Component lines",
          lambda r: (f'=IF({c("rl","lkey")}="","",IF({c("rl","app")}<>1,"",IF({c("rl","itype")}<>"Component Recipe","",'
                     f'IF({c("rl","blk")}=1,"INVALID",IF(AND({c("rl","ncv")}=1,ISNUMBER({c("rl","qbase")}),ISNUMBER({c("rl","ccu")})),{c("rl","qbase")}*{c("rl","ccu")},"INVALID")))))'), "#,##0.0000"),
        a("total", 12, "Line Total", "CAD / batch", "CALC", "Results",
          lambda r: (f'=IF({c("rl","lkey")}="","",IF({c("rl","app")}<>1,"",IF(ISNUMBER({c("rl","icost")}),{c("rl","icost")},'
                     f'IF(ISNUMBER({c("rl","ccost")}),{c("rl","ccost")},"INVALID"))))'), "#,##0.0000"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("rl","lkey")}="","",IF({c("rl","app")}<>1,"INACTIVE",IF(ISNUMBER({c("rl","total")}),"OK","INVALID")))'),
    ], 22)
    rq = lambda k: (lambda r: W("rcost", "vkey", r, src("rcost", "rv", k, r)))
    rm_via = lambda attr: (lambda r: W("rcost", "id", r, lk(rg("rm", attr), rg("rm", "id"), c("rcost", "id"))))
    T["rcost"] = Tbl("rcost", "Recipe Unit Cost", "tblRecipeUnitCost", [
        a("id", 20, "Recipe ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("rcost","rv","vkey",r)}="","",{src("rcost","rv","id",r)})'),
        a("ver", 9, "Recipe Version", "text", "LINK", "Identification", lambda r: f'=IF({src("rcost","rv","vkey",r)}="","",{src("rcost","rv","ver",r)})'),
        a("vkey", 22, "Recipe Version Key", "key", "LINK", "Identification", lambda r: f'=IF({src("rcost","rv","vkey",r)}="","",{src("rcost","rv","vkey",r)})'),
        a("name", 28, "Recipe Name", "text", "LINK", "Identification", rm_via("name")),
        a("rchk", 24, "Recipe Version Check", "status", "LINK", "Identification", rq("val")),
        a("mchk", 24, "Recipe Master Check", "status", "LINK", "Identification", rm_via("val")),
        a("type", 16, "Recipe Type", "enum", "LINK", "Identification", rm_via("type")),
        a("bqty", 12, "Batch Output Quantity", "output units / batch", "LINK", "Batch output", rq("bqty"), "#,##0.####"),
        a("bunit", 10, "Output Unit", "unit", "LINK", "Batch output", rm_via("bunit")),
        a("ract", 10, "Version Status", "enum", "LINK", "Version selection", rq("status")),
        a("rfrom", 12, "Effective From", "date", "LINK", "Version selection", rq("from"), "yyyy-mm-dd"),
        a("rto", 12, "Effective To", "date", "LINK", "Version selection", rq("to"), "yyyy-mm-dd"),
        a("rscen", 10, "Scenario", "enum", "LINK", "Version selection", rq("scen")),
        a("app", 10, "Applicable", "1/0", "CALC", "Version selection",
          lambda r: (f'=IF({c("rcost","vkey")}="","",IF(AND({c("rcost","ract")}="Active",ISNUMBER({c("rcost","rfrom")}),ISNUMBER({c("rcost","rto")}),'
                     f'{CT_ASOF}>={c("rcost","rfrom")},{CT_ASOF}<={c("rcost","rto")},{c("rcost","rscen")}={CT_SCEN}),1,0))')),
        a("appid", 20, "Applicable Recipe ID", "ID or blank", "CALC", "Version selection",
          lambda r: f'=IF({c("rcost","vkey")}="","",IF({c("rcost","app")}=1,{c("rcost","id")},""))'),
        a("napp", 11, "Applicable Versions of this Recipe", "count", "CALC", "Version selection",
          lambda r: f'=IF({c("rcost","vkey")}="","",COUNTIF({rg("rcost","appid")},{c("rcost","id")}))'),
        a("vsel", 20, "Version Selection", "status", "CALC", "Version selection",
          lambda r: (f'=IF({c("rcost","vkey")}="","",IF({c("rcost","app")}<>1,"NOT APPLICABLE",'
                     f'IF({c("rcost","napp")}=1,"APPLICABLE","AMBIGUOUS VERSIONS")))')),
        a("nl", 10, "Applicable Lines", "count", "CALC", "Line checks",
          lambda r: W("rcost", "vkey", r, f'COUNTIFS({rg("rl","pvk")},{c("rcost","vkey")},{rg("rl","app")},1)')),
        a("ninv_i", 11, "Invalid Ingredient Lines", "count", "CALC", "Line checks",
          lambda r: W("rcost", "vkey", r, f'COUNTIFS({rg("rl","pvk")},{c("rcost","vkey")},{rg("rl","icost")},"INVALID")')),
        a("ninv", 10, "Invalid Lines (all)", "count", "CALC", "Line checks",
          lambda r: W("rcost", "vkey", r, f'COUNTIFS({rg("rl","pvk")},{c("rcost","vkey")},{rg("rl","val")},"INVALID")')),
        a("ncomp", 10, "Component Lines", "count", "CALC", "Line checks",
          lambda r: W("rcost", "vkey", r, f'COUNTIFS({rg("rl","pvk")},{c("rcost","vkey")},{rg("rl","itype")},"Component Recipe",{rg("rl","app")},1)')),
        a("ing", 13, "Ingredient Cost per Batch", "CAD / batch", "CALC", "Batch cost",
          lambda r: W("rcost", "vkey", r, f'SUMIFS({rg("rl","icost")},{rg("rl","pvk")},{c("rcost","vkey")},{rg("rl","app")},1)'), "#,##0.0000"),
        a("comp", 13, "Component Cost per Batch", "CAD / batch", "CALC", "Batch cost",
          lambda r: W("rcost", "vkey", r, f'SUMIFS({rg("rl","ccost")},{rg("rl","pvk")},{c("rcost","vkey")},{rg("rl","app")},1)'), "#,##0.0000"),
        a("ingpu", 15, "Ingredient-only Cost per Output Unit", "CAD / output unit", "CALC", "Unit cost",
          lambda r: (f'=IF({c("rcost","vkey")}="","",IF({c("rcost","vsel")}<>"APPLICABLE","",'
                     f'IF(OR({blocking(c("rcost","rchk"))},{blocking(c("rcost","mchk"))},{c("rcost","ninv_i")}>0,{c("rcost","nl")}=0,NOT(ISNUMBER({c("rcost","bqty")})),AND({c("rcost","type")}="Component",{c("rcost","ncomp")}>0)),"INVALID",'
                     f'IF({c("rcost","bqty")}>0,{c("rcost","ing")}/{c("rcost","bqty")},"INVALID"))))'), "0.000000"),
        a("batch", 13, "Total Cost per Batch", "CAD / batch", "CALC", "Unit cost",
          lambda r: (f'=IF({c("rcost","vkey")}="","",IF({c("rcost","vsel")}<>"APPLICABLE","",IF(OR({blocking(c("rcost","rchk"))},{blocking(c("rcost","mchk"))},{c("rcost","ninv")}>0,{c("rcost","nl")}=0),"INVALID",'
                     f'{c("rcost","ing")}+{c("rcost","comp")})))'), "#,##0.0000"),
        a("cpu", 14, "Cost per Output Unit", "CAD / output unit", "CALC", "Unit cost",
          lambda r: (f'=IF({c("rcost","vkey")}="","",IF({c("rcost","vsel")}<>"APPLICABLE","",IF(AND(ISNUMBER({c("rcost","batch")}),ISNUMBER({c("rcost","bqty")})),'
                     f'IF({c("rcost","bqty")}>0,{c("rcost","batch")}/{c("rcost","bqty")},"INVALID"),"INVALID")))'), "0.000000"),
        Col("val", "Validation", "CALC", 30, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("rcost","vkey")}="","",IF({c("rcost","vsel")}="NOT APPLICABLE","NOT APPLICABLE",IF({c("rcost","vsel")}<>"APPLICABLE",{c("rcost","vsel")},'
                f'IF({c("rcost","nl")}=0,"NO ACTIVE LINES",IF(AND({c("rcost","type")}="Component",{c("rcost","ncomp")}>0),"NESTED COMPONENT NOT SUPPORTED",'
                f'IF(ISNUMBER({c("rcost","cpu")}),"OK","INVALID"))))))')),
    ], 8)

    # ------------------------------------------------ products / SKUs
    T["prd"] = Tbl("prd", "Physical Product Master", "tblPhysicalProducts", [
        name_col(26, hdr="Physical Product Name"), id_col("Physical Product ID"),
        Col("rid", "Finished Recipe ID", "INPUT", 20, "select ID", "Recipe link", dv=id_dd("Rng_RecipeID", "finished recipe")),
        get("prd", "rname", "Finished Recipe Name", "rid", "rm", "name", "Recipe link", 26),
        get("prd", "punit", "Physical Unit", "rid", "rm", "bunit", "Recipe link", 10, "unit"),
        Col("method", "Production Method", "INPUT", 14, "enum", "Production policy", dv=cat_dd("Production Method")),
        Col("policy", "Inventory Policy", "INPUT", 17, "enum", "Production policy", dv=cat_dd("Inventory Policy")),
        Col("yield", "Standard Production Yield", "INPUT", 12, "% good of gross", "Production policy", fmt="0%", assume=True, dv=DV_YIELD),
        status_col("prd"),
        mval("prd", "PRD-", [
            lambda r: (f'{c("prd","rname",r)}="NOT FOUND"', "RECIPE NOT FOUND"),
            lambda r: (f'{lk(rg("rm","type"), rg("rm","id"), c("prd","rid",r))}<>"Finished Product"', "RECIPE NOT FINISHED"),
            lambda r: (f'OR(NOT(ISNUMBER({c("prd","yield",r)})),{c("prd","yield",r)}<=0,{c("prd","yield",r)}>1)', "INVALID YIELD"),
            lambda r: (inact("rm", c("prd","rid",r)), "INACTIVE RECIPE"),
        ]),
    ], 6, [dict(name=n, id=i, rid=rid, method="Batch", policy="Same-day dispose", **{"yield": y}, status="Active")
           for n, i, rid, y in PRODUCTS_V4])
    T["sku"] = Tbl("sku", "Selling SKU Master", "tblSellingSKUs", [
        name_col(44, hdr="Selling SKU Name"), id_col("Selling SKU ID"),
        Col("sunit", "Selling Unit", "INPUT", 10, "unit", "Selling unit", dv=id_dd("Rng_Unit", "unit")),
        Col("nphys", "Physical Units per Selling Unit", "CALC", 13, "physical units", "Composition (derived)",
            f=lambda r: W("sku", "id", r, f'SUMIFS({rg("skc","qty")},{rg("skc","skuid")},{c("sku","id",r)},{rg("skc","status")},"Active")')),
        Col("stype", "SKU Type", "CALC", 10, "derived", "Composition (derived)", cls=C_DER,
            f=lambda r: W("sku", "id", r, f'IF({c("sku","nphys",r)}>1,"Bundle","Single")')),
        status_col("sku"),
        mval("sku", "SKU-", [lambda r: (f'{c("sku","nphys",r)}<=0', "NO COMPOSITION")]),
    ], 6, [dict(name=n, id=i, sunit=u, status="Active") for n, i, u in SKUS_V4])
    T["skc"] = Tbl("skc", "SKU Composition", "tblSKUComposition", [
        Col("skuid", "Selling SKU ID", "INPUT", 20, "select ID", "Parent SKU", dv=id_dd("Rng_SKUID", "selling SKU")),
        get("skc", "sname", "Selling SKU Name", "skuid", "sku", "name", "Parent SKU", 40),
        Col("prdid", "Physical Product ID", "INPUT", 20, "select ID", "Contents", dv=id_dd("Rng_ProductID", "physical product")),
        get("skc", "pname", "Physical Product Name", "prdid", "prd", "name", "Contents", 26),
        Col("qty", "Physical Quantity per Selling Unit", "INPUT", 14, "physical units / selling unit", "Contents", fmt="#,##0.####", dv=DV_POS),
        get("skc", "punit", "Physical Unit", "prdid", "prd", "punit", "Contents", 10, "unit"),
        status_col("skc"),
        Col("ckey", "SKU Line Key", "CALC", 32, "SKU / product", "Derived key", cls=C_DER,
            f=lambda r: line_key("skc", ["skuid", "prdid"], r)),
        Col("val", "Validation", "CALC", 24, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF(AND({c("skc","skuid",r)}="",{c("skc","prdid",r)}=""),"",IF(OR({c("skc","skuid",r)}="",{c("skc","prdid",r)}=""),"SELECT SKU AND PRODUCT",'
                f'IF(OR({c("skc","sname",r)}="NOT FOUND",{c("skc","pname",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(COUNTIF({rg("skc","ckey")},{c("skc","ckey",r)})>1,"DUPLICATE LINE",'
                f'IF(OR(NOT(ISNUMBER({c("skc","qty",r)})),{c("skc","qty",r)}<=0),"INVALID QUANTITY",'
                f'IF(OR({lk(rg("sku","status"), rg("sku","id"), c("skc","skuid",r))}<>"Active",{lk(rg("prd","status"), rg("prd","id"), c("skc","prdid",r))}<>"Active"),"INACTIVE PARENT OR PRODUCT","OK"))))))')),
    ], 10, [dict(skuid=s, prdid=p, qty=q, status="Active") for s, p, q in SKUC_V4])

    tname = lambda r: W("pkg", "tid", r, (
        f'IF({c("pkg","ttype",r)}="Physical Product",{lk(rg("prd","name"), rg("prd","id"), c("pkg","tid",r))},'
        f'IF({c("pkg","ttype",r)}="Selling SKU",{lk(rg("sku","name"), rg("sku","id"), c("pkg","tid",r))},"SELECT TARGET TYPE"))'))
    T["pkg"] = Tbl("pkg", "Packaging Composition", "tblPackagingComposition", [
        Col("ttype", "Target Type", "INPUT", 16, "enum", "Target", dv=fixed_dd("Target Type")),
        Col("tid", "Target ID", "INPUT", 20, "select ID (list depends on Target Type)", "Target",
            dv=if_dd("ttype", "Physical Product", "Rng_ProductID", "Rng_SKUID", "target")),
        Col("tname", "Target Name", "LINK", 36, "text", "Target", f=tname),
        Col("mid", "Packaging Material ID", "INPUT", 20, "select ID", "Material", dv=id_dd("Rng_MaterialID", "packaging material")),
        get("pkg", "mname", "Packaging Material Name", "mid", "mat", "name", "Material", 26),
        get("pkg", "mtype", "Master Type of Material", "mid", "mat", "type", "Material", 14, "enum"),
        Col("qty", "Quantity per Applicable Unit", "INPUT", 12, "in unit chosen", "Quantity", fmt="#,##0.####", dv=DV_POS),
        Col("unit", "Quantity Unit", "INPUT", 9, "unit", "Quantity", dv=id_dd("Rng_Unit", "unit")),
        Col("stage", "Application Stage", "CALC", 12, "derived from Target Type", "Derived policy", cls=C_DER,
            f=lambda r: f'=IF({c("pkg","ttype",r)}="Physical Product","Production",IF({c("pkg","ttype",r)}="Selling SKU","Sale",""))'),
        Col("driver", "Consumption Driver", "CALC", 22, "derived from Target Type", "Derived policy", cls=C_DER,
            f=lambda r: f'=IF({c("pkg","ttype",r)}="Physical Product","Per sellable unit",IF({c("pkg","ttype",r)}="Selling SKU","Per selling unit sold",""))'),
        status_col("pkg"),
        Col("pkey", "Packaging Line Key", "CALC", 44, "type / target / material", "Derived key", cls=C_DER,
            f=lambda r: line_key("pkg", ["ttype", "tid", "mid"], r)),
        Col("val", "Validation", "CALC", 30, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF(AND({c("pkg","tid",r)}="",{c("pkg","mid",r)}=""),"",IF({c("pkg","ttype",r)}="","SELECT TARGET TYPE",'
                f'IF({c("pkg","tname",r)}="NOT FOUND","TARGET ID NOT VALID FOR TYPE",IF({c("pkg","mname",r)}="NOT FOUND","MATERIAL NOT FOUND",'
                f'IF({c("pkg","mtype",r)}<>"Packaging","NOT A PACKAGING MATERIAL",IF(COUNTIF({rg("pkg","pkey")},{c("pkg","pkey",r)})>1,"DUPLICATE LINE",'
                f'IF(OR(NOT(ISNUMBER({c("pkg","qty",r)})),{c("pkg","qty",r)}<=0),"INVALID QUANTITY",'
                f'IF(OR({ub_(c("pkg","unit",r))}="",{ub_(c("pkg","unit",r))}="NOT FOUND"),"INVALID UNIT",'
                f'IF({lk(rg("mat","status"), rg("mat","id"), c("pkg","mid",r))}<>"Active","INACTIVE MATERIAL",'
                f'IF({c("pkg","ttype",r)}="Physical Product",IF({lk(rg("prd","status"), rg("prd","id"), c("pkg","tid",r))}<>"Active","INACTIVE TARGET","OK"),'
                f'IF({lk(rg("sku","status"), rg("sku","id"), c("pkg","tid",r))}<>"Active","INACTIVE TARGET","OK")))))))))))')),
    ], 8, [dict(ttype=t, tid=i, mid=m, qty=q, unit=u, status="Active") for t, i, m, q, u in PKG_V4])

    # ------------------------------------------------ drivers (illustrative assumptions)
    T["mpool"] = Tbl("mpool", "Monthly Production Drivers", "tblMonthlyPools", [
        Col("month", "Forecast Month", "INPUT", 12, "month", "Period", fmt="mmm yyyy", dv=id_dd("Rng_ForecastMonth", "forecast month")),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Period", dv=cat_dd("Scenario")),
        Col("labid", "Labour ID", "INPUT", 20, "select ID", "Labour", dv=id_dd("Rng_LabourID", "labour role")),
        get("mpool", "labname", "Labour Role Name", "labid", "lab", "name", "Labour", 26),
        Col("hours", "Planned Paid Production Hours", "INPUT", 14, "hours / month", "Labour", fmt="#,##0.00", assume=True, dv=DV_QTY),
        Col("foh", "Fixed Manufacturing Overhead Pool", "INPUT", 14, "CAD / month", "Overhead and capacity", fmt="#,##0.00", assume=True, dv=DV_QTY),
        Col("cap", "Normal Capacity", "INPUT", 14, "gross units / month", "Overhead and capacity", fmt="#,##0", assume=True, dv=DV_POS),
        Col("key", "Month-Scenario Key", "CALC", 18, "scenario|yyyy-mm", "Derived key", cls=C_DER,
            f=lambda r: f'=IF({c("mpool","month",r)}="","",{c("mpool","scen",r)}&"|"&YEAR({c("mpool","month",r)})&"-"&TEXT(MONTH({c("mpool","month",r)}),"00"))'),
        Col("val", "Validation", "CALC", 28, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("mpool","month",r)}="","",IF(COUNTIF({rg("cal","month")},{c("mpool","month",r)})=0,"MONTH NOT IN CALENDAR",'
                f'IF({c("mpool","labname",r)}="NOT FOUND","LABOUR NOT FOUND",IF(COUNTIF({rg("mpool","key")},{c("mpool","key",r)})>1,"DUPLICATE MONTH-SCENARIO",{inact_chain([("lab", c("mpool","labid",r), "INACTIVE LABOUR")])}))))')),
    ], 3, [dict(month=m, scen="Base", labid="LAB-BAKER", hours=h, foh=300, cap=200) for m, h in ((JAN, 5), (FEB, 2))])
    T["drv"] = Tbl("drv", "Standard Product Drivers", "tblProductDrivers", [
        Col("prdid", "Physical Product ID", "INPUT", 20, "select ID", "Identification", dv=id_dd("Rng_ProductID", "physical product")),
        get("drv", "prdname", "Physical Product Name", "prdid", "prd", "name", "Identification", 26),
        Col("hrs", "Standard Labour Hours per Gross Unit", "INPUT", 14, "paid hours / gross unit", "Standard drivers", fmt="0.0000", assume=True, dv=DV_QTY),
        Col("voh", "Standard Variable Overhead per Gross Unit", "INPUT", 14, "CAD / gross unit", "Standard drivers", fmt="0.0000", assume=True, dv=DV_QTY),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (f'=IF({c("drv","prdid",r)}="","",IF({c("drv","prdname",r)}="NOT FOUND","PRODUCT NOT FOUND",'
                         f'IF(COUNTIF({rg("drv","prdid")},{c("drv","prdid",r)})>1,"DUPLICATE PRODUCT",{inact_chain([("prd", c("drv","prdid",r), "INACTIVE PRODUCT")])})))')),
    ], 6, [dict(prdid="PRD-STRAWBERRY", hrs=0.03, voh=0.05), dict(prdid="PRD-MATCHA", hrs=0.03, voh=0.05),
           dict(prdid="PRD-SENCHA", hrs=0.02, voh=0.02)])

    # ------------------------------------------------ plans
    def pool_chain(t, grp):
        return [
            Col("pcand", "Pools for this Event", "CALC", 10, "count", grp,
                f=lambda r: W(t, "actid", r, f'COUNTIF({rg("pool","actid")},{c(t,"actid",r)})')),
            Col("pauto", "Pool ID if only One", "CALC", 18, "ID", grp,
                f=lambda r: f'=IF({c(t,"pcand",r)}=1,INDEX({rg("pool","id")},MATCH({c(t,"actid",r)},{rg("pool","actid")},0)),"")'),
            Col("poolid", "Supply Pool ID Used", "CALC", 20, "ID", grp, cls=C_DER,
                f=lambda r: (
                    f'=IF({c(t,"actid",r)}="","",IF({c(t,"pcand",r)}=0,"NO POOL FOR EVENT",IF({c(t,"pcand",r)}=1,{c(t,"pauto",r)},'
                    f'IF({c(t,"poolsel",r)}="","SELECT POOL",IF({lk(rg("pool","actid"), rg("pool","id"), c(t,"poolsel",r))}={c(t,"actid",r)},{c(t,"poolsel",r)},"POOL NOT IN EVENT")))))')),
            Col("poolname", "Supply Pool Used Name", "LINK", 40, "text", grp,
                f=lambda r: f'=IF(OR({c(t,"poolid",r)}="",{c(t,"pcand",r)}=0),"",IFERROR(INDEX({rg("pool","name")},MATCH({c(t,"poolid",r)},{rg("pool","id")},0)),{c(t,"poolid",r)}))'),
        ]

    def period_cols(t):
        return [
            Col("mkey", "Month Key", "CALC", 11, "first of month", "Derived keys", fmt="yyyy-mm", cls=C_DER,
                f=lambda r: W(t, "month", r, f'DATE(YEAR({c(t,"month",r)}),MONTH({c(t,"month",r)}),1)')),
        ]

    def mname_check(t, r):
        return f'IF(COUNTIF({rg("cal","month")},{c(t,"mkey",r)})=0,"MONTH NOT IN CALENDAR",'

    T["pp"] = Tbl("pp", "Production Plan", "tblProductionPlan", [
        Col("month", "Forecast Month", "INPUT", 12, "month", "When and what", fmt="mmm yyyy", dv=id_dd("Rng_ForecastMonth", "forecast month")),
        Col("actid", "Activity ID", "INPUT", 20, "select ID", "When and what", dv=id_dd("Rng_ActivityID", "activity")),
        get("pp", "actname", "Event or Activity Name", "actid", "act", "name", "When and what", 32),
        Col("poolsel", "Supply Pool ID (only if the event has several)", "INPUT", 22, "select ID", "When and what", dv=id_dd("Rng_PoolID", "supply pool")),
        Col("prdid", "Physical Product ID", "INPUT", 20, "select ID", "When and what", dv=id_dd("Rng_ProductID", "physical product")),
        get("pp", "prdname", "Physical Product Name", "prdid", "prd", "name", "When and what", 26),
        Col("gross", "Planned Gross Production", "INPUT", 13, "physical units (gross)", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("abn", "Abnormal Loss", "INPUT", 12, "gross units beyond normal defects", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Scenario and control", dv=cat_dd("Scenario")),
        status_col("pp", "Scenario and control"),
    ] + period_cols("pp") + pool_chain("pp", "Derived pool selection") + [
        Col("opkey", "Operational Key", "CALC", 44, "scenario|month|pool|product", "Derived key", cls=C_DER,
            f=lambda r: (
                f'=IF(OR({c("pp","mkey",r)}="",{c("pp","poolid",r)}="",{c("pp","prdid",r)}=""),"",'
                f'{c("pp","scen",r)}&"|"&YEAR({c("pp","mkey",r)})&"-"&TEXT(MONTH({c("pp","mkey",r)}),"00")&"|"&{c("pp","poolid",r)}&"|"&{c("pp","prdid",r)})')),
        Col("val", "Validation", "CALC", 28, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF(AND({c("pp","actid",r)}="",{c("pp","prdid",r)}=""),"",IF(OR({c("pp","actid",r)}="",{c("pp","prdid",r)}="",{c("pp","mkey",r)}=""),"SELECT MONTH / EVENT / PRODUCT",'
                f'{mname_check("pp", r)}IF(OR({c("pp","actname",r)}="NOT FOUND",{c("pp","prdname",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(NOT(ISNUMBER({c("pp","gross",r)})),NOT(ISNUMBER({c("pp","abn",r)})),{c("pp","abn",r)}>{c("pp","gross",r)}),"INVALID QUANTITIES",'
                f'IF(OR({c("pp","poolid",r)}="SELECT POOL",{c("pp","poolid",r)}="POOL NOT IN EVENT",{c("pp","poolid",r)}="NO POOL FOR EVENT"),{c("pp","poolid",r)},'
                f'IF(COUNTIF({rg("pp","opkey")},{c("pp","opkey",r)})>1,"DUPLICATE PLAN LINE",{inact_chain([("act", c("pp","actid",r), "INACTIVE ACTIVITY"), ("prd", c("pp","prdid",r), "INACTIVE PRODUCT"), ("pool", c("pp","poolid",r), "INACTIVE POOL")])})))))))')),
    ], 10, [
        dict(month=JAN, actid="ACT-OPENING", prdid="PRD-STRAWBERRY", gross=62, abn=2, scen="Base", status="Active"),
        dict(month=JAN, actid="ACT-OPENING", prdid="PRD-MATCHA", gross=40, abn=0, scen="Base", status="Active"),
        dict(month=JAN, actid="ACT-OPENING", prdid="PRD-SENCHA", gross=32, abn=0, scen="Base", status="Active"),
        dict(month=FEB, actid="ACT-BLOSSOM", poolsel="POOL-BLOSSOM-D1", prdid="PRD-STRAWBERRY", gross=30, abn=0, scen="Base", status="Active"),
    ])
    T["sp"] = Tbl("sp", "Sales Plan", "tblSalesPlan", [
        Col("month", "Forecast Month", "INPUT", 12, "month", "When and what", fmt="mmm yyyy", dv=id_dd("Rng_ForecastMonth", "forecast month")),
        Col("actid", "Activity ID", "INPUT", 20, "select ID", "When and what", dv=id_dd("Rng_ActivityID", "activity")),
        get("sp", "actname", "Event or Activity Name", "actid", "act", "name", "When and what", 32),
        Col("chid", "Channel ID", "INPUT", 18, "select ID", "When and what", dv=id_dd("Rng_ChannelID", "channel")),
        get("sp", "chname", "Channel Name", "chid", "chn", "name", "When and what", 24),
        Col("skuid", "Selling SKU ID", "INPUT", 20, "select ID", "When and what", dv=id_dd("Rng_SKUID", "selling SKU")),
        get("sp", "skuname", "Selling SKU Name", "skuid", "sku", "name", "When and what", 40),
        Col("req", "Requested Selling Quantity", "INPUT", 12, "selling units (customer demand)", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("appr", "Approved Forecast Selling Quantity", "INPUT", 13, "selling units (management plan)", "Quantities", fmt="#,##0",
            dv=dict(type="custom",
                    formula1=lambda T: f"AND(ISNUMBER({T.letter['appr']}{T.r0}),{T.letter['appr']}{T.r0}>=0,{T.letter['appr']}{T.r0}<={T.letter['req']}{T.r0})",
                    title="Approved quantity", msg="Approved quantity must be a number between 0 and the requested quantity.")),
        get("sp", "unit", "Selling Unit", "skuid", "sku", "sunit", "Quantities", 9, "unit"),
        Col("poolsel", "Supply Pool ID (only if the event has several)", "INPUT", 22, "select ID", "Supply pool", dv=id_dd("Rng_PoolID", "supply pool")),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Scenario and control", dv=cat_dd("Scenario")),
        status_col("sp", "Scenario and control"),
    ] + period_cols("sp") + pool_chain("sp", "Derived pool selection") + [
        Col("val", "Validation", "CALC", 30, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF(AND({c("sp","actid",r)}="",{c("sp","skuid",r)}=""),"",IF(OR({c("sp","mkey",r)}="",{c("sp","actid",r)}="",{c("sp","chid",r)}="",{c("sp","skuid",r)}=""),"SELECT MONTH / EVENT / CHANNEL / SKU",'
                f'{mname_check("sp", r)}IF(OR({c("sp","actname",r)}="NOT FOUND",{c("sp","chname",r)}="NOT FOUND",{c("sp","skuname",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(NOT(ISNUMBER({c("sp","req",r)})),NOT(ISNUMBER({c("sp","appr",r)})),{c("sp","req",r)}<0,{c("sp","appr",r)}<0),"INVALID QUANTITY",'
                f'IF({c("sp","appr",r)}>{c("sp","req",r)},"APPROVED > REQUESTED",'
                f'IF(OR({c("sp","poolid",r)}="SELECT POOL",{c("sp","poolid",r)}="POOL NOT IN EVENT",{c("sp","poolid",r)}="NO POOL FOR EVENT"),{c("sp","poolid",r)},{inact_chain([("act", c("sp","actid",r), "INACTIVE ACTIVITY"), ("chn", c("sp","chid",r), "INACTIVE CHANNEL"), ("sku", c("sp","skuid",r), "INACTIVE SKU"), ("pool", c("sp","poolid",r), "INACTIVE POOL")])})))))))')),
    ], 15, [
        dict(month=JAN, actid="ACT-OPENING", chid="CH-RETAIL", skuid="SKU-STRAWBERRY1", req=30, appr=30, scen="Base", status="Active"),
        dict(month=JAN, actid="ACT-OPENING", chid="CH-RETAIL", skuid="SKU-MATCHA1", req=20, appr=18, scen="Base", status="Active"),
        dict(month=JAN, actid="ACT-WHOLESALE", chid="CH-WHOLESALE", skuid="SKU-BOX4", req=8, appr=8, scen="Base", status="Active"),
        dict(month=JAN, actid="ACT-OPENING", chid="CH-RETAIL", skuid="SKU-SENCHACUP", req=30, appr=30, scen="Base", status="Active"),
        dict(month=FEB, actid="ACT-BLOSSOM", chid="CH-RETAIL", skuid="SKU-STRAWBERRY1", req=25, appr=25, poolsel="POOL-BLOSSOM-D1", scen="Base", status="Active"),
    ])

    # ------------------------------------------------ monthly calcs
    mq = "Month quantities (reporting month, active, scenario)"
    T["mpq"] = Tbl("mpq", "Monthly Production Quantity", "tblMonthlyProductionQty", [
        a("name", 26, "Product Name", "text", "LINK", "Identification", lambda r: f'=IF({src("mpq","prd","id",r)}="","",{src("mpq","prd","name",r)})'),
        a("id", 20, "Product ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("mpq","prd","id",r)}="","",{src("mpq","prd","id",r)})'),
        a("hrs", 12, "Standard Labour Hours", "paid hours / gross unit", "LINK", "Retrieved driver",
          lambda r: W("mpq", "id", r, lk(rg("drv", "hrs"), rg("drv", "prdid"), c("mpq", "id", r))), "0.0000"),
        a("gross", 12, "Planned Gross Production", "gross units", "CALC", mq,
          lambda r: W("mpq", "id", r, f'SUMIFS({rg("pp","gross")},{rg("pp","prdid")},{c("mpq","id",r)},{rg("pp","mkey")},{CT_KEY},{rg("pp","scen")},{CT_SCEN},{rg("pp","status")},"Active")'), "#,##0"),
        a("abn", 11, "Abnormal Loss", "gross units", "CALC", mq,
          lambda r: W("mpq", "id", r, f'SUMIFS({rg("pp","abn")},{rg("pp","prdid")},{c("mpq","id",r)},{rg("pp","mkey")},{CT_KEY},{rg("pp","scen")},{CT_SCEN},{rg("pp","status")},"Active")'), "#,##0"),
        a("hxg", 12, "Labour Hours x Gross Units", "paid hours", "CALC", "Labour allocation base",
          lambda r: W("mpq", "id", r, f'IF(AND(ISNUMBER({c("mpq","hrs",r)}),ISNUMBER({c("mpq","gross",r)})),{c("mpq","hrs",r)}*{c("mpq","gross",r)},"INVALID")'), "#,##0.00"),
    ], 6)
    T["mcp"] = Tbl("mcp", "Monthly Cost Pools", "tblMonthlyCostPools", [
        Col("repkey", "Reporting Month Key", "LINK", 12, "first of month", "Period", fmt="yyyy-mm", f=lambda r: f"={CT_KEY}"),
        Col("scen", "Scenario", "LINK", 10, "enum", "Period", f=lambda r: f"={CT_SCEN}"),
        Col("key", "Month-Scenario Key", "CALC", 16, "text key", "Period", cls=C_DER,
            f=lambda r: f'={c("mcp","scen",r)}&"|"&YEAR({c("mcp","repkey",r)})&"-"&TEXT(MONTH({c("mcp","repkey",r)}),"00")'),
        Col("mchk", "Monthly Drivers Check", "LINK", 24, "status", "Retrieved monthly drivers",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","val")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("labid", "Labour ID", "LINK", 20, "ID", "Retrieved monthly drivers",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","labid")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("labname", "Labour Role Name", "LINK", 24, "text", "Retrieved monthly drivers",
            f=lambda r: f'={lk(rg("lab","name"), rg("lab","id"), c("mcp","labid",r))}'),
        Col("lchk", "Labour Master Check", "LINK", 22, "status", "Retrieved monthly drivers",
            f=lambda r: f'={lk(rg("lab","val"), rg("lab","id"), c("mcp","labid",r))}'),
        Col("wage", "Loaded Hourly Wage", "LINK", 12, "CAD / paid hour", "Retrieved monthly drivers", fmt="#,##0.00",
            f=lambda r: f'=IF(OR({c("mcp","lchk",r)}="OK",LEFT({c("mcp","lchk",r)},8)="INACTIVE"),{lk(rg("lab","loaded"), rg("lab","id"), c("mcp","labid",r))},"INVALID")'),
        Col("hours", "Planned Paid Production Hours", "LINK", 14, "hours / month", "Retrieved monthly drivers", fmt="#,##0.00",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","hours")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("foh", "Fixed Manufacturing Overhead Pool", "LINK", 14, "CAD / month", "Retrieved monthly drivers", fmt="#,##0.00",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","foh")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("cap", "Normal Capacity", "LINK", 12, "gross units / month", "Retrieved monthly drivers", fmt="#,##0",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","cap")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("payroll", "Planned Payroll", "CALC", 12, "CAD", "Payroll", fmt="#,##0.00",
            f=lambda r: f'=IF(AND(OR({c("mcp","mchk",r)}="OK",LEFT({c("mcp","mchk",r)},8)="INACTIVE"),ISNUMBER({c("mcp","hours",r)}),ISNUMBER({c("mcp","wage",r)})),{c("mcp","hours",r)}*{c("mcp","wage",r)},"INVALID")'),
        Col("tgross", "Total Planned Gross Production", "CALC", 14, "gross units", "Absorption base", fmt="#,##0",
            f=lambda r: f'=SUM({rg("mpq","gross")})'),
        Col("sumhxg", "Sum of Labour Hours x Gross Units", "CALC", 14, "paid hours", "Absorption base", fmt="#,##0.00",
            f=lambda r: f'=SUM({rg("mpq","hxg")})'),
        Col("base", "Fixed Overhead Absorption Base", "CALC", 14, "gross units", "Absorption base", fmt="#,##0",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","tgross",r)}),ISNUMBER({c("mcp","cap",r)})),MAX({c("mcp","tgross",r)},{c("mcp","cap",r)}),"INVALID")'),
        Col("absorbed", "Fixed Overhead Absorbed into Production", "CALC", 14, "CAD", "Fixed overhead", fmt="#,##0.00",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","foh",r)}),ISNUMBER({c("mcp","base",r)})),IF({c("mcp","base",r)}>0,{c("mcp","foh",r)}/{c("mcp","base",r)}*{c("mcp","tgross",r)},"INVALID"),"INVALID")'),
        Col("unabs", "Unabsorbed Fixed Overhead (expensed in COGS)", "CALC", 16, "CAD", "Fixed overhead", fmt="#,##0.00",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","foh",r)}),ISNUMBER({c("mcp","absorbed",r)})),{c("mcp","foh",r)}-{c("mcp","absorbed",r)},"INVALID")'),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","payroll",r)}),ISNUMBER({c("mcp","unabs",r)})),"OK","INVALID")'),
    ], 1)

    # ------------------------------------------------ UPC
    def mcpx(k):
        return f'INDEX({rg("mcp", k)},1)'

    def pmir(t, k):
        return lambda r: W(t, "id", r, src(t, "prd", k, r))

    def ident(t, w=20):
        return [a("name", 26, "Product Name", "text", "LINK", "Identification", lambda r: f'=IF({src(t,"prd","id",r)}="","",{src(t,"prd","name",r)})'),
                a("id", w, "Product ID", "ID", "LINK", "Identification", lambda r: f'=IF({src(t,"prd","id",r)}="","",{src(t,"prd","id",r)})')]

    T["ua"] = Tbl("ua", "Standard UPC", "tblStandardUPC", ident("ua") + [
        a("rid", 20, "Recipe ID", "ID", "LINK", "Retrieved drivers", pmir("ua", "rid")),
        a("hrs", 12, "Standard Labour Hours", "paid hours / gross unit", "LINK", "Retrieved drivers",
          lambda r: W("ua", "id", r, lk(rg("drv", "hrs"), rg("drv", "prdid"), c("ua", "id", r))), "0.0000"),
        a("wage", 11, "Loaded Hourly Wage", "CAD / paid hour", "LINK", "Retrieved drivers", lambda r: W("ua", "id", r, mcpx("wage")), "#,##0.00"),
        a("foh", 12, "Fixed Overhead Pool", "CAD / month", "LINK", "Retrieved drivers", lambda r: W("ua", "id", r, mcpx("foh")), "#,##0.00"),
        a("cap", 11, "Normal Capacity", "gross units / month", "LINK", "Retrieved drivers", lambda r: W("ua", "id", r, mcpx("cap")), "#,##0"),
        a("rn", 11, "Applicable Recipe Versions", "count", "CALC", "Direct manufacturing costs",
          lambda r: W("ua", "id", r, f'COUNTIF({rg("rcost", "appid")},{c("ua", "rid")})')),
        a("dm0", 14, "Applicable Recipe Cost per Output Unit", "CAD / gross unit", "LINK", "Direct manufacturing costs",
          lambda r: W("ua", "id", r, lk(rg("rcost", "cpu"), rg("rcost", "appid"), c("ua", "rid"))), "0.0000"),
        a("dm", 12, "Direct materials", "CAD / gross unit", "CALC", "Direct manufacturing costs",
          lambda r: W("ua", "id", r, f'IF({c("ua", "rn")}=1,{c("ua", "dm0")},"INVALID")'), "0.0000"),
        a("dl", 12, "Direct labour", "CAD / gross unit", "CALC", "Direct manufacturing costs",
          lambda r: W("ua", "id", r, f'IF(AND(ISNUMBER({c("ua","hrs",r)}),ISNUMBER({c("ua","wage",r)})),{c("ua","hrs",r)}*{c("ua","wage",r)},"INVALID")'), "0.0000"),
        a("voh", 11, "Variable", "CAD / gross unit", "LINK", "Allocated overhead",
          lambda r: W("ua", "id", r, lk(rg("drv", "voh"), rg("drv", "prdid"), c("ua", "id", r))), "0.0000"),
        a("fohu", 11, "Fixed", "CAD / gross unit", "CALC", "Allocated overhead",
          lambda r: W("ua", "id", r, f'IF(AND(ISNUMBER({c("ua","foh",r)}),ISNUMBER({c("ua","cap",r)})),IF({c("ua","cap",r)}>0,{c("ua","foh",r)}/{c("ua","cap",r)},"INVALID"),"INVALID")'), "0.0000"),
        a("upc", 16, "Gross manufacturing unit cost (standard)", "CAD / gross unit", "CALC", "Results",
          lambda r: (f'=IF({c("ua","id",r)}="","",IF(AND(ISNUMBER({c("ua","dm",r)}),ISNUMBER({c("ua","dl",r)}),ISNUMBER({c("ua","voh",r)}),ISNUMBER({c("ua","fohu",r)})),'
                     f'{c("ua","dm",r)}+{c("ua","dl",r)}+{c("ua","voh",r)}+{c("ua","fohu",r)},"INVALID"))'), "0.0000"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ua","id",r)}="","",IF(ISNUMBER({c("ua","upc",r)}),"OK","INVALID"))'),
    ], 6)
    T["ub"] = Tbl("ub", "Forecast UPC", "tblForecastUPC", ident("ub") + [
        a("rid", 20, "Recipe ID", "ID", "LINK", "Retrieved drivers", pmir("ub", "rid")),
        a("hrs", 12, "Standard Labour Hours", "paid hours / gross unit", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, src("ub", "mpq", "hrs", r)), "0.0000"),
        a("gross", 12, "Planned Gross Production", "gross units", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, src("ub", "mpq", "gross", r)), "#,##0"),
        a("payroll", 12, "Planned Payroll", "CAD", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, mcpx("payroll")), "#,##0.00"),
        a("sumhxg", 12, "Sum of Hours x Gross Units", "paid hours", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, mcpx("sumhxg")), "#,##0.00"),
        a("foh", 12, "Fixed Overhead Pool", "CAD / month", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, mcpx("foh")), "#,##0.00"),
        a("base", 12, "Fixed Overhead Absorption Base", "gross units", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, mcpx("base")), "#,##0"),
        a("rn", 11, "Applicable Recipe Versions", "count", "CALC", "Direct manufacturing costs",
          lambda r: W("ub", "id", r, f'COUNTIF({rg("rcost", "appid")},{c("ub", "rid")})')),
        a("dm0", 14, "Applicable Recipe Cost per Output Unit", "CAD / gross unit", "LINK", "Direct manufacturing costs",
          lambda r: W("ub", "id", r, lk(rg("rcost", "cpu"), rg("rcost", "appid"), c("ub", "rid"))), "0.0000"),
        a("dm", 12, "Direct materials", "CAD / gross unit", "CALC", "Direct manufacturing costs",
          lambda r: W("ub", "id", r, f'IF({c("ub", "rn")}=1,{c("ub", "dm0")},"INVALID")'), "0.0000"),
        a("dl", 12, "Direct labour", "CAD / gross unit", "CALC", "Direct manufacturing costs",
          lambda r: W("ub", "id", r, f'IF(AND(ISNUMBER({c("ub","hrs",r)}),ISNUMBER({c("ub","payroll",r)}),ISNUMBER({c("ub","sumhxg",r)})),IF({c("ub","sumhxg",r)}>0,{c("ub","payroll",r)}*{c("ub","hrs",r)}/{c("ub","sumhxg",r)},"INVALID"),"INVALID")'), "0.0000"),
        a("voh", 11, "Variable", "CAD / gross unit", "LINK", "Allocated overhead",
          lambda r: W("ub", "id", r, lk(rg("drv", "voh"), rg("drv", "prdid"), c("ub", "id", r))), "0.0000"),
        a("fohu", 11, "Fixed", "CAD / gross unit", "CALC", "Allocated overhead",
          lambda r: W("ub", "id", r, f'IF(AND(ISNUMBER({c("ub","foh",r)}),ISNUMBER({c("ub","base",r)})),IF({c("ub","base",r)}>0,{c("ub","foh",r)}/{c("ub","base",r)},"INVALID"),"INVALID")'), "0.0000"),
        a("upc", 16, "Gross manufacturing unit cost (forecast)", "CAD / gross unit", "CALC", "Results",
          lambda r: (f'=IF({c("ub","id",r)}="","",IF(AND(ISNUMBER({c("ub","dm",r)}),ISNUMBER({c("ub","dl",r)}),ISNUMBER({c("ub","voh",r)}),ISNUMBER({c("ub","fohu",r)})),'
                     f'{c("ub","dm",r)}+{c("ub","dl",r)}+{c("ub","voh",r)}+{c("ub","fohu",r)},"INVALID"))'), "0.0000"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ub","id",r)}="","",IF(ISNUMBER({c("ub","upc",r)}),"OK","INVALID"))'),
    ], 6)

    pk = "Retrieved from packaging composition"
    pm = lambda k: (lambda r: W("ud", "pkey", r, src("ud", "pkg", k, r)))
    U = "Unit conversion (retrieve then calculate)"
    T["ud"] = Tbl("ud", "Packaging Cost Calc", "tblPackagingLineCost", [
        a("pkey", 44, "Packaging Line Key", "key", "LINK", pk, lambda r: f'=IF({src("ud","pkg","pkey",r)}="","",{src("ud","pkg","pkey",r)})'),
        a("aid", 20, "Target ID", "ID", "LINK", pk, pm("tid")),
        a("matid", 20, "Material ID", "ID", "LINK", pk, pm("mid")),
        a("qty", 12, "Quantity per Applicable Unit", "in unit chosen", "LINK", pk, pm("qty"), "#,##0.####"),
        a("unit", 9, "Quantity Unit", "unit", "LINK", pk, pm("unit")),
        a("stage", 11, "Application Stage", "enum", "LINK", pk, pm("stage")),
        a("status", 10, "Active Status", "enum", "LINK", pk, pm("status")),
        a("pchk", 26, "Packaging Line Check", "status", "LINK", pk, pm("val")),
        a("bu", 10, "Material Base Unit", "unit", "LINK", U, lambda r: W("ud", "pkey", r, lk(rg("muc_b", "bu"), rg("muc_b", "id"), c("ud", "matid", r)))),
        a("ubase", 10, "Base Unit of Chosen Unit", "unit", "LINK", U, lambda r: W("ud", "pkey", r, ub_(c("ud", "unit", r)))),
        a("ufac", 10, "Factor of Chosen Unit", "to base unit", "LINK", U, lambda r: W("ud", "pkey", r, uf(c("ud", "unit", r)))),
        a("bfac", 10, "Factor of Material Base Unit", "to base unit", "LINK", U, lambda r: W("ud", "pkey", r, uf(c("ud", "bu", r)))),
        a("conv", 11, "Conversion Factor", "chosen unit -> base", "CALC", U,
          lambda r: (f'=IF({c("ud","pkey",r)}="","",IF(AND(ISNUMBER({c("ud","ufac",r)}),ISNUMBER({c("ud","bfac",r)}),{c("ud","ubase",r)}<>"",'
                     f'{c("ud","ubase",r)}<>"NOT FOUND",{c("ud","ubase",r)}={c("ud","bu",r)}),{c("ud","ufac",r)}/{c("ud","bfac",r)},"INVALID"))'), "#,##0.####"),
        a("qbase", 11, "Quantity in Base Unit", "base units", "CALC", U,
          lambda r: W("ud", "pkey", r, f'IF(AND(ISNUMBER({c("ud","qty",r)}),ISNUMBER({c("ud","conv",r)})),{c("ud","qty",r)}*{c("ud","conv",r)},"INVALID")'), "#,##0.####"),
        a("mcost", 14, "Material Cost per Usable Base Unit", "CAD / base unit", "LINK", "Cost",
          lambda r: W("ud", "pkey", r, lk(rg("muc_b", "cu"), rg("muc_b", "id"), c("ud", "matid", r))), "0.000000"),
        a("ext", 14, "Packaging Cost per Applicable Unit", "CAD / applicable unit", "CALC", "Cost",
          lambda r: (f'=IF({c("ud","pkey",r)}="","",IF({c("ud","status",r)}<>"Active","",IF(OR({blocking(c("ud","pchk",r))},NOT(AND(ISNUMBER({c("ud","qbase",r)}),ISNUMBER({c("ud","mcost",r)})))),"INVALID",'
                     f'{c("ud","qbase",r)}*{c("ud","mcost",r)})))'), "0.0000"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ud","pkey",r)}="","",IF({c("ud","status",r)}<>"Active","INACTIVE",IF(ISNUMBER({c("ud","ext",r)}),"OK","INVALID")))'),
    ], 8)

    def pack_stage_sum(id_cell, stage):
        return (f'IF(COUNTIFS({rg("ud","aid")},{id_cell},{rg("ud","stage")},"{stage}",{rg("ud","status")},"Active")=0,0,'
                f'IF(COUNTIFS({rg("ud","aid")},{id_cell},{rg("ud","stage")},"{stage}",{rg("ud","ext")},"INVALID")>0,"INVALID",'
                f'SUMIFS({rg("ud","ext")},{rg("ud","aid")},{id_cell},{rg("ud","stage")},"{stage}",{rg("ud","status")},"Active")))')

    fc = "Forecast (reporting month)"
    T["uc"] = Tbl("uc", "Sellable Unit Cost", "tblSellableUnitCost", ident("uc") + [
        a("pchk", 24, "Product Master Check", "status", "LINK", "Applicable yield and packaging", pmir("uc", "val")),
        a("yield", 12, "Applicable Production Yield", "% good of gross", "LINK", "Applicable yield and packaging", pmir("uc", "yield"), "0%"),
        a("pack", 13, "Production-stage packaging", "CAD / sellable unit", "CALC", "Applicable yield and packaging",
          lambda r: W("uc", "id", r, pack_stage_sum(c("uc", "id", r), "Production")), "0.0000"),
        a("sgross", 15, "Gross manufacturing unit cost (standard)", "CAD / gross unit", "LINK", "Standard",
          lambda r: W("uc", "id", r, lk(rg("ua", "upc"), rg("ua", "id"), c("uc", "id", r))), "0.0000"),
        a("ssell", 14, "Standard sellable UPC", "CAD / sellable unit", "CALC", "Standard",
          lambda r: (f'=IF({c("uc","id",r)}="","",IF(AND(ISNUMBER({c("uc","sgross",r)}),ISNUMBER({c("uc","pack",r)}),ISNUMBER({c("uc","yield",r)})),'
                     f'IF({c("uc","yield",r)}>0,{c("uc","sgross",r)}/{c("uc","yield",r)}+{c("uc","pack",r)},"INVALID"),"INVALID"))'), "0.0000"),
        a("gross", 12, "Planned Gross Production", "gross units", "LINK", fc, lambda r: W("uc", "id", r, lk(rg("mpq", "gross"), rg("mpq", "id"), c("uc", "id", r))), "#,##0"),
        a("abn", 11, "Abnormal Loss", "gross units", "LINK", fc, lambda r: W("uc", "id", r, lk(rg("mpq", "abn"), rg("mpq", "id"), c("uc", "id", r))), "#,##0"),
        a("base", 11, "Good Gross Base", "gross units", "CALC", fc,
          lambda r: W("uc", "id", r, f'IF(AND(ISNUMBER({c("uc","gross",r)}),ISNUMBER({c("uc","abn",r)})),{c("uc","gross",r)}-{c("uc","abn",r)},"INVALID")'), "#,##0"),
        a("sellq", 12, "Planned Sellable Quantity", "sellable units", "CALC", fc,
          lambda r: W("uc", "id", r, f'IF(AND(ISNUMBER({c("uc","base",r)}),ISNUMBER({c("uc","yield",r)})),ROUNDDOWN(ROUND({c("uc","base",r)}*{c("uc","yield",r)},6),0),"INVALID")'), "#,##0"),
        a("fgross", 15, "Gross manufacturing unit cost (forecast)", "CAD / gross unit", "LINK", fc,
          lambda r: W("uc", "id", r, lk(rg("ub", "upc"), rg("ub", "id"), c("uc", "id", r))), "0.0000"),
        a("alloc", 14, "Cost Allocated to Sellable Units", "CAD", "CALC", fc,
          lambda r: W("uc", "id", r, f'IF(AND(ISNUMBER({c("uc","base",r)}),ISNUMBER({c("uc","fgross",r)})),{c("uc","base",r)}*{c("uc","fgross",r)},"INVALID")'), "#,##0.00"),
        a("fmfg", 14, "Manufacturing Cost per Sellable Unit", "CAD / sellable unit", "CALC", fc,
          lambda r: (f'=IF({c("uc","id",r)}="","",IF({c("uc","gross",r)}=0,"NO PRODUCTION",IF(AND(ISNUMBER({c("uc","alloc",r)}),ISNUMBER({c("uc","sellq",r)})),'
                     f'IF({c("uc","sellq",r)}>0,{c("uc","alloc",r)}/{c("uc","sellq",r)},"INVALID"),"INVALID")))'), "0.0000"),
        a("fsell", 14, "Forecast Sellable UPC", "CAD / sellable unit", "CALC", fc,
          lambda r: (f'=IF({c("uc","id",r)}="","",IF({c("uc","gross",r)}=0,"NO PRODUCTION",IF(AND(ISNUMBER({c("uc","fmfg",r)}),ISNUMBER({c("uc","pack",r)})),'
                     f'{c("uc","fmfg",r)}+{c("uc","pack",r)},"INVALID")))'), "0.0000"),
        Col("val", "Validation", "CALC", 26, "status", "Results", cf="val",
            f=lambda r: (f'=IF({c("uc","id",r)}="","",IF({blocking(c("uc","pchk",r))},"MASTER: "&{c("uc","pchk",r)},'
                         f'IF(AND(ISNUMBER({c("uc","ssell",r)}),OR(ISNUMBER({c("uc","fsell",r)}),{c("uc","fsell",r)}="NO PRODUCTION")),"OK","INVALID")))')),
    ], 6)

    # ------------------------------------------------ COGS
    cmp_ = "Composition line (retrieved)"
    cm_ = lambda k: (lambda r: W("t0", "ckey", r, src("t0", "skc", k, r)))
    T["t0"] = Tbl("t0", "Sales Quantity Expansion", "tblCogsComposition", [
        a("ckey", 32, "SKU Line Key", "key", "LINK", cmp_, lambda r: f'=IF({src("t0","skc","ckey",r)}="","",{src("t0","skc","ckey",r)})'),
        a("skuid", 20, "Selling SKU ID", "ID", "LINK", cmp_, cm_("skuid")),
        a("prdid", 20, "Physical Product ID", "ID", "LINK", cmp_, cm_("prdid")),
        a("qty", 13, "Physical Quantity per Selling Unit", "physical units / selling unit", "LINK", cmp_, cm_("qty"), "#,##0.####"),
        a("status", 10, "Active Status", "enum", "LINK", cmp_, cm_("status")),
        a("cchk", 24, "Composition Line Check", "status", "LINK", cmp_, cm_("val")),
        a("sq", 14, "Approved Selling Quantity in Month", "selling units", "CALC", "Expansion",
          lambda r: W("t0", "ckey", r, f'SUMIFS({rg("sp","appr")},{rg("sp","skuid")},{c("t0","skuid",r)},{rg("sp","mkey")},{CT_KEY},{rg("sp","scen")},{CT_SCEN},{rg("sp","status")},"Active")'), "#,##0"),
        a("phys", 14, "Physical Units Sold through this Line", "physical units", "CALC", "Expansion",
          lambda r: W("t0", "ckey", r, f'IF({c("t0","status",r)}="Active",IF({blocking(c("t0","cchk",r))},"INVALID",{c("t0","sq",r)}*{c("t0","qty",r)}),0)'), "#,##0"),
    ], 10)

    def uc_(k):
        return lambda r: W("t1", "id", r, lk(rg("uc", k), rg("uc", "id"), c("t1", "id", r)))

    T["t1"] = Tbl("t1", "Product Quantity Calc", "tblCogsQuantity", ident("t1") + [
        a("gross", 12, "Planned Gross Production", "gross units", "LINK", "Production", uc_("gross"), "#,##0"),
        a("abn", 11, "Abnormal Loss", "gross units", "LINK", "Production", uc_("abn"), "#,##0"),
        a("sellq", 12, "Planned Sellable Quantity", "sellable units", "LINK", "Production", uc_("sellq"), "#,##0"),
        a("ndef", 11, "Normal Defects", "gross units", "CALC", "Production",
          lambda r: W("t1", "id", r, f'IF(AND(ISNUMBER({c("t1","gross",r)}),ISNUMBER({c("t1","abn",r)}),ISNUMBER({c("t1","sellq",r)})),{c("t1","gross",r)}-{c("t1","abn",r)}-{c("t1","sellq",r)},"INVALID")'), "#,##0"),
        a("sold", 15, "Approved sold quantity (from SKU composition)", "physical units", "CALC", "Demand",
          lambda r: W("t1", "id", r, f'IF(COUNTIFS({rg("t0","prdid")},{c("t1","id",r)},{rg("t0","phys")},"INVALID")>0,"INVALID",SUMIFS({rg("t0","phys")},{rg("t0","prdid")},{c("t1","id",r)}))'), "#,##0"),
        a("disp", 13, "Unsold Sellable Units Disposed", "physical units", "CALC", "Disposal and shortage",
          lambda r: W("t1", "id", r, f'IF(AND(ISNUMBER({c("t1","sellq",r)}),ISNUMBER({c("t1","sold",r)})),MAX({c("t1","sellq",r)}-{c("t1","sold",r)},0),"INVALID")'), "#,##0"),
        a("short", 13, "Shortage (sold above sellable)", "physical units", "CALC", "Disposal and shortage",
          lambda r: W("t1", "id", r, f'IF(AND(ISNUMBER({c("t1","sellq",r)}),ISNUMBER({c("t1","sold",r)})),MAX({c("t1","sold",r)}-{c("t1","sellq",r)},0),"INVALID")'), "#,##0"),
        Col("val", "Validation", "CALC", 24, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("t1","id",r)}="","",IF(NOT(ISNUMBER({c("t1","short",r)})),"INVALID",IF({c("t1","short",r)}>0,"SHORTAGE: SOLD > SELLABLE","OK")))'),
    ], 6)

    def q1(k):
        return lambda r: W("t2", "id", r, src("t2", "t1", k, r))

    def prod_cost(q, u):
        return lambda r: W("t2", "id", r, f'IF({c("t2",q,r)}=0,0,IF(AND(ISNUMBER({c("t2",q,r)}),ISNUMBER({c("t2",u,r)})),{c("t2",q,r)}*{c("t2",u,r)},"INVALID"))')

    def mul(q, u):
        return lambda r: W("t2", "id", r, f'IF(AND(ISNUMBER({c("t2",q,r)}),ISNUMBER({c("t2",u,r)})),{c("t2",q,r)}*{c("t2",u,r)},"INVALID")')

    qf = "Quantities (from Product Quantity Calc)"
    T["t2"] = Tbl("t2", "Product COGS Calc", "tblCogsProductCost", ident("t2") + [
        a("gupc", 12, "Gross UPC (forecast)", "CAD / gross unit", "LINK", "Retrieved UPC", lambda r: W("t2", "id", r, lk(rg("uc", "fgross"), rg("uc", "id"), c("t2", "id", r))), "0.0000"),
        a("mfg", 14, "Manufacturing Cost per Sellable Unit", "CAD / sellable unit", "LINK", "Retrieved UPC", lambda r: W("t2", "id", r, lk(rg("uc", "fmfg"), rg("uc", "id"), c("t2", "id", r))), "0.0000"),
        a("pack", 14, "Production-stage Packaging per Sellable Unit", "CAD / sellable unit", "LINK", "Retrieved UPC", lambda r: W("t2", "id", r, lk(rg("uc", "pack"), rg("uc", "id"), c("t2", "id", r))), "0.0000"),
        a("gross", 11, "Gross Production", "gross units", "LINK", qf, q1("gross"), "#,##0"),
        a("abn", 10, "Abnormal Loss", "gross units", "LINK", qf, q1("abn"), "#,##0"),
        a("ndef", 10, "Normal Defects", "gross units", "LINK", qf, q1("ndef"), "#,##0"),
        a("sold", 9, "Sold", "physical units", "LINK", qf, q1("sold"), "#,##0"),
        a("disp", 9, "Disposed", "physical units", "LINK", qf, q1("disp"), "#,##0"),
        a("absorbed", 13, "Manufacturing Cost Absorbed", "CAD", "CALC", "Cost", mul("gross", "gupc"), "#,##0.00"),
        a("abncost", 13, "Abnormal Loss Cost (expensed)", "CAD", "CALC", "Cost", mul("abn", "gupc"), "#,##0.00"),
        a("soldm", 13, "Sold Manufacturing Cost", "CAD", "CALC", "Cost", prod_cost("sold", "mfg"), "#,##0.00"),
        a("soldp", 13, "Sold Production-stage Packaging", "CAD", "CALC", "Cost", prod_cost("sold", "pack"), "#,##0.00"),
        a("dispm", 13, "Disposal Manufacturing Cost", "CAD", "CALC", "Cost", prod_cost("disp", "mfg"), "#,##0.00"),
        a("dispp", 13, "Disposal Production-stage Packaging", "CAD", "CALC", "Cost", prod_cost("disp", "pack"), "#,##0.00"),
        a("defm", 14, "Normal Defect Cost (memo only; already absorbed)", "CAD", "CALC", "Memo", mul("ndef", "gupc"), "#,##0.00"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("t2","id",r)}="","",IF(AND(ISNUMBER({c("t2","absorbed",r)}),ISNUMBER({c("t2","soldm",r)}),ISNUMBER({c("t2","dispm",r)}),'
                f'ISNUMBER({c("t2","soldp",r)}),ISNUMBER({c("t2","dispp",r)}),ISNUMBER({c("t2","abncost",r)})),"OK","INVALID"))')),
    ], 6)
    T["t3"] = Tbl("t3", "Sale Packaging Calc", "tblCogsSkuPackaging", [
        a("name", 46, "Selling SKU Name", "text", "LINK", "Identification", lambda r: f'=IF({src("t3","sku","id",r)}="","",{src("t3","sku","name",r)})'),
        a("id", 20, "Selling SKU ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("t3","sku","id",r)}="","",{src("t3","sku","id",r)})'),
        a("sq", 14, "Approved Selling Quantity in Month", "selling units", "CALC", "Sales",
          lambda r: W("t3", "id", r, f'SUMIFS({rg("sp","appr")},{rg("sp","skuid")},{c("t3","id",r)},{rg("sp","mkey")},{CT_KEY},{rg("sp","scen")},{CT_SCEN},{rg("sp","status")},"Active")'), "#,##0"),
        a("pk", 14, "Sale-stage Packaging per Selling Unit", "CAD / selling unit", "CALC", "Sale-stage packaging",
          lambda r: W("t3", "id", r, pack_stage_sum(c("t3", "id", r), "Sale")), "0.0000"),
        a("tot", 14, "Sale-stage Packaging Cost", "CAD", "CALC", "Sale-stage packaging",
          lambda r: W("t3", "id", r, f'IF(AND(ISNUMBER({c("t3","sq",r)}),ISNUMBER({c("t3","pk",r)})),{c("t3","sq",r)}*{c("t3","pk",r)},"INVALID")'), "#,##0.00"),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("t3","id",r)}="","",IF(ISNUMBER({c("t3","tot",r)}),IF({c("t3","pk",r)}=0,"NONE RECORDED","OK"),"INVALID"))'),
    ], 6)

    # ------------------------------------------------ coverage of positional-mirror calculation tables
    COV_PAIRS = [  # (source table, source key, calc table, calc key)
        ("price", "pkey", "muc_a", "pkey"), ("mat", "id", "muc_b", "id"), ("rc", "lkey", "rl", "lkey"), ("rv", "vkey", "rcost", "vkey"),
        ("prd", "id", "mpq", "id"), ("prd", "id", "ua", "id"), ("prd", "id", "ub", "id"), ("prd", "id", "uc", "id"),
        ("prd", "id", "t1", "id"), ("prd", "id", "t2", "id"), ("sku", "id", "t3", "id"), ("skc", "ckey", "t0", "ckey"),
        ("pkg", "pkey", "ud", "pkey"),
    ]
    cpx = lambda i: COV_PAIRS[i]
    ci = lambda r: r - TB["cov"].r0

    def cov_sheet(which):
        return lambda r: TB[COV_PAIRS[ci(r)][which]].sheet

    cvg = "Source master and its calculation sheet"
    T["cov"] = Tbl("cov", "Coverage Check", "tblCoverageCheck", [
        Col("src", "Source Sheet", "META", 28, "sheet", cvg, f=cov_sheet(0)),
        Col("calc", "Calculation Sheet", "META", 28, "sheet", cvg, f=cov_sheet(2)),
        Col("srows", "Source Table Rows", "CALC", 11, "rows (capacity)", "Row counts",
            f=lambda r: f'=ROWS({TB[COV_PAIRS[ci(r)][0]].name})'),
        Col("crows", "Calculation Table Rows", "CALC", 12, "rows (capacity)", "Row counts",
            f=lambda r: f'=ROWS({TB[COV_PAIRS[ci(r)][2]].name})'),
        Col("recs", "Source Records", "CALC", 11, "records with a key", "Record coverage",
            f=lambda r: f'=SUMPRODUCT(--({rg(COV_PAIRS[ci(r)][0], COV_PAIRS[ci(r)][1])}<>""))'),
        Col("cov", "Records Covered by a Calculation Row", "CALC", 14, "records", "Record coverage",
            f=lambda r: (f'=SUMPRODUCT(--({rg(COV_PAIRS[ci(r)][0], COV_PAIRS[ci(r)][1])}<>""),'
                         f'--(COUNTIF({rg(COV_PAIRS[ci(r)][2], COV_PAIRS[ci(r)][3])},{rg(COV_PAIRS[ci(r)][0], COV_PAIRS[ci(r)][1])})>0))')),
        Col("unc", "Uncovered Records", "CALC", 11, "records", "Record coverage", f=lambda r: f'={c("cov","recs")}-{c("cov","cov")}'),
        Col("val", "Validation", "CALC", 34, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("cov","unc")}=0,"OK","CAPACITY EXCEEDED")'),
    ], len(COV_PAIRS))

    def S(t, k):
        return f'IF(COUNTIF({rg(t,k)},"INVALID")>0,"INVALID",SUM({rg(t,k)}))'

    keys = ["absorbed", "abn", "alloc", "soldm", "dispm", "chk1", "soldp", "salep", "cous", "dispt", "abnx", "unabs", "cogs", "memo",
            "badsales", "badshort", "badupc", "badpkg", "badcal", "badcov", "badcat"]
    lines = {
        "absorbed": ("A. Manufacturing cost absorbed into production", "Sum of Product COGS Calc: gross production x forecast gross UPC"),
        "abn": ("B. Less: abnormal loss expensed", "Sum of Product COGS Calc: abnormal units x gross UPC"),
        "alloc": ("C. Cost allocated to sellable units (A - B)", "Includes the cost of normal defects"),
        "soldm": ("D. Sold manufacturing cost", "Sum of Product COGS Calc"),
        "dispm": ("E. Disposal manufacturing cost (unsold sellable units)", "Sum of Product COGS Calc"),
        "chk1": ("Check: C - (D + E)", "Must be zero"),
        "soldp": ("F. Sold production-stage packaging", "Sum of Product COGS Calc"),
        "salep": ("G. Sale-stage packaging (SKU level)", "Sum of Sale Packaging Calc"),
        "cous": ("H. Cost of units sold (D + F + G)", "Manufacturing + production packaging + sale packaging"),
        "dispt": ("I. Disposal of unsold units (E + disposal packaging)", "Disposal manufacturing + production-stage packaging"),
        "abnx": ("J. Abnormal loss (B)", "Expensed in period"),
        "unabs": ("K. Unabsorbed fixed overhead", "Retrieved from Monthly Cost Pools"),
        "cogs": ("L. Total COGS for the month (H + I + J + K)", "Company level"),
        "memo": ("Memo: normal defect cost already inside C", "Sum of Product COGS Calc memo column; not added again"),
        "badsales": ("Check: active sales lines in month that are not OK", "Count; must be zero"),
        "badshort": ("Check: products with a shortage", "Count; must be zero"),
        "badupc": ("Check: products failing unit cost validation", "Count; must be zero"),
        "badpkg": ("Check: packaging lines failing validation", "Count; must be zero"),
        "badcal": ("Check: reporting month is an active period of the Forecast Calendar", "0 = yes; must be zero"),
        "badcov": ("Check: calculation sheets cover every master record (Coverage Check)", "Count of Coverage Check rows that are not OK; must be zero"),
        "badcat": ("Check: Category Master rows that are not OK", "Count; must be zero"),
    }

    def row_of(r, key):
        return TB["t4"].r0 + keys.index(key)

    def amt(r):
        key = keys[r - TB["t4"].r0]
        A = lambda k: f'{L("t4","amt")}{row_of(r, k)}'
        if key == "absorbed":
            return "=" + S("t2", "absorbed")
        if key == "abn":
            return "=" + S("t2", "abncost")
        if key == "alloc":
            return f'=IF(AND(ISNUMBER({A("absorbed")}),ISNUMBER({A("abn")})),{A("absorbed")}-{A("abn")},"INVALID")'
        if key == "soldm":
            return "=" + S("t2", "soldm")
        if key == "dispm":
            return "=" + S("t2", "dispm")
        if key == "chk1":
            return f'=IF(AND(ISNUMBER({A("alloc")}),ISNUMBER({A("soldm")}),ISNUMBER({A("dispm")})),{A("alloc")}-{A("soldm")}-{A("dispm")},"INVALID")'
        if key == "soldp":
            return "=" + S("t2", "soldp")
        if key == "salep":
            return "=" + S("t3", "tot")
        if key == "cous":
            return f'=IF(AND(ISNUMBER({A("soldm")}),ISNUMBER({A("soldp")}),ISNUMBER({A("salep")})),{A("soldm")}+{A("soldp")}+{A("salep")},"INVALID")'
        if key == "dispt":
            return f'=IF(AND(ISNUMBER({A("dispm")}),ISNUMBER({S("t2","dispp")})),{A("dispm")}+{S("t2","dispp")},"INVALID")'
        if key == "abnx":
            return f'={A("abn")}'
        if key == "unabs":
            return f"={mcpx('unabs')}"
        if key == "cogs":
            return (f'=IF(AND(ISNUMBER({A("cous")}),ISNUMBER({A("dispt")}),ISNUMBER({A("abnx")}),ISNUMBER({A("unabs")})),'
                    f'{A("cous")}+{A("dispt")}+{A("abnx")}+{A("unabs")},"INVALID")')
        if key == "memo":
            return "=" + S("t2", "defm")
        if key == "badsales":
            return f'=COUNTIFS({rg("sp","mkey")},{CT_KEY},{rg("sp","scen")},{CT_SCEN},{rg("sp","status")},"Active",{rg("sp","val")},"<>OK")'
        if key == "badshort":
            return f'=COUNTIF({rg("t1","val")},"SHORTAGE*")'
        if key == "badupc":
            return f'=COUNTIF({rg("uc","val")},"INVALID*")+COUNTIF({rg("uc","val")},"MASTER*")'
        if key == "badpkg":
            return f'=COUNTIF({rg("ud","val")},"INVALID")'
        if key == "badcov":
            return f'=COUNTIF({rg("cov","val")},"<>OK")'
        if key == "badcat":
            return f'=SUMPRODUCT(({rg("cat","val")}<>"OK")*({rg("cat","val")}<>""))'
        return f'=IF(COUNTIFS({rg("cal","month")},{CT_KEY},{rg("cal","active")},"Yes")=1,0,1)'

    def vf(r):
        key = keys[r - TB["t4"].r0]
        A = f'{L("t4","amt")}{r}'
        V = lambda k: f'{L("t4","val")}{row_of(r, k)}'
        if key == "chk1":
            return f'=IF(ISNUMBER({A}),IF(ABS({A})<0.005,"OK","DIFFERENCE"),"INVALID")'
        if key in ("badsales", "badshort", "badupc", "badpkg", "badcal", "badcov", "badcat"):
            return f'=IF({A}=0,"OK","REVIEW")'
        if key == "cogs":
            return (f'=IF(AND(ISNUMBER({A}),{V("chk1")}="OK",{V("badsales")}="OK",{V("badshort")}="OK",{V("badupc")}="OK",{V("badpkg")}="OK",{V("badcal")}="OK",{V("badcov")}="OK",{V("badcat")}="OK"),"OK","NOT READY")')
        return f'=IF(ISNUMBER({A}),"OK","INVALID")'

    T["t4"] = Tbl("t4", "COGS Summary", "tblCogsSummary", [
        Col("line", "Line", "META", 52, "text", "Reconciliation line", f=lambda r: lines[keys[r - TB["t4"].r0]][0]),
        Col("basis", "Basis", "META", 52, "text", "Reconciliation line", f=lambda r: lines[keys[r - TB["t4"].r0]][1]),
        Col("amt", "Amount (CAD)", "CALC", 16, "CAD", "Result", fmt="#,##0.00", f=amt,
            kf=lambda r: "LINK" if keys[r - TB["t4"].r0] in ("unabs",) else "CALC"),
        Col("val", "Validation", "CALC", 14, "status", "Result", cf="val", f=vf),
    ], len(keys))

    # ------------------------------------------------ assumptions
    ASM = [
        ("CTL-SCENARIO", "Scenario", "Base", "enum", "Scenario applied to prices, recipes, plans and drivers (Category Master)"),
        ("CTL-ASOF", "As-of date", D(2026, 1, 15), "date", "Date used to choose effective-dated price and recipe records"),
        ("CTL-START", "Forecast start month", JAN, "month", "First month of the Forecast Calendar"),
        ("CTL-REPMONTH", "Reporting month", JAN, "month", "Month reported in COGS Summary (must be an active calendar month)"),
        ("CTL-HORIZON", "Forecast horizon (months)", 36, "months", "Number of active periods in the Forecast Calendar (1 to 36)"),
        ("CTL-FYSTART", "Fiscal year start month", 1, "month number", "1 = January. A fiscal year is named after the calendar year in which it ends"),
        ("CTL-REPKEY", "Reporting month key", None, "first of month", "Derived from the reporting month (never typed)"),
    ]
    T["asm"] = Tbl("asm", "Assumptions", "tblAssumptions", [
        Col("aid", "Control ID", "META", 18, "stable ID", "Control"),
        Col("name", "Setting", "META", 30, "text", "Control"),
        Col("value", "Value", "INPUT", 18, "see unit", "Setting", assume=True, cls=C_MAN,
            kf=lambda r: "CALC" if r == T["asm"].r0 + 6 else "INPUT"),
        Col("unit", "Unit", "META", 14, "text", "Control"),
        Col("note", "Meaning", "META", 80, "text", "Control", wrap=True),
    ], len(ASM), [dict(aid=i, name=n, value=v, unit=u, note=m) for i, n, v, u, m in ASM])


# ---------------------------------------------------------------- sheet registry
SHEETS = [
    ("Start Here", "GUIDE", "wf", "Operational guide: the input workflow in order, with links to every sheet.", "One workflow step", "Step"),
    ("User Guide", "GUIDE", "ug", "Business-owner guide: IDs, dropdowns, colours, what to do when something changes.", "One guide topic", "Topic"),
    ("Navigation", "GUIDE", "nav", "Worksheet register and hyperlinked navigation index.", "One worksheet", "Sheet name"),
    ("ID Dictionary", "GUIDE", "idd", "Every ID family: prefix, master, creation point, where referenced, assign / select / retrieve / derive.", "One entity or key family", "Entity"),
    ("Assumptions", "SUPPORT", "asm", "Controls: scenario, as-of date, forecast start, reporting month, horizon, fiscal-year start.", "One control", "Control ID"),
    ("Category Master", "SUPPORT", "cat", "Allowed values of the six user-selectable categories (replaces List Codes). Fixed-policy lists are inline dropdowns; derived categories are formulas.", "One allowed value of one category", "Category + Allowed Value"),
    ("Unit Conversion Master", "SUPPORT", "uni", "Units, dimension, base unit and conversion factor (replaces List Units). Source of dropdowns and conversions.", "One unit", "Unit"),
    ("Forecast Calendar", "CALC", "cal", "36 forecast periods derived from the forecast start month, horizon and fiscal-year start (replaces List Months).", "One forecast period", "Forecast Month"),
    ("Supplier Master", "DATA", "sup", "Suppliers.", "One supplier", "Supplier ID"),
    ("Ingredients Master", "DATA", "mat", "Materials: type, purchase unit, package content, usable yield, default supplier. Base unit and conversion are derived.", "One material", "Material ID"),
    ("Supplier Price Master", "DATA", "price", "Effective-dated supplier price records. Blank price = missing; 0 = confirmed zero.", "One price record", "Price Record Key (derived)"),
    ("Price Applicability Calc", "CALC", "muc_a", "Flags which price record applies (date, scenario, active, supplier).", "One price record", "Price Record Key"),
    ("Material Unit Cost", "CALC", "muc_b", "Applicable price and cost per purchase / base / usable base unit.", "One material", "Material ID"),
    ("Recipe Master", "DATA", "rm", "Recipe identity: name, type, output unit, status. One row per Recipe ID; renaming changes this one cell.", "One recipe", "Recipe ID"),
    ("Recipe Version Register", "DATA", "rv", "Recipe versions: batch output, effective dates, scenario, status. One row per Recipe ID + Version; name/type/unit retrieved from Recipe Master.", "One recipe version", "Recipe Version Key (derived)"),
    ("Recipe Composition", "DATA", "rc", "Recipe input lines: parent recipe VERSION key, input type, input ID (type-dependent, active records only), quantity, unit.", "One recipe input line", "Recipe Line Key (derived)"),
    ("Recipe Line Cost", "CALC", "rl", "Costs each composition line (ingredient or component).", "One recipe input line", "Recipe Line Key"),
    ("Recipe Unit Cost", "CALC", "rcost", "Cost per batch and per output unit of every recipe version, with the version selection (applicable / not applicable / ambiguous) for the as-of date.", "One recipe version", "Recipe Version Key"),
    ("Physical Product Master", "DATA", "prd", "Physical products: finished recipe, production policy, standard yield.", "One physical product", "Physical Product ID"),
    ("Selling SKU Master", "DATA", "sku", "Selling SKUs: what the customer buys. SKU type is derived from the composition.", "One selling SKU", "Selling SKU ID"),
    ("SKU Composition", "DATA", "skc", "Physical products inside each selling SKU (four-piece box = 2 + 2).", "One SKU contents line", "SKU Line Key (derived)"),
    ("Packaging Composition", "DATA", "pkg", "Packaging materials: target type, target ID (type-dependent dropdown), material, quantity. Stage and driver are derived.", "One packaging line", "Packaging Line Key (derived)"),
    ("Sales Channel Master", "DATA", "chn", "Sales channels.", "One channel", "Channel ID"),
    ("Activity Master", "DATA", "act", "Events and activities.", "One event / activity", "Activity ID"),
    ("Supply Pool Master", "DATA", "pool", "Supply pools (one per selling day, or a labelled monthly approximation).", "One supply pool", "Supply Pool ID"),
    ("Labour Master", "DATA", "lab", "Labour roles: base wage, employer burden; loaded wage is derived (illustrative assumptions).", "One labour role", "Labour ID"),
    ("Monthly Production Drivers", "DATA", "mpool", "Monthly planned hours, fixed overhead pool, normal capacity by labour role (illustrative assumptions).", "One month, scenario", "Month-Scenario Key (derived)"),
    ("Standard Product Drivers", "DATA", "drv", "Standard labour hours and variable overhead per gross unit (illustrative assumptions).", "One physical product", "Physical Product ID"),
    ("Production Plan", "DATA", "pp", "Gross production and abnormal loss by month, event, product.", "One production plan line", "Operational Key (derived)"),
    ("Sales Plan", "DATA", "sp", "Requested and approved selling quantity by month, event, channel, SKU.", "One sales plan line", "Month + Event + Channel + SKU"),
    ("Monthly Production Quantity", "CALC", "mpq", "Reporting-month gross production, abnormal loss and labour-hour base per product.", "One physical product", "Product ID"),
    ("Monthly Cost Pools", "CALC", "mcp", "Reporting-month payroll, overhead pool, absorption base, absorbed and unabsorbed overhead.", "One reporting month", "Month-Scenario Key"),
    ("Standard UPC", "CALC", "ua", "Standard gross manufacturing unit cost per physical product.", "One physical product", "Product ID"),
    ("Forecast UPC", "CALC", "ub", "Forecast gross manufacturing unit cost per physical product for the reporting month.", "One physical product", "Product ID"),
    ("Packaging Cost Calc", "CALC", "ud", "Packaging line costing for both stages with unit conversion.", "One packaging line", "Packaging Line Key"),
    ("Sellable Unit Cost", "CALC", "uc", "Applicable yield, production-stage packaging, standard and forecast sellable UPC.", "One physical product", "Product ID"),
    ("Sales Quantity Expansion", "CALC", "t0", "Approved selling quantity x SKU composition = physical units sold.", "One SKU contents line", "SKU Line Key"),
    ("Product Quantity Calc", "CALC", "t1", "Gross, abnormal, normal defects, sellable, sold, disposed, shortage per product.", "One physical product", "Product ID"),
    ("Product COGS Calc", "CALC", "t2", "Sold manufacturing, disposal and abnormal-loss costs per product (UPC retrieved).", "One physical product", "Product ID"),
    ("Sale Packaging Calc", "CALC", "t3", "Sale-stage packaging cost per selling SKU.", "One selling SKU", "Selling SKU ID"),
    ("Coverage Check", "CALC", "cov", "Overflow detection: every master record must be covered by a calculation row within the approved capacity; CAPACITY EXCEEDED blocks COGS.", "One master / calculation sheet pair", "Calculation Sheet + Source Sheet"),
    ("COGS Summary", "OUTPUT", "t4", "Company-level COGS reconciliation for the reporting month.", "One reconciliation line", "Line"),
]
GUIDE_KEYS = {"wf", "ug", "nav", "idd"}

EXTRA_NOTES = {
    "Recipe Master": [
        "One row per Recipe ID. Type the name, type and output unit here once. Renaming a recipe means changing this one Name cell; every version and composition line retrieves it.",
        "Active status on the Master retires the recipe identity. Versions and composition lines that still reference it are flagged.",
    ],
    "Recipe Version Register": [
        "One row per Recipe ID + Version. Choose the Recipe ID from Recipe Master; name, type and output unit are retrieved. Enter batch output, effective dates, scenario and status.",
        "Versions of one recipe must not overlap in the same scenario. A version applies on the as-of date only if it is Active, in the model scenario and inside its dates (inclusive).",
    ],
    "Recipe Composition": [
        "Choose the parent Recipe Version Key, then the Input Type, then the Input ID (full master lists; Validation enforces Active and type). Component Recipe inputs name a Recipe ID; the applicable version is resolved by the as-of date. Only Component recipes may be inputs; nesting and self-reference are blocked.",
        "Pick the parent recipe ID, then the Input Type, then the Input ID. The Input ID dropdown lists material IDs for Ingredient and recipe IDs for Component Recipe; names, unit and eligibility are retrieved.",
        "A wrong type/ID pair or an ineligible input (for example a packaging material used as an ingredient) is flagged in Validation and blocks the recipe cost; it is never silently ignored.",
    ],
    "Packaging Composition": [
        "Pick the Target Type, then the Target ID (physical product IDs for Physical Product, selling SKU IDs for Selling SKU). Application stage and consumption driver are derived from the Target Type.",
    ],
    "Sales Plan": [
        "Requested quantity = customer demand; approved quantity = management plan and drives COGS (cannot exceed requested). Choose IDs from dropdowns; names appear in the green columns.",
        "The supply pool is found automatically when the event has exactly one pool; otherwise choose a pool ID.",
    ],
    "Production Plan": ["Gross = units started; abnormal loss = gross units lost beyond the normal yield loss. The pool is found automatically when the event has one pool."],
    "Ingredients Master": [
        "Enter package content quantity and unit ONLY for package purchase units (box, tin, bag, pack, case, sleeve). Base unit and base units per purchase unit are derived from the Unit Conversion Master.",
    ],
    "Category Master": [
        "To add an allowed value, type it in the next empty row directly after the last value of its category (keep each category in one contiguous block, no blank rows). Validation reads CATEGORY BLOCK SPLIT if a value is placed away from its block. Never delete a value that is in use.",
    ],
    "Unit Conversion Master": [
        "Each dimension has one factor-1 base unit (g, ml, piece, cup). Package units have no universal factor; their content is entered on the material.",
    ],
    "Forecast Calendar": ["No entry. Change the start month, horizon or fiscal-year start on the Assumptions sheet."],
    "Monthly Cost Pools": ["The loaded wage is retrieved by Labour ID from the Labour Master (base wage plus employer burden)."],
}


def sheet_notes(ws, name, cls, purpose):
    ws.sheet_view.showGridLines = False
    ws["B1"] = name
    ws["B1"].font = F_TITLE
    ws["B2"] = f"{cls} - {purpose}"
    ws["B3"] = ("ILLUSTRATIVE DEMO layout prototype v6 - not a calculation engine. "
                "Blue = input | Green = retrieval | Black = local calculation | Yellow fill = ASSUMPTION.")
    for r in (2, 3):
        ws.cell(r, 2).font = F_NOTE
    ws["B4"] = "<< Back to Navigation" if name != "Navigation" else "<< Back to Start Here"
    ws["B4"].hyperlink = "#'Navigation'!A1" if name != "Navigation" else "#'Start Here'!A1"
    ws["B4"].font = F_NAV
    row = 5
    for t in EXTRA_NOTES.get(name, []):
        ws.cell(row, 2, t).font = F_NOTE
        row += 1
    ws.column_dimensions["A"].width = 2
    return row + 1


def ids_rows():
    # entity, prefix, naming convention, example, master, when created, where referenced, user action, uniqueness / stability
    R = [
        ("Supplier", "SUP-", "SUP- + short readable word", "SUP-HANA", "Supplier Master", "Before the first purchase", "Ingredients Master (default supplier), Supplier Price Master", "ASSIGNED once; then SELECTED", "Unique; never changes when the name changes; never reused"),
        ("Material (ingredient, packaging, consumable)", "MAT-", "MAT- + short readable word", "MAT-RICEFLOUR", "Ingredients Master", "At material registration, before prices or recipes", "Supplier Price Master, Recipe Composition, Packaging Composition, Material Unit Cost", "ASSIGNED once; then SELECTED", "Unique; stable; never reused"),
        ("Recipe (component or finished)", "RCP-", "RCP- + short readable word", "RCP-MOCHISKIN", "Recipe Master", "When a recipe is defined", "Recipe Version Register, Recipe Composition (input), Physical Product Master", "ASSIGNED once; then SELECTED", "Unique on Recipe Master; never changes when the name changes"),
        ("Recipe version", "(none: derived key)", "recipe ID / version label", "RCP-MOCHISKIN/v2", "Recipe Version Register", "Each time a recipe changes from a date", "Recipe Composition (parent), Recipe Line Cost, Recipe Unit Cost", "DERIVED from the selected Recipe ID and typed Recipe Version", "Unique per recipe ID and version; effective dates must not overlap within a scenario"),
        ("Physical product", "PRD-", "PRD- + short readable word", "PRD-STRAWBERRY", "Physical Product Master", "When a product is made", "Production Plan, SKU Composition, Packaging Composition, Standard Product Drivers, UPC and COGS sheets", "ASSIGNED once; then SELECTED", "Unique; one finished recipe per product"),
        ("Selling SKU", "SKU-", "SKU- + short readable word", "SKU-BOX4", "Selling SKU Master", "When customers can buy it", "Sales Plan, SKU Composition, Packaging Composition, COGS sheets", "ASSIGNED once; then SELECTED", "Unique; a physical product and a selling SKU are different things"),
        ("Sales channel", "CH-", "CH- + short readable word", "CH-RETAIL", "Sales Channel Master", "Before sales in that channel", "Sales Plan", "ASSIGNED once; then SELECTED", "Unique; stable"),
        ("Event or activity", "ACT-", "ACT- + short readable word", "ACT-BLOSSOM", "Activity Master", "When an event or standing activity is planned", "Sales Plan, Production Plan, Supply Pool Master", "ASSIGNED once; then SELECTED", "Unique; stable"),
        ("Supply pool", "POOL-", "POOL- + event word + day or month", "POOL-BLOSSOM-D1", "Supply Pool Master", "One per selling day, or one labelled monthly approximation", "Sales Plan and Production Plan pool matching", "ASSIGNED once; then SELECTED; found automatically when the event has one pool", "Unique; non-storable daifuku needs one pool per day"),
        ("Labour role", "LAB-", "LAB- + short readable word", "LAB-BAKER", "Labour Master", "When a labour role is defined", "Monthly Production Drivers, Monthly Cost Pools", "ASSIGNED once; then SELECTED", "Unique; wage changes edit the role, not its ID"),
        ("Unit", "(the unit symbol)", "Short symbol", "kg, g, piece, box", "Unit Conversion Master", "When a new unit is needed", "Ingredients Master, Recipe Composition, Packaging Composition, Recipe Master", "ASSIGNED once; then SELECTED", "Unique; symbol is the key"),
        ("Forecast month", "(first day of month)", "Date, first of month", "2026-01-01", "Forecast Calendar", "Derived from Assumptions", "Production Plan, Sales Plan, Monthly Production Drivers", "DERIVED; SELECTED from dropdown", "Unique; follows the forecast start month"),
        ("Category value", "(category + allowed value)", "Text", "Status / Active", "Category Master", "When a new allowed value is needed", "Every enumerated dropdown", "ASSIGNED once; then SELECTED", "Unique within its category"),
        ("Supplier price record", "(none: derived key)", "material / supplier / scenario / effective-from", "MAT-RICEFLOUR/SUP-HANA/Base/2026-01-01", "Supplier Price Master", "Each time a price is agreed", "Price Applicability Calc, Material Unit Cost", "DERIVED from the selected IDs and date", "Unique per material, supplier, scenario and start date"),
        ("Recipe line", "(none: derived key)", "parent recipe version / input", "RCP-MOCHISKIN/v1/MAT-SUGAR", "Recipe Composition", "When an input is added to a recipe", "Recipe Line Cost", "DERIVED from the selected IDs", "Unique per parent recipe and input"),
        ("SKU composition line", "(none: derived key)", "selling SKU / physical product", "SKU-BOX4/PRD-MATCHA", "SKU Composition", "When a SKU's contents are defined", "Sales Quantity Expansion", "DERIVED from the selected IDs", "Unique per SKU and product"),
        ("Packaging composition line", "(none: derived key)", "target type / target / material", "Selling SKU/SKU-BOX4/MAT-GIFTBOX4", "Packaging Composition", "When packaging is specified", "Packaging Cost Calc", "DERIVED from the selected IDs", "Unique per target and material"),
        ("Production plan line", "(none: derived key)", "scenario | month | pool | product", "Base|2026-01|POOL-OPENING-JAN|PRD-MATCHA", "Production Plan", "When a plan line is entered", "Monthly Production Quantity", "DERIVED from the selected IDs", "Unique per scenario, month, pool and product"),
        ("Monthly driver row", "(none: derived key)", "scenario | month", "Base|2026-01", "Monthly Production Drivers", "When a month's drivers are entered", "Monthly Cost Pools", "DERIVED from month and scenario", "Unique per scenario and month"),
        ("Assumption / control", "CTL-", "CTL- + setting word", "CTL-REPMONTH", "Assumptions", "Fixed by the workbook design", "Named controls Ctl_*", "Control ID is fixed text", "Unique; do not change"),
    ]
    return R


WF_STEPS = [
    ("Assumptions", "Set scenario, as-of date, forecast start month, reporting month, horizon and fiscal-year start.", "Scenario, reporting month", "-", "Forecast Calendar updates"),
    ("Category Master", "Review the allowed values (rarely changed). Type new values directly after the last value of their category.", "-", "-", "Validation (OK / INCOMPLETE / DUPLICATE VALUE / CATEGORY BLOCK SPLIT)"),
    ("Unit Conversion Master", "Review units and conversion factors (rarely changed).", "Dimension", "-", "Validation"),
    ("Supplier Master", "Register suppliers: assign a Supplier ID once, then enter the name.", "Status", "-", "Validation"),
    ("Ingredients Master", "One row per material: ID, name, type, purchase unit, package content (package units only), usable yield, default supplier ID.", "Type, units, supplier ID, status", "Supplier name; base unit and conversion (derived)", "Validation column"),
    ("Supplier Price Master", "One row per effective-dated price record. Leave price BLANK if unknown; enter 0 only if confirmed free.", "Material ID, supplier ID, scenario, status", "Material name, supplier name, purchase unit, record key", "Validation column"),
    ("Price Applicability Calc", "No entry. Flags the applicable price record.", "-", "Everything from Supplier Price Master", "Applicable flag"),
    ("Material Unit Cost", "No entry. Price status and cost chain purchase unit > base unit > usable base unit.", "-", "All", "OK / CONFIRMED ZERO / MISSING PRICE / NO PRICE RECORD / AMBIGUOUS PRICE"),
    ("Recipe Master", "One row per recipe: ID, name, type, output unit, status.", "Type, unit, status", "-", "Validation"),
    ("Recipe Version Register", "One row per version: Recipe ID, version, batch output, effective dates, scenario, status.", "Recipe ID, scenario, status", "Name/type/unit from Master; version key (derived)", "Validation (overlap, duplicate version, date order)"),
    ("Recipe Composition", "One row per input: parent recipe version key, input type, input ID, quantity, unit.", "Parent version key, input type, input ID, unit, status", "Names, input base unit, conversion factor, line key", "Validation"),
    ("Recipe Line Cost", "No entry. Costs every composition line.", "-", "All", "Validation"),
    ("Recipe Unit Cost", "No entry. Cost per batch and per output unit of every version; shows which version applies at the as-of date.", "-", "All", "Version Selection and Validation per version"),
    ("Physical Product Master", "One row per physical product linked to a finished recipe ID, with standard yield.", "Recipe ID, policies, status", "Recipe name, physical unit", "Validation"),
    ("Selling SKU Master", "One row per selling SKU. SKU type is derived.", "Selling unit, status", "Physical units per selling unit, SKU type", "Validation"),
    ("SKU Composition", "Contents of each SKU (four-piece box = 2 strawberry + 2 matcha).", "SKU ID, product ID, status", "Names, unit, line key", "Validation"),
    ("Packaging Composition", "Packaging by target: choose Target Type, Target ID, material ID, quantity, unit.", "Target type, target ID, material ID, unit", "Names, stage, driver, line key", "Validation"),
    ("Sales Channel Master", "Register channels.", "Status", "-", "Validation"),
    ("Activity Master", "Register events and activities.", "Type, dates, status", "-", "Validation"),
    ("Supply Pool Master", "One pool per selling day for multi-day events; one labelled monthly pool otherwise.", "Activity ID, granularity", "Activity name", "Validation"),
    ("Labour Master", "ASSUMPTION: labour roles, base wage and employer burden.", "-", "Loaded wage (derived)", "Validation"),
    ("Monthly Production Drivers", "ASSUMPTION: planned paid hours, fixed overhead pool, normal capacity per month.", "Month, scenario, labour ID", "Labour name, key", "Validation"),
    ("Standard Product Drivers", "ASSUMPTION: standard labour hours and variable overhead per gross unit.", "Product ID", "Product name", "Validation"),
    ("Production Plan", "Gross production and abnormal loss by month, event, product.", "Month, event ID, pool ID, product ID", "Names, pool used, operational key", "Validation"),
    ("Sales Plan", "Month, event, channel, SKU, requested and approved quantity.", "Month, event ID, channel ID, SKU ID, pool ID", "Names, unit, pool used", "Validation per row"),
    ("Forecast Calendar", "No entry. 36 periods derived from the Assumptions.", "-", "All", "Active period flag"),
    ("Monthly Production Quantity", "No entry. Reporting-month gross, abnormal loss, labour-hour base.", "-", "All", "-"),
    ("Monthly Cost Pools", "No entry. Payroll, absorption base, absorbed and unabsorbed fixed overhead.", "-", "All", "Validation"),
    ("Standard UPC", "No entry. One row per product.", "-", "All", "Validation"),
    ("Forecast UPC", "No entry. One row per product for the reporting month.", "-", "All", "Validation"),
    ("Packaging Cost Calc", "No entry. Packaging line costing with unit conversion.", "-", "All", "Validation"),
    ("Sellable Unit Cost", "No entry. Standard and forecast sellable UPC.", "-", "All", "Validation"),
    ("Sales Quantity Expansion", "No entry. Approved SKU quantity x SKU composition.", "-", "All", "-"),
    ("Product Quantity Calc", "No entry. Quantity reconciliation per product.", "-", "All", "Shortage flag"),
    ("Product COGS Calc", "No entry. Sold, disposal and abnormal-loss costs per product.", "-", "All", "Validation"),
    ("Sale Packaging Calc", "No entry. Sale-stage packaging per SKU.", "-", "All", "Validation"),
    ("Coverage Check", "No entry. Confirms that every master record has a row on each row-aligned calculation sheet.", "-", "All", "Validation: OK / CAPACITY EXCEEDED"),
    ("COGS Summary", "No entry. Company-level reconciliation for the reporting month.", "-", "All", "Company check = OK"),
]

UG_ROWS = [
    ("What this workbook is", "A layout prototype of the Atelier Mochi cost model: every sheet holds exactly one table, and every record is identified by a stable ID. The figures are illustrative demo data."),
    ("Names and IDs", "Every record has a Name and an ID in separate columns. The ID (for example MAT-RICEFLOUR) is the permanent identity. The name is only a label and may be changed at any time without breaking any calculation."),
    ("Choosing a record", "Wherever another record is needed, click the ID cell and choose the ID from the dropdown (the master ID column itself — there is no compacted Active list on the master). The matching name appears automatically in the green cell next to it."),
    ("Type-dependent dropdowns", "In Recipe Composition choose the Input Type first; the Input ID list then shows material IDs or recipe IDs. In Packaging Composition choose the Target Type first; the Target ID list then shows physical products or selling SKUs. Dropdowns list the full master; Validation flags inactive or wrong-type choices and never silently costs them."),
    ("Colours", "Blue text = you type or choose it. Green text = looked up automatically from another sheet. Black text = calculated on the sheet. Yellow fill = illustrative assumption to be confirmed."),
    ("Adding a new record", "Go to its Master sheet and type a new unique ID in the first empty spare row of the table (capital letters, digits and hyphens only, for example MAT-OATMILK). Capacities are fixed and preallocated: the matching calculation sheet already has formula rows for every spare master row, so no CALC sheet needs editing. The new ID appears in the dropdown at once. If you somehow exceed capacity, Coverage Check reads CAPACITY EXCEEDED and COGS Summary reads NOT READY. If Validation does not say OK, fix the row."),
    ("Renaming a record", "Change only the Name cell. Nothing else changes because every sheet uses the ID."),
    ("Retiring a record", "Set Active status to Inactive. Never delete the row and never reuse its ID. Inactive records stay in the dropdown list (the list is the master itself); Validation flags any still-referenced inactive ID. Deactivating a row never writes another record's ID into that row."),
    ("Recipe versions", "Recipe identity lives on Recipe Master (name, type, output unit). A dated change is a NEW ROW on Recipe Version Register with the same Recipe ID, a new version label and its own effective dates (for example Mochi skin v1 to 30 June, v2 from 1 July). Renaming changes only the Master Name cell. Composition lines belong to one version. Overlaps, gaps and duplicates are flagged and block COGS."),
    ("What not to do", "Do not change an ID after it is used. Do not reuse a retired ID. Do not type names where an ID is asked. Do not type over black or green cells."),
    ("Sorting", "You may sort or filter a Master. Calculation sheets mirror the master row by row but every lookup uses the ID, so results do not change."),
    ("Units and packages", "Units and their conversions live in the Unit Conversion Master. For package units (box, tin, bag, pack, case, sleeve) enter the package content on the material (for example 1 tin = 100 g). Base unit and conversion are derived."),
    ("Forecast months", "Set the forecast start month, horizon and fiscal-year start on Assumptions. The Forecast Calendar and every month dropdown follow."),
    ("Prices", "Leave the price blank if it is unknown (flagged MISSING PRICE). Enter 0 only for a confirmed free item (CONFIRMED ZERO)."),
    ("Reading the checks", "Every master and every composition sheet has a Validation column. OK means the row is usable. Any other text names the problem. COGS Summary shows NOT READY until every check is clear, including Coverage Check and the Category Master audit."),
    ("What is still open", "Excel behaviour (dropdown display, recalculation) has not been confirmed on a desktop copy of Excel. The workbook is a layout prototype, not the final model."),
]


def define_guides(deps):
    T = TB
    T["wf"] = Tbl("wf", "Start Here", "tblWorkflow", [
        Col("step", "Step", "META", 7, "number", "Workflow step"),
        Col("sheet", "Sheet (click to open)", "META", 30, "link", "Workflow step", link=lambda row: f"#'{row['sheet']}'!A1"),
        Col("what", "What you do", "META", 70, "text", "Instruction", wrap=True),
        Col("dd", "Dropdowns used", "META", 34, "text", "Instruction", wrap=True),
        Col("ret", "Retrieved automatically (green)", "META", 36, "text", "Instruction", wrap=True),
        Col("chk", "Result or check", "META", 40, "text", "Instruction", wrap=True),
    ], len(WF_STEPS), [dict(step=i + 1, sheet=s, what=w, dd=d, ret=r, chk=k) for i, (s, w, d, r, k) in enumerate(WF_STEPS)])
    T["ug"] = Tbl("ug", "User Guide", "tblUserGuide", [
        Col("topic", "Topic", "META", 30, "text", "Guide", wrap=True),
        Col("text", "What to know", "META", 130, "text", "Guide", wrap=True),
    ], len(UG_ROWS), [dict(topic=t, text=x) for t, x in UG_ROWS])
    T["idd"] = Tbl("idd", "ID Dictionary", "tblIDDictionary", [
        Col("entity", "Entity", "META", 28, "text", "Entity", wrap=True),
        Col("prefix", "ID Prefix", "META", 18, "text", "Entity", wrap=True),
        Col("conv", "Naming Convention", "META", 28, "text", "Entity", wrap=True),
        Col("example", "Example", "META", 34, "text", "Entity", wrap=True),
        Col("owner", "Authoritative Master", "META", 28, "sheet", "Ownership", wrap=True),
        Col("created", "When Created", "META", 34, "text", "Ownership", wrap=True),
        Col("refd", "Where Referenced", "META", 44, "text", "Usage", wrap=True),
        Col("action", "Assigned / Selected / Derived", "META", 32, "text", "Usage", wrap=True),
        Col("rule", "Uniqueness and Stability", "META", 44, "text", "Usage", wrap=True),
    ], len(ids_rows()), [dict(entity=e, prefix=p, conv=cv, example=ex, owner=o, created=cr, refd=rf, action=ac, rule=ru)
                         for e, p, cv, ex, o, cr, rf, ac, ru in ids_rows()])
    reg_rows = []
    for name, cls, key, purpose, gran, pk in SHEETS:
        reg_rows.append(dict(sheet=name, cls=cls, tname=GUIDE_NAMES.get(key) or TB[key].name, purpose=purpose, gran=gran, pk=pk,
                             up=", ".join(deps.get(name, [])) or "-", n=1, tr=f"{GUIDE_CAP.get(key) or TB[key].cap} rows"))
    T["nav"] = Tbl("nav", "Navigation", "tblNavigation", [
        Col("sheet", "Worksheet (click to open)", "META", 30, "link", "Worksheet", link=lambda row: f"#'{row['sheet']}'!A1"),
        Col("cls", "Class", "META", 10, "DATA / CALC / OUTPUT / SUPPORT / GUIDE", "Worksheet"),
        Col("tname", "Table name", "META", 28, "text", "Worksheet"),
        Col("purpose", "Purpose", "META", 70, "text", "Description", wrap=True),
        Col("gran", "Row granularity", "META", 28, "text", "Description", wrap=True),
        Col("pk", "Primary key", "META", 28, "text", "Description", wrap=True),
        Col("up", "Upstream sheets (derived from formulas and dropdowns)", "META", 70, "text", "Dependencies", wrap=True),
        Col("n", "Logical tables on sheet", "META", 12, "count", "Rule check"),
        Col("tr", "Table capacity", "META", 12, "rows", "Rule check"),
    ], len(reg_rows), reg_rows)


GUIDE_NAMES = {"wf": "tblWorkflow", "ug": "tblUserGuide", "idd": "tblIDDictionary", "nav": "tblNavigation"}
GUIDE_CAP = {"wf": len(WF_STEPS), "ug": len(UG_ROWS), "idd": len(ids_rows()), "nav": len(SHEETS)}


def uniform_formula(T, col):
    """Formula text if every data row of the column holds the same formula (a table calculated column)."""
    if not col.f or col.kind == "META":
        return None
    texts = {col.f(r) for r in range(T.r0, T.r1 + 1)}
    if len(texts) == 1:
        f = texts.pop()
        if isinstance(f, str) and f.startswith("="):
            return f[1:]
    return None


def write_table(ws, T):
    gr, ur, hr = T.top, T.top + 1, T.top + 2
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
            kind = col.kf(r) if col.kf else col.kind
            cell.font = FONTS[kind]
            cell.border = THIN
            if col.f:
                cell.value = col.f(r)
            else:
                v = row.get(col.key)
                if v is not None:
                    cell.value = v
                if col.assume and kind == "INPUT":
                    cell.fill = FILL_ASSUME
            if col.link and cell.value:
                tgt = col.link(row)
                if tgt:
                    cell.hyperlink = tgt
                    cell.font = V3.F_LINKCELL
            if col.fmt:
                cell.number_format = col.fmt
            if col.wrap:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    tab = Table(displayName=T.name, ref=f"B{hr}:{get_column_letter(1 + len(T.cols))}{T.r1}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
    tab._initialise_columns()
    for i, col in enumerate(T.cols):
        tab.tableColumns[i].name = col.header
        fx = uniform_formula(T, col)
        if fx:
            tab.tableColumns[i].calculatedColumnFormula = TableFormula(attr_text=fx)
    ws.add_table(tab)
    for i, col in enumerate(T.cols):
        letter = get_column_letter(2 + i)
        rng = f"{letter}{T.r0}:{letter}{T.r1}"
        if col.dv:
            d = dict(col.dv)
            f1 = d["formula1"]
            if callable(f1):
                f1 = f1(T)
            if not f1.startswith('"'):
                f1 = f1.lstrip("=")
            dv = DataValidation(type=d["type"], operator=d.get("operator"), formula1=f1, formula2=d.get("formula2"),
                                allow_blank=True, showErrorMessage=True, showInputMessage=True,
                                errorTitle=d.get("title", "Invalid"), error=d.get("msg", "Invalid entry"),
                                promptTitle=d.get("title", ""), prompt=d.get("msg", ""))
            dv.add(rng)
            ws.add_data_validation(dv)
        if col.cf == "val":
            ws.conditional_formatting.add(rng, FormulaRule(
                formula=[f'AND({letter}{T.r0}<>"",{letter}{T.r0}<>"OK",{letter}{T.r0}<>"NONE RECORDED",{letter}{T.r0}<>"INACTIVE",{letter}{T.r0}<>"NO PRODUCTION",{letter}{T.r0}<>"NOT APPLICABLE")'],
                fill=FILL_RED))
        elif col.cf == "price":
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{letter}{T.r0}="CONFIRMED ZERO"'], fill=FILL_AMBER))
            ws.conditional_formatting.add(rng, FormulaRule(
                formula=[f'AND({letter}{T.r0}<>"",{letter}{T.r0}<>"OK",{letter}{T.r0}<>"CONFIRMED ZERO")'], fill=FILL_RED))
    ws.freeze_panes = f"B{T.r0}"


def trimmed(col_ref, count_expr):
    return f"INDEX({col_ref},1):INDEX({col_ref},MAX(1,{count_expr}))"


def name_defs():
    """Defined names: direct trimmed columns of the authoritative masters (no compacted Rank/ID List)."""
    out = {}
    direct = [
        ("Rng_SupplierID", "sup", "id"),
        ("Rng_ChannelID", "chn", "id"),
        ("Rng_ActivityID", "act", "id"),
        ("Rng_PoolID", "pool", "id"),
        ("Rng_LabourID", "lab", "id"),
        ("Rng_MaterialID", "mat", "id"),
        ("Rng_RecipeID", "rm", "id"),
        ("Rng_RecipeVersionKey", "rv", "vkey"),
        ("Rng_ProductID", "prd", "id"),
        ("Rng_SKUID", "sku", "id"),
    ]
    for nm, t, k in direct:
        out[nm] = trimmed(rg(t, k), f'COUNTA({rg(t, k)})')
    out["Rng_Unit"] = trimmed(rg("uni", "unit"), f'COUNTA({rg("uni","unit")})')
    out["Rng_ForecastMonth"] = trimmed(rg("cal", "month"), f'MIN({CT_HOR},ROWS({rg("cal","month")}))')
    for cat, items in CATS:
        first = f'MATCH("{cat}",{rg("cat","cat")},0)'
        out[CAT_NAME[cat]] = (f'INDEX({rg("cat","value")},{first}):INDEX({rg("cat","value")},{first}+COUNTIF({rg("cat","cat")},"{cat}")-1)')
    return out


def finalize(wb):
    ws = wb["Assumptions"]
    A = TB["asm"]
    vcol, r0 = A.letter["value"], A.r0
    ws[f"{vcol}{r0 + 6}"] = f"=DATE(YEAR({vcol}{r0 + 3}),MONTH({vcol}{r0 + 3}),1)"
    for off, fmt in ((1, "yyyy-mm-dd"), (2, "mmm yyyy"), (3, "mmm yyyy"), (6, "yyyy-mm")):
        ws[f"{vcol}{r0 + off}"].number_format = fmt
    dvs = [
        (f"{vcol}{r0}", dict(type="list", formula1=CAT_NAME["Scenario"], error="Pick a scenario from the list.")),
        (f"{vcol}{r0 + 1}", dict(type="date", operator="between", formula1="36526", formula2="73415", error="Enter a valid date.")),
        (f"{vcol}{r0 + 2}", dict(type="date", operator="between", formula1="36526", formula2="73415", error="Enter a valid date.")),
        (f"{vcol}{r0 + 3}", dict(type="list", formula1="Rng_ForecastMonth", error="Pick a month from the Forecast Calendar.")),
        (f"{vcol}{r0 + 4}", dict(type="whole", operator="between", formula1="1", formula2="36", error="Enter a whole number from 1 to 36.")),
        (f"{vcol}{r0 + 5}", dict(type="whole", operator="between", formula1="1", formula2="12", error="Enter a month number from 1 to 12.")),
    ]
    for addr, d in dvs:
        dv = DataValidation(allow_blank=False, showErrorMessage=True, errorTitle="Invalid", **d)
        dv.add(addr)
        ws.add_data_validation(dv)
    asm = "'Assumptions'!$%s$%d"
    for nm, off in ((CT_SCEN, 0), (CT_ASOF, 1), (CT_START, 2), (CT_REP, 3), (CT_HOR, 4), (CT_FY, 5), (CT_KEY, 6)):
        wb.defined_names[nm] = DefinedName(nm, attr_text=asm % (vcol, r0 + off))
    for nm, text in name_defs().items():
        wb.defined_names[nm] = DefinedName(nm, attr_text=text)


def build(out_path=None):
    TB.clear()
    wb = Workbook()
    names = [s[0] for s in SHEETS]
    wb.active.title = names[0]
    for n in names[1:]:
        wb.create_sheet(n)
    define_tables()
    deps = {}
    for pass_no in (1, 2):
        define_guides(deps if pass_no == 2 else {})
        scratch = Workbook() if pass_no == 1 else wb
        if pass_no == 1:
            scratch.active.title = names[0]
            for n in names[1:]:
                scratch.create_sheet(n)
        for name, cls, key, purpose, gran, pk in SHEETS:
            top = sheet_notes(scratch[name], name, cls, purpose)
            TB[key].place(top)
        for name, cls, key, purpose, gran, pk in SHEETS:
            ws = scratch[name]
            write_table(ws, TB[key])
            ws.sheet_properties.tabColor = CLASS_TAB[cls]
        finalize(scratch)
        if pass_no == 1:
            known = set(names)
            tbl_sheet = {T.name: T.sheet for T in TB.values()}
            tbl_re = re.compile(r"\b(" + "|".join(sorted(tbl_sheet, key=len, reverse=True)) + r")\[")
            name_sheet = {}
            for nm, dn in scratch.defined_names.items():
                m = re.match(r"'([^']+)'!", dn.attr_text) or tbl_re.search(dn.attr_text)
                if m:
                    name_sheet[nm] = m.group(1) if m.group(1) in known else tbl_sheet[m.group(1)]
            for ws in scratch:
                refs = set()
                texts = []
                for row in ws.iter_rows():
                    for cell in row:
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            texts.append(cell.value)
                for dv in ws.data_validations.dataValidation:
                    texts.append(dv.formula1 or "")
                for t in texts:
                    for m in re.finditer(r"'([^']+)'!", t):
                        if m.group(1) in known and m.group(1) != ws.title:
                            refs.add(m.group(1))
                    for m in tbl_re.finditer(t):
                        if tbl_sheet[m.group(1)] != ws.title:
                            refs.add(tbl_sheet[m.group(1)])
                    for m in re.finditer(r"\b((?:Ctl|Rng|Cat)_\w+)\b", t):
                        sh = name_sheet.get(m.group(1))
                        if sh and sh != ws.title:
                            refs.add(sh)
                deps[ws.title] = sorted(refs, key=names.index)
            TB.clear()
            define_tables()
    wb.calculation.fullCalcOnLoad = True
    out = out_path or ROOT / OUT_NAME
    wb.save(out)
    return out, deps


def main():
    out, deps = build()
    print("Wrote", out)
    for name, cls, key, *_ in SHEETS:
        t = TB[key]
        print(f"{name:28s} {cls:8s} {t.name:28s} rows {t.r0}-{t.r1} cols {t.letter[t.cols[0].key]}-{t.letter[t.cols[-1].key]}")


if __name__ == "__main__":
    main()
