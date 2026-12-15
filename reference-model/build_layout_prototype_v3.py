#!/usr/bin/env python3
"""Atelier Mochi - Layout Prototype v3: ONE SHEET, ONE LOGICAL TABLE.

ILLUSTRATIVE layout acceptance only. Not a financial engine. No migration of the 41-sheet V2 model.
Every worksheet holds exactly one logical table (multi-level header, unit row, title and short notes
allowed). Different record granularities live on different sheets. Calculations are unchanged from v2.
Colours: INPUT #0000FF, cross-sheet LINK (retrieval) #008000, local CALC #000000.
Lookups use INDEX/MATCH (verifiable in LibreOffice 24.2; V2 engine uses XLOOKUP).
Illustrative DEMO data and styles are imported from build_layout_prototype_v2.py (data constants only).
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
from openpyxl.worksheet.table import Table, TableStyleInfo

import build_layout_prototype_v2 as v2
from build_layout_prototype_v2 import (  # noqa: F401  (data + style constants only)
    ACT_LABEL, ACTS, CH_LABEL, CHANNELS, COMP, D, DV_DATE, DV_POS, DV_PRICE, DV_QTY, DV_YIELD, FAR, FILL_AMBER,
    FILL_ASSUME, FILL_GROUP, FILL_HDR, FILL_RED, F_CALC, F_HDR, F_INPUT, F_LINK, F_META, F_NOTE, F_SUB, F_TITLE,
    F_UNIT, FEB, JAN, LAB_LABEL, MAT_LABEL, MATS, PKG, POOL_LABEL, POOLS, PRD_LABEL, PRICES, PRODUCTS, RCP_LABEL,
    RECIPES, SIMPLE_LISTS, SKU_LABEL, SKUC, SKUS, SUP_LABEL, SUPPLIERS, THIN, UNITS,
)

ROOT = Path(__file__).resolve().parent
OUT_NAME = "Atelier_Mochi_Layout_Prototype_v3.xlsx"
FONTS = {"INPUT": F_INPUT, "LINK": F_LINK, "CALC": F_CALC, "META": F_META}
F_NAV = Font(name="Calibri", size=10, italic=True, underline="single", color="1F4E3D")
F_LINKCELL = Font(name="Calibri", size=11, underline="single", color="1F4E3D")
F_NOTE_B = Font(name="Calibri", size=10, italic=True, color="0000FF")
F_NOTE_G = Font(name="Calibri", size=10, italic=True, color="008000")
F_NOTE_K = Font(name="Calibri", size=10, italic=True, color="000000")


# ---------------------------------------------------------------- framework
class Col:
    def __init__(self, key, header, kind, w=14, unit="", group="", fmt=None, dv=None, assume=False,
                 f=None, cf=None, wrap=False, kf=None, link=None):
        self.key, self.header, self.kind, self.w = key, header, kind, w
        self.unit, self.group, self.fmt, self.dv = unit, group, fmt, dv
        self.assume, self.f, self.cf, self.wrap, self.kf, self.link = assume, f, cf, wrap, kf, link


class Tbl:
    def __init__(self, key, sheet, name, cols, cap, rows=None):
        self.key, self.sheet, self.name = key, sheet, name
        self.cols, self.cap, self.rows = cols, cap, rows or []
        self.top = self.r0 = self.r1 = None
        self.letter = {}

    def place(self, top):
        self.top = top
        self.r0 = top + 3
        self.r1 = self.r0 + self.cap - 1
        for i, col in enumerate(self.cols):
            self.letter[col.key] = get_column_letter(2 + i)


TB: dict[str, Tbl] = {}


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
    return xc(t_src, k, TB[t_src].r0 + (r - TB[t_self].r0))


def lk(val, key, cell, nf='"NOT FOUND"'):
    return f"IFERROR(INDEX({val},MATCH({cell},{key},0)),{nf})"


CT_SCEN, CT_ASOF, CT_START, CT_REP, CT_KEY = "Ctl_Scenario", "Ctl_AsOf", "Ctl_Start", "Ctl_RepMonth", "Ctl_RepKey"

LIST_ORDER = [n for n, _ in SIMPLE_LISTS]


def LR(name):
    return f"@list{{{name}}}"


def resolve_tokens(f):
    def one(m):
        t, k = m.group(1), m.group(2)
        if m.group(3) is None:
            return rg(t, k)
        T = TB[t]
        a, n = int(m.group(3)), int(m.group(4))
        return f"'{T.sheet}'!${L(t, k)}${T.r0 + a}:${L(t, k)}${T.r0 + a + n - 1}"

    f = re.sub(r"@\{(\w+)\.(\w+)(?:\|(\d+)\|(\d+))?\}", one, f)

    def lst(m):
        name = m.group(1)
        off = 0
        for n, items in SIMPLE_LISTS:
            if n == name:
                T = TB["lc"]
                col = L("lc", "value")
                return f"'{T.sheet}'!${col}${T.r0 + off}:${col}${T.r0 + off + len(items) - 1}"
            off += len(items)
        raise KeyError(name)

    return re.sub(r"@list\{([^}]+)\}", lst, f)


def dvlist(src_range, title="Select from list", msg="Pick a value from the dropdown."):
    return dict(type="list", formula1=src_range, title=title, msg=msg)


def write_table(ws, T: Tbl):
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
                    cell.font = F_LINKCELL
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
            dv = DataValidation(type=d["type"], operator=d.get("operator"), formula1=f1, formula2=d.get("formula2"),
                                allow_blank=True, showErrorMessage=True, showInputMessage=True,
                                errorTitle=d.get("title", "Invalid"), error=d.get("msg", "Invalid entry"),
                                promptTitle=d.get("title", ""), prompt=d.get("msg", ""))
            dv.add(rng)
            ws.add_data_validation(dv)
        if col.cf == "val":
            ws.conditional_formatting.add(rng, FormulaRule(
                formula=[f'AND({letter}{T.r0}<>"",{letter}{T.r0}<>"OK",{letter}{T.r0}<>"NONE RECORDED",{letter}{T.r0}<>"INACTIVE",{letter}{T.r0}<>"NO PRODUCTION")'],
                fill=FILL_RED))
        elif col.cf == "price":
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{letter}{T.r0}="CONFIRMED ZERO"'], fill=FILL_AMBER))
            ws.conditional_formatting.add(rng, FormulaRule(
                formula=[f'AND({letter}{T.r0}<>"",{letter}{T.r0}<>"OK",{letter}{T.r0}<>"CONFIRMED ZERO")'], fill=FILL_RED))
    ws.freeze_panes = f"B{T.r0}"


def inline(items):
    return dict(type="list", formula1='"' + ",".join(items) + '"', title="Select", msg="Pick a value.")


def W(t, idk, r, inner):
    return f'=IF({c(t, idk, r)}="","",{inner})'


def mirror_id(t, srct, k, r):
    return f'=IF({src(t, srct, "id", r)}="","",{src(t, srct, k, r)})'


def labelcol(t, namek="name", idk="id", w=38):
    return Col("label", "Pick-list label", "CALC", w, "name [ID]", "Derived label",
               f=lambda r: f'=IF(OR({c(t, namek, r)}="",{c(t, idk, r)}=""),"",{c(t, namek, r)}&" ["&{c(t, idk, r)}&"]")')


def statuscol(t, group="Control", w=10):
    return Col("status", "Active status", "INPUT", w, "enum", group, dv=dvlist(LR("Status")))


def unitlk(unit_cell, col):
    return f'IFERROR(INDEX({rg("lu", col)},MATCH({unit_cell},{rg("lu", "unit")},0)),"NOT FOUND")'


# ---------------------------------------------------------------- table definitions
def define_tables():
    T = TB
    # ------------------------------------------------ lists
    lc_rows = []
    for n, items in SIMPLE_LISTS:
        for it in items:
            lc_rows.append(dict(list=n, value=it))
    T["lc"] = Tbl("lc", "List Codes", "tblListCodes", [
        Col("list", "List name", "INPUT", 24, "text", "Code list entry"),
        Col("value", "Allowed value", "INPUT", 26, "text", "Code list entry"),
    ], len(lc_rows), lc_rows)
    T["lu"] = Tbl("lu", "List Units", "tblListUnits", [
        Col("unit", "Unit", "INPUT", 12, "text", "Unit"),
        Col("dim", "Dimension", "INPUT", 14, "text", "Conversion basis"),
        Col("factor", "Factor to dimension base", "INPUT", 14, "base units per unit (blank for packs)", "Conversion basis"),
        Col("kind", "Unit class", "INPUT", 20, "text", "Conversion basis"),
    ], len(UNITS), [dict(unit=u, dim=d, factor=f, kind=("Recipe unit" if i < 6 else "Purchase pack unit"))
                    for i, (u, d, f) in enumerate(UNITS)])
    T["lm"] = Tbl("lm", "List Months", "tblListMonths", [
        Col("month", "Forecast month", "CALC", 16, "first of month", "Month sequence", fmt="mmm yyyy",
            kf=lambda r: "LINK" if r == T["lm"].r0 else "CALC",
            f=lambda r: f"={CT_START}" if r == T["lm"].r0 else f"=EDATE(B{r - 1},1)"),
    ], 12)
    def lri_src(r):
        k = r - T["lri"].r0
        return ("mat", T["mat"].r0 + k) if k < 12 else ("rr", T["rr"].r0 + (k - 12))

    def lri_f(col):
        def f(r):
            t, s_ = lri_src(r)
            sheet = TB[t].sheet
            if col == "label":
                return f'=IF(\'{sheet}\'!{L(t, "label")}{s_}="","",\'{sheet}\'!{L(t, "label")}{s_})'
            if col == "id":
                return f'=IF({c("lri", "label", r)}="","",\'{sheet}\'!{L(t, "id")}{s_})'
            if col == "type":
                if t == "mat":
                    return f'=IF({c("lri", "label", r)}="","","Ingredient")'
                return f'=IF({c("lri", "label", r)}="","",IF(\'{sheet}\'!{L(t, "type")}{s_}="Component","Component Recipe","Finished Recipe"))'
            return f'=IF({c("lri", "label", r)}="","",\'{sheet}\'!{L(t, "bu" if t == "mat" else "bunit")}{s_})'
        return f

    def lpt_f(col):
        def f(r):
            k = r - T["lpt"].r0
            t, s_ = ("prd", T["prd"].r0 + k) if k < 6 else ("sku", T["sku"].r0 + k - 6)
            sheet = TB[t].sheet
            if col == "label":
                return f'=IF(\'{sheet}\'!{L(t, "label")}{s_}="","",\'{sheet}\'!{L(t, "label")}{s_})'
            if col == "id":
                return f'=IF({c("lpt", "label", r)}="","",\'{sheet}\'!{L(t, "id")}{s_})'
            return f'=IF({c("lpt", "label", r)}="","","{"Physical Product" if t == "prd" else "Selling SKU"}")'
        return f

    T["lri"] = Tbl("lri", "List Recipe Inputs", "tblListRecipeInputs", [
        Col("label", "Input pick label", "LINK", 40, "name [ID]", "Pick-list entry", f=lri_f("label")),
        Col("id", "Input ID", "LINK", 12, "ID", "Pick-list entry", f=lri_f("id")),
        Col("type", "Input type", "CALC", 18, "derived", "Pick-list entry", f=lri_f("type")),
        Col("unit", "Base or output unit", "LINK", 14, "unit", "Pick-list entry", f=lri_f("unit")),
    ], 20)
    T["lpt"] = Tbl("lpt", "List Packaging Targets", "tblListPackagingTargets", [
        Col("label", "Applies-to pick label", "LINK", 50, "name [ID]", "Pick-list entry", f=lpt_f("label")),
        Col("id", "Applies-to ID", "LINK", 12, "ID", "Pick-list entry", f=lpt_f("id")),
        Col("type", "Applies-to type", "CALC", 18, "derived", "Pick-list entry", f=lpt_f("type")),
    ], 12)

    # ------------------------------------------------ assumptions
    asm_rows = [
        dict(aid="A-001", name="Active scenario", value="Base", unit="enum", dstat="DEMO",
             note="Prices, recipes, plans and drivers for this scenario are applied."),
        dict(aid="A-002", name="As-of date for effective-dated records", value=D(2026, 1, 1), unit="date", dstat="DEMO",
             note="Selects the applicable price / recipe version."),
        dict(aid="A-003", name="Forecast start month", value=D(2026, 1, 1), unit="month", dstat="DEMO",
             note="Drives the month dropdown list (12 months)."),
        dict(aid="A-004", name="Reporting month for UPC and COGS", value=D(2026, 1, 1), unit="month", dstat="DEMO",
             note="Choose any month in the list; UPC and COGS recalculate."),
        dict(aid="A-005", name="Reporting month key", value=None, unit="first of month", dstat="DERIVED",
             note="Derived from A-004; used by every month filter."),
    ]
    T["asm"] = Tbl("asm", "Assumptions", "tblAssumptions", [
        Col("aid", "Assumption ID", "INPUT", 13, "ID", "Assumption"),
        Col("name", "Control or assumption", "INPUT", 44, "text", "Assumption"),
        Col("value", "Value", "INPUT", 16, "per row unit", "Setting", assume=True,
            kf=lambda r: "CALC" if r == T["asm"].r0 + 4 else "INPUT",
            f=None),
        Col("unit", "Unit", "INPUT", 16, "text", "Setting"),
        Col("dstat", "Data status", "INPUT", 12, "enum", "Control"),
        Col("note", "Purpose", "INPUT", 70, "text", "Control"),
    ], 5, asm_rows)

    # ------------------------------------------------ masters: supplier / channel / activity / pool
    T["sup"] = Tbl("sup", "Supplier Master", "tblSuppliers", [
        Col("name", "Supplier name", "INPUT", 30, "text", "Identification"),
        Col("id", "Supplier ID", "INPUT", 12, "ID", "Identification"),
        statuscol("sup", "Control", 12),
        labelcol("sup", w=40),
    ], 5, [dict(name=n, id=i, status="Active") for n, i in SUPPLIERS])
    T["chn"] = Tbl("chn", "Sales Channel Master", "tblChannels", [
        Col("name", "Channel name", "INPUT", 30, "text", "Identification"),
        Col("id", "Channel ID", "INPUT", 14, "ID", "Identification"),
        statuscol("chn", "Control", 12),
        labelcol("chn", w=40),
    ], 5, [dict(name=n, id=i, status="Active") for n, i in CHANNELS])
    T["act"] = Tbl("act", "Activity Master", "tblActivities", [
        Col("name", "Event or activity name", "INPUT", 32, "text", "Identification"),
        Col("id", "Activity ID", "INPUT", 12, "ID", "Identification"),
        Col("type", "Activity type", "INPUT", 14, "enum", "Details", dv=dvlist(LR("Activity type"))),
        Col("start", "Start date", "INPUT", 12, "date", "Dates", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("end", "End date", "INPUT", 12, "date", "Dates", fmt="yyyy-mm-dd", dv=DV_DATE),
        statuscol("act", "Control", 12),
        labelcol("act", w=44),
    ], 5, [dict(name=n, id=i, type=t, start=s, end=e, status="Active") for n, i, t, s, e in ACTS])
    T["pool"] = Tbl("pool", "Supply Pool Master", "tblSupplyPools", [
        Col("name", "Supply pool name", "INPUT", 54, "text", "Identification"),
        Col("id", "Supply pool ID", "INPUT", 12, "ID", "Identification"),
        Col("act", "Event or activity", "INPUT", 44, "select", "Linked event", dv=dvlist("@{act.label}")),
        Col("actid", "Activity ID", "LINK", 12, "ID", "Linked event",
            f=lambda r: W("pool", "act", r, lk(rg("act", "id"), rg("act", "label"), c("pool", "act", r)))),
        Col("gran", "Period granularity", "INPUT", 20, "enum", "Period", dv=dvlist(LR("Pool granularity"))),
        Col("date", "Pool date or month", "INPUT", 12, "date", "Period", fmt="yyyy-mm-dd", dv=DV_DATE),
        labelcol("pool", w=62),
    ], 8, [dict(name=n, id=i, act=ACT_LABEL[a], gran=g, date=d) for n, i, a, g, d in POOLS])

    # ------------------------------------------------ materials
    T["mat"] = Tbl("mat", "Ingredients Master", "tblMaterials", [
        Col("name", "Ingredient or material name", "INPUT", 28, "text", "Identification"),
        Col("id", "Material ID", "INPUT", 12, "ID (assigned)", "Identification"),
        Col("type", "Material type", "INPUT", 13, "enum", "Identification", dv=dvlist(LR("Material type"))),
        Col("pu", "Purchase unit", "INPUT", 11, "unit", "Purchase and base units", dv=dvlist("@{lu.unit}")),
        Col("bu", "Base unit", "INPUT", 10, "unit", "Purchase and base units", dv=dvlist(LR("Base unit"))),
        Col("conv", "Base units per purchase unit", "INPUT", 14, "base units / purchase unit", "Purchase and base units",
            fmt="#,##0.####", dv=DV_POS),
        Col("yield", "Usable yield", "INPUT", 10, "% of base unit usable", "Usable yield", fmt="0%", assume=True, dv=DV_YIELD),
        Col("sup", "Default supplier", "INPUT", 34, "select", "Supplier and status", dv=dvlist("@{sup.label}")),
        Col("supid", "Default supplier ID", "LINK", 12, "ID", "Supplier and status",
            f=lambda r: W("mat", "sup", r, lk(rg("sup", "id"), rg("sup", "label"), c("mat", "sup", r)))),
        statuscol("mat", "Supplier and status"),
        Col("dstatus", "Data status", "INPUT", 11, "enum", "Supplier and status", dv=dvlist(LR("Data status"))),
        labelcol("mat"),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("mat","id",r)}="","",IF(COUNTIF({rg("mat","id")},{c("mat","id",r)})>1,"DUPLICATE ID",'
                f'IF(COUNTIF({rg("mat","name")},{c("mat","name",r)})>1,"DUPLICATE NAME",'
                f'IF(OR(NOT(ISNUMBER({c("mat","conv",r)})),{c("mat","conv",r)}<=0),"INVALID CONVERSION",'
                f'IF(OR(NOT(ISNUMBER({c("mat","yield",r)})),{c("mat","yield",r)}<=0,{c("mat","yield",r)}>1),"INVALID YIELD",'
                f'IF({c("mat","supid",r)}="NOT FOUND","SUPPLIER NOT FOUND","OK"))))))')),
    ], 12, [dict(name=n, id=i, type=t, pu=pu, bu=bu, conv=cv, **{"yield": y}, sup=SUP_LABEL[s], status="Active", dstatus="DEMO")
            for n, i, t, pu, bu, cv, y, s in MATS])

    T["price"] = Tbl("price", "Supplier Price Master", "tblPriceRecords", [
        Col("prid", "Price record ID", "INPUT", 14, "ID (assigned)", "Price record"),
        Col("mat", "Material", "INPUT", 36, "select", "Price record", dv=dvlist("@{mat.label}")),
        Col("matid", "Material ID", "LINK", 12, "ID", "Price record",
            f=lambda r: W("price", "mat", r, lk(rg("mat", "id"), rg("mat", "label"), c("price", "mat", r)))),
        Col("sup", "Supplier", "INPUT", 34, "select", "Supplier", dv=dvlist("@{sup.label}")),
        Col("supid", "Supplier ID", "LINK", 12, "ID", "Supplier",
            f=lambda r: W("price", "sup", r, lk(rg("sup", "id"), rg("sup", "label"), c("price", "sup", r)))),
        Col("qty", "Purchase quantity", "INPUT", 12, "purchase units", "Quantity and price", fmt="#,##0.####", dv=DV_POS),
        Col("pu", "Purchase unit", "LINK", 11, "unit", "Quantity and price",
            f=lambda r: W("price", "matid", r, lk(rg("mat", "pu"), rg("mat", "id"), c("price", "matid", r)))),
        Col("price", "Purchase price", "INPUT", 12, "CAD (excl. recoverable tax)", "Quantity and price", fmt="#,##0.00", dv=DV_PRICE),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Effective dating", dv=dvlist(LR("Scenario"))),
        Col("from", "Effective from", "INPUT", 12, "date", "Effective dating", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("to", "Effective to", "INPUT", 12, "date", "Effective dating", fmt="yyyy-mm-dd", dv=DV_DATE),
        statuscol("price", "Effective dating"),
        Col("val", "Validation", "CALC", 24, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("price","prid",r)}="","",IF(COUNTIF({rg("price","prid")},{c("price","prid",r)})>1,"DUPLICATE ID",'
                f'IF(OR({c("price","matid",r)}="NOT FOUND",{c("price","supid",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(NOT(ISNUMBER({c("price","qty",r)})),{c("price","qty",r)}<=0),"INVALID QUANTITY",'
                f'IF(OR(NOT(ISNUMBER({c("price","from",r)})),NOT(ISNUMBER({c("price","to",r)})),{c("price","from",r)}>{c("price","to",r)}),"CHECK DATES","OK")))))')),
    ], 14, [dict(prid=p, mat=MAT_LABEL[m], sup=SUP_LABEL[s], qty=q, price=pr, scen="Base", status="Active", **{"from": f, "to": t})
            for p, m, s, q, pr, f, t in PRICES])

    # ------------------------------------------------ material cost calcs
    def a(k, w, hdr, unit, kind, g, f, fmt=None):
        return Col(k, hdr, kind, w, unit, g, fmt=fmt, f=f)

    pa = "Retrieved from price master"
    T["muc_a"] = Tbl("muc_a", "Price Applicability Calc", "tblPriceApplicability", [
        a("prid", 14, "Price record ID", "ID", "LINK", pa, lambda r: f'=IF({src("muc_a","price","prid",r)}="","",{src("muc_a","price","prid",r)})'),
        a("matid", 12, "Material ID", "ID", "LINK", pa, lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","matid",r)})'),
        a("supid", 12, "Supplier ID", "ID", "LINK", pa, lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","supid",r)})'),
        a("qty", 12, "Purchase quantity", "purchase units", "LINK", pa, lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","qty",r)})', "#,##0.####"),
        a("price", 12, "Purchase price", "CAD (blank = missing)", "LINK", pa,
          lambda r: f'=IF(OR({c("muc_a","prid",r)}="",{src("muc_a","price","price",r)}=""),"",{src("muc_a","price","price",r)})', "#,##0.00"),
        a("scen", 10, "Scenario", "enum", "LINK", pa, lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","scen",r)})'),
        a("from", 12, "Effective from", "date", "LINK", pa, lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","from",r)})', "yyyy-mm-dd"),
        a("to", 12, "Effective to", "date", "LINK", pa, lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","to",r)})', "yyyy-mm-dd"),
        a("status", 10, "Active status", "enum", "LINK", pa, lambda r: f'=IF({c("muc_a","prid",r)}="","",{src("muc_a","price","status",r)})'),
        a("dsup", 14, "Default supplier ID of material", "ID", "LINK", "Retrieved from material",
          lambda r: f'=IF({c("muc_a","prid",r)}="","",{lk(rg("mat","supid"), rg("mat","id"), c("muc_a","matid",r))})'),
        a("dateok", 8, "Date OK", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","prid",r)}="","",IF(AND(ISNUMBER({c("muc_a","from",r)}),ISNUMBER({c("muc_a","to",r)}),{CT_ASOF}>={c("muc_a","from",r)},{CT_ASOF}<={c("muc_a","to",r)}),1,0))'),
        a("scenok", 9, "Scenario OK", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","prid",r)}="","",IF({c("muc_a","scen",r)}={CT_SCEN},1,0))'),
        a("actok", 9, "Active OK", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","prid",r)}="","",IF({c("muc_a","status",r)}="Active",1,0))'),
        a("supok", 10, "Supplier OK", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","prid",r)}="","",IF(AND({c("muc_a","supid",r)}<>"",{c("muc_a","supid",r)}={c("muc_a","dsup",r)}),1,0))'),
        a("app", 10, "Applicable", "1/0", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","prid",r)}="","",IF(AND({c("muc_a","dateok",r)}=1,{c("muc_a","scenok",r)}=1,{c("muc_a","actok",r)}=1,{c("muc_a","supok",r)}=1),1,0))'),
        a("appkey", 14, "Applicable material key", "ID or blank", "CALC", "Applicability flags",
          lambda r: f'=IF({c("muc_a","app",r)}=1,{c("muc_a","matid",r)},"")'),
    ], 14)
    T["muc_b"] = Tbl("muc_b", "Material Unit Cost", "tblMaterialUnitCost", [
        a("name", 28, "Material name", "text", "LINK", "Identification", lambda r: f'=IF({src("muc_b","mat","id",r)}="","",{src("muc_b","mat","name",r)})'),
        a("id", 12, "Material ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("muc_b","mat","id",r)}="","",{src("muc_b","mat","id",r)})'),
        a("pu", 10, "Purchase unit", "unit", "LINK", "Units and yield", lambda r: W("muc_b", "id", r, src("muc_b", "mat", "pu", r))),
        a("bu", 10, "Base unit", "unit", "LINK", "Units and yield", lambda r: W("muc_b", "id", r, src("muc_b", "mat", "bu", r))),
        a("conv", 14, "Base units per purchase unit", "base / purchase", "LINK", "Units and yield", lambda r: W("muc_b", "id", r, src("muc_b", "mat", "conv", r)), "#,##0.####"),
        a("yield", 10, "Usable yield", "%", "LINK", "Units and yield", lambda r: W("muc_b", "id", r, src("muc_b", "mat", "yield", r)), "0%"),
        a("cnt", 12, "Applicable price records", "count", "CALC", "Applicable price selection",
          lambda r: W("muc_b", "id", r, f'COUNTIF({rg("muc_a","appkey")},{c("muc_b","id",r)})')),
        a("idx", 12, "Applicable row position", "index", "CALC", "Applicable price selection",
          lambda r: W("muc_b", "id", r, f'IFERROR(MATCH({c("muc_b","id",r)},{rg("muc_a","appkey")},0),"")')),
        a("qty", 12, "Purchase quantity", "purchase units", "CALC", "Applicable price selection",
          lambda r: f'=IF({c("muc_b","idx",r)}="","",INDEX({rg("muc_a","qty")},{c("muc_b","idx",r)}))', "#,##0.####"),
        a("price", 12, "Purchase price", "CAD", "CALC", "Applicable price selection",
          lambda r: f'=IF({c("muc_b","idx",r)}="","",INDEX({rg("muc_a","price")},{c("muc_b","idx",r)}))', "#,##0.00"),
        Col("status", "Price status", "CALC", 18, "status", "Applicable price selection", cf="price",
            f=lambda r: (
                f'=IF({c("muc_b","id",r)}="","",IF({c("muc_b","cnt",r)}=0,"NO PRICE RECORD",'
                f'IF({c("muc_b","cnt",r)}>1,"AMBIGUOUS PRICE",IF(NOT(ISNUMBER({c("muc_b","price",r)})),"MISSING PRICE",'
                f'IF({c("muc_b","price",r)}=0,"CONFIRMED ZERO","OK")))))')),
        a("cp", 14, "Cost per purchase unit", "CAD / purchase unit", "CALC", "Unit cost chain",
          lambda r: (f'=IF({c("muc_b","id",r)}="","",IF(AND(OR({c("muc_b","status",r)}="OK",{c("muc_b","status",r)}="CONFIRMED ZERO"),'
                     f'ISNUMBER({c("muc_b","qty",r)})),IF({c("muc_b","qty",r)}>0,{c("muc_b","price",r)}/{c("muc_b","qty",r)},"INVALID"),"INVALID"))'), "0.000000"),
        a("cb", 14, "Cost per base unit", "CAD / base unit", "CALC", "Unit cost chain",
          lambda r: f'=IF({c("muc_b","id",r)}="","",IF(AND(ISNUMBER({c("muc_b","cp",r)}),ISNUMBER({c("muc_b","conv",r)})),IF({c("muc_b","conv",r)}>0,{c("muc_b","cp",r)}/{c("muc_b","conv",r)},"INVALID"),"INVALID"))', "0.000000"),
        a("cu", 14, "Cost per usable base unit", "CAD / usable base unit", "CALC", "Unit cost chain",
          lambda r: f'=IF({c("muc_b","id",r)}="","",IF(AND(ISNUMBER({c("muc_b","cb",r)}),ISNUMBER({c("muc_b","yield",r)})),IF({c("muc_b","yield",r)}>0,{c("muc_b","cb",r)}/{c("muc_b","yield",r)},"INVALID"),"INVALID"))', "0.000000"),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("muc_b","id",r)}="","",IF(ISNUMBER({c("muc_b","cu",r)}),"OK","INVALID"))'),
    ], 12)

    # ------------------------------------------------ recipes
    T["rr"] = Tbl("rr", "Recipe Register", "tblRecipeRegister", [
        Col("name", "Recipe name", "INPUT", 28, "text", "Identification"),
        Col("id", "Recipe ID", "INPUT", 11, "ID (assigned)", "Identification"),
        Col("type", "Recipe type", "INPUT", 17, "enum", "Identification", dv=dvlist(LR("Recipe type"))),
        Col("bqty", "Batch output quantity", "INPUT", 12, "output units / batch", "Batch output", fmt="#,##0.####", dv=DV_POS),
        Col("bunit", "Output unit", "INPUT", 10, "unit", "Batch output", dv=dvlist("@{lu.unit|0|6}")),
        Col("ver", "Recipe version", "INPUT", 9, "text", "Version and validity"),
        Col("from", "Effective from", "INPUT", 12, "date", "Version and validity", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("to", "Effective to", "INPUT", 12, "date", "Version and validity", fmt="yyyy-mm-dd", dv=DV_DATE),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Version and validity", dv=dvlist(LR("Scenario"))),
        statuscol("rr", "Version and validity"),
        labelcol("rr", w=36),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("rr","id",r)}="","",IF(COUNTIF({rg("rr","id")},{c("rr","id",r)})>1,"DUPLICATE ID",'
                f'IF(OR(NOT(ISNUMBER({c("rr","bqty",r)})),{c("rr","bqty",r)}<=0),"INVALID BATCH OUTPUT",'
                f'IF(OR(NOT(ISNUMBER({c("rr","from",r)})),NOT(ISNUMBER({c("rr","to",r)})),{c("rr","from",r)}>{c("rr","to",r)}),"CHECK DATES","OK"))))')),
    ], 8, [dict(name=n, id=i, type=t, bqty=q, bunit=u, ver="v1", scen="Base", status="Active", **{"from": D(2026, 1, 1), "to": FAR})
           for n, i, t, q, u in RECIPES])

    T["rc"] = Tbl("rc", "Recipe Composition", "tblRecipeComposition", [
        Col("lineid", "Recipe line ID", "INPUT", 11, "ID (assigned)", "Line"),
        Col("parent", "Parent recipe", "INPUT", 34, "select from register", "Parent recipe", dv=dvlist("@{rr.label}")),
        Col("pid", "Parent recipe ID", "LINK", 11, "ID", "Parent recipe",
            f=lambda r: W("rc", "parent", r, lk(rg("rr", "id"), rg("rr", "label"), c("rc", "parent", r)))),
        Col("pver", "Recipe version", "LINK", 9, "text", "Parent recipe",
            f=lambda r: W("rc", "parent", r, lk(rg("rr", "ver"), rg("rr", "label"), c("rc", "parent", r)))),
        Col("input", "Ingredient or component recipe", "INPUT", 38, "select", "Input selection", dv=dvlist("@{lri.label}")),
        Col("iid", "Input ID", "LINK", 11, "ID", "Input selection",
            f=lambda r: W("rc", "input", r, lk(rg("lri", "id"), rg("lri", "label"), c("rc", "input", r)))),
        Col("itype", "Input type", "LINK", 15, "derived", "Input selection",
            f=lambda r: W("rc", "input", r, lk(rg("lri", "type"), rg("lri", "label"), c("rc", "input", r)))),
        Col("qty", "Quantity per batch", "INPUT", 11, "in unit chosen", "Quantity", fmt="#,##0.####", dv=DV_POS),
        Col("unit", "Quantity unit", "INPUT", 9, "unit", "Quantity", dv=dvlist("@{lu.unit|0|6}")),
        Col("ibase", "Input base or output unit", "LINK", 11, "unit", "Unit conversion (retrieve then calculate)",
            f=lambda r: W("rc", "input", r, lk(rg("lri", "unit"), rg("lri", "label"), c("rc", "input", r)))),
        Col("udim", "Dimension of chosen unit", "LINK", 12, "dimension", "Unit conversion (retrieve then calculate)",
            f=lambda r: W("rc", "unit", r, unitlk(c("rc", "unit", r), "dim"))),
        Col("ufac", "Factor of chosen unit", "LINK", 10, "to dimension base", "Unit conversion (retrieve then calculate)",
            f=lambda r: W("rc", "unit", r, unitlk(c("rc", "unit", r), "factor"))),
        Col("bdim", "Dimension of base unit", "LINK", 12, "dimension", "Unit conversion (retrieve then calculate)",
            f=lambda r: W("rc", "ibase", r, unitlk(c("rc", "ibase", r), "dim"))),
        Col("bfac", "Factor of base unit", "LINK", 10, "to dimension base", "Unit conversion (retrieve then calculate)",
            f=lambda r: W("rc", "ibase", r, unitlk(c("rc", "ibase", r), "factor"))),
        Col("conv", "Conversion factor", "CALC", 11, "chosen unit -> base", "Unit conversion (retrieve then calculate)", fmt="#,##0.####",
            f=lambda r: (
                f'=IF({c("rc","lineid",r)}="","",IF(AND(ISNUMBER({c("rc","ufac",r)}),ISNUMBER({c("rc","bfac",r)})),'
                f'IF({c("rc","udim",r)}={c("rc","bdim",r)},{c("rc","ufac",r)}/{c("rc","bfac",r)},"INVALID UNIT"),"INVALID UNIT"))')),
        Col("qbase", "Quantity in base or output unit", "CALC", 13, "base / output units", "Unit conversion (retrieve then calculate)", fmt="#,##0.####",
            f=lambda r: f'=IF({c("rc","lineid",r)}="","",IF(AND(ISNUMBER({c("rc","qty",r)}),ISNUMBER({c("rc","conv",r)})),{c("rc","qty",r)}*{c("rc","conv",r)},"INVALID"))'),
        statuscol("rc", "Control"),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("rc","lineid",r)}="","",IF(COUNTIF({rg("rc","lineid")},{c("rc","lineid",r)})>1,"DUPLICATE ID",'
                f'IF({c("rc","pid",r)}="","SELECT PARENT RECIPE",IF({c("rc","pid",r)}="NOT FOUND","PARENT NOT FOUND",'
                f'IF({c("rc","iid",r)}="","SELECT INPUT",IF({c("rc","iid",r)}="NOT FOUND","INPUT NOT FOUND",'
                f'IF({c("rc","iid",r)}={c("rc","pid",r)},"SELF-REFERENCE",IF({c("rc","itype",r)}="Finished Recipe","FINISHED USED AS INPUT",'
                f'IF(NOT(ISNUMBER({c("rc","qbase",r)})),"INVALID UNIT OR QTY","OK")))))))))')),
    ], 20, [dict(lineid=x, parent=RCP_LABEL[b], input=cc, qty=q, unit=u, status="Active") for x, b, cc, q, u in COMP])

    rcl = "Retrieved from composition"
    T["rl"] = Tbl("rl", "Recipe Line Cost", "tblRecipeLineCost", [
        a("lineid", 11, "Recipe line ID", "ID", "LINK", rcl, lambda r: f'=IF({src("rl","rc","lineid",r)}="","",{src("rl","rc","lineid",r)})'),
        a("pid", 11, "Parent recipe ID", "ID", "LINK", rcl, lambda r: W("rl", "lineid", r, src("rl", "rc", "pid", r))),
        a("iid", 11, "Input ID", "ID", "LINK", rcl, lambda r: W("rl", "lineid", r, src("rl", "rc", "iid", r))),
        a("itype", 15, "Input type", "text", "LINK", rcl, lambda r: W("rl", "lineid", r, src("rl", "rc", "itype", r))),
        a("qbase", 13, "Quantity in base or output unit", "base / output units", "LINK", rcl, lambda r: W("rl", "lineid", r, src("rl", "rc", "qbase", r)), "#,##0.####"),
        a("lact", 10, "Line status", "enum", "LINK", rcl, lambda r: W("rl", "lineid", r, src("rl", "rc", "status", r))),
        a("pact", 10, "Parent status", "enum", "LINK", "Retrieved from register",
          lambda r: W("rl", "lineid", r, lk(rg("rr", "status"), rg("rr", "id"), c("rl", "pid", r)))),
        a("pfrom", 12, "Parent effective from", "date", "LINK", "Retrieved from register",
          lambda r: W("rl", "lineid", r, lk(rg("rr", "from"), rg("rr", "id"), c("rl", "pid", r))), "yyyy-mm-dd"),
        a("pto", 12, "Parent effective to", "date", "LINK", "Retrieved from register",
          lambda r: W("rl", "lineid", r, lk(rg("rr", "to"), rg("rr", "id"), c("rl", "pid", r))), "yyyy-mm-dd"),
        a("pscen", 10, "Parent scenario", "enum", "LINK", "Retrieved from register",
          lambda r: W("rl", "lineid", r, lk(rg("rr", "scen"), rg("rr", "id"), c("rl", "pid", r)))),
        a("app", 10, "Applicable", "1/0", "CALC", "Applicability",
          lambda r: (f'=IF({c("rl","lineid",r)}="","",IF(AND({c("rl","lact",r)}="Active",{c("rl","pact",r)}="Active",'
                     f'ISNUMBER({c("rl","pfrom",r)}),ISNUMBER({c("rl","pto",r)}),{CT_ASOF}>={c("rl","pfrom",r)},'
                     f'{CT_ASOF}<={c("rl","pto",r)},{c("rl","pscen",r)}={CT_SCEN}),1,0))')),
        a("mcost", 14, "Material cost per usable base unit", "CAD / base unit", "LINK", "Ingredient lines",
          lambda r: f'=IF({c("rl","lineid",r)}="","",IF({c("rl","itype",r)}<>"Ingredient","",{lk(rg("muc_b","cu"), rg("muc_b","id"), c("rl","iid",r))}))', "0.000000"),
        a("icost", 13, "Ingredient line cost", "CAD / batch", "CALC", "Ingredient lines",
          lambda r: (f'=IF({c("rl","lineid",r)}="","",IF({c("rl","app",r)}<>1,"",IF({c("rl","itype",r)}<>"Ingredient","",'
                     f'IF(AND(ISNUMBER({c("rl","qbase",r)}),ISNUMBER({c("rl","mcost",r)})),{c("rl","qbase",r)}*{c("rl","mcost",r)},"INVALID"))))'), "#,##0.0000"),
        a("ccu", 14, "Component cost per output unit", "CAD / output unit", "LINK", "Component lines",
          lambda r: f'=IF({c("rl","lineid",r)}="","",IF({c("rl","itype",r)}<>"Component Recipe","",{lk(rg("rcost","ingpu"), rg("rcost","id"), c("rl","iid",r))}))', "0.000000"),
        a("ccost", 13, "Component line cost", "CAD / batch", "CALC", "Component lines",
          lambda r: (f'=IF({c("rl","lineid",r)}="","",IF({c("rl","app",r)}<>1,"",IF({c("rl","itype",r)}<>"Component Recipe","",'
                     f'IF(AND(ISNUMBER({c("rl","qbase",r)}),ISNUMBER({c("rl","ccu",r)})),{c("rl","qbase",r)}*{c("rl","ccu",r)},"INVALID"))))'), "#,##0.0000"),
        a("total", 12, "Line total", "CAD / batch", "CALC", "Results",
          lambda r: (f'=IF({c("rl","lineid",r)}="","",IF({c("rl","app",r)}<>1,"",IF(ISNUMBER({c("rl","icost",r)}),{c("rl","icost",r)},'
                     f'IF(ISNUMBER({c("rl","ccost",r)}),{c("rl","ccost",r)},"INVALID"))))'), "#,##0.0000"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("rl","lineid",r)}="","",IF({c("rl","app",r)}<>1,"INACTIVE",IF(ISNUMBER({c("rl","total",r)}),"OK","INVALID")))'),
    ], 20)
    rcn = "Retrieved from register"
    T["rcost"] = Tbl("rcost", "Recipe Unit Cost", "tblRecipeUnitCost", [
        a("name", 28, "Recipe name", "text", "LINK", "Identification", lambda r: f'=IF({src("rcost","rr","id",r)}="","",{src("rcost","rr","name",r)})'),
        a("id", 11, "Recipe ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("rcost","rr","id",r)}="","",{src("rcost","rr","id",r)})'),
        a("type", 16, "Recipe type", "enum", "LINK", "Identification", lambda r: W("rcost", "id", r, src("rcost", "rr", "type", r))),
        a("bqty", 12, "Batch output quantity", "output units / batch", "LINK", "Batch output", lambda r: W("rcost", "id", r, src("rcost", "rr", "bqty", r)), "#,##0.####"),
        a("bunit", 10, "Output unit", "unit", "LINK", "Batch output", lambda r: W("rcost", "id", r, src("rcost", "rr", "bunit", r))),
        a("nl", 10, "Applicable lines", "count", "CALC", "Line checks",
          lambda r: W("rcost", "id", r, f'COUNTIFS({rg("rl","pid")},{c("rcost","id",r)},{rg("rl","app")},1)')),
        a("ninv_i", 11, "Invalid ingredient lines", "count", "CALC", "Line checks",
          lambda r: W("rcost", "id", r, f'COUNTIFS({rg("rl","pid")},{c("rcost","id",r)},{rg("rl","icost")},"INVALID")')),
        a("ninv", 10, "Invalid lines (all)", "count", "CALC", "Line checks",
          lambda r: W("rcost", "id", r, f'COUNTIFS({rg("rl","pid")},{c("rcost","id",r)},{rg("rl","val")},"INVALID")')),
        a("ncomp", 10, "Component lines", "count", "CALC", "Line checks",
          lambda r: W("rcost", "id", r, f'COUNTIFS({rg("rl","pid")},{c("rcost","id",r)},{rg("rl","itype")},"Component Recipe",{rg("rl","app")},1)')),
        a("ing", 13, "Ingredient cost per batch", "CAD / batch", "CALC", "Batch cost",
          lambda r: W("rcost", "id", r, f'SUMIFS({rg("rl","icost")},{rg("rl","pid")},{c("rcost","id",r)},{rg("rl","app")},1)'), "#,##0.0000"),
        a("comp", 13, "Component cost per batch", "CAD / batch", "CALC", "Batch cost",
          lambda r: W("rcost", "id", r, f'SUMIFS({rg("rl","ccost")},{rg("rl","pid")},{c("rcost","id",r)},{rg("rl","app")},1)'), "#,##0.0000"),
        a("ingpu", 15, "Ingredient-only cost per output unit", "CAD / output unit", "CALC", "Unit cost",
          lambda r: (f'=IF({c("rcost","id",r)}="","",IF(OR({c("rcost","ninv_i",r)}>0,{c("rcost","nl",r)}=0,NOT(ISNUMBER({c("rcost","bqty",r)}))),"INVALID",'
                     f'IF({c("rcost","bqty",r)}>0,{c("rcost","ing",r)}/{c("rcost","bqty",r)},"INVALID")))'), "0.000000"),
        a("batch", 13, "Total cost per batch", "CAD / batch", "CALC", "Unit cost",
          lambda r: (f'=IF({c("rcost","id",r)}="","",IF(OR({c("rcost","ninv",r)}>0,{c("rcost","nl",r)}=0),"INVALID",'
                     f'{c("rcost","ing",r)}+{c("rcost","comp",r)}))'), "#,##0.0000"),
        a("cpu", 14, "Cost per output unit", "CAD / output unit", "CALC", "Unit cost",
          lambda r: (f'=IF({c("rcost","id",r)}="","",IF(AND(ISNUMBER({c("rcost","batch",r)}),ISNUMBER({c("rcost","bqty",r)})),'
                     f'IF({c("rcost","bqty",r)}>0,{c("rcost","batch",r)}/{c("rcost","bqty",r)},"INVALID"),"INVALID"))'), "0.000000"),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("rcost","id",r)}="","",IF({c("rcost","nl",r)}=0,"NO ACTIVE LINES",'
                f'IF(AND({c("rcost","type",r)}="Component",{c("rcost","ncomp",r)}>0),"NESTING > 1 LEVEL",'
                f'IF(ISNUMBER({c("rcost","cpu",r)}),"OK","INVALID"))))')),
    ], 8)

    # ------------------------------------------------ products / SKUs
    T["prd"] = Tbl("prd", "Physical Product Master", "tblPhysicalProducts", [
        Col("name", "Physical product name", "INPUT", 26, "text", "Identification"),
        Col("id", "Physical product ID", "INPUT", 12, "ID (assigned)", "Identification"),
        Col("recipe", "Finished recipe", "INPUT", 34, "select from register", "Recipe link", dv=dvlist("@{rr.label}")),
        Col("rid", "Recipe ID", "LINK", 11, "ID", "Recipe link",
            f=lambda r: W("prd", "recipe", r, lk(rg("rr", "id"), rg("rr", "label"), c("prd", "recipe", r)))),
        Col("punit", "Physical unit", "LINK", 10, "unit", "Recipe link",
            f=lambda r: W("prd", "recipe", r, lk(rg("rr", "bunit"), rg("rr", "label"), c("prd", "recipe", r)))),
        Col("method", "Production method", "INPUT", 14, "enum", "Production policy", dv=dvlist(LR("Production method"))),
        Col("policy", "Inventory policy", "INPUT", 17, "enum", "Production policy", dv=dvlist(LR("Inventory policy"))),
        Col("yield", "Standard production yield", "INPUT", 12, "% good of gross", "Production policy", fmt="0%", assume=True, dv=DV_YIELD),
        statuscol("prd", "Control"),
        labelcol("prd", w=34),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("prd","id",r)}="","",IF(COUNTIF({rg("prd","id")},{c("prd","id",r)})>1,"DUPLICATE ID",'
                f'IF({c("prd","rid",r)}="NOT FOUND","RECIPE NOT FOUND",IF({lk(rg("rr","type"), rg("rr","id"), c("prd","rid",r))}<>"Finished Product","RECIPE NOT FINISHED",'
                f'IF(OR(NOT(ISNUMBER({c("prd","yield",r)})),{c("prd","yield",r)}<=0,{c("prd","yield",r)}>1),"INVALID YIELD","OK")))))')),
    ], 6, [dict(name=n, id=i, recipe=RCP_LABEL[rid], method="Batch", policy="Same-day dispose", **{"yield": y}, status="Active")
           for n, i, rid, y in PRODUCTS])
    T["sku"] = Tbl("sku", "Selling SKU Master", "tblSellingSKUs", [
        Col("name", "Selling SKU name", "INPUT", 44, "text", "Identification"),
        Col("id", "Selling SKU ID", "INPUT", 12, "ID (assigned)", "Identification"),
        Col("type", "SKU type", "INPUT", 10, "enum", "Selling unit", dv=dvlist(LR("SKU type"))),
        Col("sunit", "Selling unit", "INPUT", 10, "unit", "Selling unit", dv=dvlist(LR("Selling unit"))),
        Col("nphys", "Physical units per selling unit", "CALC", 13, "physical units", "Composition check",
            f=lambda r: W("sku", "id", r, f'SUMIFS({rg("skc","qty")},{rg("skc","skuid")},{c("sku","id",r)},{rg("skc","status")},"Active")')),
        statuscol("sku", "Control"),
        labelcol("sku", w=50),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("sku","id",r)}="","",IF(COUNTIF({rg("sku","id")},{c("sku","id",r)})>1,"DUPLICATE ID",'
                f'IF({c("sku","nphys",r)}<=0,"NO COMPOSITION","OK")))')),
    ], 6, [dict(name=n, id=i, type=t, sunit=u, status="Active") for n, i, t, u in SKUS])
    T["skc"] = Tbl("skc", "SKU Composition", "tblSKUComposition", [
        Col("cid", "Composition ID", "INPUT", 13, "ID (assigned)", "Line"),
        Col("sku", "Selling SKU", "INPUT", 46, "select", "Parent SKU", dv=dvlist("@{sku.label}")),
        Col("skuid", "Selling SKU ID", "LINK", 12, "ID", "Parent SKU",
            f=lambda r: W("skc", "sku", r, lk(rg("sku", "id"), rg("sku", "label"), c("skc", "sku", r)))),
        Col("prd", "Physical product", "INPUT", 32, "select", "Contents", dv=dvlist("@{prd.label}")),
        Col("prdid", "Physical product ID", "LINK", 12, "ID", "Contents",
            f=lambda r: W("skc", "prd", r, lk(rg("prd", "id"), rg("prd", "label"), c("skc", "prd", r)))),
        Col("qty", "Physical quantity per selling unit", "INPUT", 14, "physical units / selling unit", "Contents", fmt="#,##0.####", dv=DV_POS),
        Col("punit", "Physical unit", "LINK", 10, "unit", "Contents",
            f=lambda r: W("skc", "prd", r, lk(rg("prd", "punit"), rg("prd", "label"), c("skc", "prd", r)))),
        statuscol("skc", "Control"),
        Col("val", "Validation", "CALC", 22, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("skc","cid",r)}="","",IF(COUNTIF({rg("skc","cid")},{c("skc","cid",r)})>1,"DUPLICATE ID",'
                f'IF(OR({c("skc","skuid",r)}="NOT FOUND",{c("skc","prdid",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR({c("skc","skuid",r)}="",{c("skc","prdid",r)}=""),"SELECT SKU AND PRODUCT","OK"))))')),
    ], 10, [dict(cid=x, sku=SKU_LABEL[b], prd=PRD_LABEL[p], qty=q, status="Active") for x, b, p, q in SKUC])
    T["pkg"] = Tbl("pkg", "Packaging Composition", "tblPackagingComposition", [
        Col("pid", "Packaging composition ID", "INPUT", 13, "ID (assigned)", "Line"),
        Col("atype", "Applies to type", "INPUT", 16, "enum", "Applies to", dv=dvlist(LR("Applies-to type"))),
        Col("applies", "Applies to", "INPUT", 46, "select", "Applies to", dv=dvlist("@{lpt.label}")),
        Col("aid", "Applies-to ID", "LINK", 12, "ID", "Applies to",
            f=lambda r: W("pkg", "applies", r, lk(rg("lpt", "id"), rg("lpt", "label"), c("pkg", "applies", r)))),
        Col("mat", "Packaging material", "INPUT", 36, "select", "Material", dv=dvlist("@{mat.label}")),
        Col("matid", "Material ID", "LINK", 12, "ID", "Material",
            f=lambda r: W("pkg", "mat", r, lk(rg("mat", "id"), rg("mat", "label"), c("pkg", "mat", r)))),
        Col("qty", "Quantity per applicable unit", "INPUT", 12, "in unit chosen", "Quantity", fmt="#,##0.####", dv=DV_POS),
        Col("unit", "Quantity unit", "INPUT", 9, "unit", "Quantity", dv=dvlist("@{lu.unit|0|6}")),
        Col("stage", "Application stage", "INPUT", 12, "enum", "Policy", dv=dvlist(LR("Packaging stage"))),
        Col("driver", "Consumption driver", "INPUT", 22, "enum", "Policy", dv=dvlist(LR("Consumption driver"))),
        statuscol("pkg", "Control"),
        Col("val", "Validation", "CALC", 26, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("pkg","pid",r)}="","",IF(COUNTIF({rg("pkg","pid")},{c("pkg","pid",r)})>1,"DUPLICATE ID",'
                f'IF(OR({c("pkg","aid",r)}="NOT FOUND",{c("pkg","matid",r)}="NOT FOUND"),"REFERENCE NOT FOUND",'
                f'IF(OR(AND({c("pkg","stage",r)}="Production",{c("pkg","atype",r)}<>"Physical Product"),AND({c("pkg","stage",r)}="Sale",{c("pkg","atype",r)}<>"Selling SKU")),"STAGE / APPLIES-TO MISMATCH",'
                f'IF({lk(rg("mat","type"), rg("mat","id"), c("pkg","matid",r))}<>"Packaging","NOT A PACKAGING MATERIAL","OK")))))')),
    ], 8, [dict(pid=x, atype=t, applies=ap, mat=m, qty=q, unit=u, stage=st, driver=dr, status="Active")
           for x, t, ap, m, q, u, st, dr in PKG])

    # ------------------------------------------------ drivers (illustrative assumptions)
    T["lab"] = Tbl("lab", "Labour Master", "tblLabourRoles", [
        Col("name", "Labour role name", "INPUT", 28, "text", "Identification"),
        Col("id", "Labour role ID", "INPUT", 12, "ID", "Identification"),
        Col("wage", "Loaded hourly wage", "INPUT", 14, "CAD / paid hour", "Rate", fmt="#,##0.00", assume=True, dv=DV_POS),
        labelcol("lab", w=32),
    ], 3, [dict(name="Production baker", id="LAB-001", wage=24.0)])
    T["mpool"] = Tbl("mpool", "Monthly Production Drivers", "tblMonthlyPools", [
        Col("month", "Forecast month", "INPUT", 12, "month", "Period", fmt="mmm yyyy", dv=dvlist("@{lm.month}")),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Period", dv=dvlist(LR("Scenario"))),
        Col("key", "Month-scenario key", "CALC", 18, "text key", "Period",
            f=lambda r: f'=IF({c("mpool","month",r)}="","",{c("mpool","scen",r)}&"|"&YEAR({c("mpool","month",r)})&"-"&TEXT(MONTH({c("mpool","month",r)}),"00"))'),
        Col("role", "Labour role", "INPUT", 28, "select", "Labour", dv=dvlist("@{lab.label}")),
        Col("wage", "Loaded hourly wage", "LINK", 12, "CAD / paid hour", "Labour", fmt="#,##0.00",
            f=lambda r: W("mpool", "role", r, lk(rg("lab", "wage"), rg("lab", "label"), c("mpool", "role", r)))),
        Col("hours", "Planned paid production hours", "INPUT", 14, "hours / month", "Labour", fmt="#,##0.00", assume=True, dv=DV_QTY),
        Col("foh", "Fixed manufacturing overhead pool", "INPUT", 14, "CAD / month", "Overhead and capacity", fmt="#,##0.00", assume=True, dv=DV_QTY),
        Col("cap", "Normal capacity", "INPUT", 14, "gross units / month", "Overhead and capacity", fmt="#,##0", assume=True, dv=DV_POS),
    ], 3, [dict(month=JAN, scen="Base", role=LAB_LABEL, hours=5, foh=300, cap=200),
           dict(month=FEB, scen="Base", role=LAB_LABEL, hours=2, foh=300, cap=200)])
    T["drv"] = Tbl("drv", "Standard Product Drivers", "tblProductDrivers", [
        Col("prd", "Physical product", "INPUT", 34, "select", "Identification", dv=dvlist("@{prd.label}")),
        Col("pid", "Physical product ID", "LINK", 12, "ID", "Identification",
            f=lambda r: W("drv", "prd", r, lk(rg("prd", "id"), rg("prd", "label"), c("drv", "prd", r)))),
        Col("hrs", "Standard labour hours per gross unit", "INPUT", 14, "paid hours / gross unit", "Standard drivers", fmt="0.0000", assume=True, dv=DV_QTY),
        Col("voh", "Standard variable overhead per gross unit", "INPUT", 14, "CAD / gross unit", "Standard drivers", fmt="0.0000", assume=True, dv=DV_QTY),
    ], 6, [dict(prd=PRD_LABEL["PRD-001"], hrs=0.03, voh=0.05), dict(prd=PRD_LABEL["PRD-002"], hrs=0.03, voh=0.05),
           dict(prd=PRD_LABEL["PRD-003"], hrs=0.02, voh=0.02)])

    # ------------------------------------------------ plans
    def pool_cols(t):
        return [
            Col("actid", "Activity ID", "LINK", 11, "ID", "Technical IDs (retrieved / derived)",
                f=lambda r: W(t, "act", r, lk(rg("act", "id"), rg("act", "label"), c(t, "act", r)))),
        ]

    def pool_chain(t, grp):
        return [
            Col("pcand", "Pools for this event", "CALC", 10, "count", grp,
                f=lambda r: W(t, "actid", r, f'COUNTIF({rg("pool","actid")},{c(t,"actid",r)})')),
            Col("pauto", "Pool if only one", "CALC", 11, "ID", grp,
                f=lambda r: f'=IF({c(t,"pcand",r)}=1,INDEX({rg("pool","id")},MATCH({c(t,"actid",r)},{rg("pool","actid")},0)),"")'),
            Col("psel", "Selected pool ID", "LINK", 11, "ID", grp,
                f=lambda r: W(t, "poolsel", r, lk(rg("pool", "id"), rg("pool", "label"), c(t, "poolsel", r)))),
            Col("poolid", "Supply pool ID used", "CALC", 14, "ID", grp,
                f=lambda r: (
                    f'=IF({c(t,"actid",r)}="","",IF({c(t,"pcand",r)}=0,"NO POOL FOR EVENT",IF({c(t,"pcand",r)}=1,{c(t,"pauto",r)},'
                    f'IF({c(t,"psel",r)}="","SELECT POOL",IF({lk(rg("pool","actid"), rg("pool","id"), c(t,"psel",r))}={c(t,"actid",r)},{c(t,"psel",r)},"POOL NOT IN EVENT")))))')),
        ]

    tg = "Technical IDs and retrievals"
    T["pp"] = Tbl("pp", "Production Plan", "tblProductionPlan", [
        Col("month", "Forecast month", "INPUT", 12, "month", "When and what", fmt="mmm yyyy", dv=dvlist("@{lm.month}")),
        Col("act", "Event or activity", "INPUT", 40, "select", "When and what", dv=dvlist("@{act.label}")),
        Col("poolsel", "Supply pool (only if the event has several)", "INPUT", 44, "select", "When and what", dv=dvlist("@{pool.label}")),
        Col("prd", "Physical product", "INPUT", 32, "select", "When and what", dv=dvlist("@{prd.label}")),
        Col("gross", "Planned gross production", "INPUT", 13, "physical units (gross)", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("abn", "Abnormal loss", "INPUT", 12, "gross units beyond normal defects", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Scenario and control", dv=dvlist(LR("Scenario"))),
        statuscol("pp", "Scenario and control"),
        Col("ppid", "Production plan ID", "INPUT", 12, "ID (assigned)", tg),
        Col("mkey", "Month key", "CALC", 11, "first of month", tg, fmt="yyyy-mm",
            f=lambda r: W("pp", "month", r, f'DATE(YEAR({c("pp","month",r)}),MONTH({c("pp","month",r)}),1)')),
    ] + pool_cols("pp") + pool_chain("pp", tg) + [
        Col("prdid", "Physical product ID", "LINK", 12, "ID", tg,
            f=lambda r: W("pp", "prd", r, lk(rg("prd", "id"), rg("prd", "label"), c("pp", "prd", r)))),
        Col("opkey", "Operational key (derived)", "CALC", 32, "scenario|month|pool|product", tg,
            f=lambda r: (
                f'=IF(OR({c("pp","mkey",r)}="",{c("pp","poolid",r)}="",{c("pp","prdid",r)}=""),"",'
                f'{c("pp","scen",r)}&"|"&YEAR({c("pp","mkey",r)})&"-"&TEXT(MONTH({c("pp","mkey",r)}),"00")&"|"&{c("pp","poolid",r)}&"|"&{c("pp","prdid",r)})')),
        Col("val", "Validation", "CALC", 22, "status", tg, cf="val",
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

    tg2 = "Technical IDs (retrieved / derived)"
    T["sp"] = Tbl("sp", "Sales Plan", "tblSalesPlan", [
        Col("month", "Forecast month", "INPUT", 12, "month", "When and what", fmt="mmm yyyy", dv=dvlist("@{lm.month}")),
        Col("act", "Event or activity", "INPUT", 40, "select", "When and what", dv=dvlist("@{act.label}")),
        Col("chn", "Sales channel", "INPUT", 30, "select", "When and what", dv=dvlist("@{chn.label}")),
        Col("sku", "Selling SKU", "INPUT", 50, "select", "When and what", dv=dvlist("@{sku.label}")),
        Col("req", "Requested selling quantity", "INPUT", 12, "selling units (customer demand)", "Quantities", fmt="#,##0", dv=DV_QTY),
        Col("appr", "Approved forecast selling quantity", "INPUT", 13, "selling units (management plan)", "Quantities", fmt="#,##0",
            dv=dict(type="custom",
                    formula1=lambda T: f"AND(ISNUMBER({T.letter['appr']}{T.r0}),{T.letter['appr']}{T.r0}>=0,{T.letter['appr']}{T.r0}<={T.letter['req']}{T.r0})",
                    title="Approved quantity", msg="Approved quantity must be a number between 0 and the requested quantity.")),
        Col("unit", "Selling unit", "LINK", 9, "unit", "Quantities",
            f=lambda r: W("sp", "sku", r, lk(rg("sku", "sunit"), rg("sku", "label"), c("sp", "sku", r)))),
        Col("poolsel", "Supply pool (only if the event has several)", "INPUT", 44, "select", "Supply pool", dv=dvlist("@{pool.label}")),
        Col("poolname", "Supply pool used", "CALC", 44, "readable", "Supply pool",
            f=lambda r: f'=IF({c("sp","poolid",r)}="","",IF(LEFT({c("sp","poolid",r)},5)="POOL-",{lk(rg("pool","label"), rg("pool","id"), c("sp","poolid",r))},{c("sp","poolid",r)}))'),
        Col("scen", "Scenario", "INPUT", 10, "enum", "Scenario and control", dv=dvlist(LR("Scenario"))),
        statuscol("sp", "Scenario and control"),
        Col("spid", "Sales plan ID", "INPUT", 11, "ID (assigned)", tg2),
        Col("mkey", "Month key", "CALC", 10, "first of month", tg2, fmt="yyyy-mm",
            f=lambda r: W("sp", "month", r, f'DATE(YEAR({c("sp","month",r)}),MONTH({c("sp","month",r)}),1)')),
    ] + pool_cols("sp") + [
        Col("chid", "Channel ID", "LINK", 13, "ID", tg2,
            f=lambda r: W("sp", "chn", r, lk(rg("chn", "id"), rg("chn", "label"), c("sp", "chn", r)))),
        Col("skuid", "Selling SKU ID", "LINK", 11, "ID", tg2,
            f=lambda r: W("sp", "sku", r, lk(rg("sku", "id"), rg("sku", "label"), c("sp", "sku", r)))),
    ] + pool_chain("sp", tg2) + [
        Col("val", "Validation", "CALC", 24, "status", tg2, cf="val",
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

    # ------------------------------------------------ monthly calcs
    mq = "Month quantities (reporting month, active, scenario)"
    T["mpq"] = Tbl("mpq", "Monthly Production Quantity", "tblMonthlyProductionQty", [
        a("name", 26, "Product name", "text", "LINK", "Identification", lambda r: f'=IF({src("mpq","prd","id",r)}="","",{src("mpq","prd","name",r)})'),
        a("id", 11, "Product ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("mpq","prd","id",r)}="","",{src("mpq","prd","id",r)})'),
        a("hrs", 12, "Standard labour hours", "paid hours / gross unit", "LINK", "Retrieved driver",
          lambda r: W("mpq", "id", r, lk(rg("drv", "hrs"), rg("drv", "pid"), c("mpq", "id", r))), "0.0000"),
        a("gross", 12, "Planned gross production", "gross units", "CALC", mq,
          lambda r: W("mpq", "id", r, f'SUMIFS({rg("pp","gross")},{rg("pp","prdid")},{c("mpq","id",r)},{rg("pp","mkey")},{CT_KEY},{rg("pp","scen")},{CT_SCEN},{rg("pp","status")},"Active")'), "#,##0"),
        a("abn", 11, "Abnormal loss", "gross units", "CALC", mq,
          lambda r: W("mpq", "id", r, f'SUMIFS({rg("pp","abn")},{rg("pp","prdid")},{c("mpq","id",r)},{rg("pp","mkey")},{CT_KEY},{rg("pp","scen")},{CT_SCEN},{rg("pp","status")},"Active")'), "#,##0"),
        a("hxg", 12, "Labour hours x gross units", "paid hours", "CALC", "Labour allocation base",
          lambda r: W("mpq", "id", r, f'IF(AND(ISNUMBER({c("mpq","hrs",r)}),ISNUMBER({c("mpq","gross",r)})),{c("mpq","hrs",r)}*{c("mpq","gross",r)},"INVALID")'), "#,##0.00"),
    ], 6)
    mcp_r = lambda: TB["mcp"].r0
    T["mcp"] = Tbl("mcp", "Monthly Cost Pools", "tblMonthlyCostPools", [
        Col("repkey", "Reporting month key", "LINK", 12, "first of month", "Period",
            fmt="yyyy-mm", f=lambda r: f"={CT_KEY}"),
        Col("scen", "Scenario", "LINK", 10, "enum", "Period", f=lambda r: f"={CT_SCEN}"),
        Col("key", "Month-scenario key", "CALC", 16, "text key", "Period",
            f=lambda r: f'={c("mcp","scen",r)}&"|"&YEAR({c("mcp","repkey",r)})&"-"&TEXT(MONTH({c("mcp","repkey",r)}),"00")'),
        Col("hours", "Planned paid production hours", "LINK", 14, "hours / month", "Retrieved monthly drivers", fmt="#,##0.00",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","hours")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("role", "Labour role", "LINK", 26, "select", "Retrieved monthly drivers",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","role")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("wage", "Loaded hourly wage", "LINK", 12, "CAD / paid hour", "Retrieved monthly drivers", fmt="#,##0.00",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","wage")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("foh", "Fixed manufacturing overhead pool", "LINK", 14, "CAD / month", "Retrieved monthly drivers", fmt="#,##0.00",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","foh")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("cap", "Normal capacity", "LINK", 12, "gross units / month", "Retrieved monthly drivers", fmt="#,##0",
            f=lambda r: f'=IFERROR(INDEX({rg("mpool","cap")},MATCH({c("mcp","key",r)},{rg("mpool","key")},0)),"NOT FOUND")'),
        Col("payroll", "Planned payroll", "CALC", 12, "CAD", "Payroll", fmt="#,##0.00",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","hours",r)}),ISNUMBER({c("mcp","wage",r)})),{c("mcp","hours",r)}*{c("mcp","wage",r)},"INVALID")'),
        Col("tgross", "Total planned gross production", "CALC", 14, "gross units", "Absorption base", fmt="#,##0",
            f=lambda r: f'=SUM({rg("mpq","gross")})'),
        Col("sumhxg", "Sum of labour hours x gross units", "CALC", 14, "paid hours", "Absorption base", fmt="#,##0.00",
            f=lambda r: f'=SUM({rg("mpq","hxg")})'),
        Col("base", "Fixed overhead absorption base", "CALC", 14, "gross units", "Absorption base", fmt="#,##0",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","tgross",r)}),ISNUMBER({c("mcp","cap",r)})),MAX({c("mcp","tgross",r)},{c("mcp","cap",r)}),"INVALID")'),
        Col("absorbed", "Fixed overhead absorbed into production", "CALC", 14, "CAD", "Fixed overhead", fmt="#,##0.00",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","foh",r)}),ISNUMBER({c("mcp","base",r)})),IF({c("mcp","base",r)}>0,{c("mcp","foh",r)}/{c("mcp","base",r)}*{c("mcp","tgross",r)},"INVALID"),"INVALID")'),
        Col("unabs", "Unabsorbed fixed overhead (expensed in COGS)", "CALC", 16, "CAD", "Fixed overhead", fmt="#,##0.00",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","foh",r)}),ISNUMBER({c("mcp","absorbed",r)})),{c("mcp","foh",r)}-{c("mcp","absorbed",r)},"INVALID")'),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF(AND(ISNUMBER({c("mcp","payroll",r)}),ISNUMBER({c("mcp","unabs",r)})),"OK","INVALID")'),
    ], 1)

    # ------------------------------------------------ UPC
    def mcpx(k):
        return xc("mcp", k, TB["mcp"].r0)

    T["ua"] = Tbl("ua", "Standard UPC", "tblStandardUPC", [
        a("name", 26, "Product name", "text", "LINK", "Identification", lambda r: f'=IF({src("ua","prd","id",r)}="","",{src("ua","prd","name",r)})'),
        a("id", 11, "Product ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("ua","prd","id",r)}="","",{src("ua","prd","id",r)})'),
        a("rid", 11, "Recipe ID", "ID", "LINK", "Retrieved drivers", lambda r: W("ua", "id", r, src("ua", "prd", "rid", r))),
        a("hrs", 12, "Standard labour hours", "paid hours / gross unit", "LINK", "Retrieved drivers",
          lambda r: W("ua", "id", r, lk(rg("drv", "hrs"), rg("drv", "pid"), c("ua", "id", r))), "0.0000"),
        a("wage", 11, "Loaded hourly wage", "CAD / paid hour", "LINK", "Retrieved drivers", lambda r: W("ua", "id", r, mcpx("wage")), "#,##0.00"),
        a("foh", 12, "Fixed overhead pool", "CAD / month", "LINK", "Retrieved drivers", lambda r: W("ua", "id", r, mcpx("foh")), "#,##0.00"),
        a("cap", 11, "Normal capacity", "gross units / month", "LINK", "Retrieved drivers", lambda r: W("ua", "id", r, mcpx("cap")), "#,##0"),
        a("dm", 12, "Direct materials", "CAD / gross unit", "LINK", "Direct manufacturing costs",
          lambda r: W("ua", "id", r, lk(rg("rcost", "cpu"), rg("rcost", "id"), c("ua", "rid", r))), "0.0000"),
        a("dl", 12, "Direct labour", "CAD / gross unit", "CALC", "Direct manufacturing costs",
          lambda r: W("ua", "id", r, f'IF(AND(ISNUMBER({c("ua","hrs",r)}),ISNUMBER({c("ua","wage",r)})),{c("ua","hrs",r)}*{c("ua","wage",r)},"INVALID")'), "0.0000"),
        a("voh", 11, "Variable", "CAD / gross unit", "LINK", "Allocated overhead",
          lambda r: W("ua", "id", r, lk(rg("drv", "voh"), rg("drv", "pid"), c("ua", "id", r))), "0.0000"),
        a("fohu", 11, "Fixed", "CAD / gross unit", "CALC", "Allocated overhead",
          lambda r: W("ua", "id", r, f'IF(AND(ISNUMBER({c("ua","foh",r)}),ISNUMBER({c("ua","cap",r)})),IF({c("ua","cap",r)}>0,{c("ua","foh",r)}/{c("ua","cap",r)},"INVALID"),"INVALID")'), "0.0000"),
        a("upc", 16, "Gross manufacturing unit cost (standard)", "CAD / gross unit", "CALC", "Results",
          lambda r: (f'=IF({c("ua","id",r)}="","",IF(AND(ISNUMBER({c("ua","dm",r)}),ISNUMBER({c("ua","dl",r)}),ISNUMBER({c("ua","voh",r)}),ISNUMBER({c("ua","fohu",r)})),'
                     f'{c("ua","dm",r)}+{c("ua","dl",r)}+{c("ua","voh",r)}+{c("ua","fohu",r)},"INVALID"))'), "0.0000"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ua","id",r)}="","",IF(ISNUMBER({c("ua","upc",r)}),"OK","INVALID"))'),
    ], 6)
    T["ub"] = Tbl("ub", "Forecast UPC", "tblForecastUPC", [
        a("name", 26, "Product name", "text", "LINK", "Identification", lambda r: f'=IF({src("ub","prd","id",r)}="","",{src("ub","prd","name",r)})'),
        a("id", 11, "Product ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("ub","prd","id",r)}="","",{src("ub","prd","id",r)})'),
        a("rid", 11, "Recipe ID", "ID", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, src("ub", "prd", "rid", r))),
        a("hrs", 12, "Standard labour hours", "paid hours / gross unit", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, src("ub", "mpq", "hrs", r)), "0.0000"),
        a("gross", 12, "Planned gross production", "gross units", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, src("ub", "mpq", "gross", r)), "#,##0"),
        a("payroll", 12, "Planned payroll", "CAD", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, mcpx("payroll")), "#,##0.00"),
        a("sumhxg", 12, "Sum of hours x gross units", "paid hours", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, mcpx("sumhxg")), "#,##0.00"),
        a("foh", 12, "Fixed overhead pool", "CAD / month", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, mcpx("foh")), "#,##0.00"),
        a("base", 12, "Fixed overhead absorption base", "gross units", "LINK", "Retrieved drivers", lambda r: W("ub", "id", r, mcpx("base")), "#,##0"),
        a("dm", 12, "Direct materials", "CAD / gross unit", "LINK", "Direct manufacturing costs",
          lambda r: W("ub", "id", r, lk(rg("rcost", "cpu"), rg("rcost", "id"), c("ub", "rid", r))), "0.0000"),
        a("dl", 12, "Direct labour", "CAD / gross unit", "CALC", "Direct manufacturing costs",
          lambda r: W("ub", "id", r, f'IF(AND(ISNUMBER({c("ub","hrs",r)}),ISNUMBER({c("ub","payroll",r)}),ISNUMBER({c("ub","sumhxg",r)})),IF({c("ub","sumhxg",r)}>0,{c("ub","payroll",r)}*{c("ub","hrs",r)}/{c("ub","sumhxg",r)},"INVALID"),"INVALID")'), "0.0000"),
        a("voh", 11, "Variable", "CAD / gross unit", "LINK", "Allocated overhead",
          lambda r: W("ub", "id", r, lk(rg("drv", "voh"), rg("drv", "pid"), c("ub", "id", r))), "0.0000"),
        a("fohu", 11, "Fixed", "CAD / gross unit", "CALC", "Allocated overhead",
          lambda r: W("ub", "id", r, f'IF(AND(ISNUMBER({c("ub","foh",r)}),ISNUMBER({c("ub","base",r)})),IF({c("ub","base",r)}>0,{c("ub","foh",r)}/{c("ub","base",r)},"INVALID"),"INVALID")'), "0.0000"),
        a("upc", 16, "Gross manufacturing unit cost (forecast)", "CAD / gross unit", "CALC", "Results",
          lambda r: (f'=IF({c("ub","id",r)}="","",IF(AND(ISNUMBER({c("ub","dm",r)}),ISNUMBER({c("ub","dl",r)}),ISNUMBER({c("ub","voh",r)}),ISNUMBER({c("ub","fohu",r)})),'
                     f'{c("ub","dm",r)}+{c("ub","dl",r)}+{c("ub","voh",r)}+{c("ub","fohu",r)},"INVALID"))'), "0.0000"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ub","id",r)}="","",IF(ISNUMBER({c("ub","upc",r)}),"OK","INVALID"))'),
    ], 6)

    pk = "Retrieved from packaging composition"
    T["ud"] = Tbl("ud", "Packaging Cost Calc", "tblPackagingLineCost", [
        a("pid", 13, "Packaging composition ID", "ID", "LINK", pk, lambda r: f'=IF({src("ud","pkg","pid",r)}="","",{src("ud","pkg","pid",r)})'),
        a("aid", 11, "Applies-to ID", "ID", "LINK", pk, lambda r: W("ud", "pid", r, src("ud", "pkg", "aid", r))),
        a("matid", 11, "Material ID", "ID", "LINK", pk, lambda r: W("ud", "pid", r, src("ud", "pkg", "matid", r))),
        a("qty", 12, "Quantity per applicable unit", "in unit chosen", "LINK", pk, lambda r: W("ud", "pid", r, src("ud", "pkg", "qty", r)), "#,##0.####"),
        a("unit", 9, "Quantity unit", "unit", "LINK", pk, lambda r: W("ud", "pid", r, src("ud", "pkg", "unit", r))),
        a("stage", 11, "Application stage", "enum", "LINK", pk, lambda r: W("ud", "pid", r, src("ud", "pkg", "stage", r))),
        a("status", 10, "Active status", "enum", "LINK", pk, lambda r: W("ud", "pid", r, src("ud", "pkg", "status", r))),
        a("bu", 10, "Material base unit", "unit", "LINK", "Unit conversion (retrieve then calculate)",
          lambda r: W("ud", "pid", r, lk(rg("muc_b", "bu"), rg("muc_b", "id"), c("ud", "matid", r)))),
        a("udim", 12, "Dimension of chosen unit", "dimension", "LINK", "Unit conversion (retrieve then calculate)", lambda r: W("ud", "pid", r, unitlk(c("ud", "unit", r), "dim"))),
        a("ufac", 10, "Factor of chosen unit", "to dimension base", "LINK", "Unit conversion (retrieve then calculate)", lambda r: W("ud", "pid", r, unitlk(c("ud", "unit", r), "factor"))),
        a("bdim", 12, "Dimension of base unit", "dimension", "LINK", "Unit conversion (retrieve then calculate)", lambda r: W("ud", "pid", r, unitlk(c("ud", "bu", r), "dim"))),
        a("bfac", 10, "Factor of base unit", "to dimension base", "LINK", "Unit conversion (retrieve then calculate)", lambda r: W("ud", "pid", r, unitlk(c("ud", "bu", r), "factor"))),
        a("conv", 11, "Conversion factor", "chosen unit -> base", "CALC", "Unit conversion (retrieve then calculate)",
          lambda r: (f'=IF({c("ud","pid",r)}="","",IF(AND(ISNUMBER({c("ud","ufac",r)}),ISNUMBER({c("ud","bfac",r)})),'
                     f'IF({c("ud","udim",r)}={c("ud","bdim",r)},{c("ud","ufac",r)}/{c("ud","bfac",r)},"INVALID"),"INVALID"))'), "#,##0.####"),
        a("qbase", 11, "Quantity in base unit", "base units", "CALC", "Unit conversion (retrieve then calculate)",
          lambda r: W("ud", "pid", r, f'IF(AND(ISNUMBER({c("ud","qty",r)}),ISNUMBER({c("ud","conv",r)})),{c("ud","qty",r)}*{c("ud","conv",r)},"INVALID")'), "#,##0.####"),
        a("mcost", 14, "Material cost per usable base unit", "CAD / base unit", "LINK", "Cost",
          lambda r: W("ud", "pid", r, lk(rg("muc_b", "cu"), rg("muc_b", "id"), c("ud", "matid", r))), "0.000000"),
        a("ext", 14, "Packaging cost per applicable unit", "CAD / applicable unit", "CALC", "Cost",
          lambda r: (f'=IF({c("ud","pid",r)}="","",IF({c("ud","status",r)}<>"Active","",IF(AND(ISNUMBER({c("ud","qbase",r)}),ISNUMBER({c("ud","mcost",r)})),'
                     f'{c("ud","qbase",r)}*{c("ud","mcost",r)},"INVALID")))'), "0.0000"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("ud","pid",r)}="","",IF({c("ud","status",r)}<>"Active","INACTIVE",IF(ISNUMBER({c("ud","ext",r)}),"OK","INVALID")))'),
    ], 8)

    def pack_stage_sum(pid_cell, stage):
        return (f'IF(COUNTIFS({rg("ud","aid")},{pid_cell},{rg("ud","stage")},"{stage}",{rg("ud","status")},"Active")=0,0,'
                f'IF(COUNTIFS({rg("ud","aid")},{pid_cell},{rg("ud","stage")},"{stage}",{rg("ud","ext")},"INVALID")>0,"INVALID",'
                f'SUMIFS({rg("ud","ext")},{rg("ud","aid")},{pid_cell},{rg("ud","stage")},"{stage}",{rg("ud","status")},"Active")))')

    fc = "Forecast (reporting month)"
    T["uc"] = Tbl("uc", "Sellable Unit Cost", "tblSellableUnitCost", [
        a("name", 26, "Product name", "text", "LINK", "Identification", lambda r: f'=IF({src("uc","prd","id",r)}="","",{src("uc","prd","name",r)})'),
        a("id", 11, "Product ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("uc","prd","id",r)}="","",{src("uc","prd","id",r)})'),
        a("yield", 12, "Applicable production yield", "% good of gross", "LINK", "Applicable yield and packaging", lambda r: W("uc", "id", r, src("uc", "prd", "yield", r)), "0%"),
        a("pack", 13, "Production-stage packaging", "CAD / sellable unit", "CALC", "Applicable yield and packaging",
          lambda r: W("uc", "id", r, pack_stage_sum(c("uc", "id", r), "Production")), "0.0000"),
        a("sgross", 15, "Gross manufacturing unit cost (standard)", "CAD / gross unit", "LINK", "Standard",
          lambda r: W("uc", "id", r, lk(rg("ua", "upc"), rg("ua", "id"), c("uc", "id", r))), "0.0000"),
        a("ssell", 14, "Standard sellable UPC", "CAD / sellable unit", "CALC", "Standard",
          lambda r: (f'=IF({c("uc","id",r)}="","",IF(AND(ISNUMBER({c("uc","sgross",r)}),ISNUMBER({c("uc","pack",r)}),ISNUMBER({c("uc","yield",r)})),'
                     f'IF({c("uc","yield",r)}>0,{c("uc","sgross",r)}/{c("uc","yield",r)}+{c("uc","pack",r)},"INVALID"),"INVALID"))'), "0.0000"),
        a("gross", 12, "Planned gross production", "gross units", "LINK", fc, lambda r: W("uc", "id", r, lk(rg("mpq", "gross"), rg("mpq", "id"), c("uc", "id", r))), "#,##0"),
        a("abn", 11, "Abnormal loss", "gross units", "LINK", fc, lambda r: W("uc", "id", r, lk(rg("mpq", "abn"), rg("mpq", "id"), c("uc", "id", r))), "#,##0"),
        a("base", 11, "Good gross base", "gross units", "CALC", fc,
          lambda r: W("uc", "id", r, f'IF(AND(ISNUMBER({c("uc","gross",r)}),ISNUMBER({c("uc","abn",r)})),{c("uc","gross",r)}-{c("uc","abn",r)},"INVALID")'), "#,##0"),
        a("sellq", 12, "Planned sellable quantity", "sellable units", "CALC", fc,
          lambda r: W("uc", "id", r, f'IF(AND(ISNUMBER({c("uc","base",r)}),ISNUMBER({c("uc","yield",r)})),ROUNDDOWN(ROUND({c("uc","base",r)}*{c("uc","yield",r)},6),0),"INVALID")'), "#,##0"),
        a("fgross", 15, "Gross manufacturing unit cost (forecast)", "CAD / gross unit", "LINK", fc,
          lambda r: W("uc", "id", r, lk(rg("ub", "upc"), rg("ub", "id"), c("uc", "id", r))), "0.0000"),
        a("alloc", 14, "Cost allocated to sellable units", "CAD", "CALC", fc,
          lambda r: W("uc", "id", r, f'IF(AND(ISNUMBER({c("uc","base",r)}),ISNUMBER({c("uc","fgross",r)})),{c("uc","base",r)}*{c("uc","fgross",r)},"INVALID")'), "#,##0.00"),
        a("fmfg", 14, "Manufacturing cost per sellable unit", "CAD / sellable unit", "CALC", fc,
          lambda r: (f'=IF({c("uc","id",r)}="","",IF({c("uc","gross",r)}=0,"NO PRODUCTION",IF(AND(ISNUMBER({c("uc","alloc",r)}),ISNUMBER({c("uc","sellq",r)})),'
                     f'IF({c("uc","sellq",r)}>0,{c("uc","alloc",r)}/{c("uc","sellq",r)},"INVALID"),"INVALID")))'), "0.0000"),
        a("fsell", 14, "Forecast sellable UPC", "CAD / sellable unit", "CALC", fc,
          lambda r: (f'=IF({c("uc","id",r)}="","",IF({c("uc","gross",r)}=0,"NO PRODUCTION",IF(AND(ISNUMBER({c("uc","fmfg",r)}),ISNUMBER({c("uc","pack",r)})),'
                     f'{c("uc","fmfg",r)}+{c("uc","pack",r)},"INVALID")))'), "0.0000"),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: (f'=IF({c("uc","id",r)}="","",IF(AND(ISNUMBER({c("uc","ssell",r)}),OR(ISNUMBER({c("uc","fsell",r)}),{c("uc","fsell",r)}="NO PRODUCTION")),"OK","INVALID"))')),
    ], 6)

    # ------------------------------------------------ COGS
    cmp_ = "Composition line (retrieved)"
    T["t0"] = Tbl("t0", "Sales Quantity Expansion", "tblCogsComposition", [
        a("skuid", 12, "Selling SKU ID", "ID", "LINK", cmp_, lambda r: f'=IF({src("t0","skc","skuid",r)}="","",{src("t0","skc","skuid",r)})'),
        a("prdid", 12, "Physical product ID", "ID", "LINK", cmp_, lambda r: W("t0", "skuid", r, src("t0", "skc", "prdid", r))),
        a("qty", 13, "Physical quantity per selling unit", "physical units / selling unit", "LINK", cmp_, lambda r: W("t0", "skuid", r, src("t0", "skc", "qty", r)), "#,##0.####"),
        a("status", 10, "Active status", "enum", "LINK", cmp_, lambda r: W("t0", "skuid", r, src("t0", "skc", "status", r))),
        a("sq", 14, "Approved selling quantity in month", "selling units", "CALC", "Expansion",
          lambda r: W("t0", "skuid", r, f'SUMIFS({rg("sp","appr")},{rg("sp","skuid")},{c("t0","skuid",r)},{rg("sp","mkey")},{CT_KEY},{rg("sp","scen")},{CT_SCEN},{rg("sp","status")},"Active")'), "#,##0"),
        a("phys", 14, "Physical units sold through this line", "physical units", "CALC", "Expansion",
          lambda r: W("t0", "skuid", r, f'IF({c("t0","status",r)}="Active",{c("t0","sq",r)}*{c("t0","qty",r)},0)'), "#,##0"),
    ], 10)

    def uc_(k):
        return lambda r: W("t1", "id", r, lk(rg("uc", k), rg("uc", "id"), c("t1", "id", r)))

    T["t1"] = Tbl("t1", "Product Quantity Calc", "tblCogsQuantity", [
        a("name", 26, "Product name", "text", "LINK", "Identification", lambda r: f'=IF({src("t1","prd","id",r)}="","",{src("t1","prd","name",r)})'),
        a("id", 11, "Product ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("t1","prd","id",r)}="","",{src("t1","prd","id",r)})'),
        a("gross", 12, "Planned gross production", "gross units", "LINK", "Production", uc_("gross"), "#,##0"),
        a("abn", 11, "Abnormal loss", "gross units", "LINK", "Production", uc_("abn"), "#,##0"),
        a("sellq", 12, "Planned sellable quantity", "sellable units", "LINK", "Production", uc_("sellq"), "#,##0"),
        a("ndef", 11, "Normal defects", "gross units", "CALC", "Production",
          lambda r: W("t1", "id", r, f'IF(AND(ISNUMBER({c("t1","gross",r)}),ISNUMBER({c("t1","abn",r)}),ISNUMBER({c("t1","sellq",r)})),{c("t1","gross",r)}-{c("t1","abn",r)}-{c("t1","sellq",r)},"INVALID")'), "#,##0"),
        a("sold", 15, "Approved sold quantity (from SKU composition)", "physical units", "CALC", "Demand",
          lambda r: W("t1", "id", r, f'SUMIFS({rg("t0","phys")},{rg("t0","prdid")},{c("t1","id",r)})'), "#,##0"),
        a("disp", 13, "Unsold sellable units disposed", "physical units", "CALC", "Disposal and shortage",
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
    T["t2"] = Tbl("t2", "Product COGS Calc", "tblCogsProductCost", [
        a("name", 26, "Product name", "text", "LINK", "Identification", lambda r: f'=IF({src("t2","prd","id",r)}="","",{src("t2","prd","name",r)})'),
        a("id", 11, "Product ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("t2","prd","id",r)}="","",{src("t2","prd","id",r)})'),
        a("gupc", 12, "Gross UPC (forecast)", "CAD / gross unit", "LINK", "Retrieved UPC", lambda r: W("t2", "id", r, lk(rg("uc", "fgross"), rg("uc", "id"), c("t2", "id", r))), "0.0000"),
        a("mfg", 14, "Manufacturing cost per sellable unit", "CAD / sellable unit", "LINK", "Retrieved UPC", lambda r: W("t2", "id", r, lk(rg("uc", "fmfg"), rg("uc", "id"), c("t2", "id", r))), "0.0000"),
        a("pack", 14, "Production-stage packaging per sellable unit", "CAD / sellable unit", "LINK", "Retrieved UPC", lambda r: W("t2", "id", r, lk(rg("uc", "pack"), rg("uc", "id"), c("t2", "id", r))), "0.0000"),
        a("gross", 11, "Gross production", "gross units", "LINK", qf, q1("gross"), "#,##0"),
        a("abn", 10, "Abnormal loss", "gross units", "LINK", qf, q1("abn"), "#,##0"),
        a("ndef", 10, "Normal defects", "gross units", "LINK", qf, q1("ndef"), "#,##0"),
        a("sold", 9, "Sold", "physical units", "LINK", qf, q1("sold"), "#,##0"),
        a("disp", 9, "Disposed", "physical units", "LINK", qf, q1("disp"), "#,##0"),
        a("absorbed", 13, "Manufacturing cost absorbed", "CAD", "CALC", "Cost", mul("gross", "gupc"), "#,##0.00"),
        a("abncost", 13, "Abnormal loss cost (expensed)", "CAD", "CALC", "Cost", mul("abn", "gupc"), "#,##0.00"),
        a("soldm", 13, "Sold manufacturing cost", "CAD", "CALC", "Cost", prod_cost("sold", "mfg"), "#,##0.00"),
        a("soldp", 13, "Sold production-stage packaging", "CAD", "CALC", "Cost", prod_cost("sold", "pack"), "#,##0.00"),
        a("dispm", 13, "Disposal manufacturing cost", "CAD", "CALC", "Cost", prod_cost("disp", "mfg"), "#,##0.00"),
        a("dispp", 13, "Disposal production-stage packaging", "CAD", "CALC", "Cost", prod_cost("disp", "pack"), "#,##0.00"),
        a("defm", 14, "Normal defect cost (memo, already absorbed)", "CAD", "CALC", "Memo", mul("ndef", "gupc"), "#,##0.00"),
        Col("val", "Validation", "CALC", 12, "status", "Results", cf="val",
            f=lambda r: (
                f'=IF({c("t2","id",r)}="","",IF(AND(ISNUMBER({c("t2","absorbed",r)}),ISNUMBER({c("t2","soldm",r)}),ISNUMBER({c("t2","dispm",r)}),'
                f'ISNUMBER({c("t2","soldp",r)}),ISNUMBER({c("t2","dispp",r)}),ISNUMBER({c("t2","abncost",r)})),"OK","INVALID"))')),
    ], 6)
    T["t3"] = Tbl("t3", "Sale Packaging Calc", "tblCogsSkuPackaging", [
        a("name", 46, "Selling SKU name", "text", "LINK", "Identification", lambda r: f'=IF({src("t3","sku","id",r)}="","",{src("t3","sku","name",r)})'),
        a("id", 11, "Selling SKU ID", "ID", "LINK", "Identification", lambda r: f'=IF({src("t3","sku","id",r)}="","",{src("t3","sku","id",r)})'),
        a("sq", 14, "Approved selling quantity in month", "selling units", "CALC", "Sales",
          lambda r: W("t3", "id", r, f'SUMIFS({rg("sp","appr")},{rg("sp","skuid")},{c("t3","id",r)},{rg("sp","mkey")},{CT_KEY},{rg("sp","scen")},{CT_SCEN},{rg("sp","status")},"Active")'), "#,##0"),
        a("pk", 14, "Sale-stage packaging per selling unit", "CAD / selling unit", "CALC", "Sale-stage packaging",
          lambda r: W("t3", "id", r, pack_stage_sum(c("t3", "id", r), "Sale")), "0.0000"),
        a("tot", 14, "Sale-stage packaging cost", "CAD", "CALC", "Sale-stage packaging",
          lambda r: W("t3", "id", r, f'IF(AND(ISNUMBER({c("t3","sq",r)}),ISNUMBER({c("t3","pk",r)})),{c("t3","sq",r)}*{c("t3","pk",r)},"INVALID")'), "#,##0.00"),
        Col("val", "Validation", "CALC", 14, "status", "Results", cf="val",
            f=lambda r: f'=IF({c("t3","id",r)}="","",IF(ISNUMBER({c("t3","tot",r)}),IF({c("t3","pk",r)}=0,"NONE RECORDED","OK"),"INVALID"))'),
    ], 6)

    # COGS Summary: vertical line-item table (one logical table: one row per reconciliation line)
    def S(t, k):
        return f'IF(COUNTIF({rg(t,k)},"INVALID")>0,"INVALID",SUM({rg(t,k)}))'

    keys = ["absorbed", "abn", "alloc", "soldm", "dispm", "chk1", "soldp", "salep", "cous", "dispt", "abnx", "unabs", "cogs", "memo", "badsales", "badshort"]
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
        return f'=COUNTIF({rg("t1","val")},"SHORTAGE*")'

    def vf(r):
        key = keys[r - TB["t4"].r0]
        A = f'{L("t4","amt")}{r}'
        V = lambda k: f'{L("t4","val")}{row_of(r, k)}'
        if key == "chk1":
            return f'=IF(ISNUMBER({A}),IF(ABS({A})<0.005,"OK","DIFFERENCE"),"INVALID")'
        if key in ("badsales", "badshort"):
            return f'=IF({A}=0,"OK","REVIEW")'
        if key == "cogs":
            return f'=IF(AND(ISNUMBER({A}),{V("chk1")}="OK",{V("badsales")}="OK",{V("badshort")}="OK"),"OK","NOT READY")'
        return f'=IF(ISNUMBER({A}),"OK","INVALID")'

    T["t4"] = Tbl("t4", "COGS Summary", "tblCogsSummary", [
        Col("line", "Line", "META", 50, "text", "Reconciliation line", f=lambda r: lines[keys[r - TB["t4"].r0]][0]),
        Col("basis", "Basis", "META", 52, "text", "Reconciliation line", f=lambda r: lines[keys[r - TB["t4"].r0]][1]),
        Col("amt", "Amount (CAD)", "CALC", 16, "CAD", "Result", fmt="#,##0.00", f=amt,
            kf=lambda r: "LINK" if keys[r - TB["t4"].r0] == "unabs" else "CALC"),
        Col("val", "Validation", "CALC", 14, "status", "Result", cf="val", f=vf),
    ], len(keys))


# ---------------------------------------------------------------- sheet registry
# name -> (class, table key, purpose, row granularity, primary key)
SHEETS = [
    ("Start Here", "GUIDE", "wf", "Operational guide: the input workflow in order, with links to every sheet.", "One workflow step", "Step"),
    ("Navigation", "GUIDE", "nav", "Worksheet register and hyperlinked navigation index.", "One worksheet", "Sheet name"),
    ("Assumptions", "SUPPORT", "asm", "General assumptions and controls: scenario, as-of date, forecast start, reporting month.", "One control / assumption", "Assumption ID"),
    ("ID Dictionary", "GUIDE", "idd", "Every ID family: owner, creation point, assign / select / retrieve / derive.", "One entity or key family", "Entity"),
    ("List Codes", "SUPPORT", "lc", "Dropdown source: enumerated code lists (contiguous block per list).", "One allowed value of one list", "List name + value"),
    ("List Units", "SUPPORT", "lu", "Dropdown source and conversion basis: units, dimension, factor.", "One unit", "Unit"),
    ("List Months", "SUPPORT", "lm", "Dropdown source: twelve forecast months from the forecast start month.", "One forecast month", "Forecast month"),
    ("List Recipe Inputs", "SUPPORT", "lri", "Dropdown source: ingredients and recipes selectable as recipe inputs, with type and unit.", "One selectable input", "Input ID"),
    ("List Packaging Targets", "SUPPORT", "lpt", "Dropdown source: physical products and selling SKUs that packaging can apply to.", "One selectable target", "Applies-to ID"),
    ("Supplier Master", "DATA", "sup", "Suppliers.", "One supplier", "Supplier ID"),
    ("Ingredients Master", "DATA", "mat", "Materials: units, conversion, usable yield, default supplier.", "One material", "Material ID"),
    ("Supplier Price Master", "DATA", "price", "Effective-dated supplier price records. Blank price = missing; 0 = confirmed zero.", "One price record", "Price record ID"),
    ("Price Applicability Calc", "CALC", "muc_a", "Flags which price record applies (date, scenario, active, supplier).", "One price record", "Price record ID"),
    ("Material Unit Cost", "CALC", "muc_b", "Applicable price and cost per purchase / base / usable base unit.", "One material", "Material ID"),
    ("Recipe Register", "DATA", "rr", "Recipes: type, batch output, version, validity.", "One recipe", "Recipe ID"),
    ("Recipe Composition", "DATA", "rc", "Recipe input lines with dropdown parent and input.", "One recipe input line", "Recipe line ID"),
    ("Recipe Line Cost", "CALC", "rl", "Costs each composition line (ingredient or component).", "One recipe input line", "Recipe line ID"),
    ("Recipe Unit Cost", "CALC", "rcost", "Recipe cost per batch and per output unit (one component nesting level).", "One recipe", "Recipe ID"),
    ("Physical Product Master", "DATA", "prd", "Physical products: finished recipe, production policy, standard yield.", "One physical product", "Physical product ID"),
    ("Selling SKU Master", "DATA", "sku", "Selling SKUs: what the customer buys.", "One selling SKU", "Selling SKU ID"),
    ("SKU Composition", "DATA", "skc", "Physical products inside each selling SKU (four-piece box = 2 + 2).", "One SKU contents line", "Composition ID"),
    ("Packaging Composition", "DATA", "pkg", "Packaging materials by application stage (production on product, sale on SKU).", "One packaging line", "Packaging composition ID"),
    ("Sales Channel Master", "DATA", "chn", "Sales channels.", "One channel", "Channel ID"),
    ("Activity Master", "DATA", "act", "Events and activities.", "One event / activity", "Activity ID"),
    ("Supply Pool Master", "DATA", "pool", "Supply pools (one per selling day, or a labelled monthly approximation).", "One supply pool", "Supply pool ID"),
    ("Labour Master", "DATA", "lab", "Labour roles and wages (illustrative assumptions).", "One labour role", "Labour role ID"),
    ("Monthly Production Drivers", "DATA", "mpool", "Monthly planned hours, fixed overhead pool, normal capacity (illustrative assumptions).", "One month and scenario", "Month-scenario key"),
    ("Standard Product Drivers", "DATA", "drv", "Standard labour hours and variable overhead per gross unit (illustrative assumptions).", "One physical product", "Physical product ID"),
    ("Production Plan", "DATA", "pp", "Gross production and abnormal loss by month, event, product.", "One production plan line", "Production plan ID"),
    ("Sales Plan", "DATA", "sp", "Human-readable sales plan: requested and approved selling quantity.", "One sales plan line", "Sales plan ID"),
    ("Monthly Production Quantity", "CALC", "mpq", "Reporting-month gross production, abnormal loss and labour-hour base per product.", "One physical product", "Product ID"),
    ("Monthly Cost Pools", "CALC", "mcp", "Reporting-month payroll, overhead pool, absorption base, absorbed and unabsorbed overhead.", "One reporting month", "Month-scenario key"),
    ("Standard UPC", "CALC", "ua", "Standard gross manufacturing unit cost per physical product.", "One physical product", "Product ID"),
    ("Forecast UPC", "CALC", "ub", "Forecast gross manufacturing unit cost per physical product for the reporting month.", "One physical product", "Product ID"),
    ("Packaging Cost Calc", "CALC", "ud", "Packaging line costing for both stages with unit conversion.", "One packaging composition line", "Packaging composition ID"),
    ("Sellable Unit Cost", "CALC", "uc", "Applicable yield, production-stage packaging, standard and forecast sellable UPC.", "One physical product", "Product ID"),
    ("Sales Quantity Expansion", "CALC", "t0", "Approved selling quantity x SKU composition = physical units sold.", "One SKU contents line", "Composition line"),
    ("Product Quantity Calc", "CALC", "t1", "Gross, abnormal, normal defects, sellable, sold, disposed, shortage per product.", "One physical product", "Product ID"),
    ("Product COGS Calc", "CALC", "t2", "Sold manufacturing, disposal and abnormal-loss costs per product (UPC retrieved).", "One physical product", "Product ID"),
    ("Sale Packaging Calc", "CALC", "t3", "Sale-stage packaging cost per selling SKU.", "One selling SKU", "Selling SKU ID"),
    ("COGS Summary", "OUTPUT", "t4", "Company-level COGS reconciliation for the reporting month.", "One reconciliation line", "Line"),
]
CLASS_TAB = {"GUIDE": "1F4E3D", "SUPPORT": "999999", "DATA": "0000FF", "CALC": "000000", "OUTPUT": "C00000"}
EXTRA_NOTES = {
    "Sales Plan": [
        "Requested selling quantity = what customers ask for (demand). Approved forecast selling quantity = what management plans to fulfil; it drives COGS and cannot exceed requested.",
        "Pick event, channel and SKU from dropdowns; IDs are retrieved to the right. The supply pool is found automatically when the event has exactly one pool; otherwise pick a pool.",
    ],
    "Production Plan": [
        "Gross = units started; abnormal loss = gross units lost beyond the normal yield loss. Pool is found automatically when the event has one pool.",
    ],
    "Assumptions": [
        "Yellow cells anywhere in the workbook are illustrative ASSUMPTIONS: usable yield, standard production yield, wage, planned hours, overhead pool, normal capacity, standard hours and variable overhead.",
        "Prices, recipe quantities, plan quantities and IDs are DEMO values, not business data. Capacities are prototype-only.",
    ],
    "Start Here": [
        "Colour: blue = typed or chosen input | green = retrieval from another sheet | black = local calculation | yellow fill = illustrative ASSUMPTION.",
        "Rule: each sheet holds ONE logical table; one row = one record; different record granularities are on different sheets. See Navigation for the register.",
    ],
    "List Codes": ["Each list is one contiguous block of rows; dropdowns point at that block. Add a value by overwriting a spare value within the block."],
    "COGS Summary": [
        "Normal defects are absorbed in the cost per sellable unit and shown as a memo only. Check lines report differences; there are no balancing plugs.",
        "Production and sales are matched at month level (monthly approximation); daily pool feasibility is NOT EVALUATED in this prototype.",
    ],
}


def sheet_notes(ws, name, cls, purpose):
    ws.sheet_view.showGridLines = False
    ws["B1"] = name
    ws["B1"].font = F_TITLE
    ws["B2"] = f"{cls} - {purpose}"
    ws["B3"] = ("ILLUSTRATIVE DEMO layout prototype v3 - not a calculation engine. "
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
    return row + 1  # blank row, then the table group row


def ids_rows():
    rows = [
        ("Material (ingredient, packaging, consumable)", "MAT-", "MAT-001 Glutinous rice flour", "Ingredients Master", "At material registration, before prices or recipes", "User ASSIGNS", "Supplier Price Master, Recipe Composition, Packaging Composition, Material Unit Cost", "Unique; never reused; name may change"),
        ("Supplier price record", "PRC-", "PRC-001, PRC-001-OLD", "Supplier Price Master", "Each time a price / supplier / effective period is agreed", "User ASSIGNS; SELECTS material and supplier", "Price Applicability Calc, Material Unit Cost", "Unique; one applicable record per material / scenario / date"),
        ("Supplier", "SUP-", "SUP-001", "Supplier Master", "Before first purchase", "User ASSIGNS", "Ingredients Master default supplier, Supplier Price Master", "Unique; stable"),
        ("Recipe (component or finished)", "RCP-", "RCP-001 Mochi skin; RCP-003 Strawberry daifuku", "Recipe Register", "When a recipe is defined; a new version keeps the ID", "User ASSIGNS", "Recipe Composition, Physical Product Master, Recipe Unit Cost", "Unique; version and effective dates distinguish revisions"),
        ("Recipe line", "RL-", "RL-006", "Recipe Composition", "When an input is added to a recipe", "User ASSIGNS; SELECTS parent and input", "Recipe Line Cost", "Unique within workbook"),
        ("Physical product", "PRD-", "PRD-001 Strawberry daifuku", "Physical Product Master", "When a product is made", "User ASSIGNS; SELECTS finished recipe", "Production Plan, UPC sheets, COGS sheets, SKU and Packaging Composition", "Unique; one finished recipe per product"),
        ("Selling SKU", "SKU-", "SKU-003 Four-piece daifuku box", "Selling SKU Master", "When customers can buy it", "User ASSIGNS", "Sales Plan, SKU Composition, Packaging Composition, COGS sheets", "Unique; physical product and SKU are different things"),
        ("SKU composition line", "CMP-", "CMP-003 (2 x PRD-001 in SKU-003)", "SKU Composition", "When a SKU's contents are defined", "User ASSIGNS; SELECTS SKU and product", "Sales Quantity Expansion (no hardcoded multiplier)", "Unique"),
        ("Packaging composition line", "PKG-", "PKG-001 wrapper per PRD-001", "Packaging Composition", "When packaging is specified", "User ASSIGNS; SELECTS applies-to and material", "Packaging Cost Calc, Sellable Unit Cost, Sale Packaging Calc", "Unique; stage must match applies-to type"),
        ("Sales channel", "CH-", "CH-RETAIL", "Sales Channel Master", "Before sales in that channel", "User ASSIGNS", "Sales Plan", "Unique; stable"),
        ("Event or activity", "ACT-", "ACT-001 Opening weekend pop-up", "Activity Master", "When an event or standing activity is planned", "User ASSIGNS", "Sales Plan, Production Plan, Supply Pool Master", "Unique; stable"),
        ("Supply pool", "POOL-", "POOL-002 Market - Day 1", "Supply Pool Master", "One per selling day, or one labelled monthly approximation", "User ASSIGNS; SELECTS event", "Sales Plan and Production Plan pool matching", "Unique; non-storable daifuku needs one pool per day. Retrieved automatically when an event has exactly one pool"),
        ("Cost pool", "(not instantiated)", "V2 cost pool IDs", "V2 04_Products / 21_OH Calc (V2 only)", "In V2 only", "User ASSIGNS in V2", "V2 overhead allocation", "Prototype stand-in: Monthly Production Drivers 'Fixed manufacturing overhead pool'"),
        ("Production session", "(not instantiated)", "V2 session IDs", "V2 11_Shift Plan (V2 only)", "In V2 only", "User ASSIGNS in V2", "V2 labour allocation", "Prototype stand-in: Monthly Production Drivers 'Planned paid production hours'"),
        ("Labour role", "LAB-", "LAB-001 Production baker", "Labour Master", "When a wage class exists", "User ASSIGNS", "Monthly Production Drivers, Monthly Cost Pools", "Unique; stable"),
        ("Sales plan line", "SP-", "SP-001", "Sales Plan", "Each planned sale", "User ASSIGNS; SELECTS month, event, channel, SKU", "Sales Quantity Expansion, Sale Packaging Calc", "Unique"),
        ("Production plan line", "PP-", "PP-001", "Production Plan", "Each planned production run", "User ASSIGNS; SELECTS month, event, product", "Monthly Production Quantity, Product Quantity Calc", "Unique"),
        ("Assumption / control", "A-", "A-004 Reporting month", "Assumptions", "Fixed set; extend deliberately", "User SETS values", "Every month / scenario / as-of filter (named ranges Ctl_*)", "Unique; stable"),
        ("Operational key", "(derived) scenario|YYYY-MM|pool|product", "Base|2026-01|POOL-001|PRD-001", "Production Plan (derived column)", "Automatically, when month, pool and product are present", "DERIVED - never typed", "Joins production, sales and COGS rows in V2", "Derived from stable IDs; changes only if an underlying ID changes"),
        ("Month key", "(derived) first of month", "2026-01-01", "Assumptions A-005; month key columns", "Automatically", "DERIVED", "All month filters", "Derived from dates"),
        ("Month-scenario key", "(derived) scenario|YYYY-MM", "Base|2026-01", "Monthly Production Drivers, Monthly Cost Pools", "Automatically", "DERIVED", "Monthly driver retrieval", "Derived"),
        ("Validation flag", "OK / INVALID / MISSING ...", "OK", "Every Validation column", "Automatically", "DERIVED", "Readiness", "Never overwritten by hand"),
    ]
    return [dict(zip(["entity", "prefix", "example", "owner", "created", "action", "downstream", "rule"], r)) for r in rows]


WF_STEPS = [
    ("Assumptions", "Set scenario, as-of date, forecast start month and reporting month.", "Scenario, month", "-", "List Months updates"),
    ("Supplier Master", "Register suppliers once.", "Status", "-", "Pick-list label"),
    ("Ingredients Master", "One row per material: name, ID, type, purchase unit, base unit, conversion, usable yield, default supplier.", "Type, units, supplier, status", "Supplier ID", "Validation column"),
    ("Supplier Price Master", "One row per effective-dated price record. Leave price BLANK if unknown; enter 0 only if confirmed free.", "Material, supplier, scenario, status", "Material ID, supplier ID, purchase unit", "Validation column"),
    ("Price Applicability Calc", "No entry. Flags the applicable price record.", "-", "Everything from Supplier Price Master", "Applicable flag"),
    ("Material Unit Cost", "No entry. Price status and cost chain purchase unit > base unit > usable base unit.", "-", "All", "OK / CONFIRMED ZERO / MISSING PRICE / NO PRICE RECORD / AMBIGUOUS PRICE"),
    ("Recipe Register", "One row per recipe: name, ID, type, batch output, unit, version, dates.", "Type, unit, scenario, status", "-", "Validation"),
    ("Recipe Composition", "One row per input: choose parent recipe, then ingredient or component recipe, quantity and unit.", "Parent, input, unit, status", "IDs, input type, base unit, conversion factor", "Validation"),
    ("Recipe Line Cost", "No entry. Costs every composition line.", "-", "All", "Validation"),
    ("Recipe Unit Cost", "No entry. Cost per batch and per output unit.", "-", "All", "Validation per recipe"),
    ("Physical Product Master", "One row per physical product linked to a finished recipe, with standard yield.", "Recipe, policies, status", "Recipe ID, unit", "Validation"),
    ("Selling SKU Master", "One row per selling SKU.", "SKU type, selling unit, status", "Physical units per selling unit", "Validation"),
    ("SKU Composition", "Contents of each SKU (four-piece box = 2 strawberry + 2 matcha).", "SKU, product, status", "SKU ID, product ID, unit", "Validation"),
    ("Packaging Composition", "Packaging by stage: production-stage on products, sale-stage on SKUs.", "Applies-to, material, unit, stage, driver", "IDs", "Validation"),
    ("Sales Channel Master", "Register channels.", "Status", "-", "-"),
    ("Activity Master", "Register events and activities.", "Type, dates, status", "-", "-"),
    ("Supply Pool Master", "One pool per selling day for multi-day events; one labelled monthly pool otherwise.", "Event, granularity", "Activity ID", "-"),
    ("Labour Master", "ASSUMPTION: labour roles and wages.", "-", "-", "-"),
    ("Monthly Production Drivers", "ASSUMPTION: planned paid hours, fixed overhead pool, normal capacity per month.", "Month, scenario, role", "Wage", "-"),
    ("Standard Product Drivers", "ASSUMPTION: standard labour hours and variable overhead per gross unit.", "Product", "Product ID", "-"),
    ("Production Plan", "Gross production and abnormal loss by month, event, product.", "Month, event, pool, product", "Activity / pool / product IDs, operational key", "Validation"),
    ("Sales Plan", "Month, event, channel, SKU, requested and approved quantity.", "Month, event, channel, SKU, pool", "All IDs, unit, pool used", "Validation per row"),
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
    ("COGS Summary", "No entry. Company-level reconciliation for the reporting month.", "-", "All", "Company check = OK"),
]


GUIDE_NAMES = {"wf": "tblWorkflow", "idd": "tblIDDictionary", "nav": "tblNavigation"}
GUIDE_CAP = {"wf": len(WF_STEPS), "idd": len(ids_rows()), "nav": len(SHEETS)}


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
    T["idd"] = Tbl("idd", "ID Dictionary", "tblIDDictionary", [
        Col("entity", "Entity", "META", 30, "text", "Entity", wrap=True),
        Col("prefix", "ID prefix", "META", 22, "text", "Entity", wrap=True),
        Col("example", "Examples", "META", 30, "text", "Entity", wrap=True),
        Col("owner", "Owning sheet", "META", 32, "sheet", "Ownership", wrap=True),
        Col("created", "When created", "META", 34, "text", "Ownership", wrap=True),
        Col("action", "User action (assign / select / retrieve / derived)", "META", 34, "text", "Usage", wrap=True),
        Col("downstream", "Downstream use", "META", 40, "text", "Usage", wrap=True),
        Col("rule", "Uniqueness and stability rule", "META", 44, "text", "Usage", wrap=True),
    ], len(ids_rows()), ids_rows())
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
        Col("pk", "Primary key", "META", 24, "text", "Description", wrap=True),
        Col("up", "Upstream sheets (derived from formulas and dropdowns)", "META", 70, "text", "Dependencies", wrap=True),
        Col("n", "Logical tables on sheet", "META", 12, "count", "Rule check"),
        Col("tr", "Table capacity", "META", 12, "rows", "Rule check"),
    ], len(reg_rows), reg_rows)


def finalize(wb):
    ws = wb["Assumptions"]
    A = TB["asm"]
    vcol = A.letter["value"]
    r0 = A.r0
    ws[f"{vcol}{r0 + 4}"] = f"=DATE(YEAR({vcol}{r0 + 3}),MONTH({vcol}{r0 + 3}),1)"
    ws[f"{vcol}{r0 + 4}"].number_format = "yyyy-mm"
    for off, fmt in ((1, "yyyy-mm-dd"), (2, "mmm yyyy"), (3, "mmm yyyy")):
        ws[f"{vcol}{r0 + off}"].number_format = fmt
    dvs = [
        (f"{vcol}{r0}", dict(type="list", formula1=resolve_tokens(LR("Scenario")), error="Pick a scenario from the list.")),
        (f"{vcol}{r0 + 1}", dict(type="date", operator="between", formula1="36526", formula2="73415", error="Enter a valid date.")),
        (f"{vcol}{r0 + 2}", dict(type="date", operator="between", formula1="36526", formula2="73415", error="Enter a valid date.")),
        (f"{vcol}{r0 + 3}", dict(type="list", formula1=resolve_tokens("@{lm.month}"), error="Pick a month from the list.")),
    ]
    for addr, d in dvs:
        dv = DataValidation(allow_blank=False, showErrorMessage=True, errorTitle="Invalid", **{**d, "formula1": d["formula1"].lstrip("=")})
        dv.add(addr)
        ws.add_data_validation(dv)
    asm = "'Assumptions'!$%s$%d"
    for nm, off in ((CT_SCEN, 0), (CT_ASOF, 1), (CT_START, 2), (CT_REP, 3), (CT_KEY, 4)):
        wb.defined_names[nm] = DefinedName(nm, attr_text=asm % (vcol, r0 + off))


def build(out_path=None):
    TB.clear()
    wb = Workbook()
    names = [s[0] for s in SHEETS]
    wb.active.title = names[0]
    for n in names[1:]:
        wb.create_sheet(n)
    define_tables()
    # guides need dependency info -> two-pass: first dry placement/write to compute deps
    deps = {}
    for pass_no in (1, 2):
        if pass_no == 1:
            define_guides({})
        else:
            define_guides(deps)
        notes_top = {}
        scratch = Workbook() if pass_no == 1 else wb
        if pass_no == 1:
            scratch.active.title = names[0]
            for n in names[1:]:
                scratch.create_sheet(n)
        for name, cls, key, purpose, gran, pk in SHEETS:
            ws = scratch[name]
            top = sheet_notes(ws, name, cls, purpose)
            TB[key].place(top)
        for name, cls, key, purpose, gran, pk in SHEETS:
            ws = scratch[name]
            write_table(ws, TB[key])
            ws.sheet_properties.tabColor = CLASS_TAB[cls]
        finalize(scratch)
        if pass_no == 1:
            known = set(names)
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
                deps[ws.title] = sorted(refs, key=names.index)
            # named controls count as upstream from Assumptions
            for ws in scratch:
                if ws.title != "Assumptions":
                    txt = " ".join(c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
                    if "Ctl_" in txt and "Assumptions" not in deps[ws.title]:
                        deps[ws.title] = sorted(set(deps[ws.title]) | {"Assumptions"}, key=names.index)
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
