#!/usr/bin/env python3
"""Illustrative layout prototype only — NOT a financial engine replacement.

Principles A–D: table orientation, grouped headers, ID→retrieve→calc→result→validate,
colours INPUT#0000FF LINK#008000 CALC#000000.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent
STORE = Path("/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244")

FONT_INPUT = Font(name="Calibri", size=11, color="0000FF")
FONT_LINK = Font(name="Calibri", size=11, color="008000")
FONT_CALC = Font(name="Calibri", size=11, color="000000")
FONT_HDR = Font(name="Calibri", size=11, bold=True, color="000000")
FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="1F4E3D")
FONT_UNIT = Font(name="Calibri", size=9, italic=True, color="666666")
FONT_NOTE = Font(name="Calibri", size=10, italic=True, color="666666")
FILL_HDR = PatternFill("solid", fgColor="E8F0E8")
FILL_GROUP = PatternFill("solid", fgColor="D6E8D6")
FILL_GUIDE = PatternFill("solid", fgColor="FFF8E7")
THIN = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)


def autosize(ws, max_w=28):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = 10
        for cell in col:
            if cell.value is not None:
                width = max(width, min(max_w, len(str(cell.value)) + 2))
        ws.column_dimensions[letter].width = width


def style_range(ws, cells, font=None, fill=None):
    for addr in cells:
        if font:
            ws[addr].font = font
        if fill:
            ws[addr].fill = fill
        ws[addr].border = THIN


def add_table(ws, name, ref):
    tab = Table(displayName=name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=True, showFirstColumn=False
    )
    ws.add_table(tab)


def build_guide(wb: Workbook):
    ws = wb.active
    ws.title = "00_Prototype_Guide"
    ws.sheet_view.showGridLines = False
    rows = [
        "Atelier Mochi — Layout Prototype v1 (ILLUSTRATIVE DEMO ONLY)",
        "Prototype ≠ replacement financial engine. STOP for owner review.",
        "",
        "References",
        "• Original IA: Financialsssss(3).xlsx (store reference/)",
        "• V2 accounting: Stage5B_Production_v1.5.4 (tip 2225a19)",
        "",
        "Principles A–D",
        "A. Table orientation — one header row; no merged cells inside tables",
        "B. Grouped headers — category / subcategory / column / unit above tables",
        "C. Transparent flow — ID → retrieve (green) → calc (black) → result → validate",
        "D. Colours — INPUT #0000FF | LINK #008000 | CALC #000000",
        "",
        "Prototype sheets (only)",
        "1. Ingredients Master (DATA)",
        "2. Material Unit Cost (CALC presentation)",
        "3. Recipe Master (DATA + ID assist)",
        "4. Unit Production Cost (CALC presentation)",
        "5. Sales Plan (DATA plan)",
        "6. COGS (CALC presentation)",
        "",
        "Out of scope: full 41-sheet migration, policy/capacity/scenario changes, dashboard.",
        "Docs: docs/layout-design-v1-comparative-spec.md",
    ]
    for i, text in enumerate(rows, 1):
        ws.cell(i, 1, text)
        ws.cell(i, 1).font = FONT_TITLE if i == 1 else FONT_NOTE if i > 2 else FONT_HDR
        if i == 1:
            ws.cell(i, 1).fill = FILL_GUIDE
    ws.column_dimensions["A"].width = 96


def build_ingredients(wb: Workbook):
    ws = wb.create_sheet("Ingredients Master")
    ws.sheet_view.showGridLines = False
    ws["B1"] = "▶ DATA — Ingredients Master (entity). Illustrative DEMO values from Original + Fixture A spirit."
    ws["B1"].font = FONT_NOTE
    # grouped header
    ws["B2"] = "Identity"
    ws["D2"] = "Purchase batch"
    ws.merge_cells("B2:C2")
    ws.merge_cells("D2:E2")
    style_range(ws, ["B2", "C2", "D2", "E2"], FONT_HDR, FILL_GROUP)
    headers = [
        (2, "Ingredients name"),
        (3, "Ingredients ID"),
        (4, "Quantity per batch"),
        (5, "Price per batch"),
    ]
    for c, h in headers:
        ws.cell(3, c, h)
        ws.cell(3, c).font = FONT_HDR
        ws.cell(3, c).fill = FILL_HDR
        ws.cell(3, c).border = THIN
    ws["D4"] = "g"
    ws["E4"] = "CAD"
    style_range(ws, ["D4", "E4"], FONT_UNIT)

    data = [
        ("Glutinous Rice Flour", "Ing_01", 1000, 8.00),
        ("Soft Silken Tofu", "Ing_02", 300, 2.40),
        ("Granulated Sugar", "Ing_03", 500, 1.50),
        ("Trehalose", "Ing_04", 100, 3.20),
        ("Potato Starch", "Ing_05", 200, 1.00),
        ("White bean paste powder", "Ing_06", 250, 4.00),
        ("Strawberry", "Ing_07", 10, 6.00),
        ("Golden Kiwi", "Ing_08", 10, 5.00),
    ]
    for i, (name, iid, qty, price) in enumerate(data):
        r = 5 + i
        ws.cell(r, 2, name).font = FONT_INPUT
        ws.cell(r, 3, iid).font = FONT_INPUT
        ws.cell(r, 4, qty).font = FONT_INPUT
        ws.cell(r, 5, price).font = FONT_INPUT
        for c in range(2, 6):
            ws.cell(r, c).border = THIN
    add_table(ws, "tblIngredients", "B3:E12")
    ws.freeze_panes = "B5"
    autosize(ws)


def build_material_unit_cost(wb: Workbook):
    ws = wb.create_sheet("Material Unit Cost")
    ws.sheet_view.showGridLines = False
    ws["B1"] = "▶ CALC — retrieve (green) then local unit cost (black). Pattern from Original Material unit cost."
    ws["B1"].font = FONT_NOTE
    ws["B2"] = "Identity (LINK)"
    ws["D2"] = "Retrieved batch (LINK)"
    ws["F2"] = "Local result (CALC)"
    ws["G2"] = "Validate"
    ws.merge_cells("B2:C2")
    ws.merge_cells("D2:E2")
    style_range(ws, ["B2", "C2", "D2", "E2", "F2", "G2"], FONT_HDR, FILL_GROUP)

    headers = [
        (2, "Ingredients name"),
        (3, "Ingredients ID"),
        (4, "Quantity per batch"),
        (5, "Purchase price per batch"),
        (6, "Purchase price per unit"),
        (7, "Validation"),
    ]
    for c, h in headers:
        ws.cell(3, c, h).font = FONT_HDR
        ws.cell(3, c).fill = FILL_HDR
        ws.cell(3, c).border = THIN
    ws["D4"] = "g"
    ws["E4"] = "CAD"
    ws["F4"] = "CAD/g"
    style_range(ws, ["D4", "E4", "F4"], FONT_UNIT)

    for i in range(8):
        r = 5 + i
        src = 5 + i
        ws.cell(r, 2, f"='Ingredients Master'!B{src}").font = FONT_LINK
        ws.cell(r, 3, f"='Ingredients Master'!C{src}").font = FONT_LINK
        ws.cell(r, 4, f"='Ingredients Master'!D{src}").font = FONT_LINK
        ws.cell(r, 5, f"='Ingredients Master'!E{src}").font = FONT_LINK
        ws.cell(r, 6, f"=IF(OR(D{r}=\"\",D{r}=0),\"INVALID\",E{r}/D{r})").font = FONT_CALC
        ws.cell(r, 7, f'=IF(OR(NOT(ISNUMBER(F{r})),F{r}<0),"INVALID","OK")').font = FONT_CALC
        for c in range(2, 8):
            ws.cell(r, c).border = THIN
    add_table(ws, "tblMaterialUnitCost", "B3:G12")
    ws.freeze_panes = "B5"
    autosize(ws)


def build_recipe_master(wb: Workbook):
    ws = wb.create_sheet("Recipe Master")
    ws.sheet_view.showGridLines = False
    ws["B1"] = "▶ DATA — Recipe lines. Component type Ingredients|Recipe. Name→ID assist (green) is identification only."
    ws["B1"].font = FONT_NOTE
    ws["B2"] = "Batch output lives on recipe header in final V2 (03_Recipes); prototype keeps Original line grain."
    ws["B2"].font = FONT_NOTE

    ws["B3"] = "Recipe identity"
    ws["D3"] = "Component selection (INPUT)"
    ws["F3"] = "ID assist (LINK)"
    ws["G3"] = "Quantity (INPUT)"
    ws.merge_cells("B3:C3")
    ws.merge_cells("D3:E3")
    style_range(ws, ["B3", "C3", "D3", "E3", "F3", "G3"], FONT_HDR, FILL_GROUP)

    headers = [
        (2, "Recipe ID"),
        (3, "Recipe Name"),
        (4, "Component type"),
        (5, "Components"),
        (6, "Components ID"),
        (7, "Quantity needed per batch"),
    ]
    for c, h in headers:
        ws.cell(4, c, h).font = FONT_HDR
        ws.cell(4, c).fill = FILL_HDR
        ws.cell(4, c).border = THIN
    ws["G5"] = "g or pc"
    ws["G5"].font = FONT_UNIT

    rows = [
        ("Mochi_01", "Mochi skin", "Ingredients", "Glutinous Rice Flour", 100),
        ("Mochi_01", "Mochi skin", "Ingredients", "Soft Silken Tofu", 80),
        ("Mochi_01", "Mochi skin", "Ingredients", "Granulated Sugar", 20),
        ("Mochi_01", "Mochi skin", "Ingredients", "Trehalose", 7),
        ("Mochi_01", "Mochi skin", "Ingredients", "Potato Starch", 100),
        ("Filling_01", "White bean paste", "Ingredients", "White bean paste powder", 75),
        ("Filling_01", "White bean paste", "Ingredients", "Granulated Sugar", 120),
        ("Daifuku_01", "Strawberry Daifuku", "Recipe", "Mochi skin", 1),
        ("Daifuku_01", "Strawberry Daifuku", "Recipe", "White bean paste", 1),
        ("Daifuku_01", "Strawberry Daifuku", "Ingredients", "Strawberry", 10),
    ]
    for i, (rid, rname, ctype, comp, qty) in enumerate(rows):
        r = 6 + i
        ws.cell(r, 2, rid).font = FONT_INPUT
        ws.cell(r, 3, rname).font = FONT_INPUT
        ws.cell(r, 4, ctype).font = FONT_INPUT
        ws.cell(r, 5, comp).font = FONT_INPUT
        # ID assist: Ingredients → Ingredients Master; Recipe → same sheet recipe names (simplified)
        ws.cell(
            r,
            6,
            f'=IF(D{r}="Ingredients",'
            f'IFERROR(XLOOKUP(E{r},\'Ingredients Master\'!$B$5:$B$12,\'Ingredients Master\'!$C$5:$C$12),"MISSING"),'
            f'IF(D{r}="Recipe",IFERROR(XLOOKUP(E{r},$C$6:$C$15,$B$6:$B$15),"MISSING"),"INVALID"))',
        ).font = FONT_LINK
        ws.cell(r, 7, qty).font = FONT_INPUT
        for c in range(2, 8):
            ws.cell(r, c).border = THIN
    add_table(ws, "tblRecipeMaster", "B4:G15")
    ws.freeze_panes = "B6"
    autosize(ws, max_w=32)


def build_upc(wb: Workbook):
    ws = wb.create_sheet("Unit Production Cost")
    ws.sheet_view.showGridLines = False
    ws["B1"] = "▶ CALC presentation — Original grouped DM | DL | Allocated OH | total. Illustrative DEMO only."
    ws["B1"].font = FONT_NOTE

    ws["B2"] = "Total Production Cost per unit (illustrative)"
    ws["B2"].font = FONT_TITLE

    # Group row
    ws["B3"] = "Direct materials"
    ws["E3"] = "Direct labour"
    ws["F3"] = "Allocated overhead"
    ws["H3"] = "total"
    ws.merge_cells("B3:D3")
    ws.merge_cells("F3:G3")
    style_range(ws, ["B3", "C3", "D3", "E3", "F3", "G3", "H3"], FONT_HDR, FILL_GROUP)

    # Subcategory
    ws["B4"] = "Strawberry DM"
    ws["C4"] = "Matcha DM"
    ws["D4"] = "Tea DM"
    ws["E4"] = "Production DL"
    ws["F4"] = "Variable"
    ws["G4"] = "Fixed"
    ws["H4"] = "UPC"
    style_range(ws, [f"{get_column_letter(c)}4" for c in range(2, 9)], FONT_HDR, FILL_HDR)

    # Units
    for c in range(2, 9):
        ws.cell(5, c, "/unit").font = FONT_UNIT
        ws.cell(5, c).border = THIN

    # Illustrative values (Fixture A spirit — not engine outputs)
    # STR DM ~1.00-ish parts; keep simple demo numbers
    vals = {
        2: 1.00,  # strawberry DM /unit illustrative
        3: 0.50,
        4: 0.20,
        5: 2.75,  # DL share illustrative ($110 payroll / 40 pieces ≈ 2.75)
        6: 0.40,
        7: 0.30,
    }
    for c, v in vals.items():
        ws.cell(6, c, v).font = FONT_CALC
        ws.cell(6, c).border = THIN
        ws.cell(6, c).number_format = "0.0000"
    ws["H6"] = "=SUM(B6:G6)"
    ws["H6"].font = FONT_CALC
    ws["H6"].border = THIN
    ws["H6"].number_format = "0.0000"

    ws["B8"] = "Validation"
    ws["C8"] = '=IF(OR(NOT(ISNUMBER(H6)),H6<=0),"INVALID","OK")'
    ws["B8"].font = FONT_HDR
    ws["C8"].font = FONT_CALC

    ws["B10"] = "Note: Final V2 22_UPC Calc retains full physical/SKU/forecast tables; this sheet restores Original scan hierarchy only."
    ws["B10"].font = FONT_NOTE
    autosize(ws)


def build_sales_plan(wb: Workbook):
    ws = wb.create_sheet("Sales Plan")
    ws.sheet_view.showGridLines = False
    ws["B1"] = "▶ DATA Plan — quantities + IDs only. No revenue arithmetic here (§7)."
    ws["B1"].font = FONT_NOTE

    ws["B2"] = "Keys"
    ws["F2"] = "SKU"
    ws["H2"] = "Quantities (INPUT)"
    ws["J2"] = "Control"
    ws.merge_cells("B2:E2")
    ws.merge_cells("H2:I2")
    style_range(ws, ["B2", "C2", "D2", "E2", "F2", "G2", "H2", "I2", "J2", "K2"], FONT_HDR, FILL_GROUP)

    headers = [
        (2, "Sales Plan ID"),
        (3, "Forecast Month"),
        (4, "Supply Pool ID"),
        (5, "Activity ID"),
        (6, "Channel ID"),
        (7, "Selling SKU ID"),
        (8, "Requested Selling Qty"),
        (9, "Approved Forecast Selling Qty"),
        (10, "Scenario ID"),
        (11, "Active Status"),
    ]
    for c, h in headers:
        ws.cell(3, c, h).font = FONT_HDR
        ws.cell(3, c).fill = FILL_HDR
        ws.cell(3, c).border = THIN
    ws["H4"] = "selling units"
    ws["I4"] = "selling units"
    style_range(ws, ["H4", "I4"], FONT_UNIT)

    data = [
        ("SP-001", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "SKU-STR", 20, 20, "Base", "Active"),
        ("SP-002", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "SKU-MAT", 12, 12, "Base", "Active"),
        ("SP-003", "2026-01", "POOL-M1", "ACT-M1", "CH-WHOLESALE", "SKU-BOX", 10, 10, "Base", "Active"),
        ("SP-004", "2026-01", "POOL-M1", "ACT-M1", "CH-RETAIL", "SKU-TEA", 6, 6, "Base", "Active"),
    ]
    for i, row in enumerate(data):
        r = 5 + i
        for c, v in enumerate(row, 2):
            ws.cell(r, c, v).font = FONT_INPUT
            ws.cell(r, c).border = THIN
    add_table(ws, "tblSalesPlan", "B3:K8")
    ws.freeze_panes = "B5"
    autosize(ws)


def build_cogs(wb: Workbook):
    ws = wb.create_sheet("COGS")
    ws.sheet_view.showGridLines = False
    ws["B1"] = "▶ CALC presentation — Original hierarchy: UPC → sold (box/pieces) + packaging + waste = COGS."
    ws["B1"].font = FONT_NOTE

    # Group headers
    ws["B2"] = "Unit Production cost"
    ws["C2"] = "Cost of units sold"
    ws["K2"] = "Normal waste cost"
    ws["M2"] = "COGS"
    ws.merge_cells("C2:J2")
    style_range(ws, ["B2", "C2", "K2", "M2"], FONT_HDR, FILL_GROUP)

    ws["C3"] = "Cost of units sold for products"
    ws["G3"] = "Cost of packaging"
    ws["J3"] = "Total sold"
    ws["K3"] = "Waste quantity"
    ws["L3"] = "Waste total"
    ws.merge_cells("C3:F3")
    ws.merge_cells("G3:I3")
    style_range(ws, ["C3", "G3", "J3", "K3", "L3"], FONT_HDR, FILL_HDR)

    ws["C4"] = "units sold in box"
    ws["E4"] = "units sold by pieces"
    ws["F4"] = "product cost total"
    ws["G4"] = "packaging in box"
    ws["H4"] = "packaging by pieces"
    ws["I4"] = "pack total"
    style_range(ws, ["C4", "E4", "F4", "G4", "H4", "I4"], FONT_HDR, FILL_HDR)

    ws["C5"] = "box sold"
    ws["D5"] = "total units in boxes"
    style_range(ws, ["C5", "D5"], FONT_HDR, FILL_HDR)

    # Units row
    for c, u in [
        (2, "CAD/unit"),
        (3, "boxes"),
        (4, "pieces"),
        (5, "pieces"),
        (6, "CAD"),
        (7, "CAD/box"),
        (8, "CAD/pc"),
        (9, "CAD"),
        (10, "CAD"),
        (11, "pieces"),
        (12, "CAD"),
        (13, "CAD"),
    ]:
        ws.cell(6, c, u).font = FONT_UNIT
        ws.cell(6, c).border = THIN

    # Row 7 values — illustrative Fixture A spirit
    # UPC from Unit Production Cost total (green link)
    ws["B7"] = "='Unit Production Cost'!H6"
    ws["B7"].font = FONT_LINK
    # box sold (INPUT)
    ws["C7"] = 10  # SKU-BOX approved
    ws["C7"].font = FONT_INPUT
    # total units in boxes = boxes * 4
    ws["D7"] = "=C7*4"
    ws["D7"].font = FONT_CALC
    # pieces sold (STR+MAT+TEA singles) INPUT
    ws["E7"] = 38  # 20+12+6
    ws["E7"].font = FONT_INPUT
    # product cost = UPC * (box units + piece units)
    ws["F7"] = "=B7*(D7+E7)"
    ws["F7"].font = FONT_CALC
    # pack inputs
    ws["G7"] = 0.50
    ws["G7"].font = FONT_INPUT
    ws["H7"] = 0.10
    ws["H7"].font = FONT_INPUT
    ws["I7"] = "=G7*C7+H7*E7"
    ws["I7"].font = FONT_CALC
    ws["J7"] = "=F7+I7"
    ws["J7"].font = FONT_CALC
    # waste
    ws["K7"] = 2
    ws["K7"].font = FONT_INPUT
    ws["L7"] = "=B7*K7"
    ws["L7"].font = FONT_CALC
    ws["M7"] = "=J7+L7"
    ws["M7"].font = FONT_CALC

    for c in range(2, 14):
        ws.cell(7, c).border = THIN
        if c in (6, 9, 10, 12, 13) or c == 2:
            ws.cell(7, c).number_format = "0.00"

    ws["B9"] = "Validation"
    ws["C9"] = '=IF(OR(NOT(ISNUMBER(M7)),M7<0),"INVALID","OK")'
    ws["B9"].font = FONT_HDR
    ws["C9"].font = FONT_CALC

    ws["B11"] = "Note: Final V2 23_COGS Calc keeps full sold/disposal/unallocated/recon; this restores Original left→right readability."
    ws["B11"].font = FONT_NOTE
    autosize(ws, max_w=22)


def main():
    wb = Workbook()
    build_guide(wb)
    build_ingredients(wb)
    build_material_unit_cost(wb)
    build_recipe_master(wb)
    build_upc(wb)
    build_sales_plan(wb)
    build_cogs(wb)

    out = ROOT / "Atelier_Mochi_Layout_Prototype_v1.xlsx"
    wb.save(out)
    store_docs = STORE / "docs" / out.name
    store_docs.parent.mkdir(parents=True, exist_ok=True)
    wb.save(store_docs)
    artifacts = STORE / "artifacts"
    if artifacts.exists():
        wb.save(artifacts / out.name)
    print(f"Wrote {out}")
    print(f"Wrote {store_docs}")


if __name__ == "__main__":
    main()
