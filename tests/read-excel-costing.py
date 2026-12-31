import json
import sys
import openpyxl

wb = openpyxl.load_workbook(sys.argv[1], data_only=True)

def rows(sheet):
    ws = wb[sheet]
    headers = [ws.cell(8, c).value for c in range(2, 30)]
    out = []
    for r in range(9, 80):
        if not ws.cell(r, 2).value:
            continue
        out.append({headers[c - 2]: ws.cell(r, c).value for c in range(2, 30) if headers[c - 2]})
    return out

print(json.dumps({
    "materials": rows("Material Unit Cost"),
    "components": rows("Component Cost Calc"),
    "recipes": rows("Recipe Unit Cost"),
    "products": rows("Standard UPC"),
    "skus": rows("Standard SKU Cost"),
    "readiness": wb["Model Readiness"]["C9"].value,
    "standardReadiness": wb["Model Readiness"]["C11"].value,
    "checks": {
        wb["Model Checks"].cell(r, 2).value: {
            "failures": wb["Model Checks"].cell(r, 8).value,
            "status": wb["Model Checks"].cell(r, 12).value,
        }
        for r in range(9, 90)
        if wb["Model Checks"].cell(r, 2).value
    },
}, default=str))
