import json
import sys
import openpyxl

path = sys.argv[1]
wb = openpyxl.load_workbook(path, data_only=True)

def rows(sheet, start=9):
    ws = wb[sheet]
    headers = [ws.cell(8, c).value for c in range(2, ws.max_column + 1)]
    out = []
    for r in range(start, ws.max_row + 1):
        values = {headers[i]: ws.cell(r, i + 2).value for i in range(len(headers)) if headers[i]}
        if any(v not in (None, "") for v in list(values.values())[:4]):
            out.append(values)
    return out

payload = {
    "productQuantity": [row for row in rows("Product Quantity Calc") if row.get("Operational Key ID")],
    "forecastUpc": [row for row in rows("Forecast UPC") if row.get("Operational Key ID")],
    "monthlyCogs": [row for row in rows("Monthly COGS") if row.get("Month Index")],
    "overhead": [row for row in rows("Overhead Calc") if row.get("Cost Pool ID")],
    "inventory": [row for row in rows("Inventory Calc") if row.get("Material ID")],
    "salesMargin": [row for row in rows("Sales Margin Calc") if row.get("Sales Plan ID")],
    "channels": [row for row in rows("Channel Profitability") if row.get("Channel ID")],
    "activities": [row for row in rows("Activity Profitability") if row.get("Activity ID")],
    "regression": [row for row in rows("DEMO Regression") if row.get("ID") or row.get("Assertion ID")],
}
print(json.dumps(payload, default=str))
wb.close()
