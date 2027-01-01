import json
import sys
import openpyxl

path = sys.argv[1]
wb = openpyxl.load_workbook(path, data_only=True)


def rows(sheet, header_row=8, start=9):
    ws = wb[sheet]
    headers = [ws.cell(header_row, c).value for c in range(2, ws.max_column + 1)]
    out = []
    for r in range(start, ws.max_row + 1):
        values = {headers[i]: ws.cell(r, i + 2).value for i in range(len(headers)) if headers[i]}
        if any(v not in (None, "") for v in list(values.values())[:4]):
            out.append(values)
    return out


def wide(sheet, header_row=8):
    ws = wb[sheet]
    headers = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
    out = []
    for r in range(header_row + 1, ws.max_row + 1):
        values = {headers[i]: ws.cell(r, i + 1).value for i in range(len(headers)) if headers[i]}
        if any(v not in (None, "") for v in list(values.values())[:2]):
            out.append(values)
    return out


payload = {
    "monthlyOpex": [row for row in rows("Monthly OPEX") if row.get("Month Index")],
    "workingCapital": [row for row in rows("Working Capital Calc") if row.get("Month Index")],
    "tax": [row for row in rows("Tax Calc") if row.get("Month Index")],
    "debt": [row for row in rows("Debt Calc") if row.get("Loan ID")],
    "depreciation": [row for row in rows("Depreciation Calc") if row.get("Asset ID")],
    "preTax": [row for row in rows("Pre-Tax Profit Calc") if row.get("Month Index")],
    "position": [row for row in rows("Financial Position Calc") if row.get("Month Index")],
    "funding": [row for row in rows("Funding Analysis") if row.get("Month Index")],
    "company": [row for row in rows("Company Profitability") if row.get("Month Index")],
    "plMonthly": wide("P&L Monthly"),
    "cashMonthly": wide("Cash Flow Monthly"),
    "bsMonthly": wide("Balance Sheet Monthly"),
    "plAnnual": wide("P&L Annual"),
    "cashAnnual": wide("Cash Flow Annual"),
    "bsAnnual": wide("Balance Sheet Annual"),
    "ratios": wide("Financial Ratios"),
    "scenarioSummary": wide("Scenario Summary"),
    "investment": wide("Investment Analysis"),
    "regression": [row for row in rows("DEMO Regression") if row.get("ID") or row.get("Assertion ID")],
}
print(json.dumps(payload, default=str))
wb.close()
