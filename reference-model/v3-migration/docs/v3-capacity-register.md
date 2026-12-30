# V3 Capacity Register

Each capacity is defined once in `data_sheets.py`. DATA and CALC sheets use the same number, and every formula range covers it. V2 listed larger DATA reserve targets (for example 5,000 sales rows) that its calculations could not process. V3 keeps the V2 calculation capacities.

Capacity on DATA sheets counts rows in all scenarios, including inactive rows. The 800 derived operational keys count only the selected scenario. An entry on any row below a table, or more than 800 derived keys, raises CAPACITY EXCEEDED and blocks the outputs.

| Item | V2 | V3 | Basis | Calculation paths |
|---|---|---|---|---|
| Sales Plan | 800 | 800 | Owner mandate | Revenue Calc (800), Sales Quantity Expansion (3200), Sales COGS Calc (3200), Sales Margin Calc (800) |
| Production Plan | 400 | 400 | Owner mandate | Production Calc (400), Labour Allocation Calc (400) |
| Shift Plan | 400 | 400 | Owner mandate | Payroll Calc (400) |
| Purchase Plan | 400 | 400 | Owner mandate | Purchase Calc (400) |
| Derived operational keys | 800 | 800 | Owner mandate | Product Quantity Calc (800), Forecast UPC (800), Product COGS Calc (800) |
| OPEX Plan | 200 | 200 | Owner mandate | OPEX Calc (200) |
| Ingredients Master | 40 | 40 | Owner mandate | Material Unit Cost (40), Inventory Calc (1440) |
| Recipe Composition | 100 | 100 | Owner mandate | Recipe Line Calc (100), Material Requirements (3600) |
| Packaging Composition | 50 | 50 | Owner mandate | Packaging Line Calc (50), Packaging Requirements (1800) |
| Product types per SKU | 4 | 4 | Owner mandate (>=4) | Sales Quantity Expansion (3200), Sales COGS Calc (3200) |
| Forecast months | 36 | 36 | Owner mandate | All monthly sheets (36) and entity x month sheets |
| CAPEX Plan | 24 | 24 | V2 register | Asset Calc (24), Depreciation Calc (864) |
| Loan Terms | 20 | 20 | V2 register | Loan Calc (20), Debt Calc (720) |
| Cost Pool Master | 12 | 12 | V2 register | Standard Overhead Rates (12), Overhead Calc (432) |
| Opening Inventory | 50 | 50 | V2 register | Opening Inventory Calc (50) |
| Opening Balances | 20 | 20 | V2 register | Read directly over the full range |
| Supply Pool Master | 36 | 36 | V2 register | Read directly over the full range |
| Supplier Price Master | 40 | 80 | Raised so 40 materials can carry price changes | Price Applicability Calc (80) |
| Recipe Master | 30 | 30 | V2 DATA window | Read directly over the full range |
| Recipe Version Register | 30 | 40 | Raised to allow recipe versions | Recipe Version Calc (40), Component Cost Calc (40), Recipe Unit Cost (40), Recipe Demand Calc (1440) |
| Physical Product Master | 30 | 30 | V2 DATA window | Standard UPC (30), Product Profitability (30) |
| Selling SKU Master | 30 | 30 | V2 DATA window | Standard SKU Cost (30), SKU Profitability (30) |
| Channel Price Master | 40 | 60 | Raised to allow price changes | Channel Price Calc (60) |
| SKU Composition | 40 | 60 | Raised for assorted SKUs | SKU Composition Calc (60) |
| Labour Master | 20 | 20 | V2 DATA window | Read directly over the full range |
| Wage History | 30 | 30 | V2 DATA window | Wage Applicability Calc (30) |
| Standard Labour Activities | 30 | 30 | V2 DATA window | Read directly over the full range |
| Recipe Labour Mapping | 20 | 40 | Raised to match recipe count | Standard Labour Calc (40) |
| Operating Cost Master | 30 | 30 | V2 DATA window | Operating Cost Calc (30), Recurring Cost Calc (1080) |
| Sales Channel Master | - | 10 | New | Channel Profitability (10) |
| Customer Master | - | 30 | New | Read directly over the full range |
| Supplier Master | - | 20 | New | Read directly over the full range |
| Payment Terms Master | - | 20 | New | Read directly over the full range |
| Tax Treatment Master | - | 10 | New | Read directly over the full range |
| Activity Master | - | 40 | New | Activity Profitability (40) |
| Production Session Master | 400 | 400 | Matches Production Plan | Session Calc (400) |
| Material Disposal Plan | - | 50 | New | Material Disposal Calc (50) |
| Loan Schedule | - | 240 | New | Loan Schedule Calc (240) |
| Owner Financing | - | 40 | New | Owner Financing Calc (40) |
| Assumption Overrides | - | 30 | New | Read directly over the full range |
| Category Master | - | 80 | New | Read directly over the full range |
| Unit Conversion Master | - | 30 | New | Read directly over the full range |
| Tax Rate Changes | - | 30 | New | Tax Rate Change Calc (30) |
| Income Tax Adjustments | - | 60 | New | Tax Adjustment Calc (60) |
| Opening Balance Overrides | - | 30 | New | Read directly over the full range |
| Investment Cash Flows | - | 40 | New | Investment Cash Flow Calc (40) |
| Opening Invoices | - | 60 | New | Opening Invoice Calc (60) |
| Receivable Write-offs | - | 40 | New | Write-off Calc (40) |

To raise a capacity, change `CAP` in `data_sheets.py`, rebuild and rerun the tests. Selection codes require fewer than 1,000 price, wage, recipe version and channel price rows.
