"""Field-by-field audit of the pre-implementation mapping register.

Every V2 field gets its own row. Corrections and omissions found in the audit are applied here, so
mapping.py stays as it was committed before implementation.

Each line "field=>target" replaces or adds a field. Targets are "key:Field" on V3 sheet `key`, optionally
followed by "~note". Several targets are joined by " + ". "!reason" retires a field and "-" drops a grouped one.
"""
import mapping

ACT = "The source Status decides whether the row is calculated; inactive rows stay blank on the calculation sheet"
DER = "Operational keys are derived from in-scope sales and production rows"
CMP = "Simultaneous scenario comparison is deferred to the web application (D-109-REV); V2 left this disabled"
AGG = "V2 showed one total; V3 holds the amount for every month"
ONE = "V2 showed this for month 1 only; V3 holds it for every month"
ROW = "Row pointer to the record on the same row of the source sheet"
SEL = "Selection Code is non-zero only for an applicable record; overlaps are rejected"
WIN = "Window Start and Window End are compared with the date of use"
MON = "Month Index on Forecast Calendar identifies the month"
LAG = "The override selects a payment term that carries the lag"

# (V2 sheet prefix, V2 table prefix): {field: target}
O = {}


def o(sheet, table, text):
    d = O.setdefault((sheet, table), {})
    for line in filter(str.strip, text.splitlines()):
        f, t = line.split("=>")
        d[f.strip()] = t.strip()


TABLE = {("15_", "Operational"): ("qty", "REPLACED")}
# Tails of retirement reasons that contained a semicolon.
FRAGMENTS = {"overrides live on Assumption Overrides", "calendar is formula-driven", "sheets read Forecast Calendar directly",
             "map IDs recorded in the ID dictionary", "plans carry the scenario"}

o("00", "Guide", """
Colour legend=>ug:Colours
Workbook Version=>ug:Version
Layers and policies=>ug:Guidance~Each policy has its own topic on User Guide
""")
o("01", "Assumptions", """
Scenario ID=>ovr:Scenario ID~Assumptions holds Base values; other scenarios override them on Assumption Overrides
ASM-007..010, ASM-012 Capacity inputs=>-
ASM-007 CALC Capacity Materials=>cov:CALC Capacity~Fixed capacity of Material Unit Cost (40)
ASM-008 CALC Capacity Recipe Lines=>cov:CALC Capacity~Fixed capacity of Recipe Line Calc (100)
ASM-009 CALC Capacity SKUs=>cov:CALC Capacity~Fixed capacity of Standard SKU Cost (30)
ASM-010 DATA Capacity Materials Entity=>cov:CALC Capacity~Fixed capacity of Ingredients Master (40)
ASM-012 DATA Capacity Prices=>cov:CALC Capacity~Fixed capacity of Supplier Price Master (80)
ASM-TAX-SALES=>tax:Tax Rate~Each SKU names its tax treatment
ASM-TAX-PURCH=>tax:Tax Rate~Each material names its tax treatment
ASM-TAX-PURCH-REC=>tax:Recoverable Share
ASM-BUILD-MODE=>ctl:CTL-MODE~Fixed at build time and shown on Model Readiness
ASM-BURDEN-CONFIRM=>asm:Status~Status of ASM-005
ASM-YIELD-CONFIRM=>asm:Status~Status of ASM-006
""")
o("01", "Validity", f"""
Horizon Months Valid=>ctl:Validation~Validation of ASM-HORIZON
Forecast Start Format Valid=>ctl:Validation~Validation of ASM-FORECAST-START
Calendar Driven=>cal:Forecast Month~V2 held constant text; the calendar is still formula-driven from start and horizon
Completeness=>chk:CHK-ASM~Covers missing and unconfirmed assumptions. Requiring active sales was removed by v1.5.4 fix 3
""")
o("01", "Calendar", """
CalMirror copies=>cal:Month Label~The per-sheet copies were helper cells; sheets now read Forecast Calendar directly
""")
o("02", "Supplier", f"""
Purchase Quantity in Base Units=>price:Purchase Qty~Entered in purchase units and converted to base units
Material|MonthKey=>pa:Material ID + pa:Window Start~Lookup helper replaced by date-window selection
Mat|Sup|MonthKey=>pa:Price Key~Lookup helper replaced by date-window selection
""")
o("03", "Recipe Lines", """
Parent Recipe ID=>rv:Recipe ID~Reached through Recipe Version ID
Recipe Version=>rl:Recipe Version ID
Unit Conversion Factor=>rlc:Conversion Factor~Derived from Unit Conversion Master unless Conversion Override is filled in
""")
o("04", "Selling", "Type=>ssku:SKU Type~Derived from the composition; no V2 formula read the entered type")
o("04", "Channel", "Tax Rate=>cpc:Tax Rate")
o("04", "Packaging", "Application Stage=>pkc:Stage~Derived from the consumption driver")
o("05", "Standard", "Standard Cost Classification=>lab:Classification~No V2 formula read this field; classification is held on the labour role")
o("05", "Recipe", "Recipe ID=>ram:Recipe ID + ram:Recipe Version ID~Recipe Version ID gives per-version labour")
o("06", "Operating", """
Fixed/Variable/Mixed=>oc:Behaviour~V2 handled only Fixed and Variable; enter a mixed cost as one fixed and one variable cost
Normal Capacity=>cpool:Normal Capacity~Held once per pool
""")
o("06", "Product", """
Map ID=>!V2 used one pool per product and looked it up by product. The pool is now an attribute of the product; PCM IDs are listed in v3-id-mapping.csv
Active Status=>prd:Cost Pool ID~Every product must name a pool; use a No overhead pool where none applies
Notes=>prd:Notes~V2 note on POOL-NONE is expressed by Pool Type on Cost Pool Master
""")
o("07", "Channels", """
Record Type=>!The record type is the sheet itself: Sales Channel Master, Customer Master or Tax Treatment Master
Notes=>chn:Notes + cust:Notes
Active Status=>chn:Status + cust:Status
""")
o("07", "Channel", """
Channel ID=>chn:Channel ID + chn:Payment Terms ID~The channel points to its terms
""")
o("07", "Forecast", "Month=>cal:Month Label")
o("08", "Supply", "Scenario ID=>pool:Scenario ID~Optional. A pool tagged with a non-Base scenario is rejected in other scenarios")
o("09", "Sales", f"Settlement Lag Months Override=>sales:Payment Terms Override ID~{LAG}")
o("12", "Purchase", f"""
Purchase Qty (base)=>purch:Purchase Qty~Entered in purchase units and converted to base units
Unit Cost Override=>purch:Unit Price Override~Per purchase unit
Override Flag=>pu:Unit Price Override~V2 flag was ISNUMBER of the override; a non-blank override is used
Payment Lag Months Override=>purch:Payment Terms Override ID~{LAG}
""")
o("14", "CAPEX", """
Purchase Date=>asset:Purchase Month + asset:Purchase Date~V2 held a month. The optional date drives day-based payment and tax
Depreciation Method=>asset:Depreciation Method~Straight line only, as in V2 and spec section 25
Opening Gross=>asset:Asset Origin + asset:Acquisition Cost~An Existing asset's cost is its opening gross
""")
o("15_", "Operational", f"""
Operational Key ID=>qty:Operational Key ID~{DER}. The ID is Scenario|Month|Pool|Product
Active Status=>!{DER}. Deactivate the sales or production rows instead
Notes=>!{DER}, so there is no input row. Notes belong on the sales or production rows
""")
o("15F", "Loan", """
Interest Timing=>loan:Interest Timing~V2 stored the field but always paid in month; V3 applies it
Opening Principal=>loan:Loan Origin + loan:Principal Amount~An Existing loan's principal is its opening principal
""")
o("15F", "Custom", "Scheduled Interest=>sched:Scheduled Interest~V2 stored the field but ignored it; V3 uses it when filled in")
o("16", "Opening material", """
As-Of Month=>oinv:As-Of Month~Optional; must equal the forecast start month
Scenario ID=>oinv:Scenario ID
""")
o("16", "Opening Accounts", """
Scenario ID=>obo:Scenario ID~Opening Balances holds Base values; other scenarios override them
Status=>ob:Status~Inactive counts as 0. Derived accounts follow the status of their detail rows
Materials Opening Value=>obc:OA-INV~Resolved Amount of OA-INV
""")
o("17", "Table A", f"""
Expansion ID=>exp:Sales Plan ID + exp:Slot~The row is identified by its key
Sales Active=>sales:Status~{ACT}
Lookup Key=>scc:Slot Key
Composition ID=>scc:Composition ID~Reached through Composition Row
Comp Active=>sc:Status~{ACT}
""")
o("17", "Table B", f"""
Key Active=>!{DER}, so every derived key is active
Feasibility=>qty:Validation~A shortage gives SHORTAGE
In Register=>!{DER}, so no separate register exists. Coverage Check confirms each source row has a key
Scenario In Scope=>qty:Scenario ID~{DER}
""")
o("17", "Table C", """
Composition slots >4 overflow=>chk:CHK-DATA~TOO MANY COMPONENTS on SKU Composition
Duplicate operational composite keys=>qty:Grain Count
Any recon Validation INVALID=>chk:CHK-QTY
Any feasibility FAIL=>chk:CHK-QTY
Expansion OK rows=>exp:Validation~Count of OK rows; no separate total
Recon OK rows=>qty:Validation~Count of OK rows; no separate total
Demand coverage=>chk:CHK-COV
Composition slot overflow=>chk:CHK-DATA
Duplicate OpKeys=>chk:CHK-QTY
Recon validation=>chk:CHK-QTY
""")
o("18", "Revenue lines", f"""
Active Status=>sales:Status~{ACT}
Applicable Price Count=>rev:Price Record No~{SEL}
Comparison Line Revenue=>!{CMP}
Comparison Validation=>!{CMP}
""")
o("18", "Revenue Totals", """
Plan Ready=>rdy:Operations Readiness
Any INVALID active sales lines=>chk:CHK-REV
Draft Revenue by Month=>mcogs:Draft Revenue
""")
for s, t, src, use in (("19A", "Table A", "price", "muc"), ("20", "Table A", "wage", "sl")):
    k = "pa" if src == "price" else "wa"
    o(s, t, f"""
Active Status=>{src}:Status~{ACT}
Active Scenario=>asm:ASM-002
DateOK=>{k}:Window Start + {k}:Window End~{WIN}
ScenarioOK=>{k}:Scenario ID~Only Base and selected-scenario records are listed
ActiveOK=>{src}:Status~{ACT}
Applicable=>{use}:Selection Code~{SEL}
""")
o("19A", "Table B", f"ApplicableCount=>muc:Price Record No~{SEL}")
o("19B", "Table A", """
UnitCompatible=>rlc:Conversion Factor~An incompatible unit gives 0 and fails validation
Applicable Material Cost=>rlc:Material Unit Cost
Extended Material Cost=>rlc:Direct Material Cost
""")
o("19_", "Table A", "UnitCompatible=>rlc:Conversion Factor~An incompatible unit gives 0 and fails validation")
o("19_", "Table B", "Physical Product ID=>supc:Recipe ID~The product names its recipe; one recipe may serve several products")
o("20", "Table B", f"""
ApplicableWageCount=>sl:Wage Record No~{SEL}
Burden Override=>wa:Employer Burden Override
""")
o("20", "Table F", f"""
Shift Active=>shift:Status~{ACT}
ApplicableWageCount=>pay:Wage Record No~{SEL}
SessionOnly Flag=>pay:Allocation Basis~Basis 1 is a session-only shift
Mfg Class Flag=>pay:Allocation Basis~Basis 0 is non-manufacturing or unassignable; Manufacturing Payroll holds the amount
""")
o("20", "Table G0", f"""
PP Active=>prod:Status~{ACT}
""")
o("20", "Table G", """
Forecast Month=>fupc:Month Index
Supply Pool=>fupc:Supply Pool ID
Physical Product ID=>fupc:Physical Product ID
Product-Month Gross=>la:Product Driver~Held per production line
DL from G0 Sessioned=>la:Allocated Payroll~Held per production line and summed into Direct Labour
DL from Unsessioned Product Shifts=>la:Product Payroll Allocated~Held per production line
Spare=>!Empty placeholder column in V2
DL from Product Shifts=>la:Product Payroll Allocated~Held per production line
DL from Session Shifts=>la:Session Payroll Allocated~Held per production line
""")
o("20", "Payroll", f"""
Total Active Planned Payroll=>wc:Payroll Incurred~{AGG}
Payroll identity check=>mcogs:Payroll Difference~{AGG}
Any INVALID / incomplete payroll allocation=>chk:CHK-PAY
Unallocated payroll total=>mcogs:Unallocated Payroll~{AGG}
Manufacturing payroll incurred=>mcogs:Manufacturing Payroll~{AGG}
Selling/Admin payroll (to OPEX)=>mox:Selling Payroll + mox:Administrative Payroll~{AGG}
Selling/Admin Payroll by Month=>mox:Selling Payroll + mox:Administrative Payroll
""")
o("21", "Table A", f"Active Status=>oc:Status~{ACT}")
o("21", "Table B", """
Pool Active Status=>cpool:Status
Std FOH Rate=>soh:Std FOH Rate~Includes standard manufacturing depreciation; the V2 basis is Std FOH Rate excluding Depreciation
""")
o("21", "Table C", """
Scenario ID=>asm:ASM-002
Pool Active=>cpool:Status
FOH Amount=>oh:Fixed Overhead Costs~Excludes manufacturing depreciation, as in V2
""")
o("21", "Table D", f"""
Forecast Month=>fupc:Month Index
Physical Product ID=>fupc:Physical Product ID
Key Active=>!{DER}, so every derived key is active
Validation=>fupc:Validation
""")
o("22", "Table A", f"""
Active Status=>pk:Status~{ACT}
Material Validation=>muc:Validation~A missing material cost fails the packaging line
""")
o("22", "Table B", "Production Packaging per Sellable=>supc:Packaging per Gross Unit + supc:Packaging per Sellable Unit~Pre-inspection packaging is carried per gross unit")
o("22", "Table D", "Default DEMO Channel Price=>ssku:Reference Channel Price")
o("22", "Stage 1", """
Live fixture metrics=>-
Component batch cost=>cc:Batch Material Cost~Snapshot links are read on the calculation sheets
Component unit cost=>cc:Material Cost per Unit~Also REG-14 in DEMO
Finished DM per gross=>ruc:Material Cost per Unit~Also REG-15 in DEMO
Standard DL per gross=>ruc:Labour Cost per Unit~Also REG-16 in DEMO
Standard sellable UPC=>supc:Standard Cost per Sellable Unit
Standard VOH and FOH=>supc:Standard VOH per Gross Unit + supc:Standard FOH per Gross Unit
SKU standard total cost=>ssku:Standard SKU Cost
Usable unit cost=>muc:Cost per Usable Unit
ApplicableCount=>muc:Price Record No
""")
o("23", "Table A", "Qty Validation=>qty:Validation")
o("23", "Tables B", """
Unabsorbed manufacturing cost=>mcogs:Unabsorbed Manufacturing Cost + mcogs:Unallocated Payroll~V2 combined both
Mfg identity=>mcogs:Reconciliation Difference
Draft Revenue=>mcogs:Draft Revenue
Validated Revenue=>mcogs:Validated Revenue
Gross Profit (validated)=>cop:Gross Profit
M2 Unallocated FOH=>mcogs:Unallocated Fixed Overhead
Qty identity=>qty:Closing Qty~Disposal is sellable less sold, so the identity holds by construction
Source production packaging consume value=>mcogs:Production Packaging Consumed
Source total incurred mfg=>mcogs:Manufacturing Cost Incurred
Disposition total=>mcogs:Reconciliation Difference~The disposition is the second term of this difference
Independent source vs disposition recon=>mcogs:Reconciliation Difference
Allocated-path incurred=>mcogs:Allocated Manufacturing Cost
Source vs allocated-path=>mcogs:Validation~ALLOCATION FAIL
Table C Forecast Month=>mcogs:Forecast Month
Table C Incurred Mfg=>mcogs:Manufacturing Cost Incurred
Table C Sold Mfg=>mcogs:Sold Manufacturing Cost
Table C Unalloc FOH=>mcogs:Unallocated Fixed Overhead
Table C Unabsorbed=>mcogs:Unabsorbed Manufacturing Cost + mcogs:Unallocated Payroll
Table C Sale Pack=>mcogs:Sale Packaging
Bridge Sale Pack=>mcogs:Bridge Sale Packaging
""")
o("23", "Table D", f"""
Scenario ID=>rev:Scenario ID
Direct Sales Cost=>sm:Direct Cost~Held per sales line
Sales Line Active=>sales:Status~{ACT}
Revenue Line Status=>rev:Validation
FOH per Sellable (allocated)=>scogs:FOH per Sellable
Allocated FOH in Sold Mfg=>scogs:Allocated FOH in Sold Cost
Comparison Status=>!{CMP}
""")
o("23", "Bridge", f"""
Any monthly bridge recon FAIL or INVALID=>chk:CHK-MCOGS
COGS recon analytical readiness=>rdy:Operations Readiness
Bridge Sold Mfg (M1)=>mcogs:Bridge Sold Cost~{ONE}
Bridge Sale Pack (M1)=>mcogs:Bridge Sale Packaging~{ONE}
Bridge Direct Sales Cost (M1)=>cop:Direct Cost~{ONE}
Bridge vs Company Sold Mfg recon (M1)=>mcogs:Bridge Difference~{ONE}
Bridge vs Company Sale Pack recon (M1)=>mcogs:Bridge Difference~{ONE}
Company COGS recon incl unabsorbed (M1)=>mcogs:Reconciliation Difference~{ONE}
Bridge Sold Mfg (full horizon)=>mcogs:Bridge Sold Cost~{AGG}
Company Sold Mfg (full horizon)=>pla:Sold Manufacturing Cost
Bridge vs Company Sold Mfg recon (full horizon)=>chk:CHK-MCOGS
Bridge Sale Pack (full horizon)=>mcogs:Bridge Sale Packaging~{AGG}
Company Sale Pack (full horizon)=>pla:Sale Packaging
Bridge vs Company Sale Pack recon (full horizon)=>chk:CHK-MCOGS
April month bridge recon=>mcogs:Bridge Difference~Held for every month
April company Total COGS=>mcogs:Total COGS~Held for every month
April Base sales qty=>sm:Approved Qty~Held per sales line
REGRESSION ONLY April financial present=>!Fixture-only indicator. The April case is numerical test N13
Bridge Truly Variable Mfg (M1)=>sm:Variable Manufacturing Cost~Held per sales line
Bridge Allocated FOH in Sold (M1)=>scogs:Allocated FOH in Sold Cost~Held per bridge row
Bridge INVALID in-scope count (M1)=>mr:Operations Failures~{ONE}
""")
o("24", "Table A", f"Active=>oxp:Status~{ACT}")
o("24", "Table B", """
Master Replaced=>mox:Replaced Recurring OPEX
Selling/Admin Payroll=>mox:Selling Payroll + mox:Administrative Payroll
Validation=>chk:CHK-OXC + mr:Finance Failures
""")
o("25", "Asset", f"""
Active?=>asset:Status~{ACT}
In Service?=>ac:In-service Index~Depreciation runs from this index
Opening Gross=>dep:Opening Gross
Method=>asset:Depreciation Method
Non-Mfg Usage=>ac:Non-manufacturing Usage
Opening AD=>dep:Opening Accumulated Depreciation
""")
o("25", "Monthly", """
Month=>fp:Forecast Month
CAPEX Cash=>fp:CAPEX Payments~Shown as a negative cash flow
Accum Dep=>fp:Accumulated Depreciation~Shown as a negative amount
Validation=>chk:CHK-AC
""")
o("26", "Loan", "Interest Paid=>debt:Interest Paid")
o("26", "Monthly", """
Interest Paid=>fin:Interest Paid
Validation=>chk:CHK-DEBT + mr:Finance Failures
""")
o("27", "Table A", f"""
Parent Recipe ID=>rdm:Recipe Version ID~Reached through Version Row
Qty per Batch=>mrq:Qty per Output Unit~Batch quantity divided by batch output
Line Active=>rl:Status~{ACT}
Finished Gross Demand=>mrq:Finished Demand
Validation=>mrq:Failure Flag
""")
o("27", "Table B", f"""
Component Recipe ID=>rdm:Recipe Version ID~Reached through Version Row
Material ID=>mrq:Input ID
Mat Qty per Comp Batch=>mrq:Qty per Output Unit~Batch quantity divided by batch output
Comp Batch Output=>rlc:Batch Output Qty
Line Active=>rl:Status~{ACT}
Forecast Month=>mrq:Month Index
Validation=>mrq:Failure Flag
Issue Rate=>mrq:Issue Rate
Finished Recipe Consumer=>mrq:Component Value~Each finished line carries its own component cost
""")
o("27", "Table C", f"""
Applies To Entity Type=>pkc:Target Type
Status=>pk:Status~{ACT}
Validation=>prq:Failure Flag
""")
o("27", "Table D0", f"""
Price Applic Count=>pu:Price Record No~{SEL}
Active Flag=>purch:Status~{ACT}
""")
o("27", "Table D ", """
Scenario ID=>asm:ASM-002
WA Receipt Unit Cost=>inv:Receipt Unit Cost
""")
o("27", "Table E", """
Packaging Composition ID=>prq:Packaging Composition ID
Stage=>prq:Stage
Material ID=>prq:Packaging Material ID
Applies To ID=>prq:Target ID
Forecast Month=>prq:Month Index
Qty=>prq:Packaging Qty
Validation=>prq:Failure Flag
""")
o("27", "Table F Production", """
Physical Product ID=>fupc:Physical Product ID
Prod Pack Rate per Sellable=>fupc:Packaging per Sellable~Held per operational key
Validation=>fupc:Validation
""")
o("27", "Inventory", f"""
Any inventory shortage=>chk:CHK-INV
Sale-stage pack cost (all months)=>pla:Sale Packaging
Production-stage pack cost (all months)=>mcogs:Production Packaging Consumed~{AGG}
Inventory readiness=>chk:CHK-INV + chk:CHK-PU
Purchase transaction valuation check=>chk:CHK-PU
Source ingredient consume value=>mcogs:Direct Materials Consumed~{AGG}
""")
o("27", "Table F Customer", """
Sales Plan ID=>rev:Sales Plan ID
Forecast Month=>rev:Forecast Month
Channel ID=>rev:Channel ID
Net Line Revenue=>rev:Draft Revenue
Settlement Status=>rev:Settlement Status
""")
o("27", "Table G", """
Purchase Plan ID=>pu:Purchase Plan ID
Forecast Month=>pu:Forecast Month
Material ID=>pu:Material ID
Receipt Value=>pu:Receipt Value
Settlement Status=>pu:Settlement Status
""")
o("27", "Table H", """
Gross Invoices=>wc:Customer Invoices + wc:Processed Sales~Processor sales are tracked separately
Collections=>wc:Customer Collections + wc:Processor Settlements
Closing AR=>wc:Customer AR + wc:Processor Receivables
Materials Inventory Value=>wc:Total Inventory
AR Validation=>chk:CHK-REV + mr:Operations Failures
AP Validation=>chk:CHK-PU + mr:Operations Failures
""")
o("28", "Tax", """
Sales Tax Rate=>tax:Tax Rate
Income Tax Rate=>tx:Income Tax Rate
Sales Tax Remittance Lag Months=>asm:ASM-TAX-REMIT
Purchase Tax Rate=>tax:Tax Rate
Purchase Tax Recoverable Share=>tax:Recoverable Share
Income Tax Payment Lag Months=>asm:ASM-TAX-INCOME-PAY-LAG
Net Sales=>tx:Net Sales
Gross Invoices=>tx:Gross Invoices
Sales Tax Settle Month=>tx:Sales Tax Settlement Index
Income Tax Settle Month=>tx:Income Tax Settlement Index
Validation=>tx:Validation
Month Index=>tx:Month Index
""")
for s, k, lab in (("29", "pla", "Total and FY columns"), ("30", "cfa", "Total and FY columns"), ("31", "bsa", "Total/End and FY columns")):
    o(s, "Balance" if s == "31" else "", f"""
{lab}=>-
Total column=>{k}:Full Horizon
FY columns=>{k}:Year 1~Year 1 to Year 4
""")
o("31", "Balance", """
Inventory=>bs:Raw Material Inventory + bs:Packaging Inventory
Debt=>bs:Current Debt + bs:Long-term Debt
Tax Payable=>bs:Sales Tax Payable + bs:Income Tax Payable
""")
o("31", "Opening", """
Opening Assets=>obc:Signed Amount~Positive signed amounts
Opening L+E=>obc:Signed Amount~Negative signed amounts
Opening BS Difference=>chk:CHK-OPEN~Fails when signed amounts do not net to zero
Opening BS Status=>chk:CHK-OPEN
""")
o("32", "Table A", """
Active Scenario=>ssum:Selected Scenario
Overall Financial Readiness=>rdy:Overall Readiness
Profitability Validation=>chk:CHK-BRIDGE + rdy:Overall Readiness
Analysis Month=>asm:ASM-ANALYSIS-FROM + asm:ASM-ANALYSIS-TO~A single month or a range
Revenue Growth %=>cop:Revenue Growth
Variable Selling/Pack=>cop:Sale Packaging~V2 read sale packaging here
EBITDA=>cop:EBITDA
Net Income=>cop:Net Income
NI Margin %=>cop:Net Margin
BE Notes=>ug:Break-even~V2 repeated constant text on every row
Cost behaviour notes=>ug:Break-even
Layout register=>nav:Worksheet~Each table has its own sheet
Company COGS recon=>mcogs:Reconciliation Difference
""")
UN = "Unallocated Shared Cost (company total)"
o("32", "Table B", f"""
Unallocated Mfg=>chp:{UN}~V2 held a constant 0
Corporate OPEX=>cop:Fixed OPEX~V2 repeated company OPEX on the first channel row
Channel Revenue vs Company=>chk:CHK-BRIDGE
Channel Direct Cost vs Bridge=>chk:CHK-BRIDGE
""")
o("32", "Table C", f"""
Unallocated (explicit company)=>acp:{UN}~V2 held a constant 0
Activity Revenue vs Company=>chk:CHK-BRIDGE
Activity Direct Cost vs Bridge=>chk:CHK-BRIDGE
""")
o("32", "Table D", """
Standard UPC=>skp:Standard SKU Cost~V2 held a constant label; V3 shows the amount
SKU Direct Cost vs Bridge=>chk:CHK-BRIDGE
""")
o("33", "Ratio", """
Debt Maturity Completeness=>rat:Debt Maturity Completeness
Numerator/Denominator/Definition=>-
Metric=>rat:Ratio
Month=>rat:Period
Value=>rat:M1~One column per month
Numerator=>ratc:Gross Margin: Numerator~One Numerator row for every ratio
Denominator=>ratc:Gross Margin: Denominator~One Denominator row for every ratio
Definition / Source=>rat:Definition
Ratio Status=>ratc:Ratio Status
Status=>ratc:Ratio Status
""")
o("34", "Funding", """
Minimum Desired Cash=>fund:Minimum Desired Cash
Funding Analysis Status=>mr:Finance Ready~Each month shows NOT READY when this is 0
Required Additional Funding=>fund:Funding Gap~V2 repeated the monthly gap
Maturity Exposure=>fund:Maturity Exposure~Scheduled principal, as in V2
Production Sell-through KPI=>fund:Production Sell-through
Peak/Lowest/First shortfall=>-
Peak Funding Shortfall=>rdy:Peak Funding Gap
Lowest Forecast Cash=>rdy:Lowest Cash
First Shortfall Month=>rdy:First Funding Gap Month
""")
o("35S", "", f"""
Engine Status=>!{CMP}
Authoritative engine=>!{CMP}
Do not repair=>!{CMP}
""")
o("35_", "", f"""
Selected Active Scenario=>ssum:Selected Scenario
Active Scenario Recognized=>ctl:Validation~Validation of ASM-002
Selected FS Revenue M1=>pl:Total Revenue~Column M1
Selected FS COGS M1=>pl:Total COGS~Column M1
Selected FS NI M1=>pl:Net Income~Column M1
Selected Closing Cash M1=>cf:Closing Cash~Column M1
Horizon Months=>ssum:Horizon Months
Simultaneous Comparison=>!{CMP}
Scenario ID=>scn:Selected Scenario~V2 listed every scenario; V3 lists the selected one and Base for each plan
Sales/Production/Shift/Purchase/OPEX/CAPEX/Financing Rows Active=>-
""" + "".join(f"{a} Rows Active=>scn:{b}~Selected Scenario Rows and Base Rows for {b}\n" for a, b in (
    ("Sales", "Sales Plan"), ("Production", "Production Plan"), ("Shift", "Shift Plan"), ("Purchase", "Purchase Plan"),
    ("OPEX", "OPEX Plan"), ("CAPEX", "CAPEX Plan"), ("Financing", "Loan Terms"))) + f"""
Is Selected?=>scn:Effective Scenario
Selected FS Rev/COGS/NI=>-
Selected FS Rev M1=>pl:Total Revenue~Column M1
Selected FS COGS M1 (plan row)=>pl:Total COGS~Column M1
Selected FS NI M1 (plan row)=>pl:Net Income~Column M1
Status=>rdy:Overall Readiness
Simultaneous comparison status=>!{CMP}
Selected-scenario path status=>rdy:Overall Readiness
""")

COV = {"CHK-CAP-MAT": "mat", "CHK-CAP-PRICE": "price", "CHK-CAP-RL": "rl", "CHK-CAP-SKU": "sku", "CHK-CAP-RA": "ram",
       "CHK-COV-MAT": "mat", "CHK-COV-RCP": "rv", "CHK-COV-SKU": "sku", "CHK-COV-RL": "rl", "CHK-COV-PP": "prd", "CHK-COV-SC": "sc",
       "CHK-COV-PK": "pk", "CHK-COV-OC": "oc", "CHK-COV-PM": "cpool", "CHK-COV-RA": "ram", "S2-COV-PROD": "prod", "S2-COV-PURCH": "purch",
       "S2-COV-SALES": "sales", "S2-COV-SHIFT": "shift", "S3-COV-CAPEX": "asset", "S3-COV-LOAN": "loan", "S3-COV-OPEX": "oxp"}
CHK = {"CHK-CAP-EXH": "COV", "CHK-COST-COMPLETE": "STD-SUPC", "S2-COV-COMP": "DATA", "S2-COV-DEMAND": "COV", "S2-COV-OPKEY": "COV",
       "S2-DUP-OPKEY": "QTY", "S2-FEAS": "QTY", "S2-INV": "INV", "S2-INV-READY": "INV", "S2-MFG-ID": "MCOGS", "S2-PAYROLL-ALLOC": "PAY",
       "S2-PAYROLL-ID": "MCOGS", "S2-PURCH-TXN": "PU", "S2-RECON-INVALID": "QTY", "S2-SALES-VALID": "REV", "S2-SRC-ALLOC": "MCOGS",
       "S2-SRC-RECON": "MCOGS", "S5B-COV-SALES-ELIGIBLE": "COV", "S5B-HORIZON-VALID": "ASM", "S5B-OUT-OF-HORIZON-OPEX": "OXC",
       "S5B-OUT-OF-HORIZON-PROD": "PC", "S5B-OUT-OF-HORIZON-PURCH": "PU", "S5B-OUT-OF-HORIZON-SALES": "REV", "S5B-OUT-OF-HORIZON-SHIFT": "PAY",
       "S5B-RECON-TO-READY": "QTY", "S3-CAPEX-VALID": "AC", "S3-INV-OPEN-RECON": "OPEN", "S3-AP-VALID-(month)": "PU",
       "S3-AR-VALID-(month)": "REV", "S3-DEBT-VALID-(month)": "DEBT", "S3-OPEX-VALID-(month)": "OXC", "S3-OPEN-BS": "OPEN",
       "S3-BS-BAL-(month)": "FP", "S3-RECON-AR-(month)": "FP", "S3-RECON-CASH-(month)": "FP", "S3-RECON-DEBT-(month)": "FP"}
NOTE = {"S3-INV-OPEN-RECON": "OA-INV is derived from the detail, so it cannot differ; invalid detail fails CHK-OPEN",
        "S5B-COV-SALES-ELIGIBLE": "Expansion capacity is fixed at 800 x 4",
        "S3-RECON-AR-(month)": "The balance sheet reads Working Capital Calc directly; CHK-FP tests balance and cash",
        "S3-RECON-CASH-(month)": "Both statements read one cash figure; CHK-FP tests it against direct cash",
        "S3-RECON-DEBT-(month)": "Current plus long-term debt equals Financing Calc by construction; CHK-FP tests balance"}
o("36", "Stage", """
CHK-CAP-* and CHK-COV-*=>-
S5B-OUT-OF-HORIZON-*=>-
S3-BS-BAL=>-
S3-RECON-*=>-
Expected=>chk:Tolerance~Zero failures passes
Coverage helper Entity=>cov:Source Sheet
Coverage helper CALC_CAP=>cov:CALC Capacity
Coverage helper Overflow first DATA row=>cov:Records Beyond Capacity~Scanning starts on the row after the table
CHK-COMP-LABOUR=>!Checked one fixture recipe (RCP-SKIN-DEMO). Invalid component labour on any recipe raises CHK-STD-CC
CHK-FONT-META=>!V2 showed NOT EVALUATED in the workbook. Structural test S04 verifies colours in the exported file
""" + "".join(f"{a}=>chk:CHK-{b}" + (f"~{NOTE[a]}" if a in NOTE else "~Monthly failures feed Monthly Readiness" if "(month)" in a else "") + "\n" for a, b in CHK.items()))
o("36", "Readiness", """
Overall Readiness=>rdy:Operations Readiness~V2 Overall Readiness covered the operational checks
Schedule Integrity=>mr:Overall Finance Ready~Combined with the financial checks
Monthly FS Readiness=>mr:Finance Ready
Overall Financial Readiness=>rdy:Overall Readiness
""")

EXTRA = [("22_UPC Calc", "Table C SKU Composition Cost Expansion", "scc", "MIGRATED", f"""
Composition ID=>scc:Composition ID
Parent Selling SKU ID=>scc:Selling SKU ID
Physical Product ID=>scc:Physical Product ID
Physical Qty=>scc:Qty per SKU
Active Status=>sc:Status~{ACT}
Physical Standard Sellable UPC=>scc:Standard Unit Cost
Extended Component Cost=>scc:Extended Cost
Validation=>scc:Validation
""")]

RENAME = {"From Index": "Window Start", "To Index": "Window End", "As-Of Index": "As-Of Date"}


def build(m):
    """Return (rows, errors). Row: v2 sheet, table, field, [(key, target)], status, note."""
    by = {t.sheet: t.key for t in m.T.values()}
    cov = {}
    for r in m.T["cov"].rows:
        cov.setdefault(r["src"], r["id"])
    d = O[("36", "Stage")]
    for a, k in COV.items():
        d[a] = f"cov:{cov[m.T[k].sheet]}~Coverage row for {m.T[k].sheet}"
    known = {}
    for k, t in m.T.items():
        s = {c.hdr for c in t.cols}
        if t.cls != "DATA" or k == "asm":
            s |= {v for r in t.rows[:200] for v in r.values() if isinstance(v, str) and not v.startswith("=")}
        known[k] = s
    known["obc"] |= {r["id"] for r in m.T["ob"].rows}
    for k in ("pl", "cf", "bs"):
        known[k + "a"] |= known[k]
    used, rows, err = set(), [], []

    def emit(v2, table, f, spec, st):
        spec, _, note = spec.partition("~")
        if spec.startswith("!"):
            rows.append((v2, table, f, [], "RETIRED", spec[1:])); return
        tg = []
        for p in spec.split(" + "):
            k, x = p.split(":", 1)
            if k not in known or x not in known[k]:
                err.append((v2, table, f, p))
            tg.append((k, x))
        rows.append((v2, table, f, tg, st, note))

    for e in mapping.M:
        ov = {}
        for (s, t), dd in O.items():
            if e["v2"].startswith(s) and e["table"].startswith(t) and not (s == "20" and t == "Table G" and e["table"].startswith("Table G0")):
                ov.update(dd); used.add((s, t))
        key, st = by.get(e["v3"]), e["status"]
        for (s, t), (k2, st2) in TABLE.items():
            if e["v2"].startswith(s) and e["table"].startswith(t):
                key, st = k2, st2
        if e["table"].startswith("Stage 1"):
            st = "REPLACED"
        for f in e["fields"]:
            if f in FRAGMENTS:
                continue
            src, _, dst = f.replace(">4 overflow", "\x01").partition(">")
            src = src.replace("\x01", ">4 overflow")
            if src in ov:
                spec = ov.pop(src)
                if spec != "-":
                    emit(e["v2"], e["table"], src, spec, st)
                continue
            dst = dst or src
            if dst.startswith("!"):
                err.append(("unaudited retirement", e["v2"], src)); continue
            k = key
            if dst.startswith("@"):
                sh, dst = dst[1:].split(":", 1)
                k = by.get(sh, sh)
            if k == "asm" and dst.startswith("ASM-"):
                dst = dst.split()[0]
            dst = RENAME.get(dst, dst)
            emit(e["v2"], e["table"], src, f"{k}:{dst}" + (f"~{MON}" if dst == "Month Index" and "Index" not in src else ""), st)
        for src, spec in ov.items():
            if spec == "-":
                err.append(("drop missed", e["v2"], src))
            else:
                emit(e["v2"], e["table"], src, spec, st)
    for v2, t, k, st, text in EXTRA:
        for line in text.strip().splitlines():
            f, spec = line.split("=>")
            emit(v2, t, f, spec, st)
    err += [("unused", k) for k in O if k not in used]
    return rows, err
