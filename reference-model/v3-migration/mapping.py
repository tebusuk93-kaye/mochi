"""V2 (Stage 5B v1.5.3/v1.5.4) -> V3 migration mapping register.

Authored before the V3 engine was implemented. Each entry covers one V2 logical table.
Fields: "V2 field" (same name in V3), "V2 field>V3 field" (renamed), "V2 field>@Sheet:V3 field" (moved),
"V2 field>!reason" (retired).
"""

M = []


def m(v2, table, v3, gran, key, up, down, status, fields, note=""):
    M.append(dict(v2=v2, table=table, v3=v3, gran=gran, key=key, up=up, down=down, status=status,
                  fields=[f.strip() for f in fields.split(";") if f.strip()], note=note))


# ------------------------------------------------------------------ CONTROL
m("00_Guide", "Guide text", "Start Here", "One workflow step", "Step", "-", "-", "SPLIT",
  "How to use>Instruction;Colour legend>@User Guide:Guidance;Workbook Version>@User Guide:Guidance;"
  "Layers and policies>@User Guide:Guidance;Navigation>@Navigation:Worksheet;Capacities>@Navigation:Capacity")
m("01_Assumptions", "Assumptions", "Assumptions", "One assumption", "Assumption ID", "-", "Resolved Assumptions", "MIGRATED",
  "Assumption ID;Category;Name;Value;Data Type;Unit;Scenario ID>!Base values only; overrides live on Assumption Overrides;"
  "Status;Notes;ASM-001 Reporting Currency;ASM-002 Active Scenario;ASM-003 Data Classification;"
  "ASM-004 Inventory Costing Method;ASM-005 Default Employer Burden;ASM-006 Default Production Yield;"
  "ASM-007..010, ASM-012 Capacity inputs>@Coverage Check:CALC Capacity;"
  "ASM-011 Standard Cost As-Of Date;ASM-TAX-SALES>@Tax Treatment Master:Tax Rate;ASM-TAX-INCOME;ASM-TAX-REMIT;"
  "ASM-TAX-PURCH>@Tax Treatment Master:Tax Rate;ASM-TAX-PURCH-REC>@Tax Treatment Master:Recoverable Share;"
  "ASM-TAX-INCOME-PAY-LAG;ASM-TAX-BASIS;ASM-MIN-CASH;ASM-FORECAST-START;ASM-HORIZON;ASM-FYE;"
  "ASM-BUILD-MODE>@Model Readiness:Build Mode;ASM-BURDEN-CONFIRM>Status;ASM-YIELD-CONFIRM>Status",
  "Global tax rates duplicated the Tax Treatment table; each rate now lives once. Y/N confirmation flags are replaced by the Status of each assumption.")
m("01_Assumptions", "Validity flags (D33:D36)", "Resolved Assumptions", "One assumption", "Assumption ID", "Assumptions;Assumption Overrides", "All CALC;Model Checks", "MIGRATED",
  "Horizon Months Valid>Validation;Forecast Start Format Valid>Validation;Calendar Driven>!Structural; calendar is formula-driven;Completeness>Validation")
m("01_Assumptions", "Calendar G39:H75 and CalMirror BR39 on every sheet", "Forecast Calendar", "One forecast month", "Month Index", "Resolved Assumptions", "All monthly CALC", "CONSOLIDATED",
  "Cal Index>Month Index;Month Key>Forecast Month;In Horizon;CalMirror copies>!Removed; sheets read Forecast Calendar directly")
m("(new in v6)", "Category lists", "Category Master", "One allowed value", "Category + Allowed Value", "-", "Dropdowns;Resolved Assumptions", "NEW (v6)", "Category;Allowed Value;Description")
m("(new in v6)", "Unit conversions", "Unit Conversion Master", "One unit", "Unit", "-", "Ingredients Master;Recipe Line Calc", "NEW (v6)", "Unit;Dimension;Base Unit;Factor to Base Unit")
m("(new)", "Scenario overrides of global assumptions", "Assumption Overrides", "One assumption x scenario", "Assumption ID + Scenario ID", "Assumptions", "Resolved Assumptions", "NEW", "Assumption ID;Scenario ID;Override Value")

# ------------------------------------------------------------------ DATA
m("02_Materials", "Materials Entity", "Ingredients Master", "One material", "Material ID", "Supplier Master;Unit Conversion Master;Tax Treatment Master", "Material Unit Cost;Inventory Calc", "MIGRATED",
  "Material ID;Material Name;Category;Type>Material Type;Default Supplier ID;Purchase Unit;Base Unit;Usable Yield %>Usable Yield;Active Status>Status;Data Status;Notes")
m("02_Materials", "Supplier Price Records", "Supplier Price Master", "One price record", "Price Record ID", "Ingredients Master;Supplier Master", "Price Applicability Calc", "MIGRATED",
  "Price Record ID;Material ID;Supplier ID;Purchase Quantity in Base Units>Purchase Qty;Purchase Price CAD>Purchase Price;Scenario ID;Effective From;Effective To;Active Status>Status;Data Status;Notes;"
  "FromYM>@Price Applicability Calc:From Index;ToYM>@Price Applicability Calc:To Index;UnitPrice>@Price Applicability Calc:Price per Base Unit;Applicable>@Price Applicability Calc:Selection Code")
m("02_Materials", "Purchase Price Month Expansion", "Purchase Calc", "One purchase", "Purchase Plan ID", "Price Applicability Calc", "Inventory Calc", "REPLACED",
  "Expansion Key>Price Key;Unit Price>List Price per Base Unit;Source Price Row>Price Record No;Validation")
m("03_Recipes", "Recipe Headers", "Recipe Version Register", "One recipe version", "Recipe Version ID", "Recipe Master", "Recipe Version Calc", "SPLIT",
  "Recipe ID;Recipe Name>@Recipe Master:Recipe Name;Type>@Recipe Master:Recipe Type;Output ID>@Recipe Master:Output ID;Output Unit>@Recipe Master:Output Unit;"
  "Standard Batch Output Qty>Batch Output Qty;Recipe Version;Effective From;Effective To;Scenario ID;Active Status>Status;Data Status;Notes")
m("03_Recipes", "Recipe Lines", "Recipe Composition", "One recipe line", "Recipe Line ID", "Recipe Version Register;Ingredients Master;Recipe Master", "Recipe Line Calc", "MIGRATED",
  "Recipe Line ID;Parent Recipe ID>Recipe Version ID;Recipe Version>Recipe Version ID;Input Type;Input ID;Input Name (assist)>Input Name;Consumption Qty per Batch;Consumption Unit;"
  "Unit Conversion Factor>Conversion Override;Active Status>Status;Notes")
m("04_Products", "Physical Products", "Physical Product Master", "One physical product", "Physical Product ID", "Recipe Master;Cost Pool Master", "Standard UPC;Product Quantity Calc", "MIGRATED",
  "Physical Product ID;Name>Product Name;Category;Recipe ID;Physical Unit;Production Method;Inventory Policy;Production Yield Override;Active Status>Status;Data Status;Notes")
m("04_Products", "Selling SKU Master", "Selling SKU Master", "One selling SKU", "Selling SKU ID", "Tax Treatment Master", "Standard SKU Cost;Revenue Calc", "MIGRATED",
  "SKU ID>Selling SKU ID;Name>SKU Name;Type>@Standard SKU Cost:SKU Type;Default Selling Unit>Selling Unit;Default Tax Treatment ID;Active Status>Status;Data Status;Notes")
m("04_Products", "Channel Price Table", "Channel Price Master", "One channel price record", "Channel Price ID", "Selling SKU Master;Sales Channel Master", "Channel Price Calc", "MIGRATED",
  "Channel Price ID;SKU ID>Selling SKU ID;Channel ID;Default Price;Price Basis;Tax Treatment ID;Scenario ID;Effective From;Effective To;Active Status>Status;Notes;"
  "LookupKey>@Channel Price Calc:Price Key;Applicable>@Channel Price Calc:Selection Code;FromYM>@Channel Price Calc:From Index;ToYM>@Channel Price Calc:To Index;Tax Rate>@Revenue Calc:Tax Rate")
m("04_Products", "SKU Composition", "SKU Composition", "One SKU contents line", "Composition ID", "Selling SKU Master;Physical Product Master", "SKU Composition Calc", "MIGRATED",
  "Composition ID;Parent Selling SKU ID>Selling SKU ID;Physical Product ID;Physical Qty per Selling SKU>Qty per SKU;Active Status>Status;ParentSKU|Seq>@SKU Composition Calc:Slot Key;ParentSKU Count>@Standard SKU Cost:Component Count")
m("04_Products", "Packaging Composition", "Packaging Composition", "One packaging line", "Packaging Composition ID", "Ingredients Master;Physical Product Master;Selling SKU Master", "Packaging Line Calc", "MIGRATED",
  "Packaging Composition ID;Applies To Entity Type>Target Type;Applies To ID>Target ID;Packaging Material ID;Qty per Applicable Unit>Qty per Driver Unit;Application Stage>@Packaging Line Calc:Stage;Consumption Driver;Status;Notes")
m("05_Labour", "Labour Roles", "Labour Master", "One labour role", "Labour Role ID", "-", "Payroll Calc", "MIGRATED",
  "Labour Role ID;Role Name;Department;Labour Cost Classification>Classification;Active Status>Status;Data Status;Notes")
m("05_Labour", "Wage History", "Wage History", "One wage record", "Wage Record ID", "Labour Master", "Wage Applicability Calc", "MIGRATED",
  "Wage Record ID;Labour Role ID;Hourly Wage;Employer Burden Override;Scenario ID;Effective From;Effective To;Active Status>Status;Notes;FromYM>@Wage Applicability Calc:From Index;ToYM>@Wage Applicability Calc:To Index")
m("05_Labour", "Standard Activities", "Standard Labour Activities", "One standard task", "Standard Activity ID", "Labour Master", "Standard Labour Calc", "MIGRATED",
  "Standard Activity ID;Name>Activity Name;Labour Role ID;Activity Driver;Standard Person-hours per Driver Unit>Hours per Driver Unit;Driver Unit;Standard Cost Classification>@Labour Master:Classification;Active Status>Status")
m("05_Labour", "Recipe Activity Mapping", "Recipe Labour Mapping", "One recipe x task", "Map ID", "Recipe Master;Standard Labour Activities", "Standard Labour Calc", "MIGRATED",
  "Map ID;Recipe ID;Standard Activity ID;Required Driver Qty per Recipe Batch>Driver Qty per Batch;Active Status>Status")
m("06_Operating Costs", "Operating Cost Master", "Operating Cost Master", "One operating cost", "Operating Cost ID", "Cost Pool Master;Payment Terms Master", "Operating Cost Calc", "MIGRATED",
  "Operating Cost ID;Cost Name;Department;Accounting Classification>Classification;Fixed/Variable/Mixed>Behaviour;Cost Driver;Driver Unit;Rate or Fixed Amount>Amount;Applicable Cost Pool>Cost Pool ID;"
  "Normal Capacity>@Cost Pool Master:Normal Capacity;Active Status>Status;Data Status;Notes")
m("06_Operating Costs", "Product Cost Pool Map", "Physical Product Master", "One physical product", "Physical Product ID", "Cost Pool Master", "Standard UPC", "CONSOLIDATED",
  "Map ID>!One-to-one attribute; map IDs recorded in the ID dictionary;Physical Product ID;Cost Pool ID;Active Status>!Replaced by the required Cost Pool ID on the product",
  "Each product belongs to exactly one cost pool, so the pool is an attribute of the product.")
m("06_Operating Costs", "Cost Pool Register", "Cost Pool Master", "One cost pool", "Cost Pool ID", "-", "Overhead Calc", "MIGRATED", "Cost Pool ID;Cost Pool Name;Active Status>Status;Notes")
m("07_Trading Terms", "Channels / Customers / Tax (mixed records)", "Sales Channel Master", "One channel", "Channel ID", "Payment Terms Master", "Revenue Calc", "SPLIT",
  "Record Type>!Each record type has its own sheet;ID>Channel ID;Name>Channel Name;Customer ID>@Customer Master:Customer ID;Customer Name>@Customer Master:Customer Name;Notes;Active Status>Status")
m("07_Trading Terms", "Channel Settlement Terms", "Payment Terms Master", "One payment term", "Payment Terms ID", "-", "Revenue Calc;Purchase Calc", "CONSOLIDATED",
  "Channel ID>@Sales Channel Master:Payment Terms ID;Settlement Lag Months;Payment Method>Settlement Type;Active Status>Status;Notes")
m("07_Trading Terms", "Supplier Payment Terms", "Supplier Master", "One supplier", "Supplier ID", "Payment Terms Master", "Purchase Calc", "MIGRATED",
  "Supplier ID;Payment Lag Months>@Payment Terms Master:Settlement Lag Months;Payment Method>@Payment Terms Master:Settlement Type;Active Status>Status;Notes")
m("07_Trading Terms", "Tax Treatments", "Tax Treatment Master", "One tax treatment", "Tax Treatment ID", "-", "Revenue Calc;Purchase Calc", "MIGRATED", "Tax Treatment ID;Name>Treatment Name;Rate>Tax Rate;Active Status>Status;Notes")
m("07_Trading Terms", "Forecast Month Index Helper", "Forecast Calendar", "One forecast month", "Month Index", "Resolved Assumptions", "Revenue Calc", "CONSOLIDATED", "Month>Forecast Month;Month Index;Month Start Date>Forecast Month")
m("07_Trading Terms", "Opening AR/AP policy note", "Opening Balances", "One opening account", "Account ID", "-", "Working Capital Calc", "MIGRATED", "Opening AR/AP policy>Settlement Month Index")
m("08_Activities", "Activity Master", "Activity Master", "One activity", "Activity ID", "-", "Revenue Calc;Activity Profitability", "MIGRATED", "Activity ID;Name>Activity Name;Type>Activity Type;Active Status>Status;Notes")
m("08_Activities", "Supply Pools", "Supply Pool Master", "One supply pool", "Supply Pool ID", "Activity Master", "Product Quantity Calc", "MIGRATED",
  "Supply Pool ID;Name>Pool Name;Supply Date or Forecast Period>Supply Date;Period Granularity;Linked Activity ID>Activity ID;Scenario ID>!Pools are shared structural periods; plans carry the scenario;Active Status>Status;Notes")
m("(spec 7.11)", "Session Details", "Production Session Master", "One production session", "Production Session ID", "Cost Pool Master", "Labour Allocation Calc;Overhead Calc", "NEW", "Production Session ID;Session Month;Cost Pool ID;Number of Sessions;Kitchen Hours")
m("09_Sales Plan", "Sales Plan", "Sales Plan", "One sales line", "Sales Plan ID", "Supply Pool Master;Selling SKU Master;Sales Channel Master", "Revenue Calc", "MIGRATED",
  "Sales Plan ID;Forecast Month;Supply Pool ID;Activity ID;Channel ID;Customer ID;Selling SKU ID;Requested Selling Qty>Requested Qty;Approved Forecast Selling Qty>Approved Qty;Unit Price Override;Price Basis Override;"
  "Scenario ID;Active Status>Status;Notes;Settlement Lag Months Override>Payment Terms Override ID;Tax Treatment ID Override>Tax Treatment Override ID")
m("10_Production Plan", "Production Plan", "Production Plan", "One production line", "Production Plan ID", "Supply Pool Master;Physical Product Master;Production Session Master", "Production Calc", "MIGRATED",
  "Production Plan ID;Forecast Month;Supply Pool ID;Activity ID;Physical Product ID;Planned Gross Production Qty>Planned Gross Qty;Production Yield Override;Active Status>Status;Production Session ID;Notes;Month|Pool|Product Key>@Production Calc:Operational Grain;Scenario ID")
m("11_Shift Plan", "Shift Plan", "Shift Plan", "One shift", "Shift Plan ID", "Labour Master;Production Session Master", "Payroll Calc", "MIGRATED",
  "Shift Plan ID;Forecast Month;Supply Pool ID;Labour Role ID;Employees;Paid Hours per Employee;Repetitions;Physical Product ID;Production Session ID;Wage Override;Burden Override;Classification>Classification Override;Active Status>Status;Notes;Scenario ID")
m("12_Purchase Plan", "Purchase Plan", "Purchase Plan", "One purchase", "Purchase Plan ID", "Ingredients Master;Supplier Master", "Purchase Calc", "MIGRATED",
  "Purchase Plan ID;Forecast Month;Material ID;Purchase Qty (base)>Purchase Qty;Active Status>Status;Supplier ID;Unit Cost Override>Unit Price Override;Notes;Override Flag>@Purchase Calc:Effective Unit Price;Payment Lag Months Override>Payment Terms Override ID;Scenario ID")
m("(spec 8.27A)", "Material disposal", "Material Disposal Plan", "One disposal", "Disposal ID", "Ingredients Master", "Inventory Calc", "NEW", "Disposal ID;Forecast Month;Material ID;Disposal Qty")
m("13_OPEX Plan", "OPEX Plan", "OPEX Plan", "One expense plan line", "OPEX Plan ID", "Operating Cost Master;Activity Master", "OPEX Calc", "MIGRATED",
  "OPEX Plan ID;Scenario ID;Operating Cost ID;Forecast Month;Activity ID;Driver Qty;Rate Override;Fixed Amount Override;Plan Type;Active Status>Status;Notes")
m("14_CAPEX Plan", "CAPEX Plan", "CAPEX Plan", "One asset", "Asset ID", "Cost Pool Master", "Asset Calc", "MIGRATED",
  "Asset ID;Name>Asset Name;Category;Purchase Date>Purchase Month;In-service Month;Acquisition Cost;Residual Value;Useful Life Months;Depreciation Method>!Only straight-line monthly is supported (D-policy);"
  "Manufacturing Usage %>Manufacturing Usage;Non-manufacturing Usage %>@Asset Calc:Non-manufacturing Usage;Cost Pool ID;Scenario ID;Active Status>Status;Opening Gross>Asset Origin;Opening Accum Dep>Opening Accumulated Depreciation;Notes")
m("15_Operational Keys", "Operational Key Register", "Operational Keys", "One scenario x month x pool x product", "Operational Key ID", "Supply Pool Master;Physical Product Master", "Product Quantity Calc", "MIGRATED",
  "Operational Key ID;Scenario ID;Forecast Month;Supply Pool ID;Physical Product ID;Composite Key>@Product Quantity Calc:Operational Grain;Active Status>Status;Notes;Composite Dup Count>@Product Quantity Calc:Grain Count")
m("15F_Financing Plan", "Loan Terms", "Loan Terms", "One loan", "Loan ID", "-", "Loan Calc", "MIGRATED",
  "Loan ID;Lender;Principal Amount;Drawdown Month;Annual Interest Rate;Loan Term Months;Repayment Method;Principal Grace Months;Interest Timing>!Interest accrues and is paid in the month of accrual;Financing Fees;Financing Fee Treatment;Scenario ID;Active Status>Status;Opening Principal>Loan Origin;Notes")
m("15F_Financing Plan", "Custom Loan Schedule", "Loan Schedule", "One scheduled repayment", "Schedule ID", "Loan Terms", "Debt Calc", "MIGRATED",
  "Loan ID;Scheduled Month;Scheduled Principal;Scheduled Interest>!Interest is always computed from the contractual rate;Notes")
m("15F_Financing Plan", "Owner Financing", "Owner Financing", "One owner transaction", "Owner Financing ID", "-", "Financing Calc", "MIGRATED",
  "Owner Financing ID;Transaction Month;Type;Amount;Scenario ID;Active Status>Status;Notes")
m("16_Opening Balances", "Opening material inventory", "Opening Inventory", "One material", "Material ID", "Ingredients Master", "Inventory Calc", "MIGRATED",
  "Material ID;Opening Qty (base)>Opening Qty;Opening Value CAD>Opening Value;As-Of Month>!Always the opening of forecast month 1;Scenario ID>!Opening actuals are shared by all scenarios;Notes")
m("16_Opening Balances", "Opening Accounts", "Opening Balances", "One opening account", "Account ID", "-", "Opening Balance Calc", "MIGRATED",
  "Account ID;Account Category;Opening Amount;Scenario ID>!Opening actuals are shared by all scenarios;Status>!Every listed account is required;Notes;Materials Opening Value>@Opening Balance Calc:Resolved Amount")

# ------------------------------------------------------------------ CALC
m("17_Quantity Calc", "Table A Demand Expansion", "Sales Quantity Expansion", "One sales line x composition slot", "Sales Plan ID + Slot", "Revenue Calc;SKU Composition Calc", "Product Quantity Calc;Sales COGS Calc", "MIGRATED",
  "Expansion ID>Row No;Sales Plan ID;Forecast Month>Month Index;Supply Pool ID;SKU ID>Selling SKU ID;Sales Active>!Blank rows are inactive;Approved Selling Qty>Approved Qty;Requested Selling Qty>Requested Qty;Slot;Lookup Key>Slot Key;"
  "Composition ID>Composition Row;Physical Product ID;Physical Qty per SKU>Qty per SKU;Comp Active>!Only active lines receive slots;Approved Physical Qty;Requested Physical Qty;Validation;Demand Op Key>Operational Grain;Register Hit>Operational Key Row")
m("17_Quantity Calc", "Table B Operational Reconciliation", "Product Quantity Calc", "One operational key", "Operational Key ID", "Operational Keys;Production Calc;Sales Quantity Expansion", "Forecast UPC;Product COGS Calc", "MIGRATED",
  "Operational Key ID;Scenario ID;Forecast Month>Month Index;Supply Pool ID;Physical Product ID;Recipe ID;Key Active>!Blank rows are inactive;Composite Key>Operational Grain;Planned Gross>Gross Qty;Effective Yield;Planned Sellable>Sellable Qty;"
  "Production Defects>Normal Defects;Approved Physical Demand>Approved Demand;Requested Physical Demand>Requested Demand;Unsold / Disposal Qty>Disposal Qty;Feasibility>Shortage Qty;Validation;In Register>!Implicit;Scenario In Scope>!Implicit")
m("17_Quantity Calc", "Table C Demand Key Coverage and snapshot", "Coverage Check", "One coverage relationship", "Coverage ID", "Sales Quantity Expansion;Production Calc", "Model Checks", "MIGRATED",
  "Demand keys missing from operational register>Mismatched Records;Composition slots >4 overflow>@Standard SKU Cost:Validation;Duplicate operational composite keys>@Product Quantity Calc:Validation;Any recon Validation INVALID>@Model Checks:Failures;Any feasibility FAIL>@Model Checks:Failures")
m("18_Revenue Calc", "Revenue lines", "Revenue Calc", "One sales line", "Sales Plan ID", "Sales Plan;Channel Price Calc;Tax Treatment Master;Payment Terms Master", "Monthly COGS;Working Capital Calc;Tax Calc", "MIGRATED",
  "Sales Plan ID;Forecast Month>Month Index;Channel ID;SKU ID>Selling SKU ID;Scenario ID;Active Status>!Blank rows are inactive;Approved Qty;Price Lookup Key>Price Key;Applicable Price Count>Price Record No;Default Price;Price Basis;Tax Rate;"
  "Entered Unit Price;Net Unit Price;Line Revenue>Draft Revenue;Validation;Output Tax;Gross Invoice;Tax Treatment ID Used>Tax Treatment ID;Comparison Line Revenue>!Simultaneous comparison deferred (D-109-REV);Comparison Validation>!Simultaneous comparison deferred")
m("18_Revenue Calc", "Revenue Totals", "Monthly COGS", "One forecast month", "Month Index", "Revenue Calc", "P&L Monthly", "MIGRATED",
  "Draft Revenue;Validated Forecast Revenue>Validated Revenue;Plan Ready>@Monthly Readiness:Operations Ready;Any INVALID active sales lines>@Monthly Readiness:Operations Failures")
m("19A_Material Unit Cost", "Table A Price Applicability", "Price Applicability Calc", "One price record", "Price Record ID", "Supplier Price Master", "Material Unit Cost;Purchase Calc", "MIGRATED",
  "Price Record ID;Material ID;Supplier ID;Purchase Qty;Purchase Price CAD>Purchase Price;Scenario ID;Effective From>From Index;Effective To>To Index;Active Status>!Blank rows are inactive;As-Of Date>@Material Unit Cost:As-Of Index;Active Scenario>@Scenario Resolution:Selected Scenario;"
  "Default Supplier ID>@Material Unit Cost:Default Supplier ID;DateOK>From Index;ScenarioOK>Selection Code;ActiveOK>Selection Code;SupplierOK>Price Key;Applicable>Selection Code")
m("19A_Material Unit Cost", "Table B Material Unit Cost", "Material Unit Cost", "One material", "Material ID", "Ingredients Master;Price Applicability Calc", "Recipe Line Calc;Packaging Line Calc", "MIGRATED",
  "Material ID;Material Name;Base Unit;ApplicableCount>Price Record No;Selected Price CAD>Purchase Price;Selected Purchase Qty>Purchase Qty;Usable Yield;Usable Quantity>Usable Qty;Cost per Purchase-eq Base Unit>Cost per Base Unit;Standard Cost per Usable Unit>Cost per Usable Unit;Validation Status>Validation")
m("19B_Component Cost", "Table A Component Lines", "Recipe Line Calc", "One recipe line", "Recipe Line ID", "Recipe Composition;Material Unit Cost", "Component Cost Calc", "CONSOLIDATED",
  "Recipe Line ID;Component Recipe ID>Recipe Version ID;Input Type;Input ID;Consumption Qty>Consumption Qty per Batch;Consumption Unit;Conversion Factor;Material Base Unit>Input Base Unit;UnitCompatible>Conversion Factor;Normalized Qty;Applicable Material Cost>Unit Cost;Extended Material Cost>Extended Cost;Validation")
m("19B_Component Cost", "Table B Component Summary", "Component Cost Calc", "One recipe version", "Recipe Version ID", "Recipe Line Calc;Standard Labour Calc", "Recipe Line Calc", "MIGRATED",
  "Component Recipe ID>Recipe Version ID;Component Name>Recipe Name;Validated Component Batch Cost>Batch Material Cost;Component Batch Output>Batch Output Qty;Output Unit;Component Output Unit Cost>Material Cost per Unit;Validation")
m("19_DM Calc", "Table A Finished Recipe Lines", "Recipe Line Calc", "One recipe line", "Recipe Line ID", "Recipe Composition;Component Cost Calc", "Recipe Unit Cost", "CONSOLIDATED",
  "Recipe Line ID;Parent Recipe ID>Recipe Version ID;Input Type;Input ID;Consumption Qty>Consumption Qty per Batch;Consumption Unit;Conversion Factor;Base / Output Unit>Input Base Unit;UnitCompatible>Conversion Factor;Applicable Unit/Batch Cost>Unit Cost;Extended Cost;Validation")
m("19_DM Calc", "Table B Finished Recipe Summary", "Recipe Unit Cost", "One recipe version", "Recipe Version ID", "Recipe Line Calc;Standard Labour Calc", "Standard UPC", "MIGRATED",
  "Recipe ID>Recipe Version ID;Physical Product ID>Recipe ID;Batch Cost>Batch Material Cost;Batch Output>Batch Output Qty;Standard DM per Gross Physical Unit>Material Cost per Unit;Validation")
m("20_DL Calc", "Table A Wage Applicability", "Wage Applicability Calc", "One wage record", "Wage Record ID", "Wage History", "Standard Labour Calc;Payroll Calc", "MIGRATED",
  "Wage Record ID;Labour Role ID;Hourly Wage;Burden Override>Employer Burden Override;Scenario ID;Effective From>From Index;Effective To>To Index;Active Status>!Blank rows are inactive;As-Of Date>@Standard Labour Calc:As-Of Index;Active Scenario>@Scenario Resolution:Selected Scenario;DateOK>From Index;ScenarioOK>Selection Code;ActiveOK>Selection Code;Applicable>Selection Code")
m("20_DL Calc", "Table B Standard Labour Activity Rows", "Standard Labour Calc", "One recipe x task", "Map ID", "Recipe Labour Mapping;Wage Applicability Calc", "Component Cost Calc;Recipe Unit Cost", "MIGRATED",
  "Map ID;Recipe ID;Standard Activity ID;Labour Role ID;Driver Qty>Driver Qty per Batch;Std Hours per Driver>Hours per Driver Unit;Standard Labour Hours;ApplicableWageCount>Wage Record No;Hourly Wage;Burden Override>@Wage Applicability Calc:Effective Burden;Effective Burden;Loaded Hourly Cost;Standard Activity Cost;Validation")
m("20_DL Calc", "Table C Component Labour Summary", "Component Cost Calc", "One recipe version", "Recipe Version ID", "Standard Labour Calc", "Recipe Line Calc", "CONSOLIDATED",
  "Component Recipe ID>Recipe Version ID;Batch Labour>Batch Labour Cost;Batch Output>Batch Output Qty;Unit Labour>Labour Cost per Unit;Validation")
m("20_DL Calc", "Table D Component Labour into Finished", "Recipe Line Calc", "One recipe line", "Recipe Line ID", "Component Cost Calc", "Recipe Unit Cost", "CONSOLIDATED",
  "Recipe Line ID;Parent Recipe ID>Recipe Version ID;Input Type;Input ID;Consumption Qty>Consumption Qty per Batch;Consumption Unit;Extended Comp Labour>Extended Component Labour;Validation")
m("20_DL Calc", "Table E Finished DL Roll-up", "Recipe Unit Cost", "One recipe version", "Recipe Version ID", "Standard Labour Calc;Recipe Line Calc", "Standard UPC", "CONSOLIDATED",
  "Recipe ID>Recipe Version ID;Own Batch Labour;Comp Labour Batch>Component Batch Labour;Batch Output>Batch Output Qty;Total DL per Gross>Labour Cost per Unit;Validation")
m("20_DL Calc", "Table F Planned Payroll", "Payroll Calc", "One shift", "Shift Plan ID", "Shift Plan;Wage Applicability Calc;Production Calc", "Labour Allocation Calc;Monthly COGS;Monthly OPEX", "MIGRATED",
  "Shift Plan ID;Forecast Month>Month Index;Labour Role ID;Physical Product ID;Production Session ID;Classification;Shift Active>!Blank rows are inactive;Employees;Paid Hours>Paid Hours per Employee;Repetitions;Paid Person-Hours;"
  "ApplicableWageCount>Wage Record No;Hourly Wage;Burden Override;Effective Burden;Loaded Hourly>Loaded Hourly Cost;Loaded Payroll;Alloc Driver Gross>Allocation Driver;Allocated Payroll;Unallocated Payroll;Validation;SessionOnly Flag>Allocation Key;Session Participant Gross>Allocation Driver;Mfg Class Flag>Manufacturing Payroll")
m("20_DL Calc", "Table G0 Session participation", "Labour Allocation Calc", "One production line", "Production Plan ID", "Production Calc;Payroll Calc", "Forecast UPC", "MIGRATED",
  "Production Plan ID;Forecast Month>Month Index;Supply Pool ID;Physical Product ID;Production Session ID;PP Gross>Gross Qty;PP Active>!Blank rows are inactive;Operational Key ID>Operational Grain;Session Participant Gross>Session Driver;Product-Session Gross>Product Driver;"
  "DL from Product Shifts (sessioned)>Product Payroll Allocated;DL from Session Shifts>Session Payroll Allocated;Allocated Sessioned DL>Allocated Payroll;Validation")
m("20_DL Calc", "Table G Forecast DL by Operational Key", "Forecast UPC", "One operational key", "Operational Key ID", "Labour Allocation Calc", "Product COGS Calc", "CONSOLIDATED",
  "Operational Key ID;OpKey Gross>Gross Qty;Product-Month Gross>@Labour Allocation Calc:Product Driver;DL from Unsessioned Product Shifts>@Labour Allocation Calc:Product Payroll Allocated;Allocated Forecast DL>Direct Labour;Validation")
m("20_DL Calc", "Payroll totals and Selling/Admin by month", "Monthly OPEX", "One forecast month", "Month Index", "Payroll Calc", "Pre-Tax Profit Calc", "MIGRATED",
  "Total Active Planned Payroll>@Monthly COGS:Manufacturing Payroll;Payroll identity check>@Monthly COGS:Payroll Difference;Unallocated payroll total>@Monthly COGS:Unallocated Payroll;Selling/Admin Payroll by Month>Selling Payroll")
m("21_OH Calc", "Table A Operating Cost Rates", "Operating Cost Calc", "One operating cost", "Operating Cost ID", "Operating Cost Master", "Standard Overhead Rates;Overhead Calc;Recurring OPEX Calc", "MIGRATED",
  "Operating Cost ID;Cost Name;Classification;Fixed/Variable>Behaviour;Rate or Fixed Amount>Amount;Cost Pool ID;Normal Capacity;Active Status>!Blank rows are inactive;Standard Allocation Rate;Validation")
m("21_OH Calc", "Table B Standard Pool Rates", "Standard Overhead Rates", "One cost pool", "Cost Pool ID", "Operating Cost Calc", "Standard UPC", "MIGRATED",
  "Cost Pool ID;Pool Active Status>!Blank rows are inactive;Std VOH Rate;Std FOH Rate;Validation")
m("21_OH Calc", "Table C Forecast OH by month x pool", "Overhead Calc", "One cost pool x month", "Cost Pool ID + Month Index", "Operating Cost Calc;Production Calc;Depreciation Calc", "Forecast UPC;Monthly COGS", "MIGRATED",
  "Cost Pool ID;Forecast Month>Month Index;Scenario ID>@Scenario Resolution:Selected Scenario;Pool Active>!Blank rows are inactive;VOH Rate;FOH Amount>Fixed Overhead Incurred;Normal Capacity;Gross Driver>Actual Driver;VOH Incurred;FOH Rate>Absorption Rate;FOH Allocated>Fixed Overhead Allocated;FOH Unallocated>Fixed Overhead Unallocated;Mfg Depreciation>Manufacturing Depreciation;Validation")
m("21_OH Calc", "Table D Operational Key OH Allocation", "Forecast UPC", "One operational key", "Operational Key ID", "Overhead Calc", "Product COGS Calc", "CONSOLIDATED",
  "Operational Key ID;Cost Pool ID;Gross Qty;Driver Flag>Overhead Driver;VOH Allocated>Variable Overhead;FOH Allocated>Fixed Overhead")
m("22_UPC Calc", "Table A Packaging Composition Calc", "Packaging Line Calc", "One packaging line", "Packaging Composition ID", "Packaging Composition;Material Unit Cost", "Standard UPC;Packaging Requirements", "MIGRATED",
  "Packaging Composition ID;Applies To Entity Type>Target Type;Applies To ID>Target ID;Packaging Material ID;Qty>Qty per Driver Unit;Application Stage>Stage;Consumption Driver;Active Status>!Blank rows are inactive;Material Unit Cost;Material Validation>Validation;Extended Pack Cost>Standard Cost per Driver Unit;Validation")
m("22_UPC Calc", "Table B Standard Physical Product UPC", "Standard UPC", "One physical product", "Physical Product ID", "Recipe Unit Cost;Standard Overhead Rates;Packaging Line Calc", "SKU Composition Calc", "MIGRATED",
  "Physical Product ID;Recipe ID;Standard Production Yield;Cost Pool ID;Standard DM per Gross Unit;Standard DL per Gross Unit;Standard VOH per Gross Unit;Standard FOH per Gross Unit;Std Cost per Gross Unit>Standard Cost per Gross Unit;Production Packaging per Sellable>Packaging per Sellable Unit;Standard Cost per Sellable Unit;Validation;Completeness>Validation")
m("22_UPC Calc", "Table D Standard Selling SKU Cost", "Standard SKU Cost", "One selling SKU", "Selling SKU ID", "SKU Composition Calc;Packaging Line Calc", "SKU Profitability", "MIGRATED",
  "Selling SKU ID;Sum of Component Physical Standard Costs>Component Cost;Sale-stage Packaging Cost>Sale Packaging Cost;Standard Total Selling SKU Cost>Standard SKU Cost;Default DEMO Channel Price>@Channel Profitability:Revenue;Validation")
m("22_UPC Calc", "Stage 1 Acceptance Snapshot", "DEMO Regression", "One assertion", "Assertion ID", "Component Cost Calc;Recipe Unit Cost;Standard UPC", "-", "MOVED",
  "Live fixture metrics>Actual")
m("22_UPC Calc", "Table E Forecast Manufacturing Cost", "Forecast UPC", "One operational key", "Operational Key ID", "Product Quantity Calc;Recipe Demand Calc;Labour Allocation Calc;Overhead Calc", "Product COGS Calc", "MIGRATED",
  "Operational Key ID;Physical Product ID;Recipe ID>Recipe Version ID;Forecast Month>Month Index;Supply Pool ID;Planned Gross>Gross Qty;Sellable Qty;Forecast DM>Direct Materials;Forecast DL>Direct Labour;Forecast VOH>Variable Overhead;Forecast FOH>Fixed Overhead;Production Pack>Production Packaging;Allocated Mfg Cost>Allocated Manufacturing Cost;Forecast Cost per Sellable>Cost per Sellable Unit;Validation")
m("23_COGS Calc", "Table A Sold / disposal by key", "Product COGS Calc", "One operational key", "Operational Key ID", "Forecast UPC;Product Quantity Calc", "Sales COGS Calc;Monthly COGS", "MIGRATED",
  "Operational Key ID;Physical Product ID;Forecast Month>Month Index;Approved Sold Qty>Sold Qty;Forecast Cost/Sellable>Cost per Sellable Unit;Sold Mfg Cost>Sold Manufacturing Cost;Disposal Qty;Disposal Cost;Validation;Qty Validation>Validation")
m("23_COGS Calc", "Tables B, B2, C COGS reconciliation", "Monthly COGS", "One forecast month", "Month Index", "Product COGS Calc;Inventory Calc;Payroll Calc;Overhead Calc", "Pre-Tax Profit Calc", "CONSOLIDATED",
  "Sold-product manufacturing cost>Sold Manufacturing Cost;Disposal>Disposal Cost;Unallocated fixed manufacturing OH>Unallocated Fixed Overhead;Unabsorbed manufacturing cost>Unabsorbed Manufacturing Cost;Sale-stage packaging>Sale Packaging;Total manufacturing cost incurred>Manufacturing Cost Incurred;Total COGS;"
  "Mfg identity>Reconciliation Difference;Source ingredient consume value>Direct Materials Consumed;Source incurred payroll>Manufacturing Payroll;Source incurred OH>Overhead Incurred;Bridge Sold Mfg>Bridge Sold Cost;Month Bridge Recon>Bridge Difference;Validation")
m("23_COGS Calc", "Table D Sales-Level COGS Bridge", "Sales COGS Calc", "One sales line x composition slot", "Sales Plan ID + Slot", "Sales Quantity Expansion;Product COGS Calc", "Sales Margin Calc;Monthly COGS", "MIGRATED",
  "Sales Plan ID;Scenario ID>@Scenario Resolution:Selected Scenario;Forecast Month>Month Index;Selling SKU>Selling SKU ID;Physical Product>Physical Product ID;Composition Qty>@Sales Quantity Expansion:Qty per SKU;Approved Selling Qty>@Sales Quantity Expansion:Approved Qty;Physical Units Consumed>Approved Physical Qty;"
  "Supply Pool>@Sales Quantity Expansion:Supply Pool ID;Activity ID>@Sales Margin Calc:Activity ID;Channel ID>@Sales Margin Calc:Channel ID;Operational Key>Operational Key Row;Forecast UPC>Cost per Sellable Unit;Sold-Product Mfg Cost>Sold Manufacturing Cost;Sale-Stage Pack Attributed>Sale Packaging;Direct Sales Cost>@Sales Margin Calc:Direct Cost;Validation;Comp Slot>@Sales Quantity Expansion:Slot;Truly Variable Mfg>Variable Cost;Comparison Status>!Simultaneous comparison deferred")
m("23_COGS Calc", "Bridge recon and April fixture check", "DEMO Regression", "One assertion", "Assertion ID", "Monthly COGS", "-", "SPLIT",
  "Any monthly bridge recon FAIL or INVALID>@Model Checks:Failures;COGS recon analytical readiness>@Monthly Readiness:Operations Ready;REGRESSION ONLY April financial present>!Fixture presence is tested only by the external regression suite")
m("24_OPEX Calc", "Table A OPEX Plan Transactions", "OPEX Calc", "One expense plan line", "OPEX Plan ID", "OPEX Plan;Operating Cost Calc", "Recurring OPEX Calc;Monthly OPEX", "MIGRATED",
  "OPEX Plan ID;Scenario ID;Operating Cost ID;Forecast Month>Month Index;Plan Type;Active>!Blank rows are inactive;Driver Qty;Rate Override;Fixed Amount Override;Master Rate>Master Amount;Resolved Amount;Is Override Replace>Replaces Recurring;Validation")
m("24_OPEX Calc", "Table B Monthly OPEX Summary", "Monthly OPEX", "One forecast month", "Month Index", "Recurring OPEX Calc;OPEX Calc;Payroll Calc;Revenue Calc", "Pre-Tax Profit Calc", "MIGRATED",
  "Month>Month Index;Master Recurring OPEX>Recurring OPEX;Master Replaced>@Recurring OPEX Calc:Replaced;Plan Override/Additional>Planned OPEX;Selling/Admin Payroll>Administrative Payroll;OPEX excl. Dep>OPEX excluding Depreciation;Non-Mfg Depreciation>Non-manufacturing Depreciation;Total OPEX;Validation>@Monthly Readiness:Finance Ready")
m("25_CAPEX Calc", "Asset monthly schedule", "Depreciation Calc", "One asset x month", "Asset ID + Month Index", "Asset Calc", "Overhead Calc;Monthly OPEX;Financial Position Calc", "MIGRATED",
  "Asset ID;Month>Month Index;Active?>!Blank rows are inactive;Purchase Month>@Asset Calc:Purchase Index;In-service Month>@Asset Calc:In-service Index;In Service?>Depreciation;Opening Gross>!Derived from cumulative acquisition;Acquisition;Closing Gross;Residual>@Asset Calc:Residual Value;Life Months>@Asset Calc:Useful Life Months;"
  "Mfg Usage>@Asset Calc:Manufacturing Usage;Cost Pool ID;Opening AD>!Derived cumulatively;Monthly Dep Full>@Asset Calc:Monthly Depreciation;Dep This Month>Depreciation;Closing AD>Closing Accumulated Depreciation;Closing NBV>Closing Net Book Value;Mfg Depreciation>Manufacturing Depreciation;Non-Mfg Depreciation>Non-manufacturing Depreciation;CAPEX Cash Payment;Unpaid Acquisition Liability>CAPEX Payable;Validation>@Asset Calc:Validation")
m("25_CAPEX Calc", "Monthly CAPEX Summary", "Financial Position Calc", "One forecast month", "Month Index", "Depreciation Calc", "Balance Sheet Monthly", "CONSOLIDATED",
  "Mfg Depreciation>@Monthly COGS:Manufacturing Depreciation;Non-Mfg Depreciation>@Monthly OPEX:Non-manufacturing Depreciation;Total Depreciation>Depreciation Add-back;CAPEX Cash>CAPEX Payments;Net FA Closing>Net Fixed Assets;Gross FA>Gross Fixed Assets;Accum Dep>Accumulated Depreciation")
m("26_Debt Calc", "Loan monthly schedule", "Debt Calc", "One loan x month", "Loan ID + Month Index", "Loan Calc;Loan Schedule Calc", "Financing Calc", "MIGRATED",
  "Loan ID;Month>Month Index;Opening Principal;Drawdown;Annual Rate>@Loan Calc:Annual Interest Rate;Interest Accrued>Interest;Interest Paid>Interest;Principal Repayment;Closing Principal;Fee Expense;Validation")
m("26_Debt Calc", "Monthly Debt Summary and Owner Financing", "Financing Calc", "One forecast month", "Month Index", "Debt Calc;Owner Financing Calc", "Pre-Tax Profit Calc;Financial Position Calc", "CONSOLIDATED",
  "Month>Month Index;Interest Expense>Interest;Interest Paid>Interest;Drawdown;Principal Paid>Principal Repayment;Closing Debt;Fee Expense;Owner Contributions;Owner Distributions")
m("27_WC Calc", "Table A Recipe Line Explosion", "Material Requirements", "One recipe line x month", "Recipe Line ID + Month Index", "Recipe Line Calc;Recipe Demand Calc;Inventory Calc", "Inventory Calc;Recipe Demand Calc", "MIGRATED",
  "Recipe Line ID;Parent Recipe ID>Recipe Version ID;Input Type>@Recipe Line Calc:Input Type;Input ID;Qty per Batch>Qty per Output Unit;Consumption Unit>@Recipe Line Calc:Consumption Unit;Line Active>!Blank rows are inactive;Forecast Month>Month Index;Batch Output Qty>@Recipe Line Calc:Batch Output Qty;Finished Gross Demand>Output Demand;Direct Material Qty>Material Qty;Component Demand Qty>Component Demand;Validation>@Recipe Line Calc:Validation;Issue Rate;Direct Material Value>Material Value")
m("27_WC Calc", "Table B Component Material Explosion", "Material Requirements", "One recipe line x month", "Recipe Line ID + Month Index", "Recipe Demand Calc", "Inventory Calc", "CONSOLIDATED",
  "Component Recipe Line ID>Recipe Line ID;Component Demand (piece-eq)>Output Demand;Exploded Material Qty>Material Qty;Exploded Material Value>Material Value;Finished Recipe Consumer>@Recipe Demand Calc:Component Material Value")
m("27_WC Calc", "Table C Packaging x Month", "Packaging Requirements", "One packaging line x month", "Packaging Composition ID + Month Index", "Packaging Line Calc;Product Quantity Calc;Revenue Calc", "Inventory Calc", "MIGRATED",
  "Packaging Composition ID;Applies To ID>Target ID;Packaging Material ID;Qty per Unit>Qty per Driver Unit;Application Stage>Stage;Consumption Driver>@Packaging Line Calc:Consumption Driver;Forecast Month>Month Index;Driver Qty;Pack Material Qty>Packaging Qty;Validation>@Packaging Line Calc:Validation")
m("27_WC Calc", "Table D0 Purchase Transaction Calc", "Purchase Calc", "One purchase", "Purchase Plan ID", "Purchase Plan;Price Applicability Calc", "Inventory Calc;Working Capital Calc", "MIGRATED",
  "Purchase Plan ID;Scenario/Base>Scenario ID;Forecast Month>Month Index;Material ID;Supplier ID;Purchase Quantity>Purchase Qty;Applicable Purchase Unit>Purchase Unit;Conversion Factor>Base Units per Purchase Unit;Usable Yield;Applicable Purchase Price>List Price per Base Unit;Unit Price Override;Effective Unit Price;Receipt Quantity>Usable Receipt Qty;Receipt Value;Validation;Price Applic Count>Price Record No;Active Flag>!Blank rows are inactive")
m("27_WC Calc", "Table D Inventory x Month x Material", "Inventory Calc", "One material x month", "Material ID + Month Index", "Purchase Calc;Material Requirements;Packaging Requirements", "Material Requirements;Monthly COGS;Working Capital Calc", "MIGRATED",
  "Scenario ID>@Scenario Resolution:Selected Scenario;Forecast Month>Month Index;Material ID;Opening Qty;Opening Value;Receipt Qty;WA Receipt Unit Cost>Issue Rate;Receipt Value;Recipe Consume>Recipe Consumption;Pack Consume>Packaging Consumption;Total Consume>Total Consumption;Available Qty;Available Value;Issue Rate;Consume Value>Consumption Value;Closing Qty;Closing Value;Shortage>Shortage Qty;Validation")
m("27_WC Calc", "Table E Packaging Cost by Stage", "Packaging Requirements", "One packaging line x month", "Packaging Composition ID + Month Index", "Inventory Calc", "Forecast UPC;Sales COGS Calc", "CONSOLIDATED",
  "Issue Rate;Extended Cost>Packaging Value")
m("27_WC Calc", "Table F Production Pack Rate", "Forecast UPC", "One operational key", "Operational Key ID", "Packaging Requirements", "Product COGS Calc", "CONSOLIDATED",
  "Prod Pack Rate per Sellable>Production Packaging")
m("27_WC Calc", "Inventory readiness totals", "Monthly COGS", "One forecast month", "Month Index", "Inventory Calc", "Monthly Readiness", "CONSOLIDATED",
  "Any inventory shortage>@Monthly Readiness:Operations Failures;Sale-stage pack by month>Sale Packaging;Source production pack consume value>Production Packaging Consumed")
m("27_WC Calc", "Table F Customer AR", "Revenue Calc", "One sales line", "Sales Plan ID", "Payment Terms Master", "Working Capital Calc", "CONSOLIDATED",
  "Customer ID;Gross Invoice;Settlement Lag Months;Collection Month>Collection Index;Settlement Status>Settlement Type;Validation")
m("27_WC Calc", "Table G Supplier AP", "Purchase Calc", "One purchase", "Purchase Plan ID", "Payment Terms Master", "Working Capital Calc", "CONSOLIDATED",
  "Gross Supplier Invoice>Gross Invoice;Payment Lag Months>Settlement Lag Months;Payment Month>Payment Index;Settlement Status>!Derived from Payment Index;Validation")
m("27_WC Calc", "Table H Monthly WC Summary", "Working Capital Calc", "One forecast month", "Month Index", "Revenue Calc;Purchase Calc;Inventory Calc", "Financial Position Calc", "MIGRATED",
  "Month>Month Index;Gross Invoices>Customer Invoices;Collections>Customer Collections;Closing AR>Customer AR;Purchases Accrued Gross>Supplier Invoices;Purchase Payments>Supplier Payments;Closing AP>Accounts Payable;Materials Inventory Value>Raw Material Inventory;Opening AR (roll)>Opening Customer AR;Opening AP (roll)>Opening Accounts Payable;Opening Inventory (for CF)>Opening Inventory;AR Validation>@Monthly Readiness:Finance Ready")
m("28_Tax Calc", "Tax schedule", "Tax Calc", "One forecast month", "Month Index", "Revenue Calc;Purchase Calc;Pre-Tax Profit Calc", "Financial Position Calc", "MIGRATED",
  "Month>Month Index;Net Sales>@Monthly COGS:Draft Revenue;Output Tax;Gross Invoices>@Working Capital Calc:Customer Invoices;Recoverable Purchase Tax;Nonrecoverable Purchase Tax>Non-recoverable Purchase Tax;Tax Payable (period)>Net Sales Tax;Tax Remittance>Sales Tax Remittance;Tax Payable Closing>Sales Tax Payable;Income Tax Expense;Income Tax Paid;Income Tax Payable Closing>Income Tax Payable;Total Tax Liability Closing>Total Tax Payable;Sales Tax Settle Month>Sales Tax Remittance;Income Tax Settle Month>Income Tax Paid")

# ------------------------------------------------------------------ OUTPUT
m("29_P&L", "Income statement", "P&L Monthly", "One line item; months across", "Line Item", "Pre-Tax Profit Calc;Tax Calc", "P&L Annual;Financial Ratios", "SPLIT",
  "Revenue>Total Revenue;COGS>Total COGS;Gross Profit;OPEX excl. Dep>OPEX excluding Depreciation;Non-Mfg Depreciation>Non-manufacturing Depreciation;Total OPEX;EBIT;EBITDA;Interest Expense;Financing Fee Expense;EBT;Income Tax;Net Income;Total and FY columns>@P&L Annual:Fiscal year columns")
m("30_Cash Flow", "Cash flow statement", "Cash Flow Monthly", "One line item; months across", "Line Item", "Financial Position Calc", "Cash Flow Annual", "SPLIT",
  "Opening Cash;Net Income;Add: Depreciation (mfg+non-mfg)>Depreciation Add-back;Add: Financing Fee (noncash if any)>Deferred Fee Amortization;Change in AR>Change in Customer AR;Change in AP>Change in Accounts Payable;Change in Inventory;Change in Tax Payable;CFO>Cash from Operations;CAPEX Payments;CFI>Cash from Investing;Loan Drawdowns;Principal Repayments;Owner Contributions;CFF>Cash from Financing;Net Cash Change;Closing Cash;Total and FY columns>@Cash Flow Annual:Fiscal year columns")
m("31_Balance Sheet", "Balance sheet", "Balance Sheet Monthly", "One line item; months across", "Line Item", "Financial Position Calc", "Balance Sheet Annual", "SPLIT",
  "Cash;AR>Customer AR;Inventory>Raw Material Inventory;Net Fixed Assets;Total Assets;AP>Accounts Payable;Debt>Current Debt;Tax Payable>Sales Tax Payable;Total Liabilities;Contributed Capital;Retained Earnings;Total Equity;Total Liabilities & Equity>Total Liabilities and Equity;BS Difference>Balance Difference;Total/End and FY columns>@Balance Sheet Annual:Fiscal year columns")
m("31_Balance Sheet", "Opening BS Validation", "Opening Balance Calc", "One opening account", "Account ID", "Opening Balances", "Model Checks;Financial Position Calc", "MIGRATED",
  "Opening Assets>Signed Amount;Opening L+E>Signed Amount;Opening BS Difference>@Model Checks:Failures;Opening BS Status>@Model Checks:Status")
m("32_Profitability", "Table A Company Profitability", "Company Profitability", "One forecast month", "Month Index", "Monthly COGS;Monthly OPEX;Pre-Tax Profit Calc", "Funding Analysis", "MIGRATED",
  "Month>Forecast Month;Draft Revenue;Validated Revenue;Revenue Growth %>@Financial Ratios:Revenue Growth;COGS>Total COGS;Gross Profit;Gross Margin %>Gross Margin;Direct Sales Cost>Direct Cost;Variable Cost;Variable Selling/Pack>Processing Fees;Fixed Mfg OH (period)>Fixed Manufacturing Overhead;Fixed Payroll (capacity)>Fixed Payroll;Contribution Margin;CM %>Contribution Margin Ratio;Fixed OPEX excl Dep>Fixed OPEX;EBITDA>@P&L Monthly:EBITDA;EBIT / Operating Profit>EBIT;Net Income>@P&L Monthly:Net Income;Complete Fixed Base>Fixed Cost Base;Break-even Revenue;Disposal Cost;Sale Pack only>Sale Packaging;Validation>Status")
m("32_Profitability", "Table B Channel Profitability", "Channel Profitability", "One channel", "Channel ID", "Sales Margin Calc", "Model Checks", "MIGRATED",
  "Channel ID;Sales Qty;Revenue;Sold Mfg>Sold Manufacturing Cost;Sale-stage Pack>Sale Packaging;Direct Channel Sales Cost>Direct Cost;Direct Sales Margin>Gross Profit;Contribution Margin;Allocated Shared Fixed>Allocated Shared Fixed Cost;Fully Allocated Profit;Unallocated Mfg>!Shown in Company Profitability;Validation>Status")
m("32_Profitability", "Table C Activity Profitability", "Activity Profitability", "One activity", "Activity ID", "Sales Margin Calc;OPEX Calc", "Model Checks", "MIGRATED",
  "Activity ID;Revenue;Sold Mfg>Sold Manufacturing Cost;Sale Pack>Sale Packaging;Direct Sales Cost>Direct Cost;Contribution Margin;Direct Activity Fixed>Direct Fixed Cost;Activity Contribution after Direct Fixed>Contribution after Direct Fixed;Allocated Shared Fixed>Allocated Shared Fixed Cost;Fully Allocated Activity Profit>Fully Allocated Profit;Validation>Status")
m("32_Profitability", "Table D SKU Profitability", "SKU Profitability", "One selling SKU", "Selling SKU ID", "Sales Margin Calc;Standard SKU Cost", "Model Checks", "MIGRATED",
  "SKU ID>Selling SKU ID;Qty Sold>Sales Qty;Forecast Revenue>Revenue;Sold Mfg>Sold Manufacturing Cost;Sale Pack>Sale Packaging;Direct Sales Cost>Direct Cost;Direct Sales Margin>Gross Profit;Standard UPC>Standard SKU Cost;Validation>Status")
m("33_Financial Ratios", "Ratio list", "Financial Ratios", "One ratio; months across", "Ratio", "P&L Monthly;Balance Sheet Monthly;Cash Flow Monthly", "-", "MIGRATED",
  "Gross Margin %>Gross Margin;EBITDA Margin %>EBITDA Margin;EBIT Margin %>EBIT Margin;Net Margin %>Net Margin;Current Ratio;Quick Ratio;Cash Ratio;Working Capital;Debt / Equity;Debt / Assets;Interest Coverage;DSCR;Debt Maturity Completeness>!Current portion now uses the full contractual schedule;Numerator/Denominator/Definition>Definition")
m("34_Funding Analysis", "Funding schedule", "Funding Analysis", "One forecast month", "Month Index", "Financial Position Calc;Financing Calc", "Model Readiness", "MIGRATED",
  "Month>Forecast Month;Opening Cash;CFO>Cash from Operations;CFI>Cash from Investing;CFF>Cash from Financing;Closing Cash;Min Cash to Date>Lowest Cash to Date;Burn (if CFO<0)>Cash Burn;Runway Months;Working Capital;Funding Shortfall>Funding Gap;Required Additional Funding>Peak Funding Gap to Date;Total Debt;Current Debt;Noncurrent Debt>Long-term Debt;Scheduled Debt Service>Debt Service;Maturity Exposure>Current Debt;Production Sell-through KPI>@Product Profitability:Sell-through;Peak/Lowest/First shortfall>@Model Readiness:Value")
m("35S_Scenario Engine", "Disabled simultaneous engine", "-", "-", "-", "-", "-", "RETIRED", "Engine Status>!Simultaneous comparison deferred to the web application (D-109-REV)")
m("35_Scenarios", "Scenario plan presence", "Scenario Resolution", "One plan family", "Plan Family", "Resolved Assumptions;plan sheets", "All plan CALC;Scenario Summary", "MIGRATED",
  "Scenario ID>Selected Scenario;Inheritance Rule>Resolution;Sales/Production/Shift/Purchase/OPEX/CAPEX/Financing Rows Active>Selected Scenario Rows;Is Selected?>Effective Scenario;Selected FS Rev/COGS/NI>@Scenario Summary:Value;Status>Resolution")
m("36_Model Checks", "Stage 1-5B checks", "Model Checks", "One check", "Check ID", "All CALC", "Model Readiness", "MIGRATED",
  "Check ID;Category;Description;Result>Failures;Tolerance;Status;Severity;Source;Month>@Monthly Readiness:Month Index;Scope>Domain;CHK-CAP-* and CHK-COV-*>@Coverage Check:Status;CHK-COMP-LABOUR>!Fixture-specific check removed from readiness;CHK-FONT-META>!Verified externally on the exported file;S5B-OUT-OF-HORIZON-*>Failures;S3-BS-BAL>Failures;S3-RECON-*>Failures")
m("36_Model Checks", "Readiness Layers", "Model Readiness", "One readiness measure", "Measure", "Model Checks;Monthly Readiness", "Start Here", "SPLIT",
  "Overall Readiness>Value;Monthly FS Readiness>@Monthly Readiness:Finance Ready;Overall Financial Readiness>Value")


def rows():
    for e in M:
        for f in e["fields"]:
            src, _, dst = f.partition(">")
            sheet, status = e["v3"], e["status"]
            if not dst:
                dst = src
            elif dst.startswith("!"):
                sheet, dst, status = "-", dst[1:], "RETIRED"
            elif dst.startswith("@"):
                sheet, dst = dst[1:].split(":", 1)
            yield [e["v2"], e["table"], src, sheet, dst, e["gran"], e["key"], e["up"], e["down"], status]
