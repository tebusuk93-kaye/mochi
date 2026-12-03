# Stage 4 v1.1 Scenario Inheritance Register

**Active Scenario:** `01_Assumptions!D5` ∈ {Base, Upside, Downside}; else REJECT.

## Rule

For each plan family: if Active Scenario has ≥1 Active row, those rows **replace** Base for that family. Otherwise Active inherits Base Active rows. Never Base+scenario add.

## Plan / master coverage

| Family | Sheet | Scenario column | Inherit when |
|---|---|---|---|
| Sales | 09_Sales Plan | L | No Active rows for Active Scenario |
| Production | 10_Production Plan | L | No Active PP for Active Scenario |
| Shifts | 11_Shift Plan | O | No Active shifts for Active Scenario |
| Purchases | 12_Purchase Plan | K | No Active purchases for Active Scenario |
| OPEX | 13_OPEX Plan | B | No Active OPEX for Active Scenario |
| CAPEX | 14_CAPEX Plan | M | No Active CAPEX for Active Scenario |
| Financing | 15F_Financing Plan | L | No Active loans for Active Scenario |
| OpKeys | 15_Operational Keys | B | No Active OpKeys for Active Scenario |
| Channel prices | 04_Products (effective) | Scenario on price rows | Lookup by SKU\|Channel\|Scenario |
| Tax / terms | 07_Trading Terms | Active Status (not scenario) | Active+unique required |

## DEMO seeds (v1.1)

| Scenario | Distinct rows | Notes |
|---|---|---|
| Base | Full Fixture A sales/PP/shifts/purchases/OPEX 30 / AST-001 / LN-001 | Freeze path |
| Upside | SP-U01–05; SH-U01–03; PU-U01–11; OX-U* = 20; prices CP-*-U | Inherits Base PP + Base OpKeys (OK-U* Inactive) |
| Downside | SP-D01–05; SH-D01–03; OX-D* = 50; AST-DN1; LN-D01; prices CP-*-D | Inherits Base PP/purchases + Base OpKeys (OK-D* Inactive); Base CAPEX/loan replaced |

## OpKey demand key

Sales expansion OpKey composite uses **effective** OpKey scenario (Active if Active OpKeys exist, else Base), not the sales line Scenario ID — so Upside/Downside sales can consume inherited Base ops grain.

## Purchase → inventory

In-scope purchases remap to inventory Scenario bucket `Base`. Active Flag uses **plan** Scenario ID (not remapped B) so Upside purchases remain active when selected.

## Comparison

`35_Scenarios` reads Active Scenario FS via formulas and compares Base/Upside/Downside drivers without hardcoded 30/20/50 plugs. Contamination check: only Active Scenario OPEX rows apply.
