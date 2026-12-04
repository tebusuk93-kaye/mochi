# Stage 5B v1.0 Worksheet Register

**Sheet count:** 41 (Stage 0 39-sheet core + Operational Keys + 35S retained disabled)

| # | Sheet | Layer | Stage 5B note |
|---|---|---|---|
| 00 | 00_Guide | CONTROL | New-user Guide; DEMO/Production banner; capacities; D-109-REV |
| 01 | 01_Assumptions | CONTROL/DATA | Active Scenario D5; forecast start/horizon docs |
| 02–08 | Masters | DATA | Shared; scenario overrides via inheritance |
| 09–14 | Plans | DATA | Expanded preallocated rows |
| 15 | 15_Operational Keys | CALC assist | Scenario×Month×Pool×Product keys |
| 15F | 15F_Financing Plan | DATA | Loans / custom schedules |
| 16 | 16_Opening Balances | DATA | Opening positions |
| 17 | 17_Quantity Calc | CALC | Demand / recon / disposal across horizon |
| 18 | 18_Revenue Calc | CALC | Selected-scenario revenue |
| 19A/19B/19 | Material / Component / DM | CALC | Expanded material window |
| 20–22 | DL / OH / UPC | CALC | Shift payroll; FOH gated by Active pools |
| 23–24 | COGS / OPEX | CALC | Selected path only |
| 25–26 | CAPEX / Debt | CALC | Horizon schedules; maturity hygiene |
| 27–28 | WC / Tax | CALC | Year-boundary settlement indices |
| 29–31 | P&L / CF / BS | OUTPUT | 36 months horizontal + annual Total |
| 32–34 | Profitability / Ratios / Funding | OUTPUT | CM/BE; current/quick/WC; DSCR; IC; D/E; runway; shortfall |
| 35 | 35_Scenarios | CONTROL | Selection / inheritance presentation |
| 35S | 35S_Scenario Engine | DISABLED | Deferred to web — do not repair |
| 36 | 36_Model Checks | OUTPUT | Readiness / coverage / capacity |

Authoritative engine remains sheets **17–34** for the Active Scenario only.
