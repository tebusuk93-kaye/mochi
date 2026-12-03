# Stage 4 v1.0 Build Notes

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage4_v1.0.xlsx`  
**Builders:** `build_stage4_v10.py` + `stage4_v10_fs.py` + `stage4_v10_analysis.py`  
**Smoke:** `run_stage4_v10_smoke.py` (formulas 1.3.4)  
**Prior:** Stage 3 Final v1.2; Stage 1–3 freeze paths preserved; no Stage 5 / dashboard

## Phase 0 — Stage 4 initialization

| ID | Fix |
|---|---|
| A | Income/sales tax settlement via Month Index + lag (same methodology as AR). Lag 1 → M1 payable 11.20; M2 pay 11.20; M2 cash **1013.60** |
| B | Nonrecoverable purchase tax in inventory acquisition cost (WA); recoverable excluded from inventory; expected COGS **300.74** |
| C | Sales Plan Price Basis Override; Tax Treatment ID → configured rate; explicit 0 ≠ missing; negative/inactive/missing → INVALID |
| D | OPEX `H4=0` explicit zero replacement; CAPEX residual before acquisition does **not** INVALID |
| E | `S3-INV-OPEN-RECON` derives OA-INV from material detail sum (no self-compare); multi loan/asset openings retained |

## Phase 1 — Analytical outputs

| Sheet | Role |
|---|---|
| `32_Profitability` | Growth/GP/CM/EBITDA/EBIT/NI; SKU/channel/activity; BE; unallocated explicit |
| `33_Financial Ratios` | Liquidity/solvency/profitability; **N/A** on bad denom |
| `34_Funding Analysis` | Cash/burn/runway/WC/shortfall — **no auto inject** |
| `35_Scenarios` | Base/Upside/Downside comparison; Active Scenario drives one FS engine |

## Scenario DEMO rules

- Active Scenario = `01_Assumptions!D5`
- Upside/Downside inherit Base sales/production; OPEX overrides $20 / $50
- Only Active Scenario OPEX rows validate OK (no cross-scenario contamination)
- Tax treatments are configurable DEMO assumptions — not Canadian tax claims

## Deferred (Stage 5)

36-month horizon; native Excel Tables; header/colour polish; formula simplification; full lender-ready review; native Excel evaluation.
