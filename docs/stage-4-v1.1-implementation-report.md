# Stage 4 v1.1 Implementation Report

**Deliverable:** `reference-model/Atelier_Mochi_Reference_Model_V2_Stage4_v1.1.xlsx`  
**Builders:** `build_stage4_v11.py`, `stage4_v11_fs.py`, `stage4_v11_analysis.py`  
**Smoke:** `run_stage4_v11_smoke.py` (formulas 1.3.4)  
**Prior:** Stage 4 v1.0 — not approved (revenue-share profitability)

## What changed

### P0-1 Sales COGS bridge
Authoritative CALC on `23_COGS Calc` Table D at grain Scenario × Forecast Month × Sales Plan ID × SKU Composition Line. Physical units = approved selling qty × composition qty. Forecast UPC via OpKey from `22_UPC Calc` (never Standard UPC). Sale-stage packaging attributed from packaging calc. No revenue-proportion allocation; each cost recognized once. Analytics aggregate from the bridge.

### P0-2 SKU / channel / activity profitability
`32_Profitability` rewritten to consume the bridge. Baseline sold mfg 229.822222 + sale pack 7 = direct 236.822222 with required SKU/channel splits. Company recon: direct + disposal + unalloc FOH = COGS 288. Shared/unallocated kept separate. Fixture ACT-M1-only zeroing removed.

### P0-3 Contribution / break-even
Direct ≠ automatically variable. Measures distinguish truly variable mfg, variable selling/pack, fixed mfg, fixed OPEX, step-fixed, waste. Break-even uses complete fixed base / consistent CM; N/A when CM≤0 or incomplete.

### P0-4 Scenario isolation
Scenario ID on Sales/Production/Shift/Purchase/OPEX/CAPEX/Financing (+ OpKey register). Inheritance: Base applies when Active has no Active rows; Active scenario rows replace Base (not add). Unknown Active Scenario → REJECT. `35_Scenarios` formula-driven Base/Upside/Downside comparison (no hardcoded 30/20/50). Demo: distinct OPEX 30/20/50; Upside purchases; Downside CAPEX AST-DN1 + loan LN-D01 excluded from Base.

### Ratios & funding
`33`/`34` complete margins, liquidity (current debt separate), WC, leverage, coverage/DSCR, burn/runway, min cash / shortfall. Zero/neg denom → N/A. No auto finance inject. Maturity from debt schedule.

### Carried Stage 3
A. OPEX `H4=0` explicit numeric zero → 0 expense.  
B. Settlement lookup requires Active + uniqueness; inactive/missing → INVALID_TERMS → Schedule Integrity INVALID / FS NOT READY (INT-on-blank guarded for formulas 1.3.4).

### P0-5 Validity gating
Overall Financial Readiness NOT READY gates Profitability Validation / Ratio Status / Funding Analysis to INVALID. No N()/IFERROR→0 on critical paths. No circular analytics→calcs.

## Engine preservation

Stage 1–3 FS paths unchanged in architecture; scenario filters and settlement Active enforcement are additive. One Active Scenario (`01_Assumptions!D5`) drives the single engine.

## Known limitations

- Native Excel NOT EVALUATED.
- Upside/Downside OpKeys seeded Inactive so equal-economics scenarios inherit Base ops grain; activate + full PP/shift/purchase chain for true alternate ops.
- Inventory grain remaps in-scope purchases into Base bucket (documented).
- CHK-COST-COMPLETE may flag Inactive OpKey UPC rows (non-blocking for readiness).
- Stage 5 deferred (36-month, Tables/capacity, colour audit, lender-ready, native Excel).
