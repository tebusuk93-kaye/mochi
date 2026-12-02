# Stage 4 v1.0 Implementation Report

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage4_v1.0.xlsx`  
**SHA-256:** `30c5ec8508c3eb342c2dfd8e58301fd1e63b9014dccdc15a1d396b60d09283d1`  
**Size:** 301778 bytes  
**UTC:** 2026-12-02T20:44:57Z (mtime)  
**Branch:** `cursor/stage4-v10-scenario-analysis-54e6`  
**Builders:** `build_stage4_v10.py`, `stage4_v10_fs.py`, `stage4_v10_analysis.py`  
**Smoke:** 23 PASS / 0 FAIL / 1 NOT EVALUATED

## What changed

1. **Phase 0 init** on Stage 3 Final v1.2 freeze: tax settlement lags, nonrecoverable purchase tax in inventory, tax treatment applicability, OPEX zero / CAPEX residual, genuine INV-OPEN recon.
2. **Phase 1 analysis sheets** 32–35 linked to one FS engine.
3. **Scenario DEMO:** Active Scenario filters OPEX; Upside $20 / Downside $50 inherit Base sales/production.

## Key Stage 4 outputs

- Profitability: company/channel/activity/SKU tables; CM ≠ fully allocated; unallocated explicit
- Ratios: current/quick/D-E/coverage/DSCR with N/A on bad denom
- Funding: shortfall vs min cash — display only, no auto inject
- Scenarios: comparison + contamination check

## Limitations

- Sales/production inherit Base for Upside/Downside (OPEX is the seeded independent override); full per-scenario production plans not duplicated
- Channel sold-mfg allocation uses revenue-share proxy (transparent); SKU-physical consumption bridge can be refined later
- Native Excel desktop not evaluated
- Stage 5 items deferred (horizon, Tables, polish, lender-ready)

## No competing specs / no dashboard / no Stage 5 completion claims
