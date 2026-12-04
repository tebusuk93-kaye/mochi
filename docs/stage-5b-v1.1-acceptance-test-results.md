# Stage 5B v1.1 Acceptance Test Results

**Engine:** formulas 1.3.4 (actual XLSX)  
**Native Excel:** NOT EVALUATED  
**Summary:** 17 PASS / 0 FAIL / 1 NOT EVALUATED

| Tag | Result | Notes |
|---|---|---|
| T01_dynamic_calendar_formulas | PASS | G40 EDATE from D28/D29 |
| T02_fs_headers_calendar_linked | PASS | P&L headers → Assumptions calendar |
| T03_profitability_tables_no_overlap | PASS | B/C/D below Table A |
| T04_funding_full_horizon_summaries | PASS | MAX(K6:K41) below months |
| T05_excel_tables_present | PASS | tblSalesPlan + freeze A4 |
| T06_35s_disabled | PASS | DISABLED |
| T07_formula_color_sample | PASS | Blue input sample |
| T08_layers_present | PASS | DATA/CALC/OUTPUT |
| T09_capacity_documented | PASS | Practical + targets register |
| T10_production_data_separation | PASS | PRODUCTION; blanks; plans Inactive |
| T11_demo_baseline_freeze | PASS | 374/288/56; cash 876/1024.8/923.6 |
| T12_calendar_month_keys | PASS | 2026-01…2028-12 headers |
| T13_month_12_13_36_ni_numeric | PASS | Gap months numeric |
| T14_cm_be_present | PASS | CM 256; BE 292.1875 |
| T15_horizon_validation_ok | PASS | D33/D34 OK |
| T16_horizon_edit_no_plan_shift | PASS | Horizon 12 blanks M13; plans stay |
| T17_production_incomplete_not_silent_zero | PASS | INCOMPLETE gate |
| T18_native_excel | NOT EVALUATED | Desktop Excel unavailable |

Machine JSON: `docs/stage5b-v11-smoke.json`
