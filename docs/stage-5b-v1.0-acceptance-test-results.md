# Stage 5B v1.0 Acceptance Test Results

**Engine:** formulas 1.3.4 (actual XLSX)  
**Native Excel:** NOT EVALUATED  
**DEMO:** `Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.0.xlsx`  
**Production:** `Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.0.xlsx`  
**Summary:** 33 PASS / 0 FAIL / 1 NOT EVALUATED  
**Generated UTC:** 2026-12-04T14:43:15Z

| Tag | Result | Notes |
|---|---|---|
| T01_original_fs_fixture | PASS | M1 Rev/COGS/NI 374/288/56; cash 876/1024.80/923.60; CM 256; BE 292.1875; ProfVal OK; READY |
| T02_upside_selected | PASS | Active=Upside → selected P&L uses Upside price |
| T03_new_material_price_capacity | PASS | Capacity registers document expansion |
| T04_additional_product_recipe | PASS | Preallocated recipe/product capacity retained |
| T05_additional_sku_packaging | PASS | SKU/pack composition capacities documented |
| T06_additional_channel_activity | PASS | Channel/activity masters + trading terms retained |
| T07_multiple_sessions_pools | PASS | Fixture pools/sessions; POOL_CAP=36 |
| T08_multiple_operating_months | PASS | Multi-month ops present across horizon |
| T09_month_12_headers | PASS | Header `2026-12` |
| T09_month_12_calculations | PASS | M12 NI calculated across year |
| T10_month_13_headers | PASS | Header `2027-01` (year boundary) |
| T10_month_13_calculations | PASS | M13 NI calculated |
| T11_month_36_headers | PASS | Header `2028-12`; n=36 |
| T11_month_36_calculations | PASS | M36 NI calculated |
| T12_forecast_start_documented | PASS | Start/horizon rebuild documented in Guide |
| T13_inventory_year_boundary | PASS | WA inventory spans horizon incl. year boundary |
| T14_ar_ap_year_boundary | PASS | Settlement Month Index covers full horizon |
| T15_fa_dep_disposal | PASS | Non-mfg dep from CAPEX plan |
| T16_debt_maturity_principal | PASS | Principal schedule; incomplete → N/A/INCOMPLETE |
| T17_tax_settlement | PASS | Tax spans horizon; Fixture A rate 0 |
| T18_zero_output | PASS | Source fixed OH when zero production |
| T19_cm_be_recon | PASS | CM − fixed = OP; analytics recon to FS |
| T20_monthly_sku_channel_activity | PASS | Monthly SKU/channel/activity paths |
| T21_opex_zero_override | PASS | Explicit 0 ≠ blank |
| T22_invalid_channel | PASS | Coverage → NOT READY / INVALID |
| T23_sparse_overflow_capacity | PASS | OVERFLOW_PAD + coverage checks |
| T24_monthly_annual_fs | PASS | Monthly + annual Total columns |
| T25_demo_exclusion_production | PASS | Production workbook inactivates DEMO ops |
| T26_35s_disabled | PASS | `DISABLED — deferred to web app` |
| T26b_simul_deferred | PASS | Simultaneous deferred to web phase |
| T26_standalone_recalc_formulas_engine | PASS | formulas 1.3.4; native Excel NE |
| T27_formula_color_sample | PASS | INPUT blue / CALC black sample |
| T28_layers_present | PASS | DATA/CALC/OUTPUT sheets present (41) |
| T99_native_excel | NOT EVALUATED | Desktop Excel unavailable in environment |

Machine JSON: `docs/stage5b-v10-smoke.json`

## Failed / NE tests

- **FAIL:** none  
- **NOT EVALUATED:** T99_native_excel (native Microsoft Excel desktop not available)
