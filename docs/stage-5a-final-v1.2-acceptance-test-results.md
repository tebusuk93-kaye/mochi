# Stage 5A Final v1.2 Acceptance Test Results

**Engine:** formulas 1.3.4 (actual XLSX)  
**Native Excel:** NOT EVALUATED  
**Summary:** 19 PASS / 0 FAIL / 1 NOT EVALUATED

| Tag | Result | Notes |
|---|---|---|
| 01_baseline_freeze | PASS | Rev/COGS/NI 374/288/56; cash 876/1024.80/923.60; CM 256; BE 292.1875 |
| 02_upside_price_active_base | PASS | Simultaneous rev 374/394/374 |
| 03_upside_price_active_upside | PASS | Same comparison; Active P&L 394/86 |
| 04_upside_price_active_downside | PASS | Same comparison under Downside Active |
| 05_f7_payroll_active_base | PASS | COGS 288/308/288; NI 56/46/36 |
| 06_f7_payroll_active_upside | PASS | Same under Upside Active (P0 fix) |
| 07_f7_payroll_active_downside | PASS | Same under Downside Active |
| 08_zero_output_source_fixed | PASS | COGS 170; pay 110; fixed 200; OP −200 |
| 09_opex_zero_comparison | PASS | Base OPEX 0≠blank |
| 10_feb_sku_recon | PASS | SKU/channel/activity PASS; ProfVal OK |
| 11_feb_cmp_dep_interest | PASS | Base NI −101.20; dep 10; int 1.2; CAPEX 60; draw 120 |
| 12_mar_cmp_month | PASS | Mar Comparison Month OK; dep 10 |
| 13_m1_capex_fin_filter | PASS | Base M1 CAPEX/draw 0 |
| 14_min_cash | PASS | Peak shortfall 224 |
| 15_ratio_na | PASS | IC/DSCR N/A M1 |
| 16_invalid_channel | PASS | NOT READY / INVALID |
| 17_nonselected_fs_recon_blank | PASS | Nonselected FS recon not PASS |
| 18_f7_upside_active_pl_vs_cmp | PASS | Selected P&L COGS 308; comparison 288/308/288 |
| 19_simul_requires_numeric_pnl | PASS | PASS requires numeric Rev/COGS/NI (not equal-volume alone) |
| 99_native_excel | NOT EVALUATED | Desktop Excel unavailable |

Machine JSON: `docs/stage5a-final-v12-smoke.json`
