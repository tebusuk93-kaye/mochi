# Stage 4 Final v1.2 Implementation Report

**Deliverable:** `reference-model/Atelier_Mochi_Reference_Model_V2_Stage4_Final_v1.2.xlsx`  
**Builders:** `build_stage4_final_v12.py`, `stage4_final_v12_fs.py`, `stage4_final_v12_analysis.py`  
**Smoke:** `run_stage4_final_v12_smoke.py` (formulas 1.3.4 on actual XLSX)  
**Prior:** Stage 4 v1.1 @ `b8d3941de8900a2aa9a548d4a0c32a9b395083b8`

## What changed

### P0-1 Scenario-aware COGS bridge
`23_COGS Calc` Table D Operational Key (col L) now uses **effective OpKey scenario** (Active when Active OpKeys exist, else Base) — same inheritance as revenue expansion — not the sales line Scenario ID. Missing OpKey / non-numeric costs → INVALID. Bridge INVALID count or sold/pack recon FAIL → Profitability Validation INVALID. Manufacturing cost engine unchanged.

### P0-2 CM & break-even cost behaviour
Truly variable mfg = sold mfg − allocated FOH (bridge cols U–W). Complete fixed base = period allocated FOH (`22_UPC` Forecast FOH) + unalloc FOH + fixed OPEX excl dep. Break-even = fixed base / CM%; **N/A** if CM≤0, incomplete, or readiness INVALID. Fixture expectations (acceptance only): var mfg 187.6; CM 179.4; fixed base 90; BE ≈187.625.

### P0-3 Formula scenario comparison
`35_Scenarios` drivers use SUMIFS/inheritance formulas (no hardcoded 30/20/50). M1 CAPEX filtered to In-service Month = Comparison Month; financing draw filtered to Drawdown Month. Base M1 CAPEX/draw = 0. Simultaneous multi-scenario FS PASS explicitly **INCOMPLETE** (single engine; switch `01!D5`).

### P0-4 Generic dims / ratios / funding
Analysis Month selector on `32` (`B6`); channel analytics filter by Analysis Month (not hardcoded fixture month literals in formulas). Corporate OPEX shown once (Retail row only) — not repeated per channel. WC includes current debt portion. DSCR = CFO / (principal CF + interest P&L) once; Interest Coverage / DSCR → N/A when denom 0.

### P0-5 OPEX explicit zero
`24_OPEX Calc` Fixed Amount / Rate override retrieval uses **ISNUMBER** so numeric 0 ≠ blank. Smoke: blank→master 30; H4=0→expense 0; H4=45→expense 45.

## Engine preservation

Stage 1–3 FS architecture preserved. Verified Base fixture economics unchanged (rev 374 / COGS 288 / GP 86 / NI 56; cash 876 / 1024.80 / 923.60; SKU/channel directs; price-only invariance).

## Known limitations

- Native Excel NOT EVALUATED (formulas 1.3.4 only).
- Simultaneous Base+Upside+Downside FS comparison incomplete by design (single Active Scenario engine).
- Upside/Downside OpKeys remain Inactive DEMO seeds (inherit Base ops); activate + full PP/shift/purchase chain for true alternate ops grain.
- Stage 5 deferred.
