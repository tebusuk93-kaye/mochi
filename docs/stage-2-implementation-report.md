# Stage 2 Implementation Report — Operations & Forecast COGS

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage2_v1.0.xlsx`  
**Base:** Frozen Stage 1 Final v1.4 (standard costing architecture preserved)  
**Owner authorization:** 2026-12-02 Stage 1 conditional approval + Stage 2 authorization  
**Scope stop:** No Stage 3 financial statements; no web dashboard

---

## 1. What was built

| Layer | Sheets | Role |
|---|---|---|
| DATA | 07_Trading Terms, 08_Activities, 09_Sales Plan, 10_Production Plan, 11_Shift Plan, 12_Purchase Plan | Fixture A M1 plans + minimal terms |
| CALC | 17_Quantity Calc, 18_Revenue Calc | Demand expansion, production recon, revenue |
| CALC (extended) | 20_DL (Tables F–G), 21_OH (Tables C–D), 22_UPC (Table E) | Planned payroll, forecast OH, **Forecast** mfg cost |
| CALC | 23_COGS Calc, 25_CAPEX Calc (stub), 27_WC Calc (thin issue rates) | COGS recon; **mfg dep = 0** explicit |

Stage 1 sheets 02–06 / 19A / 19B / 19 / 20-A / 21 standard / 22-A–D / 36 remain the Stage 1 reference paths.

Fixture A extensions on masters: `MAT-CUP`, `SKU-SET`, channel price, compositions SC-006/007, pack PK-004.

---

## 2. Modeling standards preserved

- DATA / CALC / OUTPUT separation; one input home per fact  
- Green LINK columns before black CALC  
- Font colours `#0000FF` / `#008000` / `#000000`  
- Standard UPC ≠ Forecast UPC (22 Table E separate)  
- Forecast payroll from Shift Plan (Employees × Hours × Repetitions), not Std DL × qty  
- Same-day daifuku disposal; no double-count of pack / OH / component labour into forecast payroll  
- Manufacturing depreciation limited to **zero** for this Stage 2 fixture (25 stub feeds 21)

---

## 3. Carry-forward items (CF-A/B/C)

| ID | Action | Result |
|---|---|---|
| CF-A | Replaced coverage `COUNTIFS(...,"?*")` with `SUMPRODUCT((LEN(id)>0)*(status="Active"))` | PASS — overflow Active map detected |
| CF-B | Confirmed 0% yield override → INVALID (v1.4 `ISNUMBER`+`>0` gate) | PASS |
| CF-C | Explicit $0 box material cost → sale pack 0; SKU/COGS remain valid numeric path | PASS |

---

## 4. Deferred / limitations

- Full 27 WC inventory roll / AR-AP schedules → Stage 3  
- Full CAPEX asset schedule beyond zero-mfg-dep stub → Stage 3  
- OPEX / statements / tax → Stage 3  
- Native Excel Table expansion (DEF-003) still deferred  
- Microsoft Excel not available; independent engine = formulas 1.3.4  
- CF-A Excel confirmation of `?*` vs `LEN` still recommended when Excel is available  

---

## 5. Release

See acceptance results and SHA-256 in `docs/stage-2-acceptance-test-results.md`.
