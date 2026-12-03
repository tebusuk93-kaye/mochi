# Stage 5A v1.0 Acceptance Test Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage5A_v1.0.xlsx`  
**Engine:** formulas 1.3.4 on actual exported XLSX  
**Smoke:** `reference-model/run_stage5a_v10_smoke.py` → `docs/stage5a-v10-smoke.json`  
**Native Excel:** NOT EVALUATED

## Counts

**19 PASS / 0 FAIL / 1 NOT EVALUATED** — `all_blocking_pass: true`  
Generated UTC: see `docs/stage5a-v10-smoke.json`.

### Freeze subset (must hold)

| Metric | Expected | Result |
|---|---:|---|
| Revenue / COGS / GP / NI | 374 / 288 / 86 / 56 | PASS |
| Cash M1/M2/M3 | 876 / 1024.80 / 923.60 | PASS |
| SKU directs Σ | 236.822222 | PASS |
| Channel Retail / Wholesale directs | 118.933333 / 117.888889 | PASS |
| Price-only STR 5→6 | cost 62; rev 394; COGS 288 | PASS |
| OPEX blank / 0 / 50 | 30 / 0 / 50 | PASS |
| Min cash 1100 shortfall | 224 | PASS |
| Invalid channel gates | profitability/ratios/funding INVALID | PASS |

### Stage 5A cases

| Case | Expected | Result |
|---|---|---|
| 09 CM/BE | VC 118; Fixed 110+60+30=200; CM 256; BE 292.1875; OP 56 | PASS |
| 14 Simultaneous comparison | Base/Up/Dn OPEX 30/20/50; NI 56/66/36; simul PASS | PASS |
| 14b OPEX zero in comparison | P&L OPEX 0 and comparison Base OPEX 0 | PASS |
| 20 Month-2 recon | Analysis Month Feb → channel/activity rev 0; recon PASS; ProfVal OK | PASS |
| 16 Ratios | Interest Coverage N/A; DSCR N/A (zero denom) | PASS |
| 19 Invalid gates | unknown channel → NOT READY + analytics INVALID | PASS |

## Engine note

Results are from formulas 1.3.4 recalculation of the exported XLSX — not Python-only assertions. Native Microsoft Excel desktop remains NOT EVALUATED.
