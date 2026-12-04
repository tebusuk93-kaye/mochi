# Stage 5A Final v1.1 Acceptance Test Results

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage5A_Final_v1.1.xlsx`  
**Engine:** formulas 1.3.4 on actual exported XLSX  
**Smoke:** `docs/stage5a-final-v11-smoke.json`  
**Native Excel:** NOT EVALUATED

## Counts

**11 PASS / 0 FAIL / 1 NOT EVALUATED** — `all_blocking_pass: true`

### Key cases

| Case | Result |
|---|---|
| 01 Base fixture + CM/BE + simultaneous 374/288/30→56 etc. | PASS |
| 02 Upside price J9=6, Active=Base → cmp 374/394/374; NI 56/86/36 | PASS |
| 03 Same price, Active=Upside → comparison unchanged; FS 394/86 | PASS |
| 04 Same price, Active=Downside → comparison unchanged | PASS |
| 05 Zero Base prod+sales → COGS 170, pay 110, FOH 60, OPEX 30, OP −200 | PASS |
| 06 OPEX H4=0 → P&L and Base comparison 0 | PASS |
| 07 Feb recon PASS | PASS |
| 08 Min cash shortfall 224 | PASS |
| 09 Ratio N/A | PASS |
| 10 Invalid channel gates | PASS |
| 11 SKU-STR direct 62 | PASS |
| 99 Native Excel | NOT EVALUATED |
