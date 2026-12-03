# Stage 4 Final v1.2 Build Notes

## Artifacts

| Path | Role |
|---|---|
| `build_stage4_final_v12.py` | Workbook builder (from v1.1) |
| `stage4_final_v12_fs.py` | FS extensions + OPEX ISNUMBER retrieval |
| `stage4_final_v12_analysis.py` | 32–35 CM/BE + scenarios + ratios/funding |
| `run_stage4_final_v12_smoke.py` | Acceptance smoke on actual XLSX |
| `Atelier_Mochi_Reference_Model_V2_Stage4_Final_v1.2.xlsx` | Deliverable |

## Build

```bash
cd reference-model && python3 build_stage4_final_v12.py
python3 run_stage4_final_v12_smoke.py
```

## Remediation vs v1.1

1. Bridge OpKey col L uses effective OpKey scenario inheritance (P0-1).
2. Bridge adds allocated FOH / truly variable mfg columns; CM/BE use them (P0-2).
3. Scenario comparison: inheritance SUMIFS; M1 CAPEX/financing month filters; simultaneous INCOMPLETE note (P0-3).
4. Analysis Month selector; channel month filter; WC includes current debt (P0-4).
5. OPEX override retrieval ISNUMBER — 0 ≠ blank (P0-5).
