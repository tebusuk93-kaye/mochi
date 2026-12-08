# Stage 5B v1.5 — Owner Release Report (defect-fix RC)

**Status:** Feature-freeze defect fix over v1.4. **FINAL names withheld** — critical live numerical baseline NOT EVALUATED (engine OOM).  
**Delivered as:** DEMO_v1.5 + Production_v1.5. Do not merge. No dashboard / new stage / capacity increase.

## Tip

- From v1.4 tested tip `69a56b7` / PR #20
- Delivered commit (tested XLSX): `e2338bbe935e6798078b92c645e51cef421c142c`
- Branch: `cursor/stage5b-v15-defect-fixes-0991`

## Deliverables

| Workbook | SHA-256 | Bytes |
|---|---|---:|
| DEMO_v1.5.xlsx | `377c8a07594a8c899796727086190591043fa2040e64d12ea3e841d4e8580163` | 5331123 |
| Production_v1.5.xlsx | `5d7bbc87ac76e06c1d0fc1d4d63fca6aa2137aba1f2c55bcbb91fec1abaf62bd` | 5278624 |

## Fixes

| ID | Fix | Evidence |
|---|---|---|
| A | XLOOKUP dims aligned (`F/B/C/D/E` 113:152); ParentSKU|Seq = `B&"|"&COUNTIF` | T42/T43 PASS; 0 mismatches |
| B | Recipe/pack ×month restored; inventory I/J SUMIFS include forecast month | T44 PASS; A2 = 100×36 / 50×36 |
| C | Fixture SKU-BOX = 2 STR + 2 MAT; PP 60/40/10; four-flavour Inactive mutation seeds | T37/T41 PASS |
| D | COGS recon XLOOKUP `$A$800:$A$830`; recon→readiness retained | T45 PASS |

## Tests

**38 PASS / 0 FAIL / 7 NE** — engine formulas 1.3.4.  
NE: T11–T15 live FS metrics, T26 full recalc (SIGKILL/OOM), T18 native Excel.

## Download

- Branch: `cursor/stage5b-v15-defect-fixes-0991`
- Tested XLSX commit: `e2338bbe935e6798078b92c645e51cef421c142c`
- DEMO file: https://github.com/tebusuk93-kaye/mochi/blob/e2338bbe935e6798078b92c645e51cef421c142c/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.5.xlsx
- DEMO raw: https://github.com/tebusuk93-kaye/mochi/raw/e2338bbe935e6798078b92c645e51cef421c142c/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.5.xlsx
- Production file: https://github.com/tebusuk93-kaye/mochi/blob/e2338bbe935e6798078b92c645e51cef421c142c/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.5.xlsx
- Production raw: https://github.com/tebusuk93-kaye/mochi/raw/e2338bbe935e6798078b92c645e51cef421c142c/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.5.xlsx
- Tests: 38 PASS / 0 FAIL / 7 NOT EVALUATED

## Blockers (why not FINAL_*)

1. Full DEMO_v1.5 `formulas 1.3.4` recalc **SIGKILL/OOM** in 15Gi memcg after month-correct WC expansion.
2. Native Microsoft Excel unavailable — Fixture A 374/288/86/56 and cash 876/1024.80/923.60 **not live-proven** on v1.5 here.
3. Mandatory numerical tests 1–7, 10–11 = **NE** (see `stage-5b-v1.5-mandatory-numerical-tests.md`).

## Ask

Owner Excel verification of baseline + 3-month consume tests, then approve for FINAL rename — or provide larger memcg / Excel runner.
