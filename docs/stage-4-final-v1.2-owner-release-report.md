# Stage 4 Final v1.2 — Owner Release Report

**For:** Independent owner review  
**Authority:** `docs/stage-4-final-v1.2-completion-gate.md`  
**Branch:** `cursor/stage4-final-v12-0d8e`  
**Commit:** `272c333c3f12d1c67078118f7f05c894777723ae`  
**Do not merge to main. Do not Stage 5.**

## 1. Downloadable workbook

**GitHub file view (commit-pinned):**  
https://github.com/tebusuk93-kaye/mochi/blob/272c333c3f12d1c67078118f7f05c894777723ae/reference-model/Atelier_Mochi_Reference_Model_V2_Stage4_Final_v1.2.xlsx

**Direct raw download (commit-pinned):**  
https://raw.githubusercontent.com/tebusuk93-kaye/mochi/272c333c3f12d1c67078118f7f05c894777723ae/reference-model/Atelier_Mochi_Reference_Model_V2_Stage4_Final_v1.2.xlsx

**Branch tip file view:**  
https://github.com/tebusuk93-kaye/mochi/blob/cursor/stage4-final-v12-0d8e/reference-model/Atelier_Mochi_Reference_Model_V2_Stage4_Final_v1.2.xlsx

## 2. Artifact identity

| Field | Value |
|---|---|
| Filename | `Atelier_Mochi_Reference_Model_V2_Stage4_Final_v1.2.xlsx` |
| SHA-256 | `cb1c1902b11f011dfeb0ae6381981e0a731f802f3d0c268025aa40301cc7bb09` |
| Size | 339930 bytes |
| Guide | Stage 4 Final v1.2 / `Stage4_Final_v1.2` |
| Acceptance engine | formulas 1.3.4 |
| Smoke | **22 PASS / 0 FAIL / 1 NOT EVALUATED** (`docs/stage4-final-v12-smoke.json`) |

## 3. P0 status

| P0 | Status |
|---|---|
| P0-1 Scenario-aware COGS bridge | Implemented |
| P0-2 CM/BE cost behaviour | Implemented (fixture CM/BE numeric on XLSX) |
| P0-3 Scenario comparison + M1 CAPEX/fin filter | Implemented; simultaneous FS INCOMPLETE (documented) |
| P0-4 Generic dims / DSCR / WC | Implemented |
| P0-5 OPEX 0 ≠ blank | Implemented (blank/zero/positive) |

## 4. Remaining blockers

1. Native Microsoft Excel desktop recalc: **NOT EVALUATED**  
2. Simultaneous multi-scenario FS PASS: **INCOMPLETE** (single Active Scenario engine)  
3. Stage 5 deferred  
4. Owner independent approval of Stage 4 Final v1.2 still required before Stage 5
