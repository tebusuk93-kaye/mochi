# Stage 5A v1.0 — Owner Release Report

**For:** Independent owner review at Stage 5A gate  
**Authority:** `docs/stage-5a-v1.0-completion-gate.md`  
**Branch:** `cursor/stage5a-analytical-v10-0d8e`  
**Commit (workbook deliverable):** `f3942a855299123e79bdff678d6d10594f165495`  
**PR:** https://github.com/tebusuk93-kaye/mochi/pull/12  
**Do not merge to main. Do not start Stage 5B/5C without owner approval. No dashboard.**

## 1. Downloadable workbook

**GitHub file view (commit-pinned):**  
https://github.com/tebusuk93-kaye/mochi/blob/f3942a855299123e79bdff678d6d10594f165495/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5A_v1.0.xlsx

**Direct raw download (commit-pinned):**  
https://raw.githubusercontent.com/tebusuk93-kaye/mochi/f3942a855299123e79bdff678d6d10594f165495/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5A_v1.0.xlsx

**Branch tip file view:**  
https://github.com/tebusuk93-kaye/mochi/blob/cursor/stage5a-analytical-v10-0d8e/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5A_v1.0.xlsx

## 2. Artifact identity

| Field | Value |
|---|---|
| Filename | `Atelier_Mochi_Reference_Model_V2_Stage5A_v1.0.xlsx` |
| SHA-256 | `28ed0273b48e5b97bd05d286a6f532bbec2f3089daf9458713330684b0852206` |
| Size | 340356 bytes |
| Guide | Stage 5A v1.0 / analytical remediation |
| Acceptance engine | formulas 1.3.4 |
| Smoke | **19 PASS / 0 FAIL / 1 NOT EVALUATED** (`docs/stage5a-v10-smoke.json`) |
| Prior freeze | Stage 4 Final v1.2 tip `944f59169eddefcf10d12db2cf70dc7154337960` SHA `cb1c1902…` |

## 3. Scope status

| Item | Status |
|---|---|
| A CM & break-even (genuine cost behaviour) | Implemented — fixture VC/CM/BE/OP on XLSX |
| B Simultaneous scenario comparison | Implemented — formula mirror; OPEX 0≠blank |
| C Monthly analytical reconciliation | Implemented — Analysis Month scoped; FAIL→INVALID |
| D Ratios / current debt / DSCR / D/E≤0 | Implemented — incomplete → N/A |
| FS rebuild / 36-month / dashboard | **Out of scope** (not done) |
| Stage 5B / 5C | Recorded in `docs/implementation-plan.md` only |

## 4. Remaining blockers

1. Native Microsoft Excel desktop recalc: **NOT EVALUATED**  
2. Stage 5B horizon / contractual maturity (deferred)  
3. Stage 5C polish / packaging (deferred)  
4. Owner independent approval of Stage 5A before any 5B/5C work  
5. Do not merge to main
