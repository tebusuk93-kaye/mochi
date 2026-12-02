# Stage 1 Acceptance Test Results (Post-Remediation)

**Workbook:** `Atelier_Mochi_Reference_Model_V2_Stage1.xlsx`  
**Engine:** Python `formulas` 1.3.4 (independent XLSX recalculation) + openpyxl font metadata  
**Microsoft Excel Desktop:** NOT AVAILABLE → owner Excel spot-check recommended  
**Tolerance:** money ±$0.01  
**Summary:** **21 PASS / 0 FAIL / 0 NOT EVALUATED** (remediation regression suite)

Raw machine log: `internal/stage1-remediation-acceptance-raw.json`  
Builder: `reference-model/build_stage1_remediated.py`  
Runner: `reference-model/run_stage1_remediation_acceptance.py`

---

## Independent baseline (DEMO)

| Metric | Expected | Actual | Status |
|---|---:|---:|---|
| RCP-SKIN-DEMO batch cost | 1.50 | 1.50 | PASS |
| RCP-SKIN-DEMO unit cost | 0.15 | 0.15 | PASS |
| Batch = 10 × unit | 1.50 | 1.50 | PASS |
| RCP-STR-FIN DM / gross | 1.00 | 1.00 | PASS |
| RCP-STR-FIN Standard DL / gross | **1.20** (= 1.00 assembly + 0.20 component labour) | 1.20 | PASS |
| PRD-STR standard sellable UPC | **≈ 3.322222** | 3.322222… | PASS |
| PRD-MAT standard sellable UPC | 2.544444… | 2.544444… | PASS |
| PRD-TEA VOH / FOH (no daifuku pool) | 0 / 0 | 0 / 0 | PASS |

Independent UPC build for strawberry sellable (zero burden):  
DM 1.00 + DL 1.20 + VOH 0.20 + FOH 0.50 + wrap 0.10 = 3.00 gross → ÷ 0.9 yield = **3.322222…**

---

## Remediation regression matrix

| Test ID | Mutation (original → mutated) | Expected | Actual | Status |
|---|---|---|---|---|
| R1-BASELINE | none | DL 1.20; UPC ≈3.322222 | match | PASS |
| R1-FXB-BATCH-EQ-UNITS | none | batch = 10×unit | 1.50 = 1.50 | PASS |
| R1-COMP-LABOUR-TIME | skin prep 0.10→0.20 ph | DL **1.40**; UPC ≈3.544444 | 1.40 / 3.544444… | PASS |
| R1-ZERO-BURDEN | burden override = 0 | loaded wage = base; DL 1.20 | 1.20 | PASS |
| R1-MISSING-BURDEN-OVERRIDE | clear activity burden override | default burden used; DL 1.20 | 1.20 | PASS |
| R1-ZERO-COST-MATERIAL | MAT-ST purchase price → 0 | batch **1.00**; unit **0.10**; STR DM **0.95** | match | PASS |
| R1-PACK-QTY-BOX | SKU-BOX box qty 1→2 | SKU-BOX **12.733333…** | match | PASS |
| R1-PACK-QTY-WRAP | PRD-STR wrap qty 1→3 | UPC **3.522222…** | match | PASS |
| R1-PACK-MATERIAL-CHANGE | SKU-BOX pack mat BOX→WRAP | SKU-BOX **11.833333…** | match | PASS |
| R1-PACK-ADD-ROW | add sale-stage wrap on SKU-STR | SKU-STR **3.822222…** | match | PASS |
| R1-NEW-PRODUCT-OH-MAPPING | map PRD-TEA → POOL-DAIFUKU | TEA VOH **0.20** FOH **0.50** | match | PASS |
| R1-NON-DAIFUKU-OH-EXCLUSION | baseline (tea unmapped) | TEA VOH/FOH **0** | 0 / 0 | PASS |
| R1-EFFECTIVE-DATE-ASOF | as-of before PRC-GF window | ApplicableCount **0** | 0 | PASS |
| R1-INACTIVE-PRICE | PRC-GF → Inactive | ApplicableCount **0** | 0 | PASS |
| R1-INCOMPATIBLE-UNIT | RL-001 cons unit piece→kg (factor 1) | 19B **INVALID** | INVALID | PASS |
| R1-MISSING-COMPONENT-COST | inactivate all MAT-GF prices | 19B **INVALID** | INVALID | PASS |
| R1-FXB-BATCHOUT-20 | skin batch out 10→20 | unit **0.075**; DL **1.10** | match | PASS |
| R1-NEW-MATERIAL | add MAT-NEW + PRC-NEW 0.33 | 19A cost **0.33** OK | match | PASS |
| R1-CAPACITY-EXHAUST | fill >20 active materials | CHK-CAP-EXH exhausted; CHK-COV-MAT FAIL | exhausted / gap 5 | PASS |
| R1-FONT-METADATA | export-time RGB sample | INPUT #0000FF; LINK #008000; CALC #000000 | match | PASS |
| R1-T01-FRUIT-PRICE | fruit price 0.60→0.80 | STR DM **1.20** | 1.20 | PASS |

---

## Model Checks behaviour

Dynamic integrity only (no static DEMO $ assertions):

- Capacity: `COUNTA(DATA) > CALC_CAP` → `CALC_CAPACITY_EXHAUSTED`
- Coverage: `SUMPRODUCT` of active IDs beyond CALC window → FAIL when gap > 0
- Font metadata: in-model status **NOT EVALUATED**; verified at export-time via openpyxl (R1-FONT-METADATA)

---

## Limitations / unsupported in this run

1. **Microsoft Excel Desktop** not installed — results from `formulas` 1.3.4. Owner should spot-check in Excel.
2. Forecast COGS / statements / payroll double-count prevention beyond Stage 1 standard DL path are **out of scope** (NOT RUN).
3. LibreOffice not available as a second engine.
4. Overlapping effective-dated price rejection is implemented via ApplicableCount ≠ 1 → INVALID; exhaustive multi-overlap mutation matrix not expanded beyond inactive / as-of tests above.

---

## Conclusion

Stage 1 remediation items 1–10 recalculate correctly under an independent spreadsheet engine. **21/21 PASS. Ready for owner independent approval. Do not proceed to Stage 2.**
