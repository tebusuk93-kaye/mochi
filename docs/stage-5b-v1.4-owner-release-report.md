# Stage 5B v1.4 — Owner Release Report (Excel RC)

**Status:** DEMO_v1.4 + Production_v1.4 for owner review (v1.3 NOT approved).  
**No new stage / dashboard / simultaneous scenarios / merge / lender-ready claim.**

## Tip

- From v1.3 `c447ded` / PR #19
- Delivered commit (tested XLSX): `69a56b7cb34e04f0c3676c42d905d224b865b42b`
- Branch: `cursor/stage5b-v14-production-excel-0991`

## Deliverables

| Workbook | SHA-256 | Bytes |
|---|---|---:|
| DEMO_v1.4.xlsx | `1ca368837db5914d21ca1c4cbc4799b913f9dcedfd1b50a444a335aba7aeff10` | 3890637 |
| Production_v1.4.xlsx | `9e202098936e406eb37c4f95ab1a9fc6595a311d7bda73cf21aeb7c66e717b7a` | 3838108 |

Store copies: `/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/docs/`

## P0 fixes

| Item | Done |
|---|---|
| Align capacity | Sales/Qty/COGS/Revenue → row 803; EXP=3200=800×4; OpKeys 800 |
| Sparse overflow | Active beyond supported region (e.g. A804+) |
| 4-flavour assortment | SKU-BOX → STR/MAT/CUS/BLK |
| Masters without Cartesian | MAT40; RECIPE100 BOM-once; PACK50 pack-once |
| Master-driven profitability | Channel/Activity/SKU from masters; stale COGS ranges updated |
| Financial | Following-12 debt; annual CF/BS; FYE; Production D36 readiness |

## Tests

**37 PASS / 0 FAIL / 3 NE** (engine micro + structural on actual XLSX). NE: T13 live month NI, T26 full recalc OOM, T18 native Excel.

## Download

- Branch: `cursor/stage5b-v14-production-excel-0991`
- Tested XLSX commit: `69a56b7cb34e04f0c3676c42d905d224b865b42b`
- DEMO file: https://github.com/tebusuk93-kaye/mochi/blob/69a56b7cb34e04f0c3676c42d905d224b865b42b/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.4.xlsx
- DEMO raw: https://github.com/tebusuk93-kaye/mochi/raw/69a56b7cb34e04f0c3676c42d905d224b865b42b/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_DEMO_v1.4.xlsx
- Production file: https://github.com/tebusuk93-kaye/mochi/blob/69a56b7cb34e04f0c3676c42d905d224b865b42b/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.4.xlsx
- Production raw: https://github.com/tebusuk93-kaye/mochi/raw/69a56b7cb34e04f0c3676c42d905d224b865b42b/reference-model/Atelier_Mochi_Reference_Model_V2_Stage5B_Production_v1.4.xlsx
- Tests: 37 PASS / 0 FAIL / 3 NOT EVALUATED

## Blockers

1. Full v1.4 engine recalc OOM in this memcg (~279k formulas / 15Gi) — T26 NE.
2. Native Excel unavailable — Fixture A live economics after 4-flavour not engine-proven here (T18/T13 NE).

## Ask

Owner independent approval of Stage 5B **DEMO_v1.4** + **Production_v1.4**. Not lender-ready.
