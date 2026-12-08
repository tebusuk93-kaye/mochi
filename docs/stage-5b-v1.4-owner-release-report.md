# Stage 5B v1.4 — Owner Release Report (Excel RC)

**Status:** DEMO_v1.4 + Production_v1.4 for owner review (v1.3 NOT approved).  
**No new stage / dashboard / simultaneous scenarios / merge / lender-ready claim.**

## Tip

- From v1.3 `c447ded` / PR #19
- Branch: `cursor/stage5b-v14-production-excel-0991`

## Deliverables

| Workbook | SHA-256 | Bytes |
|---|---|---:|
| DEMO_v1.4.xlsx | `1ca368837db5914d21ca1c4cbc4799b913f9dcedfd1b50a444a335aba7aeff10` | 3890637 |
| Production_v1.4.xlsx | `9e202098936e406eb37c4f95ab1a9fc6595a311d7bda73cf21aeb7c66e717b7a` | 3838108 |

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

## Blockers

1. Full v1.4 engine recalc OOM in this memcg.
2. Native Excel unavailable — Fixture A live economics after 4-flavour not engine-proven here.
