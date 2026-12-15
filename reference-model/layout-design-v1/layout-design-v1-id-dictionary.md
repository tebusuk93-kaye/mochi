# Layout Design v1 — ID Dictionary

Companion to `layout-design-v1-comparative-spec.md`.  
**Scope:** naming + creation + reference rules. No accounting policy change.

## Conventions

- IDs are stable; names are display-only.
- Prefer `PREFIX-SHORT` (e.g. `MAT-GF`, `SKU-STR`).
- Effective-dated records never overwrite entity IDs; they point to them.
- Active scenario + as-of date **select** which price/wage/recipe version applies (CALC).
- Calendar keys `YYYY-MM` are **derived** from assumptions (not typed per plan row as free text where avoidable).

## Dictionary

| Entity | ID pattern | Created on sheet | Who creates | Selected by | Derived? | Referenced by |
|---|---|---|---|---|---|---|
| Material | `MAT-*` | 02_Materials Entity | User | — | No | Recipes, prices, purchases, packaging |
| Price record | `PRC-*` | 02_Materials Prices | User | 19A (date×scenario×supplier) | No | 19A |
| Recipe | `RCP-*` | 03_Recipes Headers | User | Product Recipe ID; version date | No | Products, DM, UPC |
| Recipe line | `RL-*` | 03_Recipes Lines | User | — | No | 19B, 19_DM |
| Component output | `CMP-*` | Recipe Output ID | User | Nested lines | No | Recipe lines (Input Type=Component) |
| Physical product | `PRD-*` | 04_Products | User | — | No | Production, UPC, COGS, SKU comps |
| Selling SKU | `SKU-*` | 04_Products | User | Sales Plan | No | Sales, revenue, comps |
| SKU composition | `SC-*` / row | 04_Products | User | — | No | Quantity / UPC SKU |
| Packaging composition | `PC-*` | 04_Products | User | — | No | UPC / COGS pack |
| Channel | `CH-*` | 07 | User | Sales / prices | No | Sales, Channel Price |
| Customer | `CUST-*` | 07 | User | Sales | No | Sales, AR |
| Supplier | `SUP-*` | 07 | User | Materials / purchases | No | Prices, AP |
| Tax treatment | `TAX-*` | 07 | User | Defaults + overrides | No | Sales, purchases |
| Labour role | `LAB-*` | 05 | User | Shifts | No | DL |
| Wage record | `WG-*` | 05 | User | Date×scenario | No | DL |
| Activity | `ACT-*` | 08 | User | Plans | No | Sales/Prod/Shift |
| Supply pool | `POOL-*` | 08 | User | Sales↔Production match | No | Quantity feasibility |
| Sales plan line | `SP-*` | 09 | User | — | No | Revenue |
| Production plan | `PP-*` | 10 | User | — | No | Quantity |
| Shift | `SH-*` | 11 | User | — | No | DL |
| Session | `SES-*` | 11 | User | — | No | Shift, OH |
| Purchase | `PU-*` | 12 | User | — | No | WC |
| Operational key | `OK-*` | 15 | User / structure | — | Sometimes keyed | Quantity, COGS |
| Scenario | `Base`/`Upside`/`Downside` | 01 | User selects active | All applicable records | No | Plans & prices |
| Month key | `YYYY-MM` | 01 calendar | Derived | Plans | **Yes** | FS, plans |
| Validation flag | OK/INVALID/N/A/FAIL | CALC | Engine | Readiness | **Yes** | Model Checks |

## Prototype demo IDs used

| ID | Meaning |
|---|---|
| `Ing_01`…`Ing_08` | Original-style ingredient IDs (illustrative; V2 uses `MAT-*`) |
| `Mochi_01`, `Filling_01`, `Daifuku_01` | Original-style recipe IDs (illustrative) |
| `SP-001`… | Sales plan demo lines |
| `SKU-STR`, `SKU-MAT`, `SKU-BOX` | Selling SKUs (aligned to Fixture A names) |
