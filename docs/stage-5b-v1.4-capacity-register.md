# Stage 5B v1.4 — Capacity Register

**ONE authoritative Sales capacity across ALL paths:** `SALES_CAP=800`, `COMP_SLOTS=4`, `EXP_CAP=3200` (=800×4). Quantity Calc + Sales COGS Bridge + Revenue/AR all reference Sales Plan through row **803**.

| Register | CALC (v1.4) | DATA target | Overflow |
|---|---:|---:|---|
| Sales Plan | **800** | 5,000 | Active total >800 **OR** Active in rows 804+ → FAIL |
| Expansion / COGS bridge | **3200** | — | = Sales×4 slots |
| Production / Shift / Purchase | **400** | 3,000 | outside CALC region detected |
| Operational Keys | **800** | 5,000 | outside CALC region detected |
| OPEX Plan | **200** | 1,000 | outside CALC region detected |
| Materials (inv grain) | **40** | — | MAT×MONTH only |
| Recipe lines | **100** | — | BOM-once (no ×month) |
| Pack lines | **50** | — | pack-once (no ×month) |

**Four-flavour assortment:** `SKU-BOX` → PRD-STR, PRD-MAT, PRD-CUS, PRD-BLK (4 distinct).

**Performance:** ~279k formulas; full `formulas 1.3.4` live-calendar load/recalc OOM in 15Gi memcg (T26 NE).
