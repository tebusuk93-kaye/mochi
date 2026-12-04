# Stage 5B v1.1 Layout Register (32 / 34)

## 32_Profitability

| Region | Start row (36-month build) | Content |
|---|---|---|
| Meta | 3–6 | Active scenario, readiness, validation, Analysis Month |
| Table A | 7 → 8+36 | Company profitability by month (calendar-linked month keys) |
| Table B | after Table A (+2) | Channel profitability + spare channel ID slots |
| Channel recons | after B | Revenue/direct/COGS recon → ProfVal |
| Table C | after channel recons | Activity profitability + spare slots |
| Activity recons | after C | |
| Table D | after activity recons | SKU profitability + spare SKU slots |
| SKU recon / notes | after D | |

## 34_Funding Analysis

| Region | Rows | Content |
|---|---|---|
| Meta | 3–4 | Min cash, status |
| Monthly table | 5 → 5+36 | Opening/CFO/CFI/CFF/closing/shortfall/debt… |
| Summaries | after monthly +2 | Peak shortfall `MAX(K6:K41)`, lowest cash `MIN(F6:F41)`, first shortfall month |

No overlapping summary cells inside the monthly block (v1.0 defect fixed).
