# Stage 2 v1.3 — Table Grain Register

Workbook: `Atelier_Mochi_Reference_Model_V2_Stage2_v1.3.xlsx`  
Each Stage 2 CALC table: primary key, sources, aggregation dims, output dims, consumers, completeness checks.

| Sheet / Table | Primary key | Sources | Aggregation dims | Output dims | Consumers | Completeness checks |
|---|---|---|---|---|---|---|
| **15_Operational Keys** (DATA) | Operational Key ID; Composite = Scenario\|Month\|Pool\|Product | Manual seed + mutations | — | OpKey register | 17/20/21/22/23 | Dup count helper (col I); capacity OP_CAP |
| **17 Table A** Demand Expansion | Expansion ID (Sales×Slot) | 09_Sales Plan, 04 composition ParentSKU\|Seq | Sales×Slot | Physical demand qty; Demand OpKey; Register Hit | 17 Table B; coverage | Validation OK/INVALID/N/A; Register Hit 0/1 |
| **17 Table B** Operational Recon | Operational Key ID | 15 register; 10 PP SUMIFS Month+Pool+Product; 17A demand | Scenario×Month×Pool×Product | Gross, sellable, demand, disposal, feasibility | 20/21/22/23/27 | Feasibility PASS/FAIL; Validation OK/INVALID |
| **17 Table C** Coverage | Metric | 17A Register Hit; 04 ParentSKU Count; 15 Dup Count; 17B Validation | — | PASS/FAIL flags | Readiness / 36 | Demand missing; composition overflow; dup OpKeys; recon INVALID |
| **18 Revenue** | Sales Plan ID | 09 Sales; 04 Channel Price LookupKey + Basis/Tax | Sales ID; Month | Draft/validated revenue; net unit price | 23 monthly; readiness | INVALID if price count≠1; month draft helpers |
| **20 Table F** Planned Payroll | Shift Plan ID | 11 Shift Plan; 05 wages FromYM–ToYM; Assumptions burden | Shift (transaction) | Loaded payroll; Allocated; Unallocated; SessionOnly Flag | 20 Table G; 23 unalloc pay | Identity alloc+unalloc=loaded; INVALID if session w/o driver |
| **20 Table G** Forecast DL | Operational Key ID | 20F loaded; 17B gross | OpKey (Scenario×Month×Pool×Product) | Allocated Forecast DL (product-share + session-share) | 22 UPC DL | Validation OK/INVALID |
| **21 Table C** Forecast OH | Cost Pool × Month × Scenario | 06 Operating Costs; product cost-pool map | Scenario×Month×Cost Pool | VOH/FOH incurred; unallocated FOH | 21D; 23 | Validation OK/INVALID; mfg dep = 0 |
| **21 Table D** OpKey OH | Operational Key ID | 21C; 17B gross | OpKey | VOH/FOH allocated to key | 22 UPC | Validation OK/INVALID |
| **27 Table A** Recipe Explosion | Recipe Line × Forecast Month | 03 Recipes; 17B gross by Recipe+Month | Recipe Line × Month | Direct mat qty/value; component demand | 27B/D; 22 DM | Validation; issue rate from same-month inv |
| **27 Table B** Component Explosion | Comp Recipe Line × Month | 27A component demand; 03 lines | Comp Line × Month | Exploded mat qty/value; Finished Recipe Consumer | 27D; 22 DM | Validation; month issue rate |
| **27 Table C** Pack × Month | Pack Composition × Month | 04 Packaging; 17 drivers by Month | Pack × Month | Driver qty; pack mat qty | 27D/E | Validation OK/INVALID |
| **27 Table D** Inventory | Scenario × Month × Material | 16 Opening; 12 Purchases; 27A/B/C consume; price override / Material\|Month / MUC | Scenario×Month×Material | WA issue; consume/close qty+value | 27A/B/E issue; readiness | SHORTAGE; INVALID if consume w/o rate |
| **27 Table E** Pack Cost | Pack Composition × Month | 27C qty; 27D issue | Pack × Month × Stage | Extended pack cost | 22 prod pack share; 23 sale pack by month | Validation OK/INVALID |
| **22 Table E** Forecast UPC | Operational Key ID | 17 recon; 27 DM; 20G DL; 21D OH; 27E pack share | OpKey | DM/DL/VOH/FOH/Pack; cost/sellable | 23 sold/disposal/unabsorbed | Validation OK/INVALID |
| **23 Table A** Sold/Disposal | Operational Key ID | 17 sold/disposal; 22 cost/sellable | OpKey | Sold mfg; disposal cost | 23B/C | Validation OK/INVALID |
| **23 Table B** M1 Headline | Metric labels | 23A; 21 unalloc M1; 20 unalloc payroll; 27 M1 sale pack; 18 revenue | Month=2026-01 (headline) | Incurred; Total COGS; GP | Acceptance / diagnostics | Mfg + qty identity PASS/FAIL |
| **23 Table C** Monthly Schedule | Forecast Month | Same sources, month-filtered identically for all MONTHS | Scenario×Month | Draft/validated; incurred; COGS components | Acceptance M2/M3 | Validation OK/INVALID |
| **36 Readiness Gate** | Overall Readiness | 17/18/20/27 checks | — | OK / INVALID | 18 validated + Plan Ready | Any FAIL/INVALID → not READY |

## Grain contract (summary)

| Level | Key |
|---|---|
| Transaction | Sales / Production / Shift / Purchase / Session ID |
| Operational | Scenario × Month × Supply Pool × Physical Product |
| Monthly financial | Scenario × Month × Material; Scenario × Month × Cost Pool; Scenario × Month |
