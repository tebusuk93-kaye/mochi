# Stage 2 Final v1.4 — Table Grain Register

Workbook: `Atelier_Mochi_Reference_Model_V2_Stage2_Final_v1.4.xlsx`  
Extends `docs/stage-2-v1.3-table-grain-register.md` with Final v1.4 tables/mappings.

## New / changed tables

| Sheet / Table | Primary key | Sources | Aggregation dims | Output dims | Consumers | Completeness checks |
|---|---|---|---|---|---|---|
| **10_Production Plan** | Production Plan ID | DATA | — | + **Production Session ID**; Month\|Pool\|Product helper | 17 recon; 20 session alloc | Session ties shifts↔production |
| **27 Table D0** Purchase Transaction Calc | Purchase Plan ID | 12 Purchase Plan; 02 Materials entity + price month-expansion | Transaction (purchase) | Receipt Qty; Receipt Value; Effective Unit Price; Validation | 27 Table D SUMIFS | INVALID if active + missing applicable price (no silent MUC) |
| **02 Purchase Price Month Expansion** | Mat\|Sup\|Month | Supplier Price FromYM–ToYM × MONTHS | Material×Supplier×Month | Unit Price | 27 D0 XLOOKUP | One applicable key per Base month in range |
| **27 Table D** Inventory | Scenario×Month×Material | 16 Opening; **D0 receipts**; 27A/B/C consume | Scenario×Month×Material | WA issue from (OpenVal+ReceiptVal)/(OpenQty+ReceiptQty) | 27A/B/E; readiness | SHORTAGE; INVALID consume w/o rate |
| **20 Table F** Planned Payroll | Shift Plan ID | 11 Shift; 10 PP session gross; 05 wages | Shift | Alloc Driver = product×session PP gross or session PP gross (not month-wide) | 20 G | SessionOnly Flag; INVALID incomplete session |
| **20 Table G** Forecast DL | Operational Key ID | 20F; 10 PP session; 17 gross | OpKey | Product DL + **Session DL (session participants only)** | 22 UPC | Validation OK/INVALID |
| **23 Table B2** Source-side recon | Metric | 27 ingredient/prod-pack; 20 payroll; 21 OH; 23 sold/disposal | Company / all months | Source total vs disposition; vs allocated-path | 36 CRITICAL | PASS/FAIL omit+duplicate detector |
| **36 Readiness Gate** | Overall Readiness | ALL CRITICAL Model Check Status | — | OK / INVALID | 18 validated + Plan Ready | Any CRITICAL FAIL → INVALID |

## Session mapping contract

| Shift | Production Plan | Allocation |
|---|---|---|
| Product-tagged + Session ID | PP with matching Product + Session | Share within product×session (OpKey session gross / session participant gross) |
| Session-only (blank/0 product + Session ID) | All PP rows with that Session ID | Share among OpKeys participating in that session only |
| Blank product + blank session | — | Unallocated = full payroll (period expense); never omit |
| Session set but no PP participants | — | Unallocated + INVALID |

## Purchase valuation contract

`Receipt Value = Purchase Qty × Effective Unit Price`  
`Receipt Qty = Purchase Qty × Conversion Factor × Usable Yield`  
`Effective Unit Price = Override (when Override Flag=1) else Applicable Mat|Sup|Month price`  
Missing applicable required price → INVALID (never Standard MUC silent fallback).
