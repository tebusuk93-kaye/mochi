# Stage 5B v1.4 — Numerical / Regression Evidence

**Engine:** formulas 1.3.4 (calendar micro). **Full DEMO recalc:** NOT EVALUATED (OOM on load, ~279k formulas, 15Gi). **Native Excel:** NE.

## Structural evidence on actual XLSX (PASS)

- Capacity aligned: Qty/COGS/Revenue max Sales Plan ref **803** (T36)
- Expansion **3200** rows (T38); Sales CALC ≥720 (T27)
- Four-flavour SKU-BOX compositions (T37)
- Sparse overflow detects Active beyond row 804 (T39)
- Calendar micro horizon 12 (T16); D36 readiness (T22/T34)
- Following-12 debt + annual CF/BS formulas (T21/T35)

## Fixture A M1 economics

Prior freeze constants 374/288/56/cash876 used as **reference** only. v1.4 restores 4-flavour box + CUS/BLK production — **live M1 values require desktop Excel or larger memcg** (T11 note / T26 NE). Do not treat freeze as live v1.4 engine proof.

## Smoke

`stage5b-v14-smoke.json`: see owner release report for counts.
