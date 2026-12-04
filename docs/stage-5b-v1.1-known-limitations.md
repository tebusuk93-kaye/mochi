# Stage 5B v1.1 Known Limitations

1. Simultaneous scenarios still deferred to web; 35S DISABLED.  
2. Native Excel NOT EVALUATED in this environment.  
3. CALC capacities are practical (not full 5k/3k targets) to keep Excel/formulas tractable; DATA Tables + overflow checks support expansion.  
4. Index-aligned internal CALC month keys remain build-seeded to the D28 default; FS/analysis headers are live calendar-driven. Changing D28 without aligning plan dates → out-of-horizon FAIL (no silent shift).  
5. Production is a shell — not lender-ready; missing assumptions surface INCOMPLETE/NOT READY.  
6. Full-model formulas recalc ≈ 14 minutes; avoid oversized empty Excel Tables (OOM in formulas 1.3.4).  
7. No merge to main; no dashboard.
