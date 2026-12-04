# Stage 5B v1.0 Known Limitations

1. **Simultaneous multi-scenario comparison** deferred to web app; Excel calculates one Active Scenario.
2. **Forecast start / horizon change** requires Python rebuild (Assumptions document active build values).
3. **Native Excel desktop** not evaluated in this environment (formulas 1.3.4 used).
4. **Native Excel Tables** still preallocated-row equivalent (Stage 0 clarification A); not converted to structured Tables everywhere.
5. **Production workbook** clears/inactivates DEMO plan rows; openings/masters may still contain DEMO labels — replace with real data before lender use.
6. **Debt maturity** beyond contractual custom schedule remains N/A/INCOMPLETE (no invented amortization).
7. **Empty horizon months** may still show residual interest after draw and any plan-driven OPEX; FOH no longer applies without Active pools.
8. **Recalc performance** ~minutes per full workbook; large capacity windows increase formula count.
9. **No dashboard / no merge to main** until owner approval.
