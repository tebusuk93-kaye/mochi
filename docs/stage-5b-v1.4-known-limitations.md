# Stage 5B v1.4 — Known Limitations

1. Full live-calendar `formulas 1.3.4` recalc OOM (~279k formulas / 15Gi) — T26 NE.
2. Native Excel unavailable here — T18 NE.
3. Fixture A M1 live numbers not engine-verified after 4-flavour restore; freeze constants are prior-version reference.
4. BOM-once WC monthly consume is rate×horizon-style for some paths — validate inventory months in desktop Excel.
5. Annual SUMPRODUCT still largely calendar-year text match; FYE labels use D30.
6. Mixed black cross-sheet colors may remain on dense CALC (pure retrieval green via CalMirror).
7. No lender-ready / dashboard / simultaneous scenarios / merge without owner approval.
