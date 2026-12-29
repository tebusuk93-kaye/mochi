# V3 Known Limitations

## Verification

1. The workbooks were recalculated in LibreOffice Calc 24.2.7.2 only. Microsoft Excel was not available. Before relying on the model, open DEMO in Excel and confirm that DEMO Regression passes and Model Readiness is READY.
2. The delivered files contain no cached results. Viewers that do not recalculate show zeros.
3. Dropdowns and sorting were not exercised through a user interface.
4. Several spec section 12.2 mutations were combined in one case where their effects can be separated. The full list of assertions is in the test report.

## Scope

5. One scenario is calculated at a time. Simultaneous comparison is deferred (D-109-REV).
6. Finished goods and components are not carried between periods. Unsold output is disposed of in the same supply pool. Monthly pools do not prove daily feasibility.
7. Components may contain materials only. A SKU holds at most four products.
8. Effective dates, settlement lags and depreciation work in whole months.
9. Payroll, overhead and OPEX are paid in the month incurred. Deposits, prepayments and accruals are not modelled.
10. Sales tax applies to sales and material purchases only. Income tax uses cumulative pre-tax profit over the horizon, with no fiscal-year reset, loss limits or tax depreciation.
11. Depreciation is straight line. Interest is paid in the month it accrues. Custom loans specify principal only.
12. Investment appraisal (NPV, IRR) and a dashboard are outside this release.
13. Standard overhead excludes session-based and hour-based variable overhead and manufacturing depreciation. Standard labour is set per recipe and applies to all its versions.
14. Operating costs in a non-Base scenario add to Base costs. To remove a Base operating cost in one scenario, use a replacement on OPEX Plan; overhead has no per-scenario removal.
15. Processing fees are expensed and paid in the month of sale.

## Operation

16. Capacities are fixed. Rows for all scenarios share them. Entries more than 200 rows below a table are not detected.
17. Operational keys are entered by the user. A missing key is detected and blocks the outputs.
18. Dropdowns list inactive IDs so that history remains selectable. The Available for New Selection column and the validation rules distinguish them.
19. Readiness gates apply to the whole forecast, so one failed month blocks every month.
20. Sheets are not protected. Overwriting a formula can go unnoticed unless a reconciliation catches it.
21. 178 calculation columns combine a cross-sheet reference with local arithmetic. Financial Position Calc, Asset Calc, Debt Calc and Depreciation Calc account for the most.
22. Opening balances are shared by all scenarios. Profitability views allocate nothing when the window has no revenue.
