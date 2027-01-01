"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { computeIntegratedFinance } from "@/lib/engine/financial";
import { money } from "@/lib/format";

export default function Page() {
  const { workspace } = useWorkspace();
  const [view, setView] = useState<"monthly" | "annual">("monthly");
  const [month, setMonth] = useState("1");
  const result = useMemo(() => workspace ? computeIntegratedFinance(workspace.model) : null, [workspace]);
  const row = result?.monthly.find((item) => item.monthIndex === Number(month));

  return (
    <NeedWorkbook>
      <h1>Financial Statements</h1>
      <p className="lede">Live monthly and annual profit and loss, cash flow and balance sheet. Accrual recognition, payment timing, inventory valuation and opening balances are preserved. Annual balance-sheet amounts are period-end balances, not sums of monthly balances. Annual opening and closing cash are period balances.</p>
      <div className="toolbar">
        <button className={`btn ${view === "monthly" ? "" : "secondary"}`} onClick={() => setView("monthly")}>Monthly</button>
        <button className={`btn ${view === "annual" ? "" : "secondary"}`} onClick={() => setView("annual")}>Annual</button>
      </div>
      {view === "monthly" ? (
        <section className="card">
          <div className="field" style={{ maxWidth: 220 }}>
            <label>Forecast month</label>
            <input type="number" min={1} value={month} onChange={(event) => setMonth(event.target.value)} />
          </div>
          {row && !row.ready ? <div className="banner warn">This month is NOT READY. Validated statement publication is withheld where readiness fails.</div> : null}
          <div className="grid">
            <div className="metric"><span>Revenue</span><strong>{money(row?.revenue)}</strong></div>
            <div className="metric"><span>COGS</span><strong>{money(row?.cogs)}</strong></div>
            <div className="metric"><span>Gross profit</span><strong>{money(row?.grossProfit)}</strong></div>
            <div className="metric"><span>OPEX</span><strong>{money(row?.totalOpex)}</strong></div>
            <div className="metric"><span>EBITDA</span><strong>{money(row?.ebitda)}</strong></div>
            <div className="metric"><span>Net income</span><strong>{money(row?.netIncome)}</strong></div>
            <div className="metric"><span>Cash from operations</span><strong>{money(row?.cashFromOperations)}</strong></div>
            <div className="metric"><span>Closing cash</span><strong>{money(row?.closingCash)}</strong></div>
          </div>
          <p className="muted">Net income {money(row?.netIncome)} is not cash from operations {money(row?.cashFromOperations)}.</p>
          <table>
            <thead><tr><th>P&L line</th><th>Amount</th></tr></thead>
            <tbody>
              <tr><td>Revenue</td><td className="calc-cell">{money(row?.revenue)}</td></tr>
              <tr><td>COGS</td><td className="calc-cell">{money(row?.cogs)}</td></tr>
              <tr><td>Gross profit</td><td className="calc-cell">{money(row?.grossProfit)}</td></tr>
              <tr><td>Recurring OPEX</td><td className="calc-cell">{money(row?.recurringOpex)}</td></tr>
              <tr><td>Planned OPEX</td><td className="calc-cell">{money(row?.plannedOpex)}</td></tr>
              <tr><td>General and administrative</td><td className="calc-cell">{money(row?.generalAdmin)}</td></tr>
              <tr><td>Non-manufacturing depreciation</td><td className="calc-cell">{money(row?.nonManufacturingDepreciation)}</td></tr>
              <tr><td>Total OPEX</td><td className="calc-cell">{money(row?.totalOpex)}</td></tr>
              <tr><td>EBIT</td><td className="calc-cell">{money(row?.ebit)}</td></tr>
              <tr><td>Interest</td><td className="calc-cell">{money(row?.interest)}</td></tr>
              <tr><td>Income tax</td><td className="calc-cell">{money(row?.taxExpense)}</td></tr>
              <tr><td>Net income</td><td className="calc-cell">{money(row?.netIncome)}</td></tr>
            </tbody>
          </table>
          <table>
            <thead><tr><th>Cash flow line</th><th>Amount</th></tr></thead>
            <tbody>
              <tr><td>Opening cash</td><td className="calc-cell">{money(row?.openingCash)}</td></tr>
              <tr><td>Change in customer AR</td><td className="calc-cell">{money(row?.changeInCustomerAr)}</td></tr>
              <tr><td>Cash from operations</td><td className="calc-cell">{money(row?.cashFromOperations)}</td></tr>
              <tr><td>CAPEX payments</td><td className="calc-cell">{money(row ? -row.capexPayments : null)}</td></tr>
              <tr><td>Cash from investing</td><td className="calc-cell">{money(row?.cashFromInvesting)}</td></tr>
              <tr><td>Loan drawdowns</td><td className="calc-cell">{money(row?.drawdowns)}</td></tr>
              <tr><td>Principal repayments</td><td className="calc-cell">{money(row ? -row.principalRepayments : null)}</td></tr>
              <tr><td>Cash from financing</td><td className="calc-cell">{money(row?.cashFromFinancing)}</td></tr>
              <tr><td>Closing cash</td><td className="calc-cell">{money(row?.closingCash)}</td></tr>
              <tr><td>Direct cash check</td><td className="calc-cell">{money(row?.directCashCheck)}</td></tr>
            </tbody>
          </table>
          <table>
            <thead><tr><th>Balance sheet</th><th>Period-end amount</th></tr></thead>
            <tbody>
              <tr><td>Cash</td><td className="calc-cell">{money(row?.closingCash)}</td></tr>
              <tr><td>Customer AR</td><td className="calc-cell">{money(row?.customerAr)}</td></tr>
              <tr><td>Inventory</td><td className="calc-cell">{money(row?.totalInventory)}</td></tr>
              <tr><td>Gross fixed assets</td><td className="calc-cell">{money(row?.grossFixedAssets)}</td></tr>
              <tr><td>Accumulated depreciation</td><td className="calc-cell">{money(row?.accumulatedDepreciation)}</td></tr>
              <tr><td>Current debt</td><td className="calc-cell">{money(row?.currentDebt)}</td></tr>
              <tr><td>Long-term debt</td><td className="calc-cell">{money(row?.longTermDebt)}</td></tr>
              <tr><td>Equity</td><td className="calc-cell">{money(row?.totalEquity)}</td></tr>
              <tr><td>Balance difference</td><td className="calc-cell">{money(row?.balanceDifference)}</td></tr>
            </tbody>
          </table>
        </section>
      ) : (
        <section className="card">
          <p className="muted">Flows are summed. Balances use the period end.</p>
          <table>
            <thead><tr><th>Period</th><th>Revenue</th><th>COGS</th><th>Gross profit</th><th>EBITDA</th><th>Net income</th><th>Opening cash</th><th>Closing cash</th><th>Period-end equity</th><th>Period-end current debt</th></tr></thead>
            <tbody>
              {(result?.annual ?? []).map((item) => (
                <tr key={item.label}>
                  <td>{item.label}</td>
                  <td className="calc-cell">{money(item.revenue)}</td>
                  <td className="calc-cell">{money(item.cogs)}</td>
                  <td className="calc-cell">{money(item.grossProfit)}</td>
                  <td className="calc-cell">{money(item.ebitda)}</td>
                  <td className="calc-cell">{money(item.netIncome)}</td>
                  <td className="calc-cell">{money(item.openingCash)}</td>
                  <td className="calc-cell">{money(item.closingCash)}</td>
                  <td className="calc-cell">{money(item.equity)}</td>
                  <td className="calc-cell">{money(item.currentDebt)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </section>
      )}
    </NeedWorkbook>
  );
}
