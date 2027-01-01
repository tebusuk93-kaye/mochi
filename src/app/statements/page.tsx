"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { computeIntegratedFinance } from "@/lib/engine/financial";
import { money } from "@/lib/format";

function sum(values: Array<number | null | undefined>) {
  return values.reduce<number>((total, value) => total + (value ?? 0), 0);
}

export default function Page() {
  const { workspace } = useWorkspace();
  const scenarios = [...new Set((workspace?.model.tables["Category Master"]?.records ?? [])
    .filter((row) => row.fields.Category === "Scenario")
    .map((row) => String(row.fields["Allowed Value"] ?? "")))].filter(Boolean);
  const defaultScenario = String(workspace?.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO")?.fields.Value ?? "Base");
  const [scenario, setScenario] = useState("");
  const [view, setView] = useState<"monthly" | "annual">("monthly");
  const [month, setMonth] = useState("1");
  const result = useMemo(() => workspace ? computeIntegratedFinance(workspace.model, { scenario: scenario || defaultScenario }) : null, [workspace, scenario, defaultScenario]);
  const row = result?.monthly.find((item) => item.monthIndex === Number(month));

  return (
    <NeedWorkbook>
      <h1>Financial Statements</h1>
      <p className="lede">Live monthly and annual profit and loss, cash flow and balance sheet from the financial engine. Accrual recognition, payment timing, inventory valuation and opening balances are preserved. Annual balance-sheet amounts are period-end balances, not sums of monthly balances. Annual opening and closing cash are period balances.</p>
      <section className="card">
        <div className="form-grid">
          <div className="field">
            <label>Scenario</label>
            <select value={scenario || defaultScenario} onChange={(event) => setScenario(event.target.value)}>
              {scenarios.map((item) => <option key={item} value={item}>{item}</option>)}
            </select>
          </div>
          <div className="field">
            <label>View</label>
            <div className="toolbar">
              <button className={`btn ${view === "monthly" ? "" : "secondary"}`} onClick={() => setView("monthly")}>Monthly</button>
              <button className={`btn ${view === "annual" ? "" : "secondary"}`} onClick={() => setView("annual")}>Annual</button>
            </div>
          </div>
        </div>
      </section>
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
              <tr><td>Selling expense</td><td className="calc-cell">{money(row?.sellingExpense)}</td></tr>
              <tr><td>General and administrative</td><td className="calc-cell">{money(row?.generalAdmin)}</td></tr>
              <tr><td>Other operating expense</td><td className="calc-cell">{money(row?.otherOperating)}</td></tr>
              <tr><td>Selling payroll</td><td className="calc-cell">{money(row?.sellingPayroll)}</td></tr>
              <tr><td>Administrative payroll</td><td className="calc-cell">{money(row?.adminPayroll)}</td></tr>
              <tr><td>Non-manufacturing depreciation</td><td className="calc-cell">{money(row?.nonManufacturingDepreciation)}</td></tr>
              <tr><td>Manufacturing depreciation</td><td className="calc-cell">{money(row?.manufacturingDepreciation)}</td></tr>
              <tr><td>Total OPEX</td><td className="calc-cell">{money(row?.totalOpex)}</td></tr>
              <tr><td>EBIT</td><td className="calc-cell">{money(row?.ebit)}</td></tr>
              <tr><td>EBITDA</td><td className="calc-cell">{money(row?.ebitda)}</td></tr>
              <tr><td>Interest</td><td className="calc-cell">{money(row?.interest)}</td></tr>
              <tr><td>Financing fee expense</td><td className="calc-cell">{money(row?.feeExpense)}</td></tr>
              <tr><td>Gain on disposal</td><td className="calc-cell">{money(row?.gainOnDisposal)}</td></tr>
              <tr><td>Earnings before tax</td><td className="calc-cell">{money(row?.ebt)}</td></tr>
              <tr><td>Income tax</td><td className="calc-cell">{money(row?.taxExpense)}</td></tr>
              <tr><td>Net income</td><td className="calc-cell">{money(row?.netIncome)}</td></tr>
            </tbody>
          </table>
          <table>
            <thead><tr><th>Cash flow line</th><th>Amount</th></tr></thead>
            <tbody>
              <tr><td>Opening cash</td><td className="calc-cell">{money(row?.openingCash)}</td></tr>
              <tr><td>Net income</td><td className="calc-cell">{money(row?.netIncome)}</td></tr>
              <tr><td>Customer invoices</td><td className="calc-cell">{money(row?.customerInvoices)}</td></tr>
              <tr><td>Customer collections</td><td className="calc-cell">{money(row?.customerCollections)}</td></tr>
              <tr><td>Change in customer AR</td><td className="calc-cell">{money(row?.changeInCustomerAr)}</td></tr>
              <tr><td>Change in inventory</td><td className="calc-cell">{money(row?.changeInInventory)}</td></tr>
              <tr><td>Supplier invoices</td><td className="calc-cell">{money(row?.supplierInvoices)}</td></tr>
              <tr><td>Supplier payments</td><td className="calc-cell">{money(row?.supplierPayments)}</td></tr>
              <tr><td>Payroll paid</td><td className="calc-cell">{money(row?.payrollPaid)}</td></tr>
              <tr><td>Expenses paid</td><td className="calc-cell">{money(row?.expensesPaid)}</td></tr>
              <tr><td>Sales-tax remittance</td><td className="calc-cell">{money(row?.salesTaxRemittance)}</td></tr>
              <tr><td>Income tax paid</td><td className="calc-cell">{money(row?.incomeTaxPaid)}</td></tr>
              <tr><td>Cash from operations</td><td className="calc-cell">{money(row?.cashFromOperations)}</td></tr>
              <tr><td>CAPEX payments</td><td className="calc-cell">{money(row ? -row.capexPayments : null)}</td></tr>
              <tr><td>Disposal proceeds</td><td className="calc-cell">{money(row?.disposalProceeds)}</td></tr>
              <tr><td>Cash from investing</td><td className="calc-cell">{money(row?.cashFromInvesting)}</td></tr>
              <tr><td>Loan drawdowns</td><td className="calc-cell">{money(row?.drawdowns)}</td></tr>
              <tr><td>Principal repayments</td><td className="calc-cell">{money(row ? -row.principalRepayments : null)}</td></tr>
              <tr><td>Interest paid</td><td className="calc-cell">{money(row?.interestPaid)}</td></tr>
              <tr><td>Owner contributions</td><td className="calc-cell">{money(row?.ownerContributions)}</td></tr>
              <tr><td>Owner distributions</td><td className="calc-cell">{money(row?.ownerDistributions)}</td></tr>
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
              <tr><td>Processor receivables</td><td className="calc-cell">{money(row?.processorReceivables)}</td></tr>
              <tr><td>Raw material inventory</td><td className="calc-cell">{money(row?.rawMaterialInventory)}</td></tr>
              <tr><td>Packaging inventory</td><td className="calc-cell">{money(row?.packagingInventory)}</td></tr>
              <tr><td>Inventory</td><td className="calc-cell">{money(row?.totalInventory)}</td></tr>
              <tr><td>Prepaid expenses</td><td className="calc-cell">{money(row?.prepaidExpenses)}</td></tr>
              <tr><td>Current assets</td><td className="calc-cell">{money(row?.currentAssets)}</td></tr>
              <tr><td>Gross fixed assets</td><td className="calc-cell">{money(row?.grossFixedAssets)}</td></tr>
              <tr><td>Accumulated depreciation</td><td className="calc-cell">{money(row?.accumulatedDepreciation)}</td></tr>
              <tr><td>Net fixed assets</td><td className="calc-cell">{money(row?.netFixedAssets)}</td></tr>
              <tr><td>Deferred fees</td><td className="calc-cell">{money(row?.deferredFees)}</td></tr>
              <tr><td>Total assets</td><td className="calc-cell">{money(row?.totalAssets)}</td></tr>
              <tr><td>Accounts payable</td><td className="calc-cell">{money(row?.accountsPayable)}</td></tr>
              <tr><td>Accrued payroll</td><td className="calc-cell">{money(row?.accruedPayroll)}</td></tr>
              <tr><td>Accrued expenses</td><td className="calc-cell">{money(row?.accruedExpenses)}</td></tr>
              <tr><td>Accrued interest</td><td className="calc-cell">{money(row?.accruedInterest)}</td></tr>
              <tr><td>Deferred revenue</td><td className="calc-cell">{money(row?.deferredRevenue)}</td></tr>
              <tr><td>CAPEX payable</td><td className="calc-cell">{money(row?.capexPayable)}</td></tr>
              <tr><td>Sales tax payable</td><td className="calc-cell">{money(row?.salesTaxPayable)}</td></tr>
              <tr><td>Income tax payable</td><td className="calc-cell">{money(row?.incomeTaxPayable)}</td></tr>
              <tr><td>Current debt</td><td className="calc-cell">{money(row?.currentDebt)}</td></tr>
              <tr><td>Current liabilities</td><td className="calc-cell">{money(row?.currentLiabilities)}</td></tr>
              <tr><td>Long-term debt</td><td className="calc-cell">{money(row?.longTermDebt)}</td></tr>
              <tr><td>Total liabilities</td><td className="calc-cell">{money(row?.totalLiabilities)}</td></tr>
              <tr><td>Contributed capital</td><td className="calc-cell">{money(row?.contributedCapital)}</td></tr>
              <tr><td>Retained earnings</td><td className="calc-cell">{money(row?.retainedEarnings)}</td></tr>
              <tr><td>Equity</td><td className="calc-cell">{money(row?.totalEquity)}</td></tr>
              <tr><td>Balance difference</td><td className="calc-cell">{money(row?.balanceDifference)}</td></tr>
            </tbody>
          </table>
        </section>
      ) : (
        <section className="card">
          <p className="muted">Flows are summed. Balances use the period end.</p>
          <table>
            <thead><tr><th>Period</th><th>Revenue</th><th>COGS</th><th>Gross profit</th><th>EBITDA</th><th>Net income</th><th>Opening cash</th><th>Cash from operations</th><th>CAPEX payments</th><th>Drawdowns</th><th>Principal repayments</th><th>Closing cash</th></tr></thead>
            <tbody>
              {(result?.annual ?? []).map((item) => (
                <tr key={`flow-${item.label}`}>
                  <td>{item.label}</td>
                  <td className="calc-cell">{money(item.revenue)}</td>
                  <td className="calc-cell">{money(item.cogs)}</td>
                  <td className="calc-cell">{money(item.grossProfit)}</td>
                  <td className="calc-cell">{money(item.ebitda)}</td>
                  <td className="calc-cell">{money(item.netIncome)}</td>
                  <td className="calc-cell">{money(item.openingCash)}</td>
                  <td className="calc-cell">{money(item.cashFromOperations)}</td>
                  <td className="calc-cell">{money(-item.capexPayments)}</td>
                  <td className="calc-cell">{money(item.drawdowns)}</td>
                  <td className="calc-cell">{money(-item.principalRepayments)}</td>
                  <td className="calc-cell">{money(item.closingCash)}</td>
                </tr>
              ))}
            </tbody>
          </table>
          <table>
            <thead><tr><th>Period-end balance</th><th>Cash</th><th>Customer AR</th><th>Inventory</th><th>Gross fixed assets</th><th>Accumulated depreciation</th><th>Current debt</th><th>Long-term debt</th><th>Equity</th><th>Total assets</th></tr></thead>
            <tbody>
              {(result?.annual ?? []).map((item) => {
                const end = result?.monthly.find((monthRow) => monthRow.monthIndex === item.toMonth);
                return (
                  <tr key={`bs-${item.label}`}>
                    <td>{item.label}</td>
                    <td className="calc-cell">{money(end?.closingCash)}</td>
                    <td className="calc-cell">{money(end?.customerAr)}</td>
                    <td className="calc-cell">{money(end?.totalInventory)}</td>
                    <td className="calc-cell">{money(end?.grossFixedAssets)}</td>
                    <td className="calc-cell">{money(end?.accumulatedDepreciation)}</td>
                    <td className="calc-cell">{money(end?.currentDebt)}</td>
                    <td className="calc-cell">{money(end?.longTermDebt)}</td>
                    <td className="calc-cell">{money(end?.totalEquity)}</td>
                    <td className="calc-cell">{money(end?.totalAssets)}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
          <p className="muted">Sum of monthly closing cash is not an annual balance. FY period-end cash uses the last month of each fiscal year. Horizon cash from operations {money(sum((result?.monthly ?? []).map((item) => item.cashFromOperations)))}.</p>
        </section>
      )}
    </NeedWorkbook>
  );
}
