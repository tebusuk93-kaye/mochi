"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { computeIntegratedFinance } from "@/lib/engine/financial";
import { margin, measure, money } from "@/lib/format";

export default function Page() {
  const { workspace } = useWorkspace();
  const scenarios = [...new Set((workspace?.model.tables["Category Master"]?.records ?? [])
    .filter((row) => row.fields.Category === "Scenario")
    .map((row) => String(row.fields["Allowed Value"] ?? "")))].filter(Boolean);
  const defaultScenario = String(workspace?.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO")?.fields.Value ?? "Base");
  const [scenario, setScenario] = useState("");
  const [month, setMonth] = useState("1");
  const result = useMemo(() => workspace ? computeIntegratedFinance(workspace.model, { scenario: scenario || defaultScenario }) : null, [workspace, scenario, defaultScenario]);
  const row = result?.monthly.find((item) => item.monthIndex === Number(month));
  const ratios = result?.ratios.find((item) => item.monthIndex === Number(month));

  return (
    <NeedWorkbook>
      <h1>Funding Analysis</h1>
      <p className="lede">Closing cash, minimum cash, runway, funding gap, peak funding, debt exposure and investment analysis. The funding gap is analysis only and adds no funding. Accounting profit and cash generation stay distinct.</p>
      <section className="card">
        <div className="form-grid">
          <div className="field">
            <label>Scenario</label>
            <select value={scenario || defaultScenario} onChange={(event) => setScenario(event.target.value)}>
              {scenarios.map((item) => <option key={item} value={item}>{item}</option>)}
            </select>
          </div>
          <div className="field">
            <label>Forecast month</label>
            <input type="number" min={1} value={month} onChange={(event) => setMonth(event.target.value)} />
          </div>
        </div>
        <div className="grid">
          <div className="metric"><span>Closing cash</span><strong>{money(row?.closingCash)}</strong></div>
          <div className="metric"><span>Lowest cash to date</span><strong>{money(row?.lowestCash)}</strong></div>
          <div className="metric"><span>Cash from operations</span><strong>{money(row?.cashFromOperations)}</strong></div>
          <div className="metric"><span>Cash burn</span><strong>{money(row?.cashBurn)}</strong></div>
          <div className="metric"><span>Runway months</span><strong>{measure(row?.runwayMonths)}</strong></div>
          <div className="metric"><span>Minimum desired cash</span><strong>{money(row?.minimumCash)}</strong></div>
          <div className="metric"><span>Funding gap</span><strong>{money(row?.fundingGap)}</strong></div>
          <div className="metric"><span>Peak funding gap</span><strong>{money(row?.peakFundingGap)}</strong></div>
          <div className="metric"><span>Total debt</span><strong>{money(row?.totalDebt)}</strong></div>
          <div className="metric"><span>Current debt</span><strong>{money(row?.currentDebt)}</strong></div>
          <div className="metric"><span>Long-term debt</span><strong>{money(row?.longTermDebt)}</strong></div>
          <div className="metric"><span>Working capital</span><strong>{money(row?.workingCapital)}</strong></div>
        </div>
        <p className="muted">Month 1 current debt remains the contractual look-ahead result. Current, quick and cash ratios are N/A when current liabilities are not positive.</p>
        <table>
          <thead><tr><th>Ratio</th><th>Value</th></tr></thead>
          <tbody>
            <tr><td>Gross margin</td><td className="calc-cell">{typeof ratios?.grossMargin === "number" ? margin(ratios.grossMargin) : measure(ratios?.grossMargin)}</td></tr>
            <tr><td>Current ratio</td><td className="calc-cell">{measure(ratios?.currentRatio)}</td></tr>
            <tr><td>Quick ratio</td><td className="calc-cell">{measure(ratios?.quickRatio)}</td></tr>
            <tr><td>Cash ratio</td><td className="calc-cell">{measure(ratios?.cashRatio)}</td></tr>
            <tr><td>Debt / equity</td><td className="calc-cell">{measure(ratios?.debtToEquity)}</td></tr>
            <tr><td>Interest coverage</td><td className="calc-cell">{measure(ratios?.interestCoverage)}</td></tr>
            <tr><td>DSCR</td><td className="calc-cell">{measure(ratios?.dscr)}</td></tr>
          </tbody>
        </table>
      </section>
      <section className="card">
        <strong>Investment analysis</strong>
        <p className="muted">Investment cash flows do not feed the statements. A blank discount rate leaves NPV NOT EVALUATED.</p>
        <div className="grid">
          <div className="metric"><span>Initial investment</span><strong>{money(result?.investment.initialInvestment)}</strong></div>
          <div className="metric"><span>Payback month</span><strong>{String(result?.investment.paybackMonth ?? "Unavailable")}</strong></div>
          <div className="metric"><span>NPV</span><strong>{measure(result?.investment.npv)}</strong></div>
          <div className="metric"><span>IRR per year</span><strong>{measure(result?.investment.irrPerYear)}</strong></div>
        </div>
      </section>
    </NeedWorkbook>
  );
}
