"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { computeIntegratedFinance, quantityBreakEvenUnavailable } from "@/lib/engine/financial";
import { margin, measure, money } from "@/lib/format";

function Bar({ value, max, label }: { value: number; max: number; label: string }) {
  const width = max > 0 ? Math.max(2, Math.abs(value) / max * 100) : 0;
  return (
    <div style={{ display: "grid", gridTemplateColumns: "72px 1fr 90px", gap: 8, alignItems: "center", marginBottom: 6 }}>
      <span className="muted">{label}</span>
      <div style={{ background: "#ece4d8", height: 10, borderRadius: 99 }}>
        <div style={{ width: `${width}%`, height: 10, borderRadius: 99, background: value < 0 ? "#8a2f2f" : "#2c4a3e" }} />
      </div>
      <span className="calc-cell">{money(value)}</span>
    </div>
  );
}

export default function DashboardPage() {
  const { workspace, engine } = useWorkspace();
  const scenarios = [...new Set((workspace?.model.tables["Category Master"]?.records ?? [])
    .filter((row) => row.fields.Category === "Scenario")
    .map((row) => String(row.fields["Allowed Value"] ?? "")))].filter(Boolean);
  const defaultScenario = String(workspace?.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO")?.fields.Value ?? "Base");
  const [scenario, setScenario] = useState("");
  const [period, setPeriod] = useState("1");
  const result = useMemo(() => workspace ? computeIntegratedFinance(workspace.model, { scenario: scenario || defaultScenario }) : null, [workspace, scenario, defaultScenario]);
  const month = period === "horizon" ? null : result?.monthly.find((row) => row.monthIndex === Number(period));
  const horizon = result?.horizonTotals;
  const quantity = quantityBreakEvenUnavailable();
  const series = result?.monthly ?? [];
  const maxRevenue = Math.max(1, ...series.map((row) => Math.abs(row.revenue ?? 0)));
  const maxExpense = Math.max(1, ...series.map((row) => Math.abs((row.cogs ?? 0) + row.totalOpex)));
  const maxProfit = Math.max(1, ...series.map((row) => Math.abs(row.netIncome ?? 0)));
  const maxCash = Math.max(1, ...series.map((row) => Math.abs(row.closingCash ?? 0)), month?.minimumCash ?? 0);

  return (
    <NeedWorkbook>
      <h1>Executive Dashboard</h1>
      <p className="lede">Live engine results for the selected scenario and forecast period. Accounting profit is not cash generation. Imported Excel figures, when shown, are snapshot references only.</p>
      {engine ? <div className={`banner ${engine.snapshotUsable ? "info" : "warn"}`}>{engine.snapshotLabel}</div> : null}
      <div className="banner info">{engine?.live.reason}</div>
      <section className="card">
        <div className="form-grid">
          <div className="field">
            <label>Scenario</label>
            <select value={scenario || defaultScenario} onChange={(event) => setScenario(event.target.value)}>
              {scenarios.map((item) => <option key={item} value={item}>{item}</option>)}
            </select>
          </div>
          <div className="field">
            <label>Forecast period</label>
            <select value={period} onChange={(event) => setPeriod(event.target.value)}>
              <option value="horizon">Full horizon</option>
              {(result?.monthly ?? []).map((row) => <option key={row.monthIndex} value={String(row.monthIndex)}>Month {row.monthIndex}</option>)}
            </select>
          </div>
        </div>
      </section>
      <div className="grid">
        <div className="metric"><span>Revenue</span><strong>{money(period === "horizon" ? horizon?.revenue : month?.revenue)}</strong></div>
        <div className="metric"><span>Gross profit</span><strong>{money(period === "horizon" ? horizon?.grossProfit : month?.grossProfit)}</strong></div>
        <div className="metric"><span>Gross margin</span><strong>{period === "horizon" ? (horizon?.revenue ? margin((horizon.grossProfit ?? 0) / horizon.revenue) : "N/A") : month?.revenue ? margin((month.grossProfit ?? 0) / month.revenue) : "N/A"}</strong></div>
        <div className="metric"><span>Contribution</span><strong>{money(period === "horizon" ? result?.monthly.reduce((sum, row) => sum + (row.contributionMargin ?? 0), 0) : month?.contributionMargin)}</strong></div>
        <div className="metric"><span>Contribution margin</span><strong>{period === "horizon" ? (horizon?.revenue ? margin((result?.monthly.reduce((sum, row) => sum + (row.contributionMargin ?? 0), 0) ?? 0) / horizon.revenue) : "N/A") : typeof month?.contributionMarginRatio === "number" ? margin(month.contributionMarginRatio) : measure(month?.contributionMarginRatio)}</strong></div>
        <div className="metric"><span>EBITDA</span><strong>{money(period === "horizon" ? horizon?.ebitda : month?.ebitda)}</strong></div>
        <div className="metric"><span>Net income</span><strong>{money(period === "horizon" ? horizon?.netIncome : month?.netIncome)}</strong></div>
        <div className="metric"><span>Closing cash</span><strong>{money(period === "horizon" ? horizon?.closingCash : month?.closingCash)}</strong></div>
        <div className="metric"><span>Break-even revenue</span><strong>{period === "horizon" ? "Monthly" : measure(month?.breakEvenRevenue)}</strong></div>
        <div className="metric"><span>Funding requirement</span><strong>{money(period === "horizon" ? horizon?.peakFundingGap : month?.fundingGap)}</strong></div>
      </div>
      <div className="banner warn">
        Break-even sales quantity: {quantity.status}. {quantity.reason}
        <ul>{quantity.constraints.map((item) => <li key={item}>{item}</li>)}</ul>
      </div>
      <section className="card">
        <strong>Monthly revenue and expenses</strong>
        {series.map((row) => <Bar key={`rev-${row.monthIndex}`} label={`M${row.monthIndex} rev`} value={row.revenue ?? 0} max={maxRevenue} />)}
        {series.map((row) => <Bar key={`exp-${row.monthIndex}`} label={`M${row.monthIndex} cost`} value={(row.cogs ?? 0) + row.totalOpex} max={maxExpense} />)}
      </section>
      <section className="card">
        <strong>Profitability</strong>
        {series.map((row) => <Bar key={`ni-${row.monthIndex}`} label={`M${row.monthIndex} NI`} value={row.netIncome ?? 0} max={maxProfit} />)}
      </section>
      <section className="card">
        <strong>Cash balance, minimum desired cash and funding gaps</strong>
        {series.map((row) => <Bar key={`cash-${row.monthIndex}`} label={`M${row.monthIndex} cash`} value={row.closingCash ?? 0} max={maxCash} />)}
        <p className="muted">Minimum desired cash {money(month?.minimumCash ?? series[0]?.minimumCash)}. Funding gap adds no funding. Peak funding gap {money(horizon?.peakFundingGap)}.</p>
        {series.filter((row) => (row.fundingGap ?? 0) > 0).map((row) => <p key={`gap-${row.monthIndex}`}>Month {row.monthIndex} funding gap {money(row.fundingGap)}</p>)}
        {series.every((row) => (row.fundingGap ?? 0) === 0) ? <p className="muted">No funding gap in the horizon.</p> : null}
      </section>
      <section className="card">
        <strong>Product, SKU, channel and activity insights</strong>
        <p className="muted">These insights use the live operational engine for the selected scenario. Product rows show manufacturing cost and sold quantity. Product revenue is not published by the operational engine. Company contribution margin is not net income.</p>
        <table>
          <thead><tr><th>View</th><th>Name</th><th>Revenue or sold cost</th><th>Contribution or unit cost</th><th>Fully allocated or sold qty</th></tr></thead>
          <tbody>
            {(result?.operational.products ?? []).map((row) => <tr key={`prd-${row.id}`}><td>Product</td><td>{row.name}</td><td className="calc-cell">{money(row.soldManufacturingCost)}</td><td className="calc-cell">{money(row.forecastUnitCost)}</td><td className="calc-cell">{row.soldQty}</td></tr>)}
            {(result?.operational.skus ?? []).map((row) => <tr key={`sku-${row.id}`}><td>SKU</td><td>{row.name}</td><td className="calc-cell">{money(row.revenue)}</td><td className="calc-cell">{money(row.contribution)}</td><td className="calc-cell">{money(row.fullyAllocated)}</td></tr>)}
            {(result?.operational.channels ?? []).map((row) => <tr key={`ch-${row.id}`}><td>Channel</td><td>{row.name}</td><td className="calc-cell">{money(row.revenue)}</td><td className="calc-cell">{money(row.contribution)}</td><td className="calc-cell">{money(row.fullyAllocated)}</td></tr>)}
            {(result?.operational.activities ?? []).map((row) => <tr key={`act-${row.id}`}><td>Activity</td><td>{row.name}</td><td className="calc-cell">{money(row.revenue)}</td><td className="calc-cell">{money(row.contribution)}</td><td className="calc-cell">{money(row.fullyAllocated)}</td></tr>)}
          </tbody>
        </table>
      </section>
      {engine?.snapshotUsable ? (
        <section className="card">
          <strong>Imported Excel snapshot references</strong>
          <p className="muted">These cached workbook figures are not the live source. Live KPIs above are calculated by the application engine.</p>
          <div className="grid">
            <div className="metric"><span>Snapshot revenue</span><strong>{money(typeof workspace?.snapshot?.scenarioSummary["Revenue (full horizon)"] === "number" ? workspace.snapshot.scenarioSummary["Revenue (full horizon)"] : null)}</strong></div>
            <div className="metric"><span>Snapshot net income</span><strong>{money(typeof workspace?.snapshot?.scenarioSummary["Net Income (full horizon)"] === "number" ? workspace.snapshot.scenarioSummary["Net Income (full horizon)"] : null)}</strong></div>
            <div className="metric"><span>Snapshot closing cash</span><strong>{money(typeof workspace?.snapshot?.scenarioSummary["Closing Cash (full horizon)"] === "number" ? workspace.snapshot.scenarioSummary["Closing Cash (full horizon)"] : null)}</strong></div>
          </div>
        </section>
      ) : null}
    </NeedWorkbook>
  );
}
