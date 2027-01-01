"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { computeOperationalEconomics } from "@/lib/engine/operational";
import { money, qty } from "@/lib/format";

export default function Page() {
  const { workspace } = useWorkspace();
  const [month, setMonth] = useState("1");
  const result = useMemo(() => workspace ? computeOperationalEconomics(workspace.model, { monthIndex: Number(month) }) : null, [workspace, month]);
  return (
    <NeedWorkbook>
      <h1>Production Planning</h1>
      <p className="lede">Gross, sellable, sold and disposal quantities by supply pool. Monthly pool totals do not prove daily feasibility. Standard costs are not used as forecast costs.</p>
      <RecordTable sheet="Production Plan" title="Production lines" columns={["Production Plan ID", "Scenario ID", "Forecast Month", "Supply Pool ID", "Production Session ID", "Physical Product ID", "Planned Gross Qty", "Production Yield Override", "Abnormal Loss Qty", "Status"]} />
      <section className="card">
        <div className="field" style={{ maxWidth: 220 }}>
          <label>Forecast month</label>
          <input type="number" min={1} value={month} onChange={(event) => setMonth(event.target.value)} />
        </div>
        {result ? (
          <>
            <div className={`banner ${result.checks.dailyFeasibility === "NOT EVALUATED" ? "warn" : "info"}`}>
              Daily feasibility: {result.checks.dailyFeasibility}. Monthly supply pools in scope: {result.checks.monthlyPoolCount}. A monthly total is not daily feasibility.
            </div>
            <div className="grid">
              <div className="metric"><span>Planned gross</span><strong>{qty(result.totals.plannedGross)}</strong></div>
              <div className="metric"><span>Required gross</span><strong>{qty(result.totals.requiredGross)}</strong></div>
              <div className="metric"><span>Operations ready</span><strong>{result.checks.operationsReady ? "Yes" : "NOT READY"}</strong></div>
            </div>
            <table>
              <thead>
                <tr>
                  <th>Product</th><th>Pool</th><th>Gross</th><th>Defects</th><th>Sellable</th><th>Approved demand</th><th>Required gross</th><th>Sold</th><th>Disposal</th><th>Shortage</th><th>Daily feasibility</th><th>Status</th>
                </tr>
              </thead>
              <tbody>
                {result.production.map((row) => (
                  <tr key={row.grain}>
                    <td>{row.productName}</td>
                    <td>{row.supplyPoolId}</td>
                    <td className="calc-cell">{qty(row.plannedGrossQty)}</td>
                    <td className="calc-cell">{qty(row.normalDefects)}</td>
                    <td className="calc-cell">{qty(row.sellableQty)}</td>
                    <td className="calc-cell">{qty(row.approvedDemand)}</td>
                    <td className="calc-cell">{qty(row.requiredGrossQty)}</td>
                    <td className="calc-cell">{qty(row.soldQty)}</td>
                    <td className="calc-cell">{qty(row.disposalQty)}</td>
                    <td className="calc-cell">{qty(row.shortageQty)}</td>
                    <td>{row.dailyFeasibility}</td>
                    <td>{row.validation}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <strong>Sessions in use</strong>
            <table>
              <thead><tr><th>Session</th><th>Sessions</th><th>Kitchen hours</th><th>Cost pool</th></tr></thead>
              <tbody>
                {result.sessions.map((row) => (
                  <tr key={row.sessionId}><td>{row.sessionId}</td><td className="calc-cell">{qty(row.sessions)}</td><td className="calc-cell">{qty(row.kitchenHours)}</td><td>{row.costPoolId}</td></tr>
                ))}
              </tbody>
            </table>
            <strong>Forecast production cost</strong>
            <table>
              <thead><tr><th>Product</th><th>Materials</th><th>Labour</th><th>Overhead</th><th>Production packaging</th><th>Forecast unit cost</th><th>Sold manufacturing</th><th>Disposal cost</th></tr></thead>
              <tbody>
                {result.forecastCosts.map((row) => (
                  <tr key={row.operationalKeyId}>
                    <td>{row.productName}</td>
                    <td className="calc-cell">{money(row.materialCost)}</td>
                    <td className="calc-cell">{money((row.directLabour ?? 0) + (row.indirectLabour ?? 0))}</td>
                    <td className="calc-cell">{money((row.variableOverhead ?? 0) + (row.fixedOverhead ?? 0))}</td>
                    <td className="calc-cell">{money(row.productionPackaging)}</td>
                    <td className="calc-cell">{money(row.costPerSellable)}</td>
                    <td className="calc-cell">{money(row.soldManufacturingCost)}</td>
                    <td className="calc-cell">{money(row.disposalCost)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </>
        ) : null}
      </section>
    </NeedWorkbook>
  );
}
