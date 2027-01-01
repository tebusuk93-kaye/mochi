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
  const labourHours = result?.labour.reduce((sum, row) => sum + (row.hours ?? 0), 0) ?? null;
  const shortages = result?.materials.filter((row) => row.shortageQty > 0) ?? [];
  return (
    <NeedWorkbook>
      <h1>Production Planning</h1>
      <p className="lede">Gross, sellable, sold and disposal quantities by supply pool. Monthly pool totals do not prove daily feasibility. Standard costs are not used as forecast costs. An infeasible plan keeps draft sales visible and withholds validated revenue.</p>
      <RecordTable sheet="Production Plan" title="Production lines" columns={["Production Plan ID", "Scenario ID", "Forecast Month", "Production Date", "Supply Pool ID", "Activity ID", "Production Session ID", "Physical Product ID", "Planned Gross Qty", "Production Yield Override", "Abnormal Loss Qty", "Status"]} />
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
            {result.messages.length ? (
              <div className="banner warn">
                <strong>Plan messages</strong>
                <ul>{result.messages.map((message) => <li key={message}>{message}</li>)}</ul>
              </div>
            ) : null}
            {result.issues.length ? (
              <div className="banner error">
                <strong>Plan is infeasible or missing inputs</strong>
                <ul>
                  {result.issues.map((issue) => (
                    <li key={`${issue.code}-${issue.recordId}-${issue.message}`}>
                      {issue.message}
                      {issue.recordId ? ` Source record: ${issue.sheet ?? "record"} ${issue.recordId}.` : ""}
                      {issue.href ? <> Fix on <a href={issue.href}>{issue.href}</a>.</> : null}
                    </li>
                  ))}
                </ul>
              </div>
            ) : (
              <div className="banner info">No shortage or missing-input issues for this month. Monthly feasibility is still not daily feasibility.</div>
            )}
            <div className="grid">
              <div className="metric"><span>Planned gross</span><strong>{qty(result.totals.plannedGross)}</strong></div>
              <div className="metric"><span>Required gross</span><strong>{qty(result.totals.requiredGross)}</strong></div>
              <div className="metric"><span>Operations ready</span><strong>{result.checks.operationsReady ? "Yes" : "NOT READY"}</strong></div>
              <div className="metric"><span>Labour hours</span><strong>{qty(labourHours)}</strong></div>
              <div className="metric"><span>Materials short</span><strong>{result.totals.shortageMaterials}</strong></div>
            </div>
            <table>
              <thead>
                <tr>
                  <th>Product</th><th>Pool</th><th>Source</th><th>Gross</th><th>Defects</th><th>Sellable</th><th>Approved demand</th><th>Required gross</th><th>Sold</th><th>Disposal</th><th>Shortage</th><th>Daily feasibility</th><th>Status</th>
                </tr>
              </thead>
              <tbody>
                {result.production.map((row) => (
                  <tr key={row.grain}>
                    <td>{row.productName}</td>
                    <td>{row.supplyPoolId}</td>
                    <td>{row.productionPlanIds.join(", ") || "No production line"}</td>
                    <td className="calc-cell">{qty(row.plannedGrossQty)}</td>
                    <td className="calc-cell">{qty(row.normalDefects)}</td>
                    <td className="calc-cell">{qty(row.sellableQty)}</td>
                    <td className="calc-cell">{qty(row.approvedDemand)}</td>
                    <td className="calc-cell">{qty(row.requiredGrossQty)}</td>
                    <td className="calc-cell">{qty(row.soldQty)}</td>
                    <td className="calc-cell">{qty(row.disposalQty)}</td>
                    <td className="calc-cell">{qty(row.shortageQty)}</td>
                    <td>{row.dailyFeasibility}</td>
                    <td>{row.validation}{row.messages.length ? ` — ${row.messages.join(" ")}` : ""}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <strong>Required materials and procurement shortages</strong>
            <p className="muted">Live material quantities. Open <a href="/procurement">Procurement Planning</a> to change purchases. A missing purchase plan is not a confirmed zero.</p>
            <table>
              <thead><tr><th>Material</th><th>Required</th><th>Receipts</th><th>Shortage</th><th>Procurement status</th><th>Fix</th></tr></thead>
              <tbody>
                {result.materials.map((row) => (
                  <tr key={`${row.materialId}-${row.monthIndex}`}>
                    <td>{row.materialName}</td>
                    <td className="calc-cell">{qty(row.requiredQty)}</td>
                    <td className="calc-cell">{qty(row.receiptQty)}</td>
                    <td className="calc-cell">{qty(row.shortageQty)}</td>
                    <td>{row.procurementStatus}</td>
                    <td><a href={`/procurement?record=${encodeURIComponent(row.materialId)}`}>Procurement</a></td>
                  </tr>
                ))}
              </tbody>
            </table>
            {shortages.length ? <p className="issue">{shortages.length} material shortage{shortages.length === 1 ? "" : "s"} need a procurement or production fix.</p> : null}
            <strong>Labour hours</strong>
            <p className="muted">Live paid hours from the shift plan. Open <a href="/workforce">Workforce Plan</a> to change hours, employees or repetitions.</p>
            <table>
              <thead><tr><th>Shift</th><th>Hours</th><th>Loaded payroll</th><th>Classification</th><th>Fix</th></tr></thead>
              <tbody>
                {result.labour.map((row) => (
                  <tr key={row.shiftPlanId}>
                    <td>{row.shiftPlanId}</td>
                    <td className="calc-cell">{qty(row.hours)}</td>
                    <td className="calc-cell">{money(row.loadedPayroll)}</td>
                    <td>{row.classification}</td>
                    <td><a href={`/workforce?record=${encodeURIComponent(row.shiftPlanId)}`}>Workforce</a></td>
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
