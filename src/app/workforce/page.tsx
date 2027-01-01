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
      <h1>Workforce Plan</h1>
      <p className="lede">Paid shifts. A blank product on a session shift is shared across that session. Manufacturing payroll is allocated by gross output. Selling and administrative payroll is not manufacturing labour.</p>
      <RecordTable sheet="Shift Plan" title="Shifts" columns={["Shift Plan ID", "Scenario ID", "Forecast Month", "Shift Date", "Production Session ID", "Supply Pool ID", "Activity ID", "Physical Product ID", "Labour Role ID", "Employees", "Paid Hours per Employee", "Repetitions", "Wage Override", "Burden Override", "Classification Override", "Payment Lag Override", "Status"]} />
      <section className="card">
        <div className="field" style={{ maxWidth: 220 }}>
          <label>Forecast month</label>
          <input type="number" min={1} value={month} onChange={(event) => setMonth(event.target.value)} />
        </div>
        {result ? (
          <>
            <div className="grid">
              <div className="metric"><span>Manufacturing payroll</span><strong>{money(result.monthly.find((row) => row.monthIndex === Number(month))?.payroll)}</strong></div>
              <div className="metric"><span>Unallocated payroll</span><strong>{money(result.monthly.find((row) => row.monthIndex === Number(month))?.unallocatedPayroll)}</strong></div>
            </div>
            <table>
              <thead><tr><th>Shift</th><th>Hours</th><th>Loaded payroll</th><th>Allocated</th><th>Unallocated</th><th>Classification</th></tr></thead>
              <tbody>
                {result.labour.map((row) => (
                  <tr key={row.shiftPlanId}>
                    <td>{row.shiftPlanId}</td>
                    <td className="calc-cell">{qty(row.hours)}</td>
                    <td className="calc-cell">{money(row.loadedPayroll)}</td>
                    <td className="calc-cell">{money(row.allocated)}</td>
                    <td className="calc-cell">{money(row.unallocated)}</td>
                    <td>{row.classification}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <strong>Manufacturing overhead</strong>
            <table>
              <thead><tr><th>Cost pool</th><th>Actual driver</th><th>VOH incurred</th><th>FOH incurred</th><th>Allocated FOH</th><th>Unallocated FOH</th></tr></thead>
              <tbody>
                {result.overhead.map((row) => (
                  <tr key={`${row.costPoolId}-${row.monthIndex}`}>
                    <td>{row.costPoolId}</td>
                    <td className="calc-cell">{qty(row.actualDriver)}</td>
                    <td className="calc-cell">{money(row.vohIncurred)}</td>
                    <td className="calc-cell">{money(row.fohIncurred)}</td>
                    <td className="calc-cell">{money(row.allocated)}</td>
                    <td className="calc-cell">{money(row.unallocated)}</td>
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
