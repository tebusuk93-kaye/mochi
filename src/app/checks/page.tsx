"use client";

import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";

export default function Page() {
  const { workspace, engine } = useWorkspace();
  const checks = workspace?.snapshot?.tables["Model Checks"]?.rows ?? [];
  return (
    <NeedWorkbook>
      <h1>Model Checks</h1>
      <p className="lede">Application input checks run locally. Excel Model Checks and the 17 DEMO regression assertions remain imported snapshot references. Live operational assertions are calculated independently. Microsoft Excel recalculation is not evaluated here. Full financial parity is not declared.</p>
      <section className="card">
        <strong>Application input checks</strong>
        {engine?.inputChecks.length ? (
          <ul>{engine.inputChecks.map((check) => <li key={check.id}>{check.message}</li>)}</ul>
        ) : <p className="muted">No local input-check failures.</p>}
      </section>
      <section className="card">
        <strong>Imported Model Checks snapshot</strong>
        {engine?.snapshotUsable ? (
          <table>
            <thead><tr><th>Check</th><th>Description</th><th>Status</th><th>Severity</th></tr></thead>
            <tbody>
              {checks.filter((row) => row["Check ID"]).map((row, index) => (
                <tr key={index}>
                  <td>{String(row["Check ID"] ?? "")}</td>
                  <td>{String(row["Description"] ?? "")}</td>
                  <td className="calc-cell">{String(row["Status"] ?? "")}</td>
                  <td>{String(row["Severity"] ?? "")}</td>
                </tr>
              ))}
            </tbody>
          </table>
        ) : <p className="muted">Snapshot checks are hidden while inputs are stale.</p>}
      </section>
      <section className="card">
        <strong>17 financial regression assertions</strong>
        <p className="muted">REG-01, REG-02, REG-03, REG-10, REG-11, REG-12, REG-13 and REG-17 are live operational checks. REG-14, REG-15 and REG-16 are live standard-cost checks. REG-04 through REG-09 remain Excel reference tests because statements and cash flow are not live. Full financial parity is not declared.</p>
        {engine?.operational ? (
          <p className="muted">Daily feasibility: {engine.operational.checks.dailyFeasibility}. Monthly pools: {engine.operational.checks.monthlyPoolCount}. Company Month 1 contribution margin {engine.operational.monthly.find((row) => row.monthIndex === 1)?.companyContributionMargin ?? "Unavailable"} is not net income.</p>
        ) : null}
        <table>
          <thead><tr><th>ID</th><th>Assertion</th><th>Expected</th><th>Live actual</th><th>Imported actual</th><th>Imported status</th><th>App</th></tr></thead>
          <tbody>
            {engine?.referenceAssertions.map((row) => (
              <tr key={row.id}>
                <td>{row.id}</td>
                <td>{row.assertion}</td>
                <td>{row.expected}</td>
                <td className="calc-cell">{row.liveActual ?? "—"}</td>
                <td className="calc-cell">{engine.snapshotUsable ? String(row.importedActual ?? "—") : "stale"}</td>
                <td className="calc-cell">{engine.snapshotUsable ? String(row.importedStatus ?? "—") : "stale"}</td>
                <td>{row.appStatus}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </section>
    </NeedWorkbook>
  );
}
