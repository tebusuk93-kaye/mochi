"use client";

import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
import { useWorkspace } from "@/components/WorkspaceProvider";

export default function Page() {
  const { workspace, engine, updateRecord } = useWorkspace();
  const assumption = workspace?.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO");
  const scenarios = [...new Set((workspace?.model.tables["Category Master"]?.records ?? [])
    .filter((row) => row.fields.Category === "Scenario")
    .map((row) => String(row.fields["Allowed Value"] ?? "")))].filter(Boolean);

  return (
    <NeedWorkbook>
      <h1>Scenario Simulator</h1>
      <p className="lede">Change the active scenario or scenario-tagged inputs. Product Economics recalculates standard costs for the selected scenario. Company statement totals still require a fresh Excel snapshot.</p>
      {engine ? <div className={`banner ${engine.snapshotUsable ? "info" : "warn"}`}>{engine.snapshotLabel}</div> : null}
      <section className="card">
        <div className="field" style={{ maxWidth: 280 }}>
          <label>Active scenario</label>
          <select
            value={String(assumption?.fields.Value ?? "")}
            onChange={(event) => {
              if (assumption) void updateRecord("Assumptions", assumption.excelRow, "Value", event.target.value);
            }}
          >
            {scenarios.map((scenario) => <option key={scenario} value={scenario}>{scenario}</option>)}
          </select>
        </div>
        <p className="muted">Imported snapshot scenario: {String(workspace?.snapshot?.selectedScenario ?? "—")}. Standard product costs recalculate immediately. Statement totals stay hidden until the workbook is exported and recalculated.</p>
        {engine?.snapshotUsable ? (
          <div className="grid">
            <div className="metric"><span>Revenue</span><strong>{String(workspace?.snapshot?.scenarioSummary["Revenue (full horizon)"] ?? "—")}</strong></div>
            <div className="metric"><span>Net income</span><strong>{String(workspace?.snapshot?.scenarioSummary["Net Income (full horizon)"] ?? "—")}</strong></div>
            <div className="metric"><span>Closing cash</span><strong>{String(workspace?.snapshot?.scenarioSummary["Closing Cash (full horizon)"] ?? "—")}</strong></div>
          </div>
        ) : (
          <div className="banner warn">Scenario results are unavailable while the snapshot is stale.</div>
        )}
      </section>
      <RecordTable sheet="Assumption Overrides" title="Scenario assumption overrides" />
    </NeedWorkbook>
  );
}
