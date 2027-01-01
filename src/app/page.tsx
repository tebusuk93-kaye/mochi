"use client";

import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";

function money(value: unknown) {
  if (typeof value !== "number") return value == null || value === "" ? "—" : String(value);
  return value.toLocaleString("en-CA", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

export default function DashboardPage() {
  const { workspace, engine } = useWorkspace();
  return (
    <NeedWorkbook>
      <h1>Executive Dashboard</h1>
      <p className="lede">Company statement figures still come from the imported workbook snapshot. Live operational economics are on Production Planning, Procurement Planning, Product Economics and Channel and Activity Profitability. Company contribution margin is not net income.</p>
      {engine ? <div className={`banner ${engine.snapshotUsable ? "info" : "warn"}`}>{engine.snapshotLabel}</div> : null}
      <div className="banner info">{engine?.live.reason}</div>
      <div className="grid">
        <div className="metric"><span>Overall readiness</span><strong>{engine?.snapshotUsable ? String(workspace?.snapshot?.readiness["Overall Readiness"] ?? "—") : "Unavailable"}</strong></div>
        <div className="metric"><span>Selected scenario</span><strong>{engine?.snapshotUsable ? String(workspace?.snapshot?.scenarioSummary["Selected Scenario"] ?? "—") : "Unavailable"}</strong></div>
        <div className="metric"><span>Revenue</span><strong>{engine?.snapshotUsable ? money(workspace?.snapshot?.scenarioSummary["Revenue (full horizon)"]) : "Unavailable"}</strong></div>
        <div className="metric"><span>COGS</span><strong>{engine?.snapshotUsable ? money(workspace?.snapshot?.scenarioSummary["COGS (full horizon)"]) : "Unavailable"}</strong></div>
        <div className="metric"><span>Net income</span><strong>{engine?.snapshotUsable ? money(workspace?.snapshot?.scenarioSummary["Net Income (full horizon)"]) : "Unavailable"}</strong></div>
        <div className="metric"><span>Closing cash</span><strong>{engine?.snapshotUsable ? money(workspace?.snapshot?.scenarioSummary["Closing Cash (full horizon)"]) : "Unavailable"}</strong></div>
      </div>
      <div className="card" style={{ marginTop: 16 }}>
        <strong>Plan counts</strong>
        <div className="grid" style={{ marginTop: 12 }}>
          {["Sales Plan", "Production Plan", "Shift Plan", "Purchase Plan", "Ingredients Master", "Selling SKU Master"].map((sheet) => (
            <div className="metric" key={sheet}>
              <span>{sheet}</span>
              <strong>{workspace?.model.tables[sheet]?.records.length ?? 0}</strong>
            </div>
          ))}
        </div>
      </div>
    </NeedWorkbook>
  );
}
