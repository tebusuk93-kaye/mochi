"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { computeOperationalEconomics } from "@/lib/engine/operational";
import { margin, money, qty } from "@/lib/format";

export default function Page() {
  const { workspace } = useWorkspace();
  const scenarios = [...new Set((workspace?.model.tables["Category Master"]?.records ?? [])
    .filter((row) => row.fields.Category === "Scenario")
    .map((row) => String(row.fields["Allowed Value"] ?? "")))].filter(Boolean);
  const defaultScenario = String(workspace?.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO")?.fields.Value ?? "Base");
  const [kind, setKind] = useState<"product" | "sku" | "channel" | "activity">("channel");
  const [scenario, setScenario] = useState("");
  const [month, setMonth] = useState("");
  const [channelId, setChannelId] = useState("");
  const [activityId, setActivityId] = useState("");
  const result = useMemo(() => {
    if (!workspace) return null;
    return computeOperationalEconomics(workspace.model, {
      scenario: scenario || defaultScenario,
      monthIndex: month ? Number(month) : null,
    });
  }, [workspace, scenario, defaultScenario, month]);

  const rows = (kind === "product" ? result?.products : kind === "sku" ? result?.skus : kind === "activity" ? result?.activities : result?.channels) ?? [];
  const filtered = rows.filter((row) => {
    if (kind === "channel" && channelId && row.id !== channelId) return false;
    if (kind === "activity" && activityId && row.id !== activityId) return false;
    return true;
  });

  return (
    <NeedWorkbook>
      <h1>Channel and Activity Profitability</h1>
      <p className="lede">Forecast commercial results. Contribution margin is not gross profit and is not net income. Shared fixed costs use the analysis window unless a forecast month is selected. Company contribution margin is shown separately from sales-line contribution.</p>
      <section className="card">
        <div className="form-grid">
          <div className="field">
            <label>View</label>
            <select value={kind} onChange={(event) => setKind(event.target.value as typeof kind)}>
              <option value="product">Physical product</option>
              <option value="sku">Selling SKU</option>
              <option value="channel">Channel</option>
              <option value="activity">Activity</option>
            </select>
          </div>
          <div className="field">
            <label>Scenario</label>
            <select value={scenario || defaultScenario} onChange={(event) => setScenario(event.target.value)}>
              {scenarios.map((item) => <option key={item} value={item}>{item}</option>)}
            </select>
          </div>
          <div className="field">
            <label>Forecast month</label>
            <input type="number" min={1} placeholder="Analysis window" value={month} onChange={(event) => setMonth(event.target.value)} />
          </div>
          <div className="field">
            <label>Channel</label>
            <select value={channelId} onChange={(event) => setChannelId(event.target.value)}>
              <option value="">All channels</option>
              {(workspace?.model.tables["Sales Channel Master"]?.records ?? []).map((row) => (
                <option key={String(row.fields["Channel ID"])} value={String(row.fields["Channel ID"])}>{String(row.fields["Channel Name"] ?? row.fields["Channel ID"])}</option>
              ))}
            </select>
          </div>
          <div className="field">
            <label>Activity</label>
            <select value={activityId} onChange={(event) => setActivityId(event.target.value)}>
              <option value="">All activities</option>
              {(workspace?.model.tables["Activity Master"]?.records ?? []).map((row) => (
                <option key={String(row.fields["Activity ID"])} value={String(row.fields["Activity ID"])}>{String(row.fields["Activity Name"] ?? row.fields["Activity ID"])}</option>
              ))}
            </select>
          </div>
        </div>
        {result ? (
          <>
            <div className="grid" style={{ marginTop: 12 }}>
              <div className="metric"><span>Draft revenue</span><strong>{money(result.totals.draftRevenue)}</strong></div>
              <div className="metric"><span>Validated revenue</span><strong>{money(result.totals.validatedRevenue)}</strong></div>
              <div className="metric"><span>Company gross profit</span><strong>{money(result.totals.companyGrossProfit)}</strong></div>
              <div className="metric"><span>Company contribution margin</span><strong>{money(result.totals.companyContributionMargin)}</strong></div>
              <div className="metric"><span>Sales-line contribution</span><strong>{money(result.totals.salesLineContribution)}</strong></div>
              <div className="metric"><span>Shared fixed-cost pool</span><strong>{money(result.totals.sharedPool)}</strong></div>
            </div>
            <p className="muted">Draft revenue is not validated revenue. Company contribution margin is not net income. Sales-line contribution does not deduct the variable cost of disposed units.</p>
            <table>
              <thead>
                <tr>
                  <th>Name</th><th>Sales qty</th><th>Revenue</th><th>Sold manufacturing</th><th>Sale packaging</th><th>Contribution</th><th>Contribution margin</th><th>After direct fixed</th><th>Allocated shared</th><th>Fully allocated</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((row) => (
                  <tr key={row.id}>
                    <td>{row.name}</td>
                    <td className="calc-cell">{qty(row.salesQty)}</td>
                    <td className="calc-cell">{money(row.revenue)}</td>
                    <td className="calc-cell">{money(row.soldManufacturingCost)}</td>
                    <td className="calc-cell">{money(row.salePackaging)}</td>
                    <td className="calc-cell">{money(row.contribution)}</td>
                    <td className="calc-cell">{margin(row.contributionMargin)}</td>
                    <td className="calc-cell">{money(row.contributionAfterDirectFixed)}</td>
                    <td className="calc-cell">{money(row.allocatedShared)}</td>
                    <td className="calc-cell">{money(row.fullyAllocated)}</td>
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
