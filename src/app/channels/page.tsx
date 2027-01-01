"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { computeOperationalEconomics, type ProfitabilityRow } from "@/lib/engine/operational";
import { margin, money, qty } from "@/lib/format";

function sum(rows: ProfitabilityRow[], key: keyof ProfitabilityRow) {
  return rows.reduce((total, row) => total + (typeof row[key] === "number" ? row[key] as number : 0), 0);
}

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
  const filterActive = (kind === "channel" && Boolean(channelId)) || (kind === "activity" && Boolean(activityId));
  const scopeLabel = filterActive
    ? `${kind} ${filtered[0]?.name ?? "selection"}`
    : month
      ? `Month ${month}`
      : "Analysis window";
  const windowGp = result?.totals.companyGrossProfit ?? null;
  const month1Gp = result?.monthly.find((row) => row.monthIndex === 1)?.grossProfit ?? null;

  return (
    <NeedWorkbook>
      <h1>Channel and Activity Profitability</h1>
      <p className="lede">Forecast commercial results. Contribution margin is not gross profit and is not net income. Shared fixed costs use the analysis window unless a forecast month is selected. Company contribution margin is shown separately from sales-line contribution. Product revenue is held at SKU level.</p>
      <section className="card">
        <div className="form-grid">
          <div className="field">
            <label>View</label>
            <select value={kind} onChange={(event) => {
              setKind(event.target.value as typeof kind);
              setChannelId("");
              setActivityId("");
            }}>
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
            <p className="muted">Headline scope: {scopeLabel}. Draft revenue is not validated revenue. Company contribution margin is not net income. Sales-line contribution does not deduct the variable cost of disposed units.</p>
            {kind === "product" ? (
              <div className="grid" style={{ marginTop: 12 }}>
                <div className="metric"><span>Sold qty, {scopeLabel}</span><strong>{qty(sum(filtered, "soldQty"))}</strong></div>
                <div className="metric"><span>Sellable qty, {scopeLabel}</span><strong>{qty(sum(filtered, "sellableQty"))}</strong></div>
                <div className="metric"><span>Allocated manufacturing cost, {scopeLabel}</span><strong>{money(sum(filtered, "allocatedManufacturingCost"))}</strong></div>
                <div className="metric"><span>Product revenue and contribution</span><strong>SKU view</strong></div>
              </div>
            ) : filterActive ? (
              <div className="grid" style={{ marginTop: 12 }}>
                <div className="metric"><span>Revenue, {scopeLabel}</span><strong>{money(sum(filtered, "revenue"))}</strong></div>
                <div className="metric"><span>Contribution, {scopeLabel}</span><strong>{money(sum(filtered, "contribution"))}</strong></div>
                <div className="metric"><span>Contribution margin, {scopeLabel}</span><strong>{margin(sum(filtered, "revenue") === 0 ? "N/A" : sum(filtered, "contribution") / sum(filtered, "revenue"))}</strong></div>
                <div className="metric"><span>Selling and packaging, {scopeLabel}</span><strong>{money(sum(filtered, "sellingAndPackaging"))}</strong></div>
                <div className="metric"><span>Direct fixed, {scopeLabel}</span><strong>{money(sum(filtered, "activityFixed"))}</strong></div>
                <div className="metric"><span>Fully allocated, {scopeLabel}</span><strong>{money(sum(filtered, "fullyAllocated"))}</strong></div>
              </div>
            ) : (
              <div className="grid" style={{ marginTop: 12 }}>
                <div className="metric"><span>Draft revenue, {scopeLabel}</span><strong>{money(result.totals.draftRevenue)}</strong></div>
                <div className="metric"><span>Validated revenue, {scopeLabel}</span><strong>{money(result.totals.validatedRevenue)}</strong></div>
                <div className="metric"><span>{result.totals.analysisWindow ? "Analysis-window company gross profit" : "Month company gross profit"}</span><strong>{money(windowGp)}</strong></div>
                <div className="metric"><span>Company contribution margin, {scopeLabel}</span><strong>{money(result.totals.companyContributionMargin)}</strong></div>
                <div className="metric"><span>Sales-line contribution, {scopeLabel}</span><strong>{money(result.totals.salesLineContribution)}</strong></div>
                <div className="metric"><span>Shared fixed-cost pool, {scopeLabel}</span><strong>{money(result.totals.sharedPool)}</strong></div>
              </div>
            )}
            {kind !== "product" && !filterActive && result.totals.analysisWindow ? (
              <p className="muted">Analysis-window company gross profit {money(windowGp)} is not Month 1 company gross profit {money(month1Gp)}. DEMO window GP includes Month 1 GP 86 minus Month 2 and Month 3 unallocated FOH 60 + 60.</p>
            ) : null}
            {kind === "product" ? (
              <>
                <p className="muted">Excel Product Profitability reports volumes, allocated manufacturing cost and forecast unit cost. Revenue, contribution and margin stay on the SKU view because they are held at SKU level.</p>
                <table>
                  <thead>
                    <tr>
                      <th>Product</th><th>Gross qty</th><th>Sellable qty</th><th>Sold qty</th><th>Disposal qty</th><th>Allocated manufacturing cost</th><th>Forecast unit cost</th><th>Sold manufacturing</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filtered.map((row) => (
                      <tr key={row.id}>
                        <td>{row.name}</td>
                        <td className="calc-cell">{qty(row.grossQty)}</td>
                        <td className="calc-cell">{qty(row.sellableQty)}</td>
                        <td className="calc-cell">{qty(row.soldQty)}</td>
                        <td className="calc-cell">{qty(row.disposalQty)}</td>
                        <td className="calc-cell">{money(row.allocatedManufacturingCost)}</td>
                        <td className="calc-cell">{money(row.forecastUnitCost)}</td>
                        <td className="calc-cell">{money(row.soldManufacturingCost)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </>
            ) : (
              <table>
                <thead>
                  <tr>
                    <th>Name</th><th>Sales qty</th><th>Revenue</th><th>Sold manufacturing</th><th>Sale packaging</th><th>Processing fees</th><th>Selling and packaging</th><th>Contribution</th><th>Contribution margin</th><th>Direct fixed</th><th>After direct fixed</th><th>Allocated shared</th><th>Fully allocated</th>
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
                      <td className="calc-cell">{money(row.processingFees)}</td>
                      <td className="calc-cell">{money(row.sellingAndPackaging)}</td>
                      <td className="calc-cell">{money(row.contribution)}</td>
                      <td className="calc-cell">{margin(row.contributionMargin)}</td>
                      <td className="calc-cell">{money(row.activityFixed)}</td>
                      <td className="calc-cell">{money(row.contributionAfterDirectFixed)}</td>
                      <td className="calc-cell">{money(row.allocatedShared)}</td>
                      <td className="calc-cell">{money(row.fullyAllocated)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </>
        ) : null}
      </section>
    </NeedWorkbook>
  );
}
