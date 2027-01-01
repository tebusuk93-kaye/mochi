"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { channelEconomics, computeStandardCosting, simulatePrice } from "@/lib/engine/standardCost";
import { computeOperationalEconomics } from "@/lib/engine/operational";
import { DATA_TABLE_BY_SHEET } from "@/lib/excel/mapping";
import { nextExcelRow, suggestId } from "@/lib/ids";

function money(value: number | null | undefined) {
  if (value === null || value === undefined) return "Unavailable";
  return value.toLocaleString("en-CA", { minimumFractionDigits: 2, maximumFractionDigits: 4 });
}

function margin(value: number | null | "N/A" | undefined) {
  if (value === "N/A") return "N/A";
  if (value === null || value === undefined) return "Unavailable";
  return `${(value * 100).toFixed(2)}%`;
}

export default function Page() {
  const { workspace, addRecord, updateRecord } = useWorkspace();
  const model = workspace?.model;
  const scenarios = [...new Set((model?.tables["Category Master"]?.records ?? [])
    .filter((row) => row.fields.Category === "Scenario")
    .map((row) => String(row.fields["Allowed Value"] ?? "")))].filter(Boolean);
  const channels = model?.tables["Sales Channel Master"]?.records ?? [];
  const defaultScenario = String(model?.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO")?.fields.Value ?? "Base");
  const defaultAsOf = String(model?.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-ASOF")?.fields.Value ?? "");
  const [kind, setKind] = useState<"product" | "sku">("sku");
  const [selectedId, setSelectedId] = useState("SKU-STRAWBERRY-SINGLE");
  const [channelId, setChannelId] = useState("CH-RETAIL");
  const [asOf, setAsOf] = useState("");
  const [scenario, setScenario] = useState("");
  const [trialPrice, setTrialPrice] = useState("");
  const [targetMargin, setTargetMargin] = useState("");
  const [saveNote, setSaveNote] = useState("");

  const costing = useMemo(() => {
    if (!model) return null;
    return computeStandardCosting(model, {
      asOf: asOf || defaultAsOf || null,
      scenario: scenario || defaultScenario,
    });
  }, [model, asOf, defaultAsOf, scenario, defaultScenario]);
  const operational = useMemo(() => model ? computeOperationalEconomics(model, { scenario: scenario || defaultScenario, monthIndex: 1 }) : null, [model, scenario, defaultScenario]);

  const products = costing?.products ?? [];
  const skus = costing?.skus ?? [];
  const product = products.find((row) => row.productId === selectedId) ?? products[0];
  const sku = skus.find((row) => row.skuId === selectedId) ?? skus[0];
  const activeSkuId = kind === "sku" ? sku?.skuId : skus.find((row) => row.components.some((item) => item.productId === product?.productId))?.skuId;
  const channel = model && costing && activeSkuId ? channelEconomics(model, costing, activeSkuId, channelId) : null;
  const trial = trialPrice.trim() === "" ? null : Number(trialPrice);
  const target = targetMargin.trim() === "" ? null : Number(targetMargin) / 100;
  const simulation = simulatePrice(sku?.standardSkuCost ?? null, trial !== null && Number.isFinite(trial) ? trial : null, target !== null && Number.isFinite(target) ? target : null);

  return (
    <NeedWorkbook>
      <h1>Product Economics</h1>
      <p className="lede">Live standard product costing is the Phase 2A comparator. Forecast unit cost, selling price, gross profit per unit and forecast sales contribution are shown separately. Standard cost is not labelled as actual or forecast. Contribution margin is not net income.</p>
      <section className="card">
        <div className="form-grid">
          <div className="field">
            <label>View</label>
            <select value={kind} onChange={(event) => {
              const next = event.target.value as "product" | "sku";
              setKind(next);
              setSelectedId(next === "sku" ? (skus[0]?.skuId ?? "") : (products[0]?.productId ?? ""));
            }}>
              <option value="sku">Selling SKU</option>
              <option value="product">Physical product</option>
            </select>
          </div>
          <div className="field">
            <label>{kind === "sku" ? "Selling SKU" : "Physical product"}</label>
            <select value={kind === "sku" ? (sku?.skuId ?? "") : (product?.productId ?? "")} onChange={(event) => setSelectedId(event.target.value)}>
              {(kind === "sku" ? skus : products).map((row) => (
                <option key={"skuId" in row ? row.skuId : row.productId} value={"skuId" in row ? row.skuId : row.productId}>
                  {"skuName" in row ? row.skuName : row.productName}
                </option>
              ))}
            </select>
          </div>
          <div className="field">
            <label>Sales channel</label>
            <select value={channelId} onChange={(event) => setChannelId(event.target.value)}>
              {channels.map((row) => (
                <option key={String(row.fields["Channel ID"])} value={String(row.fields["Channel ID"])}>{String(row.fields["Channel Name"] ?? row.fields["Channel ID"])}</option>
              ))}
            </select>
          </div>
          <div className="field">
            <label>Costing date</label>
            <input type="date" value={asOf || defaultAsOf} onChange={(event) => setAsOf(event.target.value)} />
          </div>
          <div className="field">
            <label>Scenario</label>
            <select value={scenario || defaultScenario} onChange={(event) => setScenario(event.target.value)}>
              {scenarios.map((item) => <option key={item} value={item}>{item}</option>)}
            </select>
          </div>
        </div>
        <p className="muted">Costing date and scenario on this page recalculate the view. They do not change committed assumptions until you edit Assumptions.</p>
      </section>

      {kind === "product" && product ? (
        <section className="card">
          <strong>{product.productName}</strong>
          <p className="muted">Physical product {product.productId}. Recipe version {product.versionId ?? "unavailable"}.</p>
          {product.status !== "OK" ? <IssueList issues={product.issues} /> : (
            <div className="grid">
              <Metric label="Standard materials / gross unit" value={money(product.standardDm)} />
              <Metric label="Standard labour / gross unit" value={money(product.standardDl)} />
              <Metric label="Standard overhead / gross unit" value={money((product.standardVoh ?? 0) + (product.standardFoh ?? 0))} />
              <Metric label="Production packaging / sellable unit" value={money(product.packagingPerSellable)} />
              <Metric label="Standard cost / sellable unit" value={money(product.standardCostPerSellable)} />
              <Metric label="Sale packaging / unit sold" value={money(product.salePackagingPerUnit)} />
            </div>
          )}
          {channel ? (
            <div className="grid" style={{ marginTop: 12 }}>
              <Metric label="Related SKU channel price" value={channel.status === "OK" ? money(channel.netPrice) : "Unavailable"} />
              <Metric label="Standard gross profit / unit" value={channel.status === "OK" ? money(channel.grossProfit) : "Unavailable"} />
              <Metric label="Standard gross margin" value={channel.status === "OK" ? margin(channel.grossMargin) : "Unavailable"} />
            </div>
          ) : null}
          {channel && channel.status !== "OK" ? <IssueList issues={channel.issues} /> : null}
          <TraceTable traces={product.traces} />
        </section>
      ) : null}

      {kind === "sku" && sku ? (
        <section className="card">
          <strong>{sku.skuName}</strong>
          <p className="muted">{sku.skuType ?? "SKU"} {sku.skuId}. Standard SKU cost is the sum of physical sellable costs and sale packaging.</p>
          {sku.status !== "OK" ? <IssueList issues={sku.issues} /> : (
            <div className="grid">
              <Metric label="Standard SKU cost" value={money(sku.standardSkuCost)} />
              <Metric label="Component cost" value={money(sku.componentCost)} />
              <Metric label="Sale packaging" value={money(sku.salePackagingCost)} />
              <Metric label="Channel net price" value={channel?.status === "OK" ? money(channel.netPrice) : "Unavailable"} />
              <Metric label="Standard gross profit / unit" value={channel?.status === "OK" ? money(channel.grossProfit) : "Unavailable"} />
              <Metric label="Standard gross margin" value={channel?.status === "OK" ? margin(channel.grossMargin) : "Unavailable"} />
            </div>
          )}
          {channel && channel.status !== "OK" ? <IssueList issues={channel.issues} /> : null}
          <table>
            <thead><tr><th>Physical product</th><th>Qty</th><th>Standard sellable cost</th><th>Extended cost</th></tr></thead>
            <tbody>
              {sku.components.map((row) => (
                <tr key={row.productId}>
                  <td><a href={`/products?record=${encodeURIComponent(row.productId)}`}>{row.productName}</a></td>
                  <td className="calc-cell">{row.qty ?? "Unavailable"}</td>
                  <td className="calc-cell">{money(row.unitCost)}</td>
                  <td className="calc-cell">{money(row.extendedCost)}</td>
                </tr>
              ))}
            </tbody>
          </table>
          {sku.components.map((component) => {
            const productCost = products.find((row) => row.productId === component.productId);
            if (!productCost) return null;
            return (
              <div key={component.productId} style={{ marginTop: 16 }}>
                <strong>{productCost.productName} standard cost breakdown</strong>
                {productCost.status !== "OK" ? <IssueList issues={productCost.issues} /> : (
                  <div className="grid" style={{ marginTop: 8 }}>
                    <Metric label="Standard materials / gross unit" value={money(productCost.standardDm)} />
                    <Metric label="Standard labour / gross unit" value={money(productCost.standardDl)} />
                    <Metric label="Standard VOH / gross unit" value={money(productCost.standardVoh)} />
                    <Metric label="Standard FOH / gross unit" value={money(productCost.standardFoh)} />
                    <Metric label="Production packaging / sellable unit" value={money(productCost.packagingPerSellable)} />
                    <Metric label="Sale packaging / unit sold" value={money(productCost.salePackagingPerUnit)} />
                  </div>
                )}
                <TraceTable traces={productCost.traces} />
              </div>
            );
          })}
          <TraceTable traces={sku.traces} />
        </section>
      ) : null}

      <section className="card">
        <strong>Standard versus forecast, Month 1</strong>
        <p className="muted">Forecast unit cost uses planned purchases, inventory issue rates, shifts and overhead. Differences from standard cost are labelled; they are not actual costs. Forecast sales contribution is a SKU sales-line result. A physical product does not inherit the first single-product SKU line.</p>
        <table>
          <thead>
            <tr><th>Product</th><th>Standard sellable cost</th><th>Forecast unit cost</th><th>Difference</th><th>Forecast materials</th><th>Forecast labour</th><th>Forecast overhead</th><th>Forecast production packaging</th></tr>
          </thead>
          <tbody>
            {(operational?.forecastCosts ?? []).map((row) => {
              const standard = costing?.products.find((item) => item.productId === row.productId);
              return (
                <tr key={row.operationalKeyId}>
                  <td>{row.productName}</td>
                  <td className="calc-cell">{money(standard?.standardCostPerSellable)}</td>
                  <td className="calc-cell">{money(row.costPerSellable)}</td>
                  <td className="calc-cell">{standard?.standardCostPerSellable !== null && standard?.standardCostPerSellable !== undefined && row.costPerSellable !== null ? money(row.costPerSellable - standard.standardCostPerSellable) : "Unavailable"}</td>
                  <td className="calc-cell">{money(row.materialCost)}</td>
                  <td className="calc-cell">{money((row.directLabour ?? 0) + (row.indirectLabour ?? 0))}</td>
                  <td className="calc-cell">{money((row.variableOverhead ?? 0) + (row.fixedOverhead ?? 0))}</td>
                  <td className="calc-cell">{money(row.productionPackaging)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {(operational?.forecastCosts ?? []).map((row) => {
          const standard = costing?.products.find((item) => item.productId === row.productId);
          const plan = operational?.production.find((item) => item.operationalKeyId === row.operationalKeyId);
          const relatedSkuIds = [...new Set((model?.tables["SKU Composition"]?.records ?? [])
            .filter((item) => item.fields["Physical Product ID"] === row.productId && item.fields.Status === "Active")
            .map((item) => String(item.fields["Selling SKU ID"] ?? "")))].filter(Boolean);
          const relatedSales = (operational?.sales ?? []).filter((sale) => relatedSkuIds.includes(sale.skuId));
          return (
            <div key={`${row.operationalKeyId}-trace`} style={{ marginTop: 16 }}>
              <strong>{row.productName} forecast cost components</strong>
              <table>
                <thead><tr><th>Component</th><th>Standard / sellable</th><th>Forecast grain total</th><th>Forecast / sellable</th><th>Source</th></tr></thead>
                <tbody>
                  <tr>
                    <td>Materials</td>
                    <td className="calc-cell">{money(standard?.standardDm)}</td>
                    <td className="calc-cell">{money(row.materialCost)}</td>
                    <td className="calc-cell">{money(row.sellableQty > 0 && row.materialCost !== null ? row.materialCost / row.sellableQty : null)}</td>
                    <td><a href={`/recipes?record=${encodeURIComponent(plan?.recipeVersionId ?? row.productId)}`}>Recipe {plan?.recipeVersionId ?? row.productId}</a></td>
                  </tr>
                  <tr>
                    <td>Labour</td>
                    <td className="calc-cell">{money(standard?.standardDl)}</td>
                    <td className="calc-cell">{money((row.directLabour ?? 0) + (row.indirectLabour ?? 0))}</td>
                    <td className="calc-cell">{money(row.sellableQty > 0 ? ((row.directLabour ?? 0) + (row.indirectLabour ?? 0)) / row.sellableQty : null)}</td>
                    <td><a href="/workforce">Shift Plan</a></td>
                  </tr>
                  <tr>
                    <td>Overhead</td>
                    <td className="calc-cell">{money((standard?.standardVoh ?? 0) + (standard?.standardFoh ?? 0))}</td>
                    <td className="calc-cell">{money((row.variableOverhead ?? 0) + (row.fixedOverhead ?? 0))}</td>
                    <td className="calc-cell">{money(row.sellableQty > 0 ? ((row.variableOverhead ?? 0) + (row.fixedOverhead ?? 0)) / row.sellableQty : null)}</td>
                    <td><a href={`/labour?record=${encodeURIComponent(plan?.costPoolId ?? "")}`}>Cost pool {plan?.costPoolId ?? "unavailable"}</a></td>
                  </tr>
                  <tr>
                    <td>Production packaging</td>
                    <td className="calc-cell">{money(standard?.packagingPerSellable)}</td>
                    <td className="calc-cell">{money(row.productionPackaging)}</td>
                    <td className="calc-cell">{money(row.sellableQty > 0 && row.productionPackaging !== null ? row.productionPackaging / row.sellableQty : null)}</td>
                    <td><a href={`/products?record=${encodeURIComponent(row.productId)}`}>Product {row.productId}</a></td>
                  </tr>
                </tbody>
              </table>
              <p className="muted">Standard amounts are Phase 2A unit costs. Forecast grain totals and forecast per sellable unit explain the difference. They are not actual costs. Abnormal loss and unabsorbed cost stay outside the sellable unit cost.</p>
              <strong>{row.productName} related SKU sales contribution</strong>
              {relatedSales.length ? (
                <table>
                  <thead><tr><th>Sales line</th><th>SKU</th><th>Channel</th><th>Net price</th><th>Contribution</th></tr></thead>
                  <tbody>
                    {relatedSales.map((sale) => (
                      <tr key={sale.salesPlanId}>
                        <td><a href={`/sales?record=${encodeURIComponent(sale.salesPlanId)}`}>{sale.salesPlanId}</a></td>
                        <td>{sale.skuId} {sale.skuName}</td>
                        <td>{sale.channelId}</td>
                        <td className="calc-cell">{money(sale.netUnitPrice)}</td>
                        <td className="calc-cell">{money(sale.contribution)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : <p className="muted">No Month 1 SKU sales line uses this physical product. Product revenue and contribution stay on the SKU view.</p>}
            </div>
          );
        })}
      </section>

      <section className="card">
        <strong>Pricing simulator</strong>
        <p className="muted">Trial prices stay on this page. Committed channel prices change only when you save.</p>
        <div className="form-grid">
          <div className="field">
            <label>Trial selling price</label>
            <input type="text" value={trialPrice} onChange={(event) => setTrialPrice(event.target.value)} placeholder="Temporary price" />
          </div>
          <div className="field">
            <label>Target gross margin %</label>
            <input type="text" value={targetMargin} onChange={(event) => setTargetMargin(event.target.value)} placeholder="Temporary margin" />
          </div>
        </div>
        <div className="grid" style={{ marginTop: 12 }}>
          <Metric label="Trial gross profit" value={money(simulation.trialProfit)} />
          <Metric label="Trial gross margin" value={margin(simulation.trialMargin)} />
          <Metric label="Price for target margin" value={money(simulation.priceForTargetMargin)} />
        </div>
        <div className="toolbar" style={{ marginTop: 12 }}>
          <button className="btn" disabled={!workspace || !sku || simulation.trialProfit === null || trial === null} onClick={async () => {
            if (!workspace || !sku || trial === null || !Number.isFinite(trial)) return;
            const existing = workspace.model.tables["Channel Price Master"].records.find((row) =>
              row.fields["Selling SKU ID"] === sku.skuId &&
              row.fields["Channel ID"] === channelId &&
              row.fields["Scenario ID"] === (scenario || defaultScenario) &&
              row.fields.Status === "Active",
            );
            if (existing) {
              await updateRecord("Channel Price Master", existing.excelRow, "Default Price", trial);
            } else {
              const table = DATA_TABLE_BY_SHEET.get("Channel Price Master");
              const row = nextExcelRow(workspace.model, "Channel Price Master", table?.firstDataRow ?? 9, table?.lastDataRow ?? 68);
              await addRecord("Channel Price Master", {
                "Channel Price ID": suggestId(workspace.model, "Channel Price Master", "Channel Price ID"),
                "Selling SKU ID": sku.skuId,
                "Channel ID": channelId,
                "Default Price": trial,
                "Price Basis": "Tax Exclusive",
                "Tax Treatment ID": "TAX-EXEMPT",
                "Scenario ID": scenario || defaultScenario,
                "Effective From": asOf || defaultAsOf,
                "Effective To": null,
                Status: "Active",
                Notes: "Saved from pricing simulator",
              }, row);
            }
            setSaveNote("Saved the trial price as a channel price.");
          }}>Save trial price as channel price</button>
        </div>
        {saveNote ? <p className="muted">{saveNote}</p> : null}
      </section>
    </NeedWorkbook>
  );
}

function Metric({ label, value }: { label: string; value: string }) {
  return <div className="metric"><span>{label}</span><strong>{value}</strong></div>;
}

function IssueList({ issues }: { issues: { message: string; href?: string }[] }) {
  return (
    <div className="banner error">
      <strong>Missing or invalid inputs</strong>
      <ul>{issues.map((issue) => <li key={issue.message}>{issue.href ? <a href={issue.href}>{issue.message}</a> : issue.message}</li>)}</ul>
    </div>
  );
}

function TraceTable({ traces }: { traces: { label: string; amount: number | null; detail: string; href: string; recordId: string }[] }) {
  if (!traces.length) return null;
  return (
    <table>
      <thead><tr><th>Component</th><th>Amount</th><th>Source</th><th>Trace</th></tr></thead>
      <tbody>
        {traces.map((trace, index) => (
          <tr key={`${trace.recordId}-${index}`}>
            <td>{trace.label}</td>
            <td className="calc-cell">{money(trace.amount)}</td>
            <td>{trace.detail}</td>
            <td><a href={trace.href}>Open {trace.recordId}</a></td>
          </tr>
        ))}
      </tbody>
    </table>
  );
}
