"use client";

import { NeedWorkbook } from "@/components/NeedWorkbook";
import { useWorkspace } from "@/components/WorkspaceProvider";

export default function Page() {
  const { workspace, engine } = useWorkspace();
  const products = workspace?.snapshot?.tables["Product Profitability"]?.rows ?? [];
  const skus = workspace?.snapshot?.tables["SKU Profitability"]?.rows ?? [];
  return (
    <NeedWorkbook>
      <h1>Product Economics</h1>
      <p className="lede">Standard and forecast product economics from the imported workbook snapshot. Live recalculation is not available in Phase 1.</p>
      {engine ? <div className={`banner ${engine.snapshotUsable ? "info" : "warn"}`}>{engine.snapshotLabel}</div> : null}
      {!engine?.snapshotUsable ? (
        <div className="card">Product economics are unavailable until a fresh import snapshot is loaded. Export and recalculate in Excel after edits.</div>
      ) : (
        <>
          <section className="card">
            <strong>Physical products</strong>
            <table>
              <thead>
                <tr>
                  <th>Product</th>
                  <th>Standard materials</th>
                  <th>Standard labour</th>
                  <th>Standard cost / sellable unit</th>
                  <th>Forecast cost / sellable unit</th>
                </tr>
              </thead>
              <tbody>
                {products.filter((row) => row["Physical Product ID"]).map((row) => (
                  <tr key={String(row["Physical Product ID"])}>
                    <td>{String(row["Product Name"] ?? row["Physical Product ID"])}</td>
                    <td className="calc-cell">{String(row["Standard Materials"] ?? "—")}</td>
                    <td className="calc-cell">{String(row["Standard Labour"] ?? "—")}</td>
                    <td className="calc-cell">{String(row["Standard Cost per Sellable Unit"] ?? "—")}</td>
                    <td className="calc-cell">{String(row["Forecast Cost per Sellable Unit"] ?? "—")}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>
          <section className="card">
            <strong>Selling SKUs</strong>
            <table>
              <thead>
                <tr>
                  <th>SKU</th>
                  <th>Standard SKU cost</th>
                  <th>Reference channel price</th>
                  <th>Standard gross margin</th>
                </tr>
              </thead>
              <tbody>
                {skus.filter((row) => row["Selling SKU ID"]).map((row) => (
                  <tr key={String(row["Selling SKU ID"])}>
                    <td>{String(row["SKU Name"] ?? row["Selling SKU ID"])}</td>
                    <td className="calc-cell">{String(row["Standard SKU Cost"] ?? "—")}</td>
                    <td className="calc-cell">{String(row["Reference Channel Price"] ?? "—")}</td>
                    <td className="calc-cell">{String(row["Standard Gross Margin"] ?? "—")}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>
        </>
      )}
    </NeedWorkbook>
  );
}
