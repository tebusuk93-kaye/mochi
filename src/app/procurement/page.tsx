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
      <h1>Procurement Planning</h1>
      <p className="lede">Material and packaging requirements, planned purchases, and periodic weighted-average inventory. A missing purchase plan is not a confirmed zero purchase. A blank quantity is missing. Inventory Policy does not carry finished goods or components.</p>
      <RecordTable sheet="Purchase Plan" title="Purchases" columns={["Purchase Plan ID", "Scenario ID", "Forecast Month", "Receipt Date", "Material ID", "Supplier ID", "Purchase Qty", "Unit Price Override", "Payment Terms Override ID", "Tax Treatment Override ID", "Status"]} />
      <RecordTable sheet="Opening Inventory" title="Opening inventory" columns={["Material ID", "Opening Qty", "Opening Value", "As-Of Month", "Scenario ID"]} />
      <RecordTable sheet="Material Disposal Plan" title="Material disposal" columns={["Disposal ID", "Scenario ID", "Forecast Month", "Material ID", "Disposal Qty", "Status"]} />
      <section className="card">
        <div className="field" style={{ maxWidth: 220 }}>
          <label>Forecast month</label>
          <input type="number" min={1} value={month} onChange={(event) => setMonth(event.target.value)} />
        </div>
        {result ? (
          <>
            <div className="grid">
              <div className="metric"><span>Direct materials consumed</span><strong>{money(result.totals.directMaterials)}</strong></div>
              <div className="metric"><span>Production packaging</span><strong>{money(result.totals.productionPackaging)}</strong></div>
              <div className="metric"><span>Sale packaging</span><strong>{money(result.totals.salePackaging)}</strong></div>
              <div className="metric"><span>Materials short</span><strong>{result.totals.shortageMaterials}</strong></div>
            </div>
            {result.components.map((row) => (
              <p className="muted" key={`${row.recipeId}-${row.monthIndex}`}>{row.recipeId} demand {qty(row.demand)} at forecast unit material cost {money(row.costPerUnit)}.</p>
            ))}
            <table>
              <thead>
                <tr>
                  <th>Material</th><th>Recipe qty</th><th>Packaging qty</th><th>Required</th><th>Opening</th><th>Receipts</th><th>Issue rate</th><th>Shortage</th><th>Closing</th><th>Procurement status</th><th>Purchase cost</th>
                </tr>
              </thead>
              <tbody>
                {result.materials.map((row) => (
                  <tr key={`${row.materialId}-${row.monthIndex}`}>
                    <td>{row.materialName}</td>
                    <td className="calc-cell">{qty(row.recipeQty)}</td>
                    <td className="calc-cell">{qty(row.packagingQty)}</td>
                    <td className="calc-cell">{qty(row.requiredQty)}</td>
                    <td className="calc-cell">{qty(row.openingQty)}</td>
                    <td className="calc-cell">{qty(row.receiptQty)}</td>
                    <td className="calc-cell">{money(row.issueRate)}</td>
                    <td className="calc-cell">{qty(row.shortageQty)}</td>
                    <td className="calc-cell">{qty(row.closingQty)}</td>
                    <td>{row.procurementStatus}</td>
                    <td className="calc-cell">{money(row.purchaseCost)}</td>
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
