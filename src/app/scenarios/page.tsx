"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { applyTrial, breakEvenSalesQty, computeOperationalEconomics, type TrialPatch } from "@/lib/engine/operational";
import { money, qty } from "@/lib/format";

export default function Page() {
  const { workspace, engine, updateRecord, saveModel } = useWorkspace();
  const assumption = workspace?.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO");
  const scenarios = [...new Set((workspace?.model.tables["Category Master"]?.records ?? [])
    .filter((row) => row.fields.Category === "Scenario")
    .map((row) => String(row.fields["Allowed Value"] ?? "")))].filter(Boolean);
  const [price, setPrice] = useState("");
  const [salesQty, setSalesQty] = useState("");
  const [productionQty, setProductionQty] = useState("");
  const [yieldValue, setYieldValue] = useState("");
  const [hours, setHours] = useState("");
  const [wage, setWage] = useState("");
  const [rent, setRent] = useState("");
  const [materialCost, setMaterialCost] = useState("");
  const [purchaseQty, setPurchaseQty] = useState("");
  const [activityFixed, setActivityFixed] = useState("");
  const [saveNote, setSaveNote] = useState("");

  const trial: TrialPatch = {
    sellingPrice: price ? { skuId: "SKU-STRAWBERRY-SINGLE", channelId: "CH-RETAIL", price: Number(price) } : null,
    salesQty: salesQty ? { salesPlanId: "SP-0001", approvedQty: Number(salesQty) } : null,
    productionQty: productionQty ? { productionPlanId: "PP-0001", grossQty: Number(productionQty) } : null,
    yield: yieldValue ? { productId: "PRD-STRAWBERRY", yield: Number(yieldValue) } : null,
    labourHours: hours ? { shiftPlanId: "SH-0001", hours: Number(hours) } : null,
    wage: wage ? { roleId: "LAB-BAKER", hourlyWage: Number(wage) } : null,
    kitchenRental: rent ? Number(rent) : null,
    materialCost: materialCost ? { materialId: "MAT-STRAWBERRY", purchasePrice: Number(materialCost) } : null,
    procurementQty: purchaseQty ? { purchasePlanId: "PU-0004", qty: Number(purchaseQty) } : null,
    activityFixed: activityFixed ? { activityId: "ACT-JANUARY-MARKET", amount: Number(activityFixed) } : null,
  };

  const baseline = useMemo(() => workspace ? computeOperationalEconomics(workspace.model, { monthIndex: 1 }) : null, [workspace]);
  const trialModel = workspace ? applyTrial(workspace.model, trial) : null;
  const trialResult = useMemo(() => trialModel ? computeOperationalEconomics(trialModel, { monthIndex: 1 }) : null, [trialModel]);
  const month = trialResult?.monthly.find((row) => row.monthIndex === 1);
  const salesQtyTotal = trialResult?.sales.reduce((sum, row) => sum + (row.approvedQty ?? 0), 0) ?? null;
  const breakEven = breakEvenSalesQty(month?.companyContributionMargin ?? null, salesQtyTotal, (month?.manufacturingCost ?? 0) - (month?.variableCost ?? 0) + (month?.opex ?? 0));

  return (
    <NeedWorkbook>
      <h1>Scenario Simulator</h1>
      <p className="lede">Temporary operational trials recalculate Month 1 without changing committed inputs. Production costs do not all scale linearly. Batch capacities are not invented. Temporary inputs are not exported. Cash flow and statements are not simulated.</p>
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
      </section>
      <section className="card">
        <strong>Operational trial</strong>
        <div className="form-grid" style={{ marginTop: 12 }}>
          <Field label="Trial selling price, strawberry retail" value={price} onChange={setPrice} />
          <Field label="Trial approved sales qty, SP-0001" value={salesQty} onChange={setSalesQty} />
          <Field label="Trial production qty, PP-0001" value={productionQty} onChange={setProductionQty} />
          <Field label="Trial strawberry yield" value={yieldValue} onChange={setYieldValue} />
          <Field label="Trial labour hours, SH-0001" value={hours} onChange={setHours} />
          <Field label="Trial baker wage" value={wage} onChange={setWage} />
          <Field label="Trial kitchen rental" value={rent} onChange={setRent} />
          <Field label="Trial strawberry purchase cost" value={materialCost} onChange={setMaterialCost} />
          <Field label="Trial strawberry purchase qty" value={purchaseQty} onChange={setPurchaseQty} />
          <Field label="Trial January activity fixed expense" value={activityFixed} onChange={setActivityFixed} />
        </div>
        <table>
          <thead><tr><th>Measure</th><th>Baseline</th><th>Trial</th></tr></thead>
          <tbody>
            <Compare label="Draft revenue" left={baseline?.monthly[0]?.draftRevenue} right={month?.draftRevenue} />
            <Compare label="Production cost incurred" left={baseline?.monthly[0]?.manufacturingCost} right={month?.manufacturingCost} />
            <Compare label="Direct selling cost" left={(baseline?.monthly[0]?.salePackaging ?? 0)} right={month?.salePackaging} />
            <Compare label="Company contribution margin" left={baseline?.monthly[0]?.companyContributionMargin} right={month?.companyContributionMargin} />
            <Compare label="Required gross" left={baseline?.totals.requiredGross} right={trialResult?.totals.requiredGross} quantity />
            <Compare label="Planned gross" left={baseline?.totals.plannedGross} right={trialResult?.totals.plannedGross} quantity />
            <Compare label="Material shortages" left={baseline?.totals.shortageMaterials} right={trialResult?.totals.shortageMaterials} quantity />
          </tbody>
        </table>
        <p className="muted">Break-even sales quantity, where contribution per approved unit is positive: {qty(breakEven)}. Fixed and variable costs are not assumed to scale together. Session requirements remain those of the current production plan.</p>
        {trialResult && !trialResult.checks.operationsReady ? <div className="banner warn">Trial month is NOT READY. Shortage does not cut approved sales.</div> : null}
        {trialResult?.issues.length ? <div className="banner error">{trialResult.issues[0].message}</div> : null}
        <div className="toolbar">
          <button className="btn" disabled={!workspace || !trialModel} onClick={async () => {
            if (!trialModel) return;
            await saveModel(trialModel);
            setSaveNote("Saved the trial as committed inputs. Export will include these edits.");
          }}>Save trial as committed inputs</button>
        </div>
        {saveNote ? <p className="muted">{saveNote}</p> : null}
      </section>
      <RecordTable sheet="Assumption Overrides" title="Scenario assumption overrides" />
    </NeedWorkbook>
  );
}

function Field({ label, value, onChange }: { label: string; value: string; onChange: (value: string) => void }) {
  return (
    <div className="field">
      <label>{label}</label>
      <input type="text" value={value} onChange={(event) => onChange(event.target.value)} placeholder="Leave blank to keep committed value" />
    </div>
  );
}

function Compare({ label, left, right, quantity }: { label: string; left: number | null | undefined | "NOT READY"; right: number | null | undefined | "NOT READY"; quantity?: boolean }) {
  return (
    <tr>
      <td>{label}</td>
      <td className="calc-cell">{quantity ? qty(typeof left === "number" ? left : null) : money(left)}</td>
      <td className="calc-cell">{quantity ? qty(typeof right === "number" ? right : null) : money(right)}</td>
    </tr>
  );
}
