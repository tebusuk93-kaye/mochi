"use client";

import { useMemo, useState } from "react";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
import { useWorkspace } from "@/components/WorkspaceProvider";
import { applyTrial, breakEvenSalesQty, computeOperationalEconomics, type TrialPatch } from "@/lib/engine/operational";
import { margin, money, qty } from "@/lib/format";

export default function Page() {
  const { workspace, engine, updateRecord, saveModel } = useWorkspace();
  const assumption = workspace?.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO");
  const scenarios = [...new Set((workspace?.model.tables["Category Master"]?.records ?? [])
    .filter((row) => row.fields.Category === "Scenario")
    .map((row) => String(row.fields["Allowed Value"] ?? "")))].filter(Boolean);
  const [price, setPrice] = useState("");
  const [salesQty, setSalesQty] = useState("");
  const [mixMatcha, setMixMatcha] = useState("");
  const [mixBox, setMixBox] = useState("");
  const [productionQty, setProductionQty] = useState("");
  const [yieldValue, setYieldValue] = useState("");
  const [hours, setHours] = useState("");
  const [wage, setWage] = useState("");
  const [rent, setRent] = useState("");
  const [materialCost, setMaterialCost] = useState("");
  const [purchaseQty, setPurchaseQty] = useState("");
  const [activityFixed, setActivityFixed] = useState("");
  const [saveNote, setSaveNote] = useState("");

  const salesMix = [
    mixMatcha ? { salesPlanId: "SP-0002", approvedQty: Number(mixMatcha) } : null,
    mixBox ? { salesPlanId: "SP-0003", approvedQty: Number(mixBox) } : null,
  ].filter((row): row is { salesPlanId: string; approvedQty: number } => row !== null && Number.isFinite(row.approvedQty));

  const trial: TrialPatch = {
    sellingPrice: price ? { skuId: "SKU-STRAWBERRY-SINGLE", channelId: "CH-RETAIL", price: Number(price) } : null,
    salesQty: salesQty ? { salesPlanId: "SP-0001", approvedQty: Number(salesQty) } : null,
    salesMix: salesMix.length ? salesMix : null,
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
  const breakEven = breakEvenSalesQty(month?.companyContributionMargin ?? null, trialResult?.sales.reduce((sum, row) => sum + (row.approvedQty ?? 0), 0) ?? null, month?.opex ?? null);
  const baselineRevenue = baseline?.monthly[0]?.draftRevenue ?? null;
  const committedStrawberry = workspace?.model.tables["Sales Plan"]?.records.find((row) => row.fields["Sales Plan ID"] === "SP-0001")?.fields["Approved Qty"];

  return (
    <NeedWorkbook>
      <h1>Scenario Simulator</h1>
      <p className="lede">Temporary operational trials recalculate Month 1 without changing committed inputs. Production costs do not all scale linearly. Batch capacities are not invented. Temporary inputs are not exported until you save. Cash flow and statements are not simulated.</p>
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
          <Field label="Trial product-mix qty, matcha SP-0002" value={mixMatcha} onChange={setMixMatcha} />
          <Field label="Trial product-mix qty, four-piece box SP-0003" value={mixBox} onChange={setMixBox} />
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
            <Compare label="Direct selling cost" left={baseline?.monthly[0]?.salePackaging} right={month?.salePackaging} />
            <Compare label="Sales-line contribution" left={baseline?.monthly[0]?.salesLineContribution} right={month?.salesLineContribution} />
            <Compare label="Company contribution margin" left={baseline?.monthly[0]?.companyContributionMargin} right={month?.companyContributionMargin} />
            <tr>
              <td>Company contribution margin ratio</td>
              <td className="calc-cell">{margin(baseline?.monthly[0]?.draftRevenue ? (baseline.monthly[0].companyContributionMargin ?? 0) / (baseline.monthly[0].draftRevenue ?? 1) : null)}</td>
              <td className="calc-cell">{margin(month?.draftRevenue ? (month.companyContributionMargin ?? 0) / month.draftRevenue : null)}</td>
            </tr>
            <Compare label="Required gross" left={baseline?.totals.requiredGross} right={trialResult?.totals.requiredGross} quantity />
            <Compare label="Planned gross" left={baseline?.totals.plannedGross} right={trialResult?.totals.plannedGross} quantity />
            <Compare label="Material shortages" left={baseline?.totals.shortageMaterials} right={trialResult?.totals.shortageMaterials} quantity />
          </tbody>
        </table>
        <div className="banner info">
          Break-even sales quantity: {breakEven.status}. {breakEven.reason}
          <ul>{breakEven.constraints.map((item) => <li key={item}>{item}</li>)}</ul>
        </div>
        <p className="muted">Committed SP-0001 approved quantity remains {String(committedStrawberry ?? "Unavailable")} while this trial is unsaved. Baseline Month 1 draft revenue is {money(baselineRevenue)}. Export uses committed inputs only.</p>
        {trialResult && !trialResult.checks.operationsReady ? <div className="banner warn">Trial month is NOT READY. Shortage does not cut approved sales.</div> : null}
        {trialResult?.issues.length ? <div className="banner error">{trialResult.issues[0].message} Source record: {trialResult.issues[0].recordId ?? "unavailable"}. {trialResult.issues[0].href ? <a href={trialResult.issues[0].href}>Open the page to fix</a> : null}</div> : null}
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
