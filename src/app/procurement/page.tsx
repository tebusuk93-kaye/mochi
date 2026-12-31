"use client";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Procurement Plan</h1>
      <p className="lede">Planned material purchases in purchase units. A blank override is missing only when the model requires it; zero remains zero.</p>
      <RecordTable sheet="Purchase Plan" title="Purchases" columns={["Purchase Plan ID", "Scenario ID", "Forecast Month", "Material ID", "Supplier ID", "Purchase Qty", "Unit Price Override", "Status"]} />
    </NeedWorkbook>
  );
}
