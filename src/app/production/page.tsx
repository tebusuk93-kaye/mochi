"use client";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Production Plan</h1>
      <p className="lede">Gross production by supply pool and session.</p>
      <RecordTable sheet="Production Plan" title="Production lines" columns={["Production Plan ID", "Scenario ID", "Forecast Month", "Supply Pool ID", "Production Session ID", "Physical Product ID", "Planned Gross Qty", "Abnormal Loss Qty", "Status"]} />
    </NeedWorkbook>
  );
}
