"use client";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Workforce Plan</h1>
      <p className="lede">Paid shifts. A blank product on a session shift is shared across that session.</p>
      <RecordTable sheet="Shift Plan" title="Shifts" columns={["Shift Plan ID", "Scenario ID", "Forecast Month", "Production Session ID", "Supply Pool ID", "Physical Product ID", "Labour Role ID", "Employees", "Paid Hours per Employee", "Repetitions", "Status"]} />
    </NeedWorkbook>
  );
}
