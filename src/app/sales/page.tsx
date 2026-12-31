"use client";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Sales Plan</h1>
      <p className="lede">Requested and approved sales. Scenario tags are preserved, including scenarios that are not selected.</p>
      <RecordTable sheet="Sales Plan" title="Sales lines" columns={["Sales Plan ID", "Scenario ID", "Forecast Month", "Supply Pool ID", "Channel ID", "Customer ID", "Selling SKU ID", "Requested Qty", "Approved Qty", "Unit Price Override", "Status"]} />
    </NeedWorkbook>
  );
}
