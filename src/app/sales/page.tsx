"use client";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Sales Plan</h1>
      <p className="lede">Requested and approved sales. Scenario tags are preserved, including scenarios that are not selected.</p>
      <RecordTable sheet="Sales Plan" title="Sales lines" columns={["Sales Plan ID", "Scenario ID", "Forecast Month", "Transaction Date", "Supply Pool ID", "Activity ID", "Channel ID", "Customer ID", "Selling SKU ID", "Requested Qty", "Approved Qty", "Order Count", "Unit Price Override", "Price Basis Override", "Discount", "Payment Terms Override ID", "Tax Treatment Override ID", "Status"]} />
    </NeedWorkbook>
  );
}
