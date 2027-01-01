"use client";

import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";

export default function Page() {
  return (
    <NeedWorkbook>
      <h1>OPEX Plan</h1>
      <p className="lede">Activity and channel operating expenses used by profitability. Confirm Recurring with a blank override confirms the recurring cost; it does not add a second amount. A rate or fixed override replaces the recurring amount.</p>
      <RecordTable sheet="OPEX Plan" title="OPEX lines" columns={["OPEX Plan ID", "Scenario ID", "Forecast Month", "Expense Date", "Operating Cost ID", "Activity ID", "Channel ID", "Plan Type", "Driver Qty", "Rate Override", "Fixed Amount Override", "Payment Terms Override ID", "Tax Treatment Override ID", "Status"]} />
    </NeedWorkbook>
  );
}
