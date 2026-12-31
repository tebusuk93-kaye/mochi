"use client";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Products and SKUs</h1>
      <p className="lede">Physical products are made. Selling SKUs are sold and contain up to four products.</p>
      <RecordTable sheet="Physical Product Master" title="Physical products" />
      <RecordTable sheet="Selling SKU Master" title="Selling SKUs" />
      <RecordTable sheet="SKU Composition" title="SKU composition" />
      <RecordTable sheet="Channel Price Master" title="Channel prices" columns={["Channel Price ID", "Selling SKU ID", "Channel ID", "Default Price", "Price Basis", "Scenario ID", "Effective From", "Effective To", "Status"]} />
      <RecordTable sheet="Packaging Composition" title="Packaging compositions" />
    </NeedWorkbook>
  );
}
