"use client";

import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";

export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Suppliers and Sales Channels</h1>
      <p className="lede">Supplier prices and channel masters that feed standard material cost and channel pricing. A blank price stays missing; zero is a confirmed zero.</p>
      <RecordTable sheet="Supplier Master" title="Suppliers" />
      <RecordTable sheet="Supplier Price Master" title="Supplier prices" />
      <RecordTable sheet="Sales Channel Master" title="Sales channels" />
      <RecordTable sheet="Channel Price Master" title="Channel prices" />
      <RecordTable sheet="Customer Master" title="Customers" />
      <RecordTable sheet="Payment Terms Master" title="Payment terms" />
      <RecordTable sheet="Tax Treatment Master" title="Tax treatments" />
      <RecordTable sheet="Tax Rate Changes" title="Tax rate changes" />
    </NeedWorkbook>
  );
}
