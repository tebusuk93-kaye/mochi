"use client";

import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";

export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Labour and Operating Costs</h1>
      <p className="lede">Standard labour, wages, overhead pools and manufacturing assets used by live standard product costing. IDs stay permanent; names are shown for selection.</p>
      <RecordTable sheet="Labour Master" title="Labour roles" />
      <RecordTable sheet="Wage History" title="Wage history" />
      <RecordTable sheet="Standard Labour Activities" title="Standard labour activities" />
      <RecordTable sheet="Recipe Labour Mapping" title="Recipe labour mapping" />
      <RecordTable sheet="Cost Pool Master" title="Cost pools" />
      <RecordTable sheet="Operating Cost Master" title="Operating costs" />
      <RecordTable sheet="CAPEX Plan" title="Manufacturing assets" />
    </NeedWorkbook>
  );
}
