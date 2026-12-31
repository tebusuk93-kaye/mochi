"use client";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Assumptions</h1>
      <p className="lede">Global assumptions, including the active scenario. Blank is missing; 0 is a confirmed zero.</p>
      <RecordTable sheet="Assumptions" title="Assumptions" />
      <RecordTable sheet="Assumption Overrides" title="Scenario overrides" />
    </NeedWorkbook>
  );
}
