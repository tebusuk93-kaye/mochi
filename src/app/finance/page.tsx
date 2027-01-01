"use client";

import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";

export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Finance Inputs</h1>
      <p className="lede">Loan terms, financing, tax adjustments, investment cash flows, opening invoices, write-offs and opening balances. Blank stays missing. Numeric 0 stays a confirmed zero. Derived opening accounts must stay blank. Temporary trials are not edited here.</p>
      <RecordTable sheet="Loan Terms" title="Loan terms" />
      <RecordTable sheet="Loan Schedule" title="Loan schedule" />
      <RecordTable sheet="Owner Financing" title="Owner financing" />
      <RecordTable sheet="Income Tax Adjustments" title="Income tax adjustments" />
      <RecordTable sheet="Investment Cash Flows" title="Investment cash flows" />
      <RecordTable sheet="Opening Invoices" title="Opening invoices" />
      <RecordTable sheet="Receivable Write-offs" title="Receivable write-offs" />
      <RecordTable sheet="Opening Balances" title="Opening balances" />
      <RecordTable sheet="Opening Balance Overrides" title="Opening balance overrides" />
    </NeedWorkbook>
  );
}
