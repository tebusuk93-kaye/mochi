import { readFile } from "node:fs/promises";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { importWorkbook } from "../src/lib/excel/workbook";
import { computeIntegratedFinance } from "../src/lib/engine/financial";

function fail(message: string): never {
  throw new Error(message);
}

function close(actual: number | null | undefined, expected: unknown, label: string) {
  if (typeof expected !== "number" || actual === null || actual === undefined || Math.abs(actual - expected) > 0.01) {
    fail(`${label}: excel ${String(expected)} vs app ${String(actual)}`);
  }
}

function measure(actual: unknown, expected: unknown, label: string) {
  if (expected === "N/A" || expected === "NOT EVALUATED" || expected === "NOT READY") {
    if (actual !== expected) fail(`${label}: excel ${String(expected)} vs app ${String(actual)}`);
    return;
  }
  close(typeof actual === "number" ? actual : null, expected, label);
}

async function main() {
  const soffice = spawnSync("which", ["soffice"], { encoding: "utf8" });
  if (soffice.status !== 0) {
    console.log("LIBREOFFICE NOT EVALUATED");
    return;
  }
  const excelPath = process.argv[2] ?? "/tmp/lo-phase3-recalc/unmodified-uno.xlsx";
  const modelPath = process.argv[3] ?? path.join(process.cwd(), "templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx");
  const imported = await importWorkbook(await readFile(modelPath), "model.xlsx");
  const app = computeIntegratedFinance(imported.model);
  const openpyxl = spawnSync("python3", ["tests/read-excel-financial.py", excelPath], { encoding: "utf8", maxBuffer: 40_000_000 });
  if (openpyxl.status !== 0) fail(openpyxl.stderr || "excel read failed");
  const excel = JSON.parse(openpyxl.stdout);

  const m1 = app.monthly[0];
  const excelOpex = excel.monthlyOpex.find((row: { "Month Index": number }) => row["Month Index"] === 1);
  const excelWc = excel.workingCapital.find((row: { "Month Index": number }) => row["Month Index"] === 1);
  const excelTax = excel.tax.find((row: { "Month Index": number }) => row["Month Index"] === 1);
  const excelDebt = excel.debt.find((row: { "Loan ID": string; "Month Index": number }) => row["Loan ID"] === "LN-0001" && row["Month Index"] === 1);
  const excelPre = excel.preTax.find((row: { "Month Index": number }) => row["Month Index"] === 1);
  const excelPos = excel.position.find((row: { "Month Index": number }) => row["Month Index"] === 1);
  const excelFund = excel.funding.find((row: { "Month Index": number }) => row["Month Index"] === 1);
  const excelCo = excel.company.find((row: { "Month Index": number }) => row["Month Index"] === 1);

  close(m1.totalOpex, excelOpex["Total OPEX"], "M1 total OPEX");
  close(m1.recurringOpex, excelOpex["Recurring OPEX"], "M1 recurring OPEX");
  close(m1.plannedOpex, excelOpex["Planned OPEX"], "M1 planned OPEX");
  close(m1.customerAr, excelWc["Customer AR"], "M1 AR");
  close(m1.customerCollections, excelWc["Customer Collections"], "M1 collections");
  close(m1.supplierInvoices, excelWc["Supplier Invoices"], "M1 supplier invoices");
  close(m1.accountsPayable, excelWc["Accounts Payable"], "M1 AP");
  close(m1.outputTax, excelTax["Output Tax"], "M1 output tax");
  close(m1.netSalesTax, excelTax["Net Sales Tax"], "M1 net sales tax");
  close(m1.currentDebt, excelDebt["Current Portion"], "M1 current debt");
  close(m1.revenue, excelPre.Revenue, "M1 revenue");
  close(m1.netIncome, excelPos["Net Income"], "M1 net income");
  close(m1.closingCash, excelPos["Closing Cash"], "M1 cash");
  close(m1.cashFromOperations, excelPos["Cash from Operations"], "M1 CFO");
  if (excelFund["Funding Gap"] !== "NOT READY") close(m1.fundingGap, excelFund["Funding Gap"], "M1 funding gap");
  if (excelCo["Break-even Revenue"] !== "NOT READY") {
    if (excelCo["Break-even Revenue"] === "N/A") {
      if (m1.breakEvenRevenue !== "N/A") fail(`M1 break-even revenue: excel N/A vs app ${String(m1.breakEvenRevenue)}`);
    } else {
      close(typeof m1.breakEvenRevenue === "number" ? m1.breakEvenRevenue : null, excelCo["Break-even Revenue"], "M1 break-even revenue");
    }
  }
  close(m1.contributionMargin, excelCo["Contribution Margin"], "M1 contribution");

  for (const month of [2, 3]) {
    const row = app.monthly[month - 1];
    const pos = excel.position.find((item: { "Month Index": number }) => item["Month Index"] === month);
    close(row.closingCash, pos["Closing Cash"], `M${month} cash`);
    close(row.netIncome, pos["Net Income"], `M${month} NI`);
  }

  const cashAnnual = excel.cashAnnual.find((row: { "Line Item"?: string }) => String(row["Line Item"] ?? "").toLowerCase().includes("closing cash"));
  if (!cashAnnual) fail("annual closing cash row missing after recalculation");
  close(app.annual.find((row) => row.label === "FY2026")?.closingCash, cashAnnual["Year 1"], "FY2026 cash");
  close(app.annual.find((row) => row.label === "FY2027")?.closingCash, cashAnnual["Year 2"], "FY2027 cash");
  close(app.annual.find((row) => row.label === "FY2028")?.closingCash, cashAnnual["Year 3"], "FY2028 cash");

  const m1Ratios = excel.ratios.find((row: { Ratio?: string }) => row.Ratio === "Current Ratio");
  if (m1Ratios) measure(app.ratios[0].currentRatio, m1Ratios.M1, "M1 current ratio");
  if (app.ratios[0].currentRatio !== "N/A") fail("Month 1 current ratio must stay N/A");

  console.log(JSON.stringify({
    libreOffice: excelPath,
    microsoftExcel: "NOT EVALUATED",
    month1: {
      revenue: m1.revenue,
      netIncome: m1.netIncome,
      cash: m1.closingCash,
      receivables: m1.customerAr,
      breakEvenRevenue: m1.breakEvenRevenue,
    },
  }, null, 2));
  console.log("PHASE 3 LIBREOFFICE RECONCILIATION PASS");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
