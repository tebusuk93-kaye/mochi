import { readFile } from "node:fs/promises";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { importWorkbook } from "../src/lib/excel/workbook";
import { computeOperationalEconomics } from "../src/lib/engine/operational";

function fail(message: string): never {
  throw new Error(message);
}

function close(actual: number | null | undefined, expected: unknown, label: string) {
  if (typeof expected !== "number" || actual === null || actual === undefined || Math.abs(actual - expected) > 0.01) {
    fail(`${label}: excel ${String(expected)} vs app ${String(actual)}`);
  }
}

async function main() {
  const soffice = spawnSync("which", ["soffice"], { encoding: "utf8" });
  if (soffice.status !== 0) {
    console.log("LIBREOFFICE NOT EVALUATED");
    return;
  }
  const excelPath = process.argv[2] ?? "/tmp/lo-recalc/unmodified-export.xlsx";
  const modelPath = process.argv[3] ?? path.join(process.cwd(), "templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx");
  const imported = await importWorkbook(await readFile(modelPath), "model.xlsx");
  const app = computeOperationalEconomics(imported.model);
  const openpyxl = spawnSync("python3", ["tests/read-excel-operational.py", excelPath], { encoding: "utf8", maxBuffer: 20_000_000 });
  if (openpyxl.status !== 0) fail(openpyxl.stderr || "excel read failed");
  const excel = JSON.parse(openpyxl.stdout);
  for (const row of excel.productQuantity) {
    const match = app.production.find((item) => item.operationalKeyId === row["Operational Key ID"]);
    close(match?.plannedGrossQty, row["Gross Qty"], `${row["Operational Key ID"]} gross`);
    close(match?.sellableQty, row["Sellable Qty"], `${row["Operational Key ID"]} sellable`);
    close(match?.soldQty, row["Sold Qty"], `${row["Operational Key ID"]} sold`);
    close(match?.disposalQty, row["Disposal Qty"], `${row["Operational Key ID"]} disposal`);
  }
  for (const row of excel.forecastUpc) {
    const match = app.forecastCosts.find((item) => item.operationalKeyId === row["Operational Key ID"]);
    close(match?.costPerSellable, row["Cost per Sellable Unit"], `${row["Operational Key ID"]} UPC`);
  }
  const month1 = app.monthly.find((row) => row.monthIndex === 1);
  const excelMonth = excel.monthlyCogs.find((row: { "Month Index": number }) => row["Month Index"] === 1);
  close(month1?.draftRevenue, excelMonth["Draft Revenue"], "M1 revenue");
  close(month1?.manufacturingCost, excelMonth["Manufacturing Cost Incurred"], "M1 manufacturing");
  close(month1?.soldManufacturingCost, excelMonth["Sold Manufacturing Cost"], "M1 sold");
  close(month1?.disposalCost, excelMonth["Disposal Cost"], "M1 disposal");
  close(month1?.cogs, excelMonth["Total COGS"], "M1 COGS");
  close(month1?.grossProfit, excelMonth["Gross Profit"], "M1 GP");
  close(month1?.payroll, excelMonth["Manufacturing Payroll"], "M1 payroll");
  const overhead = excel.overhead.find((row: { "Cost Pool ID": string; "Month Index": number }) => row["Cost Pool ID"] === "CPOOL-DAIFUKU" && row["Month Index"] === 1);
  const appOh = app.overhead.find((row) => row.costPoolId === "CPOOL-DAIFUKU" && row.monthIndex === 1);
  close(appOh?.allocated, overhead["Fixed Overhead Allocated"], "allocated FOH");
  close(appOh?.unallocated, overhead["Fixed Overhead Unallocated"], "unallocated FOH");
  for (const row of excel.channels) {
    if (row.Status && row.Status !== "READY") continue;
    const match = app.channels.find((item) => item.id === row["Channel ID"]);
    close(match?.revenue, row.Revenue, `${row["Channel ID"]} revenue`);
    close(match?.contribution, row["Contribution Margin"], `${row["Channel ID"]} contribution`);
    close(match?.fullyAllocated, row["Fully Allocated Profit"], `${row["Channel ID"]} fully allocated`);
  }
  console.log(JSON.stringify({
    libreOffice: excelPath,
    microsoftExcel: "NOT EVALUATED",
    month1: {
      revenue: month1?.draftRevenue,
      cogs: month1?.cogs,
      companyContributionMargin: month1?.companyContributionMargin,
    },
  }, null, 2));
  console.log("PHASE 2B LIBREOFFICE RECONCILIATION PASS");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
