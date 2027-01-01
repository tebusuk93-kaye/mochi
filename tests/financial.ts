import { readFile } from "node:fs/promises";
import path from "node:path";
import { exportWorkbook, importWorkbook } from "../src/lib/excel/workbook";
import { applyTrial } from "../src/lib/engine/operational";
import { compareFinancialScenarios, computeIntegratedFinance, quantityBreakEvenUnavailable } from "../src/lib/engine/financial";
import type { ModelState } from "../src/lib/types";

function fail(message: string): never {
  throw new Error(message);
}

function close(actual: number | null | undefined, expected: number, label: string, tolerance = 0.01) {
  if (actual === null || actual === undefined || Math.abs(actual - expected) > tolerance) {
    fail(`${label}: expected ${expected}, got ${String(actual)}`);
  }
}

function record(model: ModelState, sheet: string, header: string, id: string) {
  const row = model.tables[sheet].records.find((item) => item.fields[header] === id);
  if (!row) fail(`missing ${sheet} ${id}`);
  return row;
}

async function main() {
  const demoBytes = await readFile(path.join(process.cwd(), "templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx"));
  const demo = await importWorkbook(demoBytes, "demo.xlsx");
  const base = computeIntegratedFinance(demo.model);
  const m1 = base.monthly[0];
  const m2 = base.monthly[1];
  const m3 = base.monthly[2];

  close(m1.revenue, 374, "M1 revenue");
  close(m1.cogs, 288, "M1 COGS");
  close(m1.grossProfit, 86, "M1 GP");
  close(m1.totalOpex, 30, "M1 OPEX");
  close(m1.netIncome, 56, "REG-04");
  close(m1.cashFromOperations, -124, "M1 CFO");
  close(m1.closingCash, 876, "REG-05");
  close(m1.customerAr, 180, "REG-09");
  close(m1.contributionMargin, 256, "M1 CM");
  close(m1.fixedCostBase, 200, "M1 fixed cost base");
  close(typeof m1.breakEvenRevenue === "number" ? m1.breakEvenRevenue : null, 292.1875, "M1 break-even revenue");
  close(m2.closingCash, 1024.8, "REG-06");
  close(m2.netIncome, -101.2, "REG-08");
  close(m3.closingCash, 923.6, "REG-07");
  close(m3.netIncome, -101.2, "M3 NI");
  close(base.horizonTotals.revenue, 374, "horizon revenue");
  close(base.horizonTotals.cogs, 408, "horizon COGS");
  close(base.horizonTotals.grossProfit, -34, "horizon GP");
  close(base.horizonTotals.ebitda, -124, "horizon EBITDA");
  close(base.horizonTotals.netIncome, -193, "horizon NI");
  close(base.horizonTotals.closingCash, 807, "horizon cash");
  close(base.horizonTotals.lowestCash, 807, "lowest cash");
  close(base.horizonTotals.peakFundingGap, 0, "peak funding gap");
  close(base.annual.find((row) => row.label === "FY2026")?.closingCash, 827.3, "FY2026 cash");
  close(base.annual.find((row) => row.label === "FY2027")?.closingCash, 807, "FY2027 cash");
  close(base.annual.find((row) => row.label === "FY2028")?.closingCash, 807, "FY2028 cash");
  close(m1.currentDebt, -10, "M1 current debt");
  close(m1.longTermDebt, 10, "M1 long-term debt");
  if (base.ratios[0].currentRatio !== "N/A" || base.ratios[0].quickRatio !== "N/A" || base.ratios[0].cashRatio !== "N/A") {
    fail("Month 1 current, quick and cash ratios must be N/A");
  }
  close(m1.customerInvoices, 374, "M1 invoices");
  close(m1.customerCollections, 194, "M1 collections");
  close(m1.supplierInvoices, 98, "M1 supplier invoices");
  close(m1.expensesIncurred, 110, "M1 expenses incurred");
  close(m1.directCashCheck, 0, "M1 direct cash check");
  close(m1.balanceDifference, 0, "M1 balance");
  close(m2.nonManufacturingDepreciation, 10, "M2 depreciation");
  close(m2.interest, 1.2, "M2 interest");
  close(m2.drawdowns, 120, "M2 drawdown");
  close(m3.principalRepayments, 10, "M3 principal");
  if (base.investment.npv !== "NOT EVALUATED") fail("blank discount must leave NPV NOT EVALUATED");
  close(typeof base.investment.irrPerYear === "number" ? base.investment.irrPerYear : null, 0.482126489654635, "IRR");
  if (quantityBreakEvenUnavailable().status !== "Unavailable" || quantityBreakEvenUnavailable().quantity !== null) {
    fail("quantity break-even must stay Unavailable");
  }
  if (m1.plannedOpex !== 0) fail("Confirm Recurring without override added a second expense");
  close(m1.recurringOpex, 30, "recurring admin");

  const salesChange = structuredClone(demo.model);
  record(salesChange, "Sales Plan", "Sales Plan ID", "SP-0001").fields["Approved Qty"] = 18;
  record(salesChange, "Sales Plan", "Sales Plan ID", "SP-0001").fields["Requested Qty"] = 18;
  if ((computeIntegratedFinance(salesChange).monthly[0].revenue ?? 0) >= 374) fail("sales edit did not reduce revenue");

  const prodChange = structuredClone(demo.model);
  record(prodChange, "Production Plan", "Production Plan ID", "PP-0001").fields["Planned Gross Qty"] = 61;
  if ((computeIntegratedFinance(prodChange).operational.materials.find((row) => row.materialId === "MAT-STRAWBERRY" && row.monthIndex === 1)?.shortageQty ?? 0) <= 0) {
    fail("production edit without purchases should shortage");
  }

  const purchChange = structuredClone(demo.model);
  record(purchChange, "Purchase Plan", "Purchase Plan ID", "PU-0001").fields["Purchase Qty"] = 0;
  if (computeIntegratedFinance(purchChange).operational.materials.find((row) => row.materialId === "MAT-SHIRATAMAKO" && row.monthIndex === 1)?.procurementStatus !== "CONFIRMED ZERO") {
    fail("confirmed zero purchase lost");
  }

  const wageChange = structuredClone(demo.model);
  record(wageChange, "Wage History", "Wage Record ID", "WAGE-BAKER-1").fields["Hourly Wage"] = 40;
  close(computeIntegratedFinance(wageChange).monthly[0].payrollIncurred, 220, "payroll mutation");

  const opexChange = structuredClone(demo.model);
  record(opexChange, "OPEX Plan", "OPEX Plan ID", "OX-0001").fields["Fixed Amount Override"] = 20;
  const replaced = computeIntegratedFinance(opexChange);
  close(replaced.monthly[0].totalOpex, 20, "Confirm Recurring override replaces recurring");
  close(replaced.monthly[0].netIncome, 66, "override net income");

  const capexChange = structuredClone(demo.model);
  record(capexChange, "CAPEX Plan", "Asset ID", "AST-0001").fields["Acquisition Cost"] = 90;
  close(computeIntegratedFinance(capexChange).monthly[1].nonManufacturingDepreciation, 15, "CAPEX mutation depreciation");

  const loanChange = structuredClone(demo.model);
  record(loanChange, "Loan Terms", "Loan ID", "LN-0001").fields["Principal Amount"] = 240;
  close(computeIntegratedFinance(loanChange).monthly[1].drawdowns, 240, "loan principal mutation");

  const openingChange = structuredClone(demo.model);
  record(openingChange, "Opening Balances", "Account ID", "OA-CASH").fields["Opening Amount"] = 1100;
  close(computeIntegratedFinance(openingChange).monthly[0].closingCash, 976, "opening cash mutation");

  const blankLoan = structuredClone(demo.model);
  record(blankLoan, "Loan Terms", "Loan ID", "LN-0001").fields["Principal Amount"] = null;
  if (!computeIntegratedFinance(blankLoan).issues.some((item) => item.message.includes("principal is missing"))) {
    fail("blank loan principal was not missing");
  }
  const zeroFees = structuredClone(demo.model);
  record(zeroFees, "Loan Terms", "Loan ID", "LN-0001").fields["Financing Fees"] = 0;
  close(computeIntegratedFinance(zeroFees).monthly[1].drawdowns, 120, "confirmed zero fees");

  const upside = computeIntegratedFinance(demo.model, { scenario: "Upside" });
  close(upside.monthly[0].totalOpex, 20, "Upside OPEX override");
  const downside = computeIntegratedFinance(demo.model, { scenario: "Downside" });
  close(downside.monthly[0].totalOpex, 50, "Downside OPEX override");
  const compared = compareFinancialScenarios(demo.model);
  if (compared.length !== 3) fail("comparison must include Base, Upside and Downside");
  if (compared.some((row) => !row.valid)) fail("committed DEMO scenarios should evaluate");
  close(compared.find((row) => row.scenario === "Base")?.netIncome, -193, "Base comparison NI");
  const upsideModel = structuredClone(demo.model);
  const upsideAssumption = upsideModel.tables.Assumptions.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO");
  if (!upsideAssumption) fail("missing scenario assumption");
  upsideAssumption.fields.Value = "Upside";
  const upsideTrial = applyTrial(upsideModel, { salesQty: { salesPlanId: "SP-0001", approvedQty: 18 } });
  const upsideLive = computeIntegratedFinance(upsideTrial);
  const upsideCompared = compareFinancialScenarios(upsideModel, [{ name: "Temporary trial", model: upsideTrial }]);
  const trialRow = upsideCompared.find((row) => row.kind === "trial");
  close(trialRow?.netIncome, upsideLive.horizonTotals.netIncome ?? Number.NaN, "trial comparison uses the trial model scenario");
  close(trialRow?.revenue, upsideLive.horizonTotals.revenue ?? Number.NaN, "trial comparison revenue");
  if (Math.abs((trialRow?.netIncome ?? 0) - (compareFinancialScenarios(demo.model, [{ name: "Temporary trial", model: applyTrial(demo.model, { salesQty: { salesPlanId: "SP-0001", approvedQty: 18 } }) }]).find((row) => row.kind === "trial")?.netIncome ?? 0)) < 0.01) {
    fail("Upside trial was replaced with Base trial results");
  }
  close(computeIntegratedFinance(upsideModel).horizonTotals.netIncome, -163, "Upside committed model unchanged by trial comparison");

  const invalid = structuredClone(demo.model);
  record(invalid, "Loan Terms", "Loan ID", "LN-0002").fields["Principal Amount"] = null;
  const mixed = compareFinancialScenarios(invalid);
  if (!mixed.find((row) => row.scenario === "Base")?.valid) fail("invalid Downside blocked Base");
  if (mixed.find((row) => row.scenario === "Downside")?.valid) fail("invalid Downside was treated as valid");

  const invoiceChange = structuredClone(demo.model);
  invoiceChange.tables["Opening Invoices"].records.push({
    excelRow: 9,
    fields: {
      "Opening Invoice ID": "OI-0001",
      "Scenario ID": "Base",
      "Settlement Month": "2026-02-01",
      Account: "Customer AR",
      Counterparty: "CUST-BOXBUYER",
      Amount: 50,
      Status: "Active",
      Notes: null,
    },
  });
  const invoiced = computeIntegratedFinance(invoiceChange);
  close(invoiced.monthly[0].customerAr, 230, "opening invoice M1 AR");
  close(invoiced.monthly[1].customerCollections, 230, "opening invoice M2 collection");
  close(invoiced.monthly[1].customerAr, 0, "opening invoice M2 AR");

  const writeOffChange = structuredClone(demo.model);
  writeOffChange.tables["Receivable Write-offs"].records.push({
    excelRow: 9,
    fields: {
      "Write-off ID": "WO-0001",
      "Scenario ID": "Base",
      "Forecast Month": "2026-02-01",
      Description: "Wholesale write-off",
      Amount: 10,
      "Original Collection Month": "2026-02-01",
      Status: "Active",
      Notes: null,
    },
  });
  const written = computeIntegratedFinance(writeOffChange);
  close(written.monthly[1].customerCollections, 170, "write-off cancels collection");
  close(written.monthly[1].customerAr, 0, "write-off closing AR");
  close(written.monthly[1].otherOperating, 10, "write-off other operating");
  if (written.issues.some((item) => item.code === "WRITE-OFF EXCEEDS RECEIVABLES")) fail("valid write-off was treated as exceeding receivables");
  close(written.ratios[1].revenueGrowth === "N/A" ? null : written.ratios[1].revenueGrowth as number, -1, "M2 revenue growth");

  const horizonChange = structuredClone(demo.model);
  record(horizonChange, "Assumptions", "Assumption ID", "ASM-HORIZON").fields.Value = 12;
  const short = computeIntegratedFinance(horizonChange);
  if (short.monthly.length !== 12) fail("horizon change");
  close(short.annual.find((row) => row.label === "FY2026")?.closingCash, 827.3, "FY boundary cash");

  const trial = applyTrial(demo.model, { sellingPrice: { skuId: "SKU-STRAWBERRY-SINGLE", channelId: "CH-RETAIL", price: 6 } });
  if ((computeIntegratedFinance(trial).monthly[0].revenue ?? 0) <= 374) fail("trial price did not change live revenue");
  close(computeIntegratedFinance(demo.model).monthly[0].revenue, 374, "committed revenue unchanged by trial clone");

  const edited = structuredClone(demo.model);
  record(edited, "Loan Terms", "Loan ID", "LN-0001").fields["Principal Amount"] = 130;
  record(edited, "Opening Balances", "Account ID", "OA-CASH").fields["Opening Amount"] = 1010;
  record(edited, "Sales Plan", "Sales Plan ID", "SP-0003").fields["Payment Terms Override ID"] = "PT-CASH";
  const exported = await exportWorkbook(demoBytes, edited);
  const reimported = await importWorkbook(exported, "phase3-edit.xlsx");
  if (reimported.model.tables["Loan Terms"].records.find((row) => row.fields["Loan ID"] === "LN-0001")?.fields["Principal Amount"] !== 130) fail("loan edit not exported");
  if (reimported.model.tables["Opening Balances"].records.find((row) => row.fields["Account ID"] === "OA-CASH")?.fields["Opening Amount"] !== 1010) fail("opening cash edit not exported");
  if (reimported.model.tables["Sales Plan"].records.find((row) => row.fields["Sales Plan ID"] === "SP-0003")?.fields["Payment Terms Override ID"] !== "PT-CASH") fail("sales timing edit not exported");
  const scenario = reimported.model.tables.Assumptions.records.find((row) => row.fields["Assumption ID"] === "ASM-SCENARIO")?.fields.Value;
  if (scenario !== "Base") fail("exported active scenario");
  const committedExport = await exportWorkbook(demoBytes, demo.model);
  const committedReimport = await importWorkbook(committedExport, "phase3-trial.xlsx");
  if (committedReimport.model.tables["Channel Price Master"].records.find((row) => row.fields["Channel Price ID"] === "CP-STRAWBERRY-RETAIL")?.fields["Default Price"] !== 5) {
    fail("temporary trial was exported");
  }

  console.log("FINANCIAL PASS");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
