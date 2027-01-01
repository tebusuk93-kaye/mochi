import { readFile } from "node:fs/promises";
import path from "node:path";
import { exportWorkbook, importWorkbook } from "../src/lib/excel/workbook";
import { applyTrial, breakEvenSalesQty, computeOperationalEconomics } from "../src/lib/engine/operational";
import { computeStandardCosting } from "../src/lib/engine/standardCost";
import type { ModelState } from "../src/lib/types";

function fail(message: string): never {
  throw new Error(message);
}

function close(actual: number | null | undefined, expected: number, label: string, tolerance = 1e-8) {
  if (actual === null || actual === undefined || Math.abs(actual - expected) > tolerance) {
    fail(`${label}: expected ${expected}, got ${String(actual)}`);
  }
}

function record(model: ModelState, sheet: string, header: string, id: string) {
  const row = model.tables[sheet].records.find((item) => item.fields[header] === id);
  if (!row) fail(`missing ${sheet} ${id}`);
  return row;
}

function product(result: ReturnType<typeof computeOperationalEconomics>, productId: string, month = 1) {
  const row = result.production.find((item) => item.productId === productId && item.monthIndex === month);
  if (!row) fail(`missing production ${productId} M${month}`);
  return row;
}

async function main() {
  const demoBytes = await readFile(path.join(process.cwd(), "templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx"));
  const demo = await importWorkbook(demoBytes, "demo.xlsx");
  const base = computeOperationalEconomics(demo.model);
  const m1 = base.monthly.find((row) => row.monthIndex === 1);
  const strawberry = product(base, "PRD-STRAWBERRY");
  const matcha = product(base, "PRD-MATCHA");
  const tea = product(base, "PRD-TEA");

  close(strawberry.approvedDemand, 44, "strawberry approved demand");
  close(matcha.approvedDemand, 32, "matcha approved demand");
  close(tea.approvedDemand, 10, "tea approved demand");
  close(strawberry.plannedGrossQty, 60, "strawberry gross");
  close(strawberry.sellableQty, 54, "strawberry sellable");
  close(strawberry.requiredGrossQty, 49, "strawberry required gross");
  close(strawberry.soldQty, 44, "strawberry sold");
  close(strawberry.disposalQty, 10, "strawberry disposal");
  close(matcha.plannedGrossQty, 40, "matcha gross");
  close(matcha.sellableQty, 36, "matcha sellable");
  close(matcha.requiredGrossQty, 36, "matcha required");
  close(matcha.soldQty, 32, "matcha sold");
  close(matcha.disposalQty, 4, "matcha disposal");
  close(tea.plannedGrossQty, 10, "tea gross");
  close(tea.sellableQty, 10, "tea sellable");
  if (base.checks.dailyFeasibility !== "NOT EVALUATED") fail("monthly pools must leave daily feasibility NOT EVALUATED");
  if (base.checks.monthlyPoolCount !== 4) fail(`monthly pool count ${base.checks.monthlyPoolCount}`);

  close(base.components.find((row) => row.recipeId === "RCP-GYUHI" && row.monthIndex === 1)?.demand, 60, "gyuhi demand");
  close(base.components.find((row) => row.recipeId === "RCP-GYUHI" && row.monthIndex === 1)?.costPerUnit, 0.15, "gyuhi unit cost");
  close(m1?.directMaterials, 82, "direct materials");
  close(m1?.productionPackaging, 9, "production packaging");
  close(m1?.salePackaging, 7, "sale packaging");

  const shiratamako = base.materials.find((row) => row.materialId === "MAT-SHIRATAMAKO" && row.monthIndex === 1);
  close(shiratamako?.openingQty, 0, "opening");
  close(shiratamako?.receiptQty, 6, "receipt");
  close(shiratamako?.requiredQty, 6, "consumption");
  close(shiratamako?.shortageQty, 0, "shortage");
  close(shiratamako?.closingQty, 0, "closing");

  close(m1?.payroll, 110, "REG-13");
  const daifuku = base.overhead.find((row) => row.costPoolId === "CPOOL-DAIFUKU" && row.monthIndex === 1);
  close(daifuku?.actualDriver, 100, "daifuku driver");
  close(daifuku?.vohIncurred, 20, "VOH");
  close(daifuku?.fohIncurred, 60, "FOH");
  close(daifuku?.allocated, 50, "allocated FOH");
  close(daifuku?.unallocated, 10, "unallocated FOH");

  close(base.forecastCosts.find((row) => row.productId === "PRD-STRAWBERRY" && row.monthIndex === 1)?.costPerSellable, 3.1, "REG-17");
  close(base.forecastCosts.find((row) => row.productId === "PRD-MATCHA" && row.monthIndex === 1)?.costPerSellable, 2.54444444444444, "matcha UPC");
  close(base.forecastCosts.find((row) => row.productId === "PRD-TEA" && row.monthIndex === 1)?.costPerSellable, 1.2, "tea UPC");
  close(computeStandardCosting(demo.model).products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardCostPerSellable, 3.32222222222222, "standard comparator");

  close(m1?.manufacturingCost, 281, "REG-10");
  close(m1?.soldManufacturingCost, 229.822222222222, "REG-11");
  close(m1?.disposalCost, 41.1777777777778, "REG-12");
  close(m1?.cogs, 288, "REG-02");
  close(m1?.grossProfit, 86, "REG-03");
  close(m1?.draftRevenue, 374, "REG-01");
  close(m1?.companyContributionMargin, 256, "company CM");
  close(m1?.variableOpex, 0, "DEMO variable OPEX");
  close(m1?.companyVariableCost, 118, "company variable cost");
  close(m1?.salesLineContribution, 273.844444444444, "sales-line CM");
  if (m1?.validatedRevenue !== 374) fail("DEMO Month 1 validated revenue");
  close(base.channels.find((row) => row.id === "CH-RETAIL")?.allocatedShared, 206.368508615567, "retail shared");
  close(base.activities.find((row) => row.id === "ACT-JANUARY-MARKET")?.fullyAllocated, -124, "activity fully allocated");
  close(base.totals.sharedPool, 397.844444444444, "window shared pool");
  close(base.totals.companyGrossProfit, -34, "analysis-window company GP");
  if (base.totals.analysisWindow !== true) fail("unfiltered totals must be the analysis window");
  const strawberryProduct = base.products.find((row) => row.id === "PRD-STRAWBERRY");
  if (strawberryProduct?.revenue !== null || strawberryProduct?.contribution !== null) fail("product view must not invent revenue or contribution");
  close(strawberryProduct?.soldQty, 44, "product sold qty");
  close(strawberryProduct?.allocatedManufacturingCost, 167.4, "product allocated manufacturing");
  close(strawberryProduct?.forecastUnitCost, 3.1, "product forecast unit cost");
  close(base.skus.find((row) => row.id === "SKU-STRAWBERRY-SINGLE")?.sellingAndPackaging, 0, "SKU selling and packaging");
  close(base.channels.find((row) => row.id === "CH-RETAIL")?.activityFixed, 0, "channel direct fixed");
  close(base.activities.find((row) => row.id === "ACT-JANUARY-MARKET")?.activityFixed, 0, "activity direct fixed");

  const variableOpex = structuredClone(demo.model);
  record(variableOpex, "Operating Cost Master", "Operating Cost ID", "COST-ADMIN").fields.Behaviour = "Variable";
  const variableResult = computeOperationalEconomics(variableOpex);
  close(variableResult.monthly[0]?.variableOpex, 30, "variable OPEX included");
  close(variableResult.monthly[0]?.companyContributionMargin, 226, "company CM subtracts variable OPEX");
  if (variableResult.monthly[0]?.companyContributionMargin === 256) fail("company CM omitted variable OPEX");

  const salesChange = structuredClone(demo.model);
  record(salesChange, "Sales Plan", "Sales Plan ID", "SP-0001").fields["Approved Qty"] = 18;
  record(salesChange, "Sales Plan", "Sales Plan ID", "SP-0001").fields["Requested Qty"] = 18;
  const soldLess = computeOperationalEconomics(salesChange);
  close(product(soldLess, "PRD-STRAWBERRY").approvedDemand, 42, "sales qty change demand");
  close(product(soldLess, "PRD-STRAWBERRY").soldQty, 42, "sales qty change sold");
  if ((soldLess.monthly[0]?.draftRevenue ?? 0) >= 374) fail("sales reduction did not reduce revenue");

  const prodChange = structuredClone(demo.model);
  record(prodChange, "Production Plan", "Production Plan ID", "PP-0001").fields["Planned Gross Qty"] = 61;
  const moreProd = computeOperationalEconomics(prodChange);
  close(product(moreProd, "PRD-STRAWBERRY").plannedGrossQty, 61, "production qty");
  if ((moreProd.materials.find((row) => row.materialId === "MAT-STRAWBERRY" && row.monthIndex === 1)?.shortageQty ?? 0) <= 0) {
    fail("raising production without purchases should create a material shortage");
  }

  const purchChange = structuredClone(demo.model);
  record(purchChange, "Purchase Plan", "Purchase Plan ID", "PU-0001").fields["Purchase Qty"] = 0;
  const zeroPurchase = computeOperationalEconomics(purchChange);
  const zeroRow = zeroPurchase.materials.find((row) => row.materialId === "MAT-SHIRATAMAKO" && row.monthIndex === 1);
  if (zeroRow?.procurementStatus !== "CONFIRMED ZERO") fail(`confirmed zero status ${zeroRow?.procurementStatus}`);
  if ((zeroRow?.shortageQty ?? 0) <= 0) fail("confirmed zero purchase should shortage");

  const missingPlan = structuredClone(demo.model);
  missingPlan.tables["Purchase Plan"].records = missingPlan.tables["Purchase Plan"].records.filter((row) => row.fields["Material ID"] !== "MAT-SHIRATAMAKO");
  const missing = computeOperationalEconomics(missingPlan);
  const missingRow = missing.materials.find((row) => row.materialId === "MAT-SHIRATAMAKO" && row.monthIndex === 1);
  if (missingRow?.procurementStatus !== "MISSING PROCUREMENT PLAN") fail(`missing plan status ${missingRow?.procurementStatus}`);
  if (missingRow?.plannedPurchaseQty !== null) fail("missing plan was treated as a purchase quantity");

  const blankQty = structuredClone(demo.model);
  record(blankQty, "Purchase Plan", "Purchase Plan ID", "PU-0001").fields["Purchase Qty"] = null;
  const blank = computeOperationalEconomics(blankQty);
  if (!blank.issues.some((item) => item.message.includes("purchase quantity is missing"))) fail("blank purchase quantity was not missing");

  const wageChange = structuredClone(demo.model);
  record(wageChange, "Wage History", "Wage Record ID", "WAGE-BAKER-1").fields["Hourly Wage"] = 40;
  close(computeOperationalEconomics(wageChange).monthly[0]?.payroll, 220, "wage change payroll");

  const rentChange = structuredClone(demo.model);
  record(rentChange, "Operating Cost Master", "Operating Cost ID", "COST-KITCHEN-RENT").fields.Amount = 72;
  close(computeOperationalEconomics(rentChange).overhead.find((row) => row.costPoolId === "CPOOL-DAIFUKU" && row.monthIndex === 1)?.fohIncurred, 72, "kitchen rental");

  const priceChange = structuredClone(demo.model);
  record(priceChange, "Channel Price Master", "Channel Price ID", "CP-STRAWBERRY-RETAIL").fields["Default Price"] = 6;
  close(computeOperationalEconomics(priceChange).sales.find((row) => row.salesPlanId === "SP-0001")?.draftRevenue, 120, "selling price");

  const yieldChange = structuredClone(demo.model);
  record(yieldChange, "Production Plan", "Production Plan ID", "PP-0001").fields["Production Yield Override"] = 0.7;
  const yielded = computeOperationalEconomics(yieldChange);
  if (product(yielded, "PRD-STRAWBERRY").shortageQty <= 0) fail("70% yield should shortage strawberry");
  if (yielded.sales.find((row) => row.salesPlanId === "SP-0001")?.approvedQty !== 20) fail("shortage cut sales");
  if (yielded.monthly[0]?.validatedRevenue !== "NOT READY") fail("shortage month should not publish validated revenue");
  if (!yielded.issues.some((item) => item.code === "SHORTAGE" && item.recordId === "PP-0001" && item.href === "/production")) {
    fail("infeasible plan did not name the source production record and fix page");
  }
  if (!yielded.messages.some((item) => item.includes("approved demand exceeds sellable"))) fail("infeasible plan message missing");

  const trial = applyTrial(demo.model, { sellingPrice: { skuId: "SKU-STRAWBERRY-SINGLE", channelId: "CH-RETAIL", price: 6 } });
  close(computeOperationalEconomics(trial).sales.find((row) => row.salesPlanId === "SP-0001")?.draftRevenue, 120, "trial price");
  close(computeOperationalEconomics(demo.model).sales.find((row) => row.salesPlanId === "SP-0001")?.draftRevenue, 100, "committed price unchanged by trial clone");
  const mix = applyTrial(demo.model, { salesMix: [{ salesPlanId: "SP-0002", approvedQty: 10 }, { salesPlanId: "SP-0003", approvedQty: 8 }] });
  close(computeOperationalEconomics(mix).sales.find((row) => row.salesPlanId === "SP-0002")?.approvedQty, 10, "mix trial matcha qty");
  close(computeOperationalEconomics(demo.model).sales.find((row) => row.salesPlanId === "SP-0002")?.approvedQty, 12, "committed mix unchanged");
  const breakEven = breakEvenSalesQty(256, 52, 170);
  if (breakEven.quantity !== null || breakEven.status !== "Unavailable") fail("linear break-even quantity was published");

  const edited = structuredClone(demo.model);
  record(edited, "Production Plan", "Production Plan ID", "PP-0001").fields["Planned Gross Qty"] = 62;
  record(edited, "Purchase Plan", "Purchase Plan ID", "PU-0004").fields["Purchase Qty"] = 62;
  record(edited, "Wage History", "Wage Record ID", "WAGE-BAKER-1").fields["Hourly Wage"] = 22;
  record(edited, "Channel Price Master", "Channel Price ID", "CP-STRAWBERRY-RETAIL").fields["Default Price"] = 5.25;
  const exported = await exportWorkbook(demoBytes, edited);
  const reimported = await importWorkbook(exported, "phase2b-edit.xlsx");
  if (reimported.model.tables["Production Plan"].records.find((row) => row.fields["Production Plan ID"] === "PP-0001")?.fields["Planned Gross Qty"] !== 62) fail("production edit not exported");
  if (reimported.model.tables["Purchase Plan"].records.find((row) => row.fields["Purchase Plan ID"] === "PU-0004")?.fields["Purchase Qty"] !== 62) fail("purchase edit not exported");
  if (reimported.model.tables["Wage History"].records.find((row) => row.fields["Wage Record ID"] === "WAGE-BAKER-1")?.fields["Hourly Wage"] !== 22) fail("wage edit not exported");
  if (reimported.model.tables["Channel Price Master"].records.find((row) => row.fields["Channel Price ID"] === "CP-STRAWBERRY-RETAIL")?.fields["Default Price"] !== 5.25) fail("price edit not exported");
  const committedExport = await exportWorkbook(demoBytes, demo.model);
  const committedReimport = await importWorkbook(committedExport, "phase2b-trial-unexported.xlsx");
  if (committedReimport.model.tables["Sales Plan"].records.find((row) => row.fields["Sales Plan ID"] === "SP-0002")?.fields["Approved Qty"] !== 12) {
    fail("temporary product-mix trial was exported");
  }
  if (committedReimport.model.tables["Channel Price Master"].records.find((row) => row.fields["Channel Price ID"] === "CP-STRAWBERRY-RETAIL")?.fields["Default Price"] !== 5) {
    fail("temporary trial price was exported");
  }

  console.log("OPERATIONAL PASS");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
