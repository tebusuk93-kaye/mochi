import type { CellValue, DataRecord, ModelState } from "../types";
import { findById, inWindow, isoDate, monthIndex, nameOf, num, records, text } from "./values";
import type { CostIssue } from "./standardCost";

export type OperationalOptions = {
  scenario?: string | null;
  monthIndex?: number | null;
};

export type TrialPatch = {
  sellingPrice?: { skuId: string; channelId: string; price: number } | null;
  salesQty?: { salesPlanId: string; approvedQty: number } | null;
  salesMix?: { salesPlanId: string; approvedQty: number }[] | null;
  productionQty?: { productionPlanId: string; grossQty: number } | null;
  yield?: { productId: string; yield: number } | null;
  labourHours?: { shiftPlanId: string; hours: number; employees?: number } | null;
  wage?: { roleId: string; hourlyWage: number } | null;
  kitchenRental?: number | null;
  materialCost?: { materialId: string; purchasePrice: number } | null;
  procurementQty?: { purchasePlanId: string; qty: number } | null;
  activityFixed?: { activityId: string; amount: number } | null;
};

export type SalesExpansionRow = {
  salesPlanId: string;
  monthIndex: number;
  supplyPoolId: string;
  activityId: string | null;
  channelId: string | null;
  skuId: string;
  productId: string;
  qtyPerSku: number;
  requestedPhysicalQty: number | null;
  approvedPhysicalQty: number | null;
  grain: string;
};

export type ProductPlanRow = {
  grain: string;
  operationalKeyId: string;
  monthIndex: number;
  month: string | null;
  supplyPoolId: string;
  productId: string;
  productName: string;
  productionPlanIds: string[];
  granularity: string | null;
  dailyFeasibility: "EVALUATED" | "NOT EVALUATED";
  plannedGrossQty: number;
  requiredGrossQty: number | null;
  abnormalQty: number;
  normalDefects: number;
  sellableQty: number;
  requestedDemand: number;
  approvedDemand: number;
  shortageQty: number;
  unfulfilledDemand: number;
  soldQty: number;
  disposalQty: number;
  yield: number | null;
  recipeVersionId: string | null;
  costPoolId: string | null;
  overheadDriver: number;
  validation: string;
  messages: string[];
};

export type MaterialRequirementRow = {
  monthIndex: number;
  materialId: string;
  materialName: string;
  recipeQty: number;
  packagingQty: number;
  requiredQty: number;
  openingQty: number | null;
  receiptQty: number | null;
  availableQty: number | null;
  plannedPurchaseQty: number | null;
  procurementStatus: "PLANNED" | "CONFIRMED ZERO" | "MISSING PROCUREMENT PLAN" | "NO REQUIREMENT";
  shortageQty: number;
  surplusQty: number;
  issueRate: number | null;
  purchaseCost: number | null;
  closingQty: number | null;
};

export type ForecastUnitCost = {
  operationalKeyId: string;
  monthIndex: number;
  productId: string;
  productName: string;
  grossQty: number;
  sellableQty: number;
  materialCost: number | null;
  directLabour: number | null;
  indirectLabour: number | null;
  variableOverhead: number | null;
  fixedOverhead: number | null;
  productionPackaging: number | null;
  totalManufacturingCost: number | null;
  abnormalLossCost: number | null;
  unabsorbedCost: number | null;
  allocatedManufacturingCost: number | null;
  costPerSellable: number | null;
  soldManufacturingCost: number | null;
  disposalCost: number | null;
  variableCostPerSellable: number | null;
};

export type SalesLineEconomics = {
  salesPlanId: string;
  monthIndex: number;
  activityId: string | null;
  channelId: string | null;
  skuId: string;
  skuName: string;
  requestedQty: number | null;
  approvedQty: number | null;
  netUnitPrice: number | null;
  draftRevenue: number | null;
  processingFees: number | null;
  soldManufacturingCost: number | null;
  variableManufacturingCost: number | null;
  salePackaging: number | null;
  directCost: number | null;
  grossProfit: number | null;
  contribution: number | null;
  status: string;
};

export type ProfitabilityRow = {
  id: string;
  name: string;
  salesQty: number | null;
  grossQty: number | null;
  sellableQty: number | null;
  soldQty: number | null;
  disposalQty: number | null;
  allocatedManufacturingCost: number | null;
  forecastUnitCost: number | null;
  revenue: number | null;
  soldManufacturingCost: number | null;
  salePackaging: number | null;
  sellingAndPackaging: number | null;
  processingFees: number | null;
  activityFixed: number | null;
  contribution: number | null;
  contributionMargin: number | null | "N/A";
  contributionAfterDirectFixed: number | null;
  allocatedShared: number | null;
  fullyAllocated: number | null;
};

export type MonthlyTotals = {
  monthIndex: number;
  ready: boolean;
  draftRevenue: number | null;
  validatedRevenue: number | null | "NOT READY";
  revenue: number | null;
  manufacturingCost: number | null;
  soldManufacturingCost: number | null;
  disposalCost: number | null;
  abnormalLossCost: number | null;
  unallocatedOverhead: number | null;
  unallocatedPayroll: number | null;
  salePackaging: number | null;
  materialDisposal: number | null;
  cogs: number | null;
  grossProfit: number | null;
  variableCost: number | null;
  variableOpex: number | null;
  companyVariableCost: number | null;
  processingFees: number | null;
  companyContributionMargin: number | null;
  salesLineContribution: number | null;
  payroll: number | null;
  opex: number | null;
  directMaterials: number | null;
  productionPackaging: number | null;
};

export type OperationalResult = {
  scenario: string;
  monthIndex: number | null;
  horizon: number;
  forecastStart: string | null;
  issues: CostIssue[];
  messages: string[];
  salesExpansion: SalesExpansionRow[];
  production: ProductPlanRow[];
  materials: MaterialRequirementRow[];
  sessions: { sessionId: string; monthIndex: number; costPoolId: string | null; sessions: number; kitchenHours: number; inUse: boolean }[];
  labour: { shiftPlanId: string; monthIndex: number; hours: number | null; loadedPayroll: number | null; allocated: number | null; unallocated: number | null; classification: string | null }[];
  overhead: { costPoolId: string; monthIndex: number; vohIncurred: number; fohIncurred: number; allocated: number; unallocated: number; actualDriver: number; normalCapacity: number | null }[];
  forecastCosts: ForecastUnitCost[];
  sales: SalesLineEconomics[];
  monthly: MonthlyTotals[];
  products: ProfitabilityRow[];
  skus: ProfitabilityRow[];
  channels: ProfitabilityRow[];
  activities: ProfitabilityRow[];
  totals: {
    revenue: number | null;
    draftRevenue: number | null;
    validatedRevenue: number | null | "NOT READY";
    productionCost: number | null;
    sellingCost: number | null;
    contribution: number | null;
    salesLineContribution: number | null;
    companyContributionMargin: number | null;
    contributionMargin: number | null | "N/A";
    companyGrossProfit: number | null;
    analysisWindow: boolean;
    requiredGross: number | null;
    plannedGross: number | null;
    shortageMaterials: number;
    labourHours: number | null;
    sharedPool: number | null;
    directMaterials: number | null;
    productionPackaging: number | null;
    salePackaging: number | null;
  };
  checks: {
    dailyFeasibility: "EVALUATED" | "NOT EVALUATED";
    monthlyPoolCount: number;
    operationsReady: boolean;
  };
  components: { recipeId: string; monthIndex: number; demand: number; costPerUnit: number | null }[];
};

type Selected = { row: DataRecord; recordId: string } | { error: CostIssue } | null;

function issue(code: string, message: string, sheet?: string, recordId?: string, href?: string): CostIssue {
  return { code, message, sheet, recordId, href };
}

function assumptionMap(model: ModelState, scenario: string): Map<string, CellValue> {
  const values = new Map<string, CellValue>();
  for (const record of records(model, "Assumptions")) {
    const id = text(record.fields["Assumption ID"]);
    if (id) values.set(id, record.fields.Value ?? null);
  }
  for (const record of records(model, "Assumption Overrides")) {
    const id = text(record.fields["Assumption ID"]);
    if (id && text(record.fields["Scenario ID"]) === scenario) values.set(id, record.fields["Override Value"] ?? null);
  }
  return values;
}

function planScenario(model: ModelState, sheet: string, selected: string): string {
  if (selected === "Base") return "Base";
  const own = records(model, sheet).some((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === selected);
  return own ? selected : "Base";
}

function openingScenario(model: ModelState, selected: string): string {
  if (selected === "Base") return "Base";
  const own = records(model, "Opening Inventory").some((row) => text(row.fields["Scenario ID"]) === selected);
  return own ? selected : "Base";
}

function monthOf(value: CellValue | undefined, start: string | null): number | null {
  const date = isoDate(value);
  if (!date || !start) return null;
  return monthIndex(date, start);
}

function monthDate(start: string, index: number): string {
  const [year, month] = start.split("-").map(Number);
  const date = new Date(Date.UTC(year, month - 1 + index - 1, 1));
  return date.toISOString().slice(0, 10);
}

function selectEffective(rows: DataRecord[], scenario: string, asOf: string, keyOf: (row: DataRecord) => string | null, idHeader: string, key: string, sheet: string): Selected {
  const applicable = rows.filter((row) => {
    if (text(row.fields.Status) !== "Active") return false;
    const rowScenario = text(row.fields["Scenario ID"]);
    if (rowScenario !== "Base" && rowScenario !== scenario) return false;
    if (!inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"])) return false;
    return keyOf(row) === key;
  });
  const scenarioRows = applicable.filter((row) => text(row.fields["Scenario ID"]) === scenario && scenario !== "Base");
  const baseRows = applicable.filter((row) => text(row.fields["Scenario ID"]) === "Base");
  const chosen = scenario !== "Base" && scenarioRows.length > 0 ? scenarioRows : baseRows;
  if (chosen.length === 0) return null;
  if (chosen.length > 1) return { error: issue("OVERLAP", `${sheet} has overlapping active records for ${key} on ${asOf}.`, sheet, key) };
  return { row: chosen[0], recordId: text(chosen[0].fields[idHeader]) ?? key };
}

function unitInfo(model: ModelState, unit: string | null): { dimension: string; factor: number } | null {
  if (!unit) return null;
  const record = records(model, "Unit Conversion Master").find((row) => text(row.fields.Unit) === unit);
  const dimension = text(record?.fields.Dimension);
  const factor = num(record?.fields["Factor to Base Unit"]);
  if (!record || !dimension || factor === null || factor <= 0) return null;
  return { dimension, factor };
}

function conversionFactor(model: ModelState, inputType: string | null, consumptionUnit: string | null, inputBaseUnit: string | null, override: CellValue | undefined): number | null {
  if (inputType === "Component" && consumptionUnit === "batch") return 1;
  const overrideNumber = num(override);
  if (overrideNumber !== null) return overrideNumber > 0 ? overrideNumber : null;
  const consumption = unitInfo(model, consumptionUnit);
  const input = unitInfo(model, inputBaseUnit);
  if (!consumption || !input || consumption.dimension !== input.dimension) return null;
  return consumption.factor / input.factor;
}

function baseUnitsPerPurchaseUnit(model: ModelState, purchaseUnit: string | null, baseUnit: string | null, packageUnits: CellValue | undefined): number | null {
  const purchase = unitInfo(model, purchaseUnit);
  const base = unitInfo(model, baseUnit);
  if (purchase && base && purchase.dimension === base.dimension) return purchase.factor / base.factor;
  const packed = num(packageUnits);
  return packed !== null && packed > 0 ? packed : purchase && base ? null : 1;
}

function taxRate(model: ModelState, treatmentId: string | null, asOf: string, registered: boolean): number {
  if (!registered || !treatmentId) return 0;
  return scheduledTaxRate(model, treatmentId, asOf);
}

function scheduledTaxRate(model: ModelState, treatmentId: string | null, asOf: string): number {
  if (!treatmentId) return 0;
  const changes = records(model, "Tax Rate Changes").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Tax Treatment ID or INCOME"]) === treatmentId && inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"] ?? null));
  if (changes.length === 1) return num(changes[0].fields["Tax Rate"]) ?? 0;
  return num(findById(model, "Tax Treatment Master", "Tax Treatment ID", treatmentId)?.fields["Tax Rate"]) ?? 0;
}

function recoverableShare(model: ModelState, treatmentId: string | null, asOf: string, registered: boolean): number {
  if (!registered || !treatmentId) return 0;
  return scheduledRecoverableShare(model, treatmentId, asOf);
}

function scheduledRecoverableShare(model: ModelState, treatmentId: string | null, asOf: string): number {
  if (!treatmentId) return 0;
  const changes = records(model, "Tax Rate Changes").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Tax Treatment ID or INCOME"]) === treatmentId && inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"] ?? null));
  if (changes.length === 1) return num(changes[0].fields["Recoverable Share"]) ?? 0;
  return num(findById(model, "Tax Treatment Master", "Tax Treatment ID", treatmentId)?.fields["Recoverable Share"]) ?? 0;
}

function standardProductYield(model: ModelState, productId: string, defaultYield: number | null): number | null {
  const product = findById(model, "Physical Product Master", "Physical Product ID", productId);
  if (!product) return defaultYield;
  if (product.fields["Production Yield Override"] !== null && product.fields["Production Yield Override"] !== "") {
    return num(product.fields["Production Yield Override"]);
  }
  return defaultYield;
}

function roundDown(value: number): number {
  return Math.floor(value + 1e-9);
}

function roundUp(value: number): number {
  return Math.ceil(value - 1e-9);
}

function add(map: Map<string, number>, key: string, value: number) {
  map.set(key, (map.get(key) ?? 0) + value);
}

function applySalesQty(model: ModelState, salesPlanId: string, approvedQty: number) {
  const row = model.tables["Sales Plan"]?.records.find((item) => item.fields["Sales Plan ID"] === salesPlanId);
  if (!row) return;
  row.fields["Approved Qty"] = approvedQty;
  if (typeof row.fields["Requested Qty"] === "number" && approvedQty > row.fields["Requested Qty"]) {
    row.fields["Requested Qty"] = approvedQty;
  }
}

export function applyTrial(model: ModelState, trial: TrialPatch): ModelState {
  const next = structuredClone(model);
  if (trial.sellingPrice) {
    const row = next.tables["Channel Price Master"]?.records.find((item) => item.fields["Selling SKU ID"] === trial.sellingPrice?.skuId && item.fields["Channel ID"] === trial.sellingPrice?.channelId && item.fields.Status === "Active");
    if (row) row.fields["Default Price"] = trial.sellingPrice.price;
  }
  if (trial.salesQty) applySalesQty(next, trial.salesQty.salesPlanId, trial.salesQty.approvedQty);
  for (const mix of trial.salesMix ?? []) applySalesQty(next, mix.salesPlanId, mix.approvedQty);
  if (trial.productionQty) {
    const row = next.tables["Production Plan"]?.records.find((item) => item.fields["Production Plan ID"] === trial.productionQty?.productionPlanId);
    if (row) row.fields["Planned Gross Qty"] = trial.productionQty.grossQty;
  }
  if (trial.yield) {
    const row = next.tables["Physical Product Master"]?.records.find((item) => item.fields["Physical Product ID"] === trial.yield?.productId);
    if (row) row.fields["Production Yield Override"] = trial.yield.yield;
    for (const line of next.tables["Production Plan"]?.records ?? []) {
      if (line.fields["Physical Product ID"] === trial.yield.productId) line.fields["Production Yield Override"] = trial.yield.yield;
    }
  }
  if (trial.labourHours) {
    const row = next.tables["Shift Plan"]?.records.find((item) => item.fields["Shift Plan ID"] === trial.labourHours?.shiftPlanId);
    if (row) {
      row.fields["Paid Hours per Employee"] = trial.labourHours.hours;
      if (trial.labourHours.employees !== undefined) row.fields.Employees = trial.labourHours.employees;
    }
  }
  if (trial.wage) {
    const row = next.tables["Wage History"]?.records.find((item) => item.fields["Labour Role ID"] === trial.wage?.roleId && item.fields.Status === "Active");
    if (row) row.fields["Hourly Wage"] = trial.wage.hourlyWage;
  }
  if (trial.kitchenRental !== undefined && trial.kitchenRental !== null) {
    const row = next.tables["Operating Cost Master"]?.records.find((item) => item.fields["Operating Cost ID"] === "COST-KITCHEN-RENT");
    if (row) row.fields.Amount = trial.kitchenRental;
  }
  if (trial.materialCost) {
    const row = next.tables["Supplier Price Master"]?.records.find((item) => item.fields["Material ID"] === trial.materialCost?.materialId && item.fields.Status === "Active");
    if (row) row.fields["Purchase Price"] = trial.materialCost.purchasePrice;
  }
  if (trial.procurementQty) {
    const row = next.tables["Purchase Plan"]?.records.find((item) => item.fields["Purchase Plan ID"] === trial.procurementQty?.purchasePlanId);
    if (row) row.fields["Purchase Qty"] = trial.procurementQty.qty;
  }
  if (trial.activityFixed) {
    const existing = next.tables["OPEX Plan"]?.records.find((item) => item.fields["Activity ID"] === trial.activityFixed?.activityId && item.fields.Status === "Active");
    if (existing) existing.fields["Fixed Amount Override"] = trial.activityFixed.amount;
  }
  return next;
}

export function computeOperationalEconomics(model: ModelState, options: OperationalOptions = {}): OperationalResult {
  const issues: CostIssue[] = [];
  const messages: string[] = [];
  const selectedScenario = options.scenario || text(records(model, "Assumptions").find((row) => text(row.fields["Assumption ID"]) === "ASM-SCENARIO")?.fields.Value) || "Base";
  const assumptions = assumptionMap(model, selectedScenario);
  const forecastStart = isoDate(assumptions.get("ASM-FORECAST-START") ?? null);
  const horizon = num(assumptions.get("ASM-HORIZON") ?? null) ?? 36;
  const burdenDefault = num(assumptions.get("ASM-BURDEN") ?? null);
  const defaultYield = num(assumptions.get("ASM-YIELD") ?? null);
  const registered = text(assumptions.get("ASM-TAX-REG") ?? null) === "Registered";
  const defaultBasis = text(assumptions.get("ASM-TAX-BASIS") ?? null);
  const allocationMethod = text(assumptions.get("ASM-ALLOC") ?? null);
  const analysisFrom = isoDate(assumptions.get("ASM-ANALYSIS-FROM") ?? null);
  const analysisTo = isoDate(assumptions.get("ASM-ANALYSIS-TO") ?? null);
  const fromMonth = analysisFrom && forecastStart ? monthIndex(analysisFrom, forecastStart) : 1;
  const toMonth = analysisTo && forecastStart ? monthIndex(analysisTo, forecastStart) : horizon;
  const focusMonth = options.monthIndex ?? null;

  if (!forecastStart) issues.push(issue("MISSING", "Forecast start is missing.", "Assumptions", "ASM-FORECAST-START", "/assumptions"));
  if (burdenDefault === null) issues.push(issue("MISSING", "Default employer burden is missing.", "Assumptions", "ASM-BURDEN", "/assumptions"));
  if (defaultYield === null) issues.push(issue("MISSING", "Default production yield is missing.", "Assumptions", "ASM-YIELD", "/assumptions"));

  const salesScenario = planScenario(model, "Sales Plan", selectedScenario);
  const prodScenario = planScenario(model, "Production Plan", selectedScenario);
  const shiftScenario = planScenario(model, "Shift Plan", selectedScenario);
  const purchScenario = planScenario(model, "Purchase Plan", selectedScenario);
  const dispScenario = planScenario(model, "Material Disposal Plan", selectedScenario);
  const opexScenario = planScenario(model, "OPEX Plan", selectedScenario);
  const openScenario = openingScenario(model, selectedScenario);

  const compositions = records(model, "SKU Composition").filter((row) => text(row.fields.Status) === "Active");
  const salesRows = records(model, "Sales Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === salesScenario);
  const prodRows = records(model, "Production Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === prodScenario);
  const shiftRows = records(model, "Shift Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === shiftScenario);
  const purchRows = records(model, "Purchase Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === purchScenario);
  const dispRows = records(model, "Material Disposal Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === dispScenario);
  const opexRows = records(model, "OPEX Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === opexScenario);

  const salesExpansion: SalesExpansionRow[] = [];
  const salesMeta = new Map<string, { month: number; pool: string; sku: string; activity: string | null; channel: string | null; requested: number | null; approved: number | null; orders: number; date: string }>();

  for (const sale of salesRows) {
    const salesPlanId = text(sale.fields["Sales Plan ID"]);
    const skuId = text(sale.fields["Selling SKU ID"]);
    const poolId = text(sale.fields["Supply Pool ID"]);
    const month = monthOf(sale.fields["Forecast Month"], forecastStart);
    if (!salesPlanId || !skuId || !poolId || !month || !forecastStart) {
      issues.push(issue("MISSING", `${salesPlanId ?? "Sales line"} is missing SKU, pool or month.`, "Sales Plan", salesPlanId ?? "", "/sales"));
      continue;
    }
    const requested = num(sale.fields["Requested Qty"]);
    const approved = num(sale.fields["Approved Qty"]);
    if (requested === null) issues.push(issue("MISSING INPUT", `${salesPlanId} requested quantity is missing.`, "Sales Plan", salesPlanId, "/sales"));
    if (approved === null) issues.push(issue("MISSING INPUT", `${salesPlanId} approved quantity is missing.`, "Sales Plan", salesPlanId, "/sales"));
    if (requested !== null && approved !== null && approved > requested) {
      issues.push(issue("INVALID", `${salesPlanId} approved quantity exceeds requested quantity.`, "Sales Plan", salesPlanId, "/sales"));
    }
    const pool = findById(model, "Supply Pool Master", "Supply Pool ID", poolId);
    const granularity = text(pool?.fields["Period Granularity"]);
    if (granularity && granularity !== "Day") {
      messages.push(`${poolId} is a monthly supply pool. Monthly feasibility is not proof of daily feasibility.`);
    }
    const asOf = isoDate(sale.fields["Transaction Date"]) || (granularity === "Day" ? isoDate(pool?.fields["Supply Date"]) : null) || isoDate(sale.fields["Forecast Month"]) || monthDate(forecastStart, month);
    salesMeta.set(salesPlanId, {
      month,
      pool: poolId,
      sku: skuId,
      activity: text(sale.fields["Activity ID"]),
      channel: text(sale.fields["Channel ID"]),
      requested,
      approved,
      orders: num(sale.fields["Order Count"]) ?? 0,
      date: asOf,
    });
    const lines = compositions.filter((row) => text(row.fields["Selling SKU ID"]) === skuId);
    if (lines.length === 0) issues.push(issue("MISSING", `${skuId} has no active SKU composition.`, "SKU Composition", skuId, "/products"));
    for (const line of lines) {
      const productId = text(line.fields["Physical Product ID"]);
      const qty = num(line.fields["Qty per SKU"]);
      if (!productId || qty === null) {
        issues.push(issue("MISSING", `${text(line.fields["Composition ID"]) ?? skuId} composition quantity is missing.`, "SKU Composition", skuId, "/products"));
        continue;
      }
      salesExpansion.push({
        salesPlanId,
        monthIndex: month,
        supplyPoolId: poolId,
        activityId: text(sale.fields["Activity ID"]),
        channelId: text(sale.fields["Channel ID"]),
        skuId,
        productId,
        qtyPerSku: qty,
        requestedPhysicalQty: requested === null ? null : requested * qty,
        approvedPhysicalQty: approved === null ? null : approved * qty,
        grain: `${month}|${poolId}|${productId}`,
      });
    }
  }

  type ProdLine = {
    id: string;
    month: number;
    pool: string;
    session: string | null;
    product: string;
    yield: number | null;
    planned: number | null;
    abnormal: number;
    method: string | null;
    versionId: string | null;
    costPoolId: string | null;
    weight: number;
    grain: string;
    gross: number;
    sellable: number;
    defects: number;
    abnormalUsed: number;
  };
  const prodLines: ProdLine[] = [];
  const demandByGrain = new Map<string, { requested: number; approved: number }>();
  for (const row of salesExpansion) {
    const current = demandByGrain.get(row.grain) ?? { requested: 0, approved: 0 };
    current.requested += row.requestedPhysicalQty ?? 0;
    current.approved += row.approvedPhysicalQty ?? 0;
    demandByGrain.set(row.grain, current);
  }

  for (const line of prodRows) {
    const id = text(line.fields["Production Plan ID"]);
    const productId = text(line.fields["Physical Product ID"]);
    const poolId = text(line.fields["Supply Pool ID"]);
    const month = monthOf(line.fields["Forecast Month"], forecastStart);
    if (!id || !productId || !poolId || !month || !forecastStart) {
      issues.push(issue("MISSING", `${id ?? "Production line"} is missing product, pool or month.`, "Production Plan", id ?? "", "/production"));
      continue;
    }
    const product = findById(model, "Physical Product Master", "Physical Product ID", productId);
    const pool = findById(model, "Supply Pool Master", "Supply Pool ID", poolId);
    const granularity = text(pool?.fields["Period Granularity"]);
    const asOf = isoDate(line.fields["Production Date"]) || (granularity === "Day" ? isoDate(pool?.fields["Supply Date"]) : null) || isoDate(line.fields["Forecast Month"]) || monthDate(forecastStart, month);
    const yieldOverride = num(line.fields["Production Yield Override"]);
    const productYield = num(product?.fields["Production Yield Override"]);
    const yieldValue = line.fields["Production Yield Override"] !== null && line.fields["Production Yield Override"] !== ""
      ? yieldOverride
      : product?.fields["Production Yield Override"] !== null && product?.fields["Production Yield Override"] !== ""
        ? productYield
        : defaultYield;
    if (yieldValue === null || yieldValue <= 0 || yieldValue > 1) {
      issues.push(issue("INVALID YIELD", `${id} production yield is missing or outside 0 to 1.`, "Production Plan", id, "/production"));
    }
    const planned = num(line.fields["Planned Gross Qty"]);
    const method = text(product?.fields["Production Method"]);
    if (planned === null && method !== "Made to order") {
      issues.push(issue("MISSING INPUT", `${id} planned gross quantity is missing.`, "Production Plan", id, "/production"));
    }
    if (method === "Made to order" && line.fields["Planned Gross Qty"] !== null && line.fields["Planned Gross Qty"] !== "") {
      issues.push(issue("MADE TO ORDER CONFLICT", `${id} is made to order and must leave planned gross quantity blank.`, "Production Plan", id, "/production"));
    }
    const abnormalRaw = line.fields["Abnormal Loss Qty"];
    const abnormal = abnormalRaw === null || abnormalRaw === "" ? 0 : num(abnormalRaw) ?? 0;
    if (abnormal < 0) issues.push(issue("INVALID", `${id} abnormal loss is negative.`, "Production Plan", id, "/production"));
    const recipeId = text(product?.fields["Recipe ID"]);
    const version = recipeId ? selectEffective(records(model, "Recipe Version Register"), selectedScenario, asOf, (row) => text(row.fields["Recipe ID"]), "Recipe Version ID", recipeId, "Recipe Version Register") : null;
    if (version && "error" in version) issues.push(version.error);
    const grain = `${month}|${poolId}|${productId}`;
    const approved = demandByGrain.get(grain)?.approved ?? 0;
    let gross = planned ?? 0;
    if (method === "Made to order") {
      const sameGrain = prodRows.filter((row) => {
        const rowProduct = text(row.fields["Physical Product ID"]);
        const rowPool = text(row.fields["Supply Pool ID"]);
        const rowMonth = monthOf(row.fields["Forecast Month"], forecastStart);
        return rowProduct === productId && rowPool === poolId && rowMonth === month;
      });
      if (sameGrain.length > 1) {
        issues.push(issue("MADE TO ORDER CONFLICT", `${id} shares a made-to-order grain with another production line.`, "Production Plan", id, "/production"));
      }
      gross = yieldValue && yieldValue > 0 && approved > 0 ? roundUp(approved / yieldValue) + abnormal : 0;
    }
    if (abnormal > gross) issues.push(issue("LOSS EXCEEDS GROSS", `${id} abnormal loss exceeds gross quantity.`, "Production Plan", id, "/production"));
    const abnormalUsed = Math.min(Math.max(abnormal, 0), gross);
    const sellable = yieldValue && yieldValue > 0 ? roundDown((gross - abnormalUsed) * yieldValue) : 0;
    const defects = gross - abnormalUsed - sellable;
    prodLines.push({
      id,
      month,
      pool: poolId,
      session: text(line.fields["Production Session ID"]),
      product: productId,
      yield: yieldValue,
      planned,
      abnormal,
      method,
      versionId: version && !("error" in version) ? version.recordId : null,
      costPoolId: text(product?.fields["Cost Pool ID"]),
      weight: num(product?.fields["Overhead Driver Weight"]) ?? 1,
      grain,
      gross,
      sellable,
      defects,
      abnormalUsed,
    });
  }

  const grains = new Set<string>([...prodLines.map((line) => line.grain), ...demandByGrain.keys()]);
  const production: ProductPlanRow[] = [];
  for (const grain of [...grains].sort()) {
    const [monthText, poolId, productId] = grain.split("|");
    const month = Number(monthText);
    const lines = prodLines.filter((line) => line.grain === grain);
    const pool = findById(model, "Supply Pool Master", "Supply Pool ID", poolId);
    const granularity = text(pool?.fields["Period Granularity"]);
    const dailyFeasibility = granularity === "Day" ? "EVALUATED" : "NOT EVALUATED";
    const gross = lines.reduce((sum, line) => sum + line.gross, 0);
    const abnormal = lines.reduce((sum, line) => sum + line.abnormalUsed, 0);
    const sellable = lines.reduce((sum, line) => sum + line.sellable, 0);
    const defects = lines.reduce((sum, line) => sum + line.defects, 0);
    const demand = demandByGrain.get(grain) ?? { requested: 0, approved: 0 };
    const planningYield = lines[0]?.yield ?? defaultYield;
    const standardYield = standardProductYield(model, productId, defaultYield);
    const required = standardYield && standardYield > 0 ? roundUp(demand.approved / standardYield) : null;
    const shortage = Math.max(0, demand.approved - sellable);
    const unfulfilled = Math.max(0, demand.requested - sellable);
    const sold = Math.min(demand.approved, sellable);
    const disposal = sellable - sold;
    const rowMessages: string[] = [];
    if (dailyFeasibility === "NOT EVALUATED") rowMessages.push("Daily feasibility is not evaluated for this monthly supply pool.");
    if (shortage > 0) rowMessages.push(`Approved demand exceeds sellable quantity by ${shortage}.`);
    if (required !== null && gross + 1e-9 < required) rowMessages.push(`Required gross production is ${required}; planned gross is ${gross}.`);
    if (lines.length === 0 && demand.approved > 0) rowMessages.push("Demand exists with no production line for this pool and product.");
    const versions = new Set(lines.map((line) => line.versionId).filter(Boolean));
    let validation = "OK";
    if (versions.size > 1) validation = "MIXED RECIPE VERSIONS";
    else if (shortage > 0) validation = "SHORTAGE";
    else if (lines.length === 0 && demand.approved > 0) validation = "NO PRODUCTION";
    production.push({
      grain,
      operationalKeyId: `${selectedScenario}|${forecastStart ? monthDate(forecastStart, month).slice(0, 7) : `M${month}`}|${poolId}|${productId}`,
      monthIndex: month,
      month: forecastStart ? monthDate(forecastStart, month) : null,
      supplyPoolId: poolId,
      productId,
      productName: nameOf(model, "Physical Product Master", "Physical Product ID", "Product Name", productId),
      productionPlanIds: lines.map((line) => line.id),
      granularity,
      dailyFeasibility,
      plannedGrossQty: gross,
      requiredGrossQty: required,
      abnormalQty: abnormal,
      normalDefects: defects,
      sellableQty: sellable,
      requestedDemand: demand.requested,
      approvedDemand: demand.approved,
      shortageQty: shortage,
      unfulfilledDemand: unfulfilled,
      soldQty: sold,
      disposalQty: disposal,
      yield: planningYield,
      recipeVersionId: lines[0]?.versionId ?? null,
      costPoolId: lines[0]?.costPoolId ?? text(findById(model, "Physical Product Master", "Physical Product ID", productId)?.fields["Cost Pool ID"]),
      overheadDriver: lines.reduce((sum, line) => sum + line.gross * line.weight, 0),
      validation,
      messages: rowMessages,
    });
    const sourceId = lines[0]?.id ?? `${poolId}|${productId}`;
    if (shortage > 0) {
      issues.push(issue("SHORTAGE", `${nameOf(model, "Physical Product Master", "Physical Product ID", "Product Name", productId)} approved demand exceeds sellable quantity by ${shortage}. Sales are not reduced. Increase planned gross, restore yield, or reduce approved sales.`, "Production Plan", sourceId, "/production"));
      messages.push(`${sourceId}: approved demand exceeds sellable quantity by ${shortage}. Fix the production line or the related sales quantity.`);
    }
    if (lines.length === 0 && demand.approved > 0) {
      issues.push(issue("NO PRODUCTION", `${productId} has approved demand in ${poolId} and no production line.`, "Sales Plan", productId, "/sales"));
      messages.push(`${productId} in ${poolId} has demand and no production line. Add a production line or remove the sales demand.`);
    }
    if (versions.size > 1) {
      issues.push(issue("MIXED RECIPE VERSIONS", `${sourceId} uses more than one recipe version on the same operational key.`, "Production Plan", sourceId, "/production"));
    }
    if (required !== null && gross + 1e-9 < required) {
      messages.push(`${sourceId}: required gross production is ${required}; planned gross is ${gross}. Raise planned gross or reduce approved demand.`);
    }
  }

  const finishedDemand = new Map<string, number>();
  for (const key of production) {
    if (!key.recipeVersionId || key.plannedGrossQty === 0) continue;
    const versionRow = records(model, "Recipe Version Register").findIndex((row) => text(row.fields["Recipe Version ID"]) === key.recipeVersionId) + 1;
    add(finishedDemand, `${versionRow}|${key.monthIndex}`, key.plannedGrossQty);
  }

  const versionById = new Map(records(model, "Recipe Version Register").map((row, index) => [text(row.fields["Recipe Version ID"]) ?? "", { row, index: index + 1 }]));
  const qtyPerOutput = new Map<string, number>();
  for (const line of records(model, "Recipe Composition")) {
    if (text(line.fields.Status) !== "Active") continue;
    const versionId = text(line.fields["Recipe Version ID"]);
    const version = versionId ? versionById.get(versionId) : undefined;
    const batch = num(version?.row.fields["Batch Output Qty"]);
    const qty = num(line.fields["Consumption Qty per Batch"]);
    const inputType = text(line.fields["Input Type"]);
    const inputId = text(line.fields["Input ID"]);
    const baseUnit = inputType === "Component"
      ? text(findById(model, "Recipe Master", "Recipe ID", inputId)?.fields["Output Unit"])
      : text(findById(model, "Ingredients Master", "Material ID", inputId)?.fields["Base Unit"]);
    const factor = conversionFactor(model, inputType, text(line.fields["Consumption Unit"]), baseUnit, line.fields["Conversion Override"]);
    if (!versionId || !batch || qty === null || factor === null) continue;
    qtyPerOutput.set(text(line.fields["Recipe Line ID"]) ?? "", (qty * factor) / batch);
  }

  const componentDemand = new Map<string, number>();
  for (const line of records(model, "Recipe Composition")) {
    if (text(line.fields.Status) !== "Active" || text(line.fields["Input Type"]) !== "Component") continue;
    const versionId = text(line.fields["Recipe Version ID"]);
    const parent = versionId ? versionById.get(versionId) : undefined;
    if (!parent || text(parent.row.fields["Recipe Type"]) === "Component") continue;
    for (let month = 1; month <= horizon; month += 1) {
      const finished = finishedDemand.get(`${parent.index}|${month}`) ?? 0;
      if (finished === 0) continue;
      const per = qtyPerOutput.get(text(line.fields["Recipe Line ID"]) ?? "") ?? 0;
      const componentRecipe = text(line.fields["Input ID"]);
      const asOf = forecastStart ? monthDate(forecastStart, month) : null;
      const selected = componentRecipe && asOf ? selectEffective(records(model, "Recipe Version Register"), selectedScenario, asOf, (row) => text(row.fields["Recipe ID"]), "Recipe Version ID", componentRecipe, "Recipe Version Register") : null;
      if (!selected || "error" in selected) continue;
      const componentVersion = versionById.get(selected.recordId);
      if (!componentVersion) continue;
      const batchBasis = text(line.fields["Consumption Unit"]) === "batch";
      const batchOutput = num(componentVersion.row.fields["Batch Output Qty"]) ?? 1;
      add(componentDemand, `${componentVersion.index}|${month}`, finished * per * (batchBasis ? batchOutput : 1));
    }
  }

  const recipeConsume = new Map<string, number>();
  for (const line of records(model, "Recipe Composition")) {
    if (text(line.fields.Status) !== "Active" || text(line.fields["Input Type"]) !== "Material") continue;
    const versionId = text(line.fields["Recipe Version ID"]);
    const version = versionId ? versionById.get(versionId) : undefined;
    const materialId = text(line.fields["Input ID"]);
    const per = qtyPerOutput.get(text(line.fields["Recipe Line ID"]) ?? "");
    if (!version || !materialId || per === undefined) continue;
    for (let month = 1; month <= horizon; month += 1) {
      const output = (finishedDemand.get(`${version.index}|${month}`) ?? 0) + (componentDemand.get(`${version.index}|${month}`) ?? 0);
      if (output === 0) continue;
      add(recipeConsume, `${materialId}|${month}`, output * per);
    }
  }

  const soldByProductMonth = new Map<string, number>();
  const sellableByProductMonth = new Map<string, number>();
  const grossByProductMonth = new Map<string, number>();
  for (const row of production) {
    add(soldByProductMonth, `${row.productId}|${row.monthIndex}`, row.soldQty);
    add(sellableByProductMonth, `${row.productId}|${row.monthIndex}`, row.sellableQty);
    add(grossByProductMonth, `${row.productId}|${row.monthIndex}`, row.plannedGrossQty);
  }
  const skuSold = new Map<string, number>();
  const skuOrders = new Map<string, number>();
  for (const sale of salesRows) {
    const skuId = text(sale.fields["Selling SKU ID"]);
    const month = monthOf(sale.fields["Forecast Month"], forecastStart);
    const approved = num(sale.fields["Approved Qty"]);
    if (!skuId || !month || approved === null) continue;
    add(skuSold, `${skuId}|${month}`, approved);
    add(skuOrders, `${skuId}|${month}`, num(sale.fields["Order Count"]) ?? 0);
  }

  const packConsume = new Map<string, number>();
  const packByDriver = new Map<string, { qty: number; materialId: string; driver: string; targetId: string }[]>();
  for (const line of records(model, "Packaging Composition")) {
    if (text(line.fields.Status) !== "Active") continue;
    const targetId = text(line.fields["Target ID"]);
    const materialId = text(line.fields["Packaging Material ID"]);
    const driver = text(line.fields["Consumption Driver"]);
    const qty = num(line.fields["Qty per Driver Unit"]);
    if (!targetId || !materialId || !driver || qty === null) continue;
    for (let month = 1; month <= horizon; month += 1) {
      let driverQty = 0;
      if (driver === "Gross production") driverQty = grossByProductMonth.get(`${targetId}|${month}`) ?? 0;
      else if (driver === "Sellable production") driverQty = sellableByProductMonth.get(`${targetId}|${month}`) ?? 0;
      else if (driver === "Physical units sold") driverQty = soldByProductMonth.get(`${targetId}|${month}`) ?? 0;
      else if (driver === "SKU units sold") driverQty = skuSold.get(`${targetId}|${month}`) ?? 0;
      else if (driver === "Orders") driverQty = skuOrders.get(`${targetId}|${month}`) ?? 0;
      const packQty = driverQty * qty;
      if (packQty !== 0) add(packConsume, `${materialId}|${month}`, packQty);
      const key = `${targetId}|${driver}|${month}`;
      const list = packByDriver.get(key) ?? [];
      list.push({ qty, materialId, driver, targetId });
      packByDriver.set(key, list);
    }
  }

  const materialsMaster = records(model, "Ingredients Master");
  const purchaseByKey = new Map<string, { qty: number; value: number; rows: number; missingQty: boolean }>();
  for (const purchase of purchRows) {
    const materialId = text(purchase.fields["Material ID"]);
    const month = monthOf(purchase.fields["Forecast Month"], forecastStart);
    if (!materialId || !month || !forecastStart) continue;
    const material = findById(model, "Ingredients Master", "Material ID", materialId);
    const qty = num(purchase.fields["Purchase Qty"]);
    const key = `${materialId}|${month}`;
    const current = purchaseByKey.get(key) ?? { qty: 0, value: 0, rows: 0, missingQty: false };
    current.rows += 1;
    if (qty === null) {
      current.missingQty = true;
      issues.push(issue("MISSING INPUT", `${text(purchase.fields["Purchase Plan ID"])} purchase quantity is missing.`, "Purchase Plan", text(purchase.fields["Purchase Plan ID"]) ?? "", "/procurement"));
      purchaseByKey.set(key, current);
      continue;
    }
    const asOf = isoDate(purchase.fields["Receipt Date"]) || isoDate(purchase.fields["Forecast Month"]) || monthDate(forecastStart, month);
    const supplierId = text(purchase.fields["Supplier ID"]) || text(material?.fields["Default Supplier ID"]);
    const conversion = baseUnitsPerPurchaseUnit(model, text(material?.fields["Purchase Unit"]), text(material?.fields["Base Unit"]), material?.fields["Base Units per Package"]);
    const usableYield = num(material?.fields["Usable Yield"]);
    if (conversion === null || conversion <= 0 || usableYield === null) {
      issues.push(issue("INVALID UNIT", `${materialId} purchase conversion or usable yield is missing.`, "Ingredients Master", materialId, "/recipes"));
      purchaseByKey.set(key, current);
      continue;
    }
    const override = purchase.fields["Unit Price Override"] === null || purchase.fields["Unit Price Override"] === "" ? null : num(purchase.fields["Unit Price Override"]);
    let unitPrice = override;
    if (unitPrice === null) {
      if (!supplierId) {
        issues.push(issue("NO APPLICABLE PRICE", `${materialId} has no supplier for month ${month}.`, "Purchase Plan", text(purchase.fields["Purchase Plan ID"]) ?? "", "/procurement"));
      } else {
        const selected = selectEffective(records(model, "Supplier Price Master"), selectedScenario, asOf, (row) => {
          const m = text(row.fields["Material ID"]);
          const s = text(row.fields["Supplier ID"]);
          return m && s ? `${m}|${s}` : null;
        }, "Price Record ID", `${materialId}|${supplierId}`, "Supplier Price Master");
        if (!selected) issues.push(issue("NO APPLICABLE PRICE", `No applicable purchase price for ${materialId} in month ${month}.`, "Supplier Price Master", materialId, "/suppliers"));
        else if ("error" in selected) issues.push(selected.error);
        else {
          const listPrice = num(selected.row.fields["Purchase Price"]);
          const priceQty = num(selected.row.fields["Purchase Qty"]);
          if (listPrice === null) issues.push(issue("MISSING INPUT", `${selected.recordId} purchase price is missing.`, "Supplier Price Master", selected.recordId, "/suppliers"));
          else if (priceQty === null || priceQty <= 0) issues.push(issue("MISSING INPUT", `${selected.recordId} purchase quantity is missing.`, "Supplier Price Master", selected.recordId, "/suppliers"));
          else unitPrice = (listPrice / (priceQty * conversion)) * conversion;
        }
      }
    }
    const net = unitPrice === null ? 0 : qty * unitPrice;
    const treatment = text(purchase.fields["Tax Treatment Override ID"]) || text(material?.fields["Tax Treatment ID"]);
    const rate = scheduledTaxRate(model, treatment, asOf);
    const share = scheduledRecoverableShare(model, treatment, asOf);
    const receiptValue = net + net * rate * (1 - share);
    current.qty += qty * conversion * usableYield;
    current.value += receiptValue;
    purchaseByKey.set(key, current);
  }

  const openingByMaterial = new Map<string, { qty: number; value: number }>();
  for (const row of records(model, "Opening Inventory")) {
    if (text(row.fields["Scenario ID"]) && text(row.fields["Scenario ID"]) !== openScenario) continue;
    const materialId = text(row.fields["Material ID"]);
    if (!materialId) continue;
    const openingQty = num(row.fields["Opening Qty"]);
    const openingValue = num(row.fields["Opening Value"]);
    if (openingQty === null) issues.push(issue("MISSING INPUT", `${materialId} opening quantity is missing.`, "Opening Inventory", materialId, "/procurement"));
    if (openingValue === null && openingQty !== null) issues.push(issue("MISSING INPUT", `${materialId} opening value is missing.`, "Opening Inventory", materialId, "/procurement"));
    if (openingValue !== null && openingQty === null) issues.push(issue("INVALID", `${materialId} opening value has no opening quantity.`, "Opening Inventory", materialId, "/procurement"));
    openingByMaterial.set(materialId, { qty: openingQty ?? 0, value: openingValue ?? 0 });
  }

  const disposalByKey = new Map<string, number>();
  for (const row of dispRows) {
    const materialId = text(row.fields["Material ID"]);
    const month = monthOf(row.fields["Forecast Month"], forecastStart);
    const qty = num(row.fields["Disposal Qty"]);
    if (!materialId || !month) continue;
    if (qty === null) issues.push(issue("MISSING INPUT", `${text(row.fields["Disposal ID"])} disposal quantity is missing.`, "Material Disposal Plan", text(row.fields["Disposal ID"]) ?? "", "/procurement"));
    else add(disposalByKey, `${materialId}|${month}`, qty);
  }

  const inventory = new Map<string, { openingQty: number; openingValue: number; receiptQty: number; receiptValue: number; availableQty: number; availableValue: number; issueRate: number; recipeQty: number; packQty: number; consumption: number; disposal: number; consumptionValue: number; disposalValue: number; shortage: number; closingQty: number; closingValue: number; purchaseRows: number; missingQty: boolean }>();
  const issueRate = new Map<string, number>();
  for (const material of materialsMaster) {
    const materialId = text(material.fields["Material ID"]);
    if (!materialId) continue;
    let openingQty = openingByMaterial.get(materialId)?.qty ?? 0;
    let openingValue = openingByMaterial.get(materialId)?.value ?? 0;
    for (let month = 1; month <= horizon; month += 1) {
      const key = `${materialId}|${month}`;
      const purchase = purchaseByKey.get(key);
      const receiptQty = purchase?.qty ?? 0;
      const receiptValue = purchase?.value ?? 0;
      const availableQty = openingQty + receiptQty;
      const availableValue = openingValue + receiptValue;
      const rate = availableQty > 0 ? availableValue / availableQty : 0;
      const recipeQty = recipeConsume.get(key) ?? 0;
      const packQty = packConsume.get(key) ?? 0;
      const consumption = recipeQty + packQty;
      const disposal = disposalByKey.get(key) ?? 0;
      const shortage = Math.max(0, Math.round((consumption + disposal - availableQty) * 1e6) / 1e6);
      const closingQty = availableQty - consumption - disposal;
      const closingValue = availableValue - consumption * rate - disposal * rate;
      inventory.set(key, {
        openingQty,
        openingValue,
        receiptQty,
        receiptValue,
        availableQty,
        availableValue,
        issueRate: rate,
        recipeQty,
        packQty,
        consumption,
        disposal,
        consumptionValue: consumption * rate,
        disposalValue: disposal * rate,
        shortage,
        closingQty,
        closingValue,
        purchaseRows: purchase?.rows ?? 0,
        missingQty: purchase?.missingQty ?? false,
      });
      issueRate.set(key, rate);
      openingQty = closingQty;
      openingValue = closingValue;
    }
  }

  const materialCostPerGross = new Map<string, number>();
  for (const [versionId, version] of versionById) {
    for (let month = 1; month <= horizon; month += 1) {
      const output = (finishedDemand.get(`${version.index}|${month}`) ?? 0) + (componentDemand.get(`${version.index}|${month}`) ?? 0);
      if (output === 0) {
        materialCostPerGross.set(`${versionId}|${month}`, 0);
        continue;
      }
      let value = 0;
      for (const line of records(model, "Recipe Composition")) {
        if (text(line.fields.Status) !== "Active" || text(line.fields["Recipe Version ID"]) !== versionId) continue;
        const per = qtyPerOutput.get(text(line.fields["Recipe Line ID"]) ?? "") ?? 0;
        if (text(line.fields["Input Type"]) === "Material") {
          const materialId = text(line.fields["Input ID"]);
          value += output * per * (materialId ? issueRate.get(`${materialId}|${month}`) ?? 0 : 0);
        } else if (text(line.fields["Input Type"]) === "Component") {
          const componentRecipe = text(line.fields["Input ID"]);
          const asOf = forecastStart ? monthDate(forecastStart, month) : "";
          const selected = componentRecipe ? selectEffective(records(model, "Recipe Version Register"), selectedScenario, asOf, (row) => text(row.fields["Recipe ID"]), "Recipe Version ID", componentRecipe, "Recipe Version Register") : null;
          if (selected && !("error" in selected)) {
            const componentUnit = materialCostPerGross.get(`${selected.recordId}|${month}`) ?? 0;
            const batchBasis = text(line.fields["Consumption Unit"]) === "batch";
            const batchOutput = num(versionById.get(selected.recordId)?.row.fields["Batch Output Qty"]) ?? 1;
            value += output * per * (batchBasis ? componentUnit * batchOutput : componentUnit);
          }
        }
      }
      materialCostPerGross.set(`${versionId}|${month}`, output > 0 ? value / output : 0);
    }
  }
  // component unit cost must be known before finished; recompute finished after components
  for (const [versionId, version] of versionById) {
    if (text(version.row.fields["Recipe Type"]) === "Component") continue;
    for (let month = 1; month <= horizon; month += 1) {
      const output = finishedDemand.get(`${version.index}|${month}`) ?? 0;
      if (output === 0) continue;
      let value = 0;
      for (const line of records(model, "Recipe Composition")) {
        if (text(line.fields.Status) !== "Active" || text(line.fields["Recipe Version ID"]) !== versionId) continue;
        const per = qtyPerOutput.get(text(line.fields["Recipe Line ID"]) ?? "") ?? 0;
        if (text(line.fields["Input Type"]) === "Material") {
          const materialId = text(line.fields["Input ID"]);
          value += output * per * (materialId ? issueRate.get(`${materialId}|${month}`) ?? 0 : 0);
        } else if (text(line.fields["Input Type"]) === "Component") {
          const componentRecipe = text(line.fields["Input ID"]);
          const asOf = forecastStart ? monthDate(forecastStart, month) : "";
          const selected = componentRecipe ? selectEffective(records(model, "Recipe Version Register"), selectedScenario, asOf, (row) => text(row.fields["Recipe ID"]), "Recipe Version ID", componentRecipe, "Recipe Version Register") : null;
          if (selected && !("error" in selected)) {
            const componentOutput = componentDemand.get(`${versionById.get(selected.recordId)?.index}|${month}`) ?? 0;
            let componentValue = 0;
            for (const componentLine of records(model, "Recipe Composition")) {
              if (text(componentLine.fields.Status) !== "Active" || text(componentLine.fields["Recipe Version ID"]) !== selected.recordId) continue;
              const componentPer = qtyPerOutput.get(text(componentLine.fields["Recipe Line ID"]) ?? "") ?? 0;
              const materialId = text(componentLine.fields["Input ID"]);
              componentValue += componentOutput * componentPer * (materialId ? issueRate.get(`${materialId}|${month}`) ?? 0 : 0);
            }
            const componentUnit = componentOutput > 0 ? componentValue / componentOutput : 0;
            const batchBasis = text(line.fields["Consumption Unit"]) === "batch";
            const batchOutput = num(versionById.get(selected.recordId)?.row.fields["Batch Output Qty"]) ?? 1;
            value += output * per * (batchBasis ? componentUnit * batchOutput : componentUnit);
          }
        }
      }
      materialCostPerGross.set(`${versionId}|${month}`, value / output);
    }
  }

  const packCostPerDriver = new Map<string, number>();
  for (const [key, lines] of packByDriver) {
    const month = Number(key.split("|")[2]);
    let cost = 0;
    for (const line of lines) cost += line.qty * (issueRate.get(`${line.materialId}|${month}`) ?? 0);
    packCostPerDriver.set(key, cost);
  }

  type Shift = {
    id: string;
    month: number;
    session: string | null;
    pool: string | null;
    product: string | null;
    classification: string | null;
    hours: number | null;
    loaded: number | null;
    manufacturing: number;
    basis: number;
    key: string;
    driver: number;
    allocated: number;
    unallocated: number;
    perDriver: number;
    indirectPerDriver: number;
  };
  const shifts: Shift[] = [];
  for (const shift of shiftRows) {
    const id = text(shift.fields["Shift Plan ID"]);
    const month = monthOf(shift.fields["Forecast Month"], forecastStart);
    if (!id || !month || !forecastStart) continue;
    const employees = num(shift.fields.Employees);
    const hours = num(shift.fields["Paid Hours per Employee"]);
    const repetitions = num(shift.fields.Repetitions);
    if (employees === null || hours === null || repetitions === null) {
      issues.push(issue("MISSING INPUT", `${id} employees, hours or repetitions are missing.`, "Shift Plan", id, "/workforce"));
    }
    const paidHours = employees !== null && hours !== null && repetitions !== null ? employees * hours * repetitions : null;
    const roleId = text(shift.fields["Labour Role ID"]);
    const pool = findById(model, "Supply Pool Master", "Supply Pool ID", text(shift.fields["Supply Pool ID"]));
    const granularity = text(pool?.fields["Period Granularity"]);
    const asOf = isoDate(shift.fields["Shift Date"]) || (granularity === "Day" ? isoDate(pool?.fields["Supply Date"]) : null) || isoDate(shift.fields["Forecast Month"]) || monthDate(forecastStart, month);
    const wageOverride = num(shift.fields["Wage Override"]);
    let hourly = wageOverride;
    let wageBurden: number | null = num(shift.fields["Burden Override"]);
    if (hourly === null && roleId) {
      const wage = selectEffective(records(model, "Wage History"), selectedScenario, asOf, (row) => text(row.fields["Labour Role ID"]), "Wage Record ID", roleId, "Wage History");
      if (!wage) issues.push(issue("NO APPLICABLE WAGE", `No applicable wage for ${roleId} on ${asOf}.`, "Wage History", roleId, "/labour"));
      else if ("error" in wage) issues.push(wage.error);
      else {
        hourly = num(wage.row.fields["Hourly Wage"]);
        if (hourly === null) issues.push(issue("MISSING INPUT", `${wage.recordId} hourly wage is missing.`, "Wage History", wage.recordId, "/labour"));
        if (wageBurden === null) wageBurden = num(wage.row.fields["Employer Burden Override"]);
      }
    }
    const burden = wageBurden ?? burdenDefault;
    const loaded = paidHours !== null && hourly !== null && burden !== null ? paidHours * hourly * (1 + burden) : null;
    const classification = text(shift.fields["Classification Override"]) || text(findById(model, "Labour Master", "Labour Role ID", roleId)?.fields.Classification);
    const manufacturing = classification === "Direct Production" || classification === "Indirect Manufacturing" ? loaded ?? 0 : 0;
    const product = text(shift.fields["Physical Product ID"]);
    const session = text(shift.fields["Production Session ID"]);
    const poolId = text(shift.fields["Supply Pool ID"]);
    let basis = 0;
    if (classification === "Direct Production" || classification === "Indirect Manufacturing") {
      if (!product) basis = session ? 1 : 0;
      else if (session) basis = 2;
      else if (poolId) basis = 3;
      else basis = 4;
    }
    const key = basis === 1 ? `${month}|S|${session}` : basis === 2 ? `${month}|P|${session}|${product}` : basis === 3 ? `${month}|Q|${poolId}|${product}` : basis === 4 ? `${month}|M|${product}` : "-";
    shifts.push({
      id,
      month,
      session,
      pool: poolId,
      product,
      classification,
      hours: paidHours,
      loaded,
      manufacturing,
      basis,
      key,
      driver: 0,
      allocated: 0,
      unallocated: manufacturing,
      perDriver: 0,
      indirectPerDriver: 0,
    });
  }

  const grossBySession = new Map<string, number>();
  const grossBySessionProduct = new Map<string, number>();
  const grossByPoolProduct = new Map<string, number>();
  const grossByMonthProduct = new Map<string, number>();
  for (const line of prodLines) {
    if (line.session) add(grossBySession, `${line.month}|S|${line.session}`, line.gross);
    if (line.session) add(grossBySessionProduct, `${line.month}|P|${line.session}|${line.product}`, line.gross);
    add(grossByPoolProduct, `${line.month}|Q|${line.pool}|${line.product}`, line.gross);
    add(grossByMonthProduct, `${line.month}|M|${line.product}`, line.gross);
  }
  for (const shift of shifts) {
    const driver = shift.basis === 1 ? grossBySession.get(shift.key) ?? 0 : shift.basis === 2 ? grossBySessionProduct.get(shift.key) ?? 0 : shift.basis === 3 ? grossByPoolProduct.get(shift.key) ?? 0 : shift.basis === 4 ? grossByMonthProduct.get(shift.key) ?? 0 : 0;
    shift.driver = driver;
    shift.allocated = driver > 0 ? shift.manufacturing : 0;
    shift.unallocated = shift.manufacturing - shift.allocated;
    shift.perDriver = driver > 0 ? shift.allocated / driver : 0;
    shift.indirectPerDriver = shift.classification === "Indirect Manufacturing" ? shift.perDriver : 0;
  }

  const labourAlloc = prodLines.map((line) => {
    const sessionKey = line.session ? `${line.month}|S|${line.session}` : "-";
    const productKey = `${line.month}|P|${line.session}|${line.product}`;
    const poolKey = `${line.month}|Q|${line.pool}|${line.product}`;
    const sessionPay = line.gross * shifts.filter((shift) => shift.key === sessionKey).reduce((sum, shift) => sum + shift.perDriver, 0);
    const productPay = line.gross * (
      shifts.filter((shift) => shift.key === productKey).reduce((sum, shift) => sum + shift.perDriver, 0) +
      shifts.filter((shift) => shift.key === poolKey).reduce((sum, shift) => sum + shift.perDriver, 0) +
      shifts.filter((shift) => shift.key === `${line.month}|M|${line.product}`).reduce((sum, shift) => sum + shift.perDriver, 0)
    );
    const indirect = line.gross * (
      shifts.filter((shift) => shift.key === sessionKey).reduce((sum, shift) => sum + shift.indirectPerDriver, 0) +
      shifts.filter((shift) => shift.key === productKey).reduce((sum, shift) => sum + shift.indirectPerDriver, 0) +
      shifts.filter((shift) => shift.key === poolKey).reduce((sum, shift) => sum + shift.indirectPerDriver, 0) +
      shifts.filter((shift) => shift.key === `${line.month}|M|${line.product}`).reduce((sum, shift) => sum + shift.indirectPerDriver, 0)
    );
    return { grain: line.grain, allocated: sessionPay + productPay, indirect, direct: sessionPay + productPay - indirect };
  });

  const sessions = records(model, "Production Session Master")
    .filter((row) => text(row.fields.Status) === "Active")
    .map((row) => {
      const sessionId = text(row.fields["Production Session ID"]) ?? "";
      const month = monthOf(row.fields["Session Month"], forecastStart) ?? 0;
      const inUse = prodLines.some((line) => line.session === sessionId);
      return {
        sessionId,
        monthIndex: month,
        costPoolId: text(row.fields["Cost Pool ID"]),
        sessions: inUse ? num(row.fields["Number of Sessions"]) ?? 0 : 0,
        kitchenHours: inUse ? num(row.fields["Kitchen Hours"]) ?? 0 : 0,
        inUse,
      };
    });

  const overhead: OperationalResult["overhead"] = [];
  const overheadByPoolMonth = new Map<string, { vohPer: number; fohRate: number }>();
  for (const pool of records(model, "Cost Pool Master")) {
    const poolId = text(pool.fields["Cost Pool ID"]);
    if (!poolId) continue;
    const capacity = num(pool.fields["Normal Capacity"]);
    for (let month = 1; month <= horizon; month += 1) {
      const actual = production.filter((row) => row.monthIndex === month && row.costPoolId === poolId).reduce((sum, row) => sum + row.overheadDriver, 0);
      const sessionCount = sessions.filter((row) => row.monthIndex === month && row.costPoolId === poolId).reduce((sum, row) => sum + row.sessions, 0);
      const kitchenHours = sessions.filter((row) => row.monthIndex === month && row.costPoolId === poolId).reduce((sum, row) => sum + row.kitchenHours, 0);
      let voh = 0;
      let foh = 0;
      const asOf = forecastStart ? monthDate(forecastStart, month) : "";
      const scenarioCosts = records(model, "Operating Cost Master").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === selectedScenario && selectedScenario !== "Base");
      for (const cost of records(model, "Operating Cost Master")) {
        if (text(cost.fields.Status) !== "Active") continue;
        const costScenario = text(cost.fields["Scenario ID"]);
        if (costScenario !== "Base" && costScenario !== selectedScenario) continue;
        if (text(cost.fields["Cost Pool ID"]) !== poolId) continue;
        const classification = text(cost.fields.Classification);
        if (classification !== "VOH" && classification !== "FOH") continue;
        if (text(cost.fields.Recurrence) !== "Recurring") continue;
        const from = isoDate(cost.fields["Effective From"]);
        const to = isoDate(cost.fields["Effective To"]);
        const fromIndex = from && forecastStart ? monthIndex(from, forecastStart) : 1;
        const toIndex = to && forecastStart ? monthIndex(to, forecastStart) : 9999;
        if (month < fromIndex || month > toIndex) continue;
        if (costScenario === "Base") {
          const replacement = scenarioCosts.find((row) => text(row.fields["Replaces Cost ID"]) === text(cost.fields["Operating Cost ID"]));
          if (replacement) continue;
        }
        const amount = num(cost.fields.Amount);
        if (amount === null) {
          issues.push(issue("MISSING INPUT", `${text(cost.fields["Operating Cost ID"])} amount is missing.`, "Operating Cost Master", text(cost.fields["Operating Cost ID"]) ?? "", "/labour"));
          continue;
        }
        const driver = text(cost.fields["Cost Driver"]);
        let driverQty = 1;
        if (driver === "Gross units") driverQty = actual;
        else if (driver === "Sessions") driverQty = sessionCount;
        else if (driver === "Kitchen hours") driverQty = kitchenHours;
        const rate = taxRate(model, text(cost.fields["Tax Treatment ID"]), asOf, registered);
        const share = recoverableShare(model, text(cost.fields["Tax Treatment ID"]), asOf, registered);
        const expense = amount * driverQty * (1 + rate * (1 - share));
        if (classification === "VOH") voh += expense;
        else foh += expense;
      }
      const manufacturingDep = records(model, "CAPEX Plan")
        .filter((asset) => text(asset.fields.Status) === "Active" && text(asset.fields["Cost Pool ID"]) === poolId && num(asset.fields["Manufacturing Usage"]) === 1)
        .reduce((sum, asset) => {
          const assetScenario = text(asset.fields["Scenario ID"]);
          if (assetScenario && assetScenario !== "Base" && assetScenario !== selectedScenario) return sum;
          const inService = monthOf(asset.fields["In-service Month"], forecastStart);
          const life = num(asset.fields["Useful Life Months"]);
          const cost = num(asset.fields["Acquisition Cost"]);
          const residual = num(asset.fields["Residual Value"]) ?? 0;
          if (!inService || !life || life <= 0 || cost === null || month < inService || month >= inService + life) return sum;
          return sum + (cost - residual) / life;
        }, 0);
      const fohIncurred = foh + manufacturingDep;
      if (fohIncurred > 0 && (capacity === null || capacity <= 0) && actual <= 0) {
        issues.push(issue("NO NORMAL CAPACITY", `${poolId} has fixed overhead and no positive normal capacity in month ${month}.`, "Cost Pool Master", poolId, "/labour"));
      }
      const absorption = Math.max(capacity ?? 0, actual) > 0 ? fohIncurred / Math.max(capacity ?? 0, actual) : 0;
      const allocated = absorption * actual;
      const unallocated = fohIncurred - allocated;
      overhead.push({ costPoolId: poolId, monthIndex: month, vohIncurred: voh, fohIncurred, allocated, unallocated, actualDriver: actual, normalCapacity: capacity });
      overheadByPoolMonth.set(`${poolId}|${month}`, { vohPer: actual > 0 ? voh / actual : 0, fohRate: absorption });
    }
  }

  const forecastCosts: ForecastUnitCost[] = [];
  for (const row of production) {
    const materialPer = row.recipeVersionId ? materialCostPerGross.get(`${row.recipeVersionId}|${row.monthIndex}`) ?? 0 : 0;
    const materialCost = row.plannedGrossQty * materialPer;
    const labourRows = labourAlloc.filter((item) => item.grain === row.grain);
    const directLabour = labourRows.reduce((sum, item) => sum + item.direct, 0);
    const indirectLabour = labourRows.reduce((sum, item) => sum + item.indirect, 0);
    const oh = row.costPoolId ? overheadByPoolMonth.get(`${row.costPoolId}|${row.monthIndex}`) : undefined;
    const variableOverhead = row.overheadDriver * (oh?.vohPer ?? 0);
    const fixedOverhead = row.overheadDriver * (oh?.fohRate ?? 0);
    const prePack = row.plannedGrossQty * (packCostPerDriver.get(`${row.productId}|Gross production|${row.monthIndex}`) ?? 0);
    const postPack = row.sellableQty * (packCostPerDriver.get(`${row.productId}|Sellable production|${row.monthIndex}`) ?? 0);
    const productionPackaging = prePack + postPack;
    const total = materialCost + directLabour + indirectLabour + variableOverhead + fixedOverhead + productionPackaging;
    const abnormalShare = row.plannedGrossQty > 0 ? row.abnormalQty / row.plannedGrossQty : 0;
    const abnormalLoss = (total - postPack) * abnormalShare;
    const unabsorbed = row.sellableQty === 0 ? total - abnormalLoss : 0;
    const allocated = total - abnormalLoss - unabsorbed;
    const costPerSellable = row.sellableQty > 0 ? allocated / row.sellableQty : 0;
    forecastCosts.push({
      operationalKeyId: row.operationalKeyId,
      monthIndex: row.monthIndex,
      productId: row.productId,
      productName: row.productName,
      grossQty: row.plannedGrossQty,
      sellableQty: row.sellableQty,
      materialCost,
      directLabour,
      indirectLabour,
      variableOverhead,
      fixedOverhead,
      productionPackaging,
      totalManufacturingCost: total,
      abnormalLossCost: abnormalLoss,
      unabsorbedCost: unabsorbed,
      allocatedManufacturingCost: allocated,
      costPerSellable,
      soldManufacturingCost: row.soldQty * costPerSellable,
      disposalCost: row.disposalQty * costPerSellable,
      variableCostPerSellable: row.sellableQty > 0
        ? ((materialCost * (1 - abnormalShare)) / row.sellableQty)
          + ((variableOverhead * (1 - abnormalShare)) / row.sellableQty)
          + (costPerSellable
            - ((materialCost * (1 - abnormalShare)) / row.sellableQty)
            - ((directLabour * (1 - abnormalShare)) / row.sellableQty)
            - (((indirectLabour + variableOverhead + fixedOverhead) * (1 - abnormalShare)) / row.sellableQty))
        : 0,
    });
  }

  const sales: SalesLineEconomics[] = [];
  for (const sale of salesRows) {
    const salesPlanId = text(sale.fields["Sales Plan ID"]);
    if (!salesPlanId) continue;
    const meta = salesMeta.get(salesPlanId);
    if (!meta || !forecastStart) continue;
    const selected = meta.channel ? selectEffective(records(model, "Channel Price Master"), selectedScenario, meta.date, (row) => {
      const sku = text(row.fields["Selling SKU ID"]);
      const channel = text(row.fields["Channel ID"]);
      return sku && channel ? `${sku}|${channel}` : null;
    }, "Channel Price ID", `${meta.sku}|${meta.channel}`, "Channel Price Master") : null;
    const override = num(sale.fields["Unit Price Override"]);
    let entered = override;
    let basis = text(sale.fields["Price Basis Override"]) ?? defaultBasis;
    let treatment = text(sale.fields["Tax Treatment Override ID"]);
    if (selected && !("error" in selected)) {
      if (entered === null) entered = num(selected.row.fields["Default Price"]);
      basis = text(sale.fields["Price Basis Override"]) || text(selected.row.fields["Price Basis"]) || defaultBasis;
      treatment = treatment || text(selected.row.fields["Tax Treatment ID"]);
    } else if (selected && "error" in selected) issues.push(selected.error);
    else if (entered === null) issues.push(issue("MISSING INPUT", `No applicable channel price for ${meta.sku} on ${meta.channel}.`, "Channel Price Master", meta.sku, "/products"));
    treatment = treatment || text(findById(model, "Selling SKU Master", "Selling SKU ID", meta.sku)?.fields["Default Tax Treatment ID"]);
    const rate = taxRate(model, treatment, meta.date, registered);
    const discount = num(sale.fields.Discount) ?? 0;
    const net = entered === null ? null : (basis === "Tax Inclusive" ? entered / (1 + rate) : entered) * (1 - discount);
    const draftRevenue = net !== null && meta.approved !== null ? meta.approved * net : null;
    const customer = findById(model, "Customer Master", "Customer ID", text(sale.fields["Customer ID"]));
    const termsId = text(sale.fields["Payment Terms Override ID"]) || text(customer?.fields["Payment Terms ID"]) || text(findById(model, "Sales Channel Master", "Channel ID", meta.channel)?.fields["Payment Terms ID"]);
    const terms = findById(model, "Payment Terms Master", "Payment Terms ID", termsId);
    const feePct = num(terms?.fields["Fee Percentage"]) ?? 0;
    const feeFixed = num(terms?.fields["Fixed Fee per Order"]) ?? 0;
    const feeBase = text(terms?.fields["Fee Base"]);
    const invoice = draftRevenue !== null ? draftRevenue * (1 + rate) : null;
    const fees = draftRevenue === null ? null : (feeBase === "Net of tax" ? draftRevenue : invoice ?? draftRevenue) * feePct + meta.orders * feeFixed;
    const expansion = salesExpansion.filter((row) => row.salesPlanId === salesPlanId);
    let soldMfg = 0;
    let variableMfg = 0;
    let productPack = 0;
    let missingCost = false;
    for (const part of expansion) {
      const cost = forecastCosts.find((row) => row.monthIndex === part.monthIndex && row.productId === part.productId && production.find((item) => item.operationalKeyId === row.operationalKeyId)?.supplyPoolId === part.supplyPoolId);
      if (!cost || cost.costPerSellable === null || part.approvedPhysicalQty === null) {
        missingCost = true;
        continue;
      }
      soldMfg += part.approvedPhysicalQty * (cost.costPerSellable ?? 0);
      variableMfg += part.approvedPhysicalQty * (cost.variableCostPerSellable ?? 0);
      productPack += part.approvedPhysicalQty * (packCostPerDriver.get(`${part.productId}|Physical units sold|${part.monthIndex}`) ?? 0);
    }
    const skuPack = (meta.approved ?? 0) * (packCostPerDriver.get(`${meta.sku}|SKU units sold|${meta.month}`) ?? 0);
    const salePackaging = productPack + skuPack;
    const directCost = missingCost ? null : soldMfg + salePackaging;
    const grossProfit = draftRevenue !== null && directCost !== null ? draftRevenue - directCost : null;
    const contribution = draftRevenue !== null && !missingCost && fees !== null ? draftRevenue - variableMfg - salePackaging - fees : null;
    sales.push({
      salesPlanId,
      monthIndex: meta.month,
      activityId: meta.activity,
      channelId: meta.channel,
      skuId: meta.sku,
      skuName: nameOf(model, "Selling SKU Master", "Selling SKU ID", "SKU Name", meta.sku),
      requestedQty: meta.requested,
      approvedQty: meta.approved,
      netUnitPrice: net,
      draftRevenue,
      processingFees: fees,
      soldManufacturingCost: missingCost ? null : soldMfg,
      variableManufacturingCost: missingCost ? null : variableMfg,
      salePackaging,
      directCost,
      grossProfit,
      contribution,
      status: missingCost || net === null ? "MISSING INPUT" : "OK",
    });
  }

  function opexForMonth(month: number): { total: number; variable: number; activityFixed: Map<string, number>; channelFixed: Map<string, number> } {
    const activityFixed = new Map<string, number>();
    const channelFixed = new Map<string, number>();
    let total = 0;
    let variable = 0;
    const asOf = forecastStart ? monthDate(forecastStart, month) : "";
    const scenarioCosts = records(model, "Operating Cost Master").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === selectedScenario && selectedScenario !== "Base");
    for (const cost of records(model, "Operating Cost Master")) {
      if (text(cost.fields.Status) !== "Active") continue;
      const classification = text(cost.fields.Classification);
      if (classification === "VOH" || classification === "FOH") continue;
      const costScenario = text(cost.fields["Scenario ID"]);
      if (costScenario !== "Base" && costScenario !== selectedScenario) continue;
      if (text(cost.fields.Recurrence) !== "Recurring") continue;
      const from = isoDate(cost.fields["Effective From"]);
      const to = isoDate(cost.fields["Effective To"]);
      const fromIndex = from && forecastStart ? monthIndex(from, forecastStart) : 1;
      const toIndex = to && forecastStart ? monthIndex(to, forecastStart) : 9999;
      if (month < fromIndex || month > toIndex) continue;
      if (costScenario === "Base" && scenarioCosts.some((row) => text(row.fields["Replaces Cost ID"]) === text(cost.fields["Operating Cost ID"]))) continue;
      const amount = num(cost.fields.Amount) ?? 0;
      const rate = taxRate(model, text(cost.fields["Tax Treatment ID"]), asOf, registered);
      const share = recoverableShare(model, text(cost.fields["Tax Treatment ID"]), asOf, registered);
      const expense = amount * (1 + rate * (1 - share));
      total += expense;
      if (text(cost.fields.Behaviour) === "Variable") variable += expense;
    }
    for (const row of opexRows) {
      if (monthOf(row.fields["Forecast Month"], forecastStart) !== month) continue;
      const planType = text(row.fields["Plan Type"]);
      const fixedOverride = num(row.fields["Fixed Amount Override"]);
      const rateOverride = num(row.fields["Rate Override"]);
      if (planType === "Confirm Recurring" && fixedOverride === null && rateOverride === null) continue;
      const master = findById(model, "Operating Cost Master", "Operating Cost ID", text(row.fields["Operating Cost ID"]));
      const amount = fixedOverride ?? ((num(row.fields["Driver Qty"]) ?? 1) * (rateOverride ?? num(master?.fields.Amount) ?? 0));
      total += amount;
      if (text(master?.fields.Behaviour) === "Variable") variable += amount;
      const activityId = text(row.fields["Activity ID"]);
      const channelId = text(row.fields["Channel ID"]);
      if (activityId) add(activityFixed, activityId, amount);
      if (channelId) add(channelFixed, channelId, amount);
    }
    return { total, variable, activityFixed, channelFixed };
  }

  const monthly: MonthlyTotals[] = [];
  for (let month = 1; month <= horizon; month += 1) {
    const revenue = sales.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.draftRevenue ?? 0), 0);
    const manufacturing = (forecastCosts.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.totalManufacturingCost ?? 0), 0))
      + overhead.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + row.unallocated, 0)
      + shifts.filter((row) => row.month === month).reduce((sum, row) => sum + row.unallocated, 0);
    const sold = forecastCosts.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.soldManufacturingCost ?? 0), 0);
    const disposal = forecastCosts.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.disposalCost ?? 0), 0);
    const abnormal = forecastCosts.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.abnormalLossCost ?? 0), 0);
    const unallocatedOh = overhead.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + row.unallocated, 0);
    const unallocatedPay = shifts.filter((row) => row.month === month).reduce((sum, row) => sum + row.unallocated, 0);
    const salePack = [...packByDriver.entries()].filter(([key]) => key.endsWith(`|${month}`) && (key.includes("|Physical units sold|") || key.includes("|SKU units sold|") || key.includes("|Orders|"))).reduce((sum, [key, lines]) => {
      const driverQty = key.includes("SKU units sold") ? skuSold.get(`${key.split("|")[0]}|${month}`) ?? 0 : key.includes("Orders") ? skuOrders.get(`${key.split("|")[0]}|${month}`) ?? 0 : soldByProductMonth.get(`${key.split("|")[0]}|${month}`) ?? 0;
      return sum + lines.reduce((inner, line) => inner + driverQty * line.qty * (issueRate.get(`${line.materialId}|${month}`) ?? 0), 0);
    }, 0);
    const materialDisposal = [...inventory.entries()].filter(([key]) => key.endsWith(`|${month}`)).reduce((sum, [, row]) => sum + row.disposalValue, 0);
    const unabsorbed = forecastCosts.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.unabsorbedCost ?? 0), 0);
    const cogs = sold + disposal + abnormal + unallocatedOh + unallocatedPay + unabsorbed + salePack + materialDisposal;
    const monthIssues = issues.length > 0
      || production.some((row) => row.monthIndex === month && (row.shortageQty > 0 || row.validation !== "OK"))
      || [...purchaseByKey.entries()].some(([key, row]) => key.endsWith(`|${month}`) && row.missingQty)
      || [...inventory.entries()].some(([key, row]) => key.endsWith(`|${month}`) && row.shortage > 0);
    const salesLineContribution = sales.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.contribution ?? 0), 0);
    const processingFees = sales.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.processingFees ?? 0), 0);
    const monthOpex = opexForMonth(month);
    const variableCost = forecastCosts.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.variableCostPerSellable ?? 0) * row.sellableQty, 0) + salePack + materialDisposal + abnormal;
    const variableOpex = monthOpex.variable + processingFees;
    const companyVariableCost = variableCost + variableOpex;
    monthly.push({
      monthIndex: month,
      ready: !monthIssues,
      draftRevenue: revenue,
      validatedRevenue: monthIssues ? "NOT READY" : revenue,
      revenue,
      manufacturingCost: manufacturing,
      soldManufacturingCost: sold,
      disposalCost: disposal,
      abnormalLossCost: abnormal,
      unallocatedOverhead: unallocatedOh,
      unallocatedPayroll: unallocatedPay,
      salePackaging: salePack,
      materialDisposal,
      cogs,
      grossProfit: revenue - cogs,
      variableCost,
      variableOpex,
      companyVariableCost,
      processingFees,
      companyContributionMargin: revenue - companyVariableCost,
      salesLineContribution,
      payroll: shifts.filter((row) => row.month === month).reduce((sum, row) => sum + row.manufacturing, 0),
      opex: monthOpex.total,
      directMaterials: [...inventory.entries()].filter(([key]) => key.endsWith(`|${month}`)).reduce((sum, [, row]) => sum + row.recipeQty * row.issueRate, 0),
      productionPackaging: forecastCosts.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.productionPackaging ?? 0), 0),
    });
  }

  function inWindowMonth(month: number) {
    if (focusMonth !== null) return month === focusMonth;
    return month >= fromMonth && month <= toMonth;
  }

  const windowSales = sales.filter((row) => inWindowMonth(row.monthIndex));
  const companyRevenue = windowSales.reduce((sum, row) => sum + (row.draftRevenue ?? 0), 0);
  const companyContribution = windowSales.reduce((sum, row) => sum + (row.contribution ?? 0), 0);
  const windowMonths = monthly.filter((row) => inWindowMonth(row.monthIndex));
  const companyCogs = windowMonths.reduce((sum, row) => sum + (row.cogs ?? 0), 0);
  const companyOpex = windowMonths.reduce((sum, row) => sum + (row.opex ?? 0), 0);
  const companyRevenueAll = windowMonths.reduce((sum, row) => sum + (row.revenue ?? 0), 0);
  const ebitdaLike = companyRevenueAll - companyCogs - companyOpex;
  const sharedPool = companyContribution - ebitdaLike;

  function aggregate(kind: "sku" | "channel" | "activity" | "product"): ProfitabilityRow[] {
    if (kind === "product") {
      return records(model, "Physical Product Master").map((product) => {
        const productId = text(product.fields["Physical Product ID"]) ?? "";
        const rows = forecastCosts.filter((row) => row.productId === productId && inWindowMonth(row.monthIndex));
        const sold = rows.reduce((sum, row) => sum + (row.soldManufacturingCost ?? 0), 0);
        const plan = production.filter((row) => row.productId === productId && inWindowMonth(row.monthIndex));
        const sellableQty = plan.reduce((sum, row) => sum + row.sellableQty, 0);
        const allocatedManufacturingCost = rows.reduce((sum, row) => sum + (row.allocatedManufacturingCost ?? 0), 0);
        return {
          id: productId,
          name: text(product.fields["Product Name"]) ?? productId,
          salesQty: plan.reduce((sum, row) => sum + row.soldQty, 0),
          grossQty: plan.reduce((sum, row) => sum + row.plannedGrossQty, 0),
          sellableQty,
          soldQty: plan.reduce((sum, row) => sum + row.soldQty, 0),
          disposalQty: plan.reduce((sum, row) => sum + row.disposalQty, 0),
          allocatedManufacturingCost,
          forecastUnitCost: sellableQty > 0 ? allocatedManufacturingCost / sellableQty : null,
          revenue: null,
          soldManufacturingCost: sold,
          salePackaging: null,
          sellingAndPackaging: null,
          processingFees: null,
          activityFixed: 0,
          contribution: null,
          contributionMargin: null,
          contributionAfterDirectFixed: null,
          allocatedShared: null,
          fullyAllocated: null,
        };
      }).filter((row) => row.id);
    }
    const ids = kind === "sku"
      ? records(model, "Selling SKU Master").map((row) => ({ id: text(row.fields["Selling SKU ID"]) ?? "", name: text(row.fields["SKU Name"]) ?? "" }))
      : kind === "channel"
        ? records(model, "Sales Channel Master").map((row) => ({ id: text(row.fields["Channel ID"]) ?? "", name: text(row.fields["Channel Name"]) ?? "" }))
        : records(model, "Activity Master").map((row) => ({ id: text(row.fields["Activity ID"]) ?? "", name: text(row.fields["Activity Name"]) ?? "" }));
    return ids.filter((row) => row.id).map((item) => {
      const rows = windowSales.filter((sale) => kind === "sku" ? sale.skuId === item.id : kind === "channel" ? sale.channelId === item.id : sale.activityId === item.id);
      const salesQty = rows.reduce((sum, row) => sum + (row.approvedQty ?? 0), 0);
      const revenue = rows.reduce((sum, row) => sum + (row.draftRevenue ?? 0), 0);
      const sold = rows.reduce((sum, row) => sum + (row.soldManufacturingCost ?? 0), 0);
      const pack = rows.reduce((sum, row) => sum + (row.salePackaging ?? 0), 0);
      const processingFees = rows.reduce((sum, row) => sum + (row.processingFees ?? 0), 0);
      const contribution = rows.reduce((sum, row) => sum + (row.contribution ?? 0), 0);
      let activityFixed = 0;
      for (const month of windowMonths) {
        const opex = opexForMonth(month.monthIndex);
        if (kind === "activity") activityFixed += opex.activityFixed.get(item.id) ?? 0;
        if (kind === "channel") activityFixed += opex.channelFixed.get(item.id) ?? 0;
      }
      const afterFixed = contribution - activityFixed;
      const allocated = allocationMethod === "Revenue share" && companyRevenue > 0 ? sharedPool * revenue / companyRevenue : 0;
      return {
        id: item.id,
        name: item.name,
        salesQty,
        grossQty: null,
        sellableQty: null,
        soldQty: null,
        disposalQty: null,
        allocatedManufacturingCost: null,
        forecastUnitCost: null,
        revenue,
        soldManufacturingCost: sold,
        salePackaging: pack,
        sellingAndPackaging: pack + processingFees,
        processingFees,
        activityFixed,
        contribution,
        contributionMargin: revenue === 0 ? "N/A" : contribution / revenue,
        contributionAfterDirectFixed: afterFixed,
        allocatedShared: allocated,
        fullyAllocated: afterFixed - allocated,
      };
    });
  }

  const materials: MaterialRequirementRow[] = [];
  for (const material of materialsMaster) {
    const materialId = text(material.fields["Material ID"]);
    if (!materialId) continue;
    for (let month = 1; month <= horizon; month += 1) {
      if (focusMonth !== null && month !== focusMonth) continue;
      const row = inventory.get(`${materialId}|${month}`);
      if (!row) continue;
      if (row.recipeQty === 0 && row.packQty === 0 && row.receiptQty === 0 && row.openingQty === 0 && row.disposal === 0) continue;
      const required = row.recipeQty + row.packQty;
      let procurementStatus: MaterialRequirementRow["procurementStatus"] = "NO REQUIREMENT";
      if (required > 0 || row.disposal > 0) {
        if (row.purchaseRows === 0) procurementStatus = "MISSING PROCUREMENT PLAN";
        else if (row.receiptQty === 0) procurementStatus = "CONFIRMED ZERO";
        else procurementStatus = "PLANNED";
      } else if (row.purchaseRows > 0 && row.receiptQty === 0) procurementStatus = "CONFIRMED ZERO";
      else if (row.purchaseRows > 0) procurementStatus = "PLANNED";
      materials.push({
        monthIndex: month,
        materialId,
        materialName: text(material.fields["Material Name"]) ?? materialId,
        recipeQty: row.recipeQty,
        packagingQty: row.packQty,
        requiredQty: required,
        openingQty: row.openingQty,
        receiptQty: row.receiptQty,
        availableQty: row.availableQty,
        plannedPurchaseQty: row.purchaseRows === 0 ? null : row.receiptQty,
        procurementStatus,
        shortageQty: row.shortage,
        surplusQty: Math.max(0, row.closingQty),
        issueRate: row.issueRate,
        purchaseCost: row.receiptValue,
        closingQty: row.closingQty,
      });
      if (row.shortage > 0) {
        issues.push(issue("MATERIAL SHORTAGE", `${text(material.fields["Material Name"]) ?? materialId} is short by ${row.shortage} in month ${month}. Procurement status: ${procurementStatus}. Shortage does not invent purchases or cut sales.`, "Purchase Plan", materialId, "/procurement"));
        messages.push(`${materialId} month ${month}: shortage ${row.shortage}. Open Procurement Planning to add a purchase plan or raise the purchase quantity.`);
      }
    }
  }

  const visibleProduction = focusMonth === null ? production : production.filter((row) => row.monthIndex === focusMonth);
  const visibleSales = focusMonth === null ? sales : sales.filter((row) => row.monthIndex === focusMonth);
  const revenue = visibleSales.reduce((sum, row) => sum + (row.draftRevenue ?? 0), 0);
  const contribution = visibleSales.reduce((sum, row) => sum + (row.contribution ?? 0), 0);
  const uniqueMessages = [...new Set(messages)];
  const visibleMonths = monthly.filter((row) => focusMonth === null ? row.monthIndex >= fromMonth && row.monthIndex <= toMonth : row.monthIndex === focusMonth);
  const companyContributionMargin = visibleMonths.reduce((sum, row) => sum + (row.companyContributionMargin ?? 0), 0);
  const companyGrossProfit = visibleMonths.reduce((sum, row) => sum + (row.grossProfit ?? 0), 0);
  const operationsReady = visibleMonths.every((row) => row.ready);
  const monthlyPools = records(model, "Supply Pool Master").filter((row) => text(row.fields.Status) === "Active" && (text(row.fields["Scenario ID"]) === selectedScenario || text(row.fields["Scenario ID"]) === "Base" || !text(row.fields["Scenario ID"])) && text(row.fields["Period Granularity"]) !== "Day");
  const components = records(model, "Recipe Master")
    .filter((row) => text(row.fields["Recipe Type"]) === "Component")
    .flatMap((recipe) => {
      const recipeId = text(recipe.fields["Recipe ID"]) ?? "";
      return Array.from({ length: horizon }, (_, index) => index + 1)
        .filter((month) => focusMonth === null || month === focusMonth)
        .map((month) => {
          const version = records(model, "Recipe Version Register").find((row) => text(row.fields["Recipe ID"]) === recipeId && text(row.fields.Status) === "Active");
          const versionId = text(version?.fields["Recipe Version ID"]);
          const versionIndex = versionId ? versionById.get(versionId)?.index : undefined;
          const demand = versionIndex ? componentDemand.get(`${versionIndex}|${month}`) ?? 0 : 0;
          return { recipeId, monthIndex: month, demand, costPerUnit: versionId ? materialCostPerGross.get(`${versionId}|${month}`) ?? null : null };
        })
        .filter((row) => row.demand !== 0);
    });

  return {
    scenario: selectedScenario,
    monthIndex: focusMonth,
    horizon,
    forecastStart,
    issues,
    messages: uniqueMessages,
    salesExpansion: focusMonth === null ? salesExpansion : salesExpansion.filter((row) => row.monthIndex === focusMonth),
    production: visibleProduction,
    materials,
    sessions: focusMonth === null ? sessions.filter((row) => row.inUse) : sessions.filter((row) => row.inUse && row.monthIndex === focusMonth),
    labour: shifts.filter((row) => focusMonth === null || row.month === focusMonth).map((row) => ({
      shiftPlanId: row.id,
      monthIndex: row.month,
      hours: row.hours,
      loadedPayroll: row.loaded,
      allocated: row.allocated,
      unallocated: row.unallocated,
      classification: row.classification,
    })),
    overhead: overhead.filter((row) => (focusMonth === null || row.monthIndex === focusMonth) && (row.vohIncurred !== 0 || row.fohIncurred !== 0 || row.actualDriver !== 0)),
    forecastCosts: focusMonth === null ? forecastCosts : forecastCosts.filter((row) => row.monthIndex === focusMonth),
    sales: visibleSales,
    monthly,
    products: aggregate("product"),
    skus: aggregate("sku"),
    channels: aggregate("channel"),
    activities: aggregate("activity"),
    totals: {
      revenue,
      draftRevenue: revenue,
      validatedRevenue: operationsReady ? revenue : "NOT READY",
      productionCost: visibleProduction.length ? forecastCosts.filter((row) => focusMonth === null || row.monthIndex === focusMonth).reduce((sum, row) => sum + (row.totalManufacturingCost ?? 0), 0) : 0,
      sellingCost: visibleSales.reduce((sum, row) => sum + (row.salePackaging ?? 0) + (row.processingFees ?? 0), 0),
      contribution: companyContributionMargin,
      salesLineContribution: contribution,
      companyContributionMargin,
      contributionMargin: revenue === 0 ? "N/A" : companyContributionMargin / revenue,
      companyGrossProfit,
      analysisWindow: focusMonth === null,
      requiredGross: visibleProduction.reduce((sum, row) => sum + (row.requiredGrossQty ?? 0), 0),
      plannedGross: visibleProduction.reduce((sum, row) => sum + row.plannedGrossQty, 0),
      shortageMaterials: materials.filter((row) => row.shortageQty > 0).length,
      labourHours: shifts.filter((row) => focusMonth === null || row.month === focusMonth).reduce((sum, row) => sum + (row.hours ?? 0), 0),
      sharedPool,
      directMaterials: visibleMonths.reduce((sum, row) => sum + (row.directMaterials ?? 0), 0),
      productionPackaging: visibleMonths.reduce((sum, row) => sum + (row.productionPackaging ?? 0), 0),
      salePackaging: visibleMonths.reduce((sum, row) => sum + (row.salePackaging ?? 0), 0),
    },
    checks: {
      dailyFeasibility: monthlyPools.length > 0 ? "NOT EVALUATED" : "EVALUATED",
      monthlyPoolCount: monthlyPools.length,
      operationsReady,
    },
    components,
  };
}

export type BreakEvenResult = {
  quantity: null;
  status: "Unavailable";
  reason: string;
  constraints: string[];
};

export function breakEvenSalesQty(_contribution: number | null, _salesQty: number | null, _fixedCosts: number | null): BreakEvenResult {
  return {
    quantity: null,
    status: "Unavailable",
    reason: "Break-even sales quantity is Unavailable. The workbook has no validated break-even formula, and production costs do not scale linearly with sales quantity.",
    constraints: [
      "Fixed costs stay incurred when volume changes.",
      "Variable costs change with production, disposal and selling activity, not with a single sales-quantity ratio.",
      "Minimum session requirements remain those of the current production plan.",
      "Batch capacities are not invented.",
    ],
  };
}
