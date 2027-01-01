import type { CellValue, DataRecord, ModelState } from "../types";
import { findById, inWindow, isoDate, monthIndex, nameOf, num, records, text } from "./values";
import { computeOperationalEconomics, type OperationalResult } from "./operational";
import type { CostIssue } from "./standardCost";

export type FinancialOptions = {
  scenario?: string | null;
  monthIndex?: number | null;
};

export type Measure = number | "N/A" | "NOT READY" | "NOT EVALUATED" | "Unavailable" | null;

export type MonthlyFinance = {
  monthIndex: number;
  ready: boolean;
  revenue: number | null;
  cogs: number | null;
  grossProfit: number | null;
  recurringOpex: number;
  replacedRecurringOpex: number;
  plannedOpex: number;
  sellingExpense: number;
  generalAdmin: number;
  otherOperating: number;
  sellingPayroll: number;
  adminPayroll: number;
  processingFees: number;
  opexExcludingDepreciation: number;
  variableOpex: number;
  nonManufacturingDepreciation: number;
  manufacturingDepreciation: number;
  totalOpex: number;
  ebit: number | null;
  ebitda: number | null;
  interest: number;
  feeExpense: number;
  gainOnDisposal: number;
  ebt: number | null;
  taxExpense: number;
  netIncome: number | null;
  openingCash: number | null;
  cashFromOperations: number | null;
  cashFromInvesting: number | null;
  cashFromFinancing: number | null;
  closingCash: number | null;
  directCashCheck: number | null;
  customerAr: number;
  processorReceivables: number;
  rawMaterialInventory: number;
  packagingInventory: number;
  totalInventory: number;
  prepaidExpenses: number;
  currentAssets: number | null;
  grossFixedAssets: number;
  accumulatedDepreciation: number;
  netFixedAssets: number;
  deferredFees: number;
  totalAssets: number | null;
  accountsPayable: number;
  accruedPayroll: number;
  accruedExpenses: number;
  accruedInterest: number;
  deferredRevenue: number;
  capexPayable: number;
  salesTaxPayable: number;
  incomeTaxPayable: number;
  currentDebt: number;
  currentLiabilities: number;
  longTermDebt: number;
  totalDebt: number;
  totalLiabilities: number;
  contributedCapital: number;
  retainedEarnings: number;
  totalEquity: number | null;
  balanceDifference: number | null;
  customerInvoices: number;
  customerCollections: number;
  supplierInvoices: number;
  supplierPayments: number;
  payrollIncurred: number;
  payrollPaid: number;
  expensesIncurred: number;
  expensesPaid: number;
  outputTax: number;
  recoverablePurchaseTax: number;
  netSalesTax: number;
  salesTaxRemittance: number;
  incomeTaxPaid: number;
  capexPayments: number;
  disposalProceeds: number;
  drawdowns: number;
  principalRepayments: number;
  interestPaid: number;
  ownerContributions: number;
  ownerDistributions: number;
  changeInCustomerAr: number;
  changeInInventory: number;
  contributionMargin: number | null;
  contributionMarginRatio: Measure;
  fixedPayroll: number;
  fixedManufacturingOverhead: number;
  fixedOpex: number;
  fixedCostBase: number;
  breakEvenRevenue: Measure;
  workingCapital: number | null;
  cashBurn: number | null;
  runwayMonths: Measure;
  minimumCash: number | null;
  fundingGap: number | null;
  peakFundingGap: number | null;
  lowestCash: number | null;
  debtService: number;
  sellableQty: number;
  soldQty: number;
};

export type AnnualFinance = {
  label: string;
  fromMonth: number;
  toMonth: number;
  revenue: number;
  cogs: number;
  grossProfit: number;
  totalOpex: number;
  ebitda: number;
  ebit: number;
  interest: number;
  netIncome: number;
  openingCash: number | null;
  cashFromOperations: number;
  capexPayments: number;
  drawdowns: number;
  principalRepayments: number;
  closingCash: number | null;
  cash: number | null;
  currentDebt: number | null;
  longTermDebt: number | null;
  equity: number | null;
  grossFixedAssets: number | null;
  accumulatedDepreciation: number | null;
};

export type RatioRow = {
  monthIndex: number;
  revenueGrowth: Measure;
  grossMargin: Measure;
  ebitdaMargin: Measure;
  ebitMargin: Measure;
  netMargin: Measure;
  returnOnAssets: Measure;
  returnOnEquity: Measure;
  currentRatio: Measure;
  quickRatio: Measure;
  cashRatio: Measure;
  workingCapital: number | null;
  debtToEquity: Measure;
  debtToAssets: Measure;
  interestCoverage: Measure;
  dscr: Measure;
};

export type InvestmentResult = {
  entries: number;
  initialInvestment: number | null;
  paybackMonth: number | "N/A" | "NOT EVALUATED";
  npv: Measure;
  irrPerYear: Measure;
  monthly: { monthIndex: number; incremental: number; cumulative: number }[];
};

export type FinancialResult = {
  scenario: string;
  horizon: number;
  forecastStart: string | null;
  financeReady: boolean;
  issues: CostIssue[];
  messages: string[];
  monthly: MonthlyFinance[];
  annual: AnnualFinance[];
  ratios: RatioRow[];
  investment: InvestmentResult;
  operational: OperationalResult;
  horizonTotals: {
    revenue: number | null;
    cogs: number | null;
    grossProfit: number | null;
    ebitda: number | null;
    netIncome: number | null;
    closingCash: number | null;
    lowestCash: number | null;
    peakFundingGap: number | null;
    closingDebt: number | null;
    firstFundingGapMonth: number | "None";
  };
};

export type ScenarioComparisonRow = {
  scenario: string;
  kind: "committed" | "trial";
  valid: boolean;
  issues: string[];
  revenue: number | null;
  manufacturingCost: number | null;
  grossProfit: number | null;
  contribution: number | null;
  ebitda: number | null;
  netIncome: number | null;
  closingCash: number | null;
  peakFundingGap: number | null;
  requiredGross: number | null;
  plannedPurchaseQty: number | null;
};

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

function monthOf(value: CellValue | undefined, start: string | null): number | null {
  const date = isoDate(value);
  if (!date || !start) return null;
  return monthIndex(date, start);
}

function monthDate(start: string, index: number): string {
  const [year, month] = start.split("-").map(Number);
  return new Date(Date.UTC(year, month - 1 + index - 1, 1)).toISOString().slice(0, 10);
}

function addDays(date: string, days: number): string {
  const [year, month, day] = date.split("-").map(Number);
  return new Date(Date.UTC(year, month - 1, day + days)).toISOString().slice(0, 10);
}

function scheduledTaxRate(model: ModelState, treatmentId: string | null, asOf: string): number {
  if (!treatmentId) return 0;
  const changes = records(model, "Tax Rate Changes").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Tax Treatment ID or INCOME"]) === treatmentId && inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"] ?? null));
  if (changes.length === 1) return num(changes[0].fields["Tax Rate"]) ?? 0;
  return num(findById(model, "Tax Treatment Master", "Tax Treatment ID", treatmentId)?.fields["Tax Rate"]) ?? 0;
}

function scheduledRecoverableShare(model: ModelState, treatmentId: string | null, asOf: string): number {
  if (!treatmentId) return 0;
  const changes = records(model, "Tax Rate Changes").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Tax Treatment ID or INCOME"]) === treatmentId && inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"] ?? null));
  if (changes.length === 1) return num(changes[0].fields["Recoverable Share"]) ?? 0;
  return num(findById(model, "Tax Treatment Master", "Tax Treatment ID", treatmentId)?.fields["Recoverable Share"]) ?? 0;
}

function termsOf(model: ModelState, termsId: string | null): DataRecord | undefined {
  return findById(model, "Payment Terms Master", "Payment Terms ID", termsId);
}

function paymentIndex(month: number, effectiveDate: string | null, start: string, terms: DataRecord | undefined): number {
  const advance = num(terms?.fields["Advance Payment Months"]) ?? 0;
  const days = num(terms?.fields["Settlement Days"]);
  const lag = num(terms?.fields["Settlement Lag Months"]) ?? 0;
  if (advance > 0) return month - advance;
  if (days !== null && days > 0 && effectiveDate) return monthIndex(addDays(effectiveDate, days), start);
  return month + lag;
}

function collectionIndex(saleMonth: number, effectiveDate: string | null, start: string, terms: DataRecord | undefined): number {
  const days = num(terms?.fields["Settlement Days"]);
  const lag = num(terms?.fields["Settlement Lag Months"]) ?? 0;
  if (days !== null && days > 0 && effectiveDate) return monthIndex(addDays(effectiveDate, days), start);
  return saleMonth + lag;
}

function unitInfo(model: ModelState, unit: string | null): { dimension: string; factor: number } | null {
  if (!unit) return null;
  const record = records(model, "Unit Conversion Master").find((row) => text(row.fields.Unit) === unit);
  const dimension = text(record?.fields.Dimension);
  const factor = num(record?.fields["Factor to Base Unit"]);
  if (!record || !dimension || factor === null || factor <= 0) return null;
  return { dimension, factor };
}

function baseUnitsPerPurchaseUnit(model: ModelState, purchaseUnit: string | null, baseUnit: string | null, packageUnits: CellValue | undefined): number | null {
  const purchase = unitInfo(model, purchaseUnit);
  const base = unitInfo(model, baseUnit);
  if (purchase && base && purchase.dimension === base.dimension) return purchase.factor / base.factor;
  const packed = num(packageUnits);
  return packed !== null && packed > 0 ? packed : purchase && base ? null : 1;
}

function selectEffective(rows: DataRecord[], scenario: string, asOf: string, keyOf: (row: DataRecord) => string | null, key: string): DataRecord | null {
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
  return chosen.length === 1 ? chosen[0] : chosen[0] ?? null;
}

function openingAmount(model: ModelState, scenario: string, accountId: string): { amount: number | null; settlement: number | null; source: string | null; category: string | null; missing: boolean } {
  const override = records(model, "Opening Balance Overrides").find((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === scenario && text(row.fields["Account ID"]) === accountId);
  const base = findById(model, "Opening Balances", "Account ID", accountId);
  const source = text(base?.fields.Source);
  const category = text(base?.fields["Account Category"]);
  const entered = override ? override.fields["Opening Amount"] : base?.fields["Opening Amount"];
  const settlement = num(override ? override.fields["Settlement Month Index"] : base?.fields["Settlement Month Index"]);
  if (source && source !== "Entered here") {
    return { amount: entered === null || entered === "" ? null : num(entered), settlement, source, category, missing: entered !== null && entered !== "" };
  }
  if (entered === null || entered === undefined || entered === "") return { amount: null, settlement, source, category, missing: true };
  return { amount: num(entered), settlement, source, category, missing: num(entered) === null };
}

function excelFv(rate: number, nper: number, pmt: number, pv: number): number {
  if (rate === 0) return -(pv + pmt * nper);
  return -pv * (1 + rate) ** nper - pmt * (((1 + rate) ** nper - 1) / rate);
}

function excelPmt(rate: number, nper: number, pv: number): number {
  if (nper === 0) return 0;
  if (rate === 0) return -pv / nper;
  return -(pv * rate) / (1 - (1 + rate) ** -nper);
}

function closingPrincipal(method: string, principal: number, loanMonth: number, grace: number, repaymentMonths: number, interval: number, payments: number, ratePerPeriod: number, levelPayment: number, scheduledPaid: number): number {
  if (loanMonth < 1) return 0;
  if (method === "Equal principal") {
    const made = Math.trunc(Math.max(0, Math.min(repaymentMonths, loanMonth - grace)) / interval);
    return Math.max(0, principal * (1 - made / payments));
  }
  if (method === "Equal payment") {
    const made = Math.trunc(Math.max(0, Math.min(repaymentMonths, loanMonth - grace)) / interval);
    if (made >= payments) return 0;
    return Math.max(0, excelFv(ratePerPeriod, made, levelPayment, -principal));
  }
  if (method === "Interest only") return loanMonth >= grace + repaymentMonths ? 0 : principal;
  return Math.max(0, principal - scheduledPaid);
}

function irrMonthly(flows: number[]): number | null {
  let rate = 0.1;
  for (let i = 0; i < 50; i += 1) {
    let npv = 0;
    let d = 0;
    for (let t = 0; t < flows.length; t += 1) {
      npv += flows[t] / (1 + rate) ** t;
      if (t > 0) d -= t * flows[t] / (1 + rate) ** (t + 1);
    }
    if (Math.abs(d) < 1e-12) return null;
    const next = rate - npv / d;
    if (!Number.isFinite(next)) return null;
    if (Math.abs(next - rate) < 1e-12) return next;
    rate = next;
  }
  return Number.isFinite(rate) ? rate : null;
}

function ratio(numer: number | null, denom: number | null): Measure {
  if (numer === null || denom === null) return null;
  if (denom === 0) return "N/A";
  return numer / denom;
}

export function computeIntegratedFinance(model: ModelState, options: FinancialOptions = {}): FinancialResult {
  const issues: CostIssue[] = [];
  const messages: string[] = [];
  const selectedScenario = options.scenario || text(records(model, "Assumptions").find((row) => text(row.fields["Assumption ID"]) === "ASM-SCENARIO")?.fields.Value) || "Base";
  const assumptions = assumptionMap(model, selectedScenario);
  const forecastStart = isoDate(assumptions.get("ASM-FORECAST-START") ?? null);
  const horizon = num(assumptions.get("ASM-HORIZON") ?? null) ?? 36;
  const registered = text(assumptions.get("ASM-TAX-REG") ?? null) === "Registered";
  const entity = text(assumptions.get("ASM-ENTITY") ?? null);
  const taxMethod = text(assumptions.get("ASM-TAX-METHOD") ?? null);
  const incomeRateBase = num(assumptions.get("ASM-TAX-INCOME") ?? null);
  const salesTaxLag = num(assumptions.get("ASM-TAX-REMIT") ?? null);
  const incomeTaxLag = num(assumptions.get("ASM-TAX-INCOME-PAY-LAG") ?? null);
  const payrollLag = num(assumptions.get("ASM-PAYROLL-LAG") ?? null);
  const minCash = num(assumptions.get("ASM-MIN-CASH") ?? null);
  const fye = num(assumptions.get("ASM-FYE") ?? null) ?? 12;
  const discount = num(assumptions.get("ASM-DISCOUNT") ?? null);
  const openingLoss = num(assumptions.get("ASM-TAX-LOSS-OPEN") ?? null);
  const lossLimit = num(assumptions.get("ASM-TAX-LOSS-LIMIT") ?? null);
  const defaultBasis = text(assumptions.get("ASM-TAX-BASIS") ?? null);

  if (!forecastStart) issues.push(issue("MISSING", "Forecast start is missing.", "Assumptions", "ASM-FORECAST-START", "/assumptions"));
  if (incomeRateBase === null) issues.push(issue("MISSING", "Income-tax rate is missing.", "Assumptions", "ASM-TAX-INCOME", "/assumptions"));
  if (minCash === null) issues.push(issue("MISSING", "Minimum desired cash is missing.", "Assumptions", "ASM-MIN-CASH", "/assumptions"));
  if (payrollLag === null) issues.push(issue("MISSING", "Payroll payment lag is missing.", "Assumptions", "ASM-PAYROLL-LAG", "/assumptions"));
  if (salesTaxLag === null) issues.push(issue("MISSING", "Sales-tax remittance lag is missing.", "Assumptions", "ASM-TAX-REMIT", "/assumptions"));
  if (incomeTaxLag === null) issues.push(issue("MISSING", "Income-tax payment lag is missing.", "Assumptions", "ASM-TAX-INCOME-PAY-LAG", "/assumptions"));
  if (openingLoss === null) issues.push(issue("MISSING", "Opening tax loss is missing.", "Assumptions", "ASM-TAX-LOSS-OPEN", "/assumptions"));
  if (lossLimit === null) issues.push(issue("MISSING", "Tax loss limit is missing.", "Assumptions", "ASM-TAX-LOSS-LIMIT", "/assumptions"));

  const operational = computeOperationalEconomics(model, { scenario: selectedScenario });
  const opexScenario = planScenario(model, "OPEX Plan", selectedScenario);
  const assetScenario = planScenario(model, "CAPEX Plan", selectedScenario);
  const loanScenario = planScenario(model, "Loan Terms", selectedScenario);
  const ownScenario = planScenario(model, "Owner Financing", selectedScenario);
  const taxAdjScenario = planScenario(model, "Income Tax Adjustments", selectedScenario);
  const icfScenario = planScenario(model, "Investment Cash Flows", selectedScenario);
  const invoiceScenario = planScenario(model, "Opening Invoices", selectedScenario);
  const writeOffScenario = planScenario(model, "Receivable Write-offs", selectedScenario);
  const salesScenario = planScenario(model, "Sales Plan", selectedScenario);
  const purchScenario = planScenario(model, "Purchase Plan", selectedScenario);
  const shiftScenario = planScenario(model, "Shift Plan", selectedScenario);

  const openings = new Map<string, ReturnType<typeof openingAmount>>();
  for (const row of records(model, "Opening Balances")) {
    const id = text(row.fields["Account ID"]);
    if (!id) continue;
    const resolved = openingAmount(model, selectedScenario, id);
    openings.set(id, resolved);
    if (resolved.source && resolved.source !== "Entered here" && resolved.missing) {
      issues.push(issue("DERIVED ACCOUNT MUST BE BLANK", `${id} is derived and must stay blank.`, "Opening Balances", id, "/finance"));
    }
    if (resolved.source === "Entered here" && resolved.missing) {
      issues.push(issue("MISSING INPUT", `${id} opening amount is missing.`, "Opening Balances", id, "/finance"));
    }
    if (resolved.source === "Entered here" && (resolved.amount ?? 0) !== 0 && resolved.settlement === null && !["OA-CASH", "OA-EQUITY", "OA-RE", "OA-PREP"].includes(id)) {
      issues.push(issue("MISSING SETTLEMENT MONTH", `${id} needs a settlement month.`, "Opening Balances", id, "/finance"));
    }
  }

  const openingCash = openings.get("OA-CASH")?.amount ?? null;
  const openingAr = openings.get("OA-AR")?.amount ?? 0;
  const openingPar = openings.get("OA-PAR")?.amount ?? 0;
  const openingPrep = openings.get("OA-PREP")?.amount ?? 0;
  const openingAp = openings.get("OA-AP")?.amount ?? 0;
  const openingAccPay = openings.get("OA-ACCPAY")?.amount ?? 0;
  const openingAccExp = openings.get("OA-ACCEXP")?.amount ?? 0;
  const openingDefRev = openings.get("OA-DEFREV")?.amount ?? 0;
  const openingTax = openings.get("OA-TAX")?.amount ?? 0;
  const openingItax = openings.get("OA-ITAX")?.amount ?? 0;
  const openingEquity = openings.get("OA-EQUITY")?.amount ?? 0;
  const openingRe = openings.get("OA-RE")?.amount ?? 0;

  type RecurringRow = { costId: string; month: number; classification: string; overhead: boolean; inEffect: boolean; expense: number; gross: number; recoverable: number; variable: number; paymentIndex: number; behaviour: string | null };
  const recurring: RecurringRow[] = [];
  const scenarioCosts = records(model, "Operating Cost Master").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === selectedScenario && selectedScenario !== "Base");
  for (const cost of records(model, "Operating Cost Master")) {
    if (text(cost.fields.Status) !== "Active") continue;
    const costScenario = text(cost.fields["Scenario ID"]);
    if (costScenario !== "Base" && costScenario !== selectedScenario) continue;
    if (text(cost.fields.Recurrence) !== "Recurring") continue;
    const costId = text(cost.fields["Operating Cost ID"]);
    if (!costId || !forecastStart) continue;
    const amount = num(cost.fields.Amount);
    if (amount === null) {
      issues.push(issue("MISSING INPUT", `${costId} amount is missing.`, "Operating Cost Master", costId, "/labour"));
      continue;
    }
    const from = isoDate(cost.fields["Effective From"]);
    const to = isoDate(cost.fields["Effective To"]);
    const fromIndex = from ? monthIndex(from, forecastStart) : 1;
    const toIndex = to ? monthIndex(to, forecastStart) : 9999;
    const classification = text(cost.fields.Classification) ?? "";
    const overhead = classification === "VOH" || classification === "FOH";
    for (let month = 1; month <= horizon; month += 1) {
      const replacedByScenario = costScenario === "Base" && scenarioCosts.some((row) => text(row.fields["Replaces Cost ID"]) === costId);
      const inEffect = month >= fromIndex && month <= toIndex && !replacedByScenario;
      const asOf = monthDate(forecastStart, month);
      let driverQty = 1;
      const driver = text(cost.fields["Cost Driver"]);
      const poolId = text(cost.fields["Cost Pool ID"]);
      if (driver === "Gross units") driverQty = operational.overhead.find((row) => row.costPoolId === poolId && row.monthIndex === month)?.actualDriver ?? 0;
      else if (driver === "Sessions") driverQty = operational.sessions.filter((row) => row.monthIndex === month && row.costPoolId === poolId).reduce((sum, row) => sum + row.sessions, 0);
      else if (driver === "Kitchen hours") driverQty = operational.sessions.filter((row) => row.monthIndex === month && row.costPoolId === poolId).reduce((sum, row) => sum + row.kitchenHours, 0);
      const before = inEffect ? amount * driverQty : 0;
      const rate = scheduledTaxRate(model, text(cost.fields["Tax Treatment ID"]), asOf);
      const share = registered ? scheduledRecoverableShare(model, text(cost.fields["Tax Treatment ID"]), asOf) : 0;
      const recoverable = before * rate * share;
      const nonRecoverable = before * rate * (1 - share);
      const expense = before + nonRecoverable;
      const terms = termsOf(model, text(cost.fields["Payment Terms ID"]));
      recurring.push({
        costId,
        month,
        classification,
        overhead,
        inEffect,
        expense,
        gross: expense + recoverable,
        recoverable,
        variable: text(cost.fields.Behaviour) === "Variable" ? expense : 0,
        paymentIndex: paymentIndex(month, asOf, forecastStart, terms),
        behaviour: text(cost.fields.Behaviour),
      });
    }
  }

  type PlannedOpex = { id: string; month: number; classification: string; expense: number; gross: number; recoverable: number; variable: number; paymentIndex: number; replaces: boolean; replacedAmount: number; activityId: string | null; channelId: string | null };
  const planned: PlannedOpex[] = [];
  const replacements = new Map<string, number>();
  for (const row of records(model, "OPEX Plan").filter((item) => text(item.fields.Status) === "Active" && text(item.fields["Scenario ID"]) === opexScenario)) {
    const id = text(row.fields["OPEX Plan ID"]);
    const month = monthOf(row.fields["Forecast Month"], forecastStart);
    const costId = text(row.fields["Operating Cost ID"]);
    const master = findById(model, "Operating Cost Master", "Operating Cost ID", costId);
    if (!id || !month || !forecastStart) continue;
    const classification = text(master?.fields.Classification) ?? "";
    if (classification === "VOH" || classification === "FOH") {
      issues.push(issue("OVERHEAD NOT ALLOWED", `${id} uses an overhead cost.`, "OPEX Plan", id, "/opex"));
      continue;
    }
    const planType = text(row.fields["Plan Type"]);
    const rateOverride = num(row.fields["Rate Override"]);
    const fixedOverride = num(row.fields["Fixed Amount Override"]);
    const driverQty = num(row.fields["Driver Qty"]);
    const masterAmount = num(master?.fields.Amount);
    let resolved = 0;
    let replaces = false;
    if (planType === "Confirm Recurring" && rateOverride === null && fixedOverride === null) {
      resolved = 0;
      replaces = false;
    } else if (planType === "Confirm Recurring" && (rateOverride !== null || fixedOverride !== null)) {
      resolved = fixedOverride ?? ((driverQty ?? 0) * (rateOverride ?? 0));
      replaces = true;
    } else if (planType === "Replacement Override") {
      resolved = fixedOverride ?? ((driverQty ?? 0) * (rateOverride ?? masterAmount ?? 0));
      replaces = true;
    } else if (fixedOverride !== null) resolved = fixedOverride;
    else if (rateOverride !== null) resolved = (driverQty ?? 0) * rateOverride;
    else if (driverQty !== null) resolved = driverQty * (masterAmount ?? 0);
    else resolved = masterAmount ?? 0;
    if (replaces) {
      const key = `${costId}|${month}`;
      replacements.set(key, (replacements.get(key) ?? 0) + 1);
      if ((replacements.get(key) ?? 0) > 1) issues.push(issue("DUPLICATE REPLACEMENT", `${id} duplicates a replacement of ${costId}.`, "OPEX Plan", id, "/opex"));
    }
    const asOf = isoDate(row.fields["Expense Date"]) || monthDate(forecastStart, month);
    const termsId = text(row.fields["Payment Terms Override ID"]) || text(master?.fields["Payment Terms ID"]);
    const taxId = text(row.fields["Tax Treatment Override ID"]) || text(master?.fields["Tax Treatment ID"]);
    const rate = scheduledTaxRate(model, taxId, asOf);
    const share = registered ? scheduledRecoverableShare(model, taxId, asOf) : 0;
    const recoverable = resolved * rate * share;
    const expense = resolved + resolved * rate * (1 - share);
    const pay = paymentIndex(month, asOf, forecastStart, termsOf(model, termsId));
    if (expense !== 0 && pay < 1) issues.push(issue("PREPAYMENT BEFORE FORECAST", `${id} payment falls before month 1.`, "OPEX Plan", id, "/opex"));
    const recurringAmount = recurring.find((item) => item.costId === costId && item.month === month && !item.overhead)?.expense ?? 0;
    planned.push({
      id,
      month,
      classification,
      expense,
      gross: expense + recoverable,
      recoverable,
      variable: text(master?.fields.Behaviour) === "Variable" ? expense : 0,
      paymentIndex: pay,
      replaces,
      replacedAmount: replaces ? recurringAmount : 0,
      activityId: text(row.fields["Activity ID"]),
      channelId: text(row.fields["Channel ID"]),
    });
  }

  type AssetMonth = { assetId: string; month: number; acquisition: number; depreciation: number; manufacturingDep: number; nonManufacturingDep: number; capexCash: number; capexPayable: number; proceeds: number; gain: number; gross: number; accum: number; recoverableTax: number; purchaseIndex: number; paymentIndex: number };
  const assets: AssetMonth[] = [];
  for (const asset of records(model, "CAPEX Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === assetScenario)) {
    const assetId = text(asset.fields["Asset ID"]);
    if (!assetId || !forecastStart) continue;
    const cost = num(asset.fields["Acquisition Cost"]);
    const residual = num(asset.fields["Residual Value"]);
    const life = num(asset.fields["Useful Life Months"]);
    const usage = num(asset.fields["Manufacturing Usage"]);
    if (cost === null) issues.push(issue("MISSING INPUT", `${assetId} acquisition cost is missing.`, "CAPEX Plan", assetId, "/labour"));
    if (residual === null) issues.push(issue("MISSING INPUT", `${assetId} residual value is missing.`, "CAPEX Plan", assetId, "/labour"));
    if (life === null) issues.push(issue("MISSING INPUT", `${assetId} useful life is missing.`, "CAPEX Plan", assetId, "/labour"));
    if (usage === null) issues.push(issue("MISSING INPUT", `${assetId} manufacturing usage is missing.`, "CAPEX Plan", assetId, "/labour"));
    if (cost === null || residual === null || life === null || life <= 0 || usage === null) continue;
    const origin = text(asset.fields["Asset Origin"]);
    const existing = origin === "Existing";
    const openingAd = existing ? num(asset.fields["Opening Accumulated Depreciation"]) : 0;
    if (existing && openingAd === null) issues.push(issue("MISSING INPUT", `${assetId} opening accumulated depreciation is missing.`, "CAPEX Plan", assetId, "/labour"));
    const purchaseMonth = monthOf(asset.fields["Purchase Month"], forecastStart) ?? monthOf(asset.fields["Purchase Date"], forecastStart) ?? (existing ? 1 : null);
    const inService = monthOf(asset.fields["In-service Month"], forecastStart) ?? purchaseMonth;
    const disposalMonth = monthOf(asset.fields["Disposal Month"], forecastStart);
    const proceeds = num(asset.fields["Disposal Proceeds"]);
    if (disposalMonth && (proceeds === null || proceeds < 0)) issues.push(issue("MISSING DISPOSAL PROCEEDS", `${assetId} disposal proceeds are missing.`, "CAPEX Plan", assetId, "/labour"));
    const lag = num(asset.fields["Payment Lag Months"]);
    const termsId = text(asset.fields["Payment Terms ID"]);
    if (lag !== null && termsId) issues.push(issue("USE LAG OR TERMS", `${assetId} has both payment lag and payment terms.`, "CAPEX Plan", assetId, "/labour"));
    const terms = termsOf(model, termsId);
    if ((num(terms?.fields["Advance Payment Months"]) ?? 0) > 0) issues.push(issue("ADVANCE TERMS NOT FOR CAPEX", `${assetId} uses advance payment terms.`, "CAPEX Plan", assetId, "/labour"));
    const purchaseDate = isoDate(asset.fields["Purchase Date"]) || (purchaseMonth ? monthDate(forecastStart, purchaseMonth) : null);
    const asOf = purchaseDate ?? forecastStart;
    const taxId = text(asset.fields["Tax Treatment ID"]);
    const rate = scheduledTaxRate(model, taxId, asOf);
    const share = registered ? scheduledRecoverableShare(model, taxId, asOf) : 0;
    const recoverableTax = existing ? 0 : (cost ?? 0) * rate * share;
    const acquisition = (cost ?? 0) + (cost ?? 0) * rate * (1 - share);
    const depreciable = acquisition - residual - (openingAd ?? 0);
    const monthlyDep = depreciable / life;
    const payIndex = termsId ? paymentIndex(purchaseMonth ?? 1, purchaseDate, forecastStart, terms) : (purchaseMonth ?? 1) + (lag ?? 0);
    let accum = openingAd ?? 0;
    let gross = existing ? acquisition : 0;
    let payable = 0;
    for (let month = 1; month <= horizon; month += 1) {
      let acquired = 0;
      if (!existing && purchaseMonth === month) {
        acquired = acquisition;
        gross += acquisition;
        payable += acquisition;
      }
      const cash = payIndex === month ? acquisition : 0;
      if (cash) payable = Math.max(0, payable - cash);
      const depreciating = inService !== null && month >= inService && month < inService + life && (disposalMonth === null || month < disposalMonth);
      const dep = depreciating ? monthlyDep : 0;
      accum += dep;
      let disposalProceeds = 0;
      let gain = 0;
      if (disposalMonth === month) {
        disposalProceeds = proceeds ?? 0;
        gain = disposalProceeds - (gross - accum);
        gross = 0;
        accum = 0;
      }
      assets.push({
        assetId,
        month,
        acquisition: acquired,
        depreciation: dep,
        manufacturingDep: dep * usage,
        nonManufacturingDep: dep * (1 - usage),
        capexCash: existing ? 0 : cash,
        capexPayable: payable,
        proceeds: disposalProceeds,
        gain,
        gross,
        accum,
        recoverableTax: purchaseMonth === month ? recoverableTax : 0,
        purchaseIndex: purchaseMonth ?? 1,
        paymentIndex: payIndex,
      });
    }
  }

  type LoanMonth = { loanId: string; month: number; opening: number; drawdown: number; closing: number; repayment: number; current: number; interest: number; interestPaid: number; accruedInterest: number; feesPaid: number; feeAmort: number; feeExpense: number; deferredFees: number };
  const loans: LoanMonth[] = [];
  for (const loan of records(model, "Loan Terms").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === loanScenario)) {
    const loanId = text(loan.fields["Loan ID"]);
    if (!loanId || !forecastStart) continue;
    const principal = num(loan.fields["Principal Amount"]);
    const rate = num(loan.fields["Annual Interest Rate"]);
    const term = num(loan.fields["Loan Term Months"]);
    const fees = num(loan.fields["Financing Fees"]);
    const method = text(loan.fields["Repayment Method"]);
    if (principal === null) issues.push(issue("MISSING INPUT", `${loanId} principal is missing.`, "Loan Terms", loanId, "/finance"));
    if (rate === null) issues.push(issue("MISSING INPUT", `${loanId} interest rate is missing.`, "Loan Terms", loanId, "/finance"));
    if (term === null) issues.push(issue("MISSING INPUT", `${loanId} term is missing.`, "Loan Terms", loanId, "/finance"));
    if (fees === null) issues.push(issue("MISSING INPUT", `${loanId} financing fees are missing.`, "Loan Terms", loanId, "/finance"));
    if (!method) issues.push(issue("MISSING INPUT", `${loanId} repayment method is missing.`, "Loan Terms", loanId, "/finance"));
    if (principal === null || rate === null || term === null || fees === null || !method) continue;
    const existing = text(loan.fields["Loan Origin"]) === "Existing";
    const startIndex = existing ? 1 : (monthOf(loan.fields["Drawdown Month"], forecastStart) ?? 1);
    const grace = num(loan.fields["Principal Grace Months"]) ?? 0;
    const interval = Math.max(1, num(loan.fields["Payment Interval Months"]) ?? 1);
    const repaymentMonths = Math.max(1, term - grace);
    const payments = repaymentMonths / interval;
    const monthlyRate = rate / 12;
    const ratePerPeriod = monthlyRate * interval;
    const levelPayment = method === "Equal payment" ? excelPmt(ratePerPeriod, payments, -principal) : 0;
    const maturity = method === "Custom"
      ? Math.max(0, ...records(model, "Loan Schedule").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Loan ID"]) === loanId).map((row) => monthOf(row.fields["Scheduled Month"], forecastStart) ?? 0))
      : startIndex + term - 1;
    const timing = text(loan.fields["Interest Timing"]) === "Pay following month" ? 1 : text(loan.fields["Interest Timing"]) === "Pay at maturity" ? 2 : 0;
    const capitalize = text(loan.fields["Financing Fee Treatment"]) === "Capitalize and Amortize";
    if (method === "Custom") {
      const scheduled = records(model, "Loan Schedule").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Loan ID"]) === loanId).reduce((sum, row) => sum + (num(row.fields["Scheduled Principal"]) ?? 0), 0);
      if (Math.abs(scheduled - principal) > 0.01) issues.push(issue("SCHEDULE DOES NOT REPAY PRINCIPAL", `${loanId} custom schedule does not repay principal.`, "Loan Schedule", loanId, "/finance"));
    }
    let accrued = existing ? (num(loan.fields["Opening Accrued Interest"]) ?? 0) : 0;
    const schedulePaid = (through: number) => records(model, "Loan Schedule")
      .filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Loan ID"]) === loanId && (monthOf(row.fields["Scheduled Month"], forecastStart) ?? 9999) <= through)
      .reduce((sum, row) => sum + (num(row.fields["Scheduled Principal"]) ?? 0), 0);
    const closeAt = (month: number) => closingPrincipal(method, principal, month - startIndex + 1, grace, repaymentMonths, interval, payments, ratePerPeriod, levelPayment, schedulePaid(month));
    for (let month = 1; month <= horizon; month += 1) {
      const loanMonth = month - startIndex + 1;
      const opening = month === 1 ? (existing ? principal : 0) : closeAt(month - 1);
      const drawdown = !existing && month === startIndex ? principal : 0;
      const closing = closeAt(month);
      const repayment = opening + drawdown - closing;
      const later = closeAt(month + 12);
      const current = closing - later;
      const scheduledInterestRows = records(model, "Loan Schedule").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Loan ID"]) === loanId && monthOf(row.fields["Scheduled Month"], forecastStart) === month && (num(row.fields["Scheduled Interest"]) ?? 0) !== 0);
      const scheduledInterest = scheduledInterestRows.reduce((sum, row) => sum + (num(row.fields["Scheduled Interest"]) ?? 0), 0);
      const interest = method === "Custom" && scheduledInterestRows.length > 0 ? scheduledInterest : (opening + drawdown) * monthlyRate;
      const paymentDue = loanMonth >= 1 && loanMonth % interval === 0 ? 1 : 0;
      const interestPaid = month >= maturity ? accrued + interest : paymentDue * (timing === 0 ? accrued + interest : timing === 1 ? accrued : 0);
      const closingInterest = accrued + interest - interestPaid;
      const feesPaid = loanMonth === 1 ? fees : 0;
      const feeAmort = capitalize && loanMonth >= 1 && loanMonth <= term ? fees / term : 0;
      const feeExpense = capitalize ? feeAmort : feesPaid;
      const deferredFees = capitalize && loanMonth >= 1 ? Math.max(0, fees * (1 - loanMonth / term)) : 0;
      loans.push({ loanId, month, opening, drawdown, closing, repayment, current, interest, interestPaid, accruedInterest: closingInterest, feesPaid, feeAmort, feeExpense, deferredFees });
      accrued = closingInterest;
    }
  }

  type SaleCash = { month: number; collectionIndex: number; processor: boolean; gross: number; deposit: number; depositIndex: number; fees: number; feesDeducted: number; feesPaid: number; balance: number; outputTax: number; net: number };
  const saleCash: SaleCash[] = [];
  for (const sale of records(model, "Sales Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === salesScenario)) {
    const salesPlanId = text(sale.fields["Sales Plan ID"]);
    const live = operational.sales.find((row) => row.salesPlanId === salesPlanId);
    if (!salesPlanId || !live || !forecastStart) continue;
    const month = live.monthIndex;
    const pool = findById(model, "Supply Pool Master", "Supply Pool ID", text(sale.fields["Supply Pool ID"]));
    const granularity = text(pool?.fields["Period Granularity"]);
    const asOf = isoDate(sale.fields["Transaction Date"]) || (granularity === "Day" ? isoDate(pool?.fields["Supply Date"]) : null) || isoDate(sale.fields["Forecast Month"]) || monthDate(forecastStart, month);
    let treatment = text(sale.fields["Tax Treatment Override ID"]);
    const price = live.channelId ? selectEffective(records(model, "Channel Price Master"), selectedScenario, asOf, (row) => {
      const sku = text(row.fields["Selling SKU ID"]);
      const channel = text(row.fields["Channel ID"]);
      return sku && channel ? `${sku}|${channel}` : null;
    }, `${live.skuId}|${live.channelId}`) : null;
    treatment = treatment || text(price?.fields["Tax Treatment ID"]) || text(findById(model, "Selling SKU Master", "Selling SKU ID", live.skuId)?.fields["Default Tax Treatment ID"]);
    const rate = registered ? scheduledTaxRate(model, treatment, asOf) : 0;
    const net = live.draftRevenue ?? 0;
    const outputTax = net * rate;
    const gross = net + outputTax;
    const customer = findById(model, "Customer Master", "Customer ID", text(sale.fields["Customer ID"]));
    const termsId = text(sale.fields["Payment Terms Override ID"]) || text(customer?.fields["Payment Terms ID"]) || text(findById(model, "Sales Channel Master", "Channel ID", live.channelId)?.fields["Payment Terms ID"]);
    const terms = termsOf(model, termsId);
    if ((num(terms?.fields["Advance Payment Months"]) ?? 0) > 0) issues.push(issue("ADVANCE TERMS NOT FOR SALES", `${salesPlanId} uses advance payment terms.`, "Sales Plan", salesPlanId, "/sales"));
    const processor = text(terms?.fields["Settlement Type"]) === "Processor";
    const feePct = num(terms?.fields["Fee Percentage"]) ?? 0;
    const feeFixed = num(terms?.fields["Fixed Fee per Order"]) ?? 0;
    const orders = num(sale.fields["Order Count"]);
    if (orders === null && feeFixed > 0) issues.push(issue("MISSING ORDER COUNT", `${salesPlanId} order count is missing.`, "Sales Plan", salesPlanId, "/sales"));
    const feeBase = text(terms?.fields["Fee Base"]) === "Net of tax" ? net : gross;
    const fees = live.processingFees ?? (feeBase * feePct + (orders ?? 0) * feeFixed);
    const deducted = text(terms?.fields["Fee Settlement"]) === "Deducted at settlement" ? fees : 0;
    const depositShare = num(terms?.fields["Deposit Share"]) ?? 0;
    const deposit = gross * depositShare;
    const lead = num(terms?.fields["Deposit Lead Months"]) ?? 0;
    const depositIndex = deposit === 0 ? 0 : month - lead;
    if (deposit !== 0 && depositIndex < 1) issues.push(issue("DEPOSIT BEFORE FORECAST", `${salesPlanId} deposit falls before month 1.`, "Sales Plan", salesPlanId, "/sales"));
    saleCash.push({
      month,
      collectionIndex: collectionIndex(month, asOf, forecastStart, terms),
      processor,
      gross,
      deposit,
      depositIndex,
      fees,
      feesDeducted: deducted,
      feesPaid: fees - deducted,
      balance: gross - deposit - deducted,
      outputTax,
      net,
    });
  }

  type PurchaseCash = { month: number; paymentIndex: number; gross: number; recoverable: number; nonRecoverable: number };
  const purchases: PurchaseCash[] = [];
  for (const purchase of records(model, "Purchase Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === purchScenario)) {
    const id = text(purchase.fields["Purchase Plan ID"]);
    const month = monthOf(purchase.fields["Forecast Month"], forecastStart);
    const qty = num(purchase.fields["Purchase Qty"]);
    const materialId = text(purchase.fields["Material ID"]);
    const material = findById(model, "Ingredients Master", "Material ID", materialId);
    if (!id || !month || !forecastStart || qty === null || !materialId) continue;
    const asOf = isoDate(purchase.fields["Receipt Date"]) || isoDate(purchase.fields["Forecast Month"]) || monthDate(forecastStart, month);
    const supplierId = text(purchase.fields["Supplier ID"]) || text(material?.fields["Default Supplier ID"]);
    const conversion = baseUnitsPerPurchaseUnit(model, text(material?.fields["Purchase Unit"]), text(material?.fields["Base Unit"]), material?.fields["Base Units per Package"]);
    const override = purchase.fields["Unit Price Override"] === null || purchase.fields["Unit Price Override"] === "" ? null : num(purchase.fields["Unit Price Override"]);
    let unitPrice = override;
    if (unitPrice === null && supplierId) {
      const selected = selectEffective(records(model, "Supplier Price Master"), selectedScenario, asOf, (row) => {
        const m = text(row.fields["Material ID"]);
        const s = text(row.fields["Supplier ID"]);
        return m && s ? `${m}|${s}` : null;
      }, `${materialId}|${supplierId}`);
      const listPrice = num(selected?.fields["Purchase Price"]);
      const priceQty = num(selected?.fields["Purchase Qty"]);
      if (listPrice !== null && priceQty !== null && priceQty > 0 && conversion) unitPrice = listPrice / priceQty;
    }
    const net = unitPrice === null ? 0 : qty * unitPrice;
    const treatment = text(purchase.fields["Tax Treatment Override ID"]) || text(material?.fields["Tax Treatment ID"]);
    const rate = scheduledTaxRate(model, treatment, asOf);
    const share = registered ? scheduledRecoverableShare(model, treatment, asOf) : 0;
    const termsId = text(purchase.fields["Payment Terms Override ID"]) || text(findById(model, "Supplier Master", "Supplier ID", supplierId)?.fields["Payment Terms ID"]);
    purchases.push({
      month,
      paymentIndex: paymentIndex(month, asOf, forecastStart, termsOf(model, termsId)),
      gross: net + net * rate,
      recoverable: net * rate * share,
      nonRecoverable: net * rate * (1 - share),
    });
  }

  const openingInvoices = records(model, "Opening Invoices").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === invoiceScenario);
  const writeOffs = records(model, "Receivable Write-offs").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === writeOffScenario);
  for (const row of openingInvoices) {
    const id = text(row.fields["Opening Invoice ID"]);
    const amount = num(row.fields.Amount);
    const settle = monthOf(row.fields["Settlement Month"], forecastStart);
    if (amount === null) issues.push(issue("MISSING INPUT", `${id} amount is missing.`, "Opening Invoices", id ?? "", "/finance"));
    if (settle === null) issues.push(issue("MISSING INPUT", `${id} settlement month is missing.`, "Opening Invoices", id ?? "", "/finance"));
    else if (settle < 1) issues.push(issue("SETTLEMENT BEFORE FORECAST", `${id} settles before month 1.`, "Opening Invoices", id ?? "", "/finance"));
  }
  for (const row of writeOffs) {
    const id = text(row.fields["Write-off ID"]);
    const writeMonth = monthOf(row.fields["Forecast Month"], forecastStart);
    const collectMonth = monthOf(row.fields["Original Collection Month"], forecastStart);
    if (num(row.fields.Amount) === null) issues.push(issue("MISSING INPUT", `${id} amount is missing.`, "Receivable Write-offs", id ?? "", "/finance"));
    if (writeMonth === null || collectMonth === null) issues.push(issue("MISSING INPUT", `${id} write-off or collection month is missing.`, "Receivable Write-offs", id ?? "", "/finance"));
    else if (collectMonth < writeMonth) issues.push(issue("COLLECTION BEFORE WRITE-OFF", `${id} collection is before the write-off month.`, "Receivable Write-offs", id ?? "", "/finance"));
  }
  const ownerRows = records(model, "Owner Financing").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === ownScenario);
  const taxAdj = records(model, "Income Tax Adjustments").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === taxAdjScenario);
  const icfRows = records(model, "Investment Cash Flows").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === icfScenario);

  const enteredAr = openingAr ?? 0;
  const enteredAp = openingAp ?? 0;
  const invoiceAr = openingInvoices.filter((row) => text(row.fields.Account) === "Customer AR").reduce((sum, row) => sum + (num(row.fields.Amount) ?? 0), 0);
  const invoiceAp = openingInvoices.filter((row) => text(row.fields.Account) === "Supplier AP").reduce((sum, row) => sum + (num(row.fields.Amount) ?? 0), 0);
  if (openingInvoices.some((row) => text(row.fields.Account) === "Customer AR") && enteredAr !== 0) {
    issues.push(issue("OPENING BOTH WAYS", "Customer AR opening is entered as a summary amount and as opening invoices.", "Opening Invoices", "", "/finance"));
  }
  if (openingInvoices.some((row) => text(row.fields.Account) === "Supplier AP") && enteredAp !== 0) {
    issues.push(issue("OPENING BOTH WAYS", "Supplier AP opening is entered as a summary amount and as opening invoices.", "Opening Invoices", "", "/finance"));
  }
  const openingArResolved = enteredAr + invoiceAr;
  const openingApResolved = enteredAp + invoiceAp;

  const monthly: MonthlyFinance[] = [];
  let ar = openingArResolved;
  let par = openingPar ?? 0;
  let ap = openingApResolved;
  let accruedPayroll = openingAccPay ?? 0;
  let accruedExp = openingAccExp ?? 0;
  let prepaid = openingPrep ?? 0;
  let deferred = openingDefRev ?? 0;
  let salesTax = openingTax ?? 0;
  let incomeTaxPay = openingItax ?? 0;
  let cash = openingCash;
  let equity = openingEquity ?? 0;
  let retained = openingRe ?? 0;
  let ytdTaxable = 0;
  let ytdTax = 0;
  let lossesAvailable = openingLoss ?? 0;
  let carry = 0;
  let peakGap = 0;
  let lowest: number | null = null;
  let firstGap: number | "None" = "None";

  for (let month = 1; month <= horizon; month += 1) {
    const op = operational.monthly.find((row) => row.monthIndex === month);
    const readyOps = Boolean(op?.ready);
    const recurringOpexRows = recurring.filter((row) => row.month === month && !row.overhead);
    const replaced = planned.filter((row) => row.month === month && row.replaces).reduce((sum, row) => sum + row.replacedAmount, 0);
    const recurringOpex = recurringOpexRows.reduce((sum, row) => sum + row.expense, 0) - replaced;
    const plannedOpex = planned.filter((row) => row.month === month).reduce((sum, row) => sum + row.expense, 0);
    const writeOffAmt = writeOffs.filter((row) => monthOf(row.fields["Forecast Month"], forecastStart) === month).reduce((sum, row) => {
      const amount = num(row.fields.Amount);
      if (amount === null) issues.push(issue("MISSING INPUT", `${text(row.fields["Write-off ID"])} amount is missing.`, "Receivable Write-offs", text(row.fields["Write-off ID"]) ?? "", "/finance"));
      return sum + (amount ?? 0);
    }, 0);
    const prepaidRelease = month === (openings.get("OA-PREP")?.settlement ?? -1) ? (openingPrep ?? 0) : 0;
    const sellingPayroll = operational.labour.filter((row) => row.monthIndex === month && row.classification === "Selling").reduce((sum, row) => sum + (row.loadedPayroll ?? 0), 0);
    const adminPayroll = operational.labour.filter((row) => row.monthIndex === month && (row.classification === "Administrative" || row.classification === "Admin")).reduce((sum, row) => sum + (row.loadedPayroll ?? 0), 0);
    const processingFees = op?.processingFees ?? 0;
    const sellingExpense = recurringOpexRows.filter((row) => row.classification === "Selling Expense").reduce((sum, row) => sum + row.expense, 0) + planned.filter((row) => row.month === month && row.classification === "Selling Expense").reduce((sum, row) => sum + row.expense, 0) - planned.filter((row) => row.month === month && row.replaces && row.classification === "Selling Expense").reduce((sum, row) => sum + row.replacedAmount, 0);
    const generalAdmin = recurringOpexRows.filter((row) => row.classification === "General and Administrative").reduce((sum, row) => sum + row.expense, 0) + planned.filter((row) => row.month === month && row.classification === "General and Administrative").reduce((sum, row) => sum + row.expense, 0) - planned.filter((row) => row.month === month && row.replaces && row.classification === "General and Administrative").reduce((sum, row) => sum + row.replacedAmount, 0);
    const otherOperating = recurringOpexRows.filter((row) => row.classification === "Other Operating Expense").reduce((sum, row) => sum + row.expense, 0) + planned.filter((row) => row.month === month && row.classification === "Other Operating Expense").reduce((sum, row) => sum + row.expense, 0) + prepaidRelease + writeOffAmt;
    const opexExDep = recurringOpex + plannedOpex + prepaidRelease + writeOffAmt + sellingPayroll + adminPayroll + processingFees;
    const variableOpex = recurringOpexRows.reduce((sum, row) => sum + row.variable, 0) - planned.filter((row) => row.month === month && row.replaces).reduce((sum, row) => {
      const master = findById(model, "Operating Cost Master", "Operating Cost ID", records(model, "OPEX Plan").find((item) => text(item.fields["OPEX Plan ID"]) === row.id)?.fields["Operating Cost ID"] as string);
      return sum + (text(master?.fields.Behaviour) === "Variable" ? row.replacedAmount : 0);
    }, 0) + planned.filter((row) => row.month === month).reduce((sum, row) => sum + row.variable, 0) + processingFees;
    const nonMfgDep = assets.filter((row) => row.month === month).reduce((sum, row) => sum + row.nonManufacturingDep, 0);
    const mfgDep = assets.filter((row) => row.month === month).reduce((sum, row) => sum + row.manufacturingDep, 0);
    const totalOpex = opexExDep + nonMfgDep;
    const revenue = op?.draftRevenue ?? null;
    const cogs = op?.cogs ?? null;
    const grossProfit = revenue !== null && cogs !== null ? revenue - cogs : null;
    const ebit = grossProfit !== null ? grossProfit - totalOpex : null;
    const ebitda = ebit !== null ? ebit + nonMfgDep + mfgDep : null;
    const interest = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.interest, 0);
    const feeExpense = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.feeExpense, 0);
    const gain = assets.filter((row) => row.month === month).reduce((sum, row) => sum + row.gain, 0);
    const ebt = ebit !== null ? ebit - interest - feeExpense + gain : null;
    const adjustments = taxAdj.filter((row) => monthOf(row.fields["Forecast Month"], forecastStart) === month).reduce((sum, row) => {
      const amount = num(row.fields.Adjustment);
      if (amount === null) issues.push(issue("MISSING INPUT", `${text(row.fields["Tax Adjustment ID"])} adjustment is missing.`, "Income Tax Adjustments", text(row.fields["Tax Adjustment ID"]) ?? "", "/finance"));
      return sum + (amount ?? 0);
    }, 0);
    const asOf = forecastStart ? monthDate(forecastStart, month) : "";
    const incomeChange = records(model, "Tax Rate Changes").find((row) => text(row.fields.Status) === "Active" && text(row.fields["Tax Treatment ID or INCOME"]) === "INCOME" && asOf && inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"] ?? null));
    const incomeRate = entity === "Corporate" ? (num(incomeChange?.fields["Tax Rate"]) ?? incomeRateBase ?? 0) : 0;
    const taxableBefore = (ebt ?? 0) + adjustments;
    const date = forecastStart ? monthDate(forecastStart, month) : "2026-01-01";
    const monthNo = Number(date.slice(5, 7));
    const newFy = month === 1 || monthNo === ((fye % 12) + 1);
    if (newFy && month !== 1) {
      lossesAvailable = carry;
      ytdTaxable = 0;
      ytdTax = 0;
    }
    let taxExpense = 0;
    if (taxMethod === "Fiscal year with loss carryforward") {
      ytdTaxable += taxableBefore;
      const used = Math.min(lossesAvailable, Math.max(0, ytdTaxable) * (lossLimit ?? 0));
      const base = Math.max(0, ytdTaxable) - used;
      const taxToDate = base * incomeRate;
      taxExpense = taxToDate - ytdTax;
      ytdTax = taxToDate;
      carry = Math.max(0, lossesAvailable - used) + Math.max(0, -ytdTaxable);
    } else {
      taxExpense = Math.max(0, taxableBefore) * incomeRate;
    }
    const netIncome = ebt !== null ? ebt - taxExpense : null;

    const invoices = saleCash.filter((row) => row.month === month && !row.processor).reduce((sum, row) => sum + row.balance, 0);
    const scheduled = saleCash.filter((row) => !row.processor && row.collectionIndex === month).reduce((sum, row) => sum + row.balance, 0)
      + (month === (openings.get("OA-AR")?.settlement ?? -1) ? (openingAr ?? 0) : 0)
      + openingInvoices.filter((row) => text(row.fields.Account) === "Customer AR" && monthOf(row.fields["Settlement Month"], forecastStart) === month).reduce((sum, row) => sum + (num(row.fields.Amount) ?? 0), 0);
    const cancelled = writeOffs.filter((row) => monthOf(row.fields["Original Collection Month"], forecastStart) === month).reduce((sum, row) => sum + (num(row.fields.Amount) ?? 0), 0);
    const collections = scheduled - cancelled;
    const openingArMonth = ar;
    ar = openingArMonth + invoices - collections - writeOffAmt;
    if (writeOffAmt > 0 && writeOffAmt - 0.01 > openingArMonth + invoices) issues.push(issue("WRITE-OFF EXCEEDS RECEIVABLES", `Write-offs exceed receivables in month ${month}.`, "Receivable Write-offs", "", "/finance"));

    const processed = saleCash.filter((row) => row.month === month && row.processor).reduce((sum, row) => sum + row.balance, 0);
    const processorSettlements = saleCash.filter((row) => row.processor && row.collectionIndex === month).reduce((sum, row) => sum + row.balance, 0)
      + (month === (openings.get("OA-PAR")?.settlement ?? -1) ? (openingPar ?? 0) : 0);
    par = par + processed - processorSettlements;

    const capexTax = assets.filter((row) => row.purchaseIndex === month).reduce((sum, row) => sum + row.recoverableTax, 0);
    const supplierInvoices = purchases.filter((row) => row.month === month).reduce((sum, row) => sum + row.gross, 0) + capexTax;
    const supplierPayments = purchases.filter((row) => row.paymentIndex === month).reduce((sum, row) => sum + row.gross, 0)
      + assets.filter((row) => row.paymentIndex === month).reduce((sum, row) => sum + row.recoverableTax, 0)
      + (month === (openings.get("OA-AP")?.settlement ?? -1) ? (openingAp ?? 0) : 0)
      + openingInvoices.filter((row) => text(row.fields.Account) === "Supplier AP" && monthOf(row.fields["Settlement Month"], forecastStart) === month).reduce((sum, row) => sum + (num(row.fields.Amount) ?? 0), 0);
    ap = ap + supplierInvoices - supplierPayments;

    const payrollIncurred = operational.labour.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + (row.loadedPayroll ?? 0), 0);
    let payrollPaid = 0;
    for (const shift of records(model, "Shift Plan").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === shiftScenario)) {
      const live = operational.labour.find((row) => row.shiftPlanId === text(shift.fields["Shift Plan ID"]));
      if (!live) continue;
      const lag = num(shift.fields["Payment Lag Override"]) ?? payrollLag ?? 0;
      if (live.monthIndex + lag === month) payrollPaid += live.loadedPayroll ?? 0;
    }
    payrollPaid += month === (openings.get("OA-ACCPAY")?.settlement ?? -1) ? (openingAccPay ?? 0) : 0;
    accruedPayroll = accruedPayroll + payrollIncurred - payrollPaid;

    const expensesIncurred = recurring.filter((row) => row.month === month).reduce((sum, row) => sum + row.gross, 0) + planned.filter((row) => row.month === month).reduce((sum, row) => sum + row.gross, 0);
    const expensesPaid = recurring.filter((row) => row.paymentIndex === month).reduce((sum, row) => sum + row.gross, 0)
      + planned.filter((row) => row.paymentIndex === month).reduce((sum, row) => sum + row.gross, 0)
      + (month === (openings.get("OA-ACCEXP")?.settlement ?? -1) ? (openingAccExp ?? 0) : 0);
    const openingAccrued = accruedExp;
    const openingPrepaid = prepaid;
    accruedExp = Math.max(0, openingAccrued + Math.max(0, expensesIncurred - expensesPaid) - Math.max(0, expensesPaid - expensesIncurred > 0 ? 0 : 0));
    // Accrued expenses: incurred on or before month and paid after. Prepaid: paid on or before and incurred after.
    accruedExp = 0;
    prepaid = 0;
    // Rebuild from schedules rather than a running approximation.
    const incurredToDate = (through: number) => {
      let total = openingAccExp ?? 0;
      for (let m = 1; m <= through; m += 1) total += recurring.filter((row) => row.month === m).reduce((sum, row) => sum + row.gross, 0) + planned.filter((row) => row.month === m).reduce((sum, row) => sum + row.gross, 0);
      return total;
    };
    const paidToDate = (through: number) => {
      let total = 0;
      for (let m = 1; m <= through; m += 1) {
        total += recurring.filter((row) => row.paymentIndex === m).reduce((sum, row) => sum + row.gross, 0) + planned.filter((row) => row.paymentIndex === m).reduce((sum, row) => sum + row.gross, 0);
        if (m === (openings.get("OA-ACCEXP")?.settlement ?? -1)) total += openingAccExp ?? 0;
      }
      return total;
    };
    const incurred = incurredToDate(month);
    const paid = paidToDate(month);
    accruedExp = Math.max(0, incurred - paid);
    prepaid = Math.max(0, paid - incurred) + (month === 1 ? 0 : 0);
    void openingPrepaid;

    const depositsReceived = saleCash.filter((row) => row.depositIndex === month).reduce((sum, row) => sum + row.deposit, 0);
    const depositsApplied = saleCash.filter((row) => row.month === month).reduce((sum, row) => sum + row.deposit, 0) + (month === (openings.get("OA-DEFREV")?.settlement ?? -1) ? (openingDefRev ?? 0) : 0);
    deferred = deferred + depositsReceived - depositsApplied;

    const inventoryRows = operational.materials.filter((row) => row.monthIndex === month);
    let rawInv = 0;
    let packInv = 0;
    for (const row of inventoryRows) {
      const type = text(findById(model, "Ingredients Master", "Material ID", row.materialId)?.fields["Material Type"]);
      const value = (row.closingQty ?? 0) === 0 ? 0 : (row.closingQty ?? 0) * (row.issueRate ?? 0);
      if (type === "Packaging") packInv += value;
      else rawInv += value;
    }
    const openingInv = month === 1 ? 0 : (monthly[month - 2]?.totalInventory ?? 0);
    const totalInv = rawInv + packInv;

    const outputTax = saleCash.filter((row) => row.month === month).reduce((sum, row) => sum + row.outputTax, 0);
    const recoverable = purchases.filter((row) => row.month === month).reduce((sum, row) => sum + row.recoverable, 0)
      + planned.filter((row) => row.month === month).reduce((sum, row) => sum + row.recoverable, 0)
      + recurring.filter((row) => row.month === month).reduce((sum, row) => sum + row.recoverable, 0)
      + capexTax;
    const netSalesTax = outputTax - recoverable;
    const remittance = (month > (salesTaxLag ?? 0) ? (month - (salesTaxLag ?? 0) === month ? netSalesTax : (monthly.find((row) => row.monthIndex === month - (salesTaxLag ?? 0))?.netSalesTax ?? 0)) : 0)
      + (month === (openings.get("OA-TAX")?.settlement ?? -1) ? (openingTax ?? 0) : 0);
    const laggedNet = month - (salesTaxLag ?? 0) >= 1 ? (month - (salesTaxLag ?? 0) === month ? netSalesTax : monthly.find((row) => row.monthIndex === month - (salesTaxLag ?? 0))?.netSalesTax ?? 0) : 0;
    const salesRemit = laggedNet + (month === (openings.get("OA-TAX")?.settlement ?? -1) ? (openingTax ?? 0) : 0);
    salesTax = salesTax + netSalesTax - salesRemit;
    const laggedTax = month - (incomeTaxLag ?? 0) >= 1 ? (month - (incomeTaxLag ?? 0) === month ? taxExpense : monthly.find((row) => row.monthIndex === month - (incomeTaxLag ?? 0))?.taxExpense ?? 0) : 0;
    const incomePaid = laggedTax + (month === (openings.get("OA-ITAX")?.settlement ?? -1) ? (openingItax ?? 0) : 0);
    incomeTaxPay = incomeTaxPay + taxExpense - incomePaid;

    const capexPayments = assets.filter((row) => row.month === month).reduce((sum, row) => sum + row.capexCash, 0);
    const proceeds = assets.filter((row) => row.month === month).reduce((sum, row) => sum + row.proceeds, 0);
    const drawdowns = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.drawdown, 0);
    const principal = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.repayment, 0);
    const interestPaid = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.interestPaid, 0);
    const accruedInterest = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.accruedInterest, 0);
    const deferredFees = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.deferredFees, 0);
    const feeAmort = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.feeAmort, 0);
    const capitalizedFees = loans.filter((row) => row.month === month && text(findById(model, "Loan Terms", "Loan ID", row.loanId)?.fields["Financing Fee Treatment"]) === "Capitalize and Amortize").reduce((sum, row) => sum + row.feesPaid, 0);
    const contributions = ownerRows.filter((row) => monthOf(row.fields["Transaction Month"], forecastStart) === month && text(row.fields.Type) === "Contribution").reduce((sum, row) => sum + (num(row.fields.Amount) ?? 0), 0);
    const distributions = ownerRows.filter((row) => monthOf(row.fields["Transaction Month"], forecastStart) === month && text(row.fields.Type) === "Distribution").reduce((sum, row) => sum + (num(row.fields.Amount) ?? 0), 0);
    equity += contributions;
    retained += (netIncome ?? 0) - distributions;

    const prev = monthly[month - 2];
    const changeAr = - (ar - (month === 1 ? openingArResolved : prev.customerAr));
    const changePar = - (par - (month === 1 ? (openingPar ?? 0) : prev.processorReceivables));
    const changeInv = - (totalInv - (month === 1 ? 0 : prev.totalInventory));
    const changePrep = - (prepaid - (month === 1 ? (openingPrep ?? 0) : prev.prepaidExpenses));
    const changeAp = ap - (month === 1 ? openingApResolved : prev.accountsPayable);
    const changePay = accruedPayroll - (month === 1 ? (openingAccPay ?? 0) : prev.accruedPayroll);
    const changeExp = accruedExp - (month === 1 ? (openingAccExp ?? 0) : prev.accruedExpenses);
    const changeInt = accruedInterest - (month === 1 ? 0 : prev.accruedInterest);
    const changeDef = deferred - (month === 1 ? (openingDefRev ?? 0) : prev.deferredRevenue);
    const changeTax = (salesTax + incomeTaxPay) - (month === 1 ? (openingTax ?? 0) + (openingItax ?? 0) : prev.salesTaxPayable + prev.incomeTaxPayable);
    const depAdd = nonMfgDep + mfgDep;
    const cfo = netIncome === null ? null : netIncome + depAdd + feeAmort - gain + changeAr + changePar + changeInv + changePrep + changeAp + changePay + changeExp + changeInt + changeDef + changeTax;
    const cfi = -capexPayments + proceeds;
    const cff = drawdowns - principal - capitalizedFees + contributions - distributions;
    const openingCashMonth = month === 1 ? openingCash : prev.closingCash;
    const closingCash = openingCashMonth !== null && cfo !== null ? openingCashMonth + cfo + cfi + cff : null;
    const feesPaidNow = saleCash.filter((row) => row.month === month).reduce((sum, row) => sum + row.feesPaid, 0);
    const direct = collections + processorSettlements + depositsReceived - supplierPayments - payrollPaid - expensesPaid - feesPaidNow - interestPaid - salesRemit - incomePaid - capexPayments + proceeds + drawdowns - principal - capitalizedFees + contributions - distributions;
    const directCheck = closingCash !== null && openingCashMonth !== null ? (closingCash - openingCashMonth) - direct : null;

    const grossFa = assets.filter((row) => row.month === month).reduce((sum, row) => sum + row.gross, 0);
    const accum = -assets.filter((row) => row.month === month).reduce((sum, row) => sum + row.accum, 0);
    const capexPayable = assets.filter((row) => row.month === month).reduce((sum, row) => sum + row.capexPayable, 0);
    const currentDebt = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.current, 0);
    const closingDebt = loans.filter((row) => row.month === month).reduce((sum, row) => sum + row.closing, 0);
    const longTerm = closingDebt - currentDebt;
    const currentAssets = closingCash !== null ? closingCash + ar + par + rawInv + packInv + prepaid : null;
    const currentLiab = ap + accruedPayroll + accruedExp + accruedInterest + deferred + capexPayable + salesTax + incomeTaxPay + currentDebt;
    const totalAssets = currentAssets !== null ? currentAssets + grossFa + accum + deferredFees : null;
    const totalLiab = currentLiab + longTerm;
    const totalEquity = equity + retained;
    const difference = totalAssets !== null ? totalAssets - (totalLiab + totalEquity) : null;

    const contribution = op?.companyContributionMargin ?? null;
    const cmRatio: Measure = !readyOps ? "NOT READY" : revenue && revenue !== 0 && contribution !== null ? contribution / revenue : "N/A";
    const fixedPayroll = (op?.payroll ?? 0) + sellingPayroll + adminPayroll;
    const fixedOh = operational.overhead.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + row.fohIncurred, 0);
    const fixedOpex = totalOpex - nonMfgDep - variableOpex;
    const fixedBase = fixedPayroll + fixedOh + Math.max(0, fixedOpex);
    const breakEven: Measure = !readyOps ? "NOT READY" : typeof cmRatio === "number" && cmRatio > 0 ? fixedBase / cmRatio : "N/A";
    const workingCapital = currentAssets !== null ? currentAssets - currentLiab : null;
    const burn = cfo === null ? null : Math.max(0, -cfo);
    const runway: Measure = burn === null ? null : burn === 0 ? "N/A" : Math.max(0, closingCash ?? 0) / burn;
    const gap = closingCash !== null && minCash !== null ? Math.max(0, minCash - closingCash) : null;
    if (gap !== null) peakGap = Math.max(peakGap, gap);
    if (closingCash !== null) lowest = lowest === null ? closingCash : Math.min(lowest, closingCash);
    if (gap && gap > 0 && firstGap === "None") firstGap = month;

    const financeReady = readyOps && issues.length === 0 && openingCash !== null;
    monthly.push({
      monthIndex: month,
      ready: financeReady,
      revenue,
      cogs,
      grossProfit,
      recurringOpex,
      replacedRecurringOpex: replaced,
      plannedOpex,
      sellingExpense,
      generalAdmin,
      otherOperating,
      sellingPayroll,
      adminPayroll,
      processingFees,
      opexExcludingDepreciation: opexExDep,
      variableOpex,
      nonManufacturingDepreciation: nonMfgDep,
      manufacturingDepreciation: mfgDep,
      totalOpex,
      ebit,
      ebitda,
      interest,
      feeExpense,
      gainOnDisposal: gain,
      ebt,
      taxExpense,
      netIncome,
      openingCash: openingCashMonth,
      cashFromOperations: cfo,
      cashFromInvesting: cfi,
      cashFromFinancing: cff,
      closingCash,
      directCashCheck: directCheck,
      customerAr: ar,
      processorReceivables: par,
      rawMaterialInventory: rawInv,
      packagingInventory: packInv,
      totalInventory: totalInv,
      prepaidExpenses: prepaid,
      currentAssets,
      grossFixedAssets: grossFa,
      accumulatedDepreciation: accum,
      netFixedAssets: grossFa + accum,
      deferredFees,
      totalAssets,
      accountsPayable: ap,
      accruedPayroll,
      accruedExpenses: accruedExp,
      accruedInterest,
      deferredRevenue: deferred,
      capexPayable,
      salesTaxPayable: salesTax,
      incomeTaxPayable: incomeTaxPay,
      currentDebt,
      currentLiabilities: currentLiab,
      longTermDebt: longTerm,
      totalDebt: closingDebt,
      totalLiabilities: totalLiab,
      contributedCapital: equity,
      retainedEarnings: retained,
      totalEquity,
      balanceDifference: difference,
      customerInvoices: invoices,
      customerCollections: collections,
      supplierInvoices,
      supplierPayments,
      payrollIncurred,
      payrollPaid,
      expensesIncurred,
      expensesPaid,
      outputTax,
      recoverablePurchaseTax: recoverable,
      netSalesTax,
      salesTaxRemittance: salesRemit,
      incomeTaxPaid: incomePaid,
      capexPayments,
      disposalProceeds: proceeds,
      drawdowns,
      principalRepayments: principal,
      interestPaid,
      ownerContributions: contributions,
      ownerDistributions: distributions,
      changeInCustomerAr: changeAr,
      changeInInventory: changeInv,
      contributionMargin: contribution,
      contributionMarginRatio: cmRatio,
      fixedPayroll,
      fixedManufacturingOverhead: fixedOh,
      fixedOpex: Math.max(0, fixedOpex),
      fixedCostBase: fixedBase,
      breakEvenRevenue: breakEven,
      workingCapital,
      cashBurn: burn,
      runwayMonths: runway,
      minimumCash: minCash,
      fundingGap: gap,
      peakFundingGap: peakGap,
      lowestCash: lowest,
      debtService: principal + interestPaid,
      sellableQty: operational.production.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + row.sellableQty, 0),
      soldQty: operational.production.filter((row) => row.monthIndex === month).reduce((sum, row) => sum + row.soldQty, 0),
    });
    cash = closingCash;
    void remittance;
    void openingInv;
    void cash;
  }

  const years = new Map<string, MonthlyFinance[]>();
  for (const row of monthly) {
    const date = forecastStart ? monthDate(forecastStart, row.monthIndex) : "2026-01-01";
    const year = Number(date.slice(0, 4));
    const monthNo = Number(date.slice(5, 7));
    const fy = monthNo > fye ? year + 1 : year;
    const label = `FY${fy}`;
    years.set(label, [...(years.get(label) ?? []), row]);
  }
  const annual: AnnualFinance[] = [...years.entries()].map(([label, rows]) => {
    const last = rows[rows.length - 1];
    return {
      label,
      fromMonth: rows[0].monthIndex,
      toMonth: last.monthIndex,
      revenue: rows.reduce((sum, row) => sum + (row.revenue ?? 0), 0),
      cogs: rows.reduce((sum, row) => sum + (row.cogs ?? 0), 0),
      grossProfit: rows.reduce((sum, row) => sum + (row.grossProfit ?? 0), 0),
      totalOpex: rows.reduce((sum, row) => sum + row.totalOpex, 0),
      ebitda: rows.reduce((sum, row) => sum + (row.ebitda ?? 0), 0),
      ebit: rows.reduce((sum, row) => sum + (row.ebit ?? 0), 0),
      interest: rows.reduce((sum, row) => sum + row.interest, 0),
      netIncome: rows.reduce((sum, row) => sum + (row.netIncome ?? 0), 0),
      openingCash: rows[0].openingCash,
      cashFromOperations: rows.reduce((sum, row) => sum + (row.cashFromOperations ?? 0), 0),
      capexPayments: rows.reduce((sum, row) => sum + row.capexPayments, 0),
      drawdowns: rows.reduce((sum, row) => sum + row.drawdowns, 0),
      principalRepayments: rows.reduce((sum, row) => sum + row.principalRepayments, 0),
      closingCash: last.closingCash,
      cash: last.closingCash,
      currentDebt: last.currentDebt,
      longTermDebt: last.longTermDebt,
      equity: last.totalEquity,
      grossFixedAssets: last.grossFixedAssets,
      accumulatedDepreciation: last.accumulatedDepreciation,
    };
  });
  const last = monthly[monthly.length - 1];
  annual.push({
    label: "Horizon",
    fromMonth: 1,
    toMonth: horizon,
    revenue: monthly.reduce((sum, row) => sum + (row.revenue ?? 0), 0),
    cogs: monthly.reduce((sum, row) => sum + (row.cogs ?? 0), 0),
    grossProfit: monthly.reduce((sum, row) => sum + (row.grossProfit ?? 0), 0),
    totalOpex: monthly.reduce((sum, row) => sum + row.totalOpex, 0),
    ebitda: monthly.reduce((sum, row) => sum + (row.ebitda ?? 0), 0),
    ebit: monthly.reduce((sum, row) => sum + (row.ebit ?? 0), 0),
    interest: monthly.reduce((sum, row) => sum + row.interest, 0),
    netIncome: monthly.reduce((sum, row) => sum + (row.netIncome ?? 0), 0),
    openingCash: monthly[0]?.openingCash ?? null,
    cashFromOperations: monthly.reduce((sum, row) => sum + (row.cashFromOperations ?? 0), 0),
    capexPayments: monthly.reduce((sum, row) => sum + row.capexPayments, 0),
    drawdowns: monthly.reduce((sum, row) => sum + row.drawdowns, 0),
    principalRepayments: monthly.reduce((sum, row) => sum + row.principalRepayments, 0),
    closingCash: last?.closingCash ?? null,
    cash: last?.closingCash ?? null,
    currentDebt: last?.currentDebt ?? null,
    longTermDebt: last?.longTermDebt ?? null,
    equity: last?.totalEquity ?? null,
    grossFixedAssets: last?.grossFixedAssets ?? null,
    accumulatedDepreciation: last?.accumulatedDepreciation ?? null,
  });

  const ratios: RatioRow[] = monthly.map((row, index) => {
    const prior = monthly[index - 1];
    return {
      monthIndex: row.monthIndex,
      revenueGrowth: !prior?.revenue ? "N/A" : (row.revenue ?? 0) / prior.revenue - 1,
      grossMargin: row.revenue ? (row.grossProfit ?? 0) / row.revenue : "N/A",
      ebitdaMargin: row.revenue ? (row.ebitda ?? 0) / row.revenue : "N/A",
      ebitMargin: row.revenue ? (row.ebit ?? 0) / row.revenue : "N/A",
      netMargin: row.revenue ? (row.netIncome ?? 0) / row.revenue : "N/A",
      returnOnAssets: ratio(row.netIncome, row.totalAssets),
      returnOnEquity: ratio(row.netIncome, row.totalEquity),
      currentRatio: row.currentLiabilities > 0 && row.currentAssets !== null ? row.currentAssets / row.currentLiabilities : "N/A",
      quickRatio: row.currentLiabilities > 0 && row.closingCash !== null ? (row.closingCash + row.customerAr + row.processorReceivables) / row.currentLiabilities : "N/A",
      cashRatio: row.currentLiabilities > 0 && row.closingCash !== null ? row.closingCash / row.currentLiabilities : "N/A",
      workingCapital: row.workingCapital,
      debtToEquity: ratio(row.totalDebt, row.totalEquity),
      debtToAssets: ratio(row.totalDebt, row.totalAssets),
      interestCoverage: row.interest === 0 ? "N/A" : (row.ebit ?? 0) / row.interest,
      dscr: row.principalRepayments + row.interestPaid === 0 ? "N/A" : ((row.cashFromOperations ?? 0) + row.interestPaid) / (row.principalRepayments + row.interestPaid),
    };
  });

  const investmentMonthly = [];
  let cumulative = 0;
  let payback: number | "N/A" | "NOT EVALUATED" = icfRows.length === 0 ? "NOT EVALUATED" : "N/A";
  const flows: number[] = [];
  for (let month = 1; month <= horizon; month += 1) {
    const incremental = icfRows.filter((row) => monthOf(row.fields["Forecast Month"], forecastStart) === month).reduce((sum, row) => {
      const amount = num(row.fields["Incremental Cash Flow"]);
      if (amount === null) issues.push(issue("MISSING INPUT", `${text(row.fields["Cash Flow ID"])} cash flow is missing.`, "Investment Cash Flows", text(row.fields["Cash Flow ID"]) ?? "", "/finance"));
      return sum + (amount ?? 0);
    }, 0);
    cumulative += incremental;
    flows.push(incremental);
    investmentMonthly.push({ monthIndex: month, incremental, cumulative });
    if (payback === "N/A" && incremental > 0 && cumulative >= 0) payback = month;
  }
  const initialInvestment = icfRows.length ? -icfRows.reduce((sum, row) => sum + Math.min(0, num(row.fields["Incremental Cash Flow"]) ?? 0), 0) : null;
  const monthlyIrr = icfRows.length ? irrMonthly(flows) : null;
  const investment: InvestmentResult = {
    entries: icfRows.length,
    initialInvestment,
    paybackMonth: payback,
    npv: discount === null ? "NOT EVALUATED" : flows.reduce((sum, flow, index) => sum + flow / (1 + ((1 + discount) ** (1 / 12) - 1)) ** index, 0),
    irrPerYear: monthlyIrr === null ? (icfRows.length ? "N/A" : "NOT EVALUATED") : (1 + monthlyIrr) ** 12 - 1,
    monthly: investmentMonthly,
  };

  messages.push("Investment cash flows do not enter the statements.");
  messages.push("The funding gap is analysis only and adds no funding.");
  messages.push("Break-even sales quantity remains Unavailable. The workbook defines Break-even Revenue only.");

  return {
    scenario: selectedScenario,
    horizon,
    forecastStart,
    financeReady: monthly.every((row) => row.ready) && issues.filter((item) => item.code !== "WRITE-OFF EXCEEDS RECEIVABLES").length === 0,
    issues,
    messages,
    monthly,
    annual,
    ratios,
    investment,
    operational,
    horizonTotals: {
      revenue: annual[annual.length - 1]?.revenue ?? null,
      cogs: annual[annual.length - 1]?.cogs ?? null,
      grossProfit: annual[annual.length - 1]?.grossProfit ?? null,
      ebitda: annual[annual.length - 1]?.ebitda ?? null,
      netIncome: annual[annual.length - 1]?.netIncome ?? null,
      closingCash: last?.closingCash ?? null,
      lowestCash: last?.lowestCash ?? null,
      peakFundingGap: last?.peakFundingGap ?? null,
      closingDebt: last?.totalDebt ?? null,
      firstFundingGapMonth: firstGap,
    },
  };
}

export function withScenario(model: ModelState, scenario: string): ModelState {
  const next = structuredClone(model);
  const row = next.tables.Assumptions?.records.find((item) => item.fields["Assumption ID"] === "ASM-SCENARIO");
  if (row) row.fields.Value = scenario;
  return next;
}

export function compareFinancialScenarios(model: ModelState, trials: { name: string; model: ModelState }[] = []): ScenarioComparisonRow[] {
  const names = ["Base", "Upside", "Downside"];
  const rows: ScenarioComparisonRow[] = [];
  const evaluate = (label: string, source: ModelState, kind: "committed" | "trial", scenario?: string) => {
    try {
      const result = computeIntegratedFinance(source, scenario ? { scenario } : {});
      const manufacturing = result.operational.monthly.reduce((sum, row) => sum + (row.manufacturingCost ?? 0), 0);
      const contribution = result.operational.monthly.reduce((sum, row) => sum + (row.companyContributionMargin ?? 0), 0);
      const purchases = result.operational.materials.reduce((sum, row) => sum + (row.receiptQty ?? 0), 0);
      rows.push({
        scenario: label,
        kind,
        valid: result.issues.length === 0,
        issues: result.issues.map((item) => item.message),
        revenue: result.horizonTotals.revenue,
        manufacturingCost: manufacturing,
        grossProfit: result.horizonTotals.grossProfit,
        contribution,
        ebitda: result.horizonTotals.ebitda,
        netIncome: result.horizonTotals.netIncome,
        closingCash: result.horizonTotals.closingCash,
        peakFundingGap: result.horizonTotals.peakFundingGap,
        requiredGross: result.operational.totals.requiredGross,
        plannedPurchaseQty: purchases,
      });
    } catch (error) {
      rows.push({
        scenario: label,
        kind,
        valid: false,
        issues: [error instanceof Error ? error.message : "Scenario could not be evaluated."],
        revenue: null,
        manufacturingCost: null,
        grossProfit: null,
        contribution: null,
        ebitda: null,
        netIncome: null,
        closingCash: null,
        peakFundingGap: null,
        requiredGross: null,
        plannedPurchaseQty: null,
      });
    }
  };
  for (const scenario of names) evaluate(scenario, withScenario(model, scenario), "committed", scenario);
  for (const trial of trials) evaluate(trial.name, trial.model, "trial");
  return rows;
}

export function breakEvenRevenue(result: FinancialResult, monthIndex = 1): Measure {
  return result.monthly.find((row) => row.monthIndex === monthIndex)?.breakEvenRevenue ?? null;
}

export function quantityBreakEvenUnavailable() {
  return {
    quantity: null,
    status: "Unavailable" as const,
    reason: "Break-even sales quantity is Unavailable. The workbook defines Break-even Revenue only. Production costs do not scale linearly with sales quantity.",
    constraints: [
      "Fixed costs stay incurred when volume changes.",
      "Variable costs change with production, disposal and selling activity, not with a single sales-quantity ratio.",
      "Minimum session requirements remain those of the current production plan.",
      "Batch capacities are not invented.",
    ],
  };
}

export { nameOf };
