import { DATA_TABLES } from "../excel/mapping";
import type { CellValue, ImportedSnapshot, ModelState } from "../types";
import { CALCULATION_STATUS, REFERENCE_ASSERTIONS } from "./rules";
import { computeOperationalEconomics, type OperationalResult } from "./operational";
import { computeStandardCosting, type StandardCostingResult } from "./standardCost";

export { computeStandardCosting, channelEconomics, simulatePrice } from "./standardCost";
export { computeOperationalEconomics, applyTrial, breakEvenSalesQty } from "./operational";
export type { StandardCostingResult, ChannelEconomics, CostIssue } from "./standardCost";
export type { OperationalResult, TrialPatch, BreakEvenResult } from "./operational";

export type InputCheck = {
  id: string;
  severity: "error" | "warning";
  message: string;
};

export type EngineView = {
  live: typeof CALCULATION_STATUS;
  snapshotUsable: boolean;
  snapshotLabel: string;
  inputChecks: InputCheck[];
  referenceAssertions: {
    id: string;
    assertion: string;
    expected: number;
    importedActual: CellValue;
    importedStatus: CellValue;
    appStatus: "REFERENCE ONLY" | "LIVE MATCH" | "LIVE MISMATCH" | "NOT EVALUATED";
    liveActual: number | null;
  }[];
  standardCosting: StandardCostingResult;
  operational: OperationalResult;
};

function populatedId(value: CellValue): string | null {
  if (value === null || value === "") return null;
  return String(value);
}

export function runInputChecks(model: ModelState): InputCheck[] {
  const checks: InputCheck[] = [];
  for (const table of DATA_TABLES) {
    const records = model.tables[table.sheet]?.records ?? [];
    if (records.length > table.capacity) {
      checks.push({
        id: `CAP-${table.table}`,
        severity: "error",
        message: `${table.sheet} has ${records.length} records; capacity is ${table.capacity}.`,
      });
    }
    const seen = new Map<string, number>();
    for (const record of records) {
      const id = populatedId(record.fields[table.idHeader] ?? null);
      if (!id) {
        checks.push({
          id: `ID-${table.table}-${record.excelRow}`,
          severity: "error",
          message: `${table.sheet} row ${record.excelRow} is missing ${table.idHeader}.`,
        });
        continue;
      }
      if (table.sheet === "Opening Inventory" || table.sheet === "Category Master" || table.sheet === "Assumption Overrides") {
        continue;
      }
      const key = id.toLowerCase();
      seen.set(key, (seen.get(key) ?? 0) + 1);
    }
    for (const [id, count] of seen) {
      if (count > 1) {
        checks.push({
          id: `DUP-${table.table}-${id}`,
          severity: "error",
          message: `${table.sheet} has duplicate ${table.idHeader} ${id}.`,
        });
      }
    }
  }
  return checks;
}

function liveAssertion(model: ModelState, id: string, costing: StandardCostingResult, operational: OperationalResult): number | null {
  const month1 = operational.monthly.find((row) => row.monthIndex === 1);
  if (id === "REG-01") return month1?.draftRevenue ?? null;
  if (id === "REG-02") return month1?.cogs ?? null;
  if (id === "REG-03") return month1?.grossProfit ?? null;
  if (id === "REG-10") return month1?.manufacturingCost ?? null;
  if (id === "REG-11") return month1?.soldManufacturingCost ?? null;
  if (id === "REG-12") return month1?.disposalCost ?? null;
  if (id === "REG-13") return month1?.payroll ?? null;
  if (id === "REG-14") return costing.components.find((row) => row.recipeId === "RCP-GYUHI")?.materialCostPerUnit ?? null;
  if (id === "REG-15") return costing.products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDm ?? null;
  if (id === "REG-16") return costing.products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDl ?? null;
  if (id === "REG-17") return operational.forecastCosts.find((row) => row.monthIndex === 1 && row.productId === "PRD-STRAWBERRY")?.costPerSellable ?? null;
  return null;
}

export function buildEngineView(model: ModelState, snapshot: ImportedSnapshot | null, snapshotStale: boolean): EngineView {
  const snapshotUsable = Boolean(snapshot) && !snapshotStale;
  const standardCosting = computeStandardCosting(model);
  const operational = computeOperationalEconomics(model);
  const liveIds = new Set(["REG-01", "REG-02", "REG-03", "REG-10", "REG-11", "REG-12", "REG-13", "REG-14", "REG-15", "REG-16", "REG-17"]);
  return {
    live: CALCULATION_STATUS,
    snapshotUsable,
    snapshotLabel: snapshotUsable
      ? "Imported snapshot from the workbook cache at last import. Company statements still use this snapshot. Product Economics and operational pages use live calculations."
      : snapshot
        ? "Inputs changed after import. Statement snapshots are stale and hidden. Live standard and forecast operational economics are recalculated from the current inputs."
        : "No imported snapshot is available. Live standard and forecast operational economics still calculate from the current inputs.",
    inputChecks: runInputChecks(model),
    standardCosting,
    operational,
    referenceAssertions: REFERENCE_ASSERTIONS.map((item) => {
      const imported = snapshot?.regression.find((row) => row.id === item.id);
      const liveActual = liveAssertion(model, item.id, standardCosting, operational);
      const inScope = liveIds.has(item.id);
      let appStatus: EngineView["referenceAssertions"][number]["appStatus"] = "REFERENCE ONLY";
      if (inScope) {
        if (liveActual === null) appStatus = "NOT EVALUATED";
        else appStatus = Math.abs(liveActual - item.expected) < 0.01 ? "LIVE MATCH" : "LIVE MISMATCH";
      }
      return {
        id: item.id,
        assertion: item.assertion,
        expected: item.expected,
        importedActual: imported?.actual ?? null,
        importedStatus: imported?.status ?? null,
        appStatus,
        liveActual,
      };
    }),
  };
}

export function assumptionValue(model: ModelState, assumptionId: string): CellValue {
  const row = model.tables.Assumptions?.records.find((record) => record.fields["Assumption ID"] === assumptionId);
  return row?.fields.Value ?? null;
}

export function displayName(model: ModelState, sheet: string, idHeader: string, nameHeader: string, id: CellValue): string {
  if (id === null || id === "") return "";
  const record = model.tables[sheet]?.records.find((item) => item.fields[idHeader] === id);
  const name = record?.fields[nameHeader];
  return typeof name === "string" && name ? name : String(id);
}
