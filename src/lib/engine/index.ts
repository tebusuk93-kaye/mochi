import { DATA_TABLES } from "../excel/mapping";
import type { CellValue, ImportedSnapshot, ModelState } from "../types";
import { CALCULATION_STATUS, REFERENCE_ASSERTIONS } from "./rules";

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
    appStatus: "REFERENCE ONLY";
  }[];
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

export function buildEngineView(model: ModelState, snapshot: ImportedSnapshot | null, snapshotStale: boolean): EngineView {
  const snapshotUsable = Boolean(snapshot) && !snapshotStale;
  return {
    live: CALCULATION_STATUS,
    snapshotUsable,
    snapshotLabel: snapshotUsable
      ? "Imported snapshot from the workbook cache at last import. These are not live application calculations."
      : snapshot
        ? "Inputs changed after import. Previous snapshot results are stale and are not shown as current."
        : "No imported snapshot is available.",
    inputChecks: runInputChecks(model),
    referenceAssertions: REFERENCE_ASSERTIONS.map((item) => {
      const imported = snapshot?.regression.find((row) => row.id === item.id);
      return {
        id: item.id,
        assertion: item.assertion,
        expected: item.expected,
        importedActual: imported?.actual ?? null,
        importedStatus: imported?.status ?? null,
        appStatus: "REFERENCE ONLY" as const,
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
