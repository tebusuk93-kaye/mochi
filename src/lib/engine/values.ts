import type { CellValue, DataRecord, ModelState } from "../types";

export function records(model: ModelState, sheet: string): DataRecord[] {
  return model.tables[sheet]?.records ?? [];
}

export function text(value: CellValue | undefined): string | null {
  if (value === null || value === undefined || value === "") return null;
  return String(value);
}

export function num(value: CellValue | undefined): number | null {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value === "string" && value.trim() !== "" && Number.isFinite(Number(value))) return Number(value);
  return null;
}

export function isoDate(value: CellValue | undefined): string | null {
  if (typeof value === "string" && /^\d{4}-\d{2}-\d{2}/.test(value)) return value.slice(0, 10);
  if (typeof value === "number" && value > 20000 && value < 80000) {
    const utc = Date.UTC(1899, 11, 30) + Math.round(value * 86400000);
    return new Date(utc).toISOString().slice(0, 10);
  }
  return null;
}

export function monthIndex(date: string, start: string): number {
  const [year, month] = date.split("-").map(Number);
  const [startYear, startMonth] = start.split("-").map(Number);
  return (year - startYear) * 12 + month - startMonth + 1;
}

export function inWindow(asOf: string, from: CellValue | undefined, to: CellValue | undefined): boolean {
  const start = isoDate(from);
  if (!start || asOf < start) return false;
  const end = isoDate(to);
  if (!end) return true;
  return asOf <= end;
}

export function findById(model: ModelState, sheet: string, header: string, id: string | null): DataRecord | undefined {
  if (!id) return undefined;
  return records(model, sheet).find((record) => text(record.fields[header]) === id);
}

export function nameOf(model: ModelState, sheet: string, idHeader: string, nameHeader: string, id: string | null): string {
  const record = findById(model, sheet, idHeader, id);
  return text(record?.fields[nameHeader]) ?? id ?? "";
}
