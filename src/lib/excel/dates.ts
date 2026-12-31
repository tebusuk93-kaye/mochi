const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);

export function excelSerialToIso(serial: number): string {
  const ms = Math.round(serial * 86400000);
  const date = new Date(EXCEL_EPOCH_UTC + ms);
  return date.toISOString().slice(0, 10);
}

export function isoToExcelSerial(iso: string): number {
  const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso);
  if (!match) {
    throw new Error(`Invalid ISO date: ${iso}`);
  }
  const utc = Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  return (utc - EXCEL_EPOCH_UTC) / 86400000;
}

export function looksLikeDateUnit(unit: string | null | undefined): boolean {
  if (!unit) return false;
  const value = unit.toLowerCase();
  return value === "date" || value === "month";
}

export function looksLikeDateHeader(header: string): boolean {
  const value = header.toLowerCase();
  if (value.includes("months") || value.includes("month no") || value.includes("index")) return false;
  return (
    value.includes("date") ||
    value.includes("month") ||
    value.endsWith(" from") ||
    value.endsWith(" to") ||
    value === "inactive from" ||
    value === "effective from" ||
    value === "effective to"
  );
}

export function isExcelDateSerial(value: unknown): value is number {
  return typeof value === "number" && value > 20000 && value < 80000;
}

export function isIsoDate(value: unknown): value is string {
  return typeof value === "string" && /^\d{4}-\d{2}-\d{2}/.test(value);
}
