export function money(value: number | null | undefined | "NOT READY") {
  if (value === "NOT READY") return "NOT READY";
  if (value === null || value === undefined) return "Unavailable";
  return value.toLocaleString("en-CA", { minimumFractionDigits: 2, maximumFractionDigits: 4 });
}

export function qty(value: number | null | undefined) {
  if (value === null || value === undefined) return "Unavailable";
  return value.toLocaleString("en-CA", { maximumFractionDigits: 4 });
}

export function margin(value: number | null | "N/A" | undefined) {
  if (value === "N/A") return "N/A";
  if (value === null || value === undefined) return "Unavailable";
  return `${(value * 100).toFixed(2)}%`;
}

export function measure(value: number | string | null | undefined) {
  if (typeof value === "number") return money(value);
  if (value === null || value === undefined) return "Unavailable";
  return String(value);
}
