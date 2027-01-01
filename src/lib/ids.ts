import type { CellValue, ModelState } from "./types";

const PREFIX: Record<string, string> = {
  "Material ID": "MAT-",
  "Recipe ID": "RCP-",
  "Recipe Version ID": "RCP-",
  "Recipe Line ID": "RL-",
  "Physical Product ID": "PRD-",
  "Selling SKU ID": "SKU-",
  "Channel Price ID": "CP-",
  "Composition ID": "SC-",
  "Sales Plan ID": "SP-",
  "Production Plan ID": "PP-",
  "Shift Plan ID": "SH-",
  "Purchase Plan ID": "PU-",
  "Price Record ID": "PRC-",
  "Wage Record ID": "WAGE-",
  "Operating Cost ID": "COST-",
  "Packaging Composition ID": "PK-",
  "Map ID": "RAM-",
  "Loan ID": "LN-",
  "Schedule ID": "LS-",
  "Owner Financing ID": "OF-",
  "Tax Adjustment ID": "TA-",
  "Cash Flow ID": "ICF-",
  "Opening Invoice ID": "OI-",
  "Write-off ID": "WO-",
  "Override ID": "OBO-",
  "Payment Terms ID": "PT-",
  "Rate Change ID": "TRC-",
  "Customer ID": "CUST-",
  "OPEX Plan ID": "OX-",
  "Asset ID": "AST-",
};

export function suggestId(model: ModelState, sheet: string, idHeader: string): string {
  const prefix = PREFIX[idHeader] ?? "ID-";
  const records = model.tables[sheet]?.records ?? [];
  if (idHeader.endsWith("Plan ID") || idHeader === "Recipe Line ID" || idHeader === "Shift Plan ID") {
    let max = 0;
    for (const record of records) {
      const value = String(record.fields[idHeader] ?? "");
      const match = /-(\d+)$/.exec(value);
      if (match) max = Math.max(max, Number(match[1]));
    }
    return `${prefix}${String(max + 1).padStart(4, "0")}`;
  }
  return `${prefix}NEW`;
}

export function nextExcelRow(model: ModelState, sheet: string, firstDataRow: number, lastDataRow: number): number {
  const used = new Set((model.tables[sheet]?.records ?? []).map((record) => record.excelRow));
  for (let row = firstDataRow; row <= lastDataRow; row += 1) {
    if (!used.has(row)) return row;
  }
  return lastDataRow + 1;
}

export function coerceField(value: unknown): CellValue {
  if (value === "" || value === undefined) return null;
  if (typeof value === "number" || typeof value === "boolean" || value === null) return value;
  if (typeof value === "string") {
    if (value === "0") return 0;
    const asNumber = Number(value);
    if (value.trim() !== "" && Number.isFinite(asNumber) && /^-?\d+(\.\d+)?$/.test(value.trim())) {
      return asNumber;
    }
    return value;
  }
  return String(value);
}
