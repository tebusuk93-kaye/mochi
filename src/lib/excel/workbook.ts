import { readFile } from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import {
  DATA_TABLES,
  DEMO_TEMPLATE,
  FIELD_MAPPING,
  PRODUCTION_TEMPLATE,
  SNAPSHOT_SHEETS,
  type FieldTable,
} from "./mapping";
import {
  excelSerialToIso,
  isExcelDateSerial,
  isIsoDate,
  isoToExcelSerial,
  looksLikeDateHeader,
  looksLikeDateUnit,
} from "./dates";
import {
  cellStyle,
  decodeXml,
  ensureFullCalcOnLoad,
  parseSharedStrings,
  parseSheetCells,
  renderInputCell,
  replaceRowCells,
  replaceSheetRows,
} from "./xml";
import type { CellValue, DataRecord, ImportedSnapshot, ModelState, SnapshotTable } from "../types";

type WorkbookIndex = {
  zip: JSZip;
  sheets: { name: string; path: string }[];
  shared: string[];
};

export class CapacityError extends Error {
  sheet: string;
  capacity: number;
  count: number;
  constructor(sheet: string, capacity: number, count: number) {
    super(
      `Capacity exceeded on ${sheet}: ${count} records, reserved capacity ${capacity}. Export stopped; no records were omitted.`,
    );
    this.sheet = sheet;
    this.capacity = capacity;
    this.count = count;
  }
}

function zipPath(target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  if (target.startsWith("xl/")) return target;
  return `xl/${target.replace(/^\.\.\//, "")}`;
}

async function loadIndex(bytes: Buffer | Uint8Array): Promise<WorkbookIndex> {
  const zip = await JSZip.loadAsync(bytes);
  const workbookXml = await zip.file("xl/workbook.xml")?.async("string");
  const relsXml = await zip.file("xl/_rels/workbook.xml.rels")?.async("string");
  if (!workbookXml || !relsXml) throw new Error("Workbook is missing workbook.xml");
  const rels = new Map<string, string>();
  for (const match of relsXml.matchAll(/<Relationship\b([^>]*)\/>/g)) {
    const id = /(?:^|\s)Id="([^"]+)"/.exec(match[1])?.[1];
    const target = /(?:^|\s)Target="([^"]+)"/.exec(match[1])?.[1];
    if (id && target) rels.set(id, zipPath(target));
  }
  const sheets: { name: string; path: string }[] = [];
  for (const match of workbookXml.matchAll(/<sheet\b([^>]*)\/>/g)) {
    const rawName = /(?:^|\s)name="([^"]+)"/.exec(match[1])?.[1];
    const name = rawName ? decodeXml(rawName) : undefined;
    const rid = /(?:^|\s)r:id="([^"]+)"/.exec(match[1])?.[1];
    if (!name || !rid) continue;
    const sheetPath = rels.get(rid);
    if (!sheetPath) throw new Error(`Missing relationship for sheet ${name}`);
    sheets.push({ name, path: sheetPath });
  }
  const sharedXml = await zip.file("xl/sharedStrings.xml")?.async("string");
  return { zip, sheets, shared: parseSharedStrings(sharedXml) };
}

function isDateColumn(table: FieldTable, header: string): boolean {
  const column = table.columns.find((item) => item.header === header);
  return looksLikeDateUnit(column?.unit ?? null) || looksLikeDateHeader(header);
}

function assumptionIsDate(dataType: CellValue): boolean {
  return String(dataType ?? "").toLowerCase() === "date";
}

function normalizeImportedValue(
  table: FieldTable,
  header: string,
  value: CellValue,
  fields: Record<string, CellValue>,
): CellValue {
  const dateField =
    isDateColumn(table, header) ||
    (table.sheet === "Assumptions" && header === "Value" && assumptionIsDate(fields["Data Type"]));
  if (dateField && isExcelDateSerial(value)) return excelSerialToIso(value);
  return value;
}

function exportValue(
  table: FieldTable,
  header: string,
  value: CellValue,
  fields: Record<string, CellValue>,
): CellValue {
  const dateField =
    isDateColumn(table, header) ||
    (table.sheet === "Assumptions" && header === "Value" && assumptionIsDate(fields["Data Type"]));
  if (dateField && isIsoDate(value)) return isoToExcelSerial(value);
  return value;
}

function recordIsPopulated(fields: Record<string, CellValue>, inputColumns: string[]): boolean {
  return inputColumns.some((header) => {
    const value = fields[header];
    return value !== null && value !== "";
  });
}

async function readTable(index: WorkbookIndex, table: FieldTable): Promise<DataRecord[]> {
  const sheet = index.sheets.find((item) => item.name === table.sheet);
  if (!sheet) throw new Error(`Workbook is missing DATA sheet ${table.sheet}`);
  const xml = await index.zip.file(sheet.path)?.async("string");
  if (!xml) throw new Error(`Workbook is missing XML for ${table.sheet}`);
  const cells = parseSheetCells(xml, index.shared);
  const records: DataRecord[] = [];
  for (let row = table.firstDataRow; row <= table.lastDataRow; row += 1) {
    const fields: Record<string, CellValue> = {};
    for (const column of table.columns) {
      if (column.kind !== "input") continue;
      const cell = cells.get(`${column.col}${row}`);
      if (cell?.formula) {
        throw new Error(`Expected input cell ${table.sheet}!${column.col}${row} but found a formula`);
      }
      fields[column.header] = cell?.value ?? null;
    }
    for (const column of table.columns) {
      if (column.kind !== "input") continue;
      fields[column.header] = normalizeImportedValue(table, column.header, fields[column.header] ?? null, fields);
    }
    if (recordIsPopulated(fields, table.inputColumns)) {
      records.push({ excelRow: row, fields });
    }
  }
  return records;
}

async function readOutputTable(index: WorkbookIndex, sheetName: string): Promise<SnapshotTable | null> {
  const sheet = index.sheets.find((item) => item.name === sheetName);
  if (!sheet) return null;
  const xml = await index.zip.file(sheet.path)?.async("string");
  if (!xml) return null;
  const cells = parseSheetCells(xml, index.shared);
  const headerCells = [...cells.values()]
    .filter((cell) => /[A-Z]+8$/.test(cell.ref) && cell.ref !== "A8")
    .sort((a, b) => a.ref.localeCompare(b.ref, undefined, { numeric: true }));
  const headers = headerCells.map((cell) => String(cell.value ?? "")).filter(Boolean);
  const rows: Record<string, CellValue>[] = [];
  for (let row = 9; row < 9 + 80; row += 1) {
    const record: Record<string, CellValue> = {};
    let populated = false;
    headerCells.forEach((headerCell, idx) => {
      const col = headerCell.ref.replace(/\d+$/, "");
      const cell = cells.get(`${col}${row}`);
      const value = cell?.value ?? null;
      record[headers[idx] ?? col] = value;
      if (value !== null && value !== "") populated = true;
    });
    if (!populated) {
      if (row > 12 && rows.length > 0) break;
      continue;
    }
    rows.push(record);
  }
  return { sheet: sheetName, headers, rows };
}

function kvFromSnapshot(table: SnapshotTable | null): Record<string, CellValue> {
  const out: Record<string, CellValue> = {};
  if (!table) return out;
  const key = table.headers[0];
  const value = table.headers[1];
  for (const row of table.rows) {
    const name = row[key];
    if (typeof name === "string" && name) out[name] = row[value] ?? null;
  }
  return out;
}

export async function importWorkbook(bytes: Buffer | Uint8Array, filename: string): Promise<{
  model: ModelState;
  snapshot: ImportedSnapshot;
  sheetCount: number;
}> {
  const index = await loadIndex(bytes);
  const sheetNames = index.sheets.map((sheet) => sheet.name);
  if (!sheetNames.includes("Assumptions") || !sheetNames.includes("Sales Plan")) {
    throw new Error("This file is not a compatible V3 v1.1 workbook");
  }
  const tables: ModelState["tables"] = {};
  for (const table of DATA_TABLES) {
    if (!sheetNames.includes(table.sheet)) {
      throw new Error(`Compatible workbook is missing DATA sheet ${table.sheet}`);
    }
    tables[table.sheet] = {
      sheet: table.sheet,
      table: table.table,
      records: await readTable(index, table),
    };
  }
  const dateAssumptions = new Set(
    (tables.Assumptions?.records ?? [])
      .filter((record) => assumptionIsDate(record.fields["Data Type"]))
      .map((record) => String(record.fields["Assumption ID"] ?? "")),
  );
  for (const record of tables["Assumption Overrides"]?.records ?? []) {
    const assumptionId = String(record.fields["Assumption ID"] ?? "");
    if (dateAssumptions.has(assumptionId) && isExcelDateSerial(record.fields["Override Value"])) {
      record.fields["Override Value"] = excelSerialToIso(record.fields["Override Value"] as number);
    }
  }
  const snapshotTables: ImportedSnapshot["tables"] = {};
  for (const sheet of SNAPSHOT_SHEETS) {
    const snap = await readOutputTable(index, sheet);
    if (snap) snapshotTables[sheet] = snap;
  }
  const regressionRows = snapshotTables["DEMO Regression"]?.rows ?? [];
  const snapshot: ImportedSnapshot = {
    importedAt: new Date().toISOString(),
    source: "workbook-cache",
    selectedScenario: kvFromSnapshot(snapshotTables["Scenario Summary"] ?? null)["Selected Scenario"] ?? null,
    readiness: kvFromSnapshot(snapshotTables["Model Readiness"] ?? null),
    scenarioSummary: kvFromSnapshot(snapshotTables["Scenario Summary"] ?? null),
    tables: snapshotTables,
    regression: regressionRows.map((row) => ({
      id: String(row["Assertion ID"] ?? ""),
      assertion: String(row["Assertion"] ?? ""),
      expected: row["Expected"] ?? null,
      actual: row["Actual"] ?? null,
      status: row["Status"] ?? null,
    })),
  };
  const hasDemoRegression = sheetNames.includes("DEMO Regression");
  const model: ModelState = {
    modelVersion: "V3 v1.1",
    mappingRegisterVersion: FIELD_MAPPING.registerVersion,
    sourceKind: hasDemoRegression ? "imported-demo" : "imported-production",
    sourceFilename: filename,
    sheetOrder: sheetNames,
    tables,
  };
  return { model, snapshot, sheetCount: sheetNames.length };
}

export async function loadTemplate(kind: "demo" | "production"): Promise<Uint8Array> {
  const file = kind === "demo" ? DEMO_TEMPLATE : PRODUCTION_TEMPLATE;
  return readFile(path.join(process.cwd(), file));
}

export async function exportWorkbook(baseline: Buffer | Uint8Array, model: ModelState): Promise<Buffer> {
  const index = await loadIndex(baseline);
  const dateAssumptions = new Set(
    (model.tables.Assumptions?.records ?? [])
      .filter((record) => assumptionIsDate(record.fields["Data Type"]))
      .map((record) => String(record.fields["Assumption ID"] ?? "")),
  );
  const sheetXml = new Map<string, string>();
  for (const table of DATA_TABLES) {
    const records = model.tables[table.sheet]?.records ?? [];
    if (records.length > table.capacity) {
      throw new CapacityError(table.sheet, table.capacity, records.length);
    }
    const sheet = index.sheets.find((item) => item.name === table.sheet);
    if (!sheet) throw new Error(`Export baseline is missing ${table.sheet}`);
    let xml = sheetXml.get(sheet.path) ?? (await index.zip.file(sheet.path)?.async("string"));
    if (!xml) throw new Error(`Export baseline is missing XML for ${table.sheet}`);
    const cells = parseSheetCells(xml, index.shared);
    const usedRows = new Set<number>();
    const placed: { row: number; record: DataRecord }[] = [];
    for (const record of records) {
      const preferred = record.excelRow;
      if (
        preferred >= table.firstDataRow &&
        preferred <= table.lastDataRow &&
        !usedRows.has(preferred)
      ) {
        usedRows.add(preferred);
        placed.push({ row: preferred, record });
      } else {
        placed.push({ row: -1, record });
      }
    }
    let cursor = table.firstDataRow;
    for (const item of placed) {
      if (item.row !== -1) continue;
      while (usedRows.has(cursor) && cursor <= table.lastDataRow) cursor += 1;
      if (cursor > table.lastDataRow) {
        throw new CapacityError(table.sheet, table.capacity, records.length);
      }
      usedRows.add(cursor);
      item.row = cursor;
    }
    const rewritten = new Map<number, string>();
    const rowXml = new Map<number, string>();
    for (const match of xml.matchAll(/<row\b[^>]*\br="(\d+)"[^>]*>[\s\S]*?<\/row>/g)) {
      rowXml.set(Number(match[1]), match[0]);
    }
    const byRow = new Map(placed.map((item) => [item.row, item.record]));
    for (let row = table.firstDataRow; row <= table.lastDataRow; row += 1) {
      const current = rowXml.get(row);
      if (!current) throw new Error(`Reserved row ${row} is missing on ${table.sheet}`);
      const record = byRow.get(row);
      const replacements = new Map<string, string>();
      for (const column of table.columns) {
        if (column.kind !== "input") continue;
        const ref = `${column.col}${row}`;
        const existing = cells.get(ref);
        if (existing?.formula) {
          throw new Error(`Refusing to overwrite calculated cell ${table.sheet}!${ref}`);
        }
        let next = record
          ? exportValue(table, column.header, record.fields[column.header] ?? null, record.fields)
          : null;
        if (
          record &&
          table.sheet === "Assumption Overrides" &&
          column.header === "Override Value" &&
          dateAssumptions.has(String(record.fields["Assumption ID"] ?? "")) &&
          isIsoDate(next)
        ) {
          next = isoToExcelSerial(next);
        }
        replacements.set(ref, renderInputCell(ref, next, cellStyle(existing?.raw)));
      }
      rewritten.set(row, replaceRowCells(current, replacements));
    }
    xml = replaceSheetRows(xml, rewritten);
    sheetXml.set(sheet.path, xml);
  }
  for (const [sheetPath, xml] of sheetXml) {
    index.zip.file(sheetPath, xml);
  }
  const workbookXml = await index.zip.file("xl/workbook.xml")?.async("string");
  if (!workbookXml) throw new Error("Export baseline is missing workbook.xml");
  index.zip.file("xl/workbook.xml", ensureFullCalcOnLoad(workbookXml));
  const out = await index.zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
  return out;
}

export async function inspectExport(bytes: Buffer | Uint8Array): Promise<{
  sheetOrder: string[];
  formulaCount: number;
  tableCount: number;
  fullCalcOnLoad: boolean;
  definedNames: number;
}> {
  const index = await loadIndex(bytes);
  let formulaCount = 0;
  for (const sheet of index.sheets) {
    const xml = await index.zip.file(sheet.path)?.async("string");
    if (!xml) continue;
    formulaCount += (xml.match(/<f[\s>]/g) ?? []).length;
  }
  const tableCount = Object.keys(index.zip.files).filter((name) => name.startsWith("xl/tables/table")).length;
  const workbookXml = (await index.zip.file("xl/workbook.xml")?.async("string")) ?? "";
  return {
    sheetOrder: index.sheets.map((sheet) => sheet.name),
    formulaCount,
    tableCount,
    fullCalcOnLoad: /fullCalcOnLoad="1"/.test(workbookXml),
    definedNames: (workbookXml.match(/<definedName\b/g) ?? []).length,
  };
}

export async function formulaDigest(bytes: Uint8Array | Buffer): Promise<string> {
  const index = await loadIndex(bytes);
  const parts: string[] = [];
  for (const sheet of index.sheets) {
    const xml = await index.zip.file(sheet.path)?.async("string");
    if (!xml) continue;
    const formulas = [...xml.matchAll(/<c\b[^>]*\br="([A-Z]+[0-9]+)"[^>]*>[\s\S]*?<f\b[^>]*>([\s\S]*?)<\/f>/g)]
      .map((match) => `${sheet.name}!${match[1]}=${decodeXml(match[2])}`);
    parts.push(...formulas);
  }
  return parts.join("\n");
}
