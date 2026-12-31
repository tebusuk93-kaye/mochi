import mappingJson from "../../data/field-mapping.json";

export type ColumnKind = "input" | "calculated";

export type FieldColumn = {
  header: string;
  col: string;
  colIndex: number;
  unit: string | null;
  group: string | null;
  kind: ColumnKind;
};

export type FieldTable = {
  sheet: string;
  table: string;
  ref: string;
  headerRow: number;
  firstDataRow: number;
  lastDataRow: number;
  capacity: number;
  idHeader: string;
  columns: FieldColumn[];
  inputColumns: string[];
  calculatedColumns: string[];
};

export type FieldMappingRegister = {
  registerVersion: string;
  modelVersion: string;
  headerRow: number;
  firstDataRow: number;
  tables: FieldTable[];
};

export const FIELD_MAPPING = mappingJson as FieldMappingRegister;

export const DATA_TABLES = FIELD_MAPPING.tables;

export const DATA_TABLE_BY_SHEET = new Map(DATA_TABLES.map((table) => [table.sheet, table]));

export const DEMO_TEMPLATE = "templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx";
export const PRODUCTION_TEMPLATE = "templates/Atelier_Mochi_Financial_Model_V3_Production_v1.1.xlsx";

export const SNAPSHOT_SHEETS = [
  "Model Readiness",
  "Scenario Summary",
  "SKU Profitability",
  "Product Profitability",
  "Model Checks",
  "DEMO Regression",
] as const;
