export type CellValue = string | number | boolean | null;

export type DataRecord = {
  excelRow: number;
  fields: Record<string, CellValue>;
};

export type TableData = {
  sheet: string;
  table: string;
  records: DataRecord[];
};

export type SnapshotTable = {
  sheet: string;
  headers: string[];
  rows: Record<string, CellValue>[];
};

export type ImportedSnapshot = {
  importedAt: string;
  source: "workbook-cache";
  selectedScenario: CellValue;
  readiness: Record<string, CellValue>;
  scenarioSummary: Record<string, CellValue>;
  tables: Record<string, SnapshotTable>;
  regression: {
    id: string;
    assertion: string;
    expected: CellValue;
    actual: CellValue;
    status: CellValue;
  }[];
};

export type ModelState = {
  modelVersion: "V3 v1.1";
  mappingRegisterVersion: string;
  sourceKind: "demo" | "production" | "imported-demo" | "imported-production";
  sourceFilename: string;
  sheetOrder: string[];
  tables: Record<string, TableData>;
};

export type WorkspaceView = {
  id: string;
  name: string;
  sourceKind: ModelState["sourceKind"];
  sourceFilename: string;
  dirty: boolean;
  snapshotStale: boolean;
  updatedAt: string;
  model: ModelState;
  snapshot: ImportedSnapshot | null;
};
