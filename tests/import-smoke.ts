import { readFile } from "node:fs/promises";
import { importWorkbook, exportWorkbook } from "../src/lib/excel/workbook";

async function main() {
  const t0 = Date.now();
  const bytes = await readFile("templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx");
  console.log("read", Date.now() - t0, bytes.length);
  const imported = await importWorkbook(bytes, "demo.xlsx");
  console.log("imported", Date.now() - t0, imported.sheetCount, imported.model.tables["Sales Plan"].records.length, imported.snapshot.scenarioSummary["Revenue (full horizon)"]);
  const out = await exportWorkbook(bytes, imported.model);
  console.log("exported", Date.now() - t0, out.length);
}
main().catch((e) => { console.error(e); process.exit(1); });
