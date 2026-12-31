import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { importWorkbook, exportWorkbook, inspectExport, formulaDigest, CapacityError } from "../src/lib/excel/workbook";
import { DATA_TABLES } from "../src/lib/excel/mapping";

function fail(message: string): never {
  throw new Error(message);
}

function sameValue(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) < 1e-9;
  return false;
}

async function main() {
  const demoPath = path.join(process.cwd(), "templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx");
  const prodPath = path.join(process.cwd(), "templates/Atelier_Mochi_Financial_Model_V3_Production_v1.1.xlsx");
  const demoBytes = await readFile(demoPath);
  const prodBytes = await readFile(prodPath);

  const demo = await importWorkbook(demoBytes, "demo.xlsx");
  const prod = await importWorkbook(prodBytes, "prod.xlsx");
  if (demo.sheetCount !== 132) fail(`DEMO sheet count ${demo.sheetCount}`);
  if (prod.sheetCount !== 131) fail(`Production sheet count ${prod.sheetCount}`);
  if ((demo.model.tables["Ingredients Master"]?.records.length ?? 0) !== 15) fail("DEMO materials");
  if ((prod.model.tables["Ingredients Master"]?.records.length ?? 0) !== 0) fail("Production should have no materials");
  if (demo.snapshot.scenarioSummary["Revenue (full horizon)"] !== 374) fail("snapshot revenue");
  if (demo.snapshot.regression.length !== 17) fail("17 assertions");

  const zeros = demo.model.tables.Assumptions?.records.filter((row) => row.fields.Value === 0) ?? [];
  if (zeros.length < 1) fail("explicit zeros were not preserved on Assumptions");
  const asOf = demo.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-ASOF");
  if (asOf?.fields.Value !== "2026-01-01") fail(`ASM-ASOF date not preserved as ISO: ${String(asOf?.fields.Value)}`);
  const salesMonth = demo.model.tables["Sales Plan"]?.records[0]?.fields["Forecast Month"];
  if (salesMonth !== "2026-01-01") fail(`sales month not preserved as ISO: ${String(salesMonth)}`);
  const lag = demo.model.tables.Assumptions?.records.find((row) => row.fields["Assumption ID"] === "ASM-PAYROLL-LAG");
  if (lag?.fields.Value !== 0) fail("payroll lag zero was altered");

  const exportedSame = await exportWorkbook(demoBytes, demo.model);
  const reimported = await importWorkbook(exportedSame, "roundtrip.xlsx");
  for (const table of DATA_TABLES) {
    const before = demo.model.tables[table.sheet].records;
    const after = reimported.model.tables[table.sheet].records;
    if (before.length !== after.length) fail(`${table.sheet} count ${before.length} vs ${after.length}`);
    for (let i = 0; i < before.length; i += 1) {
      for (const header of table.inputColumns) {
        if (!sameValue(before[i].fields[header], after[i].fields[header])) {
          fail(`${table.sheet} ${header} row ${i}: ${String(before[i].fields[header])} vs ${String(after[i].fields[header])}`);
        }
      }
    }
  }

  const inspectBefore = await inspectExport(demoBytes);
  const inspectAfter = await inspectExport(exportedSame);
  if (inspectBefore.sheetOrder.join("|") !== inspectAfter.sheetOrder.join("|")) fail("sheet order changed");
  if (inspectAfter.formulaCount < inspectBefore.formulaCount) fail("formulas lost");
  if (inspectAfter.tableCount !== inspectBefore.tableCount) fail("tables lost");
  if (!inspectAfter.fullCalcOnLoad) fail("fullCalcOnLoad missing");
  if (inspectAfter.definedNames !== inspectBefore.definedNames) fail("defined names changed");
  const formulasBefore = await formulaDigest(demoBytes);
  const formulasAfter = await formulaDigest(exportedSame);
  if (formulasBefore !== formulasAfter) fail("exported formula content changed");

  const edited = structuredClone(demo.model);
  const price = edited.tables["Channel Price Master"].records.find((row) => row.fields["Channel Price ID"] === "CP-STRAWBERRY-RETAIL");
  if (!price) fail("missing price");
  price.fields["Default Price"] = 5.5;
  const prodLine = edited.tables["Production Plan"].records.find((row) => row.fields["Production Plan ID"] === "PP-0001");
  if (!prodLine) fail("missing production");
  const originalQty = prodLine.fields["Planned Gross Qty"];
  prodLine.fields["Planned Gross Qty"] = typeof originalQty === "number" ? originalQty + 1 : 1;
  edited.tables["Ingredients Master"].records.push({
    excelRow: 24,
    fields: {
      "Material ID": "MAT-PHASE1TEST",
      "Material Name": "Phase 1 test material",
      Category: "Mochi",
      "Material Type": "Ingredient",
      "Purchase Unit": "portion",
      "Base Unit": "piece",
      "Base Units per Package": 1,
      "Usable Yield": 1,
      "Default Supplier ID": "SUP-RICEMILL",
      "Tax Treatment ID": "TAX-EXEMPT",
      Status: "Active",
      "Inactive From": null,
      "Data Status": "DEMO",
      Notes: "round-trip add",
    },
  });
  const editedBytes = await exportWorkbook(demoBytes, edited);
  const editedImport = await importWorkbook(editedBytes, "edited.xlsx");
  const editedPrice = editedImport.model.tables["Channel Price Master"].records.find((row) => row.fields["Channel Price ID"] === "CP-STRAWBERRY-RETAIL");
  if (editedPrice?.fields["Default Price"] !== 5.5) fail("edited price not recovered");
  const editedProd = editedImport.model.tables["Production Plan"].records.find((row) => row.fields["Production Plan ID"] === "PP-0001");
  if (editedProd?.fields["Planned Gross Qty"] !== (typeof originalQty === "number" ? originalQty + 1 : 1)) fail("edited qty not recovered");
  const added = editedImport.model.tables["Ingredients Master"].records.find((row) => row.fields["Material ID"] === "MAT-PHASE1TEST");
  if (!added) fail("new material not recovered");
  const inspectEdited = await inspectExport(editedBytes);
  if (inspectEdited.formulaCount < inspectBefore.formulaCount) fail("edited export lost formulas");

  const overflow = structuredClone(prod.model);
  overflow.tables["Ingredients Master"].records = Array.from({ length: 41 }, (_, i) => ({
    excelRow: 9 + i,
    fields: { "Material ID": `MAT-X${i}`, "Material Name": `X${i}` },
  }));
  let capacityCaught = false;
  try {
    await exportWorkbook(prodBytes, overflow);
  } catch (error) {
    capacityCaught = error instanceof CapacityError;
  }
  if (!capacityCaught) fail("capacity overflow was not rejected");

  await writeFile("/tmp/mochi-demo-roundtrip.xlsx", exportedSame);
  await writeFile("/tmp/mochi-demo-edited.xlsx", editedBytes);
  console.log(JSON.stringify({
    demoRecords: Object.fromEntries(DATA_TABLES.map((table) => [table.sheet, demo.model.tables[table.sheet].records.length])),
    inspectBefore,
    inspectAfter,
    inspectEdited,
    snapshotRevenue: demo.snapshot.scenarioSummary["Revenue (full horizon)"],
    regression: demo.snapshot.regression.map((row) => row.status),
  }, null, 2));
  console.log("ROUNDTRIP PASS");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
