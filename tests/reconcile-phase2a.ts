import { readFile } from "node:fs/promises";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { importWorkbook } from "../src/lib/excel/workbook";
import { channelEconomics, computeStandardCosting } from "../src/lib/engine/standardCost";

function fail(message: string): never {
  throw new Error(message);
}

function close(actual: number | null | undefined, expected: unknown, label: string) {
  if (typeof expected !== "number" || actual === null || actual === undefined || Math.abs(actual - expected) > 1e-8) {
    fail(`${label}: excel ${String(expected)} vs app ${String(actual)}`);
  }
}

async function main() {
  const soffice = spawnSync("which", ["soffice"], { encoding: "utf8" });
  if (soffice.status !== 0) {
    console.log("LIBREOFFICE NOT EVALUATED");
    return;
  }
  const excelPath = process.argv[2] ?? "/tmp/lo-force-out-1/unmodified-export.xlsx";
  const modelPath = process.argv[3] ?? path.join(process.cwd(), "templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx");
  const imported = await importWorkbook(await readFile(modelPath), "model.xlsx");
  const costing = computeStandardCosting(imported.model);
  const openpyxl = spawnSync("python3", ["tests/read-excel-costing.py", excelPath], { encoding: "utf8", maxBuffer: 20_000_000 });
  if (openpyxl.status !== 0) fail(openpyxl.stderr || "excel read failed");
  const excel = JSON.parse(openpyxl.stdout);
  for (const row of excel.materials) {
    const app = costing.materials.find((item) => item.materialId === row["Material ID"]);
    close(app?.costPerUsableUnit, row["Cost per Usable Unit"], `${row["Material ID"]} usable cost`);
  }
  for (const row of excel.components) {
    const app = costing.components.find((item) => item.versionId === row["Recipe Version ID"]);
    close(app?.materialCostPerUnit, row["Material Cost per Unit"], `${row["Recipe Version ID"]} component unit cost`);
    close(app?.labourCostPerUnit, row["Labour Cost per Unit"], `${row["Recipe Version ID"]} component labour`);
  }
  for (const row of excel.recipes) {
    const product = costing.products.find((item) => item.versionId === row["Recipe Version ID"]);
    if (!product) continue;
    close(product.standardDm, row["Material Cost per Unit"], `${row["Recipe Version ID"]} DM`);
    close(product.standardDl, row["Labour Cost per Unit"], `${row["Recipe Version ID"]} DL`);
  }
  for (const row of excel.products) {
    const app = costing.products.find((item) => item.productId === row["Physical Product ID"]);
    close(app?.standardCostPerSellable, row["Standard Cost per Sellable Unit"], `${row["Physical Product ID"]} sellable`);
    close(app?.standardVoh, row["Standard VOH per Gross Unit"], `${row["Physical Product ID"]} VOH`);
    close(app?.standardFoh, row["Standard FOH per Gross Unit"], `${row["Physical Product ID"]} FOH`);
  }
  for (const row of excel.skus) {
    const app = costing.skus.find((item) => item.skuId === row["Selling SKU ID"]);
    close(app?.standardSkuCost, row["Standard SKU Cost"], `${row["Selling SKU ID"]} cost`);
    const channel = channelEconomics(imported.model, costing, row["Selling SKU ID"], row["Reference Channel ID"]);
    close(channel.netPrice, row["Reference Channel Price"], `${row["Selling SKU ID"]} reference price`);
    close(channel.grossMargin === "N/A" ? null : channel.grossMargin, row["Standard Gross Margin"], `${row["Selling SKU ID"]} margin`);
  }
  console.log(JSON.stringify({
    readiness: excel.readiness,
    inventoryFailures: excel.checks["CHK-INV"]?.failures ?? null,
    inventoryStatus: excel.checks["CHK-INV"]?.status ?? null,
    compared: true,
  }));
  console.log("RECONCILE PASS");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
