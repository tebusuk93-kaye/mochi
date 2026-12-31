import { readFile } from "node:fs/promises";
import path from "node:path";
import { importWorkbook } from "../src/lib/excel/workbook";
import { channelEconomics, computeStandardCosting } from "../src/lib/engine/standardCost";
import type { ModelState } from "../src/lib/types";

function fail(message: string): never {
  throw new Error(message);
}

function close(actual: number | null | undefined, expected: number, label: string) {
  if (actual === null || actual === undefined || Math.abs(actual - expected) > 1e-9) {
    fail(`${label}: expected ${expected}, got ${String(actual)}`);
  }
}

function record(model: ModelState, sheet: string, header: string, id: string) {
  const row = model.tables[sheet].records.find((item) => item.fields[header] === id);
  if (!row) fail(`missing ${sheet} ${id}`);
  return row;
}

async function main() {
  const demo = await importWorkbook(
    await readFile(path.join(process.cwd(), "templates/Atelier_Mochi_Financial_Model_V3_DEMO_v1.1.xlsx")),
    "demo.xlsx",
  );
  const base = computeStandardCosting(demo.model);
  const gyuhi = base.components.find((row) => row.recipeId === "RCP-GYUHI");
  close(gyuhi?.batchMaterialCost, 1.5, "gyuhi batch material");
  close(gyuhi?.materialCostPerUnit, 0.15, "REG-14");
  close(gyuhi?.batchLabourCost, 2, "gyuhi batch labour");
  close(gyuhi?.labourCostPerUnit, 0.2, "gyuhi labour per unit");
  const strawberry = base.products.find((row) => row.productId === "PRD-STRAWBERRY");
  close(strawberry?.standardDm, 1, "REG-15");
  close(strawberry?.standardDl, 1.2, "REG-16");
  close(strawberry?.standardVoh, 0.2, "strawberry VOH");
  close(strawberry?.standardFoh, 0.5, "strawberry FOH");
  close(strawberry?.standardCostPerSellable, 3.322222222222222, "strawberry sellable");
  const sku = base.skus.find((row) => row.skuId === "SKU-STRAWBERRY-SINGLE");
  close(sku?.standardSkuCost, 3.322222222222222, "strawberry SKU cost");
  const channel = channelEconomics(demo.model, base, "SKU-STRAWBERRY-SINGLE", "CH-RETAIL");
  close(channel.netPrice, 5, "retail price");
  close(channel.grossMargin === "N/A" ? null : channel.grossMargin, 0.3355555555555555, "retail margin");
  const box = base.skus.find((row) => row.skuId === "SKU-ASSORTED-BOX4");
  if (box?.skuType !== "Bundle") fail("box should be a bundle");
  close(box?.componentCost, 11.733333333333333, "box component cost");
  close(box?.salePackagingCost, 0.5, "box sale packaging");
  close(box?.standardSkuCost, 12.233333333333333, "box SKU cost");
  close(base.skus.find((row) => row.skuId === "SKU-TEA-SINGLE")?.standardSkuCost, 1.4, "tea SKU cost");
  close(base.products.find((row) => row.productId === "PRD-STRAWBERRY-BATCH")?.standardDm, 2.35, "batch-skin DM");
  close(base.materials.find((row) => row.materialId === "MAT-SHIRATAMAKO")?.costPerUsableUnit, 1, "shiratamako usable cost");

  const priceChange = structuredClone(demo.model);
  record(priceChange, "Supplier Price Master", "Price Record ID", "PRC-STRAWBERRY-1").fields["Purchase Price"] = 1.2;
  const priced = computeStandardCosting(priceChange);
  close(priced.products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDm, 1.6, "price change DM");

  const yieldChange = structuredClone(demo.model);
  record(yieldChange, "Ingredients Master", "Material ID", "MAT-STRAWBERRY").fields["Usable Yield"] = 0.5;
  close(computeStandardCosting(yieldChange).materials.find((row) => row.materialId === "MAT-STRAWBERRY")?.costPerUsableUnit, 1.2, "yield change");

  const conversion = structuredClone(demo.model);
  record(conversion, "Unit Conversion Master", "Unit", "dozen").fields["Factor to Base Unit"] = 12;
  record(conversion, "Recipe Composition", "Recipe Line ID", "RL-0004").fields["Consumption Unit"] = "dozen";
  record(conversion, "Recipe Composition", "Recipe Line ID", "RL-0004").fields["Consumption Qty per Batch"] = 1;
  close(computeStandardCosting(conversion).products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDm, 3.75, "dozen conversion");

  const qtyChange = structuredClone(demo.model);
  record(qtyChange, "Recipe Composition", "Recipe Line ID", "RL-0004").fields["Consumption Qty per Batch"] = 2;
  close(computeStandardCosting(qtyChange).products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDm, 1.25, "recipe qty");

  const wageChange = structuredClone(demo.model);
  record(wageChange, "Wage History", "Wage Record ID", "WAGE-BAKER-1").fields["Hourly Wage"] = 40;
  close(computeStandardCosting(wageChange).products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDl, 2.4, "wage change");

  const packaging = structuredClone(demo.model);
  record(packaging, "Packaging Composition", "Packaging Composition ID", "PK-0001").fields["Qty per Driver Unit"] = 2;
  close(computeStandardCosting(packaging).products.find((row) => row.productId === "PRD-STRAWBERRY")?.packagingPerSellable, 0.2, "packaging qty");

  const bundle = structuredClone(demo.model);
  record(bundle, "SKU Composition", "Composition ID", "SC-0003").fields["Qty per SKU"] = 3;
  const bundled = computeStandardCosting(bundle).skus.find((row) => row.skuId === "SKU-ASSORTED-BOX4");
  close(bundled?.standardSkuCost, 12.233333333333333 + 3.322222222222222, "bundle qty");

  const channelPrice = structuredClone(demo.model);
  record(channelPrice, "Channel Price Master", "Channel Price ID", "CP-STRAWBERRY-RETAIL").fields["Default Price"] = 6;
  const repriced = computeStandardCosting(channelPrice);
  close(channelEconomics(channelPrice, repriced, "SKU-STRAWBERRY-SINGLE", "CH-RETAIL").grossProfit, 6 - 3.322222222222222, "channel price");

  const scenario = structuredClone(demo.model);
  scenario.tables["Supplier Price Master"].records.push({
    excelRow: 40,
    fields: {
      "Price Record ID": "PRC-STRAWBERRY-UP",
      "Material ID": "MAT-STRAWBERRY",
      "Supplier ID": "SUP-RICEMILL",
      "Purchase Qty": 1,
      "Purchase Price": 0.9,
      "Scenario ID": "Upside",
      "Effective From": "2026-01-01",
      "Effective To": "2099-12-31",
      Status: "Active",
    },
  });
  close(computeStandardCosting(scenario, { scenario: "Base" }).materials.find((row) => row.materialId === "MAT-STRAWBERRY")?.purchasePrice, 0.6, "base inherits own price");
  close(computeStandardCosting(scenario, { scenario: "Upside" }).materials.find((row) => row.materialId === "MAT-STRAWBERRY")?.purchasePrice, 0.9, "scenario override");
  close(computeStandardCosting(scenario, { scenario: "Downside" }).materials.find((row) => row.materialId === "MAT-STRAWBERRY")?.purchasePrice, 0.6, "downside inherits base");

  const missing = structuredClone(demo.model);
  record(missing, "Supplier Price Master", "Price Record ID", "PRC-STRAWBERRY-1").fields["Purchase Price"] = null;
  const missingCost = computeStandardCosting(missing);
  if (missingCost.materials.find((row) => row.materialId === "MAT-STRAWBERRY")?.costPerUsableUnit !== null) fail("missing price became a cost");
  if (missingCost.products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardCostPerSellable !== null) fail("missing price produced a product cost");

  const zero = structuredClone(demo.model);
  record(zero, "Supplier Price Master", "Price Record ID", "PRC-FILLING-1").fields["Purchase Price"] = 0;
  const zeroCost = computeStandardCosting(zero);
  const filling = zeroCost.materials.find((row) => row.materialId === "MAT-FILLING");
  if (filling?.priceStatus !== "CONFIRMED ZERO") fail("zero price was not confirmed zero");
  close(filling?.costPerUsableUnit, 0, "explicit zero cost");
  close(zeroCost.products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDm, 0.75, "zero filling DM");

  const inactive = structuredClone(demo.model);
  record(inactive, "Supplier Price Master", "Price Record ID", "PRC-STRAWBERRY-1").fields.Status = "Inactive";
  if (computeStandardCosting(inactive).products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDm !== null) fail("inactive price was used");

  const historical = structuredClone(demo.model);
  record(historical, "Supplier Price Master", "Price Record ID", "PRC-STRAWBERRY-1").fields["Effective To"] = "2026-01-31";
  historical.tables["Supplier Price Master"].records.push({
    excelRow: 41,
    fields: {
      "Price Record ID": "PRC-STRAWBERRY-2",
      "Material ID": "MAT-STRAWBERRY",
      "Supplier ID": "SUP-RICEMILL",
      "Purchase Qty": 1,
      "Purchase Price": 0.8,
      "Scenario ID": "Base",
      "Effective From": "2026-02-01",
      "Effective To": null,
      Status: "Active",
    },
  });
  close(computeStandardCosting(historical, { asOf: "2026-01-15" }).materials.find((row) => row.materialId === "MAT-STRAWBERRY")?.purchasePrice, 0.6, "historical price");
  close(computeStandardCosting(historical, { asOf: "2026-02-01" }).materials.find((row) => row.materialId === "MAT-STRAWBERRY")?.purchasePrice, 0.8, "later price");

  const versioned = structuredClone(demo.model);
  record(versioned, "Recipe Version Register", "Recipe Version ID", "RCP-STRAWBERRY-v1").fields["Effective To"] = "2026-01-31";
  versioned.tables["Recipe Version Register"].records.push({
    excelRow: 20,
    fields: {
      "Recipe Version ID": "RCP-STRAWBERRY-v2",
      "Recipe ID": "RCP-STRAWBERRY",
      "Recipe Version": "v2",
      "Batch Output Qty": 1,
      "Scenario ID": "Base",
      "Effective From": "2026-02-01",
      "Effective To": null,
      Status: "Active",
    },
  });
  versioned.tables["Recipe Composition"].records.push(
    { excelRow: 30, fields: { "Recipe Line ID": "RL-0101", "Recipe Version ID": "RCP-STRAWBERRY-v2", "Input Type": "Component", "Input ID": "RCP-GYUHI", "Consumption Qty per Batch": 1, "Consumption Unit": "piece", Status: "Active" } },
    { excelRow: 31, fields: { "Recipe Line ID": "RL-0102", "Recipe Version ID": "RCP-STRAWBERRY-v2", "Input Type": "Material", "Input ID": "MAT-FILLING", "Consumption Qty per Batch": 2, "Consumption Unit": "piece", Status: "Active" } },
    { excelRow: 32, fields: { "Recipe Line ID": "RL-0103", "Recipe Version ID": "RCP-STRAWBERRY-v2", "Input Type": "Material", "Input ID": "MAT-STRAWBERRY", "Consumption Qty per Batch": 1, "Consumption Unit": "piece", Status: "Active" } },
  );
  close(computeStandardCosting(versioned, { asOf: "2026-01-15" }).products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDm, 1, "version before change");
  close(computeStandardCosting(versioned, { asOf: "2026-02-01" }).products.find((row) => row.productId === "PRD-STRAWBERRY")?.standardDm, 1.25, "version after change");

  console.log("STANDARD COST PASS");
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
