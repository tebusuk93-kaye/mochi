import type { CellValue, ModelState } from "../types";
import { findById, inWindow, isoDate, monthIndex, nameOf, num, records, text } from "./values";

export type CostIssue = {
  code: string;
  message: string;
  sheet?: string;
  recordId?: string;
  href?: string;
};

export type TraceLine = {
  kind: "material" | "component" | "labour" | "overhead" | "packaging" | "sku" | "price";
  label: string;
  amount: number | null;
  detail: string;
  sheet: string;
  recordId: string;
  href: string;
};

export type MaterialCost = {
  materialId: string;
  materialName: string;
  priceRecordId: string | null;
  purchaseQty: number | null;
  purchasePrice: number | null;
  usableYield: number | null;
  baseUnitsPerPurchaseUnit: number | null;
  usableQty: number | null;
  costPerBaseUnit: number | null;
  costPerUsableUnit: number | null;
  priceStatus: "OK" | "CONFIRMED ZERO" | "MISSING INPUT" | "INVALID";
  issues: CostIssue[];
};

export type ComponentCost = {
  recipeId: string;
  recipeName: string;
  versionId: string | null;
  batchOutput: number | null;
  batchMaterialCost: number | null;
  materialCostPerUnit: number | null;
  batchLabourCost: number | null;
  labourCostPerUnit: number | null;
  issues: CostIssue[];
};

export type ProductCost = {
  productId: string;
  productName: string;
  recipeId: string | null;
  versionId: string | null;
  yield: number | null;
  standardDm: number | null;
  standardDl: number | null;
  standardVoh: number | null;
  standardFoh: number | null;
  packagingPerGross: number | null;
  packagingPerSellable: number | null;
  salePackagingPerUnit: number | null;
  standardCostPerGross: number | null;
  standardCostPerSellable: number | null;
  status: "OK" | "MISSING INPUT";
  issues: CostIssue[];
  traces: TraceLine[];
};

export type SkuCost = {
  skuId: string;
  skuName: string;
  skuType: "Single" | "Bundle" | null;
  componentCost: number | null;
  salePackagingCost: number | null;
  standardSkuCost: number | null;
  referenceChannelId: string | null;
  referencePrice: number | null;
  status: "OK" | "MISSING INPUT";
  issues: CostIssue[];
  traces: TraceLine[];
  components: { productId: string; productName: string; qty: number | null; unitCost: number | null; extendedCost: number | null }[];
};

export type ChannelEconomics = {
  skuId: string;
  channelId: string;
  channelName: string;
  priceRecordId: string | null;
  enteredPrice: number | null;
  netPrice: number | null;
  grossProfit: number | null;
  grossMargin: number | null | "N/A";
  status: "OK" | "MISSING INPUT";
  issues: CostIssue[];
};

export type StandardCostingResult = {
  asOf: string | null;
  scenario: string | null;
  burden: number | null;
  defaultYield: number | null;
  materials: MaterialCost[];
  components: ComponentCost[];
  products: ProductCost[];
  skus: SkuCost[];
  issues: CostIssue[];
};

export type CostingOptions = {
  asOf?: string | null;
  scenario?: string | null;
};

type Selected<T> = { row: T; recordId: string } | { error: CostIssue };

function issue(code: string, message: string, sheet?: string, recordId?: string, href?: string): CostIssue {
  return { code, message, sheet, recordId, href };
}

function resolvedAssumptions(model: ModelState, scenario: string): Map<string, CellValue> {
  const values = new Map<string, CellValue>();
  for (const record of records(model, "Assumptions")) {
    const id = text(record.fields["Assumption ID"]);
    if (id) values.set(id, record.fields.Value ?? null);
  }
  for (const record of records(model, "Assumption Overrides")) {
    const id = text(record.fields["Assumption ID"]);
    if (id && text(record.fields["Scenario ID"]) === scenario) {
      values.set(id, record.fields["Override Value"] ?? null);
    }
  }
  return values;
}

function selectEffective<T extends { fields: Record<string, CellValue> }>(
  rows: T[],
  scenario: string,
  asOf: string,
  keyOf: (row: T) => string | null,
  idOf: (row: T) => string | null,
  key: string,
  sheet: string,
  href: string,
): Selected<T> | null {
  const applicable = rows.filter((row) => {
    if (text(row.fields.Status) !== "Active") return false;
    const rowScenario = text(row.fields["Scenario ID"]);
    if (rowScenario !== "Base" && rowScenario !== scenario) return false;
    if (!inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"])) return false;
    return keyOf(row) === key;
  });
  const scenarioRows = applicable.filter((row) => text(row.fields["Scenario ID"]) === scenario && scenario !== "Base");
  const baseRows = applicable.filter((row) => text(row.fields["Scenario ID"]) === "Base");
  const chosen = scenario !== "Base" && scenarioRows.length > 0 ? scenarioRows : baseRows;
  if (chosen.length === 0) return null;
  if (chosen.length > 1) {
    return {
      error: issue("OVERLAP", `${sheet} has overlapping active records for ${key} on ${asOf}.`, sheet, key, href),
    };
  }
  return { row: chosen[0], recordId: idOf(chosen[0]) ?? key };
}

function historicallyUsable(status: CellValue | undefined, inactiveFrom: CellValue | undefined, asOf: string): boolean {
  if (text(status) !== "Inactive") return true;
  const from = isoDate(inactiveFrom);
  if (!from) return true;
  return asOf < from;
}

function unitInfo(model: ModelState, unit: string | null): { dimension: string; factor: number } | null {
  if (!unit) return null;
  const record = records(model, "Unit Conversion Master").find((row) => text(row.fields.Unit) === unit);
  const dimension = text(record?.fields.Dimension);
  const factor = num(record?.fields["Factor to Base Unit"]);
  if (!record || !dimension || factor === null || factor <= 0) return null;
  return { dimension, factor };
}

function baseUnitsPerPurchaseUnit(model: ModelState, purchaseUnit: string | null, baseUnit: string | null, packageUnits: CellValue | undefined): number | null {
  const purchase = unitInfo(model, purchaseUnit);
  const base = unitInfo(model, baseUnit);
  if (!purchase || !base) return null;
  if (purchase.dimension === base.dimension) return purchase.factor / base.factor;
  const packed = num(packageUnits);
  return packed !== null && packed > 0 ? packed : null;
}

function conversionFactor(
  model: ModelState,
  inputType: string | null,
  consumptionUnit: string | null,
  inputBaseUnit: string | null,
  override: CellValue | undefined,
): number | null {
  if (inputType === "Component" && consumptionUnit === "batch") return 1;
  const overrideNumber = num(override);
  if (overrideNumber !== null) return overrideNumber > 0 ? overrideNumber : null;
  const consumption = unitInfo(model, consumptionUnit);
  const input = unitInfo(model, inputBaseUnit);
  if (!consumption || !input || consumption.dimension !== input.dimension) return null;
  return consumption.factor / input.factor;
}

function taxRate(model: ModelState, treatmentId: string | null, asOf: string, registered: boolean): number | null {
  if (!registered) return 0;
  if (!treatmentId) return 0;
  const changes = records(model, "Tax Rate Changes").filter((row) => {
    if (text(row.fields.Status) !== "Active") return false;
    if (text(row.fields["Tax Treatment ID or INCOME"]) !== treatmentId) return false;
    return inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"] ?? null);
  });
  if (changes.length > 1) return null;
  if (changes.length === 1) return num(changes[0].fields["Tax Rate"]);
  const treatment = findById(model, "Tax Treatment Master", "Tax Treatment ID", treatmentId);
  if (!treatment) return null;
  return num(treatment.fields["Tax Rate"]);
}

function recoverableShare(model: ModelState, treatmentId: string | null, asOf: string, registered: boolean): number {
  if (!registered || !treatmentId) return 0;
  const changes = records(model, "Tax Rate Changes").filter((row) => {
    if (text(row.fields.Status) !== "Active") return false;
    if (text(row.fields["Tax Treatment ID or INCOME"]) !== treatmentId) return false;
    return inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"] ?? null);
  });
  if (changes.length === 1) return num(changes[0].fields["Recoverable Share"]) ?? 0;
  const treatment = findById(model, "Tax Treatment Master", "Tax Treatment ID", treatmentId);
  return num(treatment?.fields["Recoverable Share"]) ?? 0;
}

export function computeStandardCosting(model: ModelState, options: CostingOptions = {}): StandardCostingResult {
  const issues: CostIssue[] = [];
  const baseScenario = text(records(model, "Assumptions").find((row) => text(row.fields["Assumption ID"]) === "ASM-SCENARIO")?.fields.Value) ?? "Base";
  const scenario = options.scenario || baseScenario;
  const assumptions = resolvedAssumptions(model, scenario);
  const asOf = options.asOf || isoDate(assumptions.get("ASM-ASOF") ?? null);
  const forecastStart = isoDate(assumptions.get("ASM-FORECAST-START") ?? null);
  const burden = num(assumptions.get("ASM-BURDEN") ?? null);
  const defaultYield = num(assumptions.get("ASM-YIELD") ?? null);
  const registered = text(assumptions.get("ASM-TAX-REG") ?? null) === "Registered";
  const defaultBasis = text(assumptions.get("ASM-TAX-BASIS") ?? null);

  if (!asOf) issues.push(issue("MISSING", "Standard costing date is missing.", "Assumptions", "ASM-ASOF", "/assumptions"));
  if (!forecastStart) issues.push(issue("MISSING", "Forecast start date is missing.", "Assumptions", "ASM-FORECAST-START", "/assumptions"));
  if (burden === null) issues.push(issue("MISSING", "Default employer burden is missing.", "Assumptions", "ASM-BURDEN", "/assumptions"));
  if (defaultYield === null) issues.push(issue("MISSING", "Default production yield is missing.", "Assumptions", "ASM-YIELD", "/assumptions"));

  const materials: MaterialCost[] = [];
  const materialById = new Map<string, MaterialCost>();

  if (asOf) {
    for (const material of records(model, "Ingredients Master")) {
      const materialId = text(material.fields["Material ID"]);
      if (!materialId) continue;
      const materialIssues: CostIssue[] = [];
      const href = `/recipes?record=${encodeURIComponent(materialId)}`;
      if (!historicallyUsable(material.fields.Status, material.fields["Inactive From"], asOf)) {
        materialIssues.push(issue("INACTIVE", `${nameOf(model, "Ingredients Master", "Material ID", "Material Name", materialId)} is inactive on ${asOf}.`, "Ingredients Master", materialId, href));
      }
      const supplierId = text(material.fields["Default Supplier ID"]);
      const purchaseUnit = text(material.fields["Purchase Unit"]);
      const baseUnit = text(material.fields["Base Unit"]);
      const yieldValue = num(material.fields["Usable Yield"]);
      const conversion = baseUnitsPerPurchaseUnit(model, purchaseUnit, baseUnit, material.fields["Base Units per Package"]);
      if (conversion === null) {
        materialIssues.push(issue("INVALID UNIT", `${materialId} has no valid purchase-to-base conversion.`, "Ingredients Master", materialId, href));
      }
      if (yieldValue === null || yieldValue <= 0 || yieldValue > 1) {
        materialIssues.push(issue("INVALID YIELD", `${materialId} usable yield is missing or outside 0 to 1.`, "Ingredients Master", materialId, href));
      }
      let priceRecordId: string | null = null;
      let purchaseQty: number | null = null;
      let purchasePrice: number | null = null;
      let priceStatus: MaterialCost["priceStatus"] = "MISSING INPUT";
      if (!supplierId) {
        materialIssues.push(issue("MISSING", `${materialId} has no default supplier.`, "Ingredients Master", materialId, href));
      } else {
        const selected = selectEffective(
          records(model, "Supplier Price Master"),
          scenario,
          asOf,
          (row) => {
            const materialKey = text(row.fields["Material ID"]);
            const supplierKey = text(row.fields["Supplier ID"]);
            return materialKey && supplierKey ? `${materialKey}|${supplierKey}` : null;
          },
          (row) => text(row.fields["Price Record ID"]),
          `${materialId}|${supplierId}`,
          "Supplier Price Master",
          `/suppliers?record=${encodeURIComponent(materialId)}`,
        );
        if (!selected) {
          materialIssues.push(issue("MISSING INPUT", `No applicable supplier price for ${materialId} from ${supplierId} on ${asOf}.`, "Supplier Price Master", materialId, "/suppliers"));
        } else if ("error" in selected) {
          materialIssues.push(selected.error);
          priceStatus = "INVALID";
        } else {
          priceRecordId = selected.recordId;
          purchaseQty = num(selected.row.fields["Purchase Qty"]);
          purchasePrice = num(selected.row.fields["Purchase Price"]);
          if (purchaseQty === null || purchaseQty <= 0) {
            materialIssues.push(issue("MISSING", `${priceRecordId} purchase quantity is missing or not positive.`, "Supplier Price Master", priceRecordId, "/suppliers"));
          }
          if (purchasePrice === null) {
            materialIssues.push(issue("MISSING INPUT", `${priceRecordId} purchase price is missing.`, "Supplier Price Master", priceRecordId, "/suppliers"));
            priceStatus = "MISSING INPUT";
          } else if (purchasePrice === 0) {
            priceStatus = "CONFIRMED ZERO";
          } else {
            priceStatus = "OK";
          }
        }
      }
      const usableQty =
        purchaseQty !== null && conversion !== null && yieldValue !== null && purchasePrice !== null
          ? purchaseQty * conversion * yieldValue
          : null;
      const costPerBaseUnit =
        purchasePrice !== null && purchaseQty !== null && purchaseQty > 0 && conversion !== null && conversion > 0
          ? purchasePrice / (purchaseQty * conversion)
          : null;
      const costPerUsableUnit = purchasePrice !== null && usableQty !== null && usableQty > 0 ? purchasePrice / usableQty : null;
      if (materialIssues.length && priceStatus === "OK") priceStatus = "INVALID";
      const result: MaterialCost = {
        materialId,
        materialName: text(material.fields["Material Name"]) ?? materialId,
        priceRecordId,
        purchaseQty,
        purchasePrice,
        usableYield: yieldValue,
        baseUnitsPerPurchaseUnit: conversion,
        usableQty,
        costPerBaseUnit: materialIssues.length ? null : costPerBaseUnit,
        costPerUsableUnit: materialIssues.length ? null : costPerUsableUnit,
        priceStatus: materialIssues.some((item) => item.code === "MISSING INPUT" || item.code === "MISSING") ? "MISSING INPUT" : priceStatus,
        issues: materialIssues,
      };
      materials.push(result);
      materialById.set(materialId, result);
    }
  }

  function labourCost(recipeId: string, versionId: string | null): { cost: number | null; issues: CostIssue[]; traces: TraceLine[] } {
    const labourIssues: CostIssue[] = [];
    const traces: TraceLine[] = [];
    if (!asOf || burden === null) {
      return { cost: null, issues: [issue("MISSING", "Labour cannot be costed without a costing date and burden.")], traces };
    }
    const versionMaps = records(model, "Recipe Labour Mapping").filter((row) => {
      if (text(row.fields.Status) !== "Active") return false;
      return text(row.fields["Recipe Version ID"]) === versionId;
    });
    const maps = (versionId && versionMaps.length > 0
      ? versionMaps
      : records(model, "Recipe Labour Mapping").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Recipe ID"]) === recipeId && !text(row.fields["Recipe Version ID"]))
    );
    let total = 0;
    for (const map of maps) {
      const mapId = text(map.fields["Map ID"]) ?? "";
      const activityId = text(map.fields["Standard Activity ID"]);
      const driverQty = num(map.fields["Driver Qty per Batch"]);
      const activity = findById(model, "Standard Labour Activities", "Standard Activity ID", activityId);
      if (!activity || text(activity.fields.Status) !== "Active") {
        labourIssues.push(issue("INACTIVE ACTIVITY", `${mapId} has no active standard activity.`, "Recipe Labour Mapping", mapId, "/labour"));
        continue;
      }
      const hoursPer = num(activity.fields["Hours per Driver Unit"]);
      const roleId = text(activity.fields["Labour Role ID"]);
      if (driverQty === null || hoursPer === null || !roleId) {
        labourIssues.push(issue("MISSING", `${mapId} is missing driver quantity, hours or labour role.`, "Recipe Labour Mapping", mapId, "/labour"));
        continue;
      }
      const wage = selectEffective(
        records(model, "Wage History"),
        scenario,
        asOf,
        (row) => text(row.fields["Labour Role ID"]),
        (row) => text(row.fields["Wage Record ID"]),
        roleId,
        "Wage History",
        "/labour",
      );
      if (!wage) {
        labourIssues.push(issue("NO APPLICABLE WAGE", `No applicable wage for ${roleId} on ${asOf}.`, "Wage History", roleId, "/labour"));
        continue;
      }
      if ("error" in wage) {
        labourIssues.push(wage.error);
        continue;
      }
      const hourly = num(wage.row.fields["Hourly Wage"]);
      const override = num(wage.row.fields["Employer Burden Override"]);
      const effectiveBurden = override ?? burden;
      if (hourly === null) {
        labourIssues.push(issue("MISSING INPUT", `${wage.recordId} hourly wage is missing.`, "Wage History", wage.recordId, "/labour"));
        continue;
      }
      if (effectiveBurden < 0) {
        labourIssues.push(issue("MISSING BURDEN", `${wage.recordId} employer burden is invalid.`, "Wage History", wage.recordId, "/labour"));
        continue;
      }
      const hours = driverQty * hoursPer;
      const amount = hours * hourly * (1 + effectiveBurden);
      total += amount;
      traces.push({
        kind: "labour",
        label: text(activity.fields["Activity Name"]) ?? activityId ?? mapId,
        amount,
        detail: `${hours} h × ${hourly} × (1 + ${effectiveBurden}) from ${wage.recordId}`,
        sheet: "Recipe Labour Mapping",
        recordId: mapId,
        href: `/labour?record=${encodeURIComponent(mapId)}`,
      });
    }
    return { cost: labourIssues.length ? null : total, issues: labourIssues, traces };
  }

  function versionFor(recipeId: string): { versionId: string; batchOutput: number; outputUnit: string | null } | { error: CostIssue } {
    if (!asOf) return { error: issue("MISSING", "Costing date is missing.") };
    const selected = selectEffective(
      records(model, "Recipe Version Register"),
      scenario,
      asOf,
      (row) => text(row.fields["Recipe ID"]),
      (row) => text(row.fields["Recipe Version ID"]),
      recipeId,
      "Recipe Version Register",
      "/recipes",
    );
    if (!selected) return { error: issue("NO APPLICABLE RECIPE", `No applicable recipe version for ${recipeId} on ${asOf}.`, "Recipe Version Register", recipeId, "/recipes") };
    if ("error" in selected) return selected;
    const batchOutput = num(selected.row.fields["Batch Output Qty"]);
    if (batchOutput === null || batchOutput <= 0) {
      return { error: issue("MISSING", `${selected.recordId} batch output is missing or not positive.`, "Recipe Version Register", selected.recordId, "/recipes") };
    }
    const recipe = findById(model, "Recipe Master", "Recipe ID", recipeId);
    return { versionId: selected.recordId, batchOutput, outputUnit: text(recipe?.fields["Output Unit"]) };
  }

  const components: ComponentCost[] = [];
  const componentByRecipe = new Map<string, ComponentCost>();

  for (const recipe of records(model, "Recipe Master")) {
    const recipeId = text(recipe.fields["Recipe ID"]);
    if (!recipeId || text(recipe.fields["Recipe Type"]) !== "Component") continue;
    const recipeIssues: CostIssue[] = [];
    if (!historicallyUsable(recipe.fields.Status, recipe.fields["Inactive From"], asOf ?? "")) {
      recipeIssues.push(issue("INACTIVE", `${recipeId} is inactive on the costing date.`, "Recipe Master", recipeId, "/recipes"));
    }
    const version = versionFor(recipeId);
    let batchMaterial: number | null = 0;
    let batchLabour: number | null = null;
    let batchOutput: number | null = null;
    let versionId: string | null = null;
    if ("error" in version) {
      recipeIssues.push(version.error);
      batchMaterial = null;
    } else {
      versionId = version.versionId;
      batchOutput = version.batchOutput;
      const lines = records(model, "Recipe Composition").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Recipe Version ID"]) === version.versionId);
      if (lines.length === 0) recipeIssues.push(issue("NO RECIPE LINES", `${version.versionId} has no active recipe lines.`, "Recipe Composition", version.versionId, "/recipes"));
      for (const line of lines) {
        const lineId = text(line.fields["Recipe Line ID"]) ?? "";
        if (text(line.fields["Input Type"]) !== "Material") {
          recipeIssues.push(issue("INVALID LINE", `${lineId} nests a component inside a component recipe.`, "Recipe Composition", lineId, "/recipes"));
          continue;
        }
        const inputId = text(line.fields["Input ID"]);
        const qty = num(line.fields["Consumption Qty per Batch"]);
        const material = inputId ? materialById.get(inputId) : undefined;
        const factor = conversionFactor(model, "Material", text(line.fields["Consumption Unit"]), text(findById(model, "Ingredients Master", "Material ID", inputId)?.fields["Base Unit"]), line.fields["Conversion Override"]);
        if (qty === null || factor === null || !material || material.costPerUsableUnit === null) {
          recipeIssues.push(issue("MISSING INPUT", `${lineId} cannot be costed from its material, quantity or unit.`, "Recipe Composition", lineId, `/recipes?record=${encodeURIComponent(lineId)}`));
          if (material?.issues.length) recipeIssues.push(...material.issues);
          batchMaterial = null;
          continue;
        }
        if (batchMaterial !== null) batchMaterial += qty * factor * material.costPerUsableUnit;
      }
      const labour = labourCost(recipeId, version.versionId);
      recipeIssues.push(...labour.issues);
      batchLabour = labour.cost;
    }
    const materialPerUnit = batchMaterial !== null && batchOutput ? batchMaterial / batchOutput : null;
    const labourPerUnit = batchLabour !== null && batchOutput ? batchLabour / batchOutput : null;
    const result: ComponentCost = {
      recipeId,
      recipeName: text(recipe.fields["Recipe Name"]) ?? recipeId,
      versionId,
      batchOutput,
      batchMaterialCost: recipeIssues.length ? null : batchMaterial,
      materialCostPerUnit: recipeIssues.length ? null : materialPerUnit,
      batchLabourCost: recipeIssues.length ? null : batchLabour,
      labourCostPerUnit: recipeIssues.length ? null : labourPerUnit,
      issues: recipeIssues,
    };
    components.push(result);
    componentByRecipe.set(recipeId, result);
  }

  const overhead = standardOverhead(model, scenario, asOf, forecastStart, registered, issues);

  const products: ProductCost[] = [];
  for (const product of records(model, "Physical Product Master")) {
    const productId = text(product.fields["Physical Product ID"]);
    if (!productId) continue;
    const productIssues: CostIssue[] = [];
    const traces: TraceLine[] = [];
    const recipeId = text(product.fields["Recipe ID"]);
    const href = `/products?record=${encodeURIComponent(productId)}`;
    if (asOf && !historicallyUsable(product.fields.Status, product.fields["Inactive From"], asOf)) {
      productIssues.push(issue("INACTIVE", `${productId} is inactive on ${asOf}.`, "Physical Product Master", productId, href));
    }
    const yieldOverride = num(product.fields["Production Yield Override"]);
    const yieldValue = product.fields["Production Yield Override"] === null || product.fields["Production Yield Override"] === "" ? defaultYield : yieldOverride;
    if (yieldValue === null || yieldValue <= 0 || yieldValue > 1) {
      productIssues.push(issue("INVALID YIELD", `${productId} standard production yield is missing or outside 0 to 1.`, "Physical Product Master", productId, href));
    }
    let versionId: string | null = null;
    let standardDm: number | null = null;
    let standardDl: number | null = null;
    if (!recipeId) {
      productIssues.push(issue("MISSING", `${productId} has no recipe.`, "Physical Product Master", productId, href));
    } else {
      const version = versionFor(recipeId);
      if ("error" in version) productIssues.push(version.error);
      else {
        versionId = version.versionId;
        const recipe = findById(model, "Recipe Master", "Recipe ID", recipeId);
        if (text(recipe?.fields["Output Unit"]) !== text(product.fields["Physical Unit"])) {
          productIssues.push(issue("UNIT MISMATCH", `${productId} physical unit does not match recipe output unit.`, "Physical Product Master", productId, href));
        }
        const lines = records(model, "Recipe Composition").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Recipe Version ID"]) === version.versionId);
        if (lines.length === 0) productIssues.push(issue("NO RECIPE LINES", `${version.versionId} has no active recipe lines.`, "Recipe Composition", version.versionId, "/recipes"));
        let batchMaterial = 0;
        let componentLabour = 0;
        let materialOk = true;
        for (const line of lines) {
          const lineId = text(line.fields["Recipe Line ID"]) ?? "";
          const inputType = text(line.fields["Input Type"]);
          const inputId = text(line.fields["Input ID"]);
          const qty = num(line.fields["Consumption Qty per Batch"]);
          const lineHref = `/recipes?record=${encodeURIComponent(lineId)}`;
          if (qty === null) {
            productIssues.push(issue("MISSING", `${lineId} consumption quantity is missing.`, "Recipe Composition", lineId, lineHref));
            materialOk = false;
            continue;
          }
          if (inputType === "Material") {
            const material = inputId ? materialById.get(inputId) : undefined;
            const factor = conversionFactor(model, "Material", text(line.fields["Consumption Unit"]), text(findById(model, "Ingredients Master", "Material ID", inputId)?.fields["Base Unit"]), line.fields["Conversion Override"]);
            if (!material || material.costPerUsableUnit === null || factor === null) {
              productIssues.push(issue("MISSING INPUT", `${lineId} material cost is unavailable.`, "Recipe Composition", lineId, lineHref));
              if (material?.issues.length) productIssues.push(...material.issues);
              materialOk = false;
              continue;
            }
            const amount = qty * factor * material.costPerUsableUnit;
            batchMaterial += amount;
            traces.push({
              kind: "material",
              label: material.materialName,
              amount: amount / version.batchOutput,
              detail: `${qty} × conversion ${factor} × usable cost ${material.costPerUsableUnit}; price ${material.priceRecordId ?? "missing"}`,
              sheet: "Supplier Price Master",
              recordId: material.priceRecordId ?? material.materialId,
              href: "/suppliers",
            });
          } else if (inputType === "Component") {
            const componentRecipe = findById(model, "Recipe Master", "Recipe ID", inputId);
            const component = inputId ? componentByRecipe.get(inputId) : undefined;
            const batchBasis = text(line.fields["Consumption Unit"]) === "batch";
            const factor = conversionFactor(model, "Component", text(line.fields["Consumption Unit"]), text(componentRecipe?.fields["Output Unit"]), line.fields["Conversion Override"]);
            if (text(componentRecipe?.fields["Recipe Type"]) !== "Component" || !component || component.materialCostPerUnit === null || component.labourCostPerUnit === null || factor === null) {
              productIssues.push(issue("MISSING INPUT", `${lineId} component cost is unavailable.`, "Recipe Composition", lineId, lineHref));
              materialOk = false;
              continue;
            }
            const unitMaterial = batchBasis ? component.batchMaterialCost : component.materialCostPerUnit;
            const unitLabour = batchBasis ? component.batchLabourCost : component.labourCostPerUnit;
            if (unitMaterial === null || unitLabour === null) {
              productIssues.push(issue("MISSING INPUT", `${lineId} component cost is unavailable.`, "Recipe Composition", lineId, lineHref));
              materialOk = false;
              continue;
            }
            const normalized = qty * factor;
            batchMaterial += normalized * unitMaterial;
            componentLabour += normalized * unitLabour;
            traces.push({
              kind: "component",
              label: component.recipeName,
              amount: (normalized * unitMaterial) / version.batchOutput,
              detail: `${normalized} × component material ${unitMaterial}; version ${component.versionId}`,
              sheet: "Recipe Master",
              recordId: component.recipeId,
              href: `/recipes?record=${encodeURIComponent(component.recipeId)}`,
            });
          } else {
            productIssues.push(issue("INVALID LINE", `${lineId} input type is missing.`, "Recipe Composition", lineId, lineHref));
            materialOk = false;
          }
        }
        const ownLabour = labourCost(recipeId, version.versionId);
        productIssues.push(...ownLabour.issues);
        traces.push(...ownLabour.traces.map((trace) => ({ ...trace, amount: trace.amount === null ? null : trace.amount / version.batchOutput })));
        standardDm = materialOk && productIssues.every((item) => item.code !== "NO RECIPE LINES") ? batchMaterial / version.batchOutput : null;
        standardDl = ownLabour.cost !== null && materialOk ? (ownLabour.cost + componentLabour) / version.batchOutput : null;
        if (!materialOk) standardDm = null;
      }
    }

    const poolId = text(product.fields["Cost Pool ID"]);
    const weight = product.fields["Overhead Driver Weight"] === null || product.fields["Overhead Driver Weight"] === "" ? 1 : num(product.fields["Overhead Driver Weight"]);
    const pool = poolId ? overhead.pools.get(poolId) : undefined;
    let standardVoh: number | null = null;
    let standardFoh: number | null = null;
    if (!poolId || !pool || weight === null) {
      productIssues.push(issue("MISSING", `${productId} cost pool or overhead driver weight is missing.`, "Physical Product Master", productId, href));
    } else if (pool.issues.length) {
      productIssues.push(...pool.issues);
    } else {
      standardVoh = pool.voh * weight;
      standardFoh = pool.foh * weight;
      traces.push({
        kind: "overhead",
        label: pool.name,
        amount: standardVoh + standardFoh,
        detail: `VOH ${pool.voh} + FOH ${pool.foh} × weight ${weight}`,
        sheet: "Cost Pool Master",
        recordId: poolId,
        href: `/labour?record=${encodeURIComponent(poolId)}`,
      });
    }

    const packaging = packagingFor(model, "Physical Product", productId, materialById);
    productIssues.push(...packaging.issues);
    traces.push(...packaging.traces);
    const packagingLines = records(model, "Packaging Composition").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Target ID"]) === productId);
    const setup = text(product.fields["Packaging Setup"]);
    if ((setup === "Configured") !== packagingLines.length > 0) {
      productIssues.push(issue("PACKAGING SETUP MISMATCH", `${productId} packaging setup does not match its packaging lines.`, "Physical Product Master", productId, href));
    }

    const gross =
      standardDm !== null && standardDl !== null && standardVoh !== null && standardFoh !== null && packaging.perGross !== null
        ? standardDm + standardDl + standardVoh + standardFoh + packaging.perGross
        : null;
    const sellable = gross !== null && yieldValue !== null && yieldValue > 0 && packaging.perSellable !== null ? gross / yieldValue + packaging.perSellable : null;
    const ok = productIssues.length === 0 && sellable !== null;
    products.push({
      productId,
      productName: text(product.fields["Product Name"]) ?? productId,
      recipeId,
      versionId,
      yield: yieldValue,
      standardDm: ok ? standardDm : null,
      standardDl: ok ? standardDl : null,
      standardVoh: ok ? standardVoh : null,
      standardFoh: ok ? standardFoh : null,
      packagingPerGross: ok ? packaging.perGross : null,
      packagingPerSellable: ok ? packaging.perSellable : null,
      salePackagingPerUnit: ok ? packaging.sale : null,
      standardCostPerGross: ok ? gross : null,
      standardCostPerSellable: ok ? sellable : null,
      status: ok ? "OK" : "MISSING INPUT",
      issues: productIssues,
      traces,
    });
  }

  const productById = new Map(products.map((product) => [product.productId, product]));
  const skus: SkuCost[] = [];
  for (const sku of records(model, "Selling SKU Master")) {
    const skuId = text(sku.fields["Selling SKU ID"]);
    if (!skuId) continue;
    const skuIssues: CostIssue[] = [];
    const traces: TraceLine[] = [];
    const href = `/products?record=${encodeURIComponent(skuId)}`;
    if (asOf && !historicallyUsable(sku.fields.Status, sku.fields["Inactive From"], asOf)) {
      skuIssues.push(issue("INACTIVE", `${skuId} is inactive on ${asOf}.`, "Selling SKU Master", skuId, href));
    }
    const composition = records(model, "SKU Composition").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Selling SKU ID"]) === skuId);
    if (composition.length === 0) skuIssues.push(issue("NO COMPOSITION", `${skuId} has no active composition.`, "SKU Composition", skuId, "/products"));
    if (composition.length > 4) skuIssues.push(issue("TOO MANY COMPONENTS", `${skuId} has more than four components.`, "SKU Composition", skuId, "/products"));
    let componentCost = 0;
    let rolledSalePackaging = 0;
    let physicalUnits = 0;
    const componentsOut: SkuCost["components"] = [];
    for (const line of composition) {
      const productId = text(line.fields["Physical Product ID"]);
      const qty = num(line.fields["Qty per SKU"]);
      const product = productId ? productById.get(productId) : undefined;
      if (qty !== null) physicalUnits += qty;
      if (!product || qty === null || product.standardCostPerSellable === null || product.salePackagingPerUnit === null) {
        skuIssues.push(issue("MISSING INPUT", `${skuId} component cost is unavailable.`, "SKU Composition", text(line.fields["Composition ID"]) ?? skuId, "/products"));
        if (product?.issues.length) skuIssues.push(...product.issues);
        componentsOut.push({ productId: productId ?? "", productName: product?.productName ?? productId ?? "", qty, unitCost: null, extendedCost: null });
        continue;
      }
      const extended = qty * product.standardCostPerSellable;
      componentCost += extended;
      rolledSalePackaging += qty * product.salePackagingPerUnit;
      componentsOut.push({ productId: product.productId, productName: product.productName, qty, unitCost: product.standardCostPerSellable, extendedCost: extended });
      traces.push({
        kind: "sku",
        label: product.productName,
        amount: extended,
        detail: `${qty} × standard sellable cost ${product.standardCostPerSellable}`,
        sheet: "Physical Product Master",
        recordId: product.productId,
        href: `/products?record=${encodeURIComponent(product.productId)}`,
      });
    }
    const skuPackaging = packagingFor(model, "Selling SKU", skuId, materialById);
    skuIssues.push(...skuPackaging.issues);
    traces.push(...skuPackaging.traces);
    const packagingLines = records(model, "Packaging Composition").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Target ID"]) === skuId);
    if ((text(sku.fields["Packaging Setup"]) === "Configured") !== packagingLines.length > 0) {
      skuIssues.push(issue("PACKAGING SETUP MISMATCH", `${skuId} packaging setup does not match its packaging lines.`, "Selling SKU Master", skuId, href));
    }
    const salePackaging = skuIssues.length ? null : rolledSalePackaging + (skuPackaging.skuSale ?? 0);
    const standardSkuCost = skuIssues.length || salePackaging === null ? null : componentCost + salePackaging;
    const reference = asOf ? referencePrice(model, skuId, scenario, asOf, registered, defaultBasis) : null;
    skus.push({
      skuId,
      skuName: text(sku.fields["SKU Name"]) ?? skuId,
      skuType: composition.length === 1 && physicalUnits === 1 ? "Single" : composition.length ? "Bundle" : null,
      componentCost: standardSkuCost === null ? null : componentCost,
      salePackagingCost: salePackaging,
      standardSkuCost,
      referenceChannelId: reference?.channelId ?? null,
      referencePrice: reference?.netPrice ?? null,
      status: standardSkuCost === null ? "MISSING INPUT" : "OK",
      issues: skuIssues,
      traces,
      components: componentsOut,
    });
  }

  return {
    asOf: asOf ?? null,
    scenario,
    burden,
    defaultYield,
    materials,
    components,
    products,
    skus,
    issues,
  };
}

function packagingFor(
  model: ModelState,
  targetType: string,
  targetId: string,
  materials: Map<string, MaterialCost>,
): { perGross: number | null; perSellable: number | null; sale: number | null; skuSale: number | null; issues: CostIssue[]; traces: TraceLine[] } {
  const issues: CostIssue[] = [];
  const traces: TraceLine[] = [];
  let perGross = 0;
  let perSellable = 0;
  let sale = 0;
  let skuSale = 0;
  for (const line of records(model, "Packaging Composition")) {
    if (text(line.fields.Status) !== "Active") continue;
    if (text(line.fields["Target ID"]) !== targetId) continue;
    if (text(line.fields["Target Type"]) && text(line.fields["Target Type"]) !== targetType) continue;
    const lineId = text(line.fields["Packaging Composition ID"]) ?? "";
    const materialId = text(line.fields["Packaging Material ID"]);
    const qty = num(line.fields["Qty per Driver Unit"]);
    const driver = text(line.fields["Consumption Driver"]);
    const material = materialId ? materials.get(materialId) : undefined;
    const materialType = text(findById(model, "Ingredients Master", "Material ID", materialId)?.fields["Material Type"]);
    if (qty === null || !material || material.costPerUsableUnit === null) {
      issues.push(issue("MISSING MATERIAL COST", `${lineId} packaging material cost is unavailable.`, "Packaging Composition", lineId, "/products"));
      continue;
    }
    if (materialType === "Ingredient") {
      issues.push(issue("NOT A PACKAGING MATERIAL", `${materialId} is not a packaging material.`, "Ingredients Master", materialId ?? "", "/recipes"));
      continue;
    }
    const amount = qty * material.costPerUsableUnit;
    if (driver === "Gross production") perGross += amount;
    else if (driver === "Sellable production") perSellable += amount;
    else if (driver === "Physical units sold") sale += amount;
    else if (driver === "SKU units sold") skuSale += amount;
    else issues.push(issue("INVALID INPUT", `${lineId} consumption driver is missing.`, "Packaging Composition", lineId, "/products"));
    traces.push({
      kind: "packaging",
      label: material.materialName,
      amount,
      detail: `${qty} × usable cost ${material.costPerUsableUnit} on ${driver}`,
      sheet: "Packaging Composition",
      recordId: lineId,
      href: `/products?record=${encodeURIComponent(lineId)}`,
    });
  }
  if (issues.length) return { perGross: null, perSellable: null, sale: null, skuSale: null, issues, traces };
  return { perGross, perSellable, sale, skuSale, issues, traces };
}

function standardOverhead(
  model: ModelState,
  scenario: string,
  asOf: string | null,
  forecastStart: string | null,
  registered: boolean,
  issues: CostIssue[],
): { pools: Map<string, { name: string; voh: number; foh: number; issues: CostIssue[] }> } {
  const pools = new Map<string, { name: string; voh: number; foh: number; issues: CostIssue[] }>();
  if (!asOf || !forecastStart) return { pools };
  const asOfIndex = monthIndex(asOf, forecastStart);
  const depreciation = manufacturingDepreciation(model, scenario, asOfIndex, forecastStart, registered);

  for (const pool of records(model, "Cost Pool Master")) {
    const poolId = text(pool.fields["Cost Pool ID"]);
    if (!poolId) continue;
    pools.set(poolId, { name: text(pool.fields["Cost Pool Name"]) ?? poolId, voh: 0, foh: 0, issues: [] });
  }

  const scenarioCosts = records(model, "Operating Cost Master").filter((row) => text(row.fields.Status) === "Active" && text(row.fields["Scenario ID"]) === scenario && scenario !== "Base");

  for (const cost of records(model, "Operating Cost Master")) {
    if (text(cost.fields.Status) !== "Active") continue;
    const costScenario = text(cost.fields["Scenario ID"]);
    if (costScenario !== "Base" && costScenario !== scenario) continue;
    const classification = text(cost.fields.Classification);
    if (classification !== "VOH" && classification !== "FOH") continue;
    const costId = text(cost.fields["Operating Cost ID"]) ?? "";
    const poolId = text(cost.fields["Cost Pool ID"]);
    const pool = poolId ? pools.get(poolId) : undefined;
    if (!pool || text(findById(model, "Cost Pool Master", "Cost Pool ID", poolId)?.fields["Pool Type"]) !== "Overhead") {
      issues.push(issue("INVALID COST POOL", `${costId} is not assigned to an overhead cost pool.`, "Operating Cost Master", costId, "/labour"));
      continue;
    }
    if (text(cost.fields.Recurrence) !== "Recurring") continue;
    const from = isoDate(cost.fields["Effective From"]);
    const to = isoDate(cost.fields["Effective To"]);
    const fromIndex = from ? monthIndex(from, forecastStart) : -9999;
    const toIndex = to ? monthIndex(to, forecastStart) : 9999;
    if (asOfIndex < fromIndex || asOfIndex > toIndex) continue;
    if (costScenario === "Base") {
      const replacement = scenarioCosts.find((row) => text(row.fields["Replaces Cost ID"]) === costId);
      if (replacement) {
        const replacementFrom = isoDate(replacement.fields["Effective From"]);
        const replacementTo = isoDate(replacement.fields["Effective To"]);
        const replacedFrom = replacementFrom ? monthIndex(replacementFrom, forecastStart) : -9999;
        const replacedTo = replacementTo ? monthIndex(replacementTo, forecastStart) : 9999;
        if (asOfIndex >= replacedFrom && asOfIndex <= replacedTo) continue;
      }
    }
    const amount = num(cost.fields.Amount);
    const capacity = num(findById(model, "Cost Pool Master", "Cost Pool ID", poolId)?.fields["Normal Capacity"]);
    const driver = text(cost.fields["Cost Driver"]);
    const treatmentId = text(cost.fields["Tax Treatment ID"]);
    const rate = taxRate(model, treatmentId, asOf, registered) ?? 0;
    const share = recoverableShare(model, treatmentId, asOf, registered);
    const load = 1 + rate * (1 - share);
    let allocation: number | null = null;
    if (amount === null) {
      pool.issues.push(issue("MISSING", `${costId} amount is missing.`, "Operating Cost Master", costId, "/labour"));
      continue;
    }
    if (driver === "Gross units") allocation = amount * load;
    else if (capacity === null || capacity <= 0) {
      pool.issues.push(issue("MISSING", `${poolId} normal capacity is missing.`, "Cost Pool Master", poolId ?? "", "/labour"));
      continue;
    } else if (driver === "Month") allocation = (amount / capacity) * load;
    else if (driver === "Sessions" || driver === "Kitchen hours") {
      const normal = num(findById(model, "Cost Pool Master", "Cost Pool ID", poolId)?.fields[driver === "Sessions" ? "Normal Sessions" : "Normal Kitchen Hours"]);
      if (normal === null) {
        pool.issues.push(issue("MISSING NORMAL DRIVER", `${poolId} is missing the normal ${driver.toLowerCase()} driver.`, "Cost Pool Master", poolId ?? "", "/labour"));
        continue;
      }
      allocation = ((amount * normal) / capacity) * load;
    } else {
      pool.issues.push(issue("INVALID INPUT", `${costId} cost driver is missing.`, "Operating Cost Master", costId, "/labour"));
      continue;
    }
    if (classification === "VOH") pool.voh += allocation;
    else pool.foh += allocation;
  }

  for (const [poolId, pool] of pools) {
    const capacity = num(findById(model, "Cost Pool Master", "Cost Pool ID", poolId)?.fields["Normal Capacity"]);
    const dep = depreciation.get(poolId) ?? 0;
    if (dep !== 0 && (capacity === null || capacity <= 0)) {
      pool.issues.push(issue("MISSING", `${poolId} cannot allocate manufacturing depreciation without normal capacity.`, "Cost Pool Master", poolId, "/labour"));
    } else if (capacity && capacity > 0) {
      pool.foh += dep / capacity;
    }
  }
  return { pools };
}

function manufacturingDepreciation(
  model: ModelState,
  scenario: string,
  asOfIndex: number,
  forecastStart: string,
  registered: boolean,
): Map<string, number> {
  const totals = new Map<string, number>();
  const active = records(model, "CAPEX Plan").filter((row) => text(row.fields.Status) === "Active");
  const own = active.filter((row) => text(row.fields["Scenario ID"]) === scenario);
  const effective = scenario !== "Base" && own.length > 0 ? scenario : "Base";
  for (const asset of active.filter((row) => text(row.fields["Scenario ID"]) === effective)) {
    const poolId = text(asset.fields["Cost Pool ID"]);
    if (!poolId) continue;
    const existing = text(asset.fields["Asset Origin"]) === "Existing";
    const inService = isoDate(asset.fields["In-service Month"]) ?? isoDate(asset.fields["Purchase Month"]);
    const inServiceIndex = Math.max(1, inService ? monthIndex(inService, forecastStart) : 1);
    const disposal = isoDate(asset.fields["Disposal Month"]);
    const disposalIndex = disposal ? monthIndex(disposal, forecastStart) : 9999;
    const life = Math.max(1, num(asset.fields["Useful Life Months"]) ?? 1);
    if (asOfIndex < inServiceIndex || asOfIndex >= inServiceIndex + life || asOfIndex >= disposalIndex) continue;
    const cost = num(asset.fields["Acquisition Cost"]) ?? 0;
    const treatmentId = text(asset.fields["Tax Treatment ID"]);
    const purchaseDate = isoDate(asset.fields["Purchase Date"]) ?? isoDate(asset.fields["Purchase Month"]) ?? forecastStart;
    const rate = existing ? 0 : taxRate(model, treatmentId, purchaseDate, true) ?? 0;
    const share = existing || !registered ? 0 : recoverableShare(model, treatmentId, purchaseDate, registered);
    const acquisition = existing ? cost : cost + cost * rate * (1 - share);
    const residual = num(asset.fields["Residual Value"]) ?? 0;
    const opening = existing ? num(asset.fields["Opening Accumulated Depreciation"]) ?? 0 : 0;
    const monthly = Math.max(0, acquisition - residual - opening) / life;
    const usage = num(asset.fields["Manufacturing Usage"]) ?? 0;
    totals.set(poolId, (totals.get(poolId) ?? 0) + monthly * usage);
  }
  return totals;
}

export function channelEconomics(
  model: ModelState,
  costing: StandardCostingResult,
  skuId: string,
  channelId: string,
): ChannelEconomics {
  const issues: CostIssue[] = [];
  const sku = costing.skus.find((item) => item.skuId === skuId);
  const channelName = nameOf(model, "Sales Channel Master", "Channel ID", "Channel Name", channelId);
  if (!costing.asOf || !costing.scenario) {
    issues.push(issue("MISSING", "Costing date or scenario is missing."));
  }
  const scenario = costing.scenario ?? "Base";
  const assumptions = resolvedAssumptions(model, scenario);
  const registered = text(assumptions.get("ASM-TAX-REG") ?? null) === "Registered";
  const defaultBasis = text(assumptions.get("ASM-TAX-BASIS") ?? null);
  let priceRecordId: string | null = null;
  let enteredPrice: number | null = null;
  let netPrice: number | null = null;
  if (costing.asOf) {
    const selected = selectEffective(
      records(model, "Channel Price Master"),
      scenario,
      costing.asOf,
      (row) => {
        const skuKey = text(row.fields["Selling SKU ID"]);
        const channelKey = text(row.fields["Channel ID"]);
        return skuKey && channelKey ? `${skuKey}|${channelKey}` : null;
      },
      (row) => text(row.fields["Channel Price ID"]),
      `${skuId}|${channelId}`,
      "Channel Price Master",
      "/products",
    );
    if (!selected) {
      issues.push(issue("MISSING INPUT", `No applicable channel price for ${skuId} on ${channelId} on ${costing.asOf}.`, "Channel Price Master", skuId, "/products"));
    } else if ("error" in selected) {
      issues.push(selected.error);
    } else {
      priceRecordId = selected.recordId;
      enteredPrice = num(selected.row.fields["Default Price"]);
      if (enteredPrice === null) {
        issues.push(issue("MISSING INPUT", `${priceRecordId} selling price is missing.`, "Channel Price Master", priceRecordId, "/products"));
      } else {
        const basis = text(selected.row.fields["Price Basis"]) ?? defaultBasis;
        const treatment = text(selected.row.fields["Tax Treatment ID"]) ?? text(findById(model, "Selling SKU Master", "Selling SKU ID", skuId)?.fields["Default Tax Treatment ID"]);
        const rate = taxRate(model, treatment, costing.asOf, registered);
        if (rate === null) issues.push(issue("MISSING", `${priceRecordId} tax rate is missing.`, "Tax Treatment Master", treatment ?? "", "/assumptions"));
        else netPrice = basis === "Tax Inclusive" ? enteredPrice / (1 + rate) : enteredPrice;
      }
    }
  }
  if (!sku || sku.standardSkuCost === null) {
    issues.push(issue("MISSING INPUT", `Standard SKU cost for ${skuId} is unavailable.`, "Selling SKU Master", skuId, "/products"));
  }
  const grossProfit = netPrice !== null && sku?.standardSkuCost !== null && sku?.standardSkuCost !== undefined ? netPrice - sku.standardSkuCost : null;
  const grossMargin = grossProfit === null || netPrice === null ? null : netPrice === 0 ? "N/A" : grossProfit / netPrice;
  return {
    skuId,
    channelId,
    channelName,
    priceRecordId,
    enteredPrice,
    netPrice,
    grossProfit,
    grossMargin,
    status: issues.length || grossProfit === null ? "MISSING INPUT" : "OK",
    issues,
  };
}

function referencePrice(
  model: ModelState,
  skuId: string,
  scenario: string,
  asOf: string,
  registered: boolean,
  defaultBasis: string | null,
): { channelId: string; netPrice: number } | null {
  const inForce = records(model, "Channel Price Master").filter((row) => {
    if (text(row.fields.Status) !== "Active") return false;
    if (text(row.fields["Selling SKU ID"]) !== skuId) return false;
    const rowScenario = text(row.fields["Scenario ID"]);
    if (rowScenario !== "Base" && rowScenario !== scenario) return false;
    return inWindow(asOf, row.fields["Effective From"], row.fields["Effective To"]);
  });
  const scenarioRows = scenario !== "Base" ? inForce.filter((row) => text(row.fields["Scenario ID"]) === scenario) : [];
  const pool = scenarioRows.length > 0 ? scenarioRows : inForce.filter((row) => text(row.fields["Scenario ID"]) === "Base");
  const ranked = [...pool].sort((a, b) => String(a.fields["Channel ID"] ?? "").localeCompare(String(b.fields["Channel ID"] ?? "")));
  const chosen = ranked[0];
  if (!chosen) return null;
  const channelId = text(chosen.fields["Channel ID"]);
  const entered = num(chosen.fields["Default Price"]);
  if (!channelId || entered === null) return null;
  const basis = text(chosen.fields["Price Basis"]) ?? defaultBasis;
  const treatment = text(chosen.fields["Tax Treatment ID"]) ?? text(findById(model, "Selling SKU Master", "Selling SKU ID", skuId)?.fields["Default Tax Treatment ID"]);
  const rate = taxRate(model, treatment, asOf, registered) ?? 0;
  return { channelId, netPrice: basis === "Tax Inclusive" ? entered / (1 + rate) : entered };
}

export function simulatePrice(standardSkuCost: number | null, trialPrice: number | null, targetMargin: number | null): {
  trialProfit: number | null;
  trialMargin: number | null | "N/A";
  priceForTargetMargin: number | null;
} {
  const trialProfit = standardSkuCost !== null && trialPrice !== null ? trialPrice - standardSkuCost : null;
  const trialMargin = trialProfit === null || trialPrice === null ? null : trialPrice === 0 ? "N/A" : trialProfit / trialPrice;
  const priceForTargetMargin =
    standardSkuCost !== null && targetMargin !== null && targetMargin < 1 ? standardSkuCost / (1 - targetMargin) : null;
  return { trialProfit, trialMargin, priceForTargetMargin };
}
