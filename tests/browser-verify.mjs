import puppeteer from "puppeteer-core";
import { mkdir } from "node:fs/promises";

const out = "/opt/cursor/artifacts";
await mkdir(out, { recursive: true });

const browser = await puppeteer.launch({
  executablePath: "/usr/bin/google-chrome",
  headless: "new",
  args: ["--no-sandbox", "--disable-gpu", "--window-size=1440,1100"],
  defaultViewport: { width: 1440, height: 1100 },
});
const page = await browser.newPage();
page.setDefaultTimeout(30000);

async function shot(name) {
  await page.screenshot({ path: `${out}/${name}.png`, fullPage: true });
}

async function waitText(text) {
  await page.waitForFunction((value) => document.body.innerText.includes(value), {}, text);
}

await page.goto("http://127.0.0.1:3000/import-export", { waitUntil: "networkidle0" });
await waitText("Import / Export");
await page.waitForFunction(() => document.body.innerText.includes("Load DEMO v1.1"));
await page.evaluate(() => {
  const buttons = [...document.querySelectorAll("button")];
  buttons.find((button) => button.textContent?.includes("Load DEMO v1.1"))?.click();
});
await waitText("Current source");
await shot("phase1-import-export");

await page.goto("http://127.0.0.1:3000/", { waitUntil: "networkidle0" });
await waitText("Executive Dashboard");
await page.waitForFunction(() => document.body.innerText.includes("374"));
await shot("phase1-dashboard");

await page.goto("http://127.0.0.1:3000/products", { waitUntil: "networkidle0" });
await waitText("Channel prices");
const edited = await page.evaluate(() => {
  const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
  const rows = [...document.querySelectorAll("tbody tr")];
  for (const row of rows) {
    const inputs = [...row.querySelectorAll("input")];
    if (inputs[0]?.value === "CP-STRAWBERRY-RETAIL") {
      const price = inputs.find((input) => input !== inputs[0] && /^\d+(\.\d+)?$/.test(input.value));
      if (!price || !setter) return { error: inputs.map((input) => input.value) };
      price.focus();
      setter.call(price, "5.75");
      price.dispatchEvent(new Event("input", { bubbles: true }));
      price.dispatchEvent(new Event("change", { bubbles: true }));
      price.blur();
      return { value: price.value };
    }
  }
  return { error: "row not found", ids: rows.map((row) => row.querySelector("input")?.value).filter(Boolean).slice(0, 20) };
});
if (edited.value !== "5.75") throw new Error(`Could not edit strawberry price: ${JSON.stringify(edited)}`);
await page.waitForFunction(() => [...document.querySelectorAll("input")].some((input) => input.value === "5.75"));
await new Promise((resolve) => setTimeout(resolve, 2000));
await shot("phase1-products-edited");

await page.reload({ waitUntil: "networkidle0" });
await waitText("Channel prices");
const persisted = await page.evaluate(() => {
  const rows = [...document.querySelectorAll("tbody tr")];
  for (const row of rows) {
    const inputs = [...row.querySelectorAll("input")];
    if (inputs[0]?.value === "CP-STRAWBERRY-RETAIL") {
      return inputs.map((input) => input.value);
    }
  }
  return [];
});
if (!persisted.includes("5.75")) throw new Error(`Price did not persist: ${persisted.join(",")}`);
await shot("phase1-products-reloaded");

await page.goto("http://127.0.0.1:3000/", { waitUntil: "networkidle0" });
await waitText("stale");
await shot("phase1-dashboard-stale");

for (const [path, label, file] of [
  ["/sales", "Sales Plan", "phase1-sales"],
  ["/production", "Production Plan", "phase1-production"],
  ["/workforce", "Workforce Plan", "phase1-workforce"],
  ["/procurement", "Procurement Plan", "phase1-procurement"],
  ["/recipes", "Recipes and Ingredients", "phase1-recipes"],
  ["/economics", "Product Economics", "phase1-economics"],
  ["/scenarios", "Scenario Simulator", "phase1-scenarios"],
  ["/assumptions", "Assumptions", "phase1-assumptions"],
  ["/checks", "Model Checks", "phase1-checks"],
  ["/opex", "not yet available", "phase1-opex-unavailable"],
]) {
  await page.goto(`http://127.0.0.1:3000${path}`, { waitUntil: "networkidle0" });
  await waitText(label);
  await page.waitForFunction(() => !document.body.innerText.includes("Load a workbook"));
  await shot(file);
}

await page.goto("http://127.0.0.1:3000/recipes", { waitUntil: "networkidle0" });
await page.waitForFunction(() => document.body.innerText.includes("Ingredients"));
await page.evaluate(() => {
  const buttons = [...document.querySelectorAll("button")];
  buttons.find((button) => button.textContent?.includes("Add record"))?.click();
});
await waitText("Save new record");
await page.evaluate(() => {
  const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
  const labels = [...document.querySelectorAll(".field")];
  const set = (name, value) => {
    const field = labels.find((item) => item.querySelector("label")?.textContent === name);
    const input = field?.querySelector("input");
    if (!input || !setter) return;
    input.focus();
    setter.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
  };
  set("Material ID", "MAT-UIADD");
  set("Material Name", "UI added material");
  set("Category", "Mochi");
  set("Material Type", "Ingredient");
  set("Purchase Unit", "portion");
  set("Base Unit", "piece");
  set("Base Units per Package", "1");
  set("Usable Yield", "1");
  set("Default Supplier ID", "SUP-RICEMILL");
  set("Tax Treatment ID", "TAX-EXEMPT");
  set("Status", "Active");
  set("Data Status", "DEMO");
});
await page.evaluate(() => {
  const buttons = [...document.querySelectorAll("button")];
  buttons.find((button) => button.textContent?.includes("Save new record"))?.click();
});
await page.waitForFunction(() => [...document.querySelectorAll("input, select")].some((el) => el.value === "MAT-UIADD"));
await page.evaluate(() => {
  const el = [...document.querySelectorAll("input, select")].find((item) => item.value === "MAT-UIADD");
  el?.scrollIntoView({ block: "center" });
});
await shot("phase1-recipes-added");

console.log(JSON.stringify({ persistedPrice: persisted, added: true }));
await browser.close();
