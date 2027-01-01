import puppeteer from "puppeteer-core";
import { mkdir, copyFile } from "node:fs/promises";

const out = "/opt/cursor/artifacts";
const media = "/cursor/stores/bc-3c8878e9-fc31-40e3-a0a6-f0e1b3d92244/media";
await mkdir(out, { recursive: true });
await mkdir(media, { recursive: true });

const browser = await puppeteer.launch({
  executablePath: "/usr/bin/google-chrome",
  headless: "new",
  args: ["--no-sandbox", "--disable-gpu", "--window-size=1440,1400"],
  defaultViewport: { width: 1440, height: 1400 },
});
const page = await browser.newPage();
page.setDefaultTimeout(50000);

async function shot(name) {
  const path = `${out}/${name}.png`;
  await page.screenshot({ path, fullPage: true });
  await copyFile(path, `${media}/${name}.png`);
}

async function waitText(text) {
  await page.waitForFunction((value) => document.body.innerText.includes(value), {}, text);
}

await page.goto("http://127.0.0.1:3001/import-export", { waitUntil: "networkidle0" });
await page.evaluate(() => {
  const button = [...document.querySelectorAll("button")].find((item) => item.textContent?.includes("Load DEMO"));
  button?.click();
});
await waitText("Current source");

await page.goto("http://127.0.0.1:3001/production", { waitUntil: "networkidle0" });
await waitText("Production Planning");
await waitText("NOT EVALUATED");
await waitText("Strawberry daifuku");
await waitText("3.1");
await waitText("Required materials");
await waitText("Labour hours");
await shot("phase2b-production-planning");

const grossHandle = await page.evaluateHandle(() => {
  const target = document.querySelector('tr[data-record-id="PP-0001"]');
  return [...(target?.querySelectorAll("input") ?? [])].find((input) => input.value === "60") ?? null;
});
const grossInput = grossHandle.asElement();
if (!grossInput) throw new Error("PP-0001 planned gross input missing");
await grossInput.click({ clickCount: 3 });
await grossInput.type("20");
await page.keyboard.press("Tab");
await waitText("Plan is infeasible");
await waitText("Source record");
await waitText("PP-0001");
await shot("phase2b-production-infeasible");
await page.evaluate(() => {
  const button = [...document.querySelectorAll("button")].find((item) => item.textContent?.includes("Load DEMO"));
  button?.click();
});
await page.goto("http://127.0.0.1:3001/import-export", { waitUntil: "networkidle0" });
await page.evaluate(() => {
  const button = [...document.querySelectorAll("button")].find((item) => item.textContent?.includes("Load DEMO"));
  button?.click();
});
await waitText("Current source");

await page.goto("http://127.0.0.1:3001/procurement", { waitUntil: "networkidle0" });
await waitText("Procurement Planning");
await waitText("RCP-GYUHI");
await waitText("Shiratamako");
await shot("phase2b-procurement-planning");

await page.goto("http://127.0.0.1:3001/workforce", { waitUntil: "networkidle0" });
await waitText("Manufacturing payroll");
await waitText("110.00");
await shot("phase2b-workforce-overhead");

await page.goto("http://127.0.0.1:3001/economics", { waitUntil: "networkidle0" });
await waitText("Standard versus forecast");
await waitText("3.3222");
await waitText("3.10");
await waitText("forecast cost components");
await waitText("related SKU sales contribution");
await waitText("SKU-ASSORTED-BOX4");
await shot("phase2b-economics-standard-vs-forecast");

await page.goto("http://127.0.0.1:3001/channels", { waitUntil: "networkidle0" });
await waitText("Channel and Activity Profitability");
await waitText("397.8444");
await waitText("Retail counter");
await waitText("Analysis-window company gross profit");
await waitText("-34.00");
await shot("phase2b-channel-profitability");

await page.evaluate(() => {
  const select = [...document.querySelectorAll("select")].find((item) => [...item.options].some((option) => option.value === "product"));
  if (select) {
    select.value = "product";
    select.dispatchEvent(new Event("change", { bubbles: true }));
  }
});
await waitText("Forecast unit cost");
await waitText("SKU view");
await waitText("167.40");
await shot("phase2b-product-profitability");

await page.evaluate(() => {
  const view = [...document.querySelectorAll("select")].find((item) => [...item.options].some((option) => option.value === "channel"));
  if (view) {
    view.value = "channel";
    view.dispatchEvent(new Event("change", { bubbles: true }));
  }
});
await waitText("Retail counter");
await page.evaluate(() => {
  const select = [...document.querySelectorAll("select")].find((item) => [...item.options].some((option) => option.value === "CH-RETAIL"));
  if (select) {
    select.value = "CH-RETAIL";
    select.dispatchEvent(new Event("change", { bubbles: true }));
  }
});
await waitText("Headline scope: channel Retail counter");
await waitText("194.00");
await shot("phase2b-channel-filtered");

await page.evaluate(() => {
  const select = [...document.querySelectorAll("select")].find((item) => [...item.options].some((option) => option.value === "activity"));
  if (select) {
    select.value = "activity";
    select.dispatchEvent(new Event("change", { bubbles: true }));
  }
});
await waitText("January market");
await waitText("-124.00");
await shot("phase2b-activity-profitability");

await page.goto("http://127.0.0.1:3001/scenarios", { waitUntil: "networkidle0" });
await waitText("Operational trial");
await page.evaluate(() => {
  const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
  const input = [...document.querySelectorAll("input")].find((item) => item.previousElementSibling?.textContent?.includes("Trial selling price"));
  if (!input || !setter) throw new Error("trial price missing");
  setter.call(input, "6");
  input.dispatchEvent(new Event("input", { bubbles: true }));
});
await waitText("394.00");
await waitText("Break-even sales quantity: Unavailable");
await waitText("Sales-line contribution");
await page.evaluate(() => {
  const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
  const input = [...document.querySelectorAll("input")].find((item) => item.previousElementSibling?.textContent?.includes("Trial product-mix qty, matcha"));
  if (!input || !setter) throw new Error("mix trial missing");
  setter.call(input, "10");
  input.dispatchEvent(new Event("input", { bubbles: true }));
});
await waitText("Committed SP-0001 approved quantity remains 20");
await shot("phase2b-scenario-trial");
await page.goto("http://127.0.0.1:3001/sales", { waitUntil: "networkidle0" });
await waitText("Sales Plan");
await page.evaluate(() => {
  const text = document.body.innerText;
  if (text.includes("394.00") && !text.includes("100")) throw new Error("trial leaked into sales");
});
await page.goto("http://127.0.0.1:3001/scenarios", { waitUntil: "networkidle0" });
await waitText("Committed SP-0001 approved quantity remains 20");

await page.goto("http://127.0.0.1:3001/opex", { waitUntil: "networkidle0" });
await waitText("OPEX Plan");
await waitText("OPEX lines");
await waitText("9 / 200");
await shot("phase2b-opex-plan");

await page.goto("http://127.0.0.1:3001/checks", { waitUntil: "networkidle0" });
await waitText("LIVE MATCH");
await waitText("REG-17");
await shot("phase2b-checks");

await page.goto("http://127.0.0.1:3001/", { waitUntil: "networkidle0" });
await waitText("contribution margin is not net income");
await shot("phase2b-dashboard");

await browser.close();
console.log("BROWSER PASS");
