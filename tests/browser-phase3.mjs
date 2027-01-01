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
page.setDefaultTimeout(60000);

async function shot(name) {
  const path = `${out}/${name}.png`;
  await page.screenshot({ path, fullPage: true });
  await copyFile(path, `${media}/${name}.png`);
}

async function waitText(text) {
  await page.waitForFunction((value) => document.body.innerText.includes(value), {}, text);
}

async function loadDemo() {
  await page.goto("http://127.0.0.1:3002/import-export", { waitUntil: "networkidle0" });
  await page.evaluate(() => {
    const button = [...document.querySelectorAll("button")].find((item) => item.textContent?.includes("Load DEMO"));
    button?.click();
  });
  await waitText("Current source");
await page.waitForFunction(() => document.body.innerText.includes("Dirty: no") || document.body.innerText.includes("Dirty: yes"));
}

await loadDemo();

await page.goto("http://127.0.0.1:3002/", { waitUntil: "networkidle0" });
await waitText("Executive Dashboard");
await waitText("292.1875");
await waitText("Unavailable");
await waitText("Imported Excel snapshot references");
await waitText("Strawberry daifuku");
await waitText("M36 cost");
await shot("phase3-dashboard");

await page.goto("http://127.0.0.1:3002/opex", { waitUntil: "networkidle0" });
await waitText("Confirm Recurring");
const overrideHandle = await page.evaluateHandle(() => {
  const table = [...document.querySelectorAll("table")].find((item) => item.innerText.includes("OPEX Plan ID"));
  const headers = [...(table?.querySelectorAll("th") ?? [])].map((item) => item.textContent);
  const index = headers.indexOf("Fixed Amount Override");
  const row = document.querySelector('tr[data-record-id="OX-0001"]');
  return row?.querySelectorAll("input,select")[index] ?? null;
});
const overrideInput = overrideHandle.asElement();
if (!overrideInput) throw new Error("OX-0001 fixed amount override input missing");
await overrideInput.click({ clickCount: 3 });
await overrideInput.type("20");
await page.keyboard.press("Tab");
await page.waitForFunction(() => {
  const table = [...document.querySelectorAll("table")].find((item) => item.innerText.includes("OPEX Plan ID"));
  const headers = [...(table?.querySelectorAll("th") ?? [])].map((item) => item.textContent);
  const index = headers.indexOf("Fixed Amount Override");
  const row = document.querySelector('tr[data-record-id="OX-0001"]');
  const input = row?.querySelectorAll("input,select")[index];
  return input instanceof HTMLInputElement && input.value === "20";
});
await page.goto("http://127.0.0.1:3002/", { waitUntil: "networkidle0" });
await waitText("66.00");
await shot("phase3-dashboard-after-edit");

await loadDemo();

await page.goto("http://127.0.0.1:3002/statements", { waitUntil: "networkidle0" });
await waitText("Financial Statements");
await waitText("876.00");
await waitText("Cash from operations");
await waitText("Balance difference");
await page.evaluate(() => {
  const button = [...document.querySelectorAll("button")].find((item) => item.textContent === "Annual");
  button?.click();
});
await waitText("Period-end balance");
await waitText("FY2026");
await page.evaluate(() => {
  const button = [...document.querySelectorAll("button")].find((item) => item.textContent === "Monthly");
  button?.click();
});
await waitText("Customer AR");
await shot("phase3-statements");

await page.goto("http://127.0.0.1:3002/funding", { waitUntil: "networkidle0" });
await waitText("Funding Analysis");
await waitText("NOT EVALUATED");
await shot("phase3-funding");

await page.goto("http://127.0.0.1:3002/scenarios", { waitUntil: "networkidle0" });
await waitText("Multi-scenario comparison");
await waitText("Upside");
await waitText("Downside");
await waitText("292.1875");
await waitText("Unavailable");
await waitText("The workbook defines Break-even Revenue only");
await shot("phase3-scenario-comparison");

await page.goto("http://127.0.0.1:3002/finance", { waitUntil: "networkidle0" });
await waitText("Finance Inputs");
await waitText("Loan terms");
await waitText("DEMO Bank");
await shot("phase3-finance-inputs");

const principalHandle = await page.evaluateHandle(() => {
  const target = document.querySelector('tr[data-record-id="LN-0001"]');
  return [...(target?.querySelectorAll("input") ?? [])].find((input) => input.value === "120") ?? null;
});
const principalInput = principalHandle.asElement();
if (!principalInput) throw new Error("LN-0001 principal input missing");
await principalInput.click();
await page.keyboard.down("Control");
await page.keyboard.press("A");
await page.keyboard.up("Control");
await principalInput.type("130");
await page.keyboard.press("Tab");
await page.waitForFunction(() => {
  const row = document.querySelector('tr[data-record-id="LN-0001"]');
  return [...(row?.querySelectorAll("input") ?? [])].some((input) => input.value === "130");
});
await shot("phase3-finance-loan-edit");

await loadDemo();
await page.goto("http://127.0.0.1:3002/finance", { waitUntil: "networkidle0" });
await page.waitForFunction(() => {
  const row = document.querySelector('tr[data-record-id="LN-0001"]');
  return [...(row?.querySelectorAll("input") ?? [])].some((input) => input.value === "120");
});
await page.goto("http://127.0.0.1:3002/", { waitUntil: "networkidle0" });
await waitText("56.00");
await waitText("876.00");

console.log("PHASE 3 BROWSER PASS");
await browser.close();
