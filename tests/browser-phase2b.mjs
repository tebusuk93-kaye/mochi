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
await shot("phase2b-production-planning");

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
await shot("phase2b-economics-standard-vs-forecast");

await page.goto("http://127.0.0.1:3001/channels", { waitUntil: "networkidle0" });
await waitText("Channel and Activity Profitability");
await waitText("397.8444");
await waitText("Retail counter");
await shot("phase2b-channel-profitability");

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
await shot("phase2b-scenario-trial");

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
