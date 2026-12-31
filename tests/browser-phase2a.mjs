import puppeteer from "puppeteer-core";
import { mkdir, copyFile } from "node:fs/promises";

const out = "/opt/cursor/artifacts";
await mkdir(out, { recursive: true });

const browser = await puppeteer.launch({
  executablePath: "/usr/bin/google-chrome",
  headless: "new",
  args: ["--no-sandbox", "--disable-gpu", "--window-size=1440,1200"],
  defaultViewport: { width: 1440, height: 1200 },
});
const page = await browser.newPage();
page.setDefaultTimeout(40000);

async function shot(name) {
  await page.screenshot({ path: `${out}/${name}.png`, fullPage: true });
}

async function waitText(text) {
  await page.waitForFunction((value) => document.body.innerText.includes(value), {}, text);
}

async function setNative(selector, value) {
  await page.evaluate((sel, next) => {
    const input = document.querySelector(sel);
    const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
    if (!input || !setter) throw new Error(`missing ${sel}`);
    input.focus();
    setter.call(input, next);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
    input.blur();
  }, selector, value);
}

await page.goto("http://127.0.0.1:3000/import-export", { waitUntil: "networkidle0" });
await page.evaluate(() => {
  [...document.querySelectorAll("button")].find((button) => button.textContent?.includes("Load DEMO v1.1"))?.click();
});
await waitText("Current source");

await page.goto("http://127.0.0.1:3000/economics", { waitUntil: "networkidle0" });
await waitText("Live standard product costing");
await waitText("3.3222");
await waitText("33.56%");
await shot("phase2a-economics-baseline");

await page.goto("http://127.0.0.1:3000/suppliers", { waitUntil: "networkidle0" });
await waitText("Supplier prices");
const edited = await page.evaluate(() => {
  const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
  for (const row of document.querySelectorAll("tbody tr")) {
    const inputs = [...row.querySelectorAll("input")];
    if (inputs[0]?.value === "PRC-STRAWBERRY-1") {
      const price = inputs.find((input) => input.value === "0.6");
      if (!price || !setter) return { error: inputs.map((input) => input.value) };
      price.focus();
      setter.call(price, "0.72");
      price.dispatchEvent(new Event("input", { bubbles: true }));
      price.blur();
      return { ok: true };
    }
  }
  return { error: "price row missing" };
});
if (!edited.ok) throw new Error(JSON.stringify(edited));
await new Promise((resolve) => setTimeout(resolve, 1500));

await page.goto("http://127.0.0.1:3000/economics", { waitUntil: "networkidle0" });
await waitText("3.4556");
await shot("phase2a-economics-recalculated");

await page.goto("http://127.0.0.1:3000/suppliers", { waitUntil: "networkidle0" });
await waitText("Supplier prices");
const blanked = await page.evaluate(() => {
  const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
  for (const row of document.querySelectorAll("tbody tr")) {
    const inputs = [...row.querySelectorAll("input")];
    if (inputs[0]?.value === "PRC-STRAWBERRY-1") {
      const price = inputs.find((input) => input.value === "0.72");
      if (!price || !setter) return { error: inputs.map((input) => input.value) };
      price.focus();
      setter.call(price, "");
      price.dispatchEvent(new Event("input", { bubbles: true }));
      price.blur();
      return { ok: true };
    }
  }
  return { error: "edited price missing" };
});
if (!blanked.ok) throw new Error(JSON.stringify(blanked));
await new Promise((resolve) => setTimeout(resolve, 1500));
await page.goto("http://127.0.0.1:3000/economics", { waitUntil: "networkidle0" });
await waitText("purchase price is missing");
await waitText("Unavailable");
const staleCost = await page.evaluate(() => document.body.innerText.includes("3.4556") || document.body.innerText.includes("3.3222"));
if (staleCost) throw new Error("stale standard cost remained visible after missing price");
await shot("phase2a-economics-missing-input");

await page.goto("http://127.0.0.1:3000/suppliers", { waitUntil: "networkidle0" });
await page.evaluate(() => {
  const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
  for (const row of document.querySelectorAll("tbody tr")) {
    const inputs = [...row.querySelectorAll("input")];
    if (inputs[0]?.value === "PRC-STRAWBERRY-1") {
      const price = inputs.find((input) => input !== inputs[0] && input.value === "");
      if (!price || !setter) return;
      price.focus();
      setter.call(price, "0.6");
      price.dispatchEvent(new Event("input", { bubbles: true }));
      price.blur();
    }
  }
});
await new Promise((resolve) => setTimeout(resolve, 1500));

await page.goto("http://127.0.0.1:3000/economics", { waitUntil: "networkidle0" });
await waitText("3.3222");
const trial = await page.$('input[placeholder="Temporary price"]');
if (!trial) throw new Error("simulator input missing");
await trial.click({ clickCount: 3 });
await trial.type("6.5");
await waitText("3.1778");
await shot("phase2a-pricing-simulator");

await page.goto("http://127.0.0.1:3000/products", { waitUntil: "networkidle0" });
await waitText("Channel prices");
const committed = await page.evaluate(() => {
  for (const row of document.querySelectorAll("tbody tr")) {
    const inputs = [...row.querySelectorAll("input")];
    if (inputs[0]?.value === "CP-STRAWBERRY-RETAIL") return inputs.map((input) => input.value);
  }
  return [];
});
if (!committed.includes("5")) throw new Error(`simulator overwrote committed price: ${committed.join(",")}`);

await page.goto("http://127.0.0.1:3000/import-export", { waitUntil: "networkidle0" });
await page.evaluate(() => {
  [...document.querySelectorAll("button")].find((button) => button.textContent?.includes("Load DEMO v1.1"))?.click();
});
await waitText("Current source");

console.log(JSON.stringify({ baseline: true, recalculated: true, missing: true, simulatorUnsaved: true, committedPrice: committed }));
await browser.close();
