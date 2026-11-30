// Start the local sandbox before running this test. EDITOR_URL can select its port.
const assert = require("node:assert/strict");
const test = require("node:test");

const playwrightPath = process.env.PLAYWRIGHT_MODULE ||
  "C:/Users/Mauro/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/playwright";
const { chromium } = require(playwrightPath);
const baseUrl = process.env.EDITOR_URL || "http://127.0.0.1:5173/";

async function openEditor(t, html, pages = 1) {
  const browser = await chromium.launch({ channel: process.env.BROWSER_CHANNEL || "chrome", headless: true });
  t.after(() => browser.close());
  const page = await browser.newPage({ viewport: { width: 1200, height: 850 } });
  page.setDefaultTimeout(8000);
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  t.after(() => assert.deepEqual(errors, []));
  await page.addInitScript((html) => localStorage.setItem("editorhtml.local.currentHtml", html), html);
  await page.goto(baseUrl);
  await page.waitForFunction((pages) =>
    document.querySelector(".pcf-html-editor-root")?.getAttribute("aria-busy") === "false" &&
    document.querySelectorAll(".hwe-page").length >= pages, pages);
  return page;
}

async function selectText(page, startSelector, startOffset, endSelector = startSelector, endOffset = startOffset) {
  await page.evaluate(({ startSelector, startOffset, endSelector, endOffset }) => {
    document.querySelector(".hwe-workspace").focus({ preventScroll: true });
    const start = document.querySelector(startSelector).firstChild;
    const end = document.querySelector(endSelector).firstChild;
    window.getSelection().setBaseAndExtent(start, startOffset, end, endOffset);
  }, { startSelector, startOffset, endSelector, endOffset });
}

test("inserta Unicode con ratón y teclado y deshace cada inserción por separado", async (t) => {
  const page = await openEditor(t, "<p>Temperatura <strong>25C</strong>.</p>");
  const trigger = page.getByRole("button", { name: "Insertar símbolo", exact: true });
  const picker = page.getByRole("dialog", { name: "Insertar símbolo" });
  const formatted = ".hwe-page-inner strong";

  await selectText(page, formatted, 2);
  await trigger.click();
  await picker.getByRole("button", { name: "Grado", exact: true }).click();
  assert.equal(await page.locator(formatted).textContent(), "25°C");
  assert.equal(await page.evaluate(() => document.activeElement.className), "hwe-workspace");

  await selectText(page, formatted, 2);
  for (let step = 0; step < 20; step++) {
    if (await trigger.evaluate((button) => document.activeElement === button)) break;
    await page.keyboard.press("Shift+Tab");
  }
  assert.equal(await trigger.evaluate((button) => document.activeElement === button), true);
  await page.keyboard.press("Enter");
  await picker.getByRole("button", { name: "Más símbolos…" }).press("Enter");
  const search = picker.getByRole("searchbox", { name: "Buscar símbolos" });
  assert.equal(await search.evaluate((input) => document.activeElement === input), true);
  await picker.getByRole("combobox", { name: "Categoría de símbolos" }).selectOption("Puntuación");
  await search.fill("U+00A0");
  assert.match(await picker.getByRole("status").textContent(), /Espacio de no separación/);
  await search.press("Enter");
  assert.equal(await page.locator(formatted).textContent(), "25\u00a0°C");

  const redoAvailable = page.locator('button[title^="Rehacer"]:enabled');
  await page.keyboard.press("Control+z");
  await redoAvailable.waitFor();
  assert.equal(await page.locator(formatted).textContent(), "25°C");
  await page.keyboard.press("Control+z");
  await redoAvailable.waitFor();
  assert.equal(await page.locator(formatted).textContent(), "25C");
  await page.keyboard.press("Control+y");
  await redoAvailable.waitFor();
  assert.equal(await page.locator(formatted).textContent(), "25°C");

  await selectText(page, formatted, 2);
  await trigger.click();
  assert.equal(await picker.locator(".hwe-symbol-picker-grid button").first().getAttribute("aria-label"),
    "Espacio de no separación");
  await page.keyboard.press("Escape");
  assert.equal(await trigger.getAttribute("aria-expanded"), "false");
  assert.equal(await trigger.evaluate((button) => document.activeElement === button), true);
  assert.equal(await page.locator(formatted).textContent(), "25°C");

  await page.evaluate(() => {
    document.querySelector(".hwe-workspace").focus({ preventScroll: true });
    window.getSelection().collapse(document.querySelector(".hwe-page-inner p"), 2);
  });
  await trigger.click();
  await picker.getByRole("button", { name: "Más menos", exact: true }).click();
  assert.equal(await page.locator(formatted).textContent(), "25°C");
  assert.equal(await page.locator(".hwe-page-inner p").textContent(), "Temperatura 25°C±.");
});

test("reemplaza una selección hacia atrás entre páginas y conserva las celdas vecinas", async (t) => {
  const page = await openEditor(t, `
    <p id="inicio">Inicio X</p>
    <p>${"Texto de relleno para probar la paginación automática. ".repeat(160)}</p>
    <p id="final">Y final</p>
    <table><tbody><tr><td><p>10C</p></td><td><p>Vecina</p></td></tr></tbody></table>
  `, 2);
  const trigger = page.getByRole("button", { name: "Insertar símbolo", exact: true });
  const picker = page.getByRole("dialog", { name: "Insertar símbolo" });

  assert.equal(await page.evaluate(() =>
    document.querySelector("#inicio").closest(".hwe-page") !== document.querySelector("#final").closest(".hwe-page")), true);
  await selectText(page, "#final", 1, "#inicio", 7);
  await trigger.click();
  await picker.getByRole("button", { name: "Flecha derecha", exact: true }).click();
  const paragraphs = await page.locator(".hwe-page-inner p").allTextContents();
  assert.equal(paragraphs.join("").replace(/\s/g, ""), "Inicio→final10CVecina");

  const cell = ".hwe-page-inner td:first-child p";
  await selectText(page, cell, 2);
  await trigger.click();
  await picker.getByRole("button", { name: "Más símbolos…" }).click();
  const search = picker.getByRole("searchbox", { name: "Buscar símbolos" });
  await search.fill("raiz cuadrada");
  await search.press("Enter");
  assert.deepEqual(await page.locator(".hwe-page-inner td p").allTextContents(), ["10√C", "Vecina"]);
});
