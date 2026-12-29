import { createRequire } from "node:module";
import { expect, test } from "@playwright/test";
import JSZip from "jszip";
import { lockOffice } from "./locked-files.mjs";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");

function workbookFile(name, sheets, prepare) {
  const workbook = XLSX.utils.book_new();
  for (const [title, rows] of Object.entries(sheets))
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), title);
  prepare?.(workbook);
  return {
    name,
    mimeType: "application/octet-stream",
    buffer: Buffer.from(XLSX.write(workbook, { bookType: "xlsx", type: "buffer" })),
  };
}

function textFile(name, text) {
  return { name, mimeType: "text/csv", buffer: Buffer.from(text) };
}

function tallRows(count) {
  return Array.from({ length: count }, (_, index) => [index % 500 ? `row${index}` : `keep${index}`, index]);
}

const lastRow = (page) => page.evaluate(() =>
  Math.max(...[...document.querySelectorAll(".grid-row")].map((row) => Number(row.dataset.row) + 1)));

let errors;
test.beforeEach(async ({ page }) => {
  errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  page.on("console", (message) => {
    if (/Content Security Policy/i.test(message.text())) errors.push(message.text());
  });
  await page.goto("/");
});
test.afterEach(() => expect(errors).toEqual([]));

test("the scroll area follows the row filter in both directions", async ({ page }) => {
  await page.locator("#fileInput").setInputFiles(workbookFile("tall.xlsx", { Data: tallRows(3000) }));
  const height = () => page.evaluate(() => document.querySelector("#gridInner").offsetHeight);
  await expect(page.locator("#dimensionText")).toContainText("3,000행");
  await expect.poll(height).toBeGreaterThan(100000);
  await page.locator("#viewFilter").fill("keep");
  await expect(page.locator("#dimensionText")).toContainText("필터 결과 6행");
  expect(await height()).toBeLessThan(1000);
  await page.locator("#viewFilter").fill("");
  await expect.poll(height).toBeGreaterThan(100000);
});

test("Enter right after typing goes to the first match", async ({ page }) => {
  await page.locator("#fileInput").setInputFiles(workbookFile("find.xlsx", { Data: tallRows(3000) }));
  await expect(page.locator("#dimensionText")).toContainText("3,000행");
  await page.locator("#searchInput").fill("row12");
  await page.keyboard.press("Enter");
  await expect(page.locator("#searchCount")).toHaveText("1/111");
  await expect(page.locator("#cellAddress")).toHaveText("A13");
  await page.keyboard.press("Enter");
  await expect(page.locator("#searchCount")).toHaveText("2/111");
});

test("every row of a million-row file can be reached", async ({ page }) => {
  let text = "";
  for (let i = 1; i <= 1000000; i += 1) text += `${i}\n`;
  await page.locator("#fileInput").setInputFiles(textFile("million.csv", text));
  await expect(page.locator("#dimensionText")).toContainText("1,000,000행");
  await page.locator("#zoomIn").click();
  const scrollTo = (value) => page.evaluate((top) => {
    document.querySelector("#gridViewport").scrollTop = top;
  }, value);
  await scrollTo(1e9);
  await expect.poll(() => lastRow(page)).toBe(1000000);
  await expect(page.locator(".grid-cell").filter({ hasText: /^1000000$/ })).toBeInViewport();
  await scrollTo(0);
  await expect(page.locator(".grid-cell").filter({ hasText: /^1$/ })).toBeInViewport();

  await page.locator("#gridViewport").focus();
  await page.keyboard.press("Control+g");
  await page.locator("#gotoInput").fill("A500000");
  await page.keyboard.press("Enter");
  const middle = page.locator(".grid-cell").filter({ hasText: /^500000$/ });
  await expect(middle).toBeInViewport();
  // A wheel turn moves by pixels, not by a share of the whole sheet.
  await page.locator("#gridViewport").hover();
  await page.mouse.wheel(0, 120);
  await expect(middle).toBeInViewport();
  await page.locator(".grid-cell").filter({ hasText: /^499995$/ }).click();
  await expect(page.locator("#cellAddress")).toHaveText("A499995");
  await page.keyboard.press("PageDown");
  await expect(page.locator(".selection-focus")).toBeInViewport();
  await page.keyboard.press("Control+End");
  await expect(page.locator("#cellAddress")).toHaveText("A1000000");
  await expect(page.locator(".selection-focus")).toBeInViewport();
});

test("a CSV file can be read again with another encoding and delimiter", async ({ page }) => {
  await page.locator("#fileInput").setInputFiles({
    name: "latin.csv",
    mimeType: "text/csv",
    buffer: Buffer.from([0x63, 0x61, 0x66, 0xe9, 0x7c, 0x31, 0x2c, 0x35, 0x0a, 0x78, 0x7c, 0x32, 0x2c, 0x35]),
  });
  await expect(page.locator("#textOptions")).toBeVisible();
  await page.locator("#textEncoding").selectOption("windows-1252");
  await page.locator("#textDelimiter").selectOption("|");
  await expect(page.locator('.grid-cell[data-row="0"][data-col="0"]')).toHaveText("café");
  await expect(page.locator('.grid-cell[data-row="0"][data-col="1"]')).toHaveText("1,5");
  await expect(page.locator("#textEncoding")).toHaveValue("windows-1252");
});

test("selecting numbers in a CSV file shows their sum", async ({ page }) => {
  await page.locator("#fileInput").setInputFiles(textFile("sum.csv", "name,qty\na,10\nb,\"1,000\"\n"));
  await page.locator('.grid-column[data-col="1"]').click();
  await expect(page.locator("#selectionStats")).toContainText("합계 1,010");
  await expect(page.locator("#selectionStats")).toContainText("평균 505");
});

test("the sheet that was active when the file was saved opens first", async ({ page }) => {
  await page.locator("#fileInput").setInputFiles(
    workbookFile("hidden.xlsx", { One: [["first"]], Two: [["second"]] }, (workbook) => {
      workbook.Workbook = { Sheets: [{ name: "One", Hidden: 1 }, { name: "Two", Hidden: 0 }] };
    }));
  await expect(page.locator('.sheet-tab[aria-selected="true"]')).toHaveText("Two");
  await page.locator('.sheet-tab[aria-selected="true"]').press("ArrowLeft");
  await expect(page.locator('.sheet-tab[aria-selected="true"]')).toContainText("One");
});

test("the file chosen last stays open", async ({ page }) => {
  const slow = workbookFile("slow.xlsx", { Data: tallRows(20000) });
  await page.locator("#fileInput").setInputFiles(slow);
  await page.locator("#fileInput").setInputFiles(textFile("fast.csv", "quick,1\n"));
  await expect(page.locator("#fileName")).toHaveText("fast.csv");
  await page.waitForTimeout(2500);
  await expect(page.locator("#fileName")).toHaveText("fast.csv");
  await expect(page.locator(".grid-cell").filter({ hasText: "quick" })).toBeVisible();
});

test("an encrypted workbook says that it needs its password removed", async ({ page }) => {
  const container = XLSX.CFB.utils.cfb_new();
  XLSX.CFB.utils.cfb_add(container, "/EncryptionInfo", Buffer.alloc(64));
  XLSX.CFB.utils.cfb_add(container, "/EncryptedPackage", Buffer.alloc(64));
  await page.locator("#fileInput").setInputFiles({
    name: "locked.xlsx",
    mimeType: "application/octet-stream",
    buffer: Buffer.from(XLSX.CFB.write(container, { type: "buffer" })),
  });
  await expect(page.locator("#toast")).toContainText("암호");
  await expect(page.locator("#toast")).toHaveClass(/error/);
});

test("a protected workbook asks for its password", async ({ page }) => {
  const plain = workbookFile("secret.xlsx", { Data: [["shown", 42]] });
  const file = { ...plain, buffer: lockOffice(plain.buffer, "Open1") };
  await page.setInputFiles("#fileInput", file);
  await expect(page.locator("#passwordLabel")).toContainText("secret.xlsx");
  await page.keyboard.type("open1");
  await page.keyboard.press("Enter");
  await expect(page.locator("#passwordError")).not.toBeEmpty();
  await page.keyboard.type("Open1");
  await page.keyboard.press("Enter");
  await expect(page.locator("#fileName")).toHaveText("secret.xlsx");
  await expect(page.locator(".selection-focus")).toHaveText("shown");
  await expect(page.locator("#passwordDialog")).toBeHidden();

  // Giving up keeps the file that is already open.
  await page.setInputFiles("#fileInput", { ...file, name: "other.xlsx" });
  await expect(page.locator("#passwordLabel")).toContainText("other.xlsx");
  await page.keyboard.press("Escape");
  await expect(page.locator("#passwordDialog")).toBeHidden();
  await expect(page.locator("#fileName")).toHaveText("secret.xlsx");

  // Files that Excel encrypts without asking for a password open directly.
  await page.setInputFiles("#fileInput", { ...plain, name: "free.xlsx", buffer: lockOffice(plain.buffer, "VelvetSweatshop") });
  await expect(page.locator("#fileName")).toHaveText("free.xlsx");
});

test("a HanCell file with a password of the Office kind opens", async ({ page }) => {
  const plain = workbookFile("secret.cell", { Data: [["hancell", 1]] });
  await page.setInputFiles("#fileInput", { ...plain, buffer: lockOffice(plain.buffer, "Open1") });
  await expect(page.locator("#passwordLabel")).toContainText("secret.cell");
  await page.keyboard.type("Open1");
  await page.keyboard.press("Enter");
  await expect(page.locator(".selection-focus")).toHaveText("hancell");
});

test("pictures, charts, and conditional formats of an ODS file are shown", async ({ page }) => {
  const spaces = ["office", "style", "fo", "table", "text", "draw", "svg", "chart"].map((name) =>
    `xmlns:${name}="urn:oasis:names:tc:opendocument:xmlns:${{ fo: "xsl-fo-compatible", draw: "drawing", svg: "svg-compatible" }[name] || name}:1.0"`)
    .join(" ") + ' xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"';
  const number = (value, inside = "") => `<table:table-cell office:value-type="float" office:value="${value}"><text:p>${value}</text:p>${inside}</table:table-cell>`;
  const frame = (x, inside) => `<draw:frame draw:name="F${x}" svg:x="${x}cm" svg:y="1cm" svg:width="4cm" svg:height="3cm">${inside}</draw:frame>`;
  const zip = new JSZip();
  zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
  zip.file("META-INF/manifest.xml", '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>');
  zip.file("styles.xml", `<office:document-styles ${spaces}><office:styles><style:style style:name="Hot_5f_1" style:display-name="Hot_1" style:family="table-cell"><style:table-cell-properties fo:background-color="#ff8800"/></style:style></office:styles></office:document-styles>`);
  zip.file("content.xml", `<office:document-content ${spaces}><office:body><office:spreadsheet><table:table table:name="S">
    <table:shapes>${frame(6, '<draw:image xlink:href="Pictures/a.png"/>')}${frame(11, '<draw:object xlink:href="./Object 1"/>')}</table:shapes>
    <table:table-row>${number(1)}</table:table-row><table:table-row>${number(9)}</table:table-row>
    <calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.A1:S.A2"><calcext:condition calcext:apply-style-name="Hot_1" calcext:value="&gt;5" calcext:base-cell-address="S.A1"/></calcext:conditional-format></calcext:conditional-formats>
  </table:table></office:spreadsheet></office:body></office:document-content>`);
  zip.file("Pictures/a.png", Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64"));
  zip.file("Object 1/content.xml", `<office:document-content ${spaces}><office:body><office:chart><chart:chart chart:class="chart:bar"><chart:title><text:p>Totals</text:p></chart:title>
    <chart:plot-area><chart:series chart:values-cell-range-address="S.A1:S.A2"/></chart:plot-area></chart:chart></office:chart></office:body></office:document-content>`);
  await page.setInputFiles("#fileInput", { name: "objects.ods", mimeType: "application/octet-stream", buffer: await zip.generateAsync({ type: "nodebuffer" }) });
  await expect(page.locator('.grid-cell[data-row="1"][data-col="0"]')).toHaveCSS("background-color", "rgb(255, 136, 0)");
  await expect(page.locator('.grid-cell[data-row="0"][data-col="0"]')).not.toHaveCSS("background-color", "rgb(255, 136, 0)");
  const picture = page.locator(".grid-object img");
  await expect(picture).toBeVisible();
  expect(await picture.evaluate((node) => node.naturalWidth)).toBe(1);
  await expect(page.locator(".grid-object svg")).toContainText("Totals");
  // The chart has no table of its own, so its numbers come from the cells.
  await expect(page.locator(".grid-object svg rect").nth(1)).toBeAttached();
});

test("a file opened while the password is asked takes over", async ({ page }) => {
  const plain = workbookFile("open.xlsx", { Data: [["plain"]] });
  const locked = (name, password) => ({ ...plain, name, buffer: lockOffice(plain.buffer, password) });
  await page.setInputFiles("#fileInput", locked("first.xlsx", "one"));
  await expect(page.locator("#passwordLabel")).toContainText("first.xlsx");
  await page.setInputFiles("#fileInput", locked("second.xlsx", "two"));
  await expect(page.locator("#passwordLabel")).toContainText("second.xlsx");
  await page.locator("#passwordInput").fill("two");
  await page.keyboard.press("Enter");
  await expect(page.locator("#fileName")).toHaveText("second.xlsx");
  await page.setInputFiles("#fileInput", locked("third.xlsx", "three"));
  await expect(page.locator("#passwordLabel")).toContainText("third.xlsx");
  await page.setInputFiles("#fileInput", plain);
  await expect(page.locator("#fileName")).toHaveText("open.xlsx");
  await expect(page.locator("#passwordDialog")).toBeHidden();
});

test("ODS formatting and hidden rows arrive in the page", async ({ page }) => {
  const plain = workbookFile("x.xlsx", { Data: [["head", 1], ["hidden", 2], ["last", 3]] });
  const book = XLSX.read(plain.buffer);
  const zip = await JSZip.loadAsync(XLSX.write(book, { bookType: "ods", type: "buffer" }));
  let content = await zip.file("content.xml").async("string");
  const namespace = 'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"';
  if (!content.includes("xmlns:fo=")) content = content.replace("<office:document-content ", `<office:document-content ${namespace} `);
  content = content.replace("</office:automatic-styles>", `<style:style style:name="mine" style:family="table-cell">
    <style:table-cell-properties fo:background-color="#112233"/><style:text-properties fo:font-weight="bold"/></style:style></office:automatic-styles>`);
  let cell = 0;
  content = content.replace(/<table:table-cell /g, (tag) => (cell++ ? tag : `${tag}table:style-name="mine" `));
  let row = 0;
  content = content.replace(/<table:table-row/g, (tag) => (row++ === 1 ? `${tag} table:visibility="filter"` : tag));
  zip.file("content.xml", content);
  await page.setInputFiles("#fileInput", { ...plain, name: "styled.ods", buffer: await zip.generateAsync({ type: "nodebuffer" }) });
  const first = page.locator('.grid-cell[data-row="0"][data-col="0"]');
  await expect(first).toHaveCSS("background-color", "rgb(17, 34, 51)");
  await expect(first).toHaveCSS("font-weight", "700");
  await expect(page.locator('.grid-cell[data-row="2"][data-col="0"]')).toHaveText("last");
  await expect(page.locator('.grid-cell[data-row="1"]')).toHaveCount(0);
});

test("long text runs over empty cells and the cells below it take the click", async ({ page }) => {
  const long = "a title that is much longer than its own column can show at once";
  await page.setInputFiles("#fileInput", workbookFile("long.xlsx", { Data: [[long], [long, "stop"], ["x", "", "", "", "end"]] }));
  const width = (row) => page.locator(`.grid-cell[data-row="${row}"][data-col="0"]`).evaluate((cell) =>
    cell.querySelector(".cell-content").getBoundingClientRect().right - cell.getBoundingClientRect().right);
  await expect(page.locator("#fileName")).toHaveText("long.xlsx");
  expect(await width(0)).toBeGreaterThan(50);
  expect(await width(1)).toBeLessThanOrEqual(0);
  await page.locator('.grid-cell[data-row="0"][data-col="1"]').click({ position: { x: 5, y: 12 } });
  await expect(page.locator("#cellAddress")).toHaveText("B1");
});
