import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createRequire } from "node:module";
import { expect, test } from "@playwright/test";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");

function workbookFile() {
  const sheet = XLSX.utils.aoa_to_sheet([
    ["Alpha", "Left"],
    ["Beta", "FindMe"],
  ]);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "Sheet1");
  const directory = mkdtempSync(join(tmpdir(), "sheetview-browser-"));
  const path = join(directory, "sample.xlsx");
  writeFileSync(path, XLSX.write(workbook, { bookType: "xlsx", type: "buffer" }));
  return path;
}

function formulaFile() {
  const sheet = XLSX.utils.aoa_to_sheet([
    [2, 99],
    [3, ""],
  ]);
  sheet.B1.f = "A1+A2";
  sheet.B1.v = 99;
  sheet.B1.t = "n";
  sheet.B1.w = "99";
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "Sheet1");
  const directory = mkdtempSync(join(tmpdir(), "sheetview-browser-"));
  const path = join(directory, "formula.xlsx");
  writeFileSync(path, XLSX.write(workbook, { bookType: "xlsx", type: "buffer" }));
  return path;
}

test("open a workbook, search it, and freeze the selected cell", async ({ page }) => {
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  page.on("console", (message) => message.type() === "error" && console.log(message.text()));
  await page.goto("/");
  await expect(page.locator("html")).toHaveAttribute("lang", "ko");
  await expect(page.locator("#languageButton")).toHaveText("English");
  await page.locator("#fileInput").setInputFiles(workbookFile());
  await expect(page.locator("#fileName")).toHaveText("sample.xlsx");
  await expect(page.locator(".grid-cell").filter({ hasText: "Alpha" })).toBeVisible();
  await page.locator("#searchInput").fill("FindMe");
  await expect(page.locator("#searchCount")).toHaveText("1/1");
  await expect(page.locator(".grid-cell.selected")).toContainText("FindMe");
  await page.locator("#freezeButton").click();
  await expect(page.locator("#freezeButton")).toHaveText("고정 해제");
  await page.locator("#languageButton").click();
  await expect(page.locator("html")).toHaveAttribute("lang", "en");
  await expect(page.locator("#freezeButton")).toHaveText("Unfreeze");
  await expect(page.locator("#languageButton")).toHaveText("한국어");
  await page.locator("#viewFilter").fill("Alpha");
  await expect(page.locator(".grid-cell").filter({ hasText: "FindMe" })).toHaveCount(0);
  await expect(page.locator(".grid-cell").filter({ hasText: "Alpha" })).toBeVisible();
  await page.locator("#calcButton").click();
  await expect(page.locator("#toast")).toContainText("no stored formulas");
  expect(errors).toEqual([]);
});

test("calculate a stored formula without changing the saved value", async ({ page }) => {
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  page.on("console", (message) => message.type() === "error" && console.log(message.text()));
  await page.goto("/");
  await page.locator("#fileInput").setInputFiles(formulaFile());
  await expect(page.locator(".grid-cell").filter({ hasText: "99" })).toBeVisible();
  await page.locator("#calcButton").click();
  await expect(page.locator("#calcButton")).toHaveText("저장값");
  await expect(page.locator(".grid-cell").filter({ hasText: "5" })).toBeVisible();
  await expect(page.locator(".grid-cell").filter({ hasText: "99" })).toHaveCount(0);
  await page.locator("#searchInput").fill("5");
  await expect(page.locator("#searchCount")).toHaveText("1/1");
  await page.locator("#formulaButton").click();
  await expect(page.locator(".grid-cell").filter({ hasText: "=A1+A2" })).toBeVisible();
  await page.locator("#formulaButton").click();
  await expect(page.locator(".grid-cell").filter({ hasText: "5" })).toBeVisible();
  await page.locator("#calcButton").click();
  await expect(page.locator(".grid-cell").filter({ hasText: "99" })).toBeVisible();
  expect(errors).toEqual([]);
});
