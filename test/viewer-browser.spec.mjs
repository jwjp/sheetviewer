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

test("open a workbook, search it, and freeze the selected cell", async ({ page }) => {
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto("/");
  await page.locator("#fileInput").setInputFiles(workbookFile());
  await expect(page.locator("#fileName")).toHaveText("sample.xlsx");
  await expect(page.locator(".grid-cell").filter({ hasText: "Alpha" })).toBeVisible();
  await page.locator("#searchInput").fill("FindMe");
  await expect(page.locator("#searchCount")).toHaveText("1/1");
  await expect(page.locator(".grid-cell.selected")).toContainText("FindMe");
  await page.locator("#freezeButton").click();
  await expect(page.locator("#freezeButton")).toHaveText("Unfreeze");
  await page.locator("#viewFilter").fill("Alpha");
  await expect(page.locator(".grid-cell").filter({ hasText: "FindMe" })).toHaveCount(0);
  await expect(page.locator(".grid-cell").filter({ hasText: "Alpha" })).toBeVisible();
  expect(errors).toEqual([]);
});
