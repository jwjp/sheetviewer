import { expect, test } from "@playwright/test";
import { createRequire } from "node:module";
import { lockOffice } from "./locked-files.mjs";

const XLSX = createRequire(import.meta.url)("../docs/vendor/xlsx.full.min.js");
const address = `http://127.0.0.1:${Number(process.env.SHEETVIEW_TEST_PORT || 4391) + 1}/`;

function workbook(name, text) {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([[text]]), "Data");
  return { name, mimeType: "application/octet-stream", buffer: XLSX.write(book, { bookType: "xlsx", type: "buffer" }) };
}

test("the web version works without a connection, also for protected files", async ({ page, context }) => {
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  page.on("console", (message) => {
    if (/Content Security Policy/i.test(message.text())) errors.push(message.text());
  });
  await page.goto(`${address}ko/xlsx/`);
  await expect(page.locator("h1").first()).toHaveText("엑셀 파일(XLSX) 열기");
  await page.evaluate(() => navigator.serviceWorker.ready);
  await expect.poll(() => page.evaluate(() => Boolean(navigator.serviceWorker.controller))).toBe(true);
  await context.setOffline(true);
  await page.goto(`${address}cell/`);
  await expect(page.locator("h1").first()).toHaveText("Open HanCell files (.cell)");
  const file = workbook("plain.xlsx", "offline");
  await page.setInputFiles("#fileInput", { ...file, name: "locked.xlsx", buffer: lockOffice(file.buffer, "pw") });
  await page.locator("#passwordInput").fill("pw");
  await page.keyboard.press("Enter");
  await expect(page.locator(".selection-focus")).toHaveText("offline");
  await expect(page.locator(".guide")).toBeHidden();
  // An open file survives a change of the language.
  await page.click("#languageButton");
  await expect(page.locator("#calcButton")).toContainText("계산");
  await expect(page.locator("#fileName")).toHaveText("locked.xlsx");
  expect(errors).toEqual([]);
});

test("the first page follows the language of the reader", async ({ browser }) => {
  for (const [locale, path] of [["ko-KR", "ko/"], ["en-US", ""], ["fr-FR", ""]]) {
    const context = await browser.newContext({ locale });
    const page = await context.newPage();
    await page.goto(address);
    await expect(page).toHaveURL(address + path);
    // The button leads to the same page in the other language, and the choice is kept.
    const other = path ? "" : "ko/";
    await page.click("#languageButton");
    await expect(page).toHaveURL(address + other);
    await page.goto(address);
    await expect(page).toHaveURL(address + other);
    await context.close();
  }
});
