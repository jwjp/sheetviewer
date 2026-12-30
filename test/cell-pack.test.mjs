// The quick ways to read and hand over cells must give exactly what SheetJS gives.
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const CellPack = require("../docs/cell-pack.js");
const XlsCells = require("../docs/xls-cells.js");
const { readLongXls } = require("../docs/binary-sheet.js");

const OPTIONS = { type: "array", cellFormula: true, cellText: true, cellComments: true, cellHTML: false, cellStyles: true };
const cellsOf = (sheet) => Object.entries(sheet).filter(([key]) => key[0] !== "!");

test("packed cells come back as they were, in the same order", async () => {
  const sheet = { "!ref": "A1:D900", "!merges": [{ s: { r: 0, c: 0 }, e: { r: 0, c: 1 } }] };
  const fill = { patternType: "solid", fgColor: { rgb: "FF0000" } };
  for (let r = 1; r <= 900; r += 1) {
    sheet[`A${r}`] = { t: "n", v: r / 3, w: (r / 3).toFixed(2), z: "0.00", s: fill };
    sheet[`B${r}`] = { t: "s", v: `글 ${r}`, w: `글 ${r}`, r: `<t>글 ${r}</t>` };
    sheet[`AB${r}`] = { t: "n", v: r, f: `A${r}*3`, w: String(r) };
  }
  sheet.A3 = { t: "b", v: true, w: "TRUE" };
  sheet.B4 = { t: "s", v: "a\u0000b", w: "a\u0000b" };
  sheet.B5 = { t: "n", v: 1, w: "1", c: [{ a: "me", t: "note" }] };
  sheet.B6 = { t: "s", v: "", w: "" };
  sheet.B7 = { t: "e", v: 7, w: "#DIV/0!", F: "B7:B8", f: "1/0" };
  sheet.B8 = { t: "z" };
  sheet.B9 = { t: "n", v: -0, w: "0" };
  const expected = structuredClone(sheet);
  const workbook = { SheetNames: ["S"], Sheets: { S: sheet } };
  const lists = CellPack.pack(workbook);
  assert.ok(workbook.Sheets.S["!pack"] && lists.length > 0);
  const handed = structuredClone(workbook, { transfer: lists });
  await CellPack.unpack(handed);
  assert.deepEqual(handed.Sheets.S, expected);
  assert.deepEqual(cellsOf(handed.Sheets.S).map(([key]) => key), cellsOf(expected).map(([key]) => key));
});

test("a small sheet is handed over as it is", () => {
  const workbook = { SheetNames: ["S"], Sheets: { S: { "!ref": "A1", A1: { t: "n", v: 1 } } } };
  assert.deepEqual(CellPack.pack(workbook), []);
  assert.equal(workbook.Sheets.S["!pack"], undefined);
});

function xlsFile() {
  const rows = Array.from({ length: 60 }, (_, r) => [r, r / 7, -r * 1000, `글 ${r % 5}`, r % 2 === 0, null, r > 20 ? 1e10 + r : "x"]);
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet.B3.z = "0.00%";
  sheet.C4.z = "yyyy-mm-dd";
  sheet.C4.v = 45000;
  sheet.D5.l = { Target: "https://example.com/" };
  sheet.A6.c = [{ a: "me", t: "note" }];
  sheet.A7.f = "A6+1";
  sheet["!merges"] = [XLSX.utils.decode_range("A10:B11")];
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, "One");
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([["b", 2]]), "Two");
  return new Uint8Array(XLSX.write(book, { type: "array", bookType: "biff8" }));
}

test("cells of an XLS file that are read ahead equal those that SheetJS reads", async () => {
  const file = xlsFile();
  const ahead = readLongXls(file, OPTIONS, 0);
  assert.ok(ahead, "the quick way is taken");
  await CellPack.unpack(ahead);
  const whole = XLSX.read(file, OPTIONS);
  assert.deepEqual(ahead.SheetNames, whole.SheetNames);
  for (const name of whole.SheetNames) {
    assert.deepEqual(JSON.parse(JSON.stringify(ahead.Sheets[name])), JSON.parse(JSON.stringify(whole.Sheets[name])));
    assert.deepEqual(cellsOf(ahead.Sheets[name]).map(([key]) => key), cellsOf(whole.Sheets[name]).map(([key]) => key));
  }
});

test("the parts of an XLS file are found, and broken files are left to SheetJS", () => {
  const file = xlsFile();
  const parts = XlsCells.streams(file);
  const container = XLSX.CFB.read(file, { type: "array" });
  assert.deepEqual(Buffer.from(parts.get("Workbook")), Buffer.from(XLSX.CFB.find(container, "/Workbook").content));
  const attempt = (bytes) => {
    try {
      return readLongXls(bytes, OPTIONS, 0);
    } catch {
      return null;
    }
  };
  assert.equal(attempt(file.slice(0, 1000)), null);
  assert.equal(attempt(new Uint8Array(4096)), null);
  // A password record after the first record makes the rest unreadable.
  const content = Uint8Array.from(parts.get("Workbook"));
  const first = 4 + content[2] + content[3] * 256;
  assert.equal(XlsCells.split(new Uint8Array([...content.slice(0, first), 0x2f, 0, 2, 0, 0, 0, ...content.slice(first)])), null);
});
