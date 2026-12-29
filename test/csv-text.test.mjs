import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const csvText = require("../docs/csv-text.js");
const { openReader, parseDelimited, textMatches } = csvText;

function sheetCells(text, delimiter) {
  const workbook = XLSX.read(text, { type: "string", raw: true, FS: delimiter });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const range = XLSX.utils.decode_range(sheet["!ref"]);
  const cells = {};
  for (let r = range.s.r; r <= range.e.r; r += 1) {
    for (let c = range.s.c; c <= range.e.c; c += 1) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (cell) cells[`${r},${c}`] = String(cell.v);
    }
  }
  return {
    rows: range.e.r + 1,
    cols: range.e.c + 1,
    cells,
  };
}

function parsedCells(parsed) {
  const cells = {};
  parsed.rows.forEach((row, r) => {
    row.forEach((value, c) => {
      if (value !== "") cells[`${r},${c}`] = value;
    });
  });
  return cells;
}

function readInChunks(text, delimiter, budget, options) {
  const reader = openReader(text, delimiter, options);
  while (!reader.read(budget).done) {
    // Keep parsing in the same steps the viewer uses.
  }
  return reader.result();
}

test("delimited text matches the raw SheetJS cells", () => {
  const samples = [
    "a,b\n1,2\n",
    "1.5,\"x\"\n\"hello, world\",003\n",
    "\"a\"\"b\"\nline\n",
    "a,\"b\nc\",d\n",
    "1, 2 ,3\n",
    "=1+2,2020-01-02\n",
    "1e2,1,000\n",
    "",
    " ",
    "a",
    "a\r\nb",
    "a\rb",
    "\"a\r\nb\"\r\nc",
    "a,b,\n",
    "a,,b\n",
    "\"\"\n",
    "a,\"b\"\"c\"",
    "\n",
    "\n\n",
    "a\"b,c\n",
  ];
  for (const text of samples) {
    const parsed = parseDelimited(text, ",");
    const sheet = sheetCells(text, ",");
    assert.deepEqual(parsedCells(parsed), sheet.cells, JSON.stringify(text));
    assert.equal(parsed.totalRows, sheet.rows, JSON.stringify(text));
    assert.equal(parsed.cols, sheet.cols, JSON.stringify(text));
    assert.deepEqual(readInChunks(text, ",", 1), parsed);
  }
});

test("tab-separated text keeps the tab delimiter", () => {
  const text = "a\tb\n1\t2\n";
  const parsed = parseDelimited(text, "\t");
  assert.deepEqual(parsedCells(parsed), sheetCells(text, "\t").cells);
});

test("text rows and columns stop at the view cap and keep the true size", () => {
  const text = "a,b,c,d\n1,2,3,4\n5,6,7,8\n";
  const parsed = parseDelimited(text, ",", { maxRows: 2, maxCols: 2 });
  assert.deepEqual(parsed.rows, [["a", "b"], ["1", "2"]]);
  assert.equal(parsed.totalRows, 3);
  assert.equal(parsed.cols, 4);
  assert.equal(parsed.truncatedRows, true);
  assert.equal(parsed.truncatedCols, true);
  assert.equal(parsed.storedValues, 4);
});

test("text search lists cells in order and stops at the match cap", () => {
  const parsed = parseDelimited("Alpha,beta\nbeta,ALPHA\nnope\n", ",");
  const found = textMatches(parsed.rows, "alpha", { matchCase: false, wholeCell: false, limit: 10 });
  assert.deepEqual(found.matches, [{ r: 0, c: 0 }, { r: 1, c: 1 }]);
  assert.equal(found.truncated, false);
  const whole = textMatches(parsed.rows, "alpha", { matchCase: false, wholeCell: true, limit: 10 });
  assert.deepEqual(whole.matches, [{ r: 0, c: 0 }, { r: 1, c: 1 }]);
  const exact = textMatches(parsed.rows, "Alpha", { matchCase: true, wholeCell: true, limit: 10 });
  assert.deepEqual(exact.matches, [{ r: 0, c: 0 }]);
  const capped = textMatches(parsed.rows, "a", { matchCase: false, limit: 1 });
  assert.equal(capped.matches.length, 1);
  assert.equal(capped.truncated, true);
});

test("text without a byte order mark, a separator line, and a chosen encoding are read", () => {
  const utf16 = new Uint8Array(Buffer.from("name,qty\r\na,1\r\n", "utf16le"));
  assert.equal(csvText.decodeCsv(utf16.buffer), "name,qty\r\na,1\r\n");
  const hinted = csvText.prepareText(new TextEncoder().encode("sep=;\r\na,b;c\r\n").buffer, "csv");
  assert.deepEqual(hinted, { text: "a,b;c\r\n", delimiter: ";" });
  const latin = new Uint8Array([0x63, 0x61, 0x66, 0xe9]).buffer;
  assert.equal(csvText.prepareText(latin, "csv", { encoding: "windows-1252" }).text, "café");
  const chosen = csvText.prepareText(new TextEncoder().encode("a,b|c").buffer, "csv", { delimiter: "|" });
  assert.equal(chosen.delimiter, "|");
});

test("only plain numbers count toward statistics", () => {
  for (const [text, number] of [["12", 12], [" -1,234.5 ", -1234.5], ["1e3", 1000], [".5", 0.5], ["+7", 7]])
    assert.equal(csvText.numericText(text), number, text);
  for (const text of ["", "-", ".", "1,23", "2026-12-29", "12 kg", "0x10", "Infinity", "e5"])
    assert.equal(csvText.numericText(text), null, text);
});
