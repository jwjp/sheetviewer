import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const logic = require("../docs/sheet-logic.js");
const csv = require("../docs/csv-text.js");
const search = require("../docs/search-index.js");
const grid = require("../docs/grid-metrics.js");
const pages = require("../docs/print-pages.js");
const session = require("../docs/session-store.js");
const ooxml = require("../docs/ooxml.js");

function memoryStorage() {
  const values = new Map();
  return {
    getItem: (key) => values.get(key) ?? null,
    setItem: (key, value) => values.set(key, String(value)),
  };
}

test("view filter hides rows that do not contain the text", () => {
  const rows = [
    ["Alpha", "One"],
    ["Beta", "Two"],
    ["alpha extra", ""],
  ];
  const hidden = logic.viewHiddenRows(3, 2, " ALPHA ", (r, c) => rows[r][c]);
  assert.deepEqual(hidden, [false, true, false]);
  assert.deepEqual(logic.viewHiddenRows(3, 2, "   ", () => "x"), []);
  assert.deepEqual(logic.viewHiddenRows(1, 1, "missing", () => ""), [true]);
});

test("csv chunks stream lines and skip a trailing blank tail", () => {
  const gridText = [
    ["a", "b,c"],
    ["", ""],
    ["d", ""],
    ["", ""],
  ];
  const chunks = [...csv.csvChunks({
    rowLimit: 4,
    colLimit: 2,
    hiddenCol: (c) => c === 1 && false,
    cellAt: (r, c) => gridText[r][c],
    rowsPerChunk: 2,
  })];
  assert.equal(chunks[0].startsWith("\uFEFF"), true);
  assert.equal(chunks.join(""), "\uFEFFa,\"b,c\"\r\n\r\nd\r\n");
  const hidden = [...csv.csvChunks({
    rowLimit: 2,
    colLimit: 2,
    hiddenRow: (r) => r === 0,
    hiddenCol: (c) => c === 0,
    cellAt: () => "z",
    rowsPerChunk: 10,
  })];
  assert.equal(hidden.join(""), "\uFEFFz\r\n");
});

test("search index covers text grids and stored formulas", async () => {
  const pauses = [];
  const text = await search.build(
    {
      "!text": {
        storedValues: 3,
        rows: [["Keep", ""], ["", "Find"], [""]],
      },
    },
    {
      maxRows: 10,
      maxCols: 4,
      columnName: (index) => "ABCDEF"[index],
      yieldEvery: 2,
      yield: () => pauses.push(pauses.length),
    },
  );
  assert.equal(text.length, 2);
  assert.equal(text[0].address, "A1");
  assert.equal(text[1].valueFold, "find");
  assert.deepEqual(pauses, [0]);
  assert.equal(
    await search.build({ "!text": { storedValues: 11, rows: [] } }, { maxRows: 10 }),
    null,
  );

  const cells = await search.build(
    {
      "!ref": "A1:B1",
      A1: { t: "n", v: 3 },
      B2: { f: "A1+1" },
    },
    {
      maxRows: 2,
      maxCols: 1,
      columnName: () => "A",
      cellText: (cell) => (cell?.v == null ? "" : String(cell.v)),
      formulaText: (cell) => (cell?.f ? `=${cell.f}` : ""),
      decodeCell: (address) => ({ r: address === "A1" ? 0 : 9, c: 0 }),
    },
  );
  assert.deepEqual(
    cells.map((entry) => entry.address),
    ["A1"],
  );
  assert.equal(cells[0].formula, "");
});

test("grid metrics find a column window around the frozen columns", () => {
  const offsets = [0, 10, 20, 40, 60, 80];
  assert.equal(grid.indexAtOffset(offsets, 5, 0), 0);
  assert.equal(grid.indexAtOffset(offsets, 5, 20), 2);
  assert.equal(grid.indexAtOffset(offsets, 5, 79), 4);
  const window = grid.columnWindow({
    scrollLeft: 20,
    viewWidth: 20,
    count: 5,
    freezeStart: 0,
    freezeCount: 1,
    overscan: 1,
    offsets,
  });
  assert.equal(window.frozenEnd, 1);
  assert.equal(window.first, 1);
  assert.equal(window.last, 5);
});

test("print plan pages the visible used range and stops at the page cap", () => {
  const planned = pages.plan({
    rowCount: 3,
    colCount: 3,
    hiddenRow: (row) => row === 1,
    hiddenCol: (col) => col === 0,
    rowsPerPage: 1,
    colsPerPage: 1,
    maxPages: 3,
  });
  assert.equal(planned.rowCount, 2);
  assert.equal(planned.colCount, 2);
  assert.equal(planned.truncated, true);
  assert.equal(planned.pages.length, 3);
  assert.deepEqual(planned.pages[0], { rows: [0], cols: [1] });
  assert.deepEqual(planned.pages[2], { rows: [2], cols: [1] });
  const empty = pages.plan({
    rowCount: 1,
    colCount: 1,
    hiddenRow: () => true,
    hiddenCol: () => false,
  });
  assert.deepEqual(empty.pages, []);
});

test("session store recalls the latest view and keeps eight files", () => {
  const store = session.create(memoryStorage(), "sheetview.view.v1", 8);
  const first = { name: "a.csv", size: 4, lastModified: 1 };
  store.remember(first, { sheet: "Data", zoom: 1.25, viewQuery: "open", path: "C:\\a.csv" });
  store.remember(first, { zoom: 1.5 });
  const recalled = store.recall(first);
  assert.equal(recalled.sheet, "Data");
  assert.equal(recalled.zoom, 1.5);
  assert.equal(recalled.viewQuery, "open");
  assert.equal(recalled.path, "C:\\a.csv");
  for (let index = 0; index < 10; index += 1) {
    store.remember({ name: `f${index}.csv`, size: index, lastModified: index }, { sheet: "Sheet1" });
  }
  const names = store.list().map((entry) => entry.name);
  assert.equal(names.length, 8);
  assert.equal(names[0], "f9.csv");
  assert.equal(names.includes("a.csv"), false);
  assert.equal(store.remember({ size: 1 }), null);
});

test("ooxml paths resolve inside the package", () => {
  assert.equal(ooxml.resolve("xl/workbook.xml", "worksheets/sheet1.xml"), "xl/worksheets/sheet1.xml");
  assert.equal(ooxml.resolve("xl/worksheets/sheet1.xml", "../drawings/drawing1.xml"), "xl/drawings/drawing1.xml");
  assert.equal(ooxml.resolve("xl/workbook.xml", "/xl/sharedStrings.xml"), "xl/sharedStrings.xml");
  assert.equal(ooxml.resolve("xl/workbook.xml", "https://example.com/a"), null);
});

test("a tall sheet maps onto a shorter scroll area and back", () => {
  const total = 68000034;
  const view = 600;
  const scale = grid.scrollScale(total, view, 8000000);
  assert.equal(scale.height, 8000000);
  assert.equal(scale.toContent(0), 0);
  assert.equal(scale.toContent(8000000 - view), total - view);
  let previous = -1;
  for (let y = 0; y <= 8000000 - view; y += 9973) {
    const content = scale.toContent(y);
    assert.ok(content > previous);
    assert.ok(Math.abs(scale.toScroll(content) - y) < 0.01);
    previous = content;
  }
  const short = grid.scrollScale(5000, view, 8000000);
  assert.equal(short.scaled, false);
  assert.equal(short.height, 5000);
  assert.equal(short.toContent(123), 123);
});

test("a file from the desktop app is recognised by its path", () => {
  const memory = new Map();
  const views = session.create({
    getItem: (key) => memory.get(key) ?? null,
    setItem: (key, value) => memory.set(key, value),
  });
  const opened = (lastModified) => ({
    name: "book.xlsx", size: 10, lastModified, sheetviewPath: "C:\\book.xlsx",
  });
  views.remember(opened(1), { sheet: "Two", zoom: 1.5, path: "C:\\book.xlsx" });
  views.remember(opened(2), { sheet: "Three", zoom: 1.5, path: "C:\\book.xlsx" });
  assert.equal(views.list().length, 1);
  assert.equal(views.recall(opened(3)).sheet, "Three");
  views.clear();
  assert.deepEqual(views.list(), []);
  const full = session.create({
    getItem: () => null,
    setItem: () => { throw new Error("quota"); },
  });
  assert.doesNotThrow(() => full.remember(opened(1), {}));
});
