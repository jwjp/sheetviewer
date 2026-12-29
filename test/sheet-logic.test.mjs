import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const logic = require("../docs/sheet-logic.js");
const XLSX = require("../docs/vendor/xlsx.full.min.js");

function element(name, attributes = {}, kids = []) {
  return {
    localName: name,
    children: kids,
    getAttribute(key) {
      return Object.prototype.hasOwnProperty.call(attributes, key) ? attributes[key] : null;
    },
  };
}

function xlsxAddress(ref) {
  const cleaned = ref.replace(/\$/g, "");
  if (!/^[A-Za-z]{1,3}[1-9][0-9]{0,6}(?::[A-Za-z]{1,3}[1-9][0-9]{0,6})?$/.test(cleaned))
    return null;
  try {
    if (cleaned.includes(":")) return XLSX.utils.decode_range(cleaned);
    const cell = XLSX.utils.decode_cell(cleaned);
    return { s: cell, e: cell };
  } catch {
    return null;
  }
}

test("column names match spreadsheet letters", () => {
  for (const index of [0, 25, 26, 701, 16383]) {
    assert.equal(logic.columnName(index), XLSX.utils.encode_col(index));
    assert.equal(`${logic.columnName(index)}1`, XLSX.utils.encode_cell({ c: index, r: 0 }));
  }
});

test("addresses match SheetJS for accepted refs", () => {
  const refs = ["A1", "$B$2", "a1", "AA10", "XFD1", "A1:C3", "b2:a1", "ZZ1048576", "A0", "Sheet1", ""];
  for (const ref of refs) {
    assert.deepEqual(logic.parseAddress(ref), xlsxAddress(ref), ref);
  }
});

test("sheet addresses keep quoted names and escaped quotes", () => {
  assert.deepEqual(logic.splitSheetAddress("Sheet1!B2"), { sheetName: "Sheet1", ref: "B2" });
  assert.deepEqual(logic.splitSheetAddress("'Q1 Results'!A1"), { sheetName: "Q1 Results", ref: "A1" });
  assert.deepEqual(logic.splitSheetAddress("'O''Brien'!C4"), { sheetName: "O'Brien", ref: "C4" });
  assert.equal(logic.splitSheetAddress("'Broken"), null);
  assert.equal(logic.formulaSheetName("Sheet1"), "Sheet1");
  assert.equal(logic.formulaSheetName("Q1 Results"), "'Q1 Results'");
  assert.equal(logic.formulaSheetName("O'Brien"), "'O''Brien'");
  assert.equal(logic.formulaSheetName("A1"), "'A1'");
});

test("copied cells become a spreadsheet table", () => {
  assert.equal(logic.rowsToTsv([["a", "b"], ["", "c"]]), "a\tb\r\n\tc");
  assert.equal(logic.tsvCell('say "hi"'), '"say ""hi"""');
  assert.equal(logic.tsvCell("a\tb"), '"a\tb"');
  assert.equal(logic.tsvCell("line\nbreak"), '"line\nbreak"');
  assert.equal(logic.tsvCell("plain"), "plain");
});

test("outline groups collapse detail rows and leave manual hides", () => {
  const levels = [0, 1, 1, 0];
  const groups = logic.buildGroups(levels, false);
  assert.deepEqual(groups, [{ summary: 0, start: 1, end: 2, level: 1 }]);
  const hidden = [false, true, true, false];
  assert.equal(logic.groupStartsCollapsed(groups[0], levels, hidden, null), true);
  assert.equal(logic.groupStartsCollapsed(groups[0], levels, [false, true, false, false], null), false);
  const covered = logic.coveredByCollapsed(4, groups, [true]);
  assert.deepEqual(covered, [false, true, true, false]);
  assert.deepEqual(
    logic.manualHiddenFlags([false, true, false, true], covered),
    [false, false, false, true],
  );
});

test("filter sentences name the kept values", () => {
  const range = { s: { r: 0, c: 0 }, e: { r: 5, c: 1 } };
  const sheet = { A1: { v: "Name" }, B1: { v: "Amount" } };
  const values = element("autoFilter", {}, [
    element("filterColumn", { colId: "0" }, [
      element("filters", {}, [element("filter", { val: "Keep" })]),
    ]),
  ]);
  assert.equal(logic.describeFilter(sheet, values, range), "Name is Keep");

  const many = element("autoFilter", {}, [
    element("filterColumn", { colId: "0" }, [
      element("filters", { blank: "1" }, [
        element("filter", { val: "Keep" }),
        element("filter", { val: "Drop" }),
        element("filter", { val: "Hold" }),
        element("filter", { val: "Wait" }),
      ]),
    ]),
  ]);
  assert.equal(logic.describeFilter(sheet, many, range), "Name is blank, Keep, Drop, or 2 more");
  assert.equal(logic.describeFilter(sheet, many, range, "ko"), "Name: 빈 칸, Keep, Drop 외 2개");

  const custom = element("autoFilter", {}, [
    element("filterColumn", { colId: "1" }, [
      element("customFilters", { and: "1" }, [
        element("customFilter", { operator: "greaterThan", val: "10" }),
        element("customFilter", { operator: "lessThan", val: "20" }),
      ]),
    ]),
  ]);
  assert.equal(logic.describeFilter(sheet, custom, range), "Amount is greater than 10 and is less than 20");
  assert.equal(logic.describeFilter(sheet, custom, range, "ko"), "Amount: 10 초과 그리고 20 미만");

  const top = element("autoFilter", {}, [
    element("filterColumn", { colId: "1" }, [
      element("top10", { val: "10", percent: "1" }),
    ]),
  ]);
  assert.equal(logic.describeFilter(sheet, top, range), "Amount is the top 10%");

  const month = element("autoFilter", {}, [
    element("filterColumn", { colId: "0" }, [
      element("dynamicFilter", { type: "M1" }),
    ]),
  ]);
  assert.equal(logic.describeFilter(sheet, month, range), "Name is January");
  assert.equal(logic.describeFilter(sheet, month, range, "ko"), "Name: 1월");
});

test("pivot ranges keep a single cell or a rectangle", () => {
  assert.equal(logic.pivotRange(" $a$1:$b$2 "), "A1:B2");
  assert.equal(logic.pivotRange("C10"), "C10");
  assert.equal(logic.pivotRange("not a range"), "");
  assert.equal(logic.pivotRange(""), "");
  assert.equal(logic.pivotRange(null), "");
});
