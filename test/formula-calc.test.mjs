import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const logic = require("../docs/sheet-logic.js");
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const calc = require("../docs/formula-calc.js");

function engine(workbook) {
  return calc.create(workbook, {
    maxRows: 100000,
    maxCols: 1024,
    columnName: logic.columnName,
    decodeRange: (ref) => XLSX.utils.decode_range(ref),
  });
}

test("session calculation uses stored inputs and leaves saved values unchanged", () => {
  const data = {
    "!ref": "A1:C3",
    A1: { t: "n", v: 2 },
    A2: { t: "n", v: 3 },
    B1: { t: "n", v: 10, f: "A1+A2" },
    C1: { t: "n", v: 0, f: "B1*2" },
    C2: { t: "n", v: 9, f: "SUM(Other!A1:A2)" },
    C3: { t: "s", v: "saved", f: "IF(A1>1,\"yes\",\"no\")" },
  };
  const other = { "!ref": "A1:A2", A1: { t: "n", v: 4 }, A2: { t: "n", v: 6 } };
  const workbook = { SheetNames: ["Data", "Other"], Sheets: { Data: data, Other: other } };
  const session = engine(workbook);
  assert.equal(session.text("Data", 0, 1), "5");
  assert.equal(session.text("Data", 0, 2), "10");
  assert.equal(session.text("Data", 1, 2), "10");
  assert.equal(session.text("Data", 2, 2), "yes");
  assert.equal(session.number("Data", 0, 1), 5);
  assert.equal(session.text("Data", 0, 0), null);
  assert.equal(data.B1.v, 10);
  assert.equal(data.A1.v, 2);
});

test("a formula the engine cannot calculate keeps its saved value", () => {
  const sheet = {
    "!ref": "A1:B2",
    A1: { t: "n", v: 1, f: "B1" },
    B1: { t: "n", v: 4, f: "A1" },
    A2: { t: "n", v: 7, f: "NOT_A_REAL_FUNCTION(A1)" },
  };
  const session = engine({ SheetNames: ["Sheet1"], Sheets: { Sheet1: sheet } });
  assert.equal(session.text("Sheet1", 0, 0), null);
  assert.equal(session.text("Sheet1", 0, 1), null);
  assert.equal(session.text("Sheet1", 1, 0), null);
  assert.equal(session.fallbackCount() > 0, true);
  assert.equal(sheet.A1.v, 1);
  assert.equal(sheet.A2.v, 7);
});
