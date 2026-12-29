import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { DOMParser } from "@xmldom/xmldom";
import test from "node:test";

const require = createRequire(import.meta.url);
const logic = require("../docs/sheet-logic.js");
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const calc = require("../docs/formula-calc.js");
const CellRules = require("../docs/cell-rules.js");
const { rulesOf, conditionOf, formulaOf } = require("../docs/ods-parts.js");

/** What the rules make of the numbers in column A, as the addresses that change. */
function apply(values, rules) {
  const sheet = { "!ref": `A1:A${values.length}` };
  values.forEach((v, index) => {
    if (v != null) sheet[`A${index + 1}`] = { t: typeof v === "number" ? "n" : "s", v };
  });
  const at = CellRules.create({
    rules: rules.map((rule, index) => ({ priority: index + 1, ranges: [{ s: { r: 0, c: 0 }, e: { r: values.length - 1, c: 0 } }], ...rule })),
    sheet: "S",
    calc: calc.create({ SheetNames: ["S"], Sheets: { S: sheet } }, {
      maxRows: 1000, maxCols: 100, columnName: logic.columnName, saved: true,
      decodeRange: (ref) => XLSX.utils.decode_range(ref), format: (pattern, value) => XLSX.SSF.format(pattern, value),
    }),
    eachValue: (visit) => values.forEach((value, r) => value != null && visit(r, 0, value)),
  });
  return values.map((_, r) => at(r, 0));
}
const style = { color: "#ff0000" };
const hits = (values, rule) => apply(values, [{ style, ...rule }]).flatMap((change, index) => (change ? [index + 1] : []));

test("conditions choose the cells that they describe", () => {
  const values = [1, 2, 3, 4, 5, 5, null, "text"];
  assert.deepEqual(hits(values, { type: "cellIs", operator: "between", formulas: ["4", "2"] }), [2, 3, 4]);
  assert.deepEqual(hits(values, { type: "expression", formulas: ["AND(ISNUMBER(A1),MOD(A1,2)=0)"] }), [2, 4]);
  assert.deepEqual(hits(values, { type: "expression", formulas: ["A1>$A$4"] }), [5, 6, 8]);
  assert.deepEqual(hits(values, { type: "expression", formulas: ["NOT_KNOWN(A1)"] }), []);
  assert.deepEqual(hits(values, { type: "top10", rank: 2 }), [5, 6]);
  assert.deepEqual(hits(values, { type: "top10", rank: 1, bottom: true }), [1]);
  assert.deepEqual(hits(values, { type: "aboveAverage" }), [4, 5, 6]);
  assert.deepEqual(hits(values, { type: "duplicateValues" }), [5, 6]);
  assert.deepEqual(hits(values, { type: "containsText", text: "EX" }), [8]);
  assert.deepEqual(hits(values, { type: "containsBlanks" }), [7]);
});

test("the first rule wins, and a rule can end the search", () => {
  const all = { type: "notContainsBlanks" };
  const [first] = apply([1], [{ ...all, style: { color: "#111111" } }, { ...all, style: { color: "#222222", fontWeight: "700" } }]);
  assert.deepEqual(first, { color: "#111111", fontWeight: "700" });
  const [stopped] = apply([1], [{ ...all, style, stopIfTrue: true }, { ...all, style: { fontWeight: "700" } }]);
  assert.deepEqual(stopped, style);
});

test("scales, bars, and icons follow their limits", () => {
  const limits = [{ type: "min" }, { type: "max" }];
  const scale = apply([0, 5, 10], [{ type: "colorScale", limits, colors: ["#000000", "#ffffff"] }]);
  assert.deepEqual(scale.map((change) => change.backgroundColor), ["#000000", "#808080", "#ffffff"]);
  const bars = apply([-10, 10], [{ type: "dataBar", limits, bar: { color: "#0000ff", negative: "#ff0000", axis: true, onlyBar: true } }]);
  assert.match(bars[0].backgroundBar, /#ff000088 0% 50%/);
  assert.match(bars[1].backgroundBar, /#0000ff88 50% 100%/);
  assert.equal(bars[1].hideValue, true);
  const thirds = [{ type: "percent", value: "0" }, { type: "percent", value: "33" }, { type: "percent", value: "67" }];
  const icons = apply([0, 50, 100], [{ type: "iconSet", limits: thirds, icons: { set: "3Arrows" } }]);
  assert.deepEqual(icons.map((change) => change.icon), ["▼", "▶", "▲"]);
});

test("conditions of ODS files are read in every way they are written", () => {
  assert.equal(formulaOf(`of:=SUM([.A1:.B2];['My ''x'''.$C$3])&";[.A1]"`), `SUM(A1:B2,'My ''x'''!$C$3)&";[.A1]"`);
  assert.deepEqual(conditionOf("cell-content()>=1"), { type: "cellIs", operator: "greaterThanOrEqual", formulas: ["1"] });
  assert.deepEqual(conditionOf("cell-content-is-not-between(-2,MAX(1,4))"), { type: "cellIs", operator: "notBetween", formulas: ["-2", "MAX(1,4)"] });
  assert.deepEqual(conditionOf("is-true-formula(SUM([.E1:.E3]))"), { type: "expression", formulas: ["SUM(E1:E3)"] });
  assert.deepEqual(conditionOf(`contains-text("a ""b""")`), { type: "containsText", text: 'a "b"' });
  assert.deepEqual(conditionOf("bottom-percent(15)"), { type: "top10", rank: 15, bottom: true, percent: true });
  assert.deepEqual(conditionOf("above-equal-average("), { type: "aboveAverage", below: false, orEqual: true, deviations: 0 });
  assert.equal(conditionOf("something-else(1)"), null);

  const table = new DOMParser().parseFromString(`<table:table xmlns:table="t" xmlns:calcext="c"><calcext:conditional-formats>
    <calcext:conditional-format calcext:target-range-address="S.A1:S.A3 S.C1:S.C1">
      <calcext:condition calcext:apply-style-name="Red" calcext:value="&gt;[.B1]" calcext:base-cell-address="S.A1"/></calcext:conditional-format>
    <calcext:conditional-format calcext:target-range-address="S.A1:S.A3"><calcext:color-scale>
      <calcext:color-scale-entry calcext:value="0" calcext:type="minimum" calcext:color="#ff0000"/>
      <calcext:color-scale-entry calcext:value="=2*[.B1]" calcext:type="formula" calcext:color="#0000ff"/></calcext:color-scale></calcext:conditional-format>
  </calcext:conditional-formats></table:table>`, "application/xml").documentElement;
  const [first, second] = rulesOf(table, (name) => ({ color: name }), []);
  assert.deepEqual(first.ranges, [{ s: { r: 0, c: 0 }, e: { r: 2, c: 0 } }, { s: { r: 0, c: 2 }, e: { r: 0, c: 2 } }]);
  assert.deepEqual([first.operator, first.formulas, first.style, first.stopIfTrue], ["greaterThan", ["B1"], { color: "Red" }, false]);
  assert.deepEqual(second.limits.map(({ type, value }) => [type, value]), [["min", "0"], ["formula", "2*B1"]]);
  assert.deepEqual(second.colors, ["#ff0000", "#0000ff"]);
});
