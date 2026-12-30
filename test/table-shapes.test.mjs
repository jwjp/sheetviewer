import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";
import { CellObjects, CellStyles, data } from "./load-scripts.mjs";

const require = createRequire(import.meta.url);
const TableStyles = require("../docs/table-styles.js");
const ShapeView = require("../docs/shape-view.js");
const ChartView = require("../docs/chart-view.js");
const Ooxml = require("../docs/ooxml.js");

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';

function workbook(sheet, more = {}, edit = (text) => text) {
  const parts = {
    "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${DOC}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships ${RELS}><Relationship Id="r1" Type="${DOC}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${MAIN}" xmlns:r="${DOC}">${sheet}</worksheet>`,
    "xl/styles.xml": `<styleSheet xmlns="${MAIN}"><fonts><font/><font><b/></font></fonts><fills><fill/></fills><borders><border/></borders><cellXfs><xf/><xf fontId="1"/></cellXfs>
      <dxfs><dxf><font><b/></font><border><top style="thin"><color rgb="FF00FF00"/></top><horizontal style="thin"><color rgb="FF0000FF"/></horizontal></border></dxf></dxfs>
      <tableStyles><tableStyle name="Mine"><tableStyleElement type="wholeTable" dxfId="0"/></tableStyle></tableStyles></styleSheet>`,
    ...more,
  };
  const files = Object.fromEntries(Object.entries(parts).map(([path, text]) => [path, { content: new TextEncoder().encode(edit(text)) }]));
  return { SheetNames: ["S"], Sheets: { S: {} }, files };
}

test("built-in table styles color the header, the bands, and the totals", () => {
  const look = TableStyles.builtIn("TableStyleMedium2", []);
  const table = { r1: 0, c1: 0, r2: 4, c2: 1, header: 1, totals: 1, rowStripes: true, look };
  const at = (r, c) => TableStyles.at(table, r, c);
  assert.deepEqual([at(0, 0).backgroundColor, at(0, 0).color], ["#4472C4", "#FFFFFF"]);
  assert.equal(at(1, 0).backgroundColor, "#dae3f3");
  assert.equal(at(2, 0).backgroundColor, undefined);
  assert.match(at(4, 1).borderTop, /double/);
  assert.equal(at(5, 0), null);
  // A cell keeps its own color, but not the one that every cell has.
  assert.equal(TableStyles.under({ color: "#111111" }, { color: "#111111" }, at(0, 0)).color, "#FFFFFF");
  assert.equal(TableStyles.under({ color: "#ff0000" }, { color: "#111111" }, at(0, 0)).color, "#ff0000");
  for (const [family, count] of [["Light", 21], ["Medium", 28], ["Dark", 11]]) {
    for (let number = 1; number <= count; number += 1) {
      const text = JSON.stringify(TableStyles.builtIn(`TableStyle${family}${number}`));
      assert.ok(text.length > 50 && !/NaN|undefined/.test(text), `${family}${number}`);
    }
    assert.equal(TableStyles.builtIn(`TableStyle${family}${count + 1}`), null);
  }
});

test("a table style of the workbook is read with the lines between its rows", () => {
  const book = workbook('<sheetData/><tableParts><tablePart r:id="t1"/></tableParts>', {
    "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships ${RELS}><Relationship Id="t1" Type="${DOC}/table" Target="../tables/table1.xml"/></Relationships>`,
    "xl/tables/table1.xml": `<table xmlns="${MAIN}" ref="B2:C4"><tableStyleInfo name="Mine" showRowStripes="1"/></table>`,
  });
  const [[table]] = CellStyles.extract(book).tables;
  assert.deepEqual([table.r1, table.c1, table.r2, table.c2, table.header], [1, 1, 3, 2, 1]);
  const top = TableStyles.at(table, 1, 1);
  assert.deepEqual([top.fontWeight, top.borderTop, top.borderBottom], ["700", "1px solid #00FF00", "1px solid #0000FF"]);
});

test("cells are read without a full document, in every way they are written", () => {
  const cells = `<row r="1" ht="20"><c r="A1" s="1"><v>1</v></c><c r='B1' t="s"><v>4</v></c><c s="1" r="C1"/><c r="D1" t="inlineStr"><is><r><t>x</t></r></is></c></row><row r="2"/>`;
  const plain = `<worksheet xmlns="${MAIN}"><sheetData>${cells}</sheetData><autoFilter ref="A1:B2"/></worksheet>`;
  const seen = (text) => {
    const found = [];
    const files = { "xl/worksheets/sheet1.xml": { content: text } };
    Ooxml.sheetCells(files, "xl/worksheets/sheet1.xml", (address, style, type, value) => found.push([address, style, type, type === "s" ? value : null]));
    return found;
  };
  assert.deepEqual(seen(plain), [["A1", 1, null, null], ["B1", 0, "s", "4"], ["C1", 1, null, null], ["D1", 0, "inlineStr", null]]);
});

test("a workbook with the strict names of namespaces is read like any other", () => {
  const sheet = '<sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData>';
  const strict = (text) => text.replaceAll(/http:\/\/schemas\.openxmlformats\.org\/(\w+)\/2006\/(main|relationships)"/g, (whole, first, last) =>
    (first === "package" ? whole : `http://purl.oclc.org/ooxml/${first}/${last}"`));
  const [usual, other] = [workbook(sheet), workbook(sheet, {}, strict)].map((book) => CellStyles.extract(book).sheets[0].get("A1"));
  assert.equal(usual.fontWeight, "700");
  assert.deepEqual(data(other), data(usual));
});

test("sparklines are read and drawn", () => {
  const book = workbook(`<sheetData/><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
    <x14:sparklineGroup type="column" negative="1"><x14:colorSeries rgb="FF112233"/><x14:colorNegative rgb="FFFF0000"/><x14:sparklines><x14:sparkline><xm:f>S!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>
  </x14:sparklineGroups></ext></extLst>`);
  const item = CellStyles.extract(book).sparklines[0].get("D1");
  assert.deepEqual([item.kind, item.color, item.source], ["column", "#112233", "S!A1:C1"]);
  const drawn = ChartView.sparkline(item, [1, -2, null, 3]);
  assert.equal(drawn.match(/<rect/g).length, 3);
  assert.match(drawn, /fill="#FF0000"/);
  assert.equal(ChartView.sparkline({ kind: "line" }, [1, null, 2, 3]).match(/M/g).length, 2);
  assert.equal(ChartView.sparkline({ kind: "line" }, [null]), "");
});

test("shapes are drawn in their form and color, and nothing else gets into the drawing", () => {
  for (const kind of ["rect", "roundRect", "ellipse", "triangle", "hexagon", "upArrow", "leftRightArrow", "bentConnector3", "flowChartDecision"]) {
    const drawn = ShapeView.svg({ kind, fill: "#ff0000", line: "#0000ff", width: 2 }, 80, 40);
    assert.match(drawn, /<(rect|ellipse|path)/);
    assert.ok(!/NaN|undefined/.test(drawn), kind);
  }
  assert.equal(ShapeView.svg({ kind: "unknownShape" }, 10, 10), "");
  assert.equal(ShapeView.known("constructor"), "");
  assert.ok(!ShapeView.svg({ kind: "rect", fill: '"><script>', line: "#000000" }, 10, 10).includes("script"));

  const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const X = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const point = (name, col, row) => `<xdr:${name}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`;
  const shape = (inside) => `<xdr:twoCellAnchor>${point("from", 1, 1)}${point("to", 3, 4)}<xdr:sp>${inside}</xdr:sp></xdr:twoCellAnchor>`;
  const book = workbook('<sheetData/><drawing r:id="d1"/>', {
    "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships ${RELS}><Relationship Id="d1" Type="${DOC}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
    "xl/theme/theme1.xml": `<a:theme xmlns:a="${A}"><a:themeElements><a:clrScheme><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`,
    "xl/drawings/drawing1.xml": `<xdr:wsDr xmlns:xdr="${X}" xmlns:a="${A}">
      ${shape(`<xdr:spPr><a:xfrm rot="5400000"/><a:prstGeom prst="ellipse"/><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr>`)}
      ${shape(`<xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr><xdr:style><a:lnRef idx="0"/><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style><xdr:txBody><a:bodyPr anchor="ctr"/><a:p><a:r><a:t>Go</a:t></a:r></a:p></xdr:txBody>`)}
      ${shape(`<xdr:spPr><a:prstGeom prst="cloud"/></xdr:spPr>`)}</xdr:wsDr>`,
  });
  const [sheet] = data(CellObjects.extract(book).sheets);
  const [oval, box] = sheet.stacked;
  assert.deepEqual([oval.type, oval.turn, oval.covers, oval.shape.kind, oval.shape.line], ["shape", 90, true, "ellipse", ""]);
  assert.match(oval.shape.fill, /^#2[0-2]3[7-9]6[3-5]$/);
  assert.deepEqual([box.type, box.shape.fill, box.runs[0].color, box.middle], ["text", "#4472c4", "#ffffff", true]);
  assert.equal(sheet.plainShapes, 1);
});
