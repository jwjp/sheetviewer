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
  assert.deepEqual([at(0, 0).backgroundColor, at(0, 0).color], ["#4472c4", "#ffffff"]);
  assert.equal(at(1, 0).backgroundColor, "#d9e1f2");
  assert.equal(at(2, 0).backgroundColor, undefined);
  assert.match(at(4, 1).borderTop, /double/);
  assert.equal(at(5, 0), null);
  // Hidden rows do not count for the stripes.
  const skipped = TableStyles.skippedRows(table, (r) => r === 2);
  assert.deepEqual([1, 2, 3].map((r) => TableStyles.at(table, r, 0, skipped).backgroundColor), ["#d9e1f2", undefined, undefined]);
  assert.equal(TableStyles.skippedRows(table, () => false), null);
  // A cell keeps its own color, but not the one that every cell has.
  assert.equal(TableStyles.under({ color: "#111111" }, { color: "#111111" }, at(0, 0)).color, "#ffffff");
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
  // With days, points stand at their place in time, also when the file lists them out of order.
  const path = (look, values) => /<path d="([^"]+)" fill/.exec(ChartView.sparkline({ kind: "line", ...look }, values))[1].match(/[ML][\d.]+/g).join(" ");
  assert.equal(path({ dates: [100, 101, 104] }, [1, 2, 3]), "M2 L26 L98");
  assert.equal(path({ dates: [104, 100, 101, null] }, [3, 1, 2, 9]), "M2 L26 L98");
  assert.equal(path({ dates: [100, 101, 104], backwards: true }, [1, 2, 3]), "M2 L74 L98");
  const columns = ChartView.sparkline({ kind: "column", dates: [100, 101, 104] }, [1, 2, 3]).match(/ x="[\d.]+"|<rect x="[\d.]+"/g).map((text) => Number(/[\d.]+/.exec(text)[0]));
  assert.deepEqual(columns, [2, 22, 82]);
});

test("shapes are drawn in their form and color, and nothing else gets into the drawing", () => {
  for (const kind of ["rect", "roundRect", "ellipse", "triangle", "hexagon", "upArrow", "leftRightArrow", "bentConnector3", "flowChartDecision"]) {
    const drawn = ShapeView.svg({ kind, fill: "#ff0000", line: "#0000ff", width: 2 }, 80, 40);
    assert.match(drawn, /<path d="M/);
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
      ${shape(`<xdr:spPr><a:prstGeom prst="nothingKnown"/></xdr:spPr>`)}</xdr:wsDr>`,
  });
  const [sheet] = data(CellObjects.extract(book).sheets);
  const [oval, box] = sheet.stacked;
  assert.deepEqual([oval.type, oval.turn, oval.covers, oval.shape.kind, oval.shape.line], ["shape", 90, true, "ellipse", ""]);
  assert.match(oval.shape.fill, /^#(1f|2[0-2])3[7-9]6[3-5]$/);
  assert.deepEqual([box.type, box.shape.fill, box.runs[0].color, box.middle], ["text", "#4472c4", "#ffffff", true]);
  assert.equal(sheet.plainShapes, 1);
});

test("every preset shape and every number of XLS files can be drawn", () => {
  const kinds = Object.keys(require("../docs/shape-presets.js"));
  assert.equal(kinds.length, 187);
  for (const kind of kinds) {
    for (const [w, h] of [[80, 40], [3, 90], [0, 0]]) {
      const drawn = ShapeView.svg({ kind, fill: "#ff0000", line: "#0000ff", width: 1 }, w, h);
      assert.ok(drawn.includes('<path d="M') && !/NaN|undefined|Infinity/.test(drawn), `${kind} ${w}x${h}`);
    }
  }
  for (const [number, kind] of Object.entries(ShapeView.NUMBERS)) assert.ok(kinds.includes(kind), `${number} ${kind}`);
});

test("adjusted numbers, freeforms, gradients, and arrowheads of XLSX files are drawn", () => {
  const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const X = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const place = "<xdr:from><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:row>4</xdr:row></xdr:to>";
  const shape = (inside) => `<xdr:twoCellAnchor>${place}<xdr:sp><xdr:spPr>${inside}</xdr:spPr></xdr:sp></xdr:twoCellAnchor>`;
  const copy = (name, inside) => `<mc:${name}><xdr:sp><xdr:spPr>${inside}</xdr:spPr></xdr:sp></mc:${name}>`;
  const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
  const book = workbook('<sheetData/><drawing r:id="d1"/>', {
    "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships ${RELS}><Relationship Id="d1" Type="${DOC}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
    "xl/drawings/drawing1.xml": `<xdr:wsDr xmlns:xdr="${X}" xmlns:a="${A}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
      ${shape(`<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 100000"/><a:gd name="adj2" fmla="val 25000"/></a:avLst></a:prstGeom>${red}`)}
      ${shape(`<a:custGeom><a:gdLst><a:gd name="mid" fmla="*/ w 1 2"/></a:gdLst><a:pathLst><a:path><a:moveTo><a:pt x="mid" y="0"/></a:moveTo><a:lnTo><a:pt x="w" y="h"/></a:lnTo><a:lnTo><a:pt x="0" y="h"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>
        <a:gradFill><a:gsLst><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs><a:gs pos="0"><a:srgbClr val="00FF00"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>`)}
      ${shape('<a:prstGeom prst="line"/><a:ln w="19050"><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:headEnd type="none"/><a:tailEnd type="triangle" w="lg" len="sm"/></a:ln>')}
      <xdr:twoCellAnchor>${place}<mc:AlternateContent>${copy("Choice", `<a:prstGeom prst="star5"/>${red}`)}${copy("Fallback", `<a:prstGeom prst="rect"/>${red}`)}</mc:AlternateContent></xdr:twoCellAnchor></xdr:wsDr>`,
  });
  const shapes = data(CellObjects.extract(book).sheets)[0].stacked.map((item) => item.shape);
  assert.deepEqual(shapes.map((look) => look.kind), ["rightArrow", "", "line", "star5"]);
  const [arrow, free, line] = shapes.map((look) => ShapeView.svg(look, 100, 40));
  assert.ok(arrow.includes('d="M0 0L90 0L90 0L100 20L90 40L90 40L0 40Z"'), arrow);
  assert.ok(free.includes('d="M50 0L100 40L0 40Z"'), free);
  assert.match(free, /x1="50" y1="0" x2="50" y2="40"><stop offset="0" stop-color="#00FF00"/i);
  assert.match(free, /fill="url\(#shape-\d+-fill\)"/);
  assert.match(line, /marker-end="url/);
  assert.ok(!line.includes("marker-start"));
});

test("colors are made lighter and darker as Excel does", () => {
  const { tinted } = require("../docs/legacy-styles.js");
  const known = { "#4472c4": { 0.7999: "#d9e1f2", 0.5999: "#b4c6e7", 0.3999: "#8ea9db", "-0.2499": "#305496", "-0.4999": "#203764" } };
  for (const [base, tints] of Object.entries(known)) {
    for (const [tint, expected] of Object.entries(tints)) assert.equal(tinted(base, Number(tint)), expected, `${base} ${tint}`);
  }
});

test("sparklines mark their points, share limits, and run backwards", () => {
  const marks = { high: "#00ff00", negative: "#ff0000", first: "#0000ff" };
  const inks = (look) => ChartView.sparkline({ kind: "column", color: "#111111", marks, ...look }, [1, -2, 5, 3]).match(/fill="[^"]+"/g).map((text) => text.slice(6, -1));
  assert.deepEqual(inks({}), ["#0000ff", "#ff0000", "#00ff00", "#111111"]);
  assert.deepEqual(inks({ backwards: true }), ["#111111", "#00ff00", "#ff0000", "#0000ff"]);
  assert.equal(ChartView.sparkline({ kind: "line", empty: "span" }, [1, null, 2]).match(/M/g).length, 1);
  const tall = (look) => Number(/height="([\d.]+)"/.exec(ChartView.sparkline({ kind: "column", ...look }, [5]))[1]);
  assert.ok(tall({ low: 0, high: 10 }) < tall({}) * 0.6);
});

test("effects, pattern and picture fills, bent words, and absolute places of XLSX files are read", () => {
  const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const X = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const place = "<xdr:from><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:row>4</xdr:row></xdr:to>";
  const shape = (inside, more = "") => `<xdr:twoCellAnchor>${place}<xdr:sp><xdr:spPr><a:prstGeom prst="rect"/>${inside}</xdr:spPr>${more}</xdr:sp></xdr:twoCellAnchor>`;
  const color = (value) => `<a:srgbClr val="${value}"/>`;
  const red = `<a:solidFill>${color("FF0000")}</a:solidFill>`;
  const book = workbook('<sheetData/><drawing r:id="d1"/>', {
    "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships ${RELS}><Relationship Id="d1" Type="${DOC}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
    "xl/drawings/_rels/drawing1.xml.rels": `<Relationships ${RELS}><Relationship Id="p1" Type="${DOC}/image" Target="../media/image1.png"/></Relationships>`,
    "xl/media/image1.png": "png",
    "xl/drawings/drawing1.xml": `<xdr:wsDr xmlns:xdr="${X}" xmlns:a="${A}" xmlns:r="${DOC}">
      ${shape(`${red}<a:effectLst><a:glow rad="95250">${color("00FF00")}</a:glow><a:outerShdw blurRad="19050" dist="95250" dir="0">${color("0000FF")}</a:outerShdw><a:softEdge rad="9525"/></a:effectLst>`)}
      ${shape(`<a:pattFill prst="lgCheck"><a:fgClr>${color("112233")}</a:fgClr><a:bgClr>${color("FFFFFF")}</a:bgClr></a:pattFill>`)}
      ${shape('<a:blipFill><a:blip r:embed="p1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>')}
      ${shape(`${red}<a:scene3d><a:camera prst="isometricLeftDown"/></a:scene3d><a:sp3d extrusionH="95250"/>`)}
      ${shape(red, `<xdr:txBody><a:bodyPr><a:prstTxWarp prst="textWave1"/></a:bodyPr><a:p><a:r><a:rPr sz="2000"/><a:t>Wave</a:t></a:r></a:p></xdr:txBody>`)}
      <xdr:absoluteAnchor><xdr:pos x="952500" y="1905000"/><xdr:ext cx="95250" cy="95250"/><xdr:sp><xdr:spPr><a:prstGeom prst="rect"/>${red}</xdr:spPr></xdr:sp></xdr:absoluteAnchor></xdr:wsDr>`,
  });
  const items = data(CellObjects.extract(book).sheets)[0].stacked;
  const [effects, pattern, picture, deep] = items.map((item) => item.shape);
  assert.deepEqual([effects.shadow.color.toLowerCase(), Math.round(effects.shadow.dx), Math.round(effects.shadow.dy)], ["#0000ff", 10, 0]);
  assert.deepEqual([effects.glow.color.toLowerCase(), effects.glow.radius, effects.soft], ["#00ff00", 10, 1]);
  assert.deepEqual([pattern.pattern.kind, pattern.pattern.front], ["lgCheck", "#112233"]);
  assert.match(picture.picture.url, /^blob:/);
  assert.equal(deep.depth, 10);
  assert.equal(deep.view.fov, undefined);
  assert.equal(items[4].bend.name, "textWave1");
  assert.deepEqual([items[5].colOff, items[5].rowOff], [952500, 1905000]);
  for (const look of [effects, pattern, picture, deep]) {
    const drawn = ShapeView.svg(look, 100, 40);
    assert.ok(drawn && !/NaN|undefined/.test(drawn), drawn);
  }
  assert.match(ShapeView.svg(effects, 100, 40), /<filter/);
  assert.match(ShapeView.svg(pattern, 100, 40), /<pattern/);
  assert.match(ShapeView.svg(picture, 100, 40), /<image/);
});

test("nothing from a file gets into the drawing of effects as markup", () => {
  const evil = '"><script>';
  const look = {
    kind: "rect", fill: "#ff0000", line: "", shadow: { color: evil, opacity: evil, dx: evil, dy: NaN, blur: Infinity }, glow: { color: evil, opacity: 1, radius: 1e9 },
    pattern: { kind: "constructor", front: evil, back: evil }, view: { lat: evil, lon: Infinity, rev: NaN }, depth: 1e9, sides: evil,
  };
  for (const more of [{}, { pattern: undefined, picture: { url: evil } }, { pattern: undefined, hatch: { turns: [evil], gap: NaN, ink: evil, back: evil } }, { pattern: { dots: evil } }]) {
    const drawn = ShapeView.svg({ ...look, ...more }, 100, 40);
    assert.ok(drawn && !drawn.includes("<script") && !/NaN|undefined|Infinity/.test(drawn), drawn);
  }
});
