import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";
import { DOMParser } from "@xmldom/xmldom";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const OdsCells = require("../docs/ods-cells.js");
const CellPack = require("../docs/cell-pack.js");
const OdsParts = require("../docs/ods-parts.js");
const ShapeView = require("../docs/shape-view.js");
const { readLongOds } = require("../docs/binary-sheet.js");

const NAMES = ["office", "table", "text", "style", "number"].map((name) => `xmlns:${name}="urn:oasis:names:tc:opendocument:xmlns:${{ number: "datastyle" }[name] || name}:1.0"`).join(" ") +
  ' xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';

function odsFile(content) {
  const zip = XLSX.CFB.utils.cfb_new();
  const add = (name, text) => XLSX.CFB.utils.cfb_add(zip, `/${name}`, Buffer.from(text));
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet");
  add("META-INF/manifest.xml", '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/></manifest:manifest>');
  add("content.xml", content);
  add("styles.xml", `<office:document-styles ${NAMES} office:version="1.2"/>`);
  return new Uint8Array(XLSX.CFB.write(zip, { fileType: "zip", type: "buffer" }));
}

const number = (value, more = "") => `<table:table-cell office:value-type="float" office:value="${value}"${more}><text:p>${value}</text:p></table:table-cell>`;
const words = (value) => `<table:table-cell office:value-type="string"><text:p>${value}</text:p></table:table-cell>`;
const content = (rows) => `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NAMES} office:version="1.2"><office:automatic-styles>` +
  '<number:percentage-style style:name="N1"><number:number number:decimal-places="2" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style><style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>' +
  `</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S">${rows}</table:table></office:spreadsheet></office:body></office:document-content>`;

test("cells of an ODS file that are read ahead equal those that SheetJS reads", async () => {
  const styled = ' table:style-name="ce1"';
  const rows = [
    `<table:table-row>${words("a &amp; b")}${number(1.5)}${number(0.25, styled)}</table:table-row>`,
    `<table:table-row table:number-rows-repeated="2">${number(7)}<table:table-cell table:number-columns-repeated="2"/>${words("한글")}</table:table-row>`,
    '<table:table-row table:number-rows-repeated="5"><table:table-cell table:number-columns-repeated="4"/></table:table-row>',
    `<table:table-row>${number(0.5, styled)}<table:table-cell table:number-columns-repeated="3" office:value-type="float" office:value="4"><text:p>4</text:p></table:table-cell>` +
      '<table:table-cell office:value-type="date" office:date-value="2026-12-30"><text:p>2026-12-30</text:p></table:table-cell></table:table-row>',
    `<table:table-row><table:table-cell table:formula="of:=[.A1]" office:value-type="boolean" office:boolean-value="true"><text:p>TRUE</text:p></table:table-cell>${number(-3)}</table:table-row>`,
  ].join("");
  const file = odsFile(content(rows));
  const options = { cellFormula: true, cellNF: true, cellDates: false };
  const ahead = await readLongOds(file, options, 0);
  assert.ok(ahead, "the quick way is taken");
  await CellPack.unpack(ahead);
  const whole = XLSX.read(file, { ...options, type: "array" });
  assert.deepEqual(ahead.SheetNames, whole.SheetNames);
  const plain = (sheet) => JSON.parse(JSON.stringify(Object.fromEntries(Object.entries(sheet).sort(([a], [b]) => (a < b ? -1 : 1)))));
  assert.deepEqual(plain(ahead.Sheets.S), plain(whole.Sheets.S));
  assert.equal(ahead.Sheets.S.A2.v, 7);
});

test("unusual ODS documents are left to SheetJS", () => {
  const row = `<table:table-row>${number(1)}</table:table-row>`;
  assert.ok(OdsCells.split(content(row)));
  assert.equal(OdsCells.split(content(`<!-- note -->${row}`)), null);
  assert.equal(OdsCells.split(content(`${row}<![CDATA[x]]>`)), null);
});

function lookOf(shape, properties = {}, gradient = null) {
  const parse = (text) => new DOMParser().parseFromString(text, "application/xml");
  const document = parse(content(`<table:table-row><table:table-cell>${shape}</table:table-cell></table:table-row>`));
  const table = document.getElementsByTagName("table:table")[0];
  const book = { property: (family, name, property) => properties[property] || "", drawn: () => gradient && parse(`<x ${NAMES}>${gradient}</x>`).documentElement.firstChild };
  return OdsParts.objectsOf([table], new Map(), parse, book).sheets[0].items[0];
}

test("custom shapes, freeforms, and lines of ODS files are read", () => {
  const size = 'svg:width="4cm" svg:height="2cm" svg:x="0cm" svg:y="0cm"';
  const path = (item) => / d="([^"]*)"/.exec(ShapeView.svg({ ...item.shape, line: "" }, 100, 50))[1];
  const custom = lookOf(`<draw:custom-shape ${size}><draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:modifiers="5400"
    draw:enhanced-path="M ?f0 0 L 21600 21600 0 ?f1 Z N"><draw:equation draw:name="f0" draw:formula="$0 *2"/><draw:equation draw:name="f1" draw:formula="if(1,bottom-?f0 ,0)"/></draw:enhanced-geometry></draw:custom-shape>`);
  assert.equal(path(custom), "M50 0L100 50L0 25Z");
  const round = lookOf(`<draw:custom-shape ${size}><draw:enhanced-geometry svg:viewBox="0 0 200 200" draw:enhanced-path="U 100 100 100 100 0 360 Z N"/></draw:custom-shape>`);
  assert.equal(path(round), "M100 25A50 25 0 0 1 50 50A50 25 0 0 1 0 25A50 25 0 0 1 50 0A50 25 0 0 1 100 25Z");
  assert.equal(path(lookOf(`<draw:polygon ${size} svg:viewBox="0 0 10 10" draw:points="0,0 10,0 10,10"/>`)), "M0 0L100 0L100 50Z");
  assert.equal(path(lookOf(`<draw:path ${size} svg:viewBox="0 0 10 10" svg:d="m0 0 5 5h5v-5z"/>`)), "M0 0L50 25L100 25L100 0Z");
  const line = lookOf('<draw:line svg:x1="0cm" svg:y1="2cm" svg:x2="3cm" svg:y2="0cm"/>', { "draw:marker-end": "Arrow", "draw:stroke": "solid" });
  assert.deepEqual([line.shape.kind, line.shape.flipV, line.shape.end.type, line.shape.start], ["line", true, "triangle", undefined]);
  const shaded = lookOf(`<draw:rect ${size}/>`, { "draw:fill": "gradient", "draw:fill-gradient-name": "G" }, '<draw:gradient draw:style="linear" draw:start-color="#ff0000" draw:end-color="#0000ff" draw:angle="0"/>');
  assert.deepEqual(shaded.shape.gradient, { angle: 90, stops: [{ at: 0, color: "#ff0000" }, { at: 1, color: "#0000ff" }] });
});

test("fills, effects, and bent words of ODS files are read", () => {
  const size = 'svg:width="4cm" svg:height="2cm" svg:x="0cm" svg:y="0cm"';
  const hatched = lookOf(`<draw:rect ${size}/>`, { "draw:fill": "hatch", "draw:fill-hatch-name": "H", "draw:shadow": "visible", "draw:shadow-color": "#112233", "draw:shadow-offset-x": "0.1in", "draw:shadow-offset-y": "0in" },
    '<draw:hatch draw:style="double" draw:color="#ff0000" draw:distance="0.1in" draw:rotation="450"/>').shape;
  assert.deepEqual([hatched.hatch.turns, hatched.hatch.ink, Math.round(hatched.hatch.gap)], [[45, 135], "#ff0000", 10]);
  assert.deepEqual([hatched.shadow.color, Math.round(hatched.shadow.dx * 10) / 10, hatched.shadow.dy], ["#112233", 9.6, 0]);
  const EXTENDED = 'xmlns:drawooo="http://openoffice.org/2010/draw"';
  // Newer programs write the exact path beside one that older programs understand.
  const both = lookOf(`<draw:custom-shape ${size} ${EXTENDED}><draw:enhanced-geometry svg:viewBox="0 0 10 10" drawooo:enhanced-path="M 0 0 L 10 10 0 10 Z N" draw:enhanced-path="M 0 0 L 5 5 Z N"/></draw:custom-shape>`).shape;
  assert.equal(/ d="([^"]*)"/.exec(ShapeView.svg({ ...both, line: "" }, 100, 50))[1], "M0 0L100 50L0 50Z");
  const deep = lookOf(`<draw:custom-shape ${size}><draw:enhanced-geometry svg:viewBox="0 0 10 10" draw:enhanced-path="M 0 0 L 10 10 0 10 Z N" draw:extrusion="true" draw:extrusion-depth="1in 0" draw:extrusion-rotation-angle="20 30"/></draw:custom-shape>`).shape;
  assert.deepEqual([Math.round(deep.depth), deep.view], [96, { lat: -20, lon: 30, rev: 0 }]);
  const bent = lookOf(`<draw:custom-shape ${size}><text:p>Up</text:p><draw:enhanced-geometry svg:viewBox="0 0 10 10" draw:text-path="true" draw:enhanced-path="M 0 0 L 10 5 N M 0 5 L 10 10 N"/></draw:custom-shape>`);
  assert.deepEqual([bent.type, bent.text, bent.bend.path.paths.length], ["text", "Up", 2]);
});
