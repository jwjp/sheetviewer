import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { DOMParser } from "@xmldom/xmldom";
import test from "node:test";

const require = createRequire(import.meta.url);
const { biffStyles, odsStyles } = require("../docs/legacy-styles.js");

const bytes = (size, fill) => {
  const out = Buffer.alloc(size);
  fill(out);
  return out;
};
const words = (...values) => bytes(values.length * 2, (out) => values.forEach((value, index) => out.writeUInt16LE(value, index * 2)));
const record = (op, body) => Buffer.concat([words(op, body.length), body]);

function font({ size = 10, bold, italic, color = 0x7fff, underline = 0, name = "Arial" }) {
  const head = words(size * 20, italic ? 2 : 0, color, bold ? 700 : 400, 0);
  return record(0x31, Buffer.concat([head, Buffer.from([underline, 0, 0, 0, name.length, 0]), Buffer.from(name, "latin1")]));
}

function format({ font: index = 0, align = 0x20, turn = 0, indent = 0, lines = 0, sides = 0, second = 0, fills = 0x2040 }) {
  return record(0xe0, bytes(20, (out) => {
    out.writeUInt16LE(index, 0);
    out.set([align, turn, indent], 6);
    out.writeUInt32LE((lines | (sides << 16)) >>> 0, 10);
    out.writeUInt32LE(second >>> 0, 14);
    out.writeUInt16LE(fills, 18);
  }));
}

function book(formats, sheet, { extra = [], version = 0x0600 } = {}) {
  const head = [
    record(0x0809, words(version, 5)),
    ...[{}, {}, {}, {}, { bold: true, italic: true, size: 14, color: 10, underline: 1, name: "Batang" }].map(font),
    record(0x92, Buffer.concat([words(1), Buffer.from([0x12, 0x34, 0x56, 0])])),
    ...Array.from({ length: 16 }, () => format({})),
    ...formats.map(format),
    ...extra,
    record(0x0a, Buffer.alloc(0)),
  ];
  const stream = Buffer.concat([...head, record(0x0809, words(version, 0x10)), ...sheet, record(0x0a, Buffer.alloc(0))]);
  return biffStyles(stream).get(head.reduce((sum, part) => sum + part.length, 0));
}

test("XLS fonts, alignment, borders, and fills are read", () => {
  // The font after number 3 has the number 5.
  const sheet = book([
    { font: 5, align: 0x1a, turn: 45, indent: 2 },
    { lines: 0x1261, sides: 8 | (10 << 7), second: (1 << 26) >>> 0, fills: 8 | (9 << 7) },
  ], [
    record(0x7d, words(3, 4, 2000, 17, 0)),
    record(0x0201, words(0, 0, 16)),
    record(0xbe, words(1, 1, 17, 17, 2)),
    record(0xbd, Buffer.concat([words(2, 0, 17), Buffer.alloc(4), words(16), Buffer.alloc(4), words(1)])),
    record(0x0201, words(3, 3, 15)),
  ]);
  const first = sheet.cells.get("A1");
  assert.equal(first.fontFamily, "Batang");
  assert.equal(first.fontSize, "14pt");
  assert.equal(first.fontWeight, "700");
  assert.equal(first.fontStyle, "italic");
  assert.equal(first.textDecoration, "underline");
  assert.equal(first.color, "#ff0000");
  assert.equal(first.textAlign, "center");
  assert.equal(first.alignContent, "center");
  assert.equal(first.whiteSpace, "pre-wrap");
  assert.equal(first.rotation, -45);
  assert.equal(first.paddingLeft, "34px");
  const second = sheet.cells.get("B2");
  assert.equal(second, sheet.cells.get("C2"));
  // Color 8 comes from the palette of the file.
  assert.equal(second.backgroundColor, "#123456");
  assert.equal(second.borderLeft, "1px solid #123456");
  assert.equal(second.borderRight, "3px double #ff0000");
  assert.equal(second.borderTop.slice(0, 9), "2px solid");
  assert.deepEqual([...sheet.cells.keys()], ["A1", "B2", "C2", "A3", "B3", "D4"]);
  assert.deepEqual(sheet.columns.map(({ first: from, last }) => [from, last]), [[3, 4]]);
});

test("exact colors of newer Excel versions win over the palette", () => {
  const exact = record(0x087d, Buffer.concat([
    words(0x087d, 0, 0, 0, 0, 0, 0, 16, 0, 1), words(4, 20, 2, 0), Buffer.from([0x92, 0xd0, 0x50, 0xff]), Buffer.alloc(8),
  ]));
  const sheet = book([{ second: (1 << 26) >>> 0, fills: 50 }], [record(0x0201, words(0, 0, 16))], { extra: [exact] });
  assert.equal(sheet.cells.get("A1").backgroundColor, "#92d050");
});

test("older or damaged XLS streams give no formatting instead of an error", () => {
  assert.equal(book([{}], [record(0x0201, words(0, 0, 16))], { version: 0x0500 }), undefined);
  for (let seed = 1; seed < 400; seed += 1) {
    const noise = Buffer.from(Array.from({ length: 300 }, (_, index) => (seed * 31 + index * index * 7) & 255));
    biffStyles(Buffer.concat([record(0x0809, words(0x0600, 5)), noise]));
    biffStyles(Buffer.concat([record(0x0809, words(0x0600, 5)), record(0x31, noise), record(0xe0, noise), record(0x0809, words(0x0600, 0x10)), noise]));
  }
});

const xml = (inner) => new DOMParser().parseFromString(`<d:doc xmlns:d="d" xmlns:office="o" xmlns:style="s" xmlns:fo="f" xmlns:table="t" xmlns:svg="v">${inner}</d:doc>`, "application/xml");

test("ODS styles follow their parents and repeated cells", () => {
  const shared = xml(`<office:styles>
    <style:default-style style:family="table-cell"><style:text-properties style:font-name="Sans" fo:font-size="10pt"/></style:default-style>
    <style:style style:name="Default" style:family="table-cell"/>
    <style:style style:name="Head" style:family="table-cell" style:parent-style-name="Default">
      <style:table-cell-properties fo:background-color="#112233" fo:border="0.74pt solid #ff0000" style:text-align-source="fix"/>
      <style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-weight="bold"/></style:style>
  </office:styles>`);
  const content = xml(`<office:font-face-decls><style:font-face style:name="Sans" svg:font-family="&apos;Noto Sans&apos;"/></office:font-face-decls>
  <office:automatic-styles>
    <style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Head">
      <style:table-cell-properties fo:border-left="none" fo:border-top="2.49pt double-thin #00ff00" fo:background-color="transparent" style:rotation-angle="315"/></style:style>
    <style:style style:name="ce2" style:family="table-cell" style:parent-style-name="Head"><style:table-cell-properties style:text-align-source="value-type"/></style:style>
    <style:style style:name="loop" style:family="table-cell" style:parent-style-name="loop"/>
    <style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>
    <style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="1in" style:use-optimal-row-height="false"/></style:style>
    <style:style style:name="ro2" style:family="table-row"><style:table-row-properties style:row-height="0.17in" style:use-optimal-row-height="true"/></style:style>
  </office:automatic-styles>
  <office:body><office:spreadsheet><table:table>
    <table:table-columns><table:table-column table:style-name="co1" table:number-columns-repeated="2" table:default-cell-style-name="ce2"/></table:table-columns>
    <table:table-row table:style-name="ro1"><table:table-cell table:style-name="ce1" table:number-columns-repeated="2"/><table:table-cell table:style-name="loop"/></table:table-row>
    <table:table-row table:style-name="ro2" table:number-rows-repeated="1048575"><table:table-cell table:style-name="Head" table:number-columns-repeated="16384"/></table:table-row>
  </table:table></office:spreadsheet></office:body>`);
  const [sheet] = odsStyles(content, shared, [{ rows: 1, cols: 2 }]);
  const cell = sheet.cells.get("A1");
  assert.equal(cell, sheet.cells.get("B1"));
  assert.equal(cell.fontFamily, "Noto Sans");
  assert.equal(cell.fontWeight, "700");
  assert.equal(cell.textAlign, "center");
  assert.equal(cell.borderLeft, undefined);
  assert.equal(cell.borderRight, "1px solid #ff0000");
  assert.equal(cell.borderTop, "3px double #00ff00");
  assert.equal(cell.backgroundColor, undefined);
  assert.equal(cell.rotation, 45);
  assert.equal(sheet.columns[0].style.textAlign, undefined);
  assert.equal(sheet.columns[0].style.backgroundColor, "#112233");
  assert.deepEqual(sheet.widths, [96, 96]);
  assert.deepEqual(sheet.heights, [72]);
  // The endless empty rest of the table does not fill the memory.
  assert.ok(sheet.cells.size < 1000);
});
