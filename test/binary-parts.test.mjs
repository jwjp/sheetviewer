import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const { addParts } = require("../docs/xlsb-parts.js");
const XlsObjects = require("../docs/xls-objects.js");
const XlsRules = require("../docs/xls-rules.js");
const ChartView = require("../docs/chart-view.js");

const pack = (type, size) => (...values) => {
  const out = Buffer.alloc(values.length * size);
  values.forEach((value, index) => out[`write${type}`](value, index * size));
  return out;
};
const words = pack("UInt16LE", 2);
const longs = pack("UInt32LE", 4);
const doubles = pack("DoubleLE", 8);
const bytes = (...values) => Buffer.from(values);
const wide = (text) => Buffer.concat([longs(text.length), Buffer.from(text, "utf16le")]);
const rgb = (red, green, blue) => bytes(2 << 1, 0, 0, 0, red, green, blue, 255);

function part(kind, ...body) {
  const content = Buffer.concat(body);
  const size = [];
  let left = content.length;
  do {
    size.push((left & 127) | (left > 127 ? 128 : 0));
    left >>= 7;
  } while (left);
  return Buffer.concat([bytes(...(kind > 127 ? [(kind & 127) | 128, kind >> 7] : [kind])), bytes(...size), content]);
}

test("fonts, fills, borders, and alignment of XLSB files become XLSX styles", () => {
  const line = (style) => Buffer.concat([words(style), rgb(0, 0, 255)]);
  const styles = Buffer.concat([
    part(43, words(280, 2, 700, 0), bytes(1, 0, 0, 0), rgb(255, 0, 0), bytes(0), wide("Batang")),
    part(45, longs(1), rgb(0, 255, 0), rgb(0, 0, 0)),
    part(46, bytes(0), line(1), line(6), line(0), line(0), line(0)),
    part(47, words(0, 0, 9, 9, 9), bytes(0, 0), words(0)),
    part(617),
    part(47, words(0, 0, 0, 0, 0), bytes(45, 2), words(2 | 64)),
    part(618),
    part(507, words(0, 0, 1), words(5, 12), rgb(1, 2, 3)),
    part(43, bytes(1)),
  ]);
  const files = {
    "xl/workbook.bin": { content: part(156, longs(1, 1), wide("rId1"), wide("A & B")) },
    "xl/styles.bin": { content: styles },
    "xl/_rels/workbook.bin.rels": { content: '<Relationship Target="worksheets/sheet1.bin"/>' },
  };
  addParts(files);
  const xml = files["xl/styles.xml"].content;
  assert.match(xml, /<font><b val="1"\/><i val="1"\/><u\/><sz val="14"\/><color rgb="FFff0000"\/><name val="Batang"\/><\/font>/);
  assert.match(xml, /<patternFill patternType="solid"><fgColor rgb="FF00ff00"\/>/);
  assert.match(xml, /<top style="thin"><color rgb="FF0000ff"\/><\/top><bottom style="double">/);
  assert.match(xml, /<cellXfs><xf fontId="0" fillId="0" borderId="0"><alignment horizontal="center"[^>]*wrapText="1"[^>]*textRotation="45"[^>]*indent="2"/);
  assert.match(xml, /<dxf><font><color rgb="FF010203"\/><\/font><\/dxf>/);
  assert.match(files["xl/workbook.xml"].content, /<sheet name="A &#38; B" state="hidden" r:id="rId1"\/>/);
  assert.match(files["xl/_rels/workbook.xml.rels"].content, /sheet1\.xml/);
});

/** Reads records as one of the collectors does. */
function collect(make, records, context = {}, ...rest) {
  const stream = Buffer.concat(records.map(([, body]) => body));
  const collector = make(stream, new DataView(stream.buffer, stream.byteOffset, stream.length), context);
  let at = 0;
  for (const [op, body] of records) {
    collector.add(op, at, body.length);
    at += body.length;
  }
  return collector.finish ? collector.finish(...rest) : collector.rules;
}

test("conditional formats of XLS files are read", () => {
  const look = Buffer.concat([longs((1 << 29) >>> 0), words(0), words(1 << 10, 10 | (11 << 7))]);
  const area = words(1, 4, 0, 0);
  const rules = collect(XlsRules.collector, [
    [0x1b0, Buffer.concat([words(1, 2), area, words(1), area])],
    [0x1b1, Buffer.concat([bytes(1, 5), words(3, 0), look, bytes(0x1e, 7, 0)])],
    [0x1b1, bytes(1)],
  ], { colorOf: (index) => `#0000${index.toString(16).padStart(2, "0")}` });
  assert.equal(rules.length, 1);
  assert.deepEqual([rules[0].type, rules[0].operator, rules[0].formulas[0]], ["cellIs", "greaterThan", "7"]);
  assert.deepEqual(rules[0].ranges, [{ s: { r: 1, c: 0 }, e: { r: 4, c: 0 } }]);
  assert.equal(rules[0].style.backgroundColor, "#00000b");
});

const shape = (kind, instance, ...body) => {
  const content = Buffer.concat(body);
  return Buffer.concat([words((instance << 4) | (body.length && kind < 0xf006 ? 15 : 0), kind), longs(content.length), content]);
};

test("pictures and text boxes of XLS files keep their places", () => {
  const anchor = words(0, 1, 512, 2, 128, 3, 0, 5, 0);
  const property = (id, value) => Buffer.concat([words(id), longs(value)]);
  const picture = shape(0xf004, 0, shape(0xf00a, 0, longs(1, 0)), shape(0xf00b, 2, property(0x4104, 1), property(0x102, 0x4000)), shape(0xf010, 0, anchor), shape(0xf011, 0));
  const box = shape(0xf004, 0, shape(0xf00a, 0, longs(2, 0)), shape(0xf010, 0, anchor), shape(0xf011, 0));
  const text = shape(0xf00d, 0);
  // The mark for the text belongs to the shape before it.
  box.writeUInt32LE(box.length - 8 + text.length, 4);
  const records = [
    [0xec, picture], [0x5d, words(0x15, 18, 8, 1)],
    [0xec, box], [0x5d, words(0x15, 18, 6, 2)],
    [0xec, text], [0x1b6, words(0, 0, 0, 0, 0, 5, 16, 0, 0)], [0x3c, Buffer.from("\0one\r2")], [0x3c, words(0, 5, 0, 0, 5, 0, 0, 0)],
  ];
  const context = { fontOf: () => ({ size: 10, bold: true, color: "" }) };
  const png = Buffer.concat([shape(0xf000, 0, shape(0xf001, 1, shape(0xf007, 6, Buffer.alloc(36), shape(0xf01e, 0x6e0, Buffer.alloc(17), Buffer.from("png")))))]);
  const pictures = XlsObjects.readPictures([png]);
  assert.equal(pictures[0].type, "png");
  assert.equal(Buffer.from(pictures[0].data).toString(), "png");
  const { items } = collect(XlsObjects.collector, records, context, pictures);
  assert.deepEqual(items.map((item) => item.type), ["image", "text"]);
  const { row, col, colPart, rowPart, toRow, toCol, crop } = items[0];
  assert.deepEqual({ row, col, colPart, rowPart, toRow, toCol, left: crop.left }, { row: 2, col: 1, colPart: 0.5, rowPart: 0.5, toRow: 5, toCol: 3, left: 0.25 });
  assert.equal(items[1].text, "one\n2");
  assert.equal(items[1].runs[0].bold, true);
});

test("charts of XLS files are read from their own records", () => {
  const [open, close] = [[0x1033, Buffer.alloc(0)], [0x1034, Buffer.alloc(0)]];
  const cell = (point, series, value) => [0x203, Buffer.concat([words(point, series, 0), doubles(value)])];
  const { items: [{ chart }] } = collect(XlsObjects.sheetChart, [
    [0x1002, Buffer.alloc(16)], open,
    [0x1003, words(1, 1, 2, 2, 1, 0)], open,
    [0x100d, Buffer.concat([words(0), bytes(4, 0), Buffer.from("East")])], [0x1045, words(0)], close,
    [0x1041, words(0)], open, [0x1014, Buffer.alloc(20)], open, [0x1017, words(0, 150, 1)], close, close,
    [0x1025, Buffer.alloc(32)], open, [0x100d, Buffer.concat([words(0), bytes(5, 0), Buffer.from("Sales")])], [0x1027, words(1, 0, 0)], close,
    close,
    [0x1065, words(1)], cell(0, 0, 3), cell(1, 0, 4),
    [0x1065, words(2)], [0x204, Buffer.concat([words(0, 0, 0, 2), bytes(0), Buffer.from("Q1")])],
  ]);
  assert.equal(chart.title, "Sales");
  assert.deepEqual([chart.plots[0].kind, chart.plots[0].horizontal], ["bar", true]);
  assert.deepEqual([chart.plots[0].series[0].name, chart.plots[0].series[0].values, chart.plots[0].series[0].categories], ["East", [3, 4], ["Q1"]]);
});

test("a second axis has numbers of its own, and a full legend is cut", () => {
  const series = (name, values) => ({ name, values, categories: ["a", "b"], colors: [], order: 0 });
  const chart = ChartView.model([
    { kind: "bar", grouping: "clustered", series: [series("Amount", [1000, 2000])] },
    { kind: "line", grouping: "clustered", secondary: true, series: [series("Share", [0.5, 1])] },
  ], {});
  const drawn = ChartView.svg(chart);
  assert.match(drawn, />2,?000</);
  assert.match(drawn, />1</);
  assert.ok(!/NaN|undefined/.test(drawn));
  const many = ChartView.model([{ kind: "line", grouping: "clustered", series: Array.from({ length: 30 }, (_, index) => series(`아주 긴 이름의 계열 ${index}`, [index, 1])) }], {});
  const legend = ChartView.svg(many).match(/아주/g).length;
  assert.ok(legend < 10, String(legend));
});

test("freeforms, gradients, and arrowheads of XLS files are read", () => {
  const short = (id, value) => Buffer.concat([words(id), longs(value)]);
  const list = (size, ...values) => Buffer.concat([words(values.length / (size / 2), values.length / (size / 2), size), words(...values)]);
  const points = list(4, 0, 0, 100, 0, 100, 50);
  const steps = list(2, 0x4000, 0x0002, 0x6001, 0x8000);
  const properties = Buffer.concat([
    short(0x142, 100), short(0x143, 50), short(0x8145, points.length), short(0x8146, steps.length), short(0x180, 7), short(0x181, 0x0000ff), short(0x183, 0xff0000),
    short(0x1d1, 1), short(0x1d4, 2), points, steps,
  ]);
  const drawn = shape(0xf004, 0, shape(0xf00a, 0, longs(1, 0)), shape(0xf00b, 9, properties), shape(0xf010, 0, words(0, 1, 0, 2, 0, 3, 0, 5, 0)), shape(0xf011, 0));
  const { items } = collect(XlsObjects.collector, [[0xec, drawn], [0x5d, words(0x15, 18, 30, 1)]], { fontOf: () => null }, []);
  const { shape: look } = items[0];
  assert.deepEqual(look.path.paths[0].commands, [["M", 0, 0], ["L", 100, 0], ["L", 100, 50], ["Z"]]);
  assert.deepEqual(look.gradient.stops.map((stop) => stop.color), ["#ff0000", "#0000ff"]);
  assert.deepEqual(look.end, { type: "triangle", w: 5, len: 3 });
  assert.equal(look.start, undefined);
});

test("points of XLS shapes can come from formulas, and arcs from their angles", () => {
  const short = (id, value) => Buffer.concat([words(id), longs(value)]);
  const list = (size, count, ...body) => Buffer.concat([words(count, count, size), ...body]);
  const guide = (number) => 0x80000000 + number;
  const read = (points, steps, formulas, ...own) => {
    const lists = [list(8, points.length / 2, longs(...points.map((value) => value >>> 0))), list(2, steps.length, words(...steps)), list(8, formulas.length, words(...formulas.flat()))];
    const properties = Buffer.concat([...[0x8145, 0x8146, 0x8156].map((id, index) => short(id, lists[index].length)), ...own.map(([id, value]) => short(id, value >>> 0)), ...lists]);
    const drawn = shape(0xf004, 0, shape(0xf00a, 0, longs(1, 0)), shape(0xf00b, 3 + own.length, properties), shape(0xf010, 0, words(0, 1, 0, 2, 0, 3, 0, 5, 0)), shape(0xf011, 0));
    return collect(XlsObjects.collector, [[0xec, drawn], [0x5d, words(0x15, 18, 30, 1)]], { fontOf: () => null }, []).items[0].shape;
  };
  // The first number is the setting of the shape, the second what is left of the width, the third the smaller of two.
  const formulas = [[0x2000, 0x147, 0, 0], [0x8000, 21600, 0, 0x400], [0x2004, 0x400, 3000, 0], [0x2006, 0x401, 7, 8]];
  const corner = read([guide(0), 0, guide(1), guide(2), guide(3), 21600], [0x4000, 2, 0x6001, 0x8000], formulas, [0x147, 5400]);
  assert.deepEqual(corner.path.paths[0].commands, [["M", 5400, 0], ["L", 16200, 3000], ["L", 7, 21600], ["Z"]]);
  // A quarter against the clock, from the right to the top.
  const quarter = read([10800, 10800, 10800, 10800, 0, 90 * 65536], [0xa203, 0x8000], [])
    .path.paths[0].commands;
  assert.deepEqual(quarter.map(([letter, ...values]) => [letter, ...values.map(Math.round)]), [["M", 21600, 10800], ["A", 10800, 10800, 0, -5400000]]);
  // Points that the steps do not use mean that arcs are lost, so nothing is drawn from them.
  assert.throws(() => read([guide(0), 0, guide(1), guide(2), 90, 90], [0x4000, 1, 0x8000], formulas, [0x147, 5400]), /shape/);
});

test("tables of XLSB files keep their area and style", () => {
  const table = Buffer.concat([
    part(343, longs(1, 4, 0, 2), longs(0, 1), longs(1, 1), Buffer.alloc(40)), part(513, words(4), wide("TableStyleMedium2")), part(344),
  ]);
  const sheet = Buffer.concat([part(129), part(660, longs(1)), part(661, wide("rId1")), part(662), part(130)]);
  const names = "http://schemas.openxmlformats.org";
  const relations = (...list) => Buffer.from(`<Relationships xmlns="${names}/package/2006/relationships">${list.map(([id, kind, target]) => `<Relationship Id="${id}" Type="${names}/officeDocument/2006/relationships/${kind}" Target="${target}"/>`).join("")}</Relationships>`);
  const files = {
    "xl/workbook.bin": { content: Buffer.concat([part(131), part(143), part(156, longs(0, 1), wide("rId1"), wide("S")), part(144), part(132)]) },
    "xl/_rels/workbook.bin.rels": { content: relations(["rId1", "worksheet", "worksheets/sheet1.bin"]) },
    "xl/worksheets/sheet1.bin": { content: sheet },
    "xl/worksheets/_rels/sheet1.bin.rels": { content: relations(["rId1", "table", "../tables/table1.bin"]) },
    "xl/tables/table1.bin": { content: table },
  };
  addParts(files);
  const text = (path) => String(files[path].content);
  assert.match(text("xl/tables/table1.xml"), /ref="A2:C5" headerRowCount="1" totalsRowCount="1".*name="TableStyleMedium2".*showRowStripes="1"/);
  assert.match(text("xl/worksheets/sheet1.xml"), /<tablePart [^>]*"rId1"/);
  assert.match(text("xl/worksheets/_rels/sheet1.xml.rels"), /tables\/table1\.xml/);
});

test("sparklines of XLSB files keep their colors, limits, and cells", () => {
  const color = (red, green, blue) => rgb(red, green, blue);
  const flags = (2 << 1) | (1 << 4) | (1 << 8) | (1 << 13);
  const group = part(1041, longs(0), words(flags), color(1, 2, 3), color(255, 0, 0), ...Array.from({ length: 6 }, () => color(0, 0, 0)), doubles(0, 0, 1.5), longs(1));
  const area = Buffer.concat([bytes(0x25), longs(0, 0), words(0, 2)]);
  const line = part(1043, longs(2 | 4), longs(1), longs(0), longs(1), longs(4, 4, 3, 3), longs(1), longs(0), longs(area.length, 0), area);
  const files = {
    "xl/workbook.bin": { content: part(156, longs(0, 1), wide("rId1"), wide("S")) },
    "xl/_rels/workbook.bin.rels": { content: '<Relationship Id="rId1" Target="worksheets/sheet1.bin"/>' },
    "xl/worksheets/sheet1.bin": { content: Buffer.concat([group, line, part(1042)]) },
  };
  const source = { ...files };
  addParts(files);
  const xml = String(files["xl/worksheets/sheet1.xml"].content);
  assert.match(xml, /<sparklineGroup type="column" displayEmptyCellsAs="span" lineWeight="1.5"[^>]*high="1"[^>]*negative="1"[^>]*maxAxisType="group" minAxisType="custom"/);
  assert.match(xml, /<colorSeries rgb="FF010203"\/><colorNegative rgb="FFff0000"\/>/i);
  // ONLYOFFICE calls a limit its own and still writes the number that it is held to.
  const held = { ...source, "xl/worksheets/sheet1.bin": { content: Buffer.concat([part(1041, longs(0), words((2 << 1) | (1 << 11) | (1 << 12)), color(1, 2, 3), color(255, 0, 0), ...Array.from({ length: 6 }, () => color(0, 0, 0)), doubles(9, 0, 1.5), longs(1)), line, part(1042)]) } };
  addParts(held);
  assert.match(String(held["xl/worksheets/sheet1.xml"].content), /maxAxisType="custom" minAxisType="individual"/);
  assert.match(xml, /<sparkline><f>\$A\$1:\$C\$1<\/f><sqref>D5<\/sqref><\/sparkline><\/sparklines><\/sparklineGroup>/);
});

test("shadows, depth, patterns, and bent words of XLS files are read", () => {
  const short = (id, value) => Buffer.concat([words(id), longs(value)]);
  const read = (number, count, ...properties) => {
    const drawn = shape(0xf004, 0, shape(0xf00a, number, longs(1, 0)), shape(0xf00b, count, ...properties), shape(0xf010, 0, words(0, 1, 0, 2, 0, 3, 0, 5, 0)), shape(0xf011, 0));
    return collect(XlsObjects.collector, [[0xec, drawn], [0x5d, words(0x15, 18, 30, 1)]], { fontOf: () => null }, [dots]).items[0];
  };
  const rows = [0xff, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80];
  const dib = Buffer.concat([longs(40, 8, 8), words(1, 1), Buffer.alloc(24), longs(0xffffff, 0), ...rows.reverse().map((row) => bytes(row ^ 255, 0, 0, 0))]);
  const dots = { type: "dib", data: new Uint8Array(dib) };
  const shadow = read(1, 5, short(0x181, 0x0000ff), short(0x201, 0x00ff00), short(0x205, 19050), short(0x206, 9525), short(0x23f, 0x20002)).shape;
  assert.deepEqual([shadow.fill, shadow.shadow.color, shadow.shadow.dx, shadow.shadow.dy], ["#ff0000", "#00ff00", 2, 1]);
  const deep = read(1, 3, short(0x285, 95250), short(0x2bf, 0x80008), short(0x2c0, 30 * 65536)).shape;
  assert.deepEqual([deep.depth, deep.view.lon], [10, 30]);
  const pattern = read(1, 4, short(0x180, 1), short(0x181, 0x0000ff), short(0x183, 0xffffff), short(0x186, 1)).shape.pattern;
  assert.equal(pattern.front, "#ff0000");
  assert.match(pattern.dots, /^(ff80808080808080|007f7f7f7f7f7f7f)$/);
  const text = Buffer.from("Wave\0", "utf16le");
  const waved = read(156, 3, short(0x80c0, text.length), short(0x181, 0x0000ff), short(0xc3, 24 * 65536), text);
  assert.deepEqual([waved.type, waved.text, waved.runs[0].size, waved.bend.number], ["text", "Wave", 24, 156]);
});

test("a list of an XLS shape whose size leaves out its first bytes is read whole", () => {
  const short = (id, value) => Buffer.concat([words(id), longs(value)]);
  const points = Buffer.concat([words(3, 3, 4), words(0, 0, 100, 0, 100, 50)]);
  const steps = Buffer.concat([words(4, 4, 2), words(0x4000, 0x0002, 0x6001, 0x8000)]);
  const properties = Buffer.concat([short(0x8145, points.length - 6), short(0x8146, steps.length - 6), short(0x181, 0x0000ff), points, steps]);
  const drawn = shape(0xf004, 0, shape(0xf00a, 0, longs(1, 0)), shape(0xf00b, 3, properties), shape(0xf010, 0, words(0, 1, 0, 2, 0, 3, 0, 5, 0)), shape(0xf011, 0));
  const { items } = collect(XlsObjects.collector, [[0xec, drawn], [0x5d, words(0x15, 18, 30, 1)]], { fontOf: () => null }, []);
  assert.deepEqual(items[0].shape.path.paths[0].commands, [["M", 0, 0], ["L", 100, 0], ["L", 100, 50], ["Z"]]);
});
