import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { DOMParser } from "@xmldom/xmldom";
import test from "node:test";
import JSZip from "jszip";
import { zipStore } from "./zip-store.mjs";
import { CellStyles } from "./load-scripts.mjs";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const binary = require("../docs/binary-sheet.js");

globalThis.DOMParser = DOMParser;

function record(op, payload) {
  const body = Buffer.from(payload);
  const header = Buffer.alloc(4);
  header.writeUInt16LE(op, 0);
  header.writeUInt16LE(body.length, 2);
  return Buffer.concat([header, body]);
}

function u16(value) {
  const bytes = Buffer.alloc(2);
  bytes.writeUInt16LE(value, 0);
  return bytes;
}

function biffWorkbook() {
  const row = Buffer.alloc(16);
  row.writeUInt16LE(4, 0);
  row.writeUInt16LE(0x20, 12);
  const pane = Buffer.alloc(10);
  pane.writeUInt16LE(2, 0);
  pane.writeUInt16LE(1, 2);
  pane.writeUInt16LE(1, 4);
  pane.writeUInt16LE(2, 6);
  const split = Buffer.alloc(10);
  split.writeUInt16LE(3, 0);
  split.writeUInt16LE(3, 2);
  const stream = Buffer.concat([
    record(0x0809, Buffer.concat([u16(0x0600), u16(0x0005)])),
    record(0x0809, Buffer.concat([u16(0x0600), u16(0x0010)])),
    record(0x0208, row),
    record(0x0041, pane),
    record(0x023e, u16(0x0008)),
    record(0x0809, Buffer.concat([u16(0x0600), u16(0x0010)])),
    record(0x0041, split),
    record(0x023e, u16(0)),
  ]);
  return {
    SheetNames: ["First", "Second"],
    Sheets: { First: {}, Second: {} },
    cfb: {
      FullPaths: ["Root Entry/", "Root Entry/Workbook"],
      FileIndex: [{}, { content: stream }],
    },
  };
}

const contentXml = `<?xml version="1.0"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
  <office:body>
    <office:spreadsheet>
      <table:table table:name="Budget">
        <table:table-column table:number-columns-repeated="2"/>
        <table:table-column table:visibility="collapse"/>
        <table:table-row-group>
          <table:table-row>
            <table:table-cell office:value="1"/>
          </table:table-row>
          <table:table-row table:visibility="collapse" table:number-rows-repeated="2"/>
        </table:table-row-group>
      </table:table>
    </office:spreadsheet>
  </office:body>
</office:document-content>`;

const settingsXml = `<?xml version="1.0"?>
<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0">
  <office:settings>
    <config:config-item-set config:name="ooo:view-settings">
      <config:config-item-map-indexed config:name="Views">
        <config:config-item-map-entry>
          <config:config-item-map-named config:name="Tables">
            <config:config-item-map-entry config:name="Budget">
              <config:config-item config:name="HorizontalSplitMode" config:type="short">2</config:config-item>
              <config:config-item config:name="HorizontalSplitPosition" config:type="int">1</config:config-item>
              <config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item>
              <config:config-item config:name="VerticalSplitPosition" config:type="int">2</config:config-item>
            </config:config-item-map-entry>
          </config:config-item-map-named>
        </config:config-item-map-entry>
      </config:config-item-map-indexed>
    </config:config-item-set>
  </office:settings>
</office:document-settings>`;

test("BIFF hints restore a hidden row and a frozen pane", () => {
  const workbook = biffWorkbook();
  binary.applyBiff(workbook);
  assert.equal(workbook.Sheets.First["!rows"][4].hidden, true);
  assert.deepEqual(workbook.Sheets.First["!pane"], { cols: 2, rows: 1, topRow: 1, topCol: 2 });
  assert.equal(workbook.Sheets.Second["!pane"], undefined);
  assert.equal(workbook.Sheets.Second["!rows"], undefined);
});

test("ODS package XML restores hidden rows, hidden columns, and freeze", async () => {
  const hints = binary.odsSheetHints(contentXml, settingsXml);
  assert.deepEqual(hints[0].hiddenRows, [1, 2]);
  assert.deepEqual(hints[0].hiddenCols, [2]);
  assert.deepEqual(hints[0].pane, { rows: 1, cols: 2, topRow: 1, topCol: 2 });
  const zip = zipStore({ "content.xml": contentXml, "settings.xml": settingsXml, "skip.txt": "no" });
  const files = await binary.zipText(zip, ["content.xml", "missing.xml"]);
  assert.equal(files.get("content.xml").includes("Budget"), true);
  assert.equal(files.has("missing.xml"), false);
  const workbook = { SheetNames: ["Budget"], Sheets: { Budget: { "!ref": "A1:C3" } }, cfb: { leftover: true } };
  await binary.prepare(workbook, zip, "ods");
  assert.equal(workbook.Sheets.Budget["!rows"][1].hidden, true);
  assert.equal(workbook.Sheets.Budget["!rows"][2].hidden, true);
  assert.equal(workbook.Sheets.Budget["!cols"][2].hidden, true);
  assert.equal(workbook.Sheets.Budget["!pane"].rows, 1);
  assert.equal(workbook.cfb, undefined);
});

test("stored panes are used when the workbook has no worksheet XML", () => {
  const pane = { rows: 2, cols: 1, topRow: 2, topCol: 1 };
  const workbook = { SheetNames: ["Sheet1"], Sheets: { Sheet1: { "!pane": pane } } };
  assert.deepEqual(CellStyles.freezePanes(workbook), [pane]);
});

test("xls and xlsb notes and hidden columns survive a SheetJS round trip", () => {
  const source = {
    SheetNames: ["Sheet1"],
    Sheets: {
      Sheet1: {
        "!ref": "A1:B1",
        "!cols": [{ hidden: true }, { wch: 10 }],
        A1: { t: "s", v: "Noted", c: [{ a: "Ada", t: "Look here" }] },
        B1: { t: "s", v: "Open" },
      },
    },
  };
  for (const bookType of ["xls", "xlsb"]) {
    const bytes = XLSX.write(source, { bookType, type: "buffer" });
    const workbook = XLSX.read(bytes, { type: "buffer", cellComments: true, cellStyles: true });
    const sheet = workbook.Sheets.Sheet1;
    assert.equal(sheet.A1.c[0].t, "Look here", bookType);
    assert.equal(sheet["!cols"][0].hidden, true, bookType);
    assert.equal(sheet["!cols"][1].hidden, false, bookType);
  }
});

const plainBook = (bookType) => {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([["kept", 7]]), "One");
  return XLSX.write(workbook, { bookType, type: "buffer" });
};

async function opens(bytes, kind) {
  assert.throws(() => XLSX.read(bytes, { type: "array", cellStyles: true }), kind);
  const workbook = await binary.read(new Uint8Array(bytes), { type: "array", cellStyles: true }, kind);
  assert.equal(workbook.Sheets.One.A1.v, "kept", kind);
  assert.equal(workbook.Sheets.One.B1.v, 7, kind);
}

test("a file with an empty part and lengths behind the parts opens", async () => {
  const zip = await JSZip.loadAsync(plainBook("xlsx"));
  zip.file("docProps/thumbnail.wmf", "");
  const bytes = await zip.generateAsync({ type: "nodebuffer", streamFiles: true });
  // The empty part has no length in front of it, and SheetJS would look for its end forever.
  const at = bytes.indexOf("docProps/thumbnail.wmf") - 30;
  assert.equal(bytes.readUInt16LE(at + 6) & 8, 8);
  for (const compression of ["STORE", "DEFLATE"]) {
    const file = await zip.generateAsync({ type: "nodebuffer", streamFiles: true, compression });
    const workbook = await binary.read(new Uint8Array(file), { type: "array" }, "xlsx");
    assert.equal(workbook.Sheets.One.A1.v, "kept", compression);
  }
});

test("files that leave out or add harmless parts open", async () => {
  const ods = await JSZip.loadAsync(plainBook("ods"));
  ods.remove("styles.xml");
  await opens(await ods.generateAsync({ type: "nodebuffer" }), "ods");

  // ONLYOFFICE writes the colors that were used last into the styles.
  const xlsb = await JSZip.loadAsync(plainBook("xlsb"));
  const styles = await xlsb.file("xl/styles.bin").async("nodebuffer");
  xlsb.file("xl/styles.bin", Buffer.concat([styles.subarray(0, 3), Buffer.from("b90400b40408050000001122 33ffba0400".replaceAll(" ", ""), "hex"), styles.subarray(3)]));
  await opens(await xlsb.generateAsync({ type: "nodebuffer" }), "xlsb");

  const theme = new JSZip();
  theme.file("[Content_Types].xml", "<Types/>");
  theme.file("theme/theme/theme1.xml", '<a:theme xmlns:a="x"><a:themeElements><a:clrScheme name="x"></a:clrScheme></a:themeElements></a:theme>');
  const { CFB } = XLSX;
  const file = CFB.read(plainBook("biff8"), { type: "buffer" });
  const content = Buffer.from(CFB.find(file, "Workbook").content);
  const first = 4 + content.readUInt16LE(2);
  const added = record(0x0896, Buffer.concat([Buffer.from([0x96, 0x08]), Buffer.alloc(14), await theme.generateAsync({ type: "nodebuffer" })]));
  // The places of the sheets move with the new record.
  for (let at = 0; at + 4 <= content.length; at += 4 + content.readUInt16LE(at + 2))
    if (content.readUInt16LE(at) === 0x0085) content.writeUInt32LE(content.readUInt32LE(at + 4) + added.length, at + 4);
  const changed = CFB.utils.cfb_new();
  CFB.utils.cfb_add(changed, "/Workbook", Buffer.concat([content.subarray(0, first), added, content.subarray(first)]));
  await opens(CFB.write(changed, { type: "buffer" }), "xls");
});
