// Opens whole files the way the viewer does: bytes in, cell text out.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import test from "node:test";
import vm from "node:vm";
import { zipStore } from "./zip-store.mjs";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const { csvField, decodeCsv, detectDelimiter, parseDelimited } = require("../docs/csv-text.js");

const ROWS = [["이름", "수량"], ["사과, 배", 1200], ['2" 파이프', -3.5]];
// "이름,도시\n홍길동,서울" in CP949.
const CP949 = Uint8Array.from([
  0xc0, 0xcc, 0xb8, 0xa7, 0x2c, 0xb5, 0xb5, 0xbd, 0xc3, 0x0a,
  0xc8, 0xab, 0xb1, 0xe6, 0xb5, 0xbf, 0x2c, 0xbc, 0xad, 0xbf, 0xef,
]);

function openText(bytes, ext) {
  const text = decodeCsv(bytes);
  return parseDelimited(text, detectDelimiter(text, ext)).rows;
}

// Runs docs/parse-worker.js with the options app.js sends.
async function openWorkbook(bytes, ext) {
  const replies = [];
  const self = {
    importScripts: () => {
      self.XLSX = XLSX;
      self.BinarySheet = require("../docs/binary-sheet.js");
      self.CellPack = require("../docs/cell-pack.js");
    },
    postMessage: (message) => replies.push(message),
  };
  vm.runInNewContext(
    readFileSync(new URL("../docs/parse-worker.js", import.meta.url), "utf8"),
    { self },
  );
  await self.onmessage({
    data: {
      input: bytes,
      kind: ext,
      options: {
        type: "array",
        cellFormula: true,
        cellText: true,
        cellComments: true,
        cellHTML: false,
        cellStyles: true,
        bookFiles: ["xlsx", "xlsm", "cell", "xls"].includes(ext),
      },
    },
  });
  assert.equal(replies.length, 2);
  assert.equal(replies[0].started, true);
  return replies[1];
}

function written(bookType) {
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet(ROWS);
  sheet.C2 = { t: "n", v: 2400, f: "B2*2" };
  sheet["!ref"] = "A1:C3";
  XLSX.utils.book_append_sheet(workbook, sheet, "매출");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([["둘째"]]), "Sheet2");
  return new Uint8Array(XLSX.write(workbook, { type: "array", bookType }));
}

test("text files decode from UTF-8, UTF-16, and CP949", () => {
  const text = "이름,도시\n홍길동,서울";
  const expected = [["이름", "도시"], ["홍길동", "서울"]];
  const utf16le = Buffer.from(`\uFEFF${text}`, "utf16le");
  const files = {
    "UTF-8": Buffer.from(text),
    "UTF-8 with BOM": Buffer.from(`\uFEFF${text}`),
    "UTF-16LE": utf16le,
    "UTF-16BE": Buffer.from(utf16le).swap16(),
    CP949,
  };
  for (const [name, bytes] of Object.entries(files))
    assert.deepEqual(openText(new Uint8Array(bytes), "csv"), expected, name);
  assert.equal(decodeCsv(new Uint8Array()), "");
});

test("the delimiter is found outside quoted text", () => {
  assert.equal(detectDelimiter("a;b;c\n1;2;3", "csv"), ";");
  assert.equal(detectDelimiter("a|b\n1|2", "txt"), "|");
  assert.equal(detectDelimiter("a\tb", "txt"), "\t");
  assert.equal(detectDelimiter('"1,2,3,4";b\n"5,6,7,8";d', "csv"), ";");
  assert.equal(detectDelimiter('"say ""a,b,c""";x', "csv"), ";");
  assert.equal(detectDelimiter("one column", "csv"), ",");
  // A TSV stays tab separated even when its values hold more commas.
  assert.equal(detectDelimiter("1,2,3\t4,5,6", "tsv"), "\t");
});

test("exported fields read back as the same text", () => {
  const values = ["plain", "a,b", 'say "hi"', "two\nlines", "cr\rhere", "", " space ", "한글"];
  const line = values.map(csvField).join(",");
  assert.deepEqual(parseDelimited(line, ",").rows, [values]);
  assert.equal(csvField("plain"), "plain");
});

for (const ext of ["xlsx", "xlsm", "xlsb", "xls", "ods"]) {
  test(`${ext} files keep Korean text, numbers, formulas, and sheet names`, async () => {
    const { workbook, error } = await openWorkbook(written(ext), ext);
    assert.equal(error, undefined);
    assert.deepEqual([...workbook.SheetNames], ["매출", "Sheet2"]);
    const sheet = workbook.Sheets["매출"];
    assert.equal(sheet.A1.v, "이름");
    assert.equal(sheet.A2.v, "사과, 배");
    assert.equal(sheet.A3.v, '2" 파이프');
    assert.equal(sheet.B2.v, 1200);
    assert.equal(sheet.B3.w, "-3.5");
    assert.equal(sheet.C2.v, 2400);
    // SheetJS does not round-trip formulas through XLSB and XLS.
    if (!["xlsb", "xls"].includes(ext)) assert.equal(sheet.C2.f, "B2*2");
    assert.equal(workbook.Sheets.Sheet2.A1.v, "둘째");
  });
}

test("HanCell rich text with hs:size opens as plain text", async () => {
  const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const pkg = "http://schemas.openxmlformats.org/package/2006";
  const head = '<?xml version="1.0" encoding="UTF-8"?>';
  const bytes = new Uint8Array(zipStore({
    "[Content_Types].xml": `${head}<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`,
    "_rels/.rels": `${head}<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `${head}<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="한셀" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `${head}<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    "xl/sharedStrings.xml": `${head}<sst xmlns="${main}" xmlns:hs="http://schemas.haansoft.com/office/spreadsheet/8.0" count="1" uniqueCount="1"><si><r><rPr><b/><sz val="11"/><hs:size val="1100"/></rPr><t>굵은</t></r><r><t xml:space="preserve"> 글자</t></r></si></sst>`,
    "xl/worksheets/sheet1.xml": `${head}<worksheet xmlns="${main}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>`,
  }));
  const { workbook, error } = await openWorkbook(bytes, "cell");
  assert.equal(error, undefined);
  assert.equal(workbook.Sheets["한셀"].A1.v, "굵은 글자");
});

test("a damaged workbook reports an error instead of throwing", async () => {
  const damaged = written("xlsx").slice(0, 600);
  const reply = await openWorkbook(damaged, "xlsx");
  assert.equal(reply.workbook, undefined);
  assert.ok(reply.error.length > 0);
});
