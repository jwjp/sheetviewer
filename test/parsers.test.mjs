import assert from "node:assert/strict";
import test from "node:test";
import { CellObjects, CellStyles, data, XLSX } from "./load-scripts.mjs";
import { zipStore } from "./zip-store.mjs";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
  "base64",
);

function readWorkbook(files) {
  return XLSX.read(zipStore(files), {
    type: "buffer",
    cellFormula: true,
    cellStyles: true,
    cellHTML: false,
    bookFiles: true,
  });
}

function packageFiles(extra) {
  return {
    "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8"?>
      <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Default Extension="png" ContentType="image/png"/>
        <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
        <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
        <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
      </Types>`,
    "_rels/.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
      </Relationships>`,
    "xl/styles.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <styleSheet xmlns="${MAIN}">
        <fonts count="2">
          <font><sz val="11"/><name val="Calibri"/></font>
          <font><color rgb="FFFF0000"/><name val="Calibri"/></font>
        </fonts>
        <fills count="3">
          <fill><patternFill patternType="none"/></fill>
          <fill><patternFill patternType="gray125"/></fill>
          <fill><patternFill patternType="solid"><fgColor rgb="FF00AA55"/></patternFill></fill>
        </fills>
        <borders count="1"><border/></borders>
        <cellXfs count="2">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
          <xf numFmtId="0" fontId="0" fillId="2" borderId="0" applyFill="1"/>
        </cellXfs>
        <dxfs count="1"><dxf><font><color rgb="FFCC0000"/></font></dxf></dxfs>
      </styleSheet>`,
    ...extra,
  };
}

test("column styles continue past column 200", () => {
  const workbook = readWorkbook(packageFiles({
    "xl/workbook.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <workbook xmlns="${MAIN}" xmlns:r="${REL}">
        <sheets><sheet name="Wide" sheetId="1" r:id="rId1"/></sheets>
      </workbook>`,
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
      </Relationships>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="${MAIN}">
        <cols><col min="250" max="260" style="1"/></cols>
        <sheetData><row r="1"><c r="IP1"><v>1</v></c></row></sheetData>
      </worksheet>`,
  }));
  const styles = CellStyles.extract(workbook);
  assert.equal(styles.columnStyles[0].get(248), undefined);
  assert.equal(styles.columnStyles[0].get(249).backgroundColor, "#00AA55");
  assert.equal(styles.columnStyles[0].get(259).backgroundColor, "#00AA55");
  assert.equal(styles.columnStyles[0].get(260), undefined);
});

test("expression rules adjust relative references and reject unknown formulas", () => {
  const rules = [{
    type: "expression",
    formulas: ["A1>100"],
    style: { color: "#cc0000" },
    range: { s: { r: 0, c: 0 }, e: { r: 1, c: 0 } },
  }];
  const valueAt = (row) => ({ t: "n", v: row === 0 ? 150 : 40 });
  assert.equal(CellStyles.conditionalFormats(rules, 0, 0, valueAt(0), valueAt).color, "#cc0000");
  assert.equal(CellStyles.conditionalFormats(rules, 1, 0, valueAt(1), valueAt), null);

  const absolute = [{
    type: "expression",
    formulas: ["$A$1>100"],
    style: { color: "#cc0000" },
    range: { s: { r: 0, c: 0 }, e: { r: 1, c: 0 } },
  }];
  assert.equal(CellStyles.conditionalFormats(absolute, 1, 0, valueAt(1), valueAt).color, "#cc0000");

  const combined = [{
    type: "expression",
    formulas: ['AND(A1+5>=20,NOT(ISBLANK(A1)),EXACT(B1,"Yes"))'],
    style: { color: "#00aa55" },
    range: { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } },
  }];
  const cells = (row, column) => {
    if (column === 0) return { t: "n", v: 16 };
    if (column === 1) return { t: "s", v: "Yes" };
    return null;
  };
  assert.equal(CellStyles.conditionalFormats(combined, 0, 0, cells(0, 0), cells).color, "#00aa55");

  const unknown = [{
    type: "expression",
    formulas: ["SUM(A1:A2)>1"],
    style: { color: "#cc0000" },
    range: { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } },
  }];
  assert.equal(CellStyles.conditionalFormats(unknown, 0, 0, valueAt(0), valueAt), null);
});

test("sheet visibility, frozen panes, validation, and filters are read from worksheet XML", () => {
  const workbook = readWorkbook(packageFiles({
    "xl/workbook.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <workbook xmlns="${MAIN}" xmlns:r="${REL}">
        <sheets>
          <sheet name="Visible" sheetId="1" r:id="rId1"/>
          <sheet name="Hidden" sheetId="2" state="hidden" r:id="rId2"/>
          <sheet name="Very" sheetId="3" state="veryHidden" r:id="rId3"/>
        </sheets>
      </workbook>`,
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
        <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
      </Relationships>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="${MAIN}">
        <sheetViews><sheetView tabSelected="1">
          <pane xSplit="1" ySplit="2" topLeftCell="B3" state="frozen"/>
        </sheetView></sheetViews>
        <sheetData>
          <row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1"><v>10</v></c></row>
          <row r="2" hidden="1"><c r="A2" t="inlineStr"><is><t>Keep</t></is></c><c r="B2"><v>20</v></c></row>
        </sheetData>
        <autoFilter ref="A1:B2">
          <filterColumn colId="0"><filters><filter val="Keep"/></filters></filterColumn>
        </autoFilter>
        <dataValidations count="1">
          <dataValidation type="list" sqref="B2:B10"><formula1>"Yes,No,Maybe"</formula1></dataValidation>
        </dataValidations>
      </worksheet>`,
    "xl/worksheets/sheet2.xml": `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${MAIN}"><sheetData/></worksheet>`,
    "xl/worksheets/sheet3.xml": `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${MAIN}"><sheetData/></worksheet>`,
  }));
  assert.deepEqual(CellStyles.sheetStates(workbook), ["visible", "hidden", "veryHidden"]);
  assert.deepEqual(data(CellStyles.freezePanes(workbook)[0]), { rows: 2, cols: 1, topRow: 2, topCol: 1 });
  const filters = CellStyles.filters(workbook);
  assert.equal(filters[0][0].r1, 1);
  assert.match(filters[0][0].summary, /Keep/);
  const rules = CellStyles.validations(workbook)[0];
  assert.equal(CellStyles.validationMessage(rules, 1, 1), "List: Yes, No, Maybe");
  assert.equal(CellStyles.validationMessage(rules, 0, 0), "");
});

test("drawings place images and chart previews from xlsx packages", () => {
  const workbook = readWorkbook(packageFiles({
    "xl/workbook.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <workbook xmlns="${MAIN}" xmlns:r="${REL}">
        <sheets><sheet name="Pictures" sheetId="1" r:id="rId1"/></sheets>
      </workbook>`,
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
      </Relationships>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="${MAIN}" xmlns:r="${REL}">
        <sheetData/>
        <drawing r:id="rId1"/>
      </worksheet>`,
    "xl/worksheets/_rels/sheet1.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
      </Relationships>`,
    "xl/drawings/drawing1.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${REL}" xmlns:c="${C}">
        <xdr:twoCellAnchor>
          <xdr:from><xdr:col>1</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
          <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
          <xdr:pic>
            <xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/></xdr:nvPicPr>
            <xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill>
          </xdr:pic>
        </xdr:twoCellAnchor>
        <xdr:oneCellAnchor>
          <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
          <xdr:ext cx="1828800" cy="914400"/>
          <xdr:sp><xdr:txBody><a:p><a:r><a:t>Hello drawing</a:t></a:r></a:p></xdr:txBody></xdr:sp>
        </xdr:oneCellAnchor>
        <xdr:twoCellAnchor>
          <xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
          <xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
          <xdr:graphicFrame>
            <xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Sales"/></xdr:nvGraphicFramePr>
            <a:graphic><a:graphicData><c:chart r:id="rId2"/></a:graphicData></a:graphic>
          </xdr:graphicFrame>
        </xdr:twoCellAnchor>
      </xdr:wsDr>`,
    "xl/drawings/_rels/drawing1.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
      </Relationships>`,
    "xl/media/image1.png": PNG,
    "xl/charts/chart1.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${REL}">
        <c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart>
        <a:blip r:embed="rId1"/>
      </c:chartSpace>`,
    "xl/charts/_rels/chart1.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/preview.png"/>
      </Relationships>`,
    "xl/media/preview.png": PNG,
  }));
  const objects = CellObjects.extract(workbook);
  const items = objects.sheets[0].items;
  const image = items.find((item) => item.name === "Logo");
  const text = items.find((item) => item.type === "text");
  const chart = items.find((item) => item.name === "Sales");
  assert.equal(image.type, "image");
  assert.equal(image.row, 2);
  assert.equal(image.col, 1);
  assert.equal(image.toRow, 6);
  assert.equal(image.toCol, 3);
  assert.equal(image.colOff, 9525);
  assert.equal(text.text, "Hello drawing");
  assert.equal(text.extCx, 1828800);
  assert.equal(chart.type, "image");
  assert.equal(chart.chart, true);
  assert.ok(chart.url);
  assert.equal(objects.urls.length, 2);
});
