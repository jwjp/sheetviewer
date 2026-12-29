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
  assert.equal(CellStyles.validationMessage(rules, 1, 1, "ko"), "목록: Yes, No, Maybe");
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
          <xdr:sp><xdr:txBody><a:p><a:r><a:rPr sz="1800" b="1"><a:solidFill><a:srgbClr val="C0392B"/></a:solidFill></a:rPr><a:t>Hello drawing</a:t></a:r></a:p></xdr:txBody></xdr:sp>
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
  assert.equal(text.runs[0].size, 18);
  assert.equal(text.runs[0].bold, true);
  assert.equal(text.runs[0].color, "#C0392B");
  assert.equal(text.extCx, 1828800);
  assert.equal(chart.type, "image");
  assert.equal(chart.chart, true);
  assert.ok(chart.url);
  assert.equal(objects.urls.length, 2);
});

function xmlText(value) {
  return String(value).replace(/[&<>]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[ch]));
}

function numCache(values) {
  const points = values.map((value, index) => (
    value == null ? "" : `<c:pt idx="${index}"><c:v>${xmlText(value)}</c:v></c:pt>`
  )).join("");
  return `<c:numCache><c:ptCount val="${values.length}"/>${points}</c:numCache>`;
}

function strCache(values) {
  const points = values.map((value, index) => (
    `<c:pt idx="${index}"><c:v>${xmlText(value)}</c:v></c:pt>`
  )).join("");
  return `<c:strCache><c:ptCount val="${values.length}"/>${points}</c:strCache>`;
}

function chartSeries({ name, tx, cats, values, order = 0, formula = "Sheet1!$B$2:$B$4" }) {
  const label = tx || `<c:v>${xmlText(name)}</c:v>`;
  const categories = cats
    ? `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$9</c:f>${strCache(cats)}</c:strRef></c:cat>`
    : "";
  return `<c:ser>
      <c:idx val="${order}"/><c:order val="${order}"/>
      <c:tx>${label}</c:tx>
      ${categories}
      <c:val><c:numRef><c:f>${xmlText(formula)}</c:f>${numCache(values)}</c:numRef></c:val>
    </c:ser>`;
}

function chartSpace(plot, title = "") {
  const heading = title
    ? `<c:title><c:tx><c:rich><a:p><a:r><a:t>${xmlText(title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>`
    : "";
  return `<?xml version="1.0" encoding="UTF-8"?>
    <c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${REL}">
      <c:chart>${heading}<c:plotArea>${plot}</c:plotArea></c:chart>
    </c:chartSpace>`;
}

function chartBook(charts) {
  const anchors = charts.map((chart, index) => `
    <xdr:twoCellAnchor>
      <xdr:from><xdr:col>${index}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
      <xdr:to><xdr:col>${index + 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
      <xdr:graphicFrame>
        <xdr:nvGraphicFramePr><xdr:cNvPr id="${index + 1}" name="${xmlText(chart.name)}"/></xdr:nvGraphicFramePr>
        <a:graphic><a:graphicData><c:chart r:id="rId${index + 1}"/></a:graphicData></a:graphic>
      </xdr:graphicFrame>
    </xdr:twoCellAnchor>`).join("");
  const rels = charts.map((chart, index) => (
    `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${index + 1}.xml"/>`
  )).join("");
  const files = {
    "xl/workbook.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <workbook xmlns="${MAIN}" xmlns:r="${REL}">
        <sheets><sheet name="Charts" sheetId="1" r:id="rId1"/></sheets>
      </workbook>`,
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
      </Relationships>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData/><drawing r:id="rId1"/></worksheet>`,
    "xl/worksheets/_rels/sheet1.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
      </Relationships>`,
    "xl/drawings/drawing1.xml": `<?xml version="1.0" encoding="UTF-8"?>
      <xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${REL}" xmlns:c="${C}">${anchors}</xdr:wsDr>`,
    "xl/drawings/_rels/drawing1.xml.rels": `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">${rels}</Relationships>`,
  };
  charts.forEach((chart, index) => {
    files[`xl/charts/chart${index + 1}.xml`] = chart.xml;
    if (!chart.preview) return;
    files[`xl/charts/_rels/chart${index + 1}.xml.rels`] = `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="${PKG}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/preview${index}.png"/>
      </Relationships>`;
    files[`xl/media/preview${index}.png`] = PNG;
  });
  const objects = CellObjects.extract(readWorkbook(packageFiles(files)));
  return Object.fromEntries(objects.sheets[0].items.map((item) => [item.name, item]));
}

function marked(svg, tag) {
  return [...svg.matchAll(new RegExp(`<${tag}\\b([^>]*)\\/?>`, "g"))].map((match) => {
    const attrs = {};
    for (const part of match[1].matchAll(/([\w:-]+)="([^"]*)"/g)) attrs[part[1]] = part[2];
    return attrs;
  }).filter((attrs) => "data-value" in attrs || "data-series" in attrs);
}

test("cached chart series draw bar, line, and pie charts", () => {
  const many = Array.from({ length: 241 }, (_, index) => index + 1);
  const items = chartBook([
    {
      name: "Columns",
      xml: chartSpace(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
        ${chartSeries({ name: "East", cats: ["Jan", "Feb"], values: [10, 30], order: 0 })}
        ${chartSeries({ name: "West", cats: ["Jan", "Feb"], values: [5, 15], order: 1 })}
        </c:barChart>
        <c:catAx><c:title><c:tx><c:v>Month</c:v></c:tx></c:title></c:catAx>
        <c:valAx><c:title><c:tx><c:v>Amount</c:v></c:tx></c:title></c:valAx>`, "Sales"),
    },
    {
      name: "Gap",
      xml: chartSpace(`<c:barChart><c:barDir val="col"/>
        ${chartSeries({ name: "East", cats: ["Jan", "Feb", "Mar"], values: [10, null, 30] })}
        </c:barChart>`),
    },
    {
      name: "Bars",
      xml: chartSpace(`<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/>
        ${chartSeries({ name: "East", cats: ["Jan", "Feb"], values: [1, 3] })}
        </c:barChart>`),
    },
    {
      name: "Stacked",
      xml: chartSpace(`<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>
        ${chartSeries({ name: "East", cats: ["Jan"], values: [2], order: 0 })}
        ${chartSeries({ name: "West", cats: ["Jan"], values: [2], order: 1 })}
        </c:barChart>`),
    },
    {
      name: "Share",
      xml: chartSpace(`<c:barChart><c:barDir val="col"/><c:grouping val="percentStacked"/>
        ${chartSeries({ name: "East", cats: ["Jan", "Feb"], values: [1, 1], order: 0 })}
        ${chartSeries({ name: "West", cats: ["Jan", "Feb"], values: [3, 1], order: 1 })}
        </c:barChart>`),
    },
    {
      name: "Trend",
      xml: chartSpace(`<c:lineChart><c:grouping val="standard"/>
        ${chartSeries({
          tx: `<c:strRef><c:strCache><c:pt idx="0"><c:v>Cached</c:v></c:pt></c:strCache></c:strRef>`,
          cats: ["Jan", "Feb"],
          values: [0, 10],
        })}
        </c:lineChart>`),
    },
    {
      name: "Broken",
      xml: chartSpace(`<c:lineChart>
        ${chartSeries({ name: "East", cats: ["Jan", "Feb", "Mar"], values: [1, null, 4] })}
        </c:lineChart>`),
    },
    {
      name: "Combo",
      xml: chartSpace(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
        ${chartSeries({ name: "East", cats: ["Jan"], values: [10] })}
        </c:barChart>
        <c:lineChart><c:grouping val="standard"/>
        ${chartSeries({ name: "West", cats: ["Jan"], values: [30] })}
        </c:lineChart>`),
    },
    {
      name: "Parts",
      xml: chartSpace(`<c:pieChart>
        ${chartSeries({ name: "East", cats: ["A<B & C", "Feb"], values: [1, 3] })}
        </c:pieChart>`),
    },
    {
      name: "Whole",
      xml: chartSpace(`<c:pieChart>${chartSeries({ name: "East", cats: ["Only"], values: [5] })}</c:pieChart>`),
    },
    {
      name: "Ring",
      xml: chartSpace(`<c:doughnutChart>
        ${chartSeries({ name: "East", cats: ["Jan", "Feb"], values: [1, 1] })}
        </c:doughnutChart>`),
    },
    {
      name: "Flat",
      xml: chartSpace(`<c:bar3DChart><c:barDir val="col"/>
        ${chartSeries({ name: "East", cats: ["Jan"], values: [4] })}
        </c:bar3DChart>`),
    },
    {
      name: "Ordered",
      xml: chartSpace(`<c:barChart><c:barDir val="col"/>
        ${chartSeries({ name: "Second", cats: ["Jan"], values: [1], order: 1 })}
        ${chartSeries({ name: "First", cats: ["Jan"], values: [9], order: 0 })}
        </c:barChart>`),
    },
    {
      name: "Stored",
      xml: chartSpace(`<c:barChart><c:barDir val="col"/>
        ${chartSeries({ name: "East", cats: ["Jan"], values: [4], formula: "SUM(1,999)" })}
        </c:barChart>`, "Kept"),
    },
    {
      name: "Long",
      xml: chartSpace(`<c:lineChart>
        ${chartSeries({ name: "East", values: many })}
        </c:lineChart>`),
    },
    {
      name: "Previewed",
      preview: true,
      xml: chartSpace(`<c:barChart><c:barDir val="col"/>
        ${chartSeries({ name: "East", cats: ["Jan"], values: [8] })}
        </c:barChart>
        <a:blip r:embed="rId1"/>`),
    },
    {
      name: "Negative",
      xml: chartSpace(`<c:pieChart>${chartSeries({ name: "East", cats: ["Jan", "Feb"], values: [1, -2] })}</c:pieChart>`),
    },
    {
      name: "EmptyPie",
      xml: chartSpace(`<c:pieChart>${chartSeries({ name: "East", cats: ["Jan", "Feb"], values: [0, 0] })}</c:pieChart>`),
    },
    {
      name: "NoCache",
      xml: chartSpace(`<c:barChart><c:ser><c:tx><c:v>East</c:v></c:tx><c:val><c:numRef><c:f>Sheet1!$B$2</c:f><c:numCache><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser></c:barChart>`),
    },
    {
      name: "Area",
      xml: chartSpace(`<c:areaChart>${chartSeries({ name: "East", cats: ["Jan"], values: [6] })}</c:areaChart>`),
    },
  ]);

  assert.equal(items.Columns.chartData.kind, "bar");
  assert.equal(items.Columns.chartData.title, "Sales");
  assert.equal(items.Columns.chartData.categoryTitle, "Month");
  assert.equal(items.Columns.chartData.valueTitle, "Amount");
  assert.match(CellObjects.chartSvg(items.Columns.chartData), /data-axis="value"/);
  assert.match(CellObjects.chartSvg(items.Columns.chartData), />Month</);
  assert.deepEqual(data(items.Columns.chartData.categories), ["Jan", "Feb"]);
  assert.deepEqual(data(items.Columns.chartData.series.map((series) => series.name)), ["East", "West"]);
  assert.deepEqual(data(items.Columns.chartData.series[0].values), [10, 30]);
  const columns = marked(CellObjects.chartSvg(items.Columns.chartData), "rect");
  const eastJan = columns.find((bar) => bar["data-series"] === "0" && bar["data-index"] === "0");
  const eastFeb = columns.find((bar) => bar["data-series"] === "0" && bar["data-index"] === "1");
  assert.ok(Math.abs(Number(eastJan.height) / Number(eastFeb.height) - 10 / 30) < 0.02);

  assert.deepEqual(data(items.Gap.chartData.series[0].values), [10, null, 30]);
  const gap = marked(CellObjects.chartSvg(items.Gap.chartData), "rect");
  assert.equal(gap.some((bar) => bar["data-index"] === "1"), false);

  assert.equal(items.Bars.chartData.horizontal, true);
  const horizontal = marked(CellObjects.chartSvg(items.Bars.chartData), "rect");
  const narrow = horizontal.find((bar) => bar["data-value"] === "1");
  const wide = horizontal.find((bar) => bar["data-value"] === "3");
  assert.ok(Math.abs(Number(narrow.width) / Number(wide.width) - 1 / 3) < 0.02);

  const stacked = marked(CellObjects.chartSvg(items.Stacked.chartData), "rect");
  const lower = stacked.find((bar) => bar["data-series"] === "0");
  const upper = stacked.find((bar) => bar["data-series"] === "1");
  assert.equal(lower.height, upper.height);
  assert.ok(Number(upper.y) < Number(lower.y));

  const share = marked(CellObjects.chartSvg(items.Share.chartData), "rect");
  const small = share.find((bar) => bar["data-series"] === "0" && bar["data-index"] === "0");
  const large = share.find((bar) => bar["data-series"] === "1" && bar["data-index"] === "0");
  const left = share.find((bar) => bar["data-series"] === "0" && bar["data-index"] === "1");
  const right = share.find((bar) => bar["data-series"] === "1" && bar["data-index"] === "1");
  assert.ok(Math.abs(Number(small.height) / Number(large.height) - 1 / 3) < 0.02);
  assert.ok(Math.abs(Number(left.height) - Number(right.height)) < 0.2);
  assert.ok(Math.abs((Number(small.height) + Number(large.height)) - (Number(left.height) + Number(right.height))) < 0.3);

  assert.equal(items.Trend.chartData.kind, "line");
  assert.equal(items.Trend.chartData.series[0].name, "Cached");
  const trend = CellObjects.chartSvg(items.Trend.chartData).match(/points="([^"]+)"/)[1]
    .split(" ").map((pair) => Number(pair.split(",")[1]));
  assert.ok(trend[1] < trend[0]);

  const broken = CellObjects.chartSvg(items.Broken.chartData).match(/<polyline\b/g);
  assert.equal(broken.length, 2);

  assert.equal(items.Combo.chartData.series.map((series) => series.kind).join(","), "bar,line");
  const comboSvg = CellObjects.chartSvg(items.Combo.chartData);
  const comboBar = marked(comboSvg, "rect").find((bar) => bar["data-value"] === "10");
  const comboLine = Number(comboSvg.match(/points="([^"]+)"/)[1].split(",")[1]);
  assert.ok(comboLine < Number(comboBar.y));

  assert.equal(items.Parts.chartData.kind, "pie");
  const pie = CellObjects.chartSvg(items.Parts.chartData);
  assert.match(pie, /A&lt;B &amp; C/);
  assert.equal(pie.includes("A<B"), false);
  const slices = marked(pie, "path");
  assert.equal(slices.find((slice) => slice["data-value"] === "1").d.includes(" 0 0 1 "), true);
  assert.equal(slices.find((slice) => slice["data-value"] === "3").d.includes(" 0 1 1 "), true);
  assert.match(CellObjects.chartSvg(items.Whole.chartData), /<circle\b/);
  assert.equal(items.Ring.chartData.kind, "pie");
  assert.equal(marked(CellObjects.chartSvg(items.Ring.chartData), "path").length, 2);
  assert.equal(items.Flat.chartData.kind, "bar");
  assert.deepEqual(data(items.Ordered.chartData.series.map((series) => series.name)), ["First", "Second"]);

  assert.deepEqual(data(items.Stored.chartData.series[0].values), [4]);
  assert.equal(CellObjects.chartSvg(items.Stored.chartData).includes("999"), false);
  assert.equal(items.Long.chartData.truncated, true);
  assert.equal(items.Long.chartData.series[0].values.length, 240);
  assert.equal(items.Long.chartData.series[0].values[239], 240);
  assert.match(CellObjects.chartSvg(items.Long.chartData), /Not every cached point is shown/);

  assert.equal(items.Previewed.type, "image");
  assert.equal(items.Previewed.chart, true);
  assert.equal(items.Previewed.chartData, undefined);
  for (const name of ["Negative", "EmptyPie", "NoCache", "Area"]) {
    assert.equal(items[name].type, "chart");
    assert.equal(items[name].chartData, undefined);
  }
});
