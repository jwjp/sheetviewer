import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const logic = require("../docs/sheet-logic.js");
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const calc = require("../docs/formula-calc.js");

function engine(workbook, options = {}) {
  return calc.create(workbook, {
    maxRows: 100000,
    maxCols: 1024,
    columnName: logic.columnName,
    decodeRange: (ref) => XLSX.utils.decode_range(ref),
    format: (pattern, value) => XLSX.SSF.format(pattern, value),
    ...options,
  });
}

test("session calculation uses stored inputs and leaves saved values unchanged", () => {
  const data = {
    "!ref": "A1:C3",
    A1: { t: "n", v: 2 },
    A2: { t: "n", v: 3 },
    B1: { t: "n", v: 10, f: "A1+A2" },
    C1: { t: "n", v: 0, f: "B1*2" },
    C2: { t: "n", v: 9, f: "SUM(Other!A1:A2)" },
    C3: { t: "s", v: "saved", f: "IF(A1>1,\"yes\",\"no\")" },
  };
  const other = { "!ref": "A1:A2", A1: { t: "n", v: 4 }, A2: { t: "n", v: 6 } };
  const workbook = { SheetNames: ["Data", "Other"], Sheets: { Data: data, Other: other } };
  const session = engine(workbook);
  assert.equal(session.text("Data", 0, 1), "5");
  assert.equal(session.text("Data", 0, 2), "10");
  assert.equal(session.text("Data", 1, 2), "10");
  assert.equal(session.text("Data", 2, 2), "yes");
  assert.equal(session.number("Data", 0, 1), 5);
  assert.equal(session.text("Data", 0, 0), null);
  assert.equal(data.B1.v, 10);
  assert.equal(data.A1.v, 2);
});

test("a formula the engine cannot calculate keeps its saved value", () => {
  const sheet = {
    "!ref": "A1:B2",
    A1: { t: "n", v: 1, f: "B1" },
    B1: { t: "n", v: 4, f: "A1" },
    A2: { t: "n", v: 7, f: "NOT_A_REAL_FUNCTION(A1)" },
  };
  const session = engine({ SheetNames: ["Sheet1"], Sheets: { Sheet1: sheet } });
  assert.equal(session.text("Sheet1", 0, 0), null);
  assert.equal(session.text("Sheet1", 0, 1), null);
  assert.equal(session.text("Sheet1", 1, 0), null);
  assert.equal(session.fallbackCount() > 0, true);
  assert.equal(sheet.A1.v, 1);
  assert.equal(sheet.A2.v, 7);
});

function sheetOf(cells, ref) {
  return { SheetNames: ["S"], Sheets: { S: { "!ref": ref, ...cells } } };
}

test("a range that runs past the used rows keeps its first row", () => {
  const session = engine(sheetOf({
    A1: { t: "n", v: 100 },
    A2: { t: "n", v: 1 },
    A3: { t: "n", v: 2 },
    B1: { t: "n", v: 0, f: "SUM(A2:A100)" },
    B2: { t: "n", v: 0, f: "SUM(A2:A1048576)" },
    B3: { t: "n", v: 0, f: "SUM(A:A)" },
  }, "A1:B3"));
  assert.equal(session.text("S", 0, 1), "3");
  assert.equal(session.text("S", 1, 1), "3");
  assert.equal(session.text("S", 2, 1), "103");
});

test("a long dependency chain is calculated from either end", () => {
  const cells = { A1: { t: "n", v: 1 } };
  for (let r = 2; r <= 3000; r += 1) cells[`A${r}`] = { t: "n", v: 0, f: `A${r - 1}+1` };
  cells.B1 = { t: "n", v: 0, f: "IFERROR(A3000,0)" };
  const session = engine(sheetOf(cells, "A1:B3000"));
  assert.equal(session.text("S", 0, 1), "3000");
  assert.equal(session.fallbackCount(), 0);
});

test("a function reads arguments that are formulas themselves", () => {
  const session = engine(sheetOf({
    A1: { t: "n", v: 2 },
    B1: { t: "n", v: 0, f: "SUM(A1,3)" },
    C1: { t: "n", v: 0, f: "ROUND(SUM(B1,AVERAGE(B1,A1)),1)" },
    D1: { t: "n", v: 0, f: "IF(MAX(B1:C1)>5,SUM(B1:C1),0)" },
  }, "A1:D1"));
  assert.equal(session.text("S", 0, 3), "13.5");
  assert.equal(session.fallbackCount(), 0);
});

test("a long circular chain keeps its saved values", () => {
  const cells = {};
  for (let r = 1; r <= 200; r += 1) cells[`A${r}`] = { t: "n", v: 7, f: `A${(r % 200) + 1}+1` };
  const session = engine(sheetOf(cells, "A1:A200"));
  assert.equal(session.text("S", 0, 0), null);
  assert.equal(session.text("S", 120, 0), null);
});

test("very small results are not rounded to zero", () => {
  const session = engine(sheetOf({ A1: { t: "n", v: 0, f: "1/4000000000000" } }, "A1:A1"));
  assert.equal(session.text("S", 0, 0), "2.5E-13");
});

test("common functions missing from the parser are calculated", () => {
  const rows = [
    ["fruit", "qty", "price"],
    ["apple", 5, 1.5],
    ["pear", 2, 2],
    ["Apple pie", 9, 12],
    ["plum", 2, null],
    ["", null, null],
  ];
  const cells = {};
  rows.forEach((row, r) => row.forEach((value, c) => {
    if (value != null) cells[`${"ABC"[c]}${r + 1}`] = { t: typeof value === "number" ? "n" : "s", v: value };
  }));
  cells.D1 = { t: "e", v: 42, w: "#N/A" };
  const expected = {
    "MAX(B2:B6)": "9",
    "MIN(B2:B6,1)": "1",
    "MAX(A2:A5)": "0",
    "MEDIAN(B2:B5)": "3.5",
    "MODE(B2:B5)": "2",
    "LARGE(B2:B5,2)": "5",
    "SMALL(B2:B5,3)": "5",
    "LARGE(B2:B5,9)": "#NUM!",
    "RANK(5,B2:B5)": "2",
    "RANK(2,B2:B5,1)": "1",
    "QUARTILE(B2:B5,1)": "2",
    "PERCENTILE(B2:B5,0.9)": "7.8",
    "ROUND(STDEV(B2:B5),4)": "3.3166",
    "VAR.P(B2:B5)": "8.25",
    "COUNTA(A1:C6)": "15",
    "COUNTBLANK(C2:C6)": "2",
    'COUNTIFS(A2:A6,"apple*",B2:B6,">5")': "1",
    'SUMIFS(B2:B6,A2:A6,"<>pear",C2:C6,"<=12")': "14",
    'AVERAGEIFS(B2:B6,A2:A6,"none")': "#DIV/0!",
    'MAXIFS(C2:C6,B2:B6,2)': "2",
    'MATCH("PEAR",A2:A6,0)': "2",
    "MATCH(4,{1,3,5},1)": "2",
    'MATCH("none",A2:A6,0)': "#N/A",
    'INDEX(B2:B6,MATCH("plum",A2:A6,0))': "2",
    'XLOOKUP("pear",A2:A6,C2:C6)': "2",
    'XLOOKUP("none",A2:A6,C2:C6,"missing")': "missing",
    "XLOOKUP(6,B2:B5,A2:A5,,-1)": "apple",
    "LOOKUP(4,{1,3,5},{10,30,50})": "30",
    'SWITCH(B3,1,"one",2,"two","other")': "two",
    'SUBSTITUTE("a-b-c","-","+",2)': "a-b+c",
    'TEXTJOIN(", ",TRUE,A2:A6)': "apple, pear, Apple pie, plum",
    'UPPER("abc")': "ABC",
    "ROUND(PMT(0.05/12,60,10000),2)": "-188.71",
    "SUM(D1,1)": "#N/A",
    "IFERROR(D1,7)": "7",
    "IFERROR(MAX(D1:D2),3)": "3",
  };
  const formulas = Object.keys(expected);
  formulas.forEach((formula, index) => { cells[`F${index + 1}`] = { t: "n", v: -1, f: formula }; });
  const session = engine(sheetOf(cells, `A1:F${formulas.length}`));
  for (const [index, formula] of formulas.entries())
    assert.equal(session.text("S", index, 5), expected[formula], formula);
});

test("a formula with an unsupported case keeps its saved value even inside IFERROR", () => {
  const session = engine(sheetOf({
    A1: { t: "n", v: 1 },
    B1: { t: "n", v: 5, f: "RAND()" },
    B2: { t: "n", v: 6, f: "IFERROR(CELL(\"row\",A1),0)" },
    B3: { t: "n", v: 7, f: "IFERROR(COUNTIFS(A1:A3,\">1/2/26\"),0)" },
  }, "A1:B3"));
  for (const row of [0, 1, 2]) assert.equal(session.text("S", row, 1), null);
});

// Calculates each formula in column Z of a small sheet.
function check(expected, { cells = {}, book = {}, options = {}, array = false } = {}) {
  const sheet = {
    A1: { t: "n", v: 1 }, A2: { t: "n", v: 2 }, A3: { t: "n", v: 3 },
    B1: { t: "s", v: "Kim" }, B2: { t: "s", v: "lee" }, B3: { t: "s", v: "Park" },
    ...cells,
  };
  const formulas = Object.keys(expected);
  formulas.forEach((f, index) => {
    const address = `Z${index + 1}`;
    sheet[address] = { t: "n", v: -999, f, ...(array ? { F: address } : {}) };
  });
  sheet["!ref"] = `A1:Z${Math.max(20, formulas.length)}`;
  const session = engine({ SheetNames: ["S", "T 2"], Sheets: { S: sheet, "T 2": { "!ref": "A1:A1", A1: { t: "n", v: 50 } } }, ...book }, options);
  formulas.forEach((formula, index) => assert.equal(session.text("S", index, 25), expected[formula], formula));
}

test("empty cells, text, and small errors compare as in Excel", () => {
  check({
    'C1=""': "TRUE",
    "C1=0": "TRUE",
    'IF(C1="","none",C1)': "none",
    "C1": "0",
    '"a"="A"': "TRUE",
    '"b">5': "TRUE",
    "0.1+0.2=0.3": "TRUE",
    "1.1-1-0.1": "0",
    "-2^2": "4",
    "2^3^2": "64",
    "50%*4": "2",
    '"5"+1': "6",
    '"x"+1': "#VALUE!",
    'A1&"-"&0.1+0.2': "1-0.3",
    "ROUND(1.005,2)": "1.01",
    "ROUND(-2.5,0)": "-3",
    "ROUND(1234,-2)": "1200",
    "MOD(-3,2)": "1",
    'TRIM("  a   b ")': "a b",
    'SEARCH("B","abc")': "2",
    'FIND("B","abc")': "#VALUE!",
  });
});

test("arrays are calculated inside functions that read them", () => {
  check({
    "SUMPRODUCT((A1:A3>1)*A1:A3)": "5",
    'SUMPRODUCT((B1:B3="LEE")*(A1:A3))': "2",
    "SUMPRODUCT(--(A1:A3>1))": "2",
    'SUM(COUNTIF(B1:B3,{"kim","park"}))': "2",
    "SUM(FILTER(A1:A3,A1:A3<>2))": "4",
    'INDEX(SORT(B1:B3,1,-1),1)': "Park",
    "LOOKUP(2,1/(A1:A3<3),B1:B3)": "lee",
    "MAX(INDEX((A1:A3<3)*A1:A3,0))": "2",
    // Without an array formula, Excel reads one cell here.
    "SUM(A1:A3*2)": null,
  });
  check({ "SUM(A1:A3*2)": "12", "SUM(IF(A1:A3>1,A1:A3))": "5", "MAX(LEN(B1:B3))": "4" }, { array: true });
});

test("names, table columns, and references made by formulas are followed", () => {
  const table = { name: "Sales", sheet: "S", r1: 5, c1: 1, r2: 8, c2: 2, header: 1, totals: 1, columns: ["Item", "Net amount"] };
  const cells = {
    A5: { t: "s", v: "Item" }, B5: { t: "s", v: "Net amount" },
    A6: { t: "s", v: "x" }, B6: { t: "n", v: 10 },
    A7: { t: "s", v: "y" }, B7: { t: "n", v: 20 },
    A8: { t: "s", v: "Total" }, B8: { t: "n", v: 30 },
  };
  check({
    "SUM(Numbers)": "6",
    "Rate*10": "2",
    "SUM(Local)": null,
    "SUM(Sales[Net amount])": "30",
    "SUM(sales[[#All],[Net amount]])": "60",
    "Sales[[#Totals],[Net amount]]": "30",
    "ROWS(Sales[#Data])": "2",
    "Sales[[#This Row],[Net amount]]*2": null,
    "SUM(OFFSET(A1,1,0,2,1))": "5",
    'SUM(INDIRECT("A"&1&":A3"))': "6",
    "SUM(A1:INDEX(A1:A3,2))": "3",
    "'T 2'!A1+1": "51",
    "Missing!A1+1": null,
    "[1]Other!A1": null,
    "SUM(A1:B2 A2:B3)": "2",
    "CHOOSE(2,A1,A3)": "3",
  }, {
    cells,
    book: { Workbook: { Names: [{ Name: "Numbers", Ref: "S!$A$1:$A$3" }, { Name: "Rate", Ref: "0.2" }, { Name: "Local", Ref: "S!A1" }] } },
    options: { tables: () => [table] },
  });
});

test("subtotals leave out hidden rows and other subtotals", () => {
  const cells = {
    A1: { t: "n", v: 1 }, A2: { t: "n", v: 2 }, A3: { t: "n", v: 4 }, A4: { t: "n", v: 8 },
    A5: { t: "n", v: 0, f: "SUBTOTAL(9,A1:A4)" }, C1: { t: "e", v: 7 }, C2: { t: "n", v: 5 },
    "!rows": [undefined, { hidden: true }, { hidden: true }],
  };
  // Row 2 is hidden by a filter and row 3 by hand.
  const filtered = (_, r) => r === 1;
  check({
    "SUBTOTAL(9,A1:A5)": "13",
    "SUBTOTAL(109,A1:A5)": "9",
    "SUBTOTAL(102,A1:A4)": "2",
    "SUM(A1:A4)": "15",
    "AGGREGATE(9,6,C1:C1)": "0",
    "AGGREGATE(4,7,A1:A4)": "8",
    "AGGREGATE(14,7,A1:A4,2)": "1",
  }, { cells, options: { filtered } });
  // The file does not say why the rows are hidden.
  check({ "SUBTOTAL(9,A1:A4)": null, "SUBTOTAL(109,A1:A4)": "9" }, { cells });
});

test("dates keep to the end of a month and to Excel's calendar", () => {
  check({
    "EDATE(DATE(2026,1,31),1)=DATE(2026,2,28)": "TRUE",
    "EOMONTH(DATE(2026,1,5),1)=DATE(2026,2,28)": "TRUE",
    "DATE(1900,2,29)": "60",
    "DATE(2026,12,29)": "46385",
    "WEEKDAY(DATE(2026,12,29),2)": "2",
    'DATEDIF(DATE(2026,1,31),DATE(2026,3,1),"m")': "1",
    "NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31),DATE(2026,12,25))": "22",
    'TEXT(DATE(2026,3,5),"yyyy-mm-dd")': "2026-03-05",
    'TEXT(DATE(2026,3,5),"yyyy년 m월")': "2026년 3월",
    'TEXT(1234.5,"#,##0.00")': "1,234.50",
    'TEXT(DATE(2026,3,5),"aaa")': null,
    'DATEVALUE("2026-01-01")': "46023",
    'DATEVALUE("1/2/26")': null,
  });
  check({ "DATE(2026,1,1)": null, "HOUR(0.5)": "12" }, { book: { Workbook: { WBProps: { date1904: true } } } });
});

test("huge arguments end at once", () => {
  const start = performance.now();
  check({
    "COMBIN(99999999999,50000000000)": "#NUM!",
    "COMBIN(99999999999,2)": "5E+21",
    "WORKDAY(1,99999999999)": "#NUM!",
    "WORKDAY(DATE(2026,12,24),3,DATE(2026,12,25))=DATE(2026,12,30)": "TRUE",
    "NETWORKDAYS(0,2958465)": "2113190",
    'REPT("a",99999999999)': "#VALUE!",
    "FACT(99999999999)": "#NUM!",
    "SUM(A:E)": "6",
    "FIXED(1E+300)": null,
    "ROUND(1E+300,2)": "1E+300",
  });
  assert.ok(performance.now() - start < 1000);
});

test("approximate lookups halve the list as Excel does", () => {
  const cells = Object.fromEntries([10, 30, 20, 40, 50].map((v, r) => [`D${r + 1}`, { t: "n", v }]));
  check({
    "MATCH(25,D1:D5,1)": "3",
    "MATCH(5,D1:D5,1)": "#N/A",
    "VLOOKUP(45,D1:D5,1)": "40",
    "VLOOKUP(20,D1:D5,1,FALSE)": "20",
    "MATCH(3,{5,3,1},-1)": "2",
    'VLOOKUP("k*",B1:B3,1,FALSE)': "Kim",
    'SUMIF(B1:B3,"<>kim",A1)': "5",
    "COUNTIF(A1:A3,\">=2\")": "2",
  }, { cells });
});
