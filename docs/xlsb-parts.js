// Writes the binary parts of an XLSB file as the XML parts of an XLSX file, so that
// cell-styles.js and cell-objects.js read both kinds alike. Values, column widths, and
// row heights are not in them, since SheetJS already reads those.
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(node ? require("./binary-formula.js") : root.BinaryFormula);
  if (node) module.exports = api;
  else root.XlsbParts = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (BinaryFormula) {
  "use strict";

  const NAMESPACES = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const LINES = ["none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot",
    "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
  const PATTERNS = ["none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown",
    "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid",
    "lightTrellis", "gray125", "gray0625"];
  const ACROSS = [null, "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
  const DOWN = ["top", "center", "bottom", "justify", "distributed"];
  const OPERATORS = [null, "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
  const CHECK_OPERATORS = OPERATORS.slice(1);
  const FILTER_OPERATORS = [null, "lessThan", "equal", "lessThanOrEqual", "greaterThan", "notEqual", "greaterThanOrEqual"];
  const LIMITS = { 1: "num", 2: "min", 3: "max", 4: "percent", 5: "percentile", 7: "formula" };
  const CHECKS = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
  const ICON_SETS = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
    "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters"];
  const TEXT_RULES = ["containsText", "notContainsText", "beginsWith", "endsWith"];
  const TABLE_PARTS = ["wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe",
    "firstColumnStripe", "secondColumnStripe", "firstHeaderCell", "lastHeaderCell", "firstTotalCell", "lastTotalCell"];
  const MAX_RANGES = 8192;

  const escape = (text) => String(text)
    // Characters that XML cannot hold would make the whole part unreadable.
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, "")
    .replace(/[&<>"\t\r\n]/g, (sign) => `&#${sign.charCodeAt(0)};`);
  const attributes = (values) => Object.entries(values)
    .map(([name, value]) => (value == null || value === false ? "" : ` ${name}="${escape(value === true ? 1 : value)}"`)).join("");

  function columnName(index) {
    let name = "";
    for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26))
      name = String.fromCharCode(65 + ((value - 1) % 26)) + name;
    return name;
  }

  /** Reads one after the other, and never past the end of the record. */
  function reader(data, view, start, end) {
    let at = start;
    const take = (size) => {
      if (size < 0 || at + size > end) throw new Error("The record is too short.");
      at += size;
      return at - size;
    };
    const from = {
      byte: () => data[take(1)],
      word: () => view.getUint16(take(2), true),
      long: () => view.getUint32(take(4), true),
      signed: () => view.getInt32(take(4), true),
      double: () => view.getFloat64(take(8), true),
      skip: take,
      left: () => end - at,
      /** Text after its length, or null where the file has none. */
      text(count = from.long()) {
        if (count === 0xffffffff) return null;
        const first = take(count * 2);
        let text = "";
        for (let index = 0; index < count; index += 1) text += String.fromCharCode(view.getUint16(first + index * 2, true));
        return text;
      },
      color() {
        const kind = from.byte() >> 1;
        const index = from.byte();
        const tint = view.getInt16(take(2), true) / 32767;
        const [red, green, blue] = [from.byte(), from.byte(), from.byte()];
        from.byte();
        const hex = [red, green, blue].map((part) => part.toString(16).padStart(2, "0")).join("");
        return attributes({ ...[{ auto: 1 }, { indexed: index }, { rgb: `FF${hex}` }, { theme: index }][kind], ...(tint ? { tint } : {}) });
      },
      ranges() {
        const count = from.long();
        const ranges = [];
        for (let index = 0; index < count; index += 1) {
          const [top, bottom, left, right] = [from.long(), from.long(), from.long(), from.long()];
          if (ranges.length < MAX_RANGES) ranges.push({ top, bottom, left, right });
        }
        return ranges;
      },
    };
    return from;
  }

  /** Calls `visit` with the number of every record and a reader for what is in it. */
  function eachRecord(content, visit) {
    const data = content instanceof Uint8Array ? content : new Uint8Array(content);
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    for (let at = 0; at < data.length;) {
      let kind = data[at++];
      if (kind & 128) kind = (kind & 127) | ((data[at++] & 127) << 7);
      let size = 0;
      for (let shift = 0; shift < 28; shift += 7) {
        const byte = data[at++];
        size |= (byte & 127) << shift;
        if (!(byte & 128)) break;
      }
      if (at + size > data.length || Number.isNaN(size)) return;
      try {
        visit(kind, reader(data, view, at, at + size), data);
      } catch {
        // A record that ends too early is left out.
      }
      at += size;
    }
  }

  const areaOf = ({ top, bottom, left, right }) => {
    const [first, last] = [`${columnName(left)}${top + 1}`, `${columnName(right)}${bottom + 1}`];
    return first === last ? first : `${first}:${last}`;
  };

  // ---- Styles ----

  const fontXml = ({ name, size, bold, italic, strike, under, script, color }, tag = "font") => `<${tag}>${[
    bold == null ? "" : `<b val="${bold ? 1 : 0}"/>`,
    italic == null ? "" : `<i val="${italic ? 1 : 0}"/>`,
    strike == null ? "" : `<strike val="${strike ? 1 : 0}"/>`,
    under ? "<u/>" : "",
    script === 1 || script === 2 ? `<vertAlign val="${script === 1 ? "superscript" : "subscript"}"/>` : "",
    size ? `<sz val="${size}"/>` : "",
    color ? `<color${color}/>` : "",
    name ? `<${tag === "rPr" ? "rFont" : "name"}${attributes({ val: name })}/>` : "",
  ].join("")}</${tag}>`;

  function readFont(from) {
    const [height, flags, weight, script] = [from.word(), from.word(), from.word(), from.word()];
    const under = from.byte();
    from.skip(3);
    const color = from.color();
    from.skip(1);
    return {
      size: height / 20, bold: weight >= 600 || null, italic: Boolean(flags & 2) || null, strike: Boolean(flags & 8) || null,
      under, script, color, name: from.text(),
    };
  }

  const gradientXml = (type, degree, sides, stops) =>
    `<gradientFill${attributes({ type: type ? "path" : null, degree, left: sides[0], right: sides[1], top: sides[2], bottom: sides[3] })}>` +
    `${stops.map(({ place, color }) => `<stop position="${place}"><color${color}/></stop>`).join("")}</gradientFill>`;

  function readFill(from) {
    const pattern = from.long();
    const [front, back] = [from.color(), from.color()];
    if (pattern !== 0x28) return `<fill><patternFill patternType="${PATTERNS[pattern] || "none"}"><fgColor${front}/><bgColor${back}/></patternFill></fill>`;
    const type = from.long();
    const [degree, ...sides] = [from.double(), from.double(), from.double(), from.double(), from.double()];
    const stops = Array.from({ length: Math.min(256, from.long()) }, () => ({ color: from.color(), place: from.double() }));
    return `<fill>${gradientXml(type, degree, sides, stops)}</fill>`;
  }

  const lineXml = (side, line, color) => (LINES[line] && line ? `<${side} style="${LINES[line]}"><color${color}/></${side}>` : "");

  function readBorder(from) {
    const flags = from.byte();
    const sides = ["top", "bottom", "left", "right", "diagonal"].map((side) => lineXml(side, from.word(), from.color()));
    return `<border${attributes({ diagonalDown: Boolean(flags & 1), diagonalUp: Boolean(flags & 2) })}>${sides.join("")}</border>`;
  }

  function readFormat(from) {
    from.skip(4);
    const [font, fill, border] = [from.word(), from.word(), from.word()];
    const [turn, indent, bits] = [from.byte(), from.byte(), from.word()];
    const alignment = attributes({
      horizontal: ACROSS[bits & 7], vertical: DOWN[(bits >> 3) & 7], wrapText: Boolean(bits & 64), shrinkToFit: Boolean(bits & 256),
      textRotation: turn || null, indent: indent || null,
    });
    return `<xf fontId="${font}" fillId="${fill}" borderId="${border}"><alignment${alignment}/></xf>`;
  }

  /** The look that a conditional format gives, stored as a list of properties. */
  function readDifference(from) {
    from.skip(4);
    const font = {};
    const fill = {};
    const lines = {};
    const stops = [];
    let gradient = null;
    for (let count = from.word(); count > 0; count -= 1) {
      const start = from.left();
      const kind = from.word();
      // The size counts these two numbers as well.
      const end = start - from.word();
      const line = (side) => {
        const color = from.color();
        lines[side] = lineXml(side, from.word(), color);
      };
      switch (kind) {
        case 0: fill.pattern = PATTERNS[from.byte()]; break;
        case 1: fill.front = from.color(); break;
        case 2: fill.back = from.color(); break;
        case 3: gradient = [from.long(), from.double(), [from.double(), from.double(), from.double(), from.double()]]; break;
        case 4: from.skip(2); stops.push({ place: from.double(), color: from.color() }); break;
        case 5: font.color = from.color(); break;
        case 6: line("top"); break;
        case 7: line("bottom"); break;
        case 8: line("left"); break;
        case 9: line("right"); break;
        case 0xb: line("vertical"); break;
        case 0xc: line("horizontal"); break;
        case 0x18: font.name = from.text(from.word()); break;
        case 0x19: font.bold = from.word() >= 600; break;
        case 0x1a: font.under = from.word(); break;
        case 0x1b: font.script = from.word(); break;
        case 0x1c: font.italic = Boolean(from.byte()); break;
        case 0x1d: font.strike = Boolean(from.byte()); break;
        case 0x24: font.size = from.long() / 20; break;
        default:
      }
      from.skip(Math.max(0, from.left() - end));
    }
    const part = gradient ? gradientXml(...gradient, stops)
      : Object.keys(fill).length ? `<patternFill${attributes({ patternType: fill.pattern })}>${fill.front ? `<fgColor${fill.front}/>` : ""}${fill.back ? `<bgColor${fill.back}/>` : ""}</patternFill>` : "";
    return `<dxf>${Object.keys(font).length ? fontXml(font) : ""}${part && `<fill>${part}</fill>`}${Object.keys(lines).length ? `<border>${Object.values(lines).join("")}</border>` : ""}</dxf>`;
  }

  function readStyles(content) {
    const parts = { fonts: [], fills: [], borders: [], cellXfs: [], dxfs: [] };
    const fonts = [];
    const looks = [];
    let inCells = false;
    eachRecord(content, (kind, from) => {
      // Something unreadable keeps its place, so that the others keep their numbers.
      const keep = (list, read, spare) => {
        list.push(spare);
        list[list.length - 1] = read(from);
      };
      if (kind === 43) {
        fonts.push({});
        fonts[fonts.length - 1] = readFont(from);
      } else if (kind === 45) keep(parts.fills, readFill, "<fill/>");
      else if (kind === 46) keep(parts.borders, readBorder, "<border/>");
      else if (kind === 617) inCells = true;
      else if (kind === 618) inCells = false;
      else if (kind === 47 && inCells) keep(parts.cellXfs, readFormat, "<xf/>");
      else if (kind === 507) keep(parts.dxfs, readDifference, "<dxf/>");
      else if (kind === 510) {
        from.skip(6);
        looks.push({ name: from.text(), parts: [] });
      } else if (kind === 512) {
        const [type, size, dxfId] = [TABLE_PARTS[from.long()], from.long(), from.long()];
        if (type) looks.at(-1)?.parts.push(`<tableStyleElement${attributes({ type, size, dxfId })}/>`);
      }
    });
    parts.fonts = fonts.map((font) => fontXml(font));
    return {
      fonts,
      xml: `<styleSheet ${NAMESPACES}>${Object.entries(parts).map(([name, list]) => `<${name}>${list.join("")}</${name}>`).join("")}<tableStyles>${
        looks.map(({ name, parts: own }) => `<tableStyle${attributes({ name })}>${own.join("")}</tableStyle>`).join("")}</tableStyles></styleSheet>`,
    };
  }

  // ---- Text with more than one font ----

  function runsXml(from, fonts) {
    const flags = from.byte();
    const text = from.text();
    if (!(flags & 1) || !text) return "";
    const runs = Array.from({ length: Math.min(4096, from.long()) }, () => ({ at: from.word(), font: from.word() }));
    if (!runs.length) return "";
    // The letters before the first run have the font of the cell.
    if (runs[0].at > 0) runs.unshift({ at: 0, font: null });
    return runs.map(({ at, font }, index) => {
      const letters = text.slice(at, runs[index + 1]?.at);
      return letters && `<r>${fonts[font] ? fontXml(fonts[font], "rPr") : ""}<t xml:space="preserve">${escape(letters)}</t></r>`;
    }).join("");
  }

  function readTexts(content, fonts) {
    const items = [];
    eachRecord(content, (kind, from) => {
      if (kind !== 19) return;
      items.push("");
      items[items.length - 1] = runsXml(from, fonts);
    });
    return items;
  }

  // ---- Workbook ----

  const STATES = [null, "hidden", "veryHidden"];

  function readBook(content) {
    const sheets = [];
    const names = [];
    const books = [];
    let links = [];
    eachRecord(content, (kind, from) => {
      if (kind === 156) {
        const state = from.long();
        from.skip(4);
        const id = from.text();
        sheets.push({ id, name: from.text(), state: STATES[state] });
      } else if (kind === 39) {
        names.push(null);
        from.skip(9);
        names[names.length - 1] = from.text();
      } else if ([355, 357, 358, 359, 667].includes(kind)) books.push(kind === 357);
      else if (kind === 362) links = Array.from({ length: Math.min(65535, from.long()) }, () => [from.long(), from.signed(), from.signed()]);
    });
    return {
      xml: `<workbook ${NAMESPACES}><sheets>${sheets.map(({ id, name, state }) =>
        `<sheet${attributes({ name, state, "r:id": id })}/>`).join("")}</sheets></workbook>`,
      sheetOf(number) {
        const [book, first, last] = links[number] || [];
        return books[book] && first === last ? sheets[first]?.name : null;
      },
      nameOf: (number) => names[number - 1],
    };
  }

  // ---- Sheets ----

  /** The area of a table and the name of its style. */
  function readTable(content) {
    let area = "";
    let style = "";
    eachRecord(content, (kind, from) => {
      if (kind === 343) {
        const [top, bottom, left, right] = [from.long(), from.long(), from.long(), from.long()];
        from.skip(8);
        area = attributes({ ref: areaOf({ top, bottom, left, right }), headerRowCount: from.long(), totalsRowCount: from.long() });
      } else if (kind === 513) {
        const flags = from.word();
        style = `<tableStyleInfo${attributes({
          name: from.text(), showFirstColumn: Boolean(flags & 1), showLastColumn: Boolean(flags & 2),
          showRowStripes: Boolean(flags & 4), showColumnStripes: Boolean(flags & 8),
        })}/>`;
      }
    });
    return `<table ${NAMESPACES}${area}>${style}</table>`;
  }

  function readSheet(content, { texts, fonts, sheetOf, nameOf }) {
    const cells = [];
    const columns = [];
    const views = [];
    const rules = [];
    const checks = [];
    const filter = [];
    let outline = "";
    let drawing = "";
    const tables = [];
    const sparklines = [];
    let inSparklines = false;
    let row = -1;
    let col = -1;
    let line = null;
    let group = null;
    let rule = null;

    const endRow = () => {
      if (line && (line.marks || line.cells.length)) cells.push(`<row r="${row + 1}"${line.marks}>${line.cells.join("")}</row>`);
      line = null;
    };
    // A formula with its length in front, and a list of constants after it.
    const formula = (from, data, origin) => {
      const size = from.long();
      const text = BinaryFormula.read(data, from.skip(size), size, { wide: true, origin, sheetOf, nameOf });
      from.skip(from.long());
      return text;
    };

    function cell(kind, from) {
      // The short records of a run of cells leave out the column.
      if (kind < 12 || kind === 62) col = from.long();
      else col += 1;
      const style = from.byte() | (from.byte() << 8) | (from.byte() << 16);
      from.skip(1);
      let own = "";
      if (kind === 7 || kind === 18) {
        const item = from.long();
        if (texts[item]) own = ` t="s"><v>${item}</v>`;
      } else if (kind === 62 || kind === 61) {
        const runs = runsXml(from, fonts);
        if (runs) own = ` t="inlineStr"><is>${runs}</is>`;
      }
      if (style || own) line?.cells.push(`<c r="${columnName(col)}${row + 1}" s="${style}"${own ? `${own}</c>` : "/>"}`);
    }

    function startRule(from, data) {
      const [kind, template, look, priority, parameter] = [from.long(), from.long(), from.signed(), from.long(), from.signed()];
      from.skip(8);
      const flags = from.word();
      const sizes = [from.long(), from.long(), from.long()];
      const text = from.text();
      const origin = { r: Math.min(...group.map((range) => range.top)), c: Math.min(...group.map((range) => range.left)) };
      const formulas = sizes.map((size) => (size ? formula(from, data, origin) : null)).filter((item, index) => sizes[index]);
      const values = { dxfId: look >= 0 ? look : null, priority, stopIfTrue: Boolean(flags & 2) };
      if (kind === 1) Object.assign(values, { type: "cellIs", operator: OPERATORS[parameter] });
      else if (kind === 3) values.type = "colorScale";
      else if (kind === 4) values.type = "dataBar";
      else if (kind === 6) values.type = "iconSet";
      else if (kind === 5) Object.assign(values, { type: "top10", rank: parameter, bottom: Boolean(flags & 8), percent: Boolean(flags & 16) });
      else if (template === 7) values.type = "uniqueValues";
      else if (template === 27) values.type = "duplicateValues";
      else if (template === 8) Object.assign(values, { type: TEXT_RULES[parameter], text });
      else if (template >= 9 && template <= 12) values.type = ["containsBlanks", "notContainsBlanks", "containsErrors", "notContainsErrors"][template - 9];
      else if ([25, 26, 29, 30].includes(template)) {
        Object.assign(values, {
          type: "aboveAverage", aboveAverage: template === 25 || template === 29 ? null : 0, equalAverage: template >= 29, stdDev: parameter || null,
        });
      } else values.type = "expression";
      rule = {
        values, open: "", parts: [],
        // A formula that cannot be read stays in the rule as something that never applies.
        formulas: formulas.map((item) => `<formula>${escape(item ?? "")}</formula>`),
      };
    }

    function endRule() {
      if (rule) {
        const { type } = rule.values;
        const shape = rule.parts.length ? `<${type}${rule.open}>${rule.parts.join("")}</${type}>` : "";
        rules.push(`<cfRule${attributes(rule.values)}>${rule.formulas.join("")}${shape}</cfRule>`);
      }
      rule = null;
    }

    function check(from, data) {
      const flags = from.long();
      const ranges = from.ranges();
      const [, , , prompt] = [from.text(), from.text(), from.text(), from.text()];
      if (!ranges.length) return;
      const origin = { r: Math.min(...ranges.map((range) => range.top)), c: Math.min(...ranges.map((range) => range.left)) };
      const formulas = [];
      while (from.left() >= 8 && formulas.length < 2) formulas.push(formula(from, data, origin));
      const kind = CHECKS[flags & 15];
      // An unreadable limit would make the note about the cell wrong.
      if (formulas[0] == null && kind !== "none") return;
      checks.push(`<dataValidation${attributes({
        type: kind, operator: CHECK_OPERATORS[(flags >>> 20) & 15], prompt, sqref: ranges.map(areaOf).join(" "),
      })}>${formulas.map((item, index) => (item ? `<formula${index + 1}>${escape(item)}</formula${index + 1}>` : "")).join("")}</dataValidation>`);
    }

    /** The places and the formula at the start of the records that Excel 2010 added. */
    const newer = (from, data) => {
      const flags = from.long();
      const areas = [];
      const formulas = [];
      // References of the third kind come first and never belong to these records.
      if (flags & 1) return { areas, formulas, known: false };
      if (flags & 2) for (let left = from.long(); left > 0; left -= 1) {
        from.skip(4);
        areas.push(...from.ranges());
      }
      if (flags & 4) for (let left = from.long(); left > 0; left -= 1) {
        from.skip(4);
        const [size, more] = [from.long(), from.long()];
        formulas.push(BinaryFormula.read(data, from.skip(size), size, { wide: true, origin: { r: 0, c: 0 }, sheetOf, nameOf }));
        from.skip(more);
      }
      if (flags & 8) from.text();
      return { areas, formulas, known: true };
    };

    function startSparklines(from, data) {
      const { known, formulas: [days] } = newer(from, data);
      if (!known) return "";
      const flags = from.word();
      const has = (bit) => Boolean(flags & (1 << bit));
      const colors = ["Series", "Negative", "Axis", "Markers", "First", "Last", "High", "Low"].map((name) => `<color${name}${from.color()}/>`).join("");
      const [high, low, weight, type] = [from.double(), from.double(), from.double(), from.long()];
      // The number is 0 unless it is the limit, which some programs forget to say in the flags.
      const limit = (own, shared, number) => (has(shared) ? "group" : has(own) && !number ? "individual" : "custom");
      return `<sparklineGroup${attributes({
        type: ["line", "column", "stacked"][type], displayEmptyCellsAs: ["zero", "gap", "span"][(flags >> 1) & 3], lineWeight: weight,
        markers: has(3), high: has(4), low: has(5), first: has(6), last: has(7), negative: has(8), displayXAxis: has(9), rightToLeft: has(15),
        maxAxisType: limit(11, 13, high), minAxisType: limit(12, 14, low), manualMax: high, manualMin: low, dateAxis: has(0) && days ? 1 : null,
      })}>${colors}${has(0) && days ? `<f>${escape(days)}</f>` : ""}<sparklines>`;
    }

    eachRecord(content, (kind, from, data) => {
      if (kind === 0) {
        endRow();
        row = from.long();
        col = -1;
        const style = from.long();
        from.skip(3);
        const flags = from.byte();
        line = { marks: attributes({ s: flags & 64 ? style : null, customFormat: Boolean(flags & 64), collapsed: Boolean(flags & 8) }), cells: [] };
      } else if ((kind >= 1 && kind <= 18) || kind === 61 || kind === 62) cell(kind, from);
      else if (kind === 60) {
        const [first, last] = [from.long(), from.long()];
        from.skip(4);
        const style = from.long();
        columns.push(`<col${attributes({ min: first + 1, max: last + 1, style, collapsed: Boolean(from.word() & 4096) })}/>`);
      } else if (kind === 147) {
        const flags = from.byte();
        outline = `<sheetPr><outlinePr summaryBelow="${flags & 64 ? 1 : 0}" summaryRight="${flags & 128 ? 1 : 0}"/></sheetPr>`;
      } else if (kind === 137) views.push({ selected: Boolean(from.word() & 64), pane: "" });
      else if (kind === 151 && views.length) {
        const [across, down, top, left] = [from.double(), from.double(), from.long(), from.long()];
        from.skip(4);
        if (from.byte() & 1)
          views.at(-1).pane = `<pane xSplit="${across}" ySplit="${down}" topLeftCell="${columnName(left)}${top + 1}" state="frozen"/>`;
      } else if (kind === 161) {
        const [top, bottom, left, right] = [from.long(), from.long(), from.long(), from.long()];
        filter.push(`<autoFilter ref="${areaOf({ top, bottom, left, right })}">`);
      } else if (kind === 162) filter.push("</autoFilter>");
      else if (kind === 163) filter.push(`<filterColumn colId="${from.long()}">`);
      else if (kind === 164) filter.push("</filterColumn>");
      else if (kind === 165) filter.push(`<filters${attributes({ blank: Boolean(from.long()) })}>`);
      else if (kind === 166) filter.push("</filters>");
      else if (kind === 167) filter.push(`<filter${attributes({ val: from.text() })}/>`);
      else if (kind === 168) filter.push("<colorFilter/>");
      else if (kind === 169) filter.push("<iconFilter/>");
      else if (kind === 170) {
        const flags = from.byte();
        filter.push(`<top10${attributes({ top: flags & 1 ? 1 : 0, percent: Boolean(flags & 2), val: from.double() })}/>`);
      } else if (kind === 171) filter.push("<dynamicFilter/>");
      else if (kind === 172) filter.push(`<customFilters${attributes({ and: Boolean(from.long()) })}>`);
      else if (kind === 173) filter.push("</customFilters>");
      else if (kind === 174) {
        const [type, operator] = [from.byte(), FILTER_OPERATORS[from.byte()]];
        const value = type === 4 ? from.double() : (from.skip(8), type === 6 ? from.text() : "");
        filter.push(`<customFilter${attributes({ operator, val: value })}/>`);
      } else if (kind === 461) {
        from.skip(8);
        group = from.ranges();
        rules.push(`<conditionalFormatting sqref="${group.map(areaOf).join(" ")}">`);
      } else if (kind === 462) {
        endRule();
        if (group) rules.push("</conditionalFormatting>");
        group = null;
      } else if (kind === 463 && group) startRule(from, data);
      else if (kind === 464) endRule();
      else if (kind === 465 && rule) {
        const set = ICON_SETS[from.long()];
        const flags = from.word();
        rule.open = attributes({ iconSet: set, showValue: flags & 2 ? 0 : null, reverse: Boolean(flags & 4) });
      } else if (kind === 467 && rule) {
        rule.open = attributes({ minLength: from.byte(), maxLength: from.byte(), showValue: from.byte() ? null : 0 });
      } else if (kind === 471 && rule) {
        const type = LIMITS[from.long()];
        const value = from.double();
        from.skip(4);
        const above = !from.long();
        const size = from.long();
        const origin = { r: group[0].top, c: group[0].left };
        const own = size ? formula(from, data, origin) ?? "" : value;
        rule.parts.push(`<cfvo${attributes({ type, val: type === "min" || type === "max" ? null : own, gte: above && rule.values.type === "iconSet" ? 0 : null })}/>`);
      } else if (kind === 564 && rule) rule.parts.push(`<color${from.color()}/>`);
      else if (kind === 64) check(from, data);
      else if (kind === 661) tables.push(`<tablePart${attributes({ "r:id": from.text() })}/>`);
      else if (kind === 1041) {
        const start = startSparklines(from, data);
        inSparklines = Boolean(start);
        if (start) sparklines.push(start);
      } else if (kind === 1042 && inSparklines) {
        sparklines.push("</sparklines></sparklineGroup>");
        inSparklines = false;
      } else if (kind === 1043 && inSparklines) {
        const { areas: [area], formulas: [source] } = newer(from, data);
        if (area && source) sparklines.push(`<sparkline><f>${escape(source)}</f><sqref>${areaOf(area)}</sqref></sparkline>`);
      } else if (kind === 550) drawing = `<drawing${attributes({ "r:id": from.text() })}/>`;
    });
    endRow();
    return `<worksheet ${NAMESPACES}>${outline}<sheetViews>${views.map(({ selected, pane }) =>
      `<sheetView${attributes({ tabSelected: selected })}>${pane}</sheetView>`).join("")}</sheetViews>` +
      `<cols>${columns.join("")}</cols><sheetData>${cells.join("")}</sheetData>${filter.join("")}${rules.join("")}` +
      `<dataValidations>${checks.join("")}</dataValidations>${drawing}<tableParts>${tables.join("")}</tableParts>` +
      `${sparklines.length ? `<extLst><ext><sparklineGroups>${sparklines.join("")}${inSparklines ? "</sparklines></sparklineGroup>" : ""}</sparklineGroups></ext></extLst>` : ""}</worksheet>`;
  }

  /** Adds the XML parts to the files of a workbook that SheetJS read with `bookFiles`. */
  function addParts(files) {
    const read = (path) => files?.[path]?.content;
    const book = read("xl/workbook.bin");
    if (!book || files["xl/workbook.xml"]) return;
    const put = (path, content) => {
      files[path] = { name: path, content };
    };
    const workbook = readBook(book);
    const styles = read("xl/styles.bin") ? readStyles(read("xl/styles.bin")) : { fonts: [], xml: `<styleSheet ${NAMESPACES}/>` };
    const texts = read("xl/sharedStrings.bin") ? readTexts(read("xl/sharedStrings.bin"), styles.fonts) : [];
    put("xl/workbook.xml", workbook.xml);
    put("xl/styles.xml", styles.xml);
    put("xl/sharedStrings.xml", `<sst ${NAMESPACES}>${texts.map((item) => `<si>${item}</si>`).join("")}</sst>`);
    const textOf = (content) => (typeof content === "string" ? content : new TextDecoder().decode(new Uint8Array(content)));
    for (const path of Object.keys(files)) {
      const sheet = /^(xl\/worksheets\/)([^/]+)\.bin$/i.exec(path);
      const table = /^(xl\/tables\/[^/]+)\.bin$/i.exec(path);
      const relations = /^(xl\/(?:worksheets\/)?_rels\/[^/]+)\.bin\.rels$/i.exec(path);
      if (sheet && !/^binaryIndex/i.test(sheet[2]))
        put(`${sheet[1]}${sheet[2]}.xml`, readSheet(read(path), { ...workbook, fonts: styles.fonts, texts }));
      else if (table) put(`${table[1]}.xml`, readTable(read(path)));
      else if (relations) put(`${relations[1]}.xml.rels`, textOf(read(path)).replace(/((?:worksheets|tables)\/[^"/]+)\.bin"/gi, '$1.xml"'));
    }
  }

  return { addParts };
});
