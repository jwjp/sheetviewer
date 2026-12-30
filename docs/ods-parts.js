// Conditional formats, pictures, text boxes, and charts of ODS files, in the forms that
// cell-rules.js and cell-objects.js take. It reads XML, so it runs in the page and not in the worker.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(node ? require("./shape-view.js") : root.ShapeView);
  if (node) module.exports = api;
  else root.OdsParts = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (ShapeView) {
  "use strict";

  const EMU_PER_POINT = 12700;
  const MAX_POINTS = 1000;
  const UNITS = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, px: 0.75 };

  const kids = (node) => Array.from(node?.childNodes || []).filter((child) => child.nodeType === 1);
  const named = (node, name) => kids(node).filter((child) => child.localName === name);
  const everyNamed = (node, name) => Array.from(node?.getElementsByTagName("*") || []).filter((child) => child.localName === name);
  const times = (node, name) => Math.max(1, Math.floor(Number(node.getAttribute(name))) || 1);
  const solid = (text) => (/^#[0-9a-f]{6}$/i.test(text || "") ? text.toLowerCase() : "");

  function emu(text) {
    const [, value, unit] = /^(-?[\d.]+)([a-z]+)$/.exec(text || "") || [];
    return Math.round((Number(value) * UNITS[unit] || 0) * EMU_PER_POINT);
  }

  // ---- Addresses and formulas ----

  function columnOf(letters) {
    return Array.from(letters).reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0) - 1;
  }

  /** The areas in text such as "'Sheet 1'.A1:'Sheet 1'.B5 Sheet2.C3". */
  function areasOf(text) {
    const cell = String.raw`(?:\$?(?:'((?:[^']|'')*)'|([^\s:'$]+))?\.)?(\$?[A-Z]{1,3})(\$?\d+)`;
    return Array.from(String(text || "").matchAll(new RegExp(`${cell}(?::${cell})?`, "g")), (match) => {
      const [, quoted, plain, col, row, , , toCol, toRow] = match;
      const place = (letters, number) => ({ r: Number(number.replace("$", "")) - 1, c: columnOf(letters.replace("$", "")) });
      const [s, e] = [place(col, row), place(toCol || col, toRow || row)];
      return {
        sheet: quoted?.replace(/''/g, "'") ?? plain ?? "", s, e,
        text: `${col}${row}${toCol ? `:${toCol}${toRow}` : ""}`,
      };
    });
  }

  const withSheet = ({ sheet, text }) => (sheet ? `'${sheet.replace(/'/g, "''")}'!${text}` : text);

  /** A formula of OpenDocument in the way Excel writes it. */
  function formulaOf(text) {
    return String(text).replace(/^(?:of:|msoxl:)?=/, "").split(/("(?:[^"]|"")*")/).map((part, index) => (index % 2 ? part
      : part.replace(/\[([^\]]*)\]/g, (_, address) => areasOf(address).map(withSheet).join(",") || "#REF!").replace(/;/g, ","))).join("");
  }

  /** What stands between the brackets of "name(a,b)", split where a comma is not inside something else. */
  function partsOf(text) {
    const parts = [""];
    let depth = 0;
    let quoted = false;
    for (const sign of text) {
      if (sign === '"') quoted = !quoted;
      else if (!quoted && "([{".includes(sign)) depth += 1;
      else if (!quoted && ")]}".includes(sign)) depth -= 1;
      if (!quoted && !depth && (sign === "," || sign === ";")) parts.push("");
      else parts[parts.length - 1] += sign;
    }
    return parts.map((part) => part.trim()).filter(Boolean);
  }

  // ---- Conditional formats ----

  const SIGNS = { "=": "equal", "==": "equal", "!=": "notEqual", "<>": "notEqual", ">": "greaterThan", "<": "lessThan", ">=": "greaterThanOrEqual", "<=": "lessThanOrEqual" };
  const TEXTS = { "contains-text": "containsText", "not-contains-text": "notContainsText", "begins-with": "beginsWith", "ends-with": "endsWith" };
  const LIMITS = {
    number: "num", minimum: "min", maximum: "max", "auto-minimum": "autoMin", "auto-maximum": "autoMax",
    percent: "percent", percentile: "percentile", formula: "formula",
  };
  const WEEK = "INT(@)-WEEKDAY(@)=TODAY()-WEEKDAY(TODAY())";
  const MONTH = "YEAR(@)*12+MONTH(@)=YEAR(TODAY())*12+MONTH(TODAY())";
  const DATES = {
    today: "INT(@)=TODAY()", yesterday: "INT(@)=TODAY()-1", tomorrow: "INT(@)=TODAY()+1",
    "last-7-days": "AND(INT(@)>TODAY()-7,INT(@)<=TODAY())",
    "this-week": WEEK, "last-week": `${WEEK}-7`, "next-week": `${WEEK}+7`,
    "this-month": MONTH, "last-month": `${MONTH}-1`, "next-month": `${MONTH}+1`,
    "this-year": "YEAR(@)=YEAR(TODAY())", "last-year": "YEAR(@)=YEAR(TODAY())-1", "next-year": "YEAR(@)=YEAR(TODAY())+1",
  };

  /** A condition such as ">5", "between(1,2)", or "cell-content()>5" as a rule, or null. */
  function conditionOf(condition) {
    const text = condition.trim().replace(/^cell-content\(\)\s*/, "").replace(/^cell-content-is-/, "");
    const [, sign, limit] = /^(==|!=|<>|>=|<=|=|<|>)(.*)$/s.exec(text) || [];
    if (sign) return { type: "cellIs", operator: SIGNS[sign], formulas: [formulaOf(limit)] };
    // LibreOffice wrote some of these without a closing bracket.
    const [, name, inside = ""] = /^([a-z-]+)(?:\((.*?)\)?)?$/s.exec(text) || [];
    const whole = text.endsWith(")") ? text.slice(name?.length + 1, -1) : inside;
    if (!name) return null;
    if (name === "between" || name === "not-between") {
      const formulas = partsOf(whole).map(formulaOf);
      return formulas.length === 2 ? { type: "cellIs", operator: name === "between" ? "between" : "notBetween", formulas } : null;
    }
    if (name === "formula-is" || name === "is-true-formula") return { type: "expression", formulas: [formulaOf(whole)] };
    if (TEXTS[name]) {
      const [, literal] = /^"((?:[^"]|"")*)"$/s.exec(whole.trim()) || [];
      return literal ? { type: TEXTS[name], text: literal.replace(/""/g, '"') } : null;
    }
    const [, side, share] = /^(top|bottom)-(elements|percent)$/.exec(name) || [];
    if (side) return { type: "top10", rank: Number(whole) || 10, bottom: side === "bottom", percent: share === "percent" };
    const [, place, equal] = /^(above|below)-(equal-)?average$/.exec(name) || [];
    if (place) return { type: "aboveAverage", below: place === "below", orEqual: Boolean(equal), deviations: 0 };
    const simple = { duplicate: "duplicateValues", unique: "uniqueValues", "is-error": "containsErrors", "is-no-error": "notContainsErrors" }[name];
    return simple ? { type: simple } : null;
  }

  const limitsOf = (nodes) => nodes.map((node) => ({
    type: LIMITS[node.getAttribute("calcext:type")] || "num", value: formulaOf(node.getAttribute("calcext:value") || "0"), above: false,
  }));

  /** What a rule draws by itself: a scale, a bar, or an icon. */
  function drawnRule(node) {
    const get = (name) => node.getAttribute(`calcext:${name}`) || "";
    if (node.localName === "color-scale") {
      const entries = named(node, "color-scale-entry");
      return { type: "colorScale", limits: limitsOf(entries), colors: entries.map((entry) => solid(entry.getAttribute("calcext:color")) || "#ffffff") };
    }
    const limits = limitsOf(kids(node).filter((entry) => /^(formatting-entry|data-bar-entry|icon-set-entry)$/.test(entry.localName)));
    if (node.localName === "data-bar") {
      return {
        type: "dataBar", limits,
        bar: {
          color: solid(get("positive-color")) || "#0000ff", negative: solid(get("negative-color")) || "#ff0000", axis: get("axis-position") !== "none",
          shortest: Number(get("min-length")) || 0, longest: Number(get("max-length")) || 100, onlyBar: get("show-value") === "false",
        },
      };
    }
    if (node.localName === "icon-set") {
      return { type: "iconSet", limits, icons: { set: get("icon-set-type"), reverse: false, onlyIcon: get("show-value") === "false", own: null } };
    }
    return null;
  }

  const topLeft = (ranges) => ({ r: Math.min(...ranges.map((range) => range.s.r)), c: Math.min(...ranges.map((range) => range.s.c)) });

  /**
   * The rules of one table. `look` gives the formatting that a named style adds, and `mapped`
   * lists the cells whose own style holds conditions, as { maps, ranges }, in the way of older files.
   */
  function rulesOf(table, look, mapped) {
    const rules = [];
    const push = (rule, ranges, base, more) => {
      if (rule && ranges.length) rules.push({ ...rule, ...more, ranges, ...(base ? { origin: base.s } : {}), priority: rules.length + 1 });
    };
    const formats = named(named(table, "conditional-formats")[0], "conditional-format");
    for (const format of formats) {
      const ranges = areasOf(format.getAttribute("calcext:target-range-address")).map(({ s, e }) => ({ s, e }));
      const conditions = named(format, "condition");
      for (const node of kids(format)) {
        const [base] = areasOf(node.getAttribute("calcext:base-cell-address"));
        // Only the first condition of a format that is met counts.
        const more = { style: look(node.getAttribute("calcext:apply-style-name") || node.getAttribute("calcext:style")), stopIfTrue: conditions.length > 1 };
        if (node.localName === "condition") push(conditionOf(node.getAttribute("calcext:value") || ""), ranges, base, more);
        else if (node.localName === "date-is") {
          const formula = DATES[node.getAttribute("calcext:date")];
          if (!formula || !ranges.length) continue;
          const { r, c } = topLeft(ranges);
          const cell = `${columnName(c)}${r + 1}`;
          push({ type: "expression", formulas: [`AND(ISNUMBER(${cell}),${formula.replace(/@/g, cell)})`] }, ranges, null, more);
        } else push(drawnRule(node), ranges, null, { stopIfTrue: false });
      }
    }
    if (formats.length) return rules;
    for (const { maps, ranges } of mapped) {
      for (const map of maps) {
        const [base] = areasOf(map.getAttribute("style:base-cell-address"));
        push(conditionOf(map.getAttribute("style:condition") || ""), ranges, base, { style: look(map.getAttribute("style:apply-style-name")), stopIfTrue: true });
      }
    }
    return rules;
  }

  function columnName(index) {
    let name = "";
    for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26)) name = String.fromCharCode(65 + ((value - 1) % 26)) + name;
    return name;
  }

  // ---- Charts ----

  const PLOTS = {
    bar: { kind: "bar" }, gantt: { kind: "bar" }, line: { kind: "line" }, stock: { kind: "line" }, area: { kind: "area" },
    circle: { kind: "pie" }, ring: { kind: "pie", hole: 0.5 }, scatter: { kind: "scatter" }, bubble: { kind: "bubble" },
    radar: { kind: "radar" }, "filled-radar": { kind: "radar", filled: true },
  };
  const textOf = (node) => named(node, "p").map((part) => part.textContent).join("\n").trim();

  /** The table beside a chart, which repeats its numbers. */
  function localTable(chart) {
    const [table] = named(chart, "table");
    const rows = [];
    for (const row of everyNamed(table, "table-row")) {
      const cells = [];
      for (const cell of kids(row).filter((node) => /table-cell$/.test(node.localName))) {
        const value = cell.getAttribute("office:value-type") === "float" ? Number(cell.getAttribute("office:value")) : NaN;
        const entry = { value: Number.isFinite(value) ? value : null, text: textOf(cell), source: everyNamed(cell, "desc")[0]?.textContent || "" };
        for (let count = Math.min(MAX_POINTS, times(cell, "table:number-columns-repeated")); count > 0; count -= 1) cells.push(entry);
      }
      if (rows.length > MAX_POINTS) break;
      rows.push(cells);
    }
    return function cellsAt(address) {
      const [area] = areasOf(address);
      if (area?.sheet === "local-table") {
        const found = [];
        for (let r = area.s.r; r <= Math.min(area.e.r, rows.length - 1); r += 1)
          for (let c = area.s.c; c <= Math.min(area.e.c, (rows[r]?.length || 0) - 1); c += 1) found.push(rows[r][c]);
        return found;
      }
      for (let r = 0; r < rows.length; r += 1) {
        const c = rows[r].findIndex((cell) => cell.source === address);
        // Numbers go down from the cell that names where they come from.
        if (c >= 0) return r ? rows.slice(r).map((row) => row[c]).filter(Boolean) : [rows[r][c]];
      }
      return [];
    };
  }

  function readChart(document) {
    const [chart] = everyNamed(document, "chart").filter((node) => node.hasAttribute("chart:class"));
    const area = named(chart, "plot-area")[0];
    if (!area) return null;
    const styles = new Map(everyNamed(document, "style").map((node) => [node.getAttribute("style:name"), node]));
    const property = (node, name) => {
      for (const part of kids(styles.get(node?.getAttribute("chart:style-name")))) if (part.hasAttribute(name)) return part.getAttribute(name);
      return "";
    };
    const colorOf = (node, kind) => {
      const line = ["line", "scatter", "radar"].includes(kind);
      if (!line && property(node, "draw:fill") && property(node, "draw:fill") !== "solid") return "";
      return solid(property(node, line ? "svg:stroke-color" : "draw:fill-color"));
    };
    const cellsAt = localTable(chart);
    const reference = (address) => areasOf(address).filter(({ sheet }) => sheet !== "local-table").map(withSheet).join(",");
    const axes = named(area, "axis");
    const axis = (dimension) => axes.find((node) => node.getAttribute("chart:dimension") === dimension);
    const categories = axes.flatMap((node) => named(node, "categories"))[0]?.getAttribute("table:cell-range-address") || "";
    const base = chart.getAttribute("chart:class").replace(/^.*:/, "");
    const plots = new Map();
    const shared = [];
    for (const [order, node] of named(area, "series").entries()) {
      const type = (node.getAttribute("chart:class") || base).replace(/^.*:/, "");
      if (!PLOTS[type]) continue;
      const secondary = /secondary/.test(node.getAttribute("chart:attached-axis") || "");
      const key = `${type} ${secondary}`;
      if (!plots.has(key)) {
        plots.set(key, {
          ...PLOTS[type], secondary, series: [],
          horizontal: property(area, "chart:vertical") === "true",
          grouping: property(area, "chart:percentage") === "true" ? "percentStacked" : property(area, "chart:stacked") === "true" ? "stacked" : "clustered",
          lines: true,
        });
      }
      const plot = plots.get(key);
      // Series after the first leave out what they have in common with it.
      const domains = named(node, "domain").map((item) => item.getAttribute("table:cell-range-address"));
      domains.forEach((address, index) => { shared[index] ||= address; });
      const [first, second] = [domains[0] || shared[0], domains[1] || shared[1]];
      const values = node.getAttribute("chart:values-cell-range-address");
      const label = node.getAttribute("chart:label-cell-address");
      // The numbers of a bubble are its size, and its first domain is its height.
      const parts = plot.kind === "bubble" ? { values: first, xs: second, sizes: values } : { values, xs: first };
      const numbers = (address) => (address ? cellsAt(address).map((cell) => cell.value) : []);
      const colors = [];
      for (const point of named(node, "data-point")) {
        const own = point.getAttribute("chart:style-name") ? colorOf(point, "bar") : "";
        for (let count = Math.min(MAX_POINTS, times(point, "chart:repeated")); count > 0 && colors.length < MAX_POINTS; count -= 1) colors.push(own);
      }
      const points = plot.kind === "scatter" || plot.kind === "bubble";
      plot.series.push({
        order,
        name: node.getAttribute("loext:label-string") || (label && cellsAt(label).map((cell) => cell.text).join(" ")) || "",
        color: colorOf(node, plot.kind), colors: plot.kind === "pie" || plot.kind === "bar" ? colors : [],
        line: type === "stock" || property(node, "draw:stroke") === "none" ? false : undefined,
        values: numbers(parts.values), xs: numbers(parts.xs), sizes: numbers(parts.sizes),
        categories: categories ? cellsAt(categories).map((cell) => cell.text || null) : [],
        refs: {
          name: reference(label), values: reference(parts.values),
          categories: reference(points ? parts.xs : categories), sizes: reference(parts.sizes),
        },
      });
    }
    return {
      plots: Array.from(plots.values()), title: textOf(named(chart, "title")[0]),
      categoryTitle: textOf(named(axis("x"), "title")[0]), valueTitle: textOf(named(axis("y"), "title")[0]),
    };
  }

  // ---- What stands on the sheets ----

  const SHAPES = new Set(["custom-shape", "rect", "ellipse", "circle", "caption", "line", "polyline", "polygon", "path", "connector", "regular-polygon", "measure"]);

  const KINDS = {
    rectangle: "rect", "round-rectangle": "roundRect", "isosceles-triangle": "triangle", "right-triangle": "rtTriangle", cross: "plus",
    "right-arrow": "rightArrow", "left-arrow": "leftArrow", "up-arrow": "upArrow", "down-arrow": "downArrow", "left-right-arrow": "leftRightArrow",
    "pentagon-right": "homePlate", "flowchart-process": "rect", "flowchart-decision": "diamond", "flowchart-terminator": "roundRect",
    "flowchart-data": "parallelogram", "rectangular-callout": "rect", "round-rectangular-callout": "roundRect", "round-callout": "ellipse", circle: "ellipse",
  };

  /** How a shape looks, for shape-view.js, or null when its form is not known. */
  function lookOf(shape, property) {
    const [geometry] = named(shape, "enhanced-geometry");
    const type = geometry?.getAttribute("draw:type") || "";
    const [, number] = /^mso-spt(\d+)$/.exec(type) || [];
    const plain = { frame: "rect", rect: "rect", ellipse: "ellipse", circle: "ellipse", caption: "rect", line: "line" }[shape.localName];
    const kind = plain || (number ? ShapeView.NUMBERS[number] : KINDS[type] || type.replace(/^ooxml-/, "")) || "";
    if (!ShapeView.known(kind) || shape.getAttribute("draw:transform")) return null;
    const get = (name) => property("graphic", shape.getAttribute("draw:style-name"), name);
    const own = shape.localName === "frame" ? "none" : "solid";
    const flag = (name) => geometry?.getAttribute(name) === "true";
    const [x1, y1, x2, y2] = ["x1", "y1", "x2", "y2"].map((name) => emu(shape.getAttribute(`svg:${name}`)));
    return {
      kind, fill: (get("draw:fill") || own) === "solid" ? solid(get("draw:fill-color")) || (own === "solid" ? "#729fcf" : "") : "",
      opacity: get("draw:opacity") ? parseFloat(get("draw:opacity")) / 100 : 1,
      line: (get("draw:stroke") || own) === "none" ? "" : solid(get("svg:stroke-color")) || "#3465a4", width: emu(get("svg:stroke-width")) / 9525 || 1, dashed: get("draw:stroke") === "dash",
      flipH: kind === "line" ? x2 < x1 : flag("draw:mirror-horizontal"), flipV: kind === "line" ? y2 < y1 : flag("draw:mirror-vertical"),
    };
  }

  function textRuns(shape, property) {
    const runs = [];
    const paragraphs = everyNamed(shape, "p");
    const read = (node, style) => {
      for (const child of Array.from(node.childNodes || [])) {
        if (child.nodeType === 3) runs.push({ text: child.textContent, ...style });
        else if (child.localName === "s") runs.push({ text: " ".repeat(Math.min(100, times(child, "text:c"))), ...style });
        else if (child.localName === "tab" || child.localName === "line-break") runs.push({ text: child.localName === "tab" ? "\t" : "\n", ...style });
        else if (child.nodeType === 1) {
          const name = child.getAttribute("text:style-name");
          const get = (key) => (name ? property("text", name, key) : "");
          read(child, {
            size: parseFloat(get("fo:font-size")) || style.size,
            bold: get("fo:font-weight") ? get("fo:font-weight") === "bold" : style.bold,
            color: solid(get("fo:color")) || style.color,
          });
        }
      }
    };
    paragraphs.forEach((paragraph, index) => {
      if (index) runs.push({ text: "\n", size: 0, bold: false, color: "" });
      read(paragraph, { size: 0, bold: false, color: "" });
    });
    const text = runs.map((run) => run.text).join("").trim();
    return text ? { text, runs } : null;
  }

  /** The kind of a picture without an ending in its name, from its first letters. */
  function typeOf(path, data) {
    const [, ending] = /\.([a-z]+)$/i.exec(path) || [];
    if (ending) return ending.toLowerCase();
    if (data[0] === 0x89 && data[1] === 0x50) return "png";
    if (data[0] === 0xff && data[1] === 0xd8) return "jpeg";
    return String.fromCharCode(...data.subarray(40, 44)) === " EMF" ? "emf" : "";
  }

  const pathOf = (node) => (node?.getAttribute("xlink:href") || "").replace(/^\.\/|\/$/g, "");

  /** The paths inside the package that the drawings of a document need. */
  function neededPaths(content) {
    const paths = [];
    for (const node of everyNamed(content, "image")) if (pathOf(node)) paths.push(pathOf(node));
    for (const node of everyNamed(content, "object")) if (pathOf(node)) paths.push(`${pathOf(node)}/content.xml`);
    return paths;
  }

  /**
   * The objects of every table, and the pictures that they show. `files` holds the bytes at
   * `neededPaths`, `parse` reads XML, and `property` finds a property of a named style.
   */
  function objectsOf(tables, files, parse, property) {
    const pictures = [];
    const known = new Map();
    const picture = (path) => {
      if (!known.has(path)) {
        const data = files.get(path);
        const type = data ? typeOf(path, data) : "";
        known.set(path, type ? pictures.push({ type, data }) - 1 : null);
      }
      return known.get(path);
    };

    function readShape(shape, place, found) {
      const kind = shape.localName;
      if (kind === "g" || kind === "a") {
        for (const child of kids(shape)) readShape(child, place, found);
        return;
      }
      if (kind !== "frame" && !SHAPES.has(kind)) return;
      const [end] = areasOf(shape.getAttribute("table:end-cell-address"));
      const at = {
        ...place, colOff: emu(shape.getAttribute("svg:x")), rowOff: emu(shape.getAttribute("svg:y")),
        extCx: emu(shape.getAttribute("svg:width")), extCy: emu(shape.getAttribute("svg:height")),
        ...(end && place.inCell ? {
          toRow: end.s.r, toCol: end.s.c, toRowOff: emu(shape.getAttribute("table:end-y")), toColOff: emu(shape.getAttribute("table:end-x")),
        } : {}),
      };
      delete at.inCell;
      if (kind === "line") {
        const [x1, y1, x2, y2] = ["x1", "y1", "x2", "y2"].map((side) => emu(shape.getAttribute(`svg:${side}`)));
        Object.assign(at, { colOff: Math.min(x1, x2), rowOff: Math.min(y1, y2), extCx: Math.abs(x2 - x1), extCy: Math.abs(y2 - y1) });
      }
      const name = shape.getAttribute("draw:name") || "";
      const [object] = named(shape, "object");
      const source = object && files.get(`${pathOf(object)}/content.xml`);
      const chart = source ? readChart(parse(new TextDecoder().decode(source))) : null;
      const image = named(shape, "image").map((node) => picture(pathOf(node))).find((index) => index != null);
      const written = textRuns(shape, property);
      if (chart) found.items.push({ type: "chart", name, ...at, chart });
      else if (image != null) found.items.push({ type: "image", name, ...at, picture: image });
      else {
        const look = lookOf(shape, property);
        const middle = property("graphic", shape.getAttribute("draw:style-name"), "draw:textarea-vertical-align") === "middle";
        const looks = { ...at, ...(look ? { shape: look } : {}) };
        if (written) found.items.push({ type: "text", ...looks, ...written, ...(middle ? { middle } : {}) });
        else if (look && !object && (look.fill || look.line)) found.items.push({ type: "shape", ...looks });
        else found.plain += 1;
      }
    }

    const sheets = tables.map((table) => {
      const found = { items: [], plain: 0 };
      let r = 0;
      const walk = (node) => {
        for (const child of kids(node)) {
          if (child.localName === "shapes") for (const shape of kids(child)) readShape(shape, { row: 0, col: 0 }, found);
          else if (child.localName === "table-row") {
            let c = 0;
            for (const cell of kids(child)) {
              if (!/table-cell$/.test(cell.localName)) continue;
              for (const shape of kids(cell)) if (shape.prefix === "draw" || /^draw:/.test(shape.nodeName)) readShape(shape, { row: r, col: c, inCell: true }, found);
              c += times(cell, "table:number-columns-repeated");
            }
            r += times(child, "table:number-rows-repeated");
          } else if (/^table-(header-)?row(s|-group)$/.test(child.localName)) walk(child);
        }
      };
      walk(table);
      return found;
    });
    return { sheets, pictures };
  }

  return { rulesOf, neededPaths, objectsOf, conditionOf, formulaOf };
});
