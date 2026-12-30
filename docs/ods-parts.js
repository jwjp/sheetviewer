// Conditional formats, pictures, text boxes, and charts of ODS files, in the forms that
// cell-rules.js and cell-objects.js take. It reads XML, so it runs in the page and not in the worker.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.OdsParts = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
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

  const LINES = new Set(["line", "connector", "measure"]);
  const SHAPES = new Set(["custom-shape", "rect", "ellipse", "circle", "caption", "line", "polyline", "polygon", "path", "connector", "regular-polygon", "measure"]);

  const NAMED = { left: () => 0, top: () => 0, pi: () => Math.PI, hasstroke: () => 1, hasfill: () => 1 };
  const FUNCTIONS = {
    abs: Math.abs, sqrt: (value) => Math.sqrt(Math.max(0, value)), sin: Math.sin, cos: Math.cos, tan: Math.tan, atan: Math.atan,
    atan2: Math.atan2, min: Math.min, max: Math.max, if: (test, yes, no) => (test > 0 ? yes : no),
  };

  /** Gives the numbers behind words such as "?f3", "$0", and "logwidth" in the path of a custom shape. */
  function numbersOf(geometry, size) {
    const box = (geometry.getAttribute("svg:viewBox") || "").trim().split(/\s+/).map(Number);
    const [left = 0, top = 0, w = 0, h = 0] = box;
    const settings = (geometry.getAttribute("draw:modifiers") || "").trim().split(/\s+/).map(Number);
    const formulas = new Map(named(geometry, "equation").map((node) => [node.getAttribute("draw:name"), node.getAttribute("draw:formula") || ""]));
    const known = new Map();
    const words = {
      ...NAMED, left: () => left, top: () => top, right: () => left + w, bottom: () => top + h, xstretch: () => 0, ystretch: () => 0,
      width: () => w || size.w, height: () => h || size.h, logwidth: () => size.w, logheight: () => size.h,
    };
    const get = (word) => {
      if (word[0] === "$") return settings[Number(word.slice(1))] || 0;
      if (word[0] === "?") {
        const name = word.slice(1);
        if (!known.has(name)) {
          // A formula that needs itself is 0.
          known.set(name, 0);
          known.set(name, formulas.has(name) ? calculate(formulas.get(name)) : 0);
        }
        return known.get(name);
      }
      return Object.hasOwn(words, word) ? words[word]() : Number(word) || 0;
    };
    function calculate(text) {
      const tokens = text.match(/\?\w+|\$\d+|\d*\.?\d+(?:e[+-]?\d+)?|[a-z]\w*|[-+*/(),]/gi) || [];
      let at = 0;
      const single = () => {
        const token = tokens[at++];
        if (token === "-") return -single();
        if (token === "+") return single();
        if (token === "(") {
          const value = sum();
          at += 1;
          return value;
        }
        if (token === undefined) return 0;
        if (tokens[at] === "(" && Object.hasOwn(FUNCTIONS, token)) {
          const values = [];
          do {
            at += 1;
            values.push(sum());
          } while (tokens[at] === ",");
          at += 1;
          return FUNCTIONS[token](...values);
        }
        return get(token);
      };
      const product = () => {
        let value = single();
        while (tokens[at] === "*" || tokens[at] === "/") {
          if (tokens[at++] === "*") value *= single();
          else {
            const by = single();
            value = by ? value / by : 0;
          }
        }
        return value;
      };
      function sum() {
        let value = product();
        while (tokens[at] === "+" || tokens[at] === "-") value += tokens[at++] === "+" ? product() : -product();
        return value;
      }
      const value = sum();
      return Number.isFinite(value) ? value : 0;
    }
    return { get, area: { x: left, y: top, w: w || size.w, h: h || size.h } };
  }

  const PART = 60000;
  const degrees = (y, x) => (Math.atan2(y, x) / Math.PI) * 180;

  /** The path of a custom shape, in the form that shape-view.js takes, or null. */
  function customPath(geometry, size) {
    const text = geometry?.getAttribute("drawooo:enhanced-path") || geometry?.getAttribute("draw:enhanced-path");
    if (!text) return null;
    const { get, area } = numbersOf(geometry, size);
    const paths = [];
    const fresh = () => ({ ...area, fill: "norm", stroke: true, commands: [] });
    let path = fresh();
    let [x, y] = [0, 0];
    const add = (...command) => {
      path.commands.push(command);
      if (command[0] !== "Z" && command[0] !== "A") [x, y] = command.slice(-2);
    };
    // A part of an ellipse around a middle, from one angle on. `joined` draws a line to its start.
    const round = (middleX, middleY, rx, ry, start, sweep, joined) => {
      const place = (angle) => {
        const inner = Math.atan2(rx * Math.sin((angle / 180) * Math.PI), ry * Math.cos((angle / 180) * Math.PI));
        return [middleX + rx * Math.cos(inner), middleY + ry * Math.sin(inner)];
      };
      add(joined ? "L" : "M", ...place(start));
      add("A", rx, ry, start * PART, sweep * PART);
      [x, y] = place(start + sweep);
    };
    const COUNTS = { M: 2, L: 2, C: 6, Q: 4, T: 6, U: 6, A: 8, B: 8, W: 8, V: 8, X: 2, Y: 2, G: 4 };
    for (const [, letter, rest] of text.matchAll(/([A-Z])([^A-Z]*)/g)) {
      if (letter === "Z") add("Z");
      else if (letter === "N") {
        if (path.commands.length) paths.push(path);
        path = fresh();
      } else if (letter === "F") path.fill = "none";
      else if (letter === "S") path.stroke = false;
      const count = COUNTS[letter];
      if (!count) continue;
      const values = (rest.match(/\?\w+|\$\d+|-?\d*\.?\d+(?:e[+-]?\d+)?|[a-z]+/gi) || []).map(get);
      for (let at = 0, turn = 0; at + count <= values.length; at += count, turn += 1) {
        const part = values.slice(at, at + count);
        if (letter === "M") add(at ? "L" : "M", ...part);
        else if ("LCQ".includes(letter)) add(letter, ...part);
        else if (letter === "T" || letter === "U") {
          const [middleX, middleY, rx, ry, from, to] = part;
          const sweep = Math.abs(to - from) >= 360 ? 360 : (((to - from) % 360) + 360) % 360;
          round(middleX, middleY, rx, ry, from, sweep, letter === "T" && path.commands.length);
        } else if ("ABWV".includes(letter)) {
          const [x1, y1, x2, y2, x3, y3, x4, y4] = part;
          const [middleX, middleY] = [(x1 + x2) / 2, (y1 + y2) / 2];
          const [from, to] = [degrees(y3 - middleY, x3 - middleX), degrees(y4 - middleY, x4 - middleX)];
          const forward = (((to - from) % 360) + 360) % 360;
          const sweep = letter === "W" || letter === "V" ? forward || 360 : forward ? forward - 360 : -360;
          round(middleX, middleY, Math.abs(x2 - x1) / 2, Math.abs(y2 - y1) / 2, from, sweep, (letter === "A" || letter === "W") && path.commands.length);
        } else if (letter === "G") {
          const [rx, ry, from, sweep] = part;
          const inner = Math.atan2(rx * Math.sin((from / 180) * Math.PI), ry * Math.cos((from / 180) * Math.PI));
          round(x - rx * Math.cos(inner), y - ry * Math.sin(inner), rx, ry, from, sweep, true);
        } else {
          // A quarter of an ellipse. The ones that follow leave the other way.
          const [toX, toY] = part;
          const flat = (letter === "X") !== Boolean(turn % 2);
          const bend = 0.5523;
          if (flat) add("C", x + (toX - x) * bend, y, toX, toY - (toY - y) * bend, toX, toY);
          else add("C", x, y + (toY - y) * bend, toX - (toX - x) * bend, toY, toX, toY);
        }
      }
    }
    if (path.commands.length) paths.push(path);
    return paths.length ? { paths } : null;
  }

  /** The path of a line with corners, a freeform, or an outline, or null. */
  function drawnPath(shape) {
    const [x, y, w, h] = (shape.getAttribute("svg:viewBox") || "").trim().split(/\s+/).map(Number);
    if (!Number.isFinite(h)) return null;
    // A line that is quite level has no height of its own.
    const path = { x, y, w: w || 1, h: h || 1, fill: "norm", stroke: true, commands: [] };
    if (shape.localName !== "path") {
      const numbers = (shape.getAttribute("draw:points") || "").match(/-?[\d.]+/g)?.map(Number) || [];
      for (let at = 0; at + 2 <= numbers.length; at += 2) path.commands.push([at ? "L" : "M", numbers[at], numbers[at + 1]]);
      if (shape.localName === "polygon") path.commands.push(["Z"]);
      else path.fill = "none";
    } else path.commands = svgCommands(shape.getAttribute("svg:d") || "");
    return path.commands.length > 1 ? { paths: [path] } : null;
  }

  /** An SVG path in the few commands that shape-view.js knows. */
  function svgCommands(text) {
    const commands = [];
    const COUNTS = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 };
    let [x, y, startX, startY, bendX, bendY, before] = [0, 0, 0, 0, 0, 0, ""];
    for (const [, sign, rest] of text.matchAll(/([MLHVCSQTAZ])([^MLHVCSQTAZ]*)/gi)) {
      const letter = sign.toUpperCase();
      const own = sign !== letter;
      const numbers = rest.match(/-?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?/gi)?.map(Number) || [];
      const count = COUNTS[letter];
      if (!count) {
        commands.push(["Z"]);
        [x, y, before] = [startX, startY, "Z"];
        continue;
      }
      for (let at = 0; at + count <= numbers.length; at += count) {
        let part = numbers.slice(at, at + count);
        if (letter === "H") part = [part[0] + (own ? x : 0), y];
        else if (letter === "V") part = [x, part[0] + (own ? y : 0)];
        else if (letter === "A") part = [part[5] + (own ? x : 0), part[6] + (own ? y : 0)];
        else if (own) part = part.map((value, index) => value + (index % 2 ? y : x));
        const mirrored = (letters) => (letters.includes(before) ? [2 * x - bendX, 2 * y - bendY] : [x, y]);
        let command = letter === "M" && !at ? "M" : "L";
        if (letter === "S") part = [...mirrored("CS"), ...part];
        if (letter === "T") part = [...mirrored("QT"), ...part];
        if ("CS".includes(letter)) command = "C";
        if ("QT".includes(letter)) command = "Q";
        commands.push([command, ...part]);
        [bendX, bendY] = part.slice(-4);
        [x, y] = part.slice(-2);
        if (command === "M") [startX, startY] = [x, y];
        before = letter;
      }
    }
    return commands;
  }

  /** The end of a line by the name of its form, which LibreOffice and others choose freely. */
  function endOf(name, width, line) {
    if (!name) return null;
    const type = /oval|circle|kreis/i.test(name) ? "oval" : /diamond|square|raute/i.test(name) ? "diamond" : /concave|stealth/i.test(name) ? "stealth"
      : /open|line.?arrow|dimension/i.test(name) ? "arrow" : "triangle";
    const size = Math.max(2, Math.min(12, (width || 9525 * 6) / 9525 / Math.max(2, line)));
    return { type, w: size, len: size };
  }

  const percent = (text) => (text ? parseFloat(text) / 100 : 1);

  /** An angle in degrees. Without a unit the number counts tenths of one. */
  const angleOf = (text) => (/[a-z]/i.test(text || "") ? parseFloat(text) * (/grad$/.test(text) ? 0.9 : /rad$/.test(text) ? 180 / Math.PI : 1) : Number(text || 0) / 10) || 0;

  function gradientOf(node) {
    if (!node) return null;
    const ink = (side) => {
      const hex = solid(node.getAttribute(`draw:${side}-color`));
      const strength = percent(node.getAttribute(`draw:${side}-intensity`));
      return hex && `#${[1, 3, 5].map((at) => Math.round(parseInt(hex.slice(at, at + 2), 16) * strength).toString(16).padStart(2, "0")).join("")}`;
    };
    const [first, last] = [ink("start"), ink("end")];
    if (!first || !last) return null;
    const border = percent(node.getAttribute("draw:border") || "0%");
    const turned = angleOf(node.getAttribute("draw:angle"));
    const style = node.getAttribute("draw:style");
    if (style === "axial") {
      return { angle: 90 - turned, stops: [{ at: border / 2, color: first }, { at: 0.5, color: last }, { at: 1 - border / 2, color: first }] };
    }
    if (style && style !== "linear") return { radial: true, stops: [{ at: 0, color: last }, { at: 1 - border, color: first }] };
    return { angle: 90 - turned, stops: [{ at: border, color: first }, { at: 1, color: last }] };
  }

  /** How a shape looks, for shape-view.js, or null when its form is not known. */
  /** A hatch or a picture as the fill of a shape. */
  function dressOf(get, book) {
    const kind = get("draw:fill");
    if (kind === "hatch") {
      const source = book.drawn("hatch", get("draw:fill-hatch-name"));
      if (!source) return {};
      const angle = angleOf(source.getAttribute("draw:rotation"));
      const turns = { double: [0, 90], triple: [0, 90, 45] }[source.getAttribute("draw:style")] || [0];
      return {
        hatch: {
          turns: turns.map((turn) => angle + turn), gap: emu(source.getAttribute("draw:distance")) / 9525 || 4,
          ink: solid(source.getAttribute("draw:color")) || "#000000", back: get("draw:fill-hatch-solid") === "true" ? solid(get("draw:fill-color")) : "",
        },
      };
    }
    if (kind !== "bitmap") return {};
    const index = book.picture(pathOf(book.drawn("fill-image", get("draw:fill-image-name"))));
    if (index == null) return {};
    const repeat = get("style:repeat") || "repeat";
    const [w, h] = ["width", "height"].map((side) => emu(get(`draw:fill-image-${side}`)) / 9525);
    const words = (get("draw:fill-image-ref-point") || (repeat === "repeat" ? "top-left" : "center")).split("-");
    const corner = `${words.includes("top") ? "t" : words.includes("bottom") ? "b" : ""}${words.includes("left") ? "l" : words.includes("right") ? "r" : ""}` || "ctr";
    const opacity = percent(get("draw:opacity"));
    return { picture: { index, ...(opacity < 1 ? { opacity } : {}), ...(repeat === "stretch" ? {} : { tiled: true, corner, ...(w >= 1 && h >= 1 ? { tile: { w, h } } : {}) }) } };
  }

  /** The shadow and the depth of a shape. */
  function effectsOf(get, geometry) {
    const found = {};
    const size = (name) => emu(get(name)) / 9525;
    if (get("draw:shadow") === "visible") {
      found.shadow = {
        color: solid(get("draw:shadow-color")) || "#808080", opacity: percent(get("draw:shadow-opacity")),
        dx: size("draw:shadow-offset-x"), dy: size("draw:shadow-offset-y"), blur: size("loext:shadow-blur"),
      };
    }
    if (size("loext:glow-radius") > 0) found.glow = { color: solid(get("loext:glow-color")) || "#000000", opacity: percent(get("loext:glow-opacity")), radius: size("loext:glow-radius") };
    if (size("loext:softedge-radius") > 0) found.soft = size("loext:softedge-radius");
    if (geometry?.getAttribute("draw:extrusion") === "true") {
      const pair = (name, usual) => {
        const values = (geometry.getAttribute(name) || "").trim().split(/\s+/).map(parseFloat);
        return values.length > 1 && values.every(Number.isFinite) ? values : usual;
      };
      const [amount, angle] = pair("draw:extrusion-skew", [50, -135]);
      const [lat, lon] = pair("draw:extrusion-rotation-angle", [0, 0]);
      found.depth = Math.min(400, emu((geometry.getAttribute("draw:extrusion-depth") || "").trim().split(/\s+/)[0]) / 9525 || 48);
      const turn = (angle / 180) * Math.PI;
      found.view = Math.abs(lat) > 0.5 || Math.abs(lon) > 0.5 ? { lat: -lat, lon, rev: 0 } : { slide: [(-Math.cos(turn) * amount) / 100, (Math.sin(turn) * amount) / 100] };
      if (geometry.getAttribute("draw:extrusion-color") === "true") found.sides = solid(get("dr3d:extrusion-color") || get("draw:extrusion-color")) || solid(get("draw:secondary-fill-color"));
      if (!found.sides) delete found.sides;
    }
    return found;
  }

  function lookOf(shape, book, size) {
    const [geometry] = named(shape, "enhanced-geometry");
    const plain = { frame: "rect", rect: "rect", ellipse: "ellipse", circle: "ellipse", caption: "rect", line: "line", measure: "line" }[shape.localName];
    const path = plain ? null : geometry ? customPath(geometry, size)
      : drawnPath(shape);
    const kind = plain || (shape.localName === "connector" && !path ? "line" : "");
    if (!kind && !path) return null;
    const get = (name) => book.property("graphic", shape.getAttribute("draw:style-name"), name);
    const own = shape.localName === "frame" ? "none" : "solid";
    const flag = (name) => geometry?.getAttribute(name) === "true";
    const [x1, y1, x2, y2] = ["x1", "y1", "x2", "y2"].map((name) => emu(shape.getAttribute(`svg:${name}`)));
    const gradient = get("draw:fill") === "gradient" ? gradientOf(book.drawn("gradient", get("draw:fill-gradient-name"))) : null;
    const dress = dressOf(get, book);
    const width = emu(get("svg:stroke-width")) / 9525 || 1;
    const line = (get("draw:stroke") || own) === "none" ? "" : solid(get("svg:stroke-color")) || "#3465a4";
    const ends = ["start", "end"].map((side) => endOf(get(`draw:marker-${side}`), emu(get(`draw:marker-${side}-width`)), width));
    const connected = shape.localName === "connector";
    return {
      kind, ...(path ? { path } : {}),
      fill: connected ? "" : gradient ? gradient.stops[0].color : (get("draw:fill") || own) === "solid" ? solid(get("draw:fill-color")) || (own === "solid" ? "#729fcf" : "") : "",
      ...(gradient ? { gradient } : {}), ...(connected ? {} : dress), ...effectsOf(get, geometry), opacity: percent(get("draw:opacity")), line, width, dashed: get("draw:stroke") === "dash",
      ...(ends[0] ? { start: ends[0] } : {}), ...(ends[1] ? { end: ends[1] } : {}),
      flipH: kind === "line" ? x2 < x1 : flag("draw:mirror-horizontal"), flipV: kind === "line" ? y2 < y1 : flag("draw:mirror-vertical"),
    };
  }

  /** Where a shape stands that is turned: around its corner first, and then moved. */
  function turnedPlace(shape, size) {
    const text = shape.getAttribute("draw:transform") || "";
    if (!text) return null;
    const angle = Number(/rotate\s*\(\s*(-?[\d.e-]+)/i.exec(text)?.[1]) || 0;
    const [, left, top] = /translate\s*\(\s*(\S+?)[\s,]+(\S+?)\s*\)/i.exec(text) || [];
    const [x, y] = [size.w / 2, size.h / 2];
    const middle = [x * Math.cos(angle) + y * Math.sin(angle) + emu(left), y * Math.cos(angle) - x * Math.sin(angle) + emu(top)];
    const turn = ((((-angle * 180) / Math.PI) % 360) + 360) % 360;
    return { colOff: Math.round(middle[0] - x), rowOff: Math.round(middle[1] - y), ...(Math.round(turn * 10) % 3600 ? { turn } : {}) };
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
  function neededPaths(content, shared) {
    const paths = [];
    for (const node of everyNamed(content, "image")) if (pathOf(node)) paths.push(pathOf(node));
    for (const node of [content, shared].flatMap((part) => (part ? everyNamed(part, "fill-image") : []))) if (pathOf(node)) paths.push(pathOf(node));
    for (const node of everyNamed(content, "object")) if (pathOf(node)) paths.push(`${pathOf(node)}/content.xml`);
    return paths;
  }

  /**
   * The objects of every table, and the pictures that they show. `files` holds the bytes at
   * `neededPaths`, `parse` reads XML, and `book` finds the properties of named styles.
   */
  function objectsOf(tables, files, parse, book) {
    const { property } = book;
    const pictures = [];
    book.picture = (path) => (path ? picture(path) : null);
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
      const size = { w: at.extCx, h: at.extCy };
      const turned = turnedPlace(shape, size);
      if (turned) {
        for (const name of ["toRow", "toCol", "toRowOff", "toColOff"]) delete at[name];
        Object.assign(at, turned);
      }
      if (LINES.has(kind)) {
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
        const look = lookOf(shape, book, size);
        const middle = property("graphic", shape.getAttribute("draw:style-name"), "draw:textarea-vertical-align") === "middle";
        if (look?.view && at.turn) look.view.turn = at.turn;
        const sides = named(shape, "p").map((node) => property("paragraph", node.getAttribute("text:style-name"), "fo:text-align")).filter(Boolean);
        const center = (sides[0] || property("graphic", shape.getAttribute("draw:style-name"), "fo:text-align")) === "center";
        const looks = { ...at, ...(look ? { shape: look } : {}), ...(center ? { center } : {}) };
        const bent = written && look?.path && named(shape, "enhanced-geometry")[0]?.getAttribute("draw:text-path") === "true";
        if (bent) {
          const { fill, gradient, line, width, opacity, shadow, path } = look;
          const [first] = named(shape, "p").flatMap((node) => [node, ...everyNamed(node, "span")]).map((node) => node.getAttribute("text:style-name")).filter(Boolean)
            .map((style) => property("text", style, "fo:font-family") || property("text", style, "style:font-name")).filter(Boolean);
          const family = first || property("text", shape.getAttribute("draw:text-style-name"), "fo:font-family");
          found.items.push({
            type: "text", ...at, ...written,
            bend: {
              path, color: fill || "none", sized: named(shape, "enhanced-geometry")[0].getAttribute("draw:text-path-scale") === "shape", opacity, ...(family ? { family: family.replace(/^['"]|['"]$/g, "") } : {}), ...(gradient ? { gradient } : {}),
              ...(line ? { stroke: { color: line, width } } : {}), ...(shadow ? { shadow } : {}),
            },
          });
        } else if (written) found.items.push({ type: "text", ...looks, ...written, ...(middle ? { middle } : {}) });
        else if (look && !object && (look.fill || look.hatch || look.picture || look.line)) found.items.push({ type: "shape", ...looks });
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
