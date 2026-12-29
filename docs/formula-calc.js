// Recalculates stored formulas for the current session.
// The workbook object and its saved cell values are left unchanged.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(
    node ? require("./formula-parser.js") : root.FormulaParser,
    node ? require("./formula-functions.js") : root.FormulaFunctions,
  );
  if (node) module.exports = api;
  else root.FormulaCalc = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (FormulaParser, Functions) {
  "use strict";

  const { FormulaError, unsupported } = Functions;
  const { LAST_ROW, LAST_COL } = FormulaParser;

  // The evaluation recurses once per dependency. Longer chains are unwound and
  // continued from the deepest cell so that they do not exhaust the stack.
  const MAX_DEPTH = 48;
  // A range up to this size keeps its exact shape. A larger one, such as a
  // whole column, stops at the last used row and column of the workbook.
  const MAX_EXACT_RANGE = 20000;
  const MAX_CACHED_RANGE_CELLS = 2000000;
  const MAX_ARRAY_CELLS = 2000000;

  const ERROR_CODES = {
    0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A",
  };
  const isError = (value) => value instanceof FormulaError;

  // Not errors of the formula: the chain is too deep, or it returns to itself.
  class Deferred extends Error {}
  class Circular extends Error {}

  class Ref {
    constructor(sheet, r1, c1, r2, c2) {
      Object.assign(this, { sheet, r1, c1, r2, c2 });
    }

    get single() {
      return this.r1 === this.r2 && this.c1 === this.c2;
    }
  }

  class Union {
    constructor(refs) {
      this.refs = refs;
    }
  }

  // How a range is read where one value is expected.
  const ONE = 0; // The cell in the row or column of the formula.
  const LIFTED = 1; // Every cell, inside a function that works on arrays.
  const ARRAY = 2; // Every cell, in an array formula.

  function formulaOf(cell) {
    if (typeof cell?.f !== "string") return "";
    let text = cell.f.trim();
    if (text.startsWith("{") && text.endsWith("}")) text = text.slice(1, -1).trim();
    if (text.startsWith("=")) text = text.slice(1);
    return text;
  }

  function rawValue(cell) {
    if (!cell || cell.v == null) {
      return cell?.t === "e" ? new FormulaError(String(cell.w || "#VALUE!")) : null;
    }
    // An error cell stores a numeric code, which must not be read as a number.
    if (cell.t === "e") {
      const name = String(cell.w || ERROR_CODES[cell.v] || "#VALUE!");
      return new FormulaError(name.startsWith("#") ? name : "#VALUE!");
    }
    if (cell.t === "b") return Boolean(cell.v);
    if (cell.t === "n" || typeof cell.v === "number") {
      const number = Number(cell.v);
      return Number.isFinite(number) ? number : null;
    }
    return String(cell.v);
  }

  function create(workbook, options = {}) {
    const maxRows = options.maxRows || 100000;
    const maxCols = options.maxCols || 1024;
    const { columnName, decodeRange, format } = options;
    const usesDatesFrom1904 = Boolean(workbook?.Workbook?.WBProps?.date1904);
    const sheets = new Map();
    for (const name of workbook?.SheetNames || []) sheets.set(name, workbook.Sheets[name]);
    const foldedSheets = new Map([...sheets.keys()].map((name) => [name.toLocaleLowerCase(), name]));
    const letters = [];
    const caches = new Map();
    const visiting = new Set();
    const rangeCache = new Map();
    const names = new Map();
    let tables = null;
    let cachedRangeCells = 0;
    let depth = 0;
    let deferred = null;
    let used = null;
    let fallbacks = 0;

    function present(value, cell) {
      if (isError(value)) return value.name;
      if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
      if (typeof value === "string") return value;
      const number = value ?? 0;
      if (cell?.z && cell.z !== "General" && format) {
        try {
          const text = format(cell.z, number, usesDatesFrom1904);
          if (text != null && text !== "") return String(text);
        } catch {
          // Keep a general number when the saved format cannot be applied.
        }
      }
      if (number !== 0 && (Math.abs(number) < 1e-9 || Math.abs(number) >= 1e15))
        return String(Number(number.toPrecision(6))).replace("e", "E");
      return String(Math.round(number * 1e10) / 1e10);
    }

    function resolveSheet(name, home) {
      if (!name) return home;
      if (sheets.has(name)) return name;
      const found = foldedSheets.get(name.toLocaleLowerCase());
      // Other workbooks are not read.
      if (!found) throw unsupported();
      return found;
    }

    function cellAt(name, row, col) {
      const sheet = sheets.get(name);
      if (!sheet) return null;
      letters[col] ||= columnName(col - 1);
      return sheet[letters[col] + row] || null;
    }

    function workbookSpan() {
      if (used) return used;
      used = { rows: 1, cols: 1 };
      for (const sheet of sheets.values()) {
        if (!sheet?.["!ref"] || !decodeRange) continue;
        try {
          const range = decodeRange(sheet["!ref"]);
          used.rows = Math.max(used.rows, Math.min(maxRows, range.e.r + 1));
          used.cols = Math.max(used.cols, Math.min(maxCols, range.e.c + 1));
        } catch {
          // An unreadable range still allows single-cell formulas.
        }
      }
      return used;
    }

    function cacheOf(name) {
      if (!caches.has(name)) caches.set(name, new Map());
      return caches.get(name);
    }

    const cellKey = (row, col) => row * (LAST_COL + 1) + col;

    function remember(name, row, col, entry) {
      if (entry.fallback) fallbacks += 1;
      cacheOf(name).set(cellKey(row, col), entry);
      return entry;
    }

    // A formula that is not supported stands for its saved value.
    const saved = (name, row, col, circular) =>
      remember(name, row, col, { value: rawValue(cellAt(name, row, col)), fallback: true, circular });

    function evaluateCell(name, row, col) {
      const cached = cacheOf(name).get(cellKey(row, col));
      if (cached) return cached;
      const cell = cellAt(name, row, col);
      const formula = options.saved ? "" : formulaOf(cell);
      if (!formula) return { value: rawValue(cell), fallback: false };
      const key = `${name}\0${row}\0${col}`;
      if (visiting.has(key)) throw new Circular();
      if (depth >= MAX_DEPTH) {
        deferred = { key, name, row, col };
        throw new Deferred();
      }
      visiting.add(key);
      depth += 1;
      try {
        const place = { sheet: name, row, col, mode: cell.F ? ARRAY : ONE };
        const result = settle(evaluate(FormulaParser.parse(formula), place), place);
        // A formula never leaves its cell empty: a reference to an empty cell gives 0.
        return remember(name, row, col, { value: first(result) ?? 0, fallback: false });
      } catch (error) {
        if (error instanceof Deferred) throw error;
        if (isError(error)) return remember(name, row, col, { value: error, fallback: false });
        return saved(name, row, col, error instanceof Circular);
      } finally {
        visiting.delete(key);
        depth -= 1;
      }
    }

    // Starts an evaluation. A chain that is too deep is finished from its far end.
    function resolve(name, row, col) {
      const pending = [{ key: `${name}\0${row}\0${col}`, name, row, col }];
      const waiting = new Set([pending[0].key]);
      let result = null;
      while (pending.length) {
        const target = pending.at(-1);
        try {
          result = evaluateCell(target.name, target.row, target.col);
        } catch (error) {
          if (error instanceof Deferred && !waiting.has(deferred.key)) {
            pending.push(deferred);
            waiting.add(deferred.key);
            continue;
          }
          // The chain came back to a cell that is still waiting for it.
          result = saved(target.name, target.row, target.col, true);
        }
        pending.pop();
        waiting.delete(target.key);
      }
      return result;
    }

    function cellValue(name, row, col) {
      const entry = evaluateCell(name, row, col);
      if (entry.circular) throw new Circular();
      return entry.value;
    }

    // The start of a range never moves: SUM(A2:A100) must not pick up A1.
    function clamp({ r1, c1, r2, c2 }) {
      if ((r2 - r1 + 1) * (c2 - c1 + 1) <= MAX_EXACT_RANGE) return { r1, c1, r2, c2 };
      const span = workbookSpan();
      return { r1, c1, r2: Math.max(r1, Math.min(r2, span.rows)), c2: Math.max(c1, Math.min(c2, span.cols)) };
    }

    function rowsOf(ref) {
      const { r1, c1, r2, c2 } = clamp(ref);
      const key = `${ref.sheet}\0${r1}\0${c1}\0${r2}\0${c2}`;
      const cached = rangeCache.get(key);
      if (cached) return cached;
      const size = (r2 - r1 + 1) * (c2 - c1 + 1);
      if (size > MAX_CACHED_RANGE_CELLS) throw unsupported();
      const rows = [];
      for (let row = r1; row <= r2; row += 1) {
        const line = [];
        for (let col = c1; col <= c2; col += 1) line.push(cellValue(ref.sheet, row, col));
        rows.push(line);
      }
      if (cachedRangeCells + size <= MAX_CACHED_RANGE_CELLS) {
        cachedRangeCells += size;
        rangeCache.set(key, rows);
      }
      return rows;
    }

    const first = (value) => (Array.isArray(value) ? value[0][0] : value);

    // Turns a reference into a value, or into rows of values.
    function settle(value, place) {
      if (value instanceof Union) throw unsupported();
      if (!(value instanceof Ref)) return value;
      if (value.single) return cellValue(value.sheet, value.r1, value.c1);
      if (place.mode !== ONE) return rowsOf(value);
      return crossing(value, place);
    }

    function crossing(ref, place) {
      if (ref.c1 === ref.c2 && place.row >= ref.r1 && place.row <= ref.r2) return cellValue(ref.sheet, place.row, ref.c1);
      if (ref.r1 === ref.r2 && place.col >= ref.c1 && place.col <= ref.c2) return cellValue(ref.sheet, ref.r1, place.col);
      throw unsupported();
    }

    // Applies a function to single values, or to every position of arrays.
    function lift(values, run) {
      const arrays = values.filter(Array.isArray);
      const guarded = (list) => {
        try {
          return run(...list);
        } catch (error) {
          if (isError(error)) return error;
          throw error;
        }
      };
      if (!arrays.length) return guarded(values);
      const height = Math.max(...arrays.map((rows) => rows.length));
      const width = Math.max(...arrays.map((rows) => rows[0].length));
      if (height * width > MAX_ARRAY_CELLS) throw unsupported();
      const pick = (value, r, c) => {
        if (!Array.isArray(value)) return value;
        const row = value[value.length === 1 ? 0 : r];
        return row === undefined || (row.length > 1 && c >= row.length) ? FormulaError.NA : row[row.length === 1 ? 0 : c];
      };
      return Array.from({ length: height }, (_, r) => Array.from({ length: width }, (_, c) => {
        const result = guarded(values.map((value) => pick(value, r, c)));
        if (Array.isArray(result) && (result.length > 1 || result[0].length > 1)) throw unsupported();
        return first(result);
      }));
    }

    function order(a, b) {
      if (a == null && b == null) return 0;
      const blank = (other) => (typeof other === "string" ? "" : typeof other === "boolean" ? false : 0);
      const [left, right] = [a ?? blank(b), b ?? blank(a)];
      if (typeof left === "number" && typeof right === "number") {
        // Excel compares the 15 digits that it shows.
        if (left === right || Number(left.toPrecision(15)) === Number(right.toPrecision(15))) return 0;
        return left < right ? -1 : 1;
      }
      return Functions.compare(left, right);
    }

    function difference(a, b) {
      const result = a - b;
      return Math.abs(result) < Math.abs(a) * 1e-15 ? 0 : result;
    }

    function operate(operator, a, b) {
      if (isError(a)) return a;
      if (isError(b)) return b;
      switch (operator) {
        case "&": return Functions.toText(a) + Functions.toText(b);
        case "=": return order(a, b) === 0;
        case "<>": return order(a, b) !== 0;
        case "<": return order(a, b) < 0;
        case "<=": return order(a, b) <= 0;
        case ">": return order(a, b) > 0;
        case ">=": return order(a, b) >= 0;
        default:
      }
      const [x, y] = [Functions.toNumber(a), Functions.toNumber(b)];
      if (operator === "/" && !y) return FormulaError.DIV0;
      const result = operator === "+" ? difference(x, -y)
        : operator === "-" ? difference(x, y)
          : operator === "*" ? x * y
            : operator === "/" ? x / y : Functions.power(x, y);
      return Number.isFinite(result) ? result : FormulaError.NUM;
    }

    function rangeBetween(left, right) {
      if (!(left instanceof Ref) || !(right instanceof Ref) || left.sheet !== right.sheet) throw unsupported();
      return new Ref(left.sheet, Math.min(left.r1, right.r1), Math.min(left.c1, right.c1),
        Math.max(left.r2, right.r2), Math.max(left.c2, right.c2));
    }

    function shared(left, right) {
      if (!(left instanceof Ref) || !(right instanceof Ref) || left.sheet !== right.sheet) throw unsupported();
      const [r1, c1] = [Math.max(left.r1, right.r1), Math.max(left.c1, right.c1)];
      const [r2, c2] = [Math.min(left.r2, right.r2), Math.min(left.c2, right.c2)];
      if (r1 > r2 || c1 > c2) return FormulaError.NULL;
      return new Ref(left.sheet, r1, c1, r2, c2);
    }

    // A name can stand for cells, a constant, or a formula. A name written with
    // relative cells means something else in every cell and is not supported.
    function named(name, sheet, place) {
      const home = sheet ? resolveSheet(sheet, place.sheet) : place.sheet;
      const homeIndex = (workbook.SheetNames || []).indexOf(home);
      const key = `${homeIndex}\0${name.toLocaleLowerCase()}`;
      if (!names.has(key)) {
        const matching = (workbook?.Workbook?.Names || [])
          .filter((entry) => String(entry.Name).toLocaleLowerCase() === name.toLocaleLowerCase());
        const entry = matching.find((item) => item.Sheet === homeIndex) || matching.find((item) => item.Sheet == null);
        const tree = entry?.Ref ? FormulaParser.parse(String(entry.Ref).replace(/^=/, "")) : null;
        if (!tree || !isFixed(tree)) names.set(key, null);
        else names.set(key, { tree, busy: false });
      }
      const target = names.get(key);
      if (!target || target.busy) throw unsupported();
      target.busy = true;
      try {
        return evaluate(target.tree, { ...place, mode: ARRAY, shift: null });
      } finally {
        target.busy = false;
      }
    }

    function isFixed(tree) {
      if (Array.isArray(tree)) return tree.every(isFixed);
      if (!tree || typeof tree !== "object") return true;
      if (tree.type === "ref") return tree.fixed && Boolean(tree.sheet);
      return Object.values(tree).every(isFixed);
    }

    function tableRef({ name, items, columns }, place) {
      tables ||= new Map((options.tables?.() || []).map((table) => [table.name.toLocaleLowerCase(), table]));
      const table = tables.get(name.toLocaleLowerCase());
      if (!table) throw unsupported();
      const indexes = columns.map((column) =>
        table.columns.findIndex((title) => title.toLocaleLowerCase() === column.toLocaleLowerCase()));
      if (indexes.includes(-1)) throw unsupported();
      const c1 = table.c1 + (indexes.length ? Math.min(...indexes) : 0);
      const c2 = indexes.length ? table.c1 + Math.max(...indexes) : table.c2;
      const [top, bottom] = [table.r1 + table.header, table.r2 - table.totals];
      const spans = {
        "#all": [table.r1, table.r2],
        "#data": [top, bottom],
        "#headers": table.header ? [table.r1, table.r1] : null,
        "#totals": table.totals ? [table.r2, table.r2] : null,
        "#this row": place.sheet === table.sheet && place.row >= top && place.row <= bottom ? [place.row, place.row] : null,
      };
      const parts = (items.length ? items : ["#data"]).map((item) => spans[item]);
      if (parts.some((part) => !part)) throw unsupported();
      return new Ref(table.sheet, Math.min(...parts.map((part) => part[0])), c1, Math.max(...parts.map((part) => part[1])), c2);
    }

    // The rule of a conditional format is written for one cell and moves with the others.
    // What leaves the sheet on one side comes back on the other, as in Excel.
    function moved(tree, { down, right }) {
      const turn = (value, by, size) => ((((value - 1 + by) % size) + size) % size) + 1;
      const at = (side) => {
        if (!tree.moves[side]) return tree[side];
        return side[0] === "r" ? turn(tree[side], down, LAST_ROW) : turn(tree[side], right, LAST_COL);
      };
      const [r1, r2, c1, c2] = ["r1", "r2", "c1", "c2"].map(at);
      return { sheet: tree.sheet, r1: Math.min(r1, r2), r2: Math.max(r1, r2), c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
    }

    function cells(tree, place) {
      const { sheet, r1, c1, r2, c2 } = place.shift ? moved(tree, place.shift) : tree;
      const make = (name) => new Ref(name, r1, c1, r2, c2);
      if (!sheet.includes(":")) return make(resolveSheet(sheet, place.sheet));
      // Sheet1:Sheet3!A1 is the same cell on every sheet in between.
      const [from, to] = sheet.split(":").map((name) => workbook.SheetNames.indexOf(resolveSheet(name)));
      return new Union(workbook.SheetNames.slice(Math.min(from, to), Math.max(from, to) + 1).map(make));
    }

    function evaluate(tree, place) {
      switch (tree.type) {
        case "value": return tree.value;
        case "missing": return null;
        case "error": return new FormulaError(tree.name);
        case "ref": return cells(tree, place);
        case "array": return tree.rows.map((row) => row.map((value) => (value?.error ? new FormulaError(value.error) : value)));
        case "name": return named(tree.name, tree.sheet, place);
        case "table": return tableRef(tree, place);
        case "union": {
          const refs = tree.items.map((item) => evaluate(item, place));
          if (refs.some((ref) => !(ref instanceof Ref))) throw unsupported();
          return new Union(refs);
        }
        case "range": return rangeBetween(evaluate(tree.left, place), evaluate(tree.right, place));
        case "intersect": return shared(evaluate(tree.left, place), evaluate(tree.right, place));
        case "plus": return evaluate(tree.value, place);
        case "negate": return lift([settle(evaluate(tree.value, place), place)], (value) => -Functions.toNumber(value) || 0);
        case "percent": return lift([settle(evaluate(tree.value, place), place)], (value) => Functions.toNumber(value) / 100);
        case "binary": return lift(
          [settle(evaluate(tree.left, place), place), settle(evaluate(tree.right, place), place)],
          (a, b) => operate(tree.operator, a, b),
        );
        case "call": return callFunction(tree, place);
        default: throw unsupported();
      }
    }

    function callFunction({ name, args }, place) {
      if (Object.hasOwn(special, name)) return special[name](args, place);
      const target = Object.hasOwn(Functions.functions, name) ? Functions.functions[name] : null;
      if (!target || (usesDatesFrom1904 && Functions.dates.has(name))) throw unsupported();
      const inner = Functions.arrayCalls.has(name) && place.mode === ONE ? { ...place, mode: LIFTED } : place;
      const [fixed, repeated = ""] = target.kinds.split("|");
      if (!repeated && args.length > fixed.length) throw unsupported();
      const slots = [];
      const singles = [];
      args.forEach((tree, index) => {
        const kind = index < fixed.length ? fixed[index] : repeated[(index - fixed.length) % repeated.length];
        if (tree.type === "missing") {
          slots.push({ value: null, omitted: true });
          return;
        }
        const value = evaluate(tree, inner);
        if (kind === "s") {
          slots.push({ single: singles.length, isRef: value instanceof Ref });
          singles.push(settle(value, inner));
          return;
        }
        if (value instanceof Union) {
          if (index < fixed.length) throw unsupported();
          for (const ref of value.refs) slots.push({ value: rowsOf(ref), ref });
          return;
        }
        if (!(value instanceof Ref)) slots.push({ value });
        else slots.push({
          value: value.single ? cellValue(value.sheet, value.r1, value.c1) : rowsOf(value),
          ref: value,
          resize: (height, width) => rowsOf(new Ref(value.sheet, value.r1, value.c1, value.r1 + height - 1, value.c1 + width - 1)),
        });
      });
      return lift(singles, (...values) => {
        const result = target.run(...slots.map((slot) =>
          (slot.single === undefined ? slot : { value: values[slot.single], ref: slot.isRef })));
        if (typeof result === "number" && !Number.isFinite(result)) return FormulaError.NUM;
        return result;
      });
    }

    const one = (tree, place) => {
      const value = settle(evaluate(tree, place), place);
      if (Array.isArray(value) && (value.length > 1 || value[0].length > 1)) throw unsupported();
      const result = first(value);
      if (isError(result)) throw result;
      return result;
    };
    const oneNumber = (tree, place, fallback) =>
      (!tree || tree.type === "missing" ? fallback : Functions.toNumber(one(tree, place)));
    const branch = (tree, place) => (tree.type === "missing" ? 0 : evaluate(tree, place));
    // A function that returns the first good value, for the whole or for each position.
    const recover = (test) => ([tree, other], place) => {
      if (!other) throw unsupported();
      let value;
      try {
        value = settle(evaluate(tree, place), place);
      } catch (error) {
        if (!isError(error)) throw error;
        value = error;
      }
      if (!Array.isArray(value)) return isError(value) && test(value) ? branch(other, place) : value;
      if (!value.flat().some((item) => isError(item) && test(item))) return value;
      return lift([value, settle(branch(other, place), place)], (item, spare) => (isError(item) && test(item) ? spare : item));
    };

    const isTotal = (cell) => /\b(?:SUBTOTAL|AGGREGATE)\s*\(/i.test(formulaOf(cell));

    // The values a subtotal counts: not the rows that are out of sight, and not
    // the subtotals inside the range.
    function visibleValues(ref, { hidden, filtered, nested, errors }) {
      const values = [];
      const { r1, c1, r2, c2 } = clamp(ref);
      const rows = sheets.get(ref.sheet)?.["!rows"];
      for (let row = r1; row <= r2; row += 1) {
        if (rows?.[row - 1]?.hidden) {
          if (hidden) continue;
          const byFilter = options.filtered ? options.filtered(ref.sheet, row - 1) : null;
          if (byFilter == null || (byFilter && !filtered)) throw unsupported();
          if (byFilter) continue;
        }
        for (let col = c1; col <= c2; col += 1) {
          if (nested && isTotal(cellAt(ref.sheet, row, col))) continue;
          const value = cellValue(ref.sheet, row, col);
          if (value != null && !(errors && isError(value))) values.push(value);
        }
      }
      return values;
    }

    const TOTALS = ["AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV.S", "STDEV.P", "SUM", "VAR.S", "VAR.P",
      "MEDIAN", "MODE.SNGL", "LARGE", "SMALL", "PERCENTILE.INC", "QUARTILE.INC"];

    function totalOf(code, trees, place, rules, extra) {
      const refs = trees.map((tree) => evaluate(tree, place)).flatMap((value) => (value instanceof Union ? value.refs : [value]));
      if (!refs.length || refs.some((ref) => !(ref instanceof Ref))) throw unsupported();
      const values = refs.flatMap((ref) => visibleValues(ref, rules));
      const run = Functions.functions[TOTALS[code - 1]].run;
      return run({ value: values.map((value) => [value]) }, ...extra);
    }

    // Functions that decide which arguments to read, or that need references.
    const special = {
      IF([test, yes, no], place) {
        if (!yes) throw unsupported();
        const condition = settle(evaluate(test, place), place);
        if (!Array.isArray(condition)) {
          if (Functions.toLogical(condition)) return branch(yes, place);
          return no ? branch(no, place) : false;
        }
        // Outside an array formula, Excel reads one cell here instead of all.
        if (place.mode === LIFTED && evaluate(test, { ...place, mode: ONE }) instanceof Ref) throw unsupported();
        const flat = condition.flat();
        const read = (tree, wanted) => {
          if (!tree) return false;
          return flat.some((value) => !isError(value) && Functions.toLogical(value) === wanted) ? settle(branch(tree, place), place) : null;
        };
        return lift([condition, read(yes, true), read(no, false)], (value, a, b) => (Functions.toLogical(value) ? a : b));
      },
      IFS(trees, place) {
        for (let index = 0; index + 1 < trees.length; index += 2)
          if (Functions.toLogical(one(trees[index], place))) return branch(trees[index + 1], place);
        return FormulaError.NA;
      },
      SWITCH([subject, ...rest], place) {
        const value = one(subject, place);
        let index = 0;
        for (; index + 1 < rest.length; index += 2)
          if (order(value, one(rest[index], place)) === 0) return branch(rest[index + 1], place);
        return index < rest.length ? branch(rest[index], place) : FormulaError.NA;
      },
      CHOOSE([position, ...choices], place) {
        const index = Math.trunc(oneNumber(position, place, 0));
        return index >= 1 && index <= choices.length ? branch(choices[index - 1], place) : FormulaError.VALUE;
      },
      IFERROR: recover(() => true),
      IFNA: recover((error) => error.name === "#N/A"),
      TEXT([source, pattern], place) {
        if (!pattern) throw unsupported();
        const values = [source, pattern].map((tree) => settle(evaluate(tree, place), place));
        return lift(values, (value, code) => {
          if (isError(value)) return value;
          return Functions.formatted(value, Functions.toText(code), format, usesDatesFrom1904);
        });
      },
      T([tree], place) {
        const value = evaluate(tree, place);
        if (value instanceof Ref && !value.single) throw unsupported();
        return Functions.functions.T.run({ value: first(settle(value, place)) });
      },
      SINGLE([tree], place) {
        return settle(evaluate(tree, place), { ...place, mode: ONE });
      },
      ROW([tree], place) {
        const ref = tree ? evaluate(tree, place) : new Ref(place.sheet, place.row, place.col, place.row, place.col);
        if (!(ref instanceof Ref) || ref.r2 - ref.r1 > MAX_EXACT_RANGE) throw unsupported();
        if (ref.r1 === ref.r2 || place.mode === ONE) return ref.r1;
        return Array.from({ length: ref.r2 - ref.r1 + 1 }, (_, index) => [ref.r1 + index]);
      },
      COLUMN([tree], place) {
        const ref = tree ? evaluate(tree, place) : new Ref(place.sheet, place.row, place.col, place.row, place.col);
        if (!(ref instanceof Ref)) throw unsupported();
        if (ref.c1 === ref.c2 || place.mode === ONE) return ref.c1;
        return [Array.from({ length: ref.c2 - ref.c1 + 1 }, (_, index) => ref.c1 + index)];
      },
      ROWS([tree], place) {
        const value = evaluate(tree, place);
        return value instanceof Ref ? value.r2 - value.r1 + 1 : Array.isArray(value) ? value.length : 1;
      },
      COLUMNS([tree], place) {
        const value = evaluate(tree, place);
        return value instanceof Ref ? value.c2 - value.c1 + 1 : Array.isArray(value) ? value[0].length : 1;
      },
      ISREF([tree], place) {
        const value = evaluate(tree, place);
        return value instanceof Ref || value instanceof Union;
      },
      ISFORMULA([tree], place) {
        const ref = evaluate(tree, place);
        if (!(ref instanceof Ref)) throw unsupported();
        return Boolean(formulaOf(cellAt(ref.sheet, ref.r1, ref.c1)));
      },
      INDEX([source, rowTree, colTree, areaTree], place) {
        if (areaTree) throw unsupported();
        const target = evaluate(source, place.mode === ONE ? { ...place, mode: LIFTED } : place);
        if (isError(target)) return target;
        const rows = target instanceof Ref ? null : Array.isArray(target) ? target : [[target]];
        const height = rows ? rows.length : target.r2 - target.r1 + 1;
        const width = rows ? rows[0].length : target.c2 - target.c1 + 1;
        let row = Math.trunc(oneNumber(rowTree, place, 0));
        let col = Math.trunc(oneNumber(colTree, place, 0));
        // One number counts along a single row.
        if (!colTree && height === 1 && width > 1) [row, col] = [1, row];
        if (row < 0 || col < 0) return FormulaError.VALUE;
        if (row > height || col > width) return FormulaError.REF;
        if (!rows) {
          return new Ref(target.sheet, row ? target.r1 + row - 1 : target.r1, col ? target.c1 + col - 1 : target.c1,
            row ? target.r1 + row - 1 : target.r2, col ? target.c1 + col - 1 : target.c2);
        }
        const lines = row ? [rows[row - 1]] : rows;
        const result = col ? lines.map((line) => [line[col - 1]]) : lines;
        return result.length === 1 && result[0].length === 1 ? result[0][0] : result;
      },
      OFFSET([base, rowTree, colTree, heightTree, widthTree], place) {
        const ref = evaluate(base, place);
        if (!(ref instanceof Ref)) throw unsupported();
        const height = Math.trunc(oneNumber(heightTree, place, ref.r2 - ref.r1 + 1));
        const width = Math.trunc(oneNumber(widthTree, place, ref.c2 - ref.c1 + 1));
        if (!height || !width) return FormulaError.REF;
        const top = ref.r1 + Math.trunc(oneNumber(rowTree, place, 0));
        const left = ref.c1 + Math.trunc(oneNumber(colTree, place, 0));
        const [r1, r2] = height > 0 ? [top, top + height - 1] : [top + height + 1, top];
        const [c1, c2] = width > 0 ? [left, left + width - 1] : [left + width + 1, left];
        if (r1 < 1 || c1 < 1 || r2 > LAST_ROW || c2 > LAST_COL) return FormulaError.REF;
        return new Ref(ref.sheet, r1, c1, r2, c2);
      },
      INDIRECT([address, style], place) {
        if (style && (style.type === "missing" || !Functions.toLogical(one(style, place)))) throw unsupported();
        const text = Functions.toText(one(address, place)).trim();
        let tree;
        try {
          tree = FormulaParser.parse(text);
        } catch {
          return FormulaError.REF;
        }
        // The text names the cells themselves, so nothing in it moves.
        const still = { ...place, shift: null };
        if (tree.type === "name" || tree.type === "table") {
          const value = evaluate(tree, still);
          return value instanceof Ref ? value : FormulaError.REF;
        }
        return tree.type === "ref" ? evaluate(tree, still) : FormulaError.REF;
      },
      SUBTOTAL([codeTree, ...trees], place) {
        const code = Math.trunc(oneNumber(codeTree, place, 0));
        const kind = code > 100 ? code - 100 : code;
        if (kind < 1 || kind > 11) return FormulaError.VALUE;
        return totalOf(kind, trees, place, { hidden: code > 100, filtered: true, nested: true, errors: false }, []);
      },
      AGGREGATE([codeTree, optionTree, ...trees], place) {
        const code = Math.trunc(oneNumber(codeTree, place, 0));
        const option = Math.trunc(oneNumber(optionTree, place, 0));
        if (code < 1 || code > 19 || option < 0 || option > 7) return FormulaError.VALUE;
        if (code > TOTALS.length) throw unsupported();
        const extra = code >= 14 ? [{ value: one(trees.pop(), place) }] : [];
        return totalOf(code, trees, place, {
          hidden: option % 2 === 1,
          filtered: false,
          nested: option <= 3,
          errors: [2, 3, 6, 7].includes(option),
        }, extra);
      },
    };

    function result(name, row, col) {
      if (!sheets.has(name)) return null;
      const cell = cellAt(name, row + 1, col + 1);
      if (!formulaOf(cell)) return null;
      const entry = resolve(name, row + 1, col + 1);
      return entry.fallback ? null : { value: entry.value, cell };
    }

    function text(name, row, col) {
      const entry = result(name, row, col);
      return entry && present(entry.value, entry.cell);
    }

    function number(name, row, col) {
      const entry = result(name, row, col);
      if (!entry) return null;
      const value = entry.value ?? 0;
      return typeof value === "number" ? value : null;
    }

    const rules = new Map();

    /**
     * The value of a formula that is not in a cell, such as the rule of a conditional
     * format: written for the cell `origin` and read at another one, all counted from 0.
     * Gives undefined when the formula is not supported.
     */
    function rule(source, name, origin, row, col) {
      try {
        if (!rules.has(source)) {
          rules.set(source, null);
          rules.set(source, FormulaParser.parse(String(source).trim().replace(/^=/, "")));
        }
        const tree = rules.get(source);
        if (!tree) return undefined;
        const place = {
          sheet: name, row: row + 1, col: col + 1, mode: ARRAY, shift: { down: row - origin.r, right: col - origin.c },
        };
        return first(settle(evaluate(tree, place), place));
      } catch (error) {
        return isError(error) ? error : undefined;
      }
    }

    return {
      text,
      number,
      rule,
      valueAt: (name, row, col) => rawValue(cellAt(name, row + 1, col + 1)),
      order,
      isError,
      fallbackCount: () => fallbacks,
    };
  }

  return { create };
});
