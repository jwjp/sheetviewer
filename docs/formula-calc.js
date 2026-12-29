// Recalculates stored formulas for the current session.
// The workbook object and its saved cell values are left unchanged.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  if (typeof window === "undefined") root.window = root;
  const Parser = typeof module === "object" && module.exports
    ? require("./vendor/formula-parser.min.js")
    : root.FormulaParser;
  const Functions = typeof module === "object" && module.exports
    ? require("./formula-functions.js")
    : root.FormulaFunctions;
  const api = factory(Parser, Functions);
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.FormulaCalc = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (FormulaParser, FormulaFunctions) {
  "use strict";

  // The parser recurses once per dependency. Longer chains are unwound and
  // continued from the deepest cell so that they do not exhaust the stack.
  const MAX_DEPTH = 48;
  // A range up to this size keeps its exact shape. A larger one, such as a
  // whole column, stops at the last used row and column of the workbook.
  const MAX_EXACT_RANGE = 20000;
  const MAX_CACHED_RANGE_CELLS = 2000000;

  function formulaOf(cell) {
    if (typeof cell?.f !== "string") return "";
    let text = cell.f.trim();
    if (text.startsWith("{") && text.endsWith("}")) text = text.slice(1, -1).trim();
    if (text.startsWith("=")) text = text.slice(1);
    return text;
  }

  function errorText(value) {
    if (!value || typeof value !== "object") return "";
    if (typeof value.error === "string" && value.error.startsWith("#")) return value.error;
    if (typeof value.toString === "function") {
      const text = value.toString();
      if (text.startsWith("#")) return text;
    }
    return "";
  }

  function present(value, cell) {
    const error = errorText(value);
    if (error) return error;
    if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
    if (typeof value === "number") {
      if (!Number.isFinite(value)) return "#NUM!";
      if (cell?.z && FormulaParser.SSF) {
        try {
          const formatted = FormulaParser.SSF.format(cell.z, value);
          if (formatted != null && formatted !== "") return String(formatted);
        } catch {
          // Keep a general number when the saved format cannot be applied.
        }
      }
      if (value !== 0 && (Math.abs(value) < 1e-9 || Math.abs(value) >= 1e15))
        return String(Number(value.toPrecision(6))).replace("e", "E");
      return String(Math.round(value * 1e10) / 1e10);
    }
    if (value == null) return "";
    return String(value);
  }

  function rawValue(cell) {
    if (!cell || cell.v == null || cell.v === "") return null;
    // An error cell stores a numeric code, which must not be read as a number.
    if (cell.t === "e") {
      const name = String(cell.w || "#VALUE!");
      return new FormulaParser.FormulaError(name.startsWith("#") ? name : "#VALUE!");
    }
    if (cell.t === "b") return Boolean(cell.v);
    if (cell.t === "n" || cell.t === "d" || typeof cell.v === "number") {
      const number = Number(cell.v);
      return Number.isFinite(number) ? number : null;
    }
    return String(cell.v);
  }

  function create(workbook, options = {}) {
    const maxRows = options.maxRows || 100000;
    const maxCols = options.maxCols || 1024;
    const columnName = options.columnName;
    const decodeRange = options.decodeRange;
    const sheets = new Map();
    for (const name of workbook?.SheetNames || []) sheets.set(name, workbook.Sheets[name]);
    const cache = new Map();
    const visiting = new Set();
    const rangeCache = new Map();
    let cachedRangeCells = 0;
    let depth = 0;
    let deferred = null;
    let used = null;
    let fallbacks = 0;
    let currentSheet = workbook?.SheetNames?.[0] || "";

    function sheetName(name) {
      if (!name) return currentSheet;
      if (sheets.has(name)) return name;
      const folded = String(name).replace(/^'|'$/g, "").toLocaleLowerCase();
      for (const candidate of sheets.keys()) {
        if (candidate.toLocaleLowerCase() === folded) return candidate;
      }
      return "";
    }

    function cellAt(name, row, col) {
      const sheet = sheets.get(name);
      if (!sheet || row < 1 || col < 1) return null;
      return sheet[`${columnName(col - 1)}${row}`] || null;
    }

    function usedSpan(name) {
      const sheet = sheets.get(name);
      const span = { rows: 1, cols: 1 };
      if (!sheet?.["!ref"] || !decodeRange) return span;
      try {
        const range = decodeRange(sheet["!ref"]);
        span.rows = Math.min(maxRows, Math.max(1, range.e.r + 1));
        span.cols = Math.min(maxCols, Math.max(1, range.e.c + 1));
      } catch {
        // An unreadable range still allows single-cell formulas.
      }
      return span;
    }

    function workbookSpan() {
      if (used) return used;
      used = { rows: 1, cols: 1 };
      for (const name of sheets.keys()) {
        const span = usedSpan(name);
        used.rows = Math.max(used.rows, span.rows);
        used.cols = Math.max(used.cols, span.cols);
      }
      return used;
    }

    function remember(key, value, fallback) {
      if (fallback) fallbacks += 1;
      const entry = { value, fallback: Boolean(fallback) };
      cache.set(key, entry);
      return entry;
    }

    function evaluate(name, row, col) {
      const resolved = sheetName(name);
      const key = `${resolved}\0${row}\0${col}`;
      const cached = cache.get(key);
      if (cached) return cached;
      const cell = cellAt(resolved, row, col);
      const formula = formulaOf(cell);
      if (!resolved || !formula) return { value: rawValue(cell), fallback: false };
      if (visiting.has(key)) throw new Error("cycle");
      if (depth >= MAX_DEPTH) {
        deferred = { key, name: resolved, row, col };
        throw new Error("deferred");
      }
      visiting.add(key);
      depth += 1;
      const previous = currentSheet;
      currentSheet = resolved;
      try {
        const value = parserAt(depth).parse(formula, { sheet: resolved, row, col });
        // Functions such as IFERROR can swallow the signal to continue later.
        if (deferred) throw new Error("deferred");
        return remember(key, value, false);
      } catch (error) {
        if (deferred) throw error;
        return remember(key, rawValue(cell), true);
      } finally {
        visiting.delete(key);
        depth -= 1;
        currentSheet = previous;
      }
    }

    // Starts an evaluation. A chain that is too deep is finished from its far end.
    function resolve(name, row, col) {
      const pending = [{ key: `${name}\0${row}\0${col}`, name, row, col }];
      const waiting = new Set([pending[0].key]);
      let result = null;
      while (pending.length) {
        const target = pending.at(-1);
        deferred = null;
        try {
          result = evaluate(target.name, target.row, target.col);
        } catch {
          const next = deferred;
          deferred = null;
          if (next && !waiting.has(next.key)) {
            pending.push(next);
            waiting.add(next.key);
            continue;
          }
          // The chain came back to a cell that is still waiting for it.
          result = remember(target.key, rawValue(cellAt(target.name, target.row, target.col)), true);
        }
        pending.pop();
        waiting.delete(target.key);
      }
      return result;
    }

    function rangeRows(ref) {
      const name = sheetName(ref.sheet);
      const span = workbookSpan();
      const rowStart = Math.max(1, ref.from?.row || 1);
      const colStart = Math.max(1, ref.from?.col || 1);
      let rowEnd = Math.max(rowStart, ref.to?.row || span.rows);
      let colEnd = Math.max(colStart, ref.to?.col || span.cols);
      // The start never moves: SUM(A2:A100) must not pick up A1.
      if ((rowEnd - rowStart + 1) * (colEnd - colStart + 1) > MAX_EXACT_RANGE) {
        rowEnd = Math.max(rowStart, Math.min(rowEnd, span.rows));
        colEnd = Math.max(colStart, Math.min(colEnd, span.cols));
      }
      const key = `${name}\0${rowStart}\0${colStart}\0${rowEnd}\0${colEnd}`;
      const cached = rangeCache.get(key);
      if (cached) return cached.map((line) => line.slice());
      const rows = [];
      for (let row = rowStart; row <= rowEnd; row += 1) {
        const line = [];
        for (let col = colStart; col <= colEnd; col += 1) line.push(evaluate(name, row, col).value);
        rows.push(line);
      }
      const size = rows.length * rows[0].length;
      if (cachedRangeCells + size <= MAX_CACHED_RANGE_CELLS) {
        cachedRangeCells += size;
        rangeCache.set(key, rows.map((line) => line.slice()));
      }
      return rows;
    }

    function cellResult(position) {
      const entry = evaluate(position.sheet, position.row, position.col);
      if (entry.fallback) throw new Error("saved");
      return entry.value;
    }

    // A parser cannot start another formula while it is reading one, so every
    // level of nested references has its own.
    const parsers = [];
    const functions = FormulaFunctions.create(FormulaParser.FormulaError);
    function parserAt(level) {
      parsers[level] ||= new FormulaParser({
        onCell: (position) => cellResult(position),
        onRange: (ref) => rangeRows(ref),
        functions,
      });
      return parsers[level];
    }

    function text(name, row, col) {
      const cell = cellAt(sheetName(name), row + 1, col + 1);
      if (!formulaOf(cell)) return null;
      const result = resolve(sheetName(name), row + 1, col + 1);
      if (result.fallback) return null;
      return present(result.value, cell);
    }

    function number(name, row, col) {
      const cell = cellAt(sheetName(name), row + 1, col + 1);
      if (!formulaOf(cell)) return null;
      const result = resolve(sheetName(name), row + 1, col + 1);
      if (result.fallback || typeof result.value !== "number" || !Number.isFinite(result.value)) return null;
      return result.value;
    }

    return {
      text,
      number,
      fallbackCount: () => fallbacks,
    };
  }

  return { create };
});
