// Recalculates stored formulas for the current session.
// The workbook object and its saved cell values are left unchanged.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  if (typeof window === "undefined") root.window = root;
  const Parser = typeof module === "object" && module.exports
    ? require("./vendor/formula-parser.min.js")
    : root.FormulaParser;
  const api = factory(Parser);
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.FormulaCalc = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (FormulaParser) {
  "use strict";

  const MAX_EVALUATIONS = 200000;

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
      return String(Math.round(value * 1e10) / 1e10);
    }
    if (value == null) return "";
    return String(value);
  }

  function rawValue(cell) {
    if (!cell || cell.v == null || cell.v === "") return null;
    if (cell.t === "b") return Boolean(cell.v);
    if (cell.t === "n" || cell.t === "d" || typeof cell.v === "number") {
      const number = Number(cell.v);
      return Number.isFinite(number) ? number : null;
    }
    if (cell.t === "e") return errorText(cell.w || cell.v) || "#VALUE!";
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
    let evaluations = 0;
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
      if (!resolved || !formula) return remember(key, rawValue(cell), false);
      if (visiting.has(key) || evaluations >= MAX_EVALUATIONS) throw new Error("cycle");
      visiting.add(key);
      evaluations += 1;
      const previous = currentSheet;
      currentSheet = resolved;
      try {
        const value = parser.parse(formula, { sheet: resolved, row, col });
        visiting.delete(key);
        currentSheet = previous;
        return remember(key, value, false);
      } catch {
        visiting.delete(key);
        currentSheet = previous;
        return remember(key, rawValue(cell), true);
      }
    }

    function rangeRows(ref) {
      const name = sheetName(ref.sheet);
      const span = usedSpan(name);
      let rowStart = ref.from?.row || 1;
      let rowEnd = ref.to?.row || span.rows;
      let colStart = ref.from?.col || 1;
      let colEnd = ref.to?.col || span.cols;
      if (rowEnd - rowStart + 1 > span.rows) {
        rowStart = 1;
        rowEnd = span.rows;
      }
      if (colEnd - colStart + 1 > span.cols) {
        colStart = 1;
        colEnd = span.cols;
      }
      rowStart = Math.max(1, rowStart);
      colStart = Math.max(1, colStart);
      rowEnd = Math.min(rowEnd, maxRows);
      colEnd = Math.min(colEnd, maxCols);
      const rows = [];
      for (let row = rowStart; row <= rowEnd; row += 1) {
        const line = [];
        for (let col = colStart; col <= colEnd; col += 1) line.push(evaluate(name, row, col).value);
        rows.push(line);
      }
      return rows.length ? rows : [[null]];
    }

    function cellResult(position) {
      const entry = evaluate(position.sheet, position.row, position.col);
      if (entry.fallback) throw new Error("saved");
      return entry.value;
    }

    const parser = new FormulaParser({
      onCell: (position) => cellResult(position),
      onRange: (ref) => rangeRows(ref),
    });

    function text(name, row, col) {
      const cell = cellAt(sheetName(name), row + 1, col + 1);
      if (!formulaOf(cell)) return null;
      const result = evaluate(name, row + 1, col + 1);
      if (result.fallback) return null;
      return present(result.value, cell);
    }

    function number(name, row, col) {
      const cell = cellAt(sheetName(name), row + 1, col + 1);
      if (!formulaOf(cell)) return null;
      const result = evaluate(name, row + 1, col + 1);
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
