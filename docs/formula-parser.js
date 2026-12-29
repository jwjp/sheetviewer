// Turns formula text into a tree that formula-calc.js evaluates.
// Text that is not understood throws, and the viewer then keeps the saved value.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.FormulaParser = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const LAST_ROW = 1048576;
  const LAST_COL = 16384;

  const NUMBER = /(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/y;
  const STRING = /"((?:[^"]|"")*)"/y;
  const ERROR = /#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!)/iy;
  const SHEET = /(?:'((?:[^']|'')+)'|([\p{L}\p{N}_][\p{L}\p{N}_.]*(?::[\p{L}\p{N}_][\p{L}\p{N}_.]*)?))!/uy;
  const CELL = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\p{L}\p{N}_.(\[])/uy;
  const COLUMNS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_.(\[])/uy;
  const ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\p{L}\p{N}_.])/uy;
  const NAME = /[\p{L}_\\][\p{L}\p{N}_.\\?]*/uy;
  const COMPARISON = /<=|>=|<>|<|>|=/y;

  function columnIndex(letters) {
    let index = 0;
    for (const letter of letters.toUpperCase()) index = index * 26 + letter.charCodeAt(0) - 64;
    return index;
  }

  function parse(source) {
    const text = String(source);
    let at = 0;

    const fail = () => {
      throw new Error(`The formula is not supported at ${at}.`);
    };

    function match(pattern) {
      pattern.lastIndex = at;
      const found = pattern.exec(text);
      if (found) at = pattern.lastIndex;
      return found;
    }

    function skip() {
      while (at < text.length && /\s/.test(text[at])) at += 1;
    }

    function take(sign) {
      const start = at;
      skip();
      if (!text.startsWith(sign, at)) {
        // A space can still turn out to be an operator.
        at = start;
        return false;
      }
      at += sign.length;
      return true;
    }

    function expect(sign) {
      if (!take(sign)) fail();
    }

    function comparison() {
      let left = joined();
      for (;;) {
        skip();
        const operator = match(COMPARISON);
        if (!operator) return left;
        left = { type: "binary", operator: operator[0], left, right: joined() };
      }
    }

    function binary(signs, next) {
      let left = next();
      for (;;) {
        skip();
        const operator = text[at];
        if (!operator || !signs.includes(operator)) return left;
        at += 1;
        left = { type: "binary", operator, left, right: next() };
      }
    }

    const joined = () => binary("&", sum);
    const sum = () => binary("+-", product);
    const product = () => binary("*/", power);
    const power = () => binary("^", percent);

    function percent() {
      let node = signed();
      while (take("%")) node = { type: "percent", value: node };
      return node;
    }

    // A sign binds tighter than a power: -2^2 is 4.
    function signed() {
      if (take("-")) return { type: "negate", value: signed() };
      if (take("+")) return { type: "plus", value: signed() };
      if (take("@")) return { type: "call", name: "SINGLE", args: [signed()] };
      return intersection();
    }

    function intersection() {
      let left = range();
      for (;;) {
        const start = at;
        skip();
        // A space between two references means the cells they share.
        if (at === start || !/[\p{L}\p{N}_$'\\(]/u.test(text[at] || "")) return left;
        left = { type: "intersect", left, right: range() };
      }
    }

    // Each side of the range keeps the sign that tells whether it moves with the formula.
    function join(left, right) {
      const joined = { type: "ref", sheet: left.sheet, fixed: left.fixed && right.fixed, moves: {} };
      for (const side of ["r1", "c1", "r2", "c2"]) {
        const from = (side.endsWith("1") ? right[side] < left[side] : right[side] > left[side]) ? right : left;
        joined[side] = from[side];
        joined.moves[side] = from.moves[side];
      }
      return joined;
    }

    function range() {
      let left = primary();
      while (take(":")) {
        const right = primary();
        // The second cell of Sheet1!A1:B2 is on the same sheet.
        if (left.type === "ref" && right.type === "ref" && !right.sheet) {
          left = join(left, right);
        } else left = { type: "range", left, right };
      }
      return left;
    }

    function group() {
      const items = [comparison()];
      while (take(",")) items.push(comparison());
      expect(")");
      return items.length === 1 ? items[0] : { type: "union", items };
    }

    function constant() {
      skip();
      const sign = take("-") ? -1 : (take("+"), 1);
      skip();
      const number = match(NUMBER);
      if (number) return Number(number[0]) * sign;
      if (sign < 0) fail();
      const string = match(STRING);
      if (string) return string[1].replaceAll('""', '"');
      const error = match(ERROR);
      if (error) return { error: error[0].toUpperCase() };
      const logical = match(/true|false/iy);
      if (logical) return logical[0].toLowerCase() === "true";
      return fail();
    }

    function arrayConstant() {
      const rows = [[]];
      do {
        rows.at(-1).push(constant());
        skip();
        if (take(";")) rows.push([]);
        else if (!take(",")) break;
      } while (at < text.length);
      expect("}");
      if (rows.some((row) => row.length !== rows[0].length)) fail();
      return { type: "array", rows };
    }

    function reference(sheet) {
      const columns = match(COLUMNS);
      if (columns) {
        const [a, b] = [columnIndex(columns[2]), columnIndex(columns[4])];
        if (Math.max(a, b) > LAST_COL) fail();
        const [first, last] = a <= b ? [columns[1], columns[3]] : [columns[3], columns[1]];
        return {
          type: "ref", sheet, r1: 1, r2: LAST_ROW, c1: Math.min(a, b), c2: Math.max(a, b), fixed: Boolean(first && last),
          moves: { r1: false, r2: false, c1: !first, c2: !last },
        };
      }
      const rows = match(ROWS);
      if (rows) {
        const [a, b] = [Number(rows[2]), Number(rows[4])];
        if (Math.min(a, b) < 1 || Math.max(a, b) > LAST_ROW) fail();
        const [first, last] = a <= b ? [rows[1], rows[3]] : [rows[3], rows[1]];
        return {
          type: "ref", sheet, r1: Math.min(a, b), r2: Math.max(a, b), c1: 1, c2: LAST_COL, fixed: Boolean(first && last),
          moves: { r1: !first, r2: !last, c1: false, c2: false },
        };
      }
      const start = at;
      const cell = match(CELL);
      if (!cell) return null;
      const [col, row] = [columnIndex(cell[2]), Number(cell[4])];
      if (col > LAST_COL || row < 1 || row > LAST_ROW) {
        at = start;
        return null;
      }
      return {
        type: "ref", sheet, r1: row, r2: row, c1: col, c2: col, fixed: Boolean(cell[1] && cell[3]),
        moves: { r1: !cell[3], r2: !cell[3], c1: !cell[1], c2: !cell[1] },
      };
    }

    // The part of a table reference between its outer brackets.
    function brackets() {
      const start = at;
      let level = 0;
      for (; at < text.length; at += 1) {
        const sign = text[at];
        if (sign === "'") at += 1;
        else if (sign === "[") level += 1;
        else if (sign === "]" && --level === 0) {
          at += 1;
          return text.slice(start + 1, at - 1);
        }
      }
      return fail();
    }

    function tableReference(name) {
      const inner = brackets().trim();
      const plain = (part) => part.trim().replace(/'(.)/g, "$1");
      const items = [];
      const columns = [];
      let rest = inner;
      if (rest.startsWith("@")) {
        items.push("#this row");
        rest = rest.slice(1).trim();
      }
      if (!rest.includes("[")) {
        if (rest.startsWith("#")) items.push(rest.toLowerCase());
        else if (rest) columns.push(plain(rest));
        return { type: "table", name, items, columns };
      }
      for (const [, part] of rest.matchAll(/\[((?:'.|[^\]'])*)\]/g)) {
        if (part.startsWith("#")) items.push(part.toLowerCase());
        else columns.push(plain(part));
      }
      // Two columns are always the ends of a span.
      if (columns.length > 2 || (columns.length === 2 && !/\]\s*:\s*\[/.test(rest))) fail();
      return { type: "table", name, items, columns };
    }

    function call(name) {
      const args = [];
      if (!take(")")) {
        for (;;) {
          skip();
          args.push(text[at] === "," || text[at] === ")" ? { type: "missing" } : comparison());
          if (take(")")) break;
          expect(",");
        }
      }
      return { type: "call", name: name.toUpperCase().replace(/^(?:_XLFN\.|_XLWS\.|_XLUDF\.)+/, ""), args };
    }

    function primary() {
      skip();
      const sign = text[at];
      if (sign === "(") {
        at += 1;
        return group();
      }
      if (sign === "{") {
        at += 1;
        return arrayConstant();
      }
      if (sign === '"') {
        const string = match(STRING);
        return string ? { type: "value", value: string[1].replaceAll('""', '"') } : fail();
      }
      const error = match(ERROR);
      if (error) return { type: "error", name: error[0].toUpperCase() };
      const prefix = match(SHEET);
      if (prefix) {
        const sheet = prefix[1] ? prefix[1].replaceAll("''", "'") : prefix[2];
        const broken = match(ERROR);
        if (broken) return { type: "error", name: broken[0].toUpperCase() };
        const target = reference(sheet);
        if (target) return target;
        const name = match(NAME);
        return name ? { type: "name", name: name[0], sheet } : fail();
      }
      const target = reference("");
      if (target) return target;
      const number = match(NUMBER);
      if (number) return { type: "value", value: Number(number[0]) };
      const name = match(NAME);
      if (!name) return fail();
      if (text[at] === "(") {
        at += 1;
        return call(name[0]);
      }
      if (text[at] === "[") return tableReference(name[0]);
      if (/^(?:true|false)$/i.test(name[0])) return { type: "value", value: name[0].toLowerCase() === "true" };
      return { type: "name", name: name[0], sheet: "" };
    }

    const tree = comparison();
    skip();
    if (at < text.length) fail();
    return tree;
  }

  return { parse, columnIndex, LAST_ROW, LAST_COL };
});
