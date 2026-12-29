// Worksheet functions for formula-calc.js.
// Every function takes arguments of the form { value, ref, omitted }, where value
// is a single value or an array of rows. It returns a value or throws a
// FormulaError. A case that is not covered throws an ordinary error, and the
// viewer then keeps the saved value.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.FormulaFunctions = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  class FormulaError {
    constructor(name) {
      this.name = name;
    }

    toString() {
      return this.name;
    }
  }
  FormulaError.NULL = new FormulaError("#NULL!");
  FormulaError.DIV0 = new FormulaError("#DIV/0!");
  FormulaError.VALUE = new FormulaError("#VALUE!");
  FormulaError.REF = new FormulaError("#REF!");
  FormulaError.NAME = new FormulaError("#NAME?");
  FormulaError.NUM = new FormulaError("#NUM!");
  FormulaError.NA = new FormulaError("#N/A");

  const unsupported = () => new Error("unsupported");
  const isError = (value) => value instanceof FormulaError;
  const NUMERIC = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/;
  const DAY = 86400000;
  const LAST_DATE = 2958465;

  // Excel counts a 29 February 1900 that never was, so earlier days are off by one.
  const weekdayOf = (day) => (day + 6) % 7;

  function dateOf(serial) {
    if (!(serial >= 0 && serial < LAST_DATE + 1)) throw FormulaError.NUM;
    const day = Math.floor(serial);
    if (day === 0) return { year: 1900, month: 1, day: 0, weekday: 6 };
    if (day === 60) return { year: 1900, month: 2, day: 29, weekday: 3 };
    const date = new Date(Date.UTC(1899, 11, day < 60 ? 31 : 30) + day * DAY);
    return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate(), weekday: weekdayOf(day) };
  }

  function serialOf(year, month, day) {
    const first = new Date(0);
    first.setUTCFullYear(year, month - 1, 1);
    const serial = Math.round((first.getTime() - Date.UTC(1899, 11, 30)) / DAY);
    const result = (serial < 61 ? serial - 1 : serial) + day - 1;
    if (!(result >= 0 && result <= LAST_DATE)) throw FormulaError.NUM;
    return result;
  }

  const monthLength = (year, month) => new Date(Date.UTC(year, month, 0)).getUTCDate();

  function serialOfText(text) {
    const [, year, month, day, hour, minute, second] =
      /^(?:(\d{4})[-/](\d{1,2})[-/](\d{1,2}))?\s*(?:(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(text) || [];
    if (year === undefined && hour === undefined) return null;
    let serial = 0;
    if (year !== undefined) {
      if (month < 1 || month > 12 || day < 1 || day > monthLength(Number(year), Number(month))) return null;
      serial = serialOf(Number(year), Number(month), Number(day));
    }
    if (hour !== undefined) {
      if (hour > 23 || minute > 59 || second > 59) return null;
      serial += (Number(hour) * 3600 + Number(minute) * 60 + Number(second || 0)) / 86400;
    }
    return serial;
  }

  // Amounts, dates, and times that depend on the regional settings.
  const UNCLEAR = new RegExp([
    "^[-+(]*[$₩€£¥]", "^[-+]?\\d[\\d,.]*\\s*[$₩€£¥%]$", "^\\([\\d,.]+\\)$", "^[-+]?\\d[\\d,.]*$",
    "^\\d{1,4}\\s*[-/.]\\s*\\d{1,2}(?:\\s*[-/.]\\s*\\d{1,4})?(?:\\s|$)", "\\d:\\d", "\\d\\s*[년월일시분]", "^\\d+\\s*[ap]m?$",
    "\\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\\b.*\\d|\\d.*\\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)",
  ].join("|"), "i");

  // Reads text the way a formula does when it needs a number.
  function numberOfText(source) {
    const text = source.trim();
    if (NUMERIC.test(text)) return Number(text);
    const [, minus, digits, percent] = /^([-+])?((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)\s*(%)?$/.exec(text) || [];
    if (digits !== undefined) return ((minus === "-" ? -1 : 1) * Number(digits.replaceAll(",", ""))) / (percent ? 100 : 1);
    const serial = serialOfText(text);
    if (serial != null) return serial;
    if (UNCLEAR.test(text)) throw unsupported();
    throw FormulaError.VALUE;
  }

  function toNumber(value) {
    if (isError(value)) throw value;
    if (typeof value === "number") return value;
    if (typeof value === "boolean") return value ? 1 : 0;
    if (value == null) return 0;
    return numberOfText(String(value));
  }

  function toText(value) {
    if (isError(value)) throw value;
    if (value == null) return "";
    if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
    if (typeof value !== "number") return String(value);
    const text = String(Number(value.toPrecision(15)));
    if (!text.includes("e") && text.replace(/\D/g, "").length < 21) return text;
    return text.toUpperCase().replace(/E([-+])(\d)$/, "E$10$2");
  }

  function toLogical(value) {
    if (isError(value)) throw value;
    if (typeof value === "string") {
      if (/^true$/i.test(value)) return true;
      if (/^false$/i.test(value)) return false;
      throw FormulaError.VALUE;
    }
    return Boolean(value);
  }

  // Rounds the decimal digits a reader sees, so that 1.005 becomes 1.01.
  function shift(value, places) {
    const [digits, exponent = "0"] = String(value).split("e");
    return Number(`${digits}e${Number(exponent) + places}`);
  }

  function rounded(value, places, method) {
    const digits = Math.trunc(places);
    // Such a number has no digits after the point that Excel keeps.
    if (Math.abs(value) >= 1e15 && digits >= 0) return value;
    const scaled = Number(shift(Math.abs(value), digits).toPrecision(15));
    const result = shift(method(scaled), -digits);
    return value < 0 ? -result || 0 : result;
  }

  const given = (arg) => Boolean(arg) && !arg.omitted;

  function single(arg) {
    let value = arg?.value;
    if (Array.isArray(value)) {
      if (value.length !== 1 || value[0].length !== 1) throw unsupported();
      value = value[0][0];
    }
    if (isError(value)) throw value;
    return value;
  }

  const numberArg = (arg, fallback) => (given(arg) ? toNumber(single(arg)) : fallback);
  // An argument that is left empty between commas means 0, a missing one the default.
  const numberOrZero = (arg, fallback) => (arg?.omitted ? 0 : numberArg(arg, fallback));
  const textArg = (arg) => toText(single(arg));

  function grid(arg) {
    if (!given(arg)) throw FormulaError.VALUE;
    return Array.isArray(arg.value) ? arg.value : [[arg.value]];
  }

  // Lookups down one long column read the same range many times.
  const columnCache = new WeakMap();
  function column(rows, index = 0) {
    let columns = columnCache.get(rows);
    if (!columns) columnCache.set(rows, columns = new Map());
    if (!columns.has(index)) columns.set(index, rows.map((row) => row[index]));
    return columns.get(index);
  }

  function vector(arg) {
    const rows = grid(arg);
    if (rows.length === 1) return rows[0];
    if (rows[0].length === 1) return column(rows);
    throw FormulaError.NA;
  }

  // Referenced text and logical values are ignored. Typed ones are converted.
  function numbers(args) {
    const list = [];
    for (const arg of args) {
      if (!arg) continue;
      if (arg.omitted) list.push(0);
      else if (arg.ref || Array.isArray(arg.value)) {
        for (const row of grid(arg)) {
          for (const value of row) {
            if (isError(value)) throw value;
            if (typeof value === "number") list.push(value);
          }
        }
      } else list.push(toNumber(arg.value));
    }
    return list;
  }

  const sorted = (list) => list.slice().sort((a, b) => a - b);
  const total = (list) => list.reduce((sum, value) => sum + value, 0);

  function pickMax(list) {
    let best = -Infinity;
    for (const value of list) if (value > best) best = value;
    return list.length ? best : 0;
  }

  function pickMin(list) {
    let best = Infinity;
    for (const value of list) if (value < best) best = value;
    return list.length ? best : 0;
  }

  function variance(args, sample) {
    const list = numbers(args);
    const divisor = list.length - (sample ? 1 : 0);
    if (divisor < 1) throw FormulaError.DIV0;
    const mean = total(list) / list.length;
    return total(list.map((value) => (value - mean) ** 2)) / divisor;
  }

  function percentile(list, share) {
    if (!list.length || share < 0 || share > 1) throw FormulaError.NUM;
    const ordered = sorted(list);
    const position = (ordered.length - 1) * share;
    const low = Math.floor(position);
    const high = Math.min(low + 1, ordered.length - 1);
    return ordered[low] + (ordered[high] - ordered[low]) * (position - low);
  }

  function wildcard(pattern) {
    let source = "";
    for (let i = 0; i < pattern.length; i += 1) {
      const ch = pattern[i];
      if (ch === "~" && "*?~".includes(pattern[i + 1] || " ")) {
        i += 1;
        source += `\\${pattern[i]}`;
      } else if (ch === "*") source += "[^]*";
      else if (ch === "?") source += "[^]";
      else source += ch.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&");
    }
    return new RegExp(`^${source}$`, "i");
  }

  const fold = (value) => String(value).toLocaleLowerCase();

  // Builds a test from a criterion such as 5, ">=10", "<>done", or "a*".
  // A plain equality also carries the key that finds its cells in an index.
  function criterion(value) {
    if (isError(value)) return { test: (cell) => isError(cell) && cell.name === value.name };
    if (value == null) return equalsNumber(0);
    if (typeof value === "number") return equalsNumber(value);
    if (typeof value === "boolean") return { test: (cell) => cell === value };
    const [, operator, operand] = /^(<=|>=|<>|<|>|=)?([^]*)$/.exec(value);
    if (operand === "") {
      if (operator === "=") return { test: (cell) => cell == null };
      if (operator === "<>") return { test: (cell) => cell != null };
      if (!operator) return { test: (cell) => cell == null || cell === "" };
      return { test: () => false };
    }
    let number = null;
    if (/\d/.test(operand)) {
      try {
        number = numberOfText(operand);
      } catch (error) {
        if (!isError(error)) throw error;
      }
    }
    const logical = /^\s*(true|false)\s*$/i.exec(operand)?.[1].toLowerCase();
    if (!operator || operator === "=" || operator === "<>") {
      let same;
      if (number != null) same = equalsNumber(number);
      else if (logical) same = { test: (cell) => cell === (logical === "true") };
      else {
        const pattern = wildcard(operand);
        same = {
          test: (cell) => typeof cell === "string" && pattern.test(cell),
          key: /[*?~]/.test(operand) ? null : `s${fold(operand)}`,
        };
      }
      return operator === "<>" ? { test: (cell) => !same.test(cell) } : same;
    }
    if (logical) throw unsupported();
    const wanted = number ?? fold(operand);
    const kind = number != null ? "number" : "string";
    return {
      test: (cell) => {
        if (typeof cell !== kind) return false;
        const found = kind === "string" ? fold(cell) : cell;
        if (operator === "<") return found < wanted;
        if (operator === "<=") return found <= wanted;
        if (operator === ">") return found > wanted;
        return found >= wanted;
      },
    };
  }

  // A cell with the text "5" also meets the criterion 5.
  const equalsNumber = (number) => ({
    test: (cell) => cell === number ||
      (typeof cell === "string" && NUMERIC.test(cell.trim()) && Number(cell) === number),
    key: `n${number}`,
  });

  const indexCache = new WeakMap();
  function positions(rows, key) {
    let index = indexCache.get(rows);
    if (!index) {
      indexCache.set(rows, index = new Map());
      rows.forEach((row, r) => row.forEach((cell, c) => {
        if (cell == null || typeof cell === "boolean" || isError(cell)) return;
        const keys = typeof cell === "number" ? [`n${cell}`] : [`s${fold(cell)}`];
        if (typeof cell === "string" && NUMERIC.test(cell.trim())) keys.push(`n${Number(cell)}`);
        for (const name of keys) {
          if (!index.has(name)) index.set(name, []);
          index.get(name).push([r, c]);
        }
      }));
    }
    return index.get(key) || [];
  }

  // Visits every position where all range and criterion pairs hold.
  function eachMatch(pairs, shape, visit) {
    if (!pairs.length || pairs.length % 2) throw FormulaError.VALUE;
    const checks = [];
    for (let i = 0; i < pairs.length; i += 2) {
      const rows = grid(pairs[i]);
      if (rows.length !== shape.length || rows[0].length !== shape[0].length) throw FormulaError.VALUE;
      const value = pairs[i + 1].value;
      checks.push({ rows, ...criterion(Array.isArray(value) ? single(pairs[i + 1]) : value) });
    }
    const passes = (r, c) => checks.every((check) => check.test(check.rows[r][c]));
    const quick = checks.find((check) => check.key);
    if (quick) {
      for (const [r, c] of positions(quick.rows, quick.key)) if (passes(r, c)) visit(shape[r][c]);
      return;
    }
    for (let r = 0; r < shape.length; r += 1)
      for (let c = 0; c < shape[0].length; c += 1) if (passes(r, c)) visit(shape[r][c]);
  }

  function matchedNumbers(target, pairs) {
    const list = [];
    eachMatch(pairs, grid(target), (value) => {
      if (isError(value)) throw value;
      if (typeof value === "number") list.push(value);
    });
    return list;
  }

  // SUMIF takes as many cells as the tested range has, from the first one on.
  function conditional(range, condition, target) {
    if (!given(target)) return matchedNumbers(range, [range, condition]);
    const [rows, wanted] = [grid(range), grid(target)];
    if (rows.length === wanted.length && rows[0].length === wanted[0].length)
      return matchedNumbers(target, [range, condition]);
    if (!target.resize) throw unsupported();
    return matchedNumbers({ value: target.resize(rows.length, rows[0].length) }, [range, condition]);
  }

  // Numbers sort before text, and text before logical values.
  const rank = (value) => (typeof value === "number" ? 0 : typeof value === "string" ? 1 : 2);

  function compare(a, b) {
    if (rank(a) !== rank(b)) return rank(a) - rank(b);
    const left = typeof a === "string" ? fold(a) : a;
    const right = typeof b === "string" ? fold(b) : b;
    return left < right ? -1 : left > right ? 1 : 0;
  }

  const usable = (cell, value) => cell != null && !isError(cell) && rank(cell) === rank(value);

  const firstCache = new WeakMap();
  function exactIndex(value, list, { wild = false, fromEnd = false } = {}) {
    const pattern = wild && typeof value === "string" && /[*?~]/.test(value) ? wildcard(value) : null;
    if (!pattern && !fromEnd && list.length > 64) {
      let first = firstCache.get(list);
      if (!first) {
        firstCache.set(list, first = new Map());
        list.forEach((cell, index) => {
          if (cell == null || isError(cell)) return;
          const key = typeof cell === "string" ? fold(cell) : cell;
          if (!first.has(key)) first.set(key, index);
        });
      }
      return first.get(typeof value === "string" ? fold(value) : value) ?? -1;
    }
    const hit = (cell) => usable(cell, value) &&
      (pattern ? pattern.test(cell) : compare(cell, value) === 0);
    return fromEnd ? list.findLastIndex(hit) : list.findIndex(hit);
  }

  // The nearest value at or below (-1), or at or above (1), in any order.
  function nearestIndex(value, list, side) {
    let best = -1;
    list.forEach((cell, index) => {
      if (!usable(cell, value)) return;
      const order = compare(cell, value) * side;
      if (order < 0) return;
      if (best < 0 || compare(cell, list[best]) * side < 0) best = index;
    });
    return best;
  }

  // The last value at or below the target in a sorted list. It halves the list
  // as Excel does, so a list that is not sorted gives the same answer.
  function sortedIndex(value, list, direction = 1) {
    // Excel also looks for wildcards here, in an order that is not documented.
    if (typeof value === "string" && /[*?]/.test(value)) throw unsupported();
    let [low, high] = [-1, list.length];
    while (high - low > 1) {
      const middle = (low + high) >> 1;
      let at = middle;
      while (at < high && !usable(list[at], value)) at += 1;
      if (at === high) {
        high = middle;
        continue;
      }
      const order = compare(list[at], value) * direction;
      // Nothing between the middle and this cell can be compared.
      if (order > 0) high = middle;
      else low = at;
      if (order === 0) {
        if (direction < 0) {
          while (at > 0 && usable(list[at - 1], value) && compare(list[at - 1], value) === 0) at -= 1;
          return at;
        }
        while (at + 1 < list.length && usable(list[at + 1], value) && compare(list[at + 1], value) === 0) at += 1;
        return at;
      }
    }
    return low;
  }

  function lookupValue(arg) {
    const value = single(arg);
    return value == null ? 0 : value;
  }

  function found(index) {
    if (index < 0) throw FormulaError.NA;
    return index;
  }

  function modernIndex(lookup, list, matchArg, searchArg) {
    const mode = numberArg(matchArg, 0);
    const search = numberArg(searchArg, 1);
    if (search !== 1 && search !== -1) throw unsupported();
    const fromEnd = search === -1;
    if (mode === 2) return exactIndex(lookup, list, { wild: true, fromEnd });
    const exact = exactIndex(lookup, list, { fromEnd });
    if (mode === 0 || exact >= 0) return exact;
    if (mode !== 1 && mode !== -1) throw FormulaError.VALUE;
    return nearestIndex(lookup, list, mode);
  }

  function ranked(numberValue, args) {
    const list = numbers([args[1]]);
    if (!list.includes(numberValue)) throw FormulaError.NA;
    const ascending = numberArg(args[2], 0) !== 0;
    return 1 + list.filter((value) => (ascending ? value < numberValue : value > numberValue)).length;
  }

  function lookupTable(lookup, table, position, approximate, across) {
    const rows = grid(table);
    // Excel's answers to a misplaced error or text differ from version to version.
    if (typeof position?.value === "string" || isError(position?.value) || typeof approximate?.value === "string") throw unsupported();
    const wanted = Math.trunc(numberOrZero(position));
    if (wanted < 1) throw FormulaError.VALUE;
    if (wanted > (across ? rows.length : rows[0].length)) throw FormulaError.REF;
    const list = across ? rows[0] : column(rows);
    const near = approximate === undefined || (!approximate.omitted && toLogical(single(approximate)));
    const index = found(near
      ? sortedIndex(lookupValue(lookup), list)
      : exactIndex(lookupValue(lookup), list, { wild: true }));
    return across ? rows[wanted - 1][index] : rows[index][wanted - 1];
  }

  // Up and down in steps, with the small errors of binary fractions removed.
  function toStep(value, step, method) {
    if (!step) return 0;
    return Number((method(Number((value / step).toPrecision(15))) * step).toPrecision(15));
  }

  function logicals(args) {
    const list = [];
    for (const arg of args) {
      if (!arg) continue;
      if (arg.omitted) list.push(false);
      else if (arg.ref || Array.isArray(arg.value)) {
        for (const row of grid(arg)) for (const value of row) {
          if (isError(value)) throw value;
          if (typeof value === "number" || typeof value === "boolean") list.push(Boolean(value));
        }
      } else {
        // Files from different versions of Excel disagree about AND("1").
        if (typeof arg.value === "string" && NUMERIC.test(arg.value)) throw unsupported();
        list.push(toLogical(arg.value));
      }
    }
    if (!list.length) throw FormulaError.VALUE;
    return list;
  }

  const dayArg = (arg) => {
    const serial = Math.floor(numberArg(arg, 0));
    dateOf(serial);
    return serial;
  };

  function monthsLater(serial, months, last) {
    const { year, month, day } = dateOf(serial);
    const index = year * 12 + month - 1 + Math.trunc(months);
    const [y, m] = [Math.floor(index / 12), (((index % 12) + 12) % 12) + 1];
    const length = monthLength(y, m);
    return serialOf(y, m, last ? length : Math.min(day, length));
  }

  function holidaySet(arg) {
    return new Set(given(arg) ? grid(arg).flat().filter((value) => value != null).map((value) => Math.floor(toNumber(value))) : []);
  }

  const isWorkday = (serial, holidays) => {
    // Not dateOf(), because a formula can span every day there is.
    const weekday = weekdayOf(serial);
    return weekday !== 0 && weekday !== 6 && !holidays.has(serial);
  };

  function secondsOf(arg) {
    const value = numberArg(arg);
    if (value < 0) throw FormulaError.NUM;
    return Math.round((value - Math.floor(value)) * 86400) % 86400;
  }

  // The value of equal payments, a first amount, and a last one, all at the start.
  const paymentShare = (rate, due) => (rate ? 1 + rate * due : 1);
  const growthOf = (rate, count) => (rate ? ((1 + rate) ** count - 1) / rate : count);

  function payment(rate, count, present, future, due) {
    if (!count) throw FormulaError.NUM;
    return -(present * (1 + rate) ** count + future) / (paymentShare(rate, due) * growthOf(rate, count));
  }

  function futureValue(rate, count, amount, present, due) {
    return -(present * (1 + rate) ** count + amount * paymentShare(rate, due) * growthOf(rate, count));
  }

  // How one payment at the end of a period splits. Payments at the start are left out.
  function interestShare(rateArg, periodArg, countArg, presentArg, futureArg, typeArg) {
    if (numberArg(typeArg, 0)) throw unsupported();
    const [rate, period, count, present] = [rateArg, periodArg, countArg, presentArg].map((arg) => numberArg(arg, 0));
    if (period < 1 || period > count) throw FormulaError.NUM;
    const amount = payment(rate, count, present, numberArg(futureArg, 0), 0);
    return { amount, interest: futureValue(rate, period - 1, amount, present, 0) * rate };
  }

  function solve(measure, guess) {
    let [a, b] = [guess, guess + 0.01];
    let [fa, fb] = [measure(a), measure(b)];
    for (let round = 0; round < 100; round += 1) {
      if (Math.abs(fb) < 1e-9 || Math.abs(b - a) < 1e-13) return b;
      const next = b - (fb * (b - a)) / (fb - fa);
      if (!Number.isFinite(next) || next <= -1) break;
      [a, fa, b] = [b, fb, next];
      fb = measure(b);
    }
    throw unsupported();
  }

  function pairsOf(first, second) {
    const [ys, xs] = [grid(first).flat(), grid(second).flat()];
    if (ys.length !== xs.length) throw FormulaError.NA;
    const pairs = [];
    ys.forEach((y, index) => {
      const x = xs[index];
      if (isError(y)) throw y;
      if (isError(x)) throw x;
      if (typeof x === "number" && typeof y === "number") pairs.push([y, x]);
    });
    if (!pairs.length) throw FormulaError.DIV0;
    const meanY = total(pairs.map((pair) => pair[0])) / pairs.length;
    const meanX = total(pairs.map((pair) => pair[1])) / pairs.length;
    return {
      meanX,
      meanY,
      xy: total(pairs.map(([y, x]) => (x - meanX) * (y - meanY))),
      xx: total(pairs.map(([, x]) => (x - meanX) ** 2)),
      yy: total(pairs.map(([y]) => (y - meanY) ** 2)),
    };
  }

  const ratio = (a, b) => {
    if (!b) throw FormulaError.DIV0;
    return a / b;
  };

  function slope(first, second) {
    const { xy, xx, meanX, meanY } = pairsOf(first, second);
    const value = ratio(xy, xx);
    return { value, start: meanY - value * meanX };
  }

  const rowKey = (row) => JSON.stringify(row.map((value) =>
    (isError(value) ? [value.name] : typeof value === "string" ? fold(value) : value)));
  const flip = (rows) => rows[0].map((_, c) => rows.map((row) => row[c]));

  function formatted(value, pattern, format, from1904) {
    if (typeof value === "boolean" && !pattern.includes(";")) return toText(value);
    if (pattern === "") return "";
    // Weekday names, eras, fractions of elapsed time, and conditions are left out:
    // they depend on the regional settings, or the formatter gets them wrong.
    const signs = pattern.replace(/"[^"]*"|\\./g, "");
    const elapsed = /^\[(?:h+|m+|s+)\](?::mm?)?(?::ss?)?$/i.test(pattern);
    if (!format || (!elapsed && /[[\]@*_?]|a{3}|ggg|s\.0/i.test(signs)) || /e|(^|[^0#.])E/.test(signs)) throw unsupported();
    if (typeof value !== "number" && value != null && pattern.includes(";")) throw unsupported();
    let number = value ?? 0;
    if (typeof number === "string") {
      try {
        number = numberOfText(number);
      } catch (error) {
        if (isError(error)) return value;
        throw error;
      }
    }
    const quoted = pattern.replace(/"[^"]*"|\\.|[ㄱ-힣]+/g, (part) => (/^["\\]/.test(part) ? part : `"${part}"`));
    return String(format(quoted, number, from1904));
  }

  // The kinds of arguments: "a" takes a whole range or array, "s" one value.
  // The part after a bar repeats for the remaining arguments.
  const functions = {};
  const define = (name, kinds, run) => { functions[name] = { kinds, run }; };

  // Statistics
  define("SUM", "|a", (...args) => total(numbers(args)));
  define("AVERAGE", "|a", (...args) => {
    const list = numbers(args);
    return ratio(total(list), list.length);
  });
  define("PRODUCT", "|a", (...args) => {
    const list = numbers(args);
    return list.length ? list.reduce((product, value) => product * value, 1) : 0;
  });
  define("SUMSQ", "|a", (...args) => total(numbers(args).map((value) => value * value)));
  define("SUMPRODUCT", "|a", (...args) => {
    const parts = args.map(grid);
    let result = 0;
    for (const rows of parts)
      if (rows.length !== parts[0].length || rows[0].length !== parts[0][0].length) throw FormulaError.VALUE;
    for (let r = 0; r < parts[0].length; r += 1) {
      for (let c = 0; c < parts[0][0].length; c += 1) {
        let product = 1;
        for (const rows of parts) {
          const value = rows[r][c];
          if (isError(value)) throw value;
          product *= typeof value === "number" ? value : 0;
        }
        result += product;
      }
    }
    return result;
  });
  define("MAX", "|a", (...args) => pickMax(numbers(args)));
  define("MIN", "|a", (...args) => pickMin(numbers(args)));
  define("MEDIAN", "|a", (...args) => percentile(numbers(args), 0.5));
  define("MODE.SNGL", "|a", (...args) => {
    if (args.some((arg) => typeof arg.value === "string")) throw unsupported();
    const counts = new Map();
    for (const value of numbers(args)) counts.set(value, (counts.get(value) || 0) + 1);
    let best = null;
    for (const [value, count] of counts)
      if (count > 1 && (!best || count > best.count)) best = { value, count };
    if (!best) throw FormulaError.NA;
    return best.value;
  });
  define("LARGE", "as", (list, position) => {
    const ordered = sorted(numbers([list]));
    const k = Math.ceil(numberArg(position, 0));
    if (!(k >= 1 && k <= ordered.length)) throw FormulaError.NUM;
    return ordered[ordered.length - k];
  });
  define("SMALL", "as", (list, position) => {
    const ordered = sorted(numbers([list]));
    const k = Math.ceil(numberArg(position, 0));
    if (!(k >= 1 && k <= ordered.length)) throw FormulaError.NUM;
    return ordered[k - 1];
  });
  define("RANK.EQ", "sas", (...args) => ranked(numberArg(args[0], 0), args));
  define("RANK.AVG", "sas", (...args) => {
    const value = numberArg(args[0], 0);
    return ranked(value, args) + (numbers([args[1]]).filter((item) => item === value).length - 1) / 2;
  });
  define("PERCENTILE.INC", "as", (list, share) => percentile(numbers([list]), numberArg(share, 0)));
  define("QUARTILE.INC", "as", (list, quarter) => percentile(numbers([list]), Math.trunc(numberArg(quarter, 0)) / 4));
  define("VAR.S", "|a", (...args) => variance(args, true));
  define("VAR.P", "|a", (...args) => variance(args, false));
  define("STDEV.S", "|a", (...args) => Math.sqrt(variance(args, true)));
  define("STDEV.P", "|a", (...args) => Math.sqrt(variance(args, false)));
  define("DEVSQ", "|a", (...args) => {
    const list = numbers(args);
    if (!list.length) throw FormulaError.NUM;
    return variance(args, false) * list.length;
  });
  define("AVEDEV", "|a", (...args) => {
    const list = numbers(args);
    if (!list.length) throw FormulaError.NUM;
    const mean = total(list) / list.length;
    return total(list.map((value) => Math.abs(value - mean))) / list.length;
  });
  define("GEOMEAN", "|a", (...args) => {
    const list = numbers(args);
    if (!list.length || list.some((value) => value <= 0)) throw FormulaError.NUM;
    return Math.exp(total(list.map(Math.log)) / list.length);
  });
  define("HARMEAN", "|a", (...args) => {
    const list = numbers(args);
    if (!list.length || list.some((value) => value <= 0)) throw FormulaError.NUM;
    return list.length / total(list.map((value) => 1 / value));
  });
  define("CORREL", "aa", (a, b) => {
    const { xy, xx, yy } = pairsOf(a, b);
    return ratio(xy, Math.sqrt(xx * yy));
  });
  define("RSQ", "aa", (a, b) => {
    const { xy, xx, yy } = pairsOf(a, b);
    return ratio(xy * xy, xx * yy);
  });
  define("SLOPE", "aa", (a, b) => slope(a, b).value);
  define("INTERCEPT", "aa", (a, b) => slope(a, b).start);
  define("FORECAST.LINEAR", "saa", (x, a, b) => {
    const line = slope(a, b);
    return line.start + line.value * numberArg(x, 0);
  });
  define("COUNT", "|a", (...args) => {
    let count = 0;
    for (const arg of args) {
      if (!arg) continue;
      if (arg.omitted) count += 1;
      else if (arg.ref || Array.isArray(arg.value)) {
        for (const row of grid(arg)) for (const value of row) if (typeof value === "number") count += 1;
      } else if (!isError(arg.value) && arg.value !== "") {
        try {
          toNumber(arg.value);
          count += 1;
        } catch (error) {
          if (!isError(error)) throw error;
        }
      }
    }
    return count;
  });
  define("COUNTA", "|a", (...args) => {
    let count = 0;
    for (const arg of args) {
      if (!arg) continue;
      if (arg.omitted) count += 1;
      else for (const row of grid(arg)) for (const value of row) if (value != null) count += 1;
    }
    return count;
  });
  define("COUNTBLANK", "a", (range) => {
    let count = 0;
    for (const row of grid(range)) for (const value of row) if (value == null || value === "") count += 1;
    return count;
  });
  const countIf = (...pairs) => {
    let count = 0;
    eachMatch(pairs, grid(pairs[0]), () => { count += 1; });
    return count;
  };
  define("COUNTIF", "as", countIf);
  define("COUNTIFS", "|as", countIf);
  define("SUMIF", "asa", (range, condition, target) => total(conditional(range, condition, target)));
  define("AVERAGEIF", "asa", (range, condition, target) => {
    const list = conditional(range, condition, target);
    return ratio(total(list), list.length);
  });
  define("SUMIFS", "a|as", (target, ...pairs) => total(matchedNumbers(target, pairs)));
  define("AVERAGEIFS", "a|as", (target, ...pairs) => {
    const list = matchedNumbers(target, pairs);
    return ratio(total(list), list.length);
  });
  define("MAXIFS", "a|as", (target, ...pairs) => pickMax(matchedNumbers(target, pairs)));
  define("MINIFS", "a|as", (target, ...pairs) => pickMin(matchedNumbers(target, pairs)));

  // Numbers
  const math = (name, run) => define(name, "s", (value) => run(numberArg(value, 0)));
  math("ABS", Math.abs);
  math("SIGN", Math.sign);
  math("INT", Math.floor);
  math("EXP", Math.exp);
  math("SIN", Math.sin);
  math("COS", Math.cos);
  math("TAN", Math.tan);
  math("ASIN", Math.asin);
  math("ACOS", Math.acos);
  math("ATAN", Math.atan);
  math("SINH", Math.sinh);
  math("COSH", Math.cosh);
  math("TANH", Math.tanh);
  math("ASINH", Math.asinh);
  math("ACOSH", Math.acosh);
  math("ATANH", Math.atanh);
  math("RADIANS", (value) => (value * Math.PI) / 180);
  math("DEGREES", (value) => (value * 180) / Math.PI);
  math("SQRT", Math.sqrt);
  math("EVEN", (value) => Math.sign(value) * Math.ceil(Math.abs(value) / 2) * 2);
  math("ODD", (value) => (value < 0 ? -1 : 1) * (Math.ceil((Math.abs(value) + 1) / 2) * 2 - 1 || 1));
  math("ISEVEN", (value) => Math.trunc(Math.abs(value)) % 2 === 0);
  math("ISODD", (value) => Math.trunc(Math.abs(value)) % 2 === 1);
  const logarithm = (value, base) => {
    if (value <= 0 || base <= 0) throw FormulaError.NUM;
    if (base === 1) throw FormulaError.DIV0;
    if (base === 10) return Math.log10(value);
    return base === 2 ? Math.log2(value) : Math.log(value) / Math.log(base);
  };
  math("LN", (value) => logarithm(value, Math.E));
  math("LOG10", (value) => logarithm(value, 10));
  define("LOG", "ss", (value, base) => logarithm(numberArg(value, 0), numberArg(base, 10)));
  math("FACT", (value) => {
    if (value < 0 || value >= 171) throw FormulaError.NUM;
    let result = 1;
    for (let i = 2; i <= Math.trunc(value); i += 1) result *= i;
    return result;
  });
  define("COMBIN", "ss", (a, b) => {
    const [n, k] = [Math.trunc(numberArg(a, 0)), Math.trunc(numberArg(b, 0))];
    if (n < 0 || k < 0 || k > n) throw FormulaError.NUM;
    let result = 1;
    for (let i = 1; i <= Math.min(k, n - k); i += 1) {
      result = (result * (n - i + 1)) / i;
      if (!Number.isFinite(result)) throw FormulaError.NUM;
    }
    return Math.round(result);
  });
  define("PI", "", () => Math.PI);
  define("ATAN2", "ss", (x, y) => {
    const [a, b] = [numberArg(x, 0), numberArg(y, 0)];
    if (!a && !b) throw FormulaError.DIV0;
    return Math.atan2(b, a);
  });
  define("POWER", "ss", (base, exponent) => power(numberArg(base, 0), numberArg(exponent, 0)));
  define("MOD", "ss", (value, divisor) => {
    const [a, b] = [numberArg(value, 0), numberArg(divisor, 0)];
    if (!b) throw FormulaError.DIV0;
    return Number((a - b * Math.floor(Number((a / b).toPrecision(15)))).toPrecision(15));
  });
  define("QUOTIENT", "ss", (value, divisor) => Math.trunc(ratio(numberArg(value, 0), numberArg(divisor, 0))));
  define("ROUND", "ss", (value, places) => rounded(numberArg(value, 0), numberOrZero(places, 0), Math.round));
  define("ROUNDUP", "ss", (value, places) => rounded(numberArg(value, 0), numberOrZero(places, 0), Math.ceil));
  define("ROUNDDOWN", "ss", (value, places) => rounded(numberArg(value, 0), numberOrZero(places, 0), Math.floor));
  define("TRUNC", "ss", (value, places) => rounded(numberArg(value, 0), numberOrZero(places, 0), Math.floor));
  define("MROUND", "ss", (value, step) => {
    const [a, b] = [numberArg(value, 0), numberArg(step, 0)];
    if (a * b < 0) throw FormulaError.NUM;
    return Math.sign(a) * toStep(Math.abs(a), Math.abs(b), Math.round);
  });
  define("CEILING", "ss", (value, step) => {
    const [a, b] = [numberArg(value, 0), numberArg(step, 0)];
    if (a > 0 && b < 0) throw FormulaError.NUM;
    return toStep(a, b, Math.ceil);
  });
  define("FLOOR", "ss", (value, step) => {
    const [a, b] = [numberArg(value, 0), numberArg(step, 0)];
    if (a > 0 && b < 0) throw FormulaError.NUM;
    if (a && !b) throw FormulaError.DIV0;
    return toStep(a, b, Math.floor);
  });
  define("CEILING.MATH", "sss", (value, step, mode) => {
    const a = numberArg(value, 0);
    return toStep(a, Math.abs(numberArg(step, 1)), a < 0 && numberArg(mode, 0) ? Math.floor : Math.ceil);
  });
  define("FLOOR.MATH", "sss", (value, step, mode) => {
    const a = numberArg(value, 0);
    return toStep(a, Math.abs(numberArg(step, 1)), a < 0 && numberArg(mode, 0) ? Math.ceil : Math.floor);
  });
  const divisorOf = (a, b) => (b ? divisorOf(b, a % b) : a);
  const wholes = (args) => numbers(args).map((value) => {
    if (value < 0) throw FormulaError.NUM;
    return Math.trunc(value);
  });
  define("GCD", "|a", (...args) => wholes(args).reduce(divisorOf, 0));
  define("LCM", "|a", (...args) => wholes(args).reduce((a, b) => (a && b ? (a / divisorOf(a, b)) * b : 0), 1));

  define("MMULT", "aa", (first, second) => {
    const [a, b] = [grid(first), grid(second)];
    if (a[0].length !== b.length || [a, b].some((rows) => rows.flat().some((value) => typeof value !== "number"))) throw FormulaError.VALUE;
    if (a.length * b.length * b[0].length > 1e8) throw unsupported();
    return a.map((row) => b[0].map((_, c) => row.reduce((sum, value, i) => sum + value * b[i][c], 0)));
  });
  // Numbers written in another base, with ten digits and a sign in the first one.
  for (const [name, base, digits] of [["BIN", 2, /^[01]{0,10}$/], ["OCT", 8, /^[0-7]{0,10}$/], ["HEX", 16, /^[\da-f]{0,10}$/i]]) {
    const span = base ** 10;
    define(`${name}2DEC`, "s", (text) => {
      const source = textArg(text).trim();
      if (!digits.test(source)) throw FormulaError.NUM;
      const value = source ? parseInt(source, base) : 0;
      return value >= span / 2 ? value - span : value;
    });
    define(`DEC2${name}`, "ss", (number, places) => {
      const value = Math.trunc(numberArg(number, 0));
      if (value < -span / 2 || value >= span / 2) throw FormulaError.NUM;
      const text = (value < 0 ? value + span : value).toString(base).toUpperCase();
      if (value < 0 || !given(places)) return text;
      const length = Math.trunc(numberArg(places));
      if (length < text.length || length > 10) throw FormulaError.NUM;
      return text.padStart(length, "0");
    });
  }

  // Logic
  define("AND", "|a", (...args) => logicals(args).every(Boolean));
  define("OR", "|a", (...args) => logicals(args).some(Boolean));
  define("XOR", "|a", (...args) => logicals(args).filter(Boolean).length % 2 === 1);
  define("NOT", "s", (value) => !toLogical(value?.omitted ? false : single(value)));
  define("TRUE", "", () => true);
  define("FALSE", "", () => false);
  define("NA", "", () => { throw FormulaError.NA; });

  // What a value is
  const about = (name, test) => define(name, "s", (arg) => test(arg.value));
  about("ISBLANK", (value) => value == null);
  about("ISNUMBER", (value) => typeof value === "number");
  about("ISTEXT", (value) => typeof value === "string");
  about("ISNONTEXT", (value) => typeof value !== "string");
  about("ISLOGICAL", (value) => typeof value === "boolean");
  about("ISERROR", isError);
  about("ISERR", (value) => isError(value) && value !== FormulaError.NA && value.name !== "#N/A");
  about("ISNA", (value) => isError(value) && value.name === "#N/A");
  about("TYPE", (value) => (isError(value) ? 16 : typeof value === "string" ? 2 : typeof value === "boolean" ? 4 : 1));
  about("ERROR.TYPE", (value) => {
    const index = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"].indexOf(value?.name);
    if (index < 0) throw FormulaError.NA;
    return index + 1;
  });
  about("N", (value) => {
    if (isError(value)) throw value;
    return typeof value === "string" ? 0 : Number(value ?? 0);
  });
  about("T", (value) => {
    if (isError(value)) throw value;
    return typeof value === "string" ? value : "";
  });

  // Text
  const countArg = (arg, fallback) => {
    const count = Math.trunc(numberOrZero(arg, fallback));
    if (count < 0) throw FormulaError.VALUE;
    return count;
  };
  define("LEN", "s", (text) => textArg(text).length);
  define("LEFT", "ss", (text, count) => textArg(text).slice(0, countArg(count, 1)));
  define("RIGHT", "ss", (text, count) => {
    const [source, length] = [textArg(text), countArg(count, 1)];
    return length ? source.slice(-length) : "";
  });
  define("MID", "sss", (text, start, count) => {
    const from = Math.trunc(numberOrZero(start));
    if (from < 1) throw FormulaError.VALUE;
    return textArg(text).slice(from - 1, from - 1 + countArg(count));
  });
  const position = (find, within, start, wild) => {
    const [needle, source, from] = [textArg(find), textArg(within), Math.trunc(numberArg(start, 1))];
    if (from < 1 || from > source.length + 1) throw FormulaError.VALUE;
    if (!needle) return from;
    let index;
    if (wild) {
      const pattern = new RegExp(wildcard(needle).source.slice(1, -1).replaceAll("[^]*", "[^]*?"), "gi");
      pattern.lastIndex = from - 1;
      index = pattern.exec(source)?.index ?? -1;
    } else index = source.indexOf(needle, from - 1);
    if (index < 0) throw FormulaError.VALUE;
    return index + 1;
  };
  define("FIND", "sss", (find, within, start) => position(find, within, start, false));
  define("SEARCH", "sss", (find, within, start) => position(find, within, start, true));
  define("REPLACE", "ssss", (text, start, count, replacement) => {
    const from = Math.trunc(numberOrZero(start));
    if (from < 1) throw FormulaError.VALUE;
    const source = textArg(text);
    return source.slice(0, from - 1) + textArg(replacement) + source.slice(from - 1 + countArg(count));
  });
  define("SUBSTITUTE", "ssss", (text, from, to, occurrence) => {
    const source = textArg(text);
    const search = textArg(from);
    const replacement = textArg(to);
    if (!search) return source;
    if (!given(occurrence)) return source.split(search).join(replacement);
    const wanted = Math.trunc(numberArg(occurrence));
    if (wanted < 1) throw FormulaError.VALUE;
    let at = -search.length;
    for (let i = 0; i < wanted; i += 1) {
      at = source.indexOf(search, at + search.length);
      if (at < 0) return source;
    }
    return source.slice(0, at) + replacement + source.slice(at + search.length);
  });
  define("TRIM", "s", (text) => textArg(text).replace(/ +/g, " ").replace(/^ | $/g, ""));
  define("CLEAN", "s", (text) => Array.from(textArg(text)).filter((sign) => sign >= " ").join(""));
  define("UPPER", "s", (text) => textArg(text).toUpperCase());
  define("LOWER", "s", (text) => textArg(text).toLowerCase());
  define("PROPER", "s", (text) => textArg(text).toLowerCase().replace(/\p{L}+/gu, (word) => word[0].toUpperCase() + word.slice(1)));
  define("REPT", "ss", (text, count) => {
    const [source, times] = [textArg(text), countArg(count, 0)];
    if (source.length * times > 32767) throw FormulaError.VALUE;
    return source.repeat(times);
  });
  const joined = (args) => args.filter(given).flatMap((arg) => grid(arg).flat().map(toText)).join("");
  define("CONCAT", "|a", (...args) => joined(args));
  define("CONCATENATE", "|s", (...args) => joined(args));
  define("TEXTJOIN", "ss|a", (separator, skipBlank, ...parts) => {
    const skip = skipBlank?.omitted || toLogical(single(skipBlank));
    const list = parts.flatMap((part) => (part.omitted ? [""] : grid(part).flat().map(toText)));
    return (skip ? list.filter((text) => text !== "") : list).join(textArg(separator));
  });
  define("EXACT", "ss", (a, b) => textArg(a) === textArg(b));
  define("VALUE", "s", (text) => toNumber(single(text)));
  define("FIXED", "sss", (value, places, plain) => {
    const digits = Math.trunc(numberArg(places, 2));
    if (digits > 20) throw unsupported();
    const number = rounded(numberArg(value, 0), digits, Math.round);
    if (Math.abs(number) >= 1e15) throw unsupported();
    const text = Math.abs(number).toFixed(Math.max(0, digits));
    const grouped = given(plain) && toLogical(single(plain)) ? text : text.replace(/^\d+/, (whole) => whole.replace(/\B(?=(\d{3})+$)/g, ","));
    return number < 0 ? `-${grouped}` : grouped;
  });
  define("CHAR", "s", (code) => {
    const number = Math.trunc(numberArg(code, 0));
    if (number < 1 || number > 255) throw FormulaError.VALUE;
    if (number > 126) throw unsupported();
    return String.fromCharCode(number);
  });
  define("CODE", "s", (text) => {
    const source = textArg(text);
    if (!source) throw FormulaError.VALUE;
    if (source.charCodeAt(0) > 126) throw unsupported();
    return source.charCodeAt(0);
  });
  define("UNICHAR", "s", (code) => {
    const number = Math.trunc(numberArg(code, 0));
    if (number < 1 || number > 0x10ffff) throw FormulaError.VALUE;
    return String.fromCodePoint(number);
  });
  define("UNICODE", "s", (text) => {
    const source = textArg(text);
    if (!source) throw FormulaError.VALUE;
    return source.codePointAt(0);
  });

  // Dates and times
  const dates = new Set();
  const defineDate = (name, kinds, run) => {
    dates.add(name);
    define(name, kinds, run);
  };
  defineDate("DATE", "sss", (year, month, day) => {
    const [y, m, d] = [year, month, day].map((arg) => Math.trunc(numberArg(arg, 0)));
    if (y < 0 || y > 9999) throw FormulaError.NUM;
    return serialOf(y < 1900 ? y + 1900 : y, m, d);
  });
  defineDate("YEAR", "s", (date) => dateOf(numberArg(date, 0)).year);
  defineDate("MONTH", "s", (date) => dateOf(numberArg(date, 0)).month);
  defineDate("DAY", "s", (date) => dateOf(numberArg(date, 0)).day);
  define("HOUR", "s", (time) => Math.floor(secondsOf(time) / 3600));
  define("MINUTE", "s", (time) => Math.floor(secondsOf(time) / 60) % 60);
  define("SECOND", "s", (time) => secondsOf(time) % 60);
  define("TIME", "sss", (hour, minute, second) => {
    const seconds = [hour, minute, second].reduce((sum, arg) => sum * 60 + Math.trunc(numberArg(arg, 0)), 0);
    if (seconds < 0) throw FormulaError.NUM;
    return (seconds % 86400) / 86400;
  });
  const local = (withTime) => {
    const now = new Date();
    const serial = serialOf(now.getFullYear(), now.getMonth() + 1, now.getDate());
    return withTime ? serial + (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86400 : serial;
  };
  defineDate("TODAY", "", () => local(false));
  defineDate("NOW", "", () => local(true));
  defineDate("WEEKDAY", "ss", (date, type) => {
    const { weekday } = dateOf(dayArg(date));
    const kind = Math.trunc(numberArg(type, 1));
    if (kind === 1 || kind === 17) return weekday + 1;
    if (kind === 2 || kind === 11) return ((weekday + 6) % 7) + 1;
    if (kind === 3) return (weekday + 6) % 7;
    if (kind >= 12 && kind <= 16) return ((weekday + 17 - kind) % 7) + 1;
    throw FormulaError.NUM;
  });
  const isoWeek = (serial) => {
    const thursday = serial - ((dateOf(serial).weekday + 6) % 7) + 3;
    return Math.floor((thursday - serialOf(dateOf(thursday).year, 1, 1)) / 7) + 1;
  };
  defineDate("ISOWEEKNUM", "s", (date) => isoWeek(dayArg(date)));
  defineDate("WEEKNUM", "ss", (date, type) => {
    const serial = dayArg(date);
    const kind = Math.trunc(numberArg(type, 1));
    if (kind === 21) return isoWeek(serial);
    const first = { 1: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6, 17: 0 }[kind];
    if (first === undefined) throw FormulaError.NUM;
    const start = serialOf(dateOf(serial).year, 1, 1);
    return Math.floor((serial - start + ((dateOf(start).weekday - first + 7) % 7)) / 7) + 1;
  });
  defineDate("EDATE", "ss", (date, months) => monthsLater(dayArg(date), numberArg(months, 0), false));
  defineDate("EOMONTH", "ss", (date, months) => monthsLater(dayArg(date), numberArg(months, 0), true));
  define("DAYS", "ss", (end, start) => dayArg(end) - dayArg(start));
  const days360 = (from, to, european) => {
    const [a, b] = [dateOf(from), dateOf(to)];
    let [d1, d2] = [a.day, b.day];
    if (european) [d1, d2] = [Math.min(d1, 30), Math.min(d2, 30)];
    else {
      const lastOfFebruary = a.month === 2 && a.day === monthLength(a.year, 2);
      if (lastOfFebruary) d1 = 30;
      if (d1 >= 30) d1 = 30;
      if (d2 === 31) d2 = d1 === 30 ? 30 : 31;
    }
    return (b.year - a.year) * 360 + (b.month - a.month) * 30 + d2 - d1;
  };
  defineDate("DAYS360", "sss", (start, end, method) =>
    days360(dayArg(start), dayArg(end), given(method) && toLogical(single(method))));
  defineDate("DATEDIF", "sss", (start, end, unit) => {
    const [from, to] = [dayArg(start), dayArg(end)];
    if (from > to) throw FormulaError.NUM;
    const [a, b] = [dateOf(from), dateOf(to)];
    const months = (b.year - a.year) * 12 + b.month - a.month - (b.day < a.day ? 1 : 0);
    switch (textArg(unit).toUpperCase()) {
      case "D": return to - from;
      case "M": return months;
      case "Y": return Math.floor(months / 12);
      case "YM": return months % 12;
      case "YD": return to - monthsLater(from, Math.floor(months / 12) * 12, false);
      case "MD": return b.day >= a.day ? b.day - a.day : to - (serialOf(b.year, b.month - 1, 1) + a.day - 1);
      default: throw FormulaError.NUM;
    }
  });
  defineDate("NETWORKDAYS", "ssa", (start, end, holidays) => {
    const [a, b] = [dayArg(start), dayArg(end)];
    const off = holidaySet(holidays);
    let count = 0;
    for (let day = Math.min(a, b); day <= Math.max(a, b); day += 1) if (isWorkday(day, off)) count += 1;
    return a <= b ? count : -count;
  });
  defineDate("WORKDAY", "ssa", (start, count, holidays) => {
    let day = dayArg(start);
    let left = Math.trunc(numberArg(count, 0));
    const step = Math.sign(left);
    const off = holidaySet(holidays);
    while (left) {
      day += step;
      if (day < 0 || day > LAST_DATE) throw FormulaError.NUM;
      if (isWorkday(day, off)) left -= step;
    }
    return day;
  });
  defineDate("YEARFRAC", "sss", (start, end, basis) => {
    const [a, b] = [dayArg(start), dayArg(end)].sort((x, y) => x - y);
    switch (Math.trunc(numberArg(basis, 0))) {
      case 0: return days360(a, b, false) / 360;
      case 2: return (b - a) / 360;
      case 3: return (b - a) / 365;
      case 4: return days360(a, b, true) / 360;
      case 1: throw unsupported();
      default: throw FormulaError.NUM;
    }
  });
  const readDate = (text, wholeDays) => {
    const source = textArg(text).trim();
    const serial = serialOfText(source);
    if (serial == null) throw /\d/.test(source) ? unsupported() : FormulaError.VALUE;
    return wholeDays ? Math.floor(serial) : serial % 1;
  };
  defineDate("DATEVALUE", "s", (text) => readDate(text, true));
  define("TIMEVALUE", "s", (text) => readDate(text, false));

  // Looking things up
  define("MATCH", "sas", (lookup, range, type) => {
    const list = vector(range);
    const value = lookupValue(lookup);
    const mode = numberOrZero(type, 1);
    if (mode === 0) return found(exactIndex(value, list, { wild: true })) + 1;
    return found(sortedIndex(value, list, mode > 0 ? 1 : -1)) + 1;
  });
  define("XMATCH", "sass", (lookup, range, match, search) =>
    found(modernIndex(lookupValue(lookup), vector(range), match, search)) + 1);
  define("XLOOKUP", "saasss", (lookup, range, result, missing, match, search) => {
    const rows = grid(range);
    const list = vector(range);
    const results = grid(result);
    const across = rows.length === 1 && rows[0].length > 1;
    if ((across ? results[0].length : results.length) !== list.length) throw FormulaError.VALUE;
    const index = modernIndex(lookupValue(lookup), list, match, search);
    if (index >= 0) return across ? results.map((row) => [row[index]]) : [results[index]];
    if (!given(missing)) throw FormulaError.NA;
    return single(missing);
  });
  define("VLOOKUP", "sass", (lookup, table, position, near) => lookupTable(lookup, table, position, near, false));
  define("HLOOKUP", "sass", (lookup, table, position, near) => lookupTable(lookup, table, position, near, true));
  define("LOOKUP", "saa", (lookup, range, result) => {
    const value = lookupValue(lookup);
    if (given(result)) {
      const list = vector(range);
      const results = vector(result);
      if (results.length !== list.length) throw unsupported();
      return results[found(sortedIndex(value, list))];
    }
    const rows = grid(range);
    const across = rows[0].length > rows.length;
    const index = found(sortedIndex(value, across ? rows[0] : column(rows)));
    return across ? rows.at(-1)[index] : rows[index].at(-1);
  });
  define("ADDRESS", "sssss", (rowArg, columnArg, kind, style, sheet) => {
    const [row, col, type] = [numberArg(rowArg, 0), numberArg(columnArg, 0), numberArg(kind, 1)];
    if (row < 1 || col < 1 || type < 1 || type > 4) throw FormulaError.VALUE;
    if (given(style) && !toLogical(single(style))) throw unsupported();
    let letters = "";
    for (let index = Math.trunc(col); index > 0; index = Math.floor((index - 1) / 26))
      letters = String.fromCharCode(65 + ((index - 1) % 26)) + letters;
    const name = given(sheet) ? textArg(sheet) : null;
    const prefix = name == null ? "" : `${/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) ? name : `'${name.replaceAll("'", "''")}'`}!`;
    return `${prefix}${type === 1 || type === 3 ? "$" : ""}${letters}${type <= 2 ? "$" : ""}${Math.trunc(row)}`;
  });
  define("HYPERLINK", "ss", (address, label) => (given(label) ? single(label) : textArg(address)));

  // Functions that return several cells
  define("TRANSPOSE", "a", (rows) => flip(grid(rows)));
  define("FILTER", "aas", (source, keep, empty) => {
    const [rows, marks] = [grid(source), grid(keep)];
    let result;
    if (marks[0].length === 1 && marks.length === rows.length) result = rows.filter((_, r) => toLogical(marks[r][0]));
    else if (marks.length === 1 && marks[0].length === rows[0].length)
      result = rows.map((row) => row.filter((_, c) => toLogical(marks[0][c])));
    else throw FormulaError.VALUE;
    if (result.length && result[0].length) return result;
    if (!given(empty)) throw unsupported();
    return single(empty);
  });
  define("UNIQUE", "ass", (source, across, once) => {
    const sideways = given(across) && toLogical(single(across));
    const rows = sideways ? flip(grid(source)) : grid(source);
    const counts = new Map();
    for (const row of rows) counts.set(rowKey(row), (counts.get(rowKey(row)) || 0) + 1);
    const seen = new Set();
    const result = rows.filter((row) => {
      const key = rowKey(row);
      if (seen.has(key)) return false;
      seen.add(key);
      return !(given(once) && toLogical(single(once))) || counts.get(key) === 1;
    });
    if (!result.length) throw unsupported();
    return sideways ? flip(result) : result;
  });
  define("SORT", "asss", (source, index, order, across) => {
    if (given(across) && toLogical(single(across))) throw unsupported();
    const rows = grid(source);
    const by = Math.trunc(numberArg(index, 1)) - 1;
    const direction = numberArg(order, 1);
    if (by < 0 || by >= rows[0].length || Math.abs(direction) !== 1) throw FormulaError.VALUE;
    if (rows.some((row) => row[by] == null || isError(row[by]))) throw unsupported();
    return rows.slice().sort((a, b) => compare(a[by], b[by]) * direction);
  });

  // Money
  define("PMT", "sssss", (...args) => {
    const [rate, count, present, future, due] = [0, 1, 2, 3, 4].map((index) => numberArg(args[index], 0));
    return payment(rate, count, present, future, due ? 1 : 0);
  });
  define("FV", "sssss", (...args) => {
    const [rate, count, amount, present, due] = [0, 1, 2, 3, 4].map((index) => numberArg(args[index], 0));
    return futureValue(rate, count, amount, present, due ? 1 : 0);
  });
  define("PV", "sssss", (...args) => {
    const [rate, count, amount, future, due] = [0, 1, 2, 3, 4].map((index) => numberArg(args[index], 0));
    return -(future + amount * paymentShare(rate, due ? 1 : 0) * growthOf(rate, count)) / (1 + rate) ** count;
  });
  define("NPER", "sssss", (...args) => {
    const [rate, amount, present, future, due] = [0, 1, 2, 3, 4].map((index) => numberArg(args[index], 0));
    if (!rate) return ratio(-(present + future), amount);
    const share = (amount * paymentShare(rate, due ? 1 : 0)) / rate;
    const result = Math.log((share - future) / (share + present)) / Math.log(1 + rate);
    if (!Number.isFinite(result)) throw FormulaError.NUM;
    return result;
  });
  define("RATE", "ssssss", (...args) => {
    const [count, amount, present, future, due] = [0, 1, 2, 3, 4].map((index) => numberArg(args[index], 0));
    return solve((rate) => futureValue(rate, count, amount, present, due ? 1 : 0) - future, numberArg(args[5], 0.1));
  });
  define("IPMT", "ssssss", (...args) => interestShare(...args).interest);
  define("PPMT", "ssssss", (...args) => {
    const { amount, interest } = interestShare(...args);
    return amount - interest;
  });
  define("NPV", "s|a", (rateArg, ...rest) => {
    const rate = numberArg(rateArg, 0);
    return total(numbers(rest).map((value, index) => value / (1 + rate) ** (index + 1)));
  });
  define("IRR", "as", (values, guess) => {
    const list = numbers([values]);
    if (!list.some((value) => value > 0) || !list.some((value) => value < 0)) throw FormulaError.NUM;
    return solve((rate) => total(list.map((value, index) => value / (1 + rate) ** index)), numberArg(guess, 0.1));
  });
  define("MIRR", "ass", (values, financeArg, reinvestArg) => {
    const list = numbers([values]);
    const [finance, reinvest] = [numberArg(financeArg, 0), numberArg(reinvestArg, 0)];
    const worth = (rate, wanted) => total(list.map((value, index) => (wanted(value) ? value / (1 + rate) ** index : 0)));
    const [gain, cost] = [worth(reinvest, (value) => value > 0), worth(finance, (value) => value < 0)];
    if (!cost) throw FormulaError.DIV0;
    return ((-gain * (1 + reinvest) ** (list.length - 1)) / cost) ** (1 / (list.length - 1)) - 1;
  });
  define("SLN", "sss", (cost, salvage, life) =>
    ratio(numberArg(cost, 0) - numberArg(salvage, 0), numberArg(life, 0)));

  const aliases = {
    MODE: "MODE.SNGL",
    RANK: "RANK.EQ",
    PERCENTILE: "PERCENTILE.INC",
    QUARTILE: "QUARTILE.INC",
    VAR: "VAR.S",
    VARP: "VAR.P",
    STDEV: "STDEV.S",
    STDEVP: "STDEV.P",
    PEARSON: "CORREL",
    FORECAST: "FORECAST.LINEAR",
  };
  for (const [name, target] of Object.entries(aliases)) functions[name] = functions[target];

  function power(base, exponent) {
    if (!base && !exponent) throw FormulaError.NUM;
    if (!base && exponent < 0) throw FormulaError.DIV0;
    return base ** exponent;
  }

  return {
    FormulaError,
    functions,
    // Functions whose arguments are always read as whole arrays.
    arrayCalls: new Set(["SUMPRODUCT", "LOOKUP", "FILTER", "UNIQUE", "SORT", "TRANSPOSE"]),
    dates,
    compare,
    fold,
    formatted,
    power,
    toNumber,
    toText,
    toLogical,
    unsupported,
  };
});
