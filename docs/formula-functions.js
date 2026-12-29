// Worksheet functions that the bundled formula parser leaves out or gets wrong.
// A case that is not covered throws, and the viewer then keeps the saved value.
// SUBTOTAL, AGGREGATE, OFFSET, and INDIRECT stay out on purpose: they depend on
// hidden rows or on references that are not available here.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.FormulaFunctions = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  function create(FormulaError) {
    const unsupported = () => new Error("unsupported");
    const isError = (value) => value instanceof FormulaError;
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

    function toNumber(value) {
      if (isError(value)) throw value;
      if (typeof value === "number") return value;
      if (typeof value === "boolean") return value ? 1 : 0;
      if (value == null) return 0;
      const text = String(value).trim();
      if (!/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(text)) throw FormulaError.VALUE;
      return Number(text);
    }

    const numberArg = (arg, fallback) => (given(arg) ? toNumber(single(arg)) : fallback);

    function toText(value) {
      if (isError(value)) throw value;
      if (value == null) return "";
      if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
      return String(value);
    }

    const textArg = (arg) => toText(single(arg));

    function grid(arg) {
      if (!given(arg)) throw FormulaError.VALUE;
      return Array.isArray(arg.value) ? arg.value : [[arg.value]];
    }

    function vector(arg) {
      const rows = grid(arg);
      if (rows.length === 1) return rows[0];
      if (rows[0].length === 1) return rows.map((row) => row[0]);
      throw FormulaError.NA;
    }

    // Referenced text and logical values are ignored. Typed ones are converted.
    function numbers(args) {
      const list = [];
      for (const arg of args) {
        if (!given(arg)) continue;
        if (arg.isRangeRef || arg.isCellRef || arg.isArray || Array.isArray(arg.value)) {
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
    function criterion(value) {
      if (isError(value)) throw unsupported();
      if (value == null) return (cell) => cell === 0;
      if (typeof value !== "string") return (cell) => cell === value;
      const [, operator, operand] = /^(<=|>=|<>|<|>|=)?([^]*)$/.exec(value);
      if (operand === "") {
        if (operator === "=") return (cell) => cell == null;
        if (operator === "<>") return (cell) => cell != null;
        if (!operator) return (cell) => cell == null || cell === "";
        return () => false;
      }
      const plain = operand.trim();
      const number = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(plain) ? Number(plain) : null;
      // Dates, percentages, and grouped numbers need Excel's own text conversion.
      if (number == null && /^[-+$₩]?\d[\d.,:/-]*\s*%?$/.test(plain)) throw unsupported();
      const logical = /^(true|false)$/i.test(plain) ? plain.toLowerCase() === "true" : null;
      if (!operator || operator === "=" || operator === "<>") {
        let same;
        if (number != null)
          same = (cell) => cell === number || (typeof cell === "string" && cell.trim() === plain);
        else if (logical != null) same = (cell) => cell === logical;
        else {
          const pattern = wildcard(operand);
          same = (cell) => typeof cell === "string" && pattern.test(cell);
        }
        return operator === "<>" ? (cell) => !same(cell) : same;
      }
      const wanted = number ?? fold(operand);
      const comparable = number != null
        ? (cell) => (typeof cell === "number" ? cell : null)
        : (cell) => (typeof cell === "string" ? fold(cell) : null);
      return (cell) => {
        const found = comparable(cell);
        if (found == null) return false;
        if (operator === "<") return found < wanted;
        if (operator === "<=") return found <= wanted;
        if (operator === ">") return found > wanted;
        return found >= wanted;
      };
    }

    // Visits every position where all range and criterion pairs hold.
    function eachMatch(pairs, shape, visit) {
      if (!pairs.length || pairs.length % 2) throw FormulaError.VALUE;
      const checks = [];
      for (let i = 0; i < pairs.length; i += 2) {
        const rows = grid(pairs[i]);
        if (rows.length !== shape.length || rows[0].length !== shape[0].length) throw FormulaError.VALUE;
        checks.push({ rows, test: criterion(single(pairs[i + 1])) });
      }
      for (let r = 0; r < shape.length; r += 1)
        for (let c = 0; c < shape[0].length; c += 1)
          if (checks.every((check) => check.test(check.rows[r][c]))) visit(shape[r][c]);
    }

    function matchedNumbers(target, pairs) {
      const list = [];
      eachMatch(pairs, grid(target), (value) => {
        if (isError(value)) throw value;
        if (typeof value === "number") list.push(value);
      });
      return list;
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

    function exactIndex(value, list, { wild = false, fromEnd = false } = {}) {
      const pattern = wild && typeof value === "string" ? wildcard(value) : null;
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

    // The last value at or below the target in an ascending list.
    function sortedIndex(value, list, direction = 1) {
      let best = -1;
      for (let i = 0; i < list.length; i += 1) {
        if (!usable(list[i], value)) continue;
        if (compare(list[i], value) * direction > 0) break;
        best = i;
      }
      return best;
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

    const blankAsZero = (value) => {
      if (isError(value)) throw value;
      return value == null ? 0 : value;
    };

    function ranked(numberValue, args) {
      const list = numbers([args[1]]);
      if (!list.includes(numberValue)) throw FormulaError.NA;
      const ascending = numberArg(args[2], 0) !== 0;
      return 1 + list.filter((value) => (ascending ? value < numberValue : value > numberValue)).length;
    }

    const functions = {
      // The bundled SUM, AVERAGE, and PRODUCT skip error cells. Excel returns the error.
      SUM: (...args) => total(numbers(args)),
      AVERAGE: (...args) => {
        const list = numbers(args);
        if (!list.length) throw FormulaError.DIV0;
        return total(list) / list.length;
      },
      PRODUCT: (...args) => {
        const list = numbers(args);
        return list.length ? list.reduce((product, value) => product * value, 1) : 0;
      },
      MAX: (...args) => pickMax(numbers(args)),
      MIN: (...args) => pickMin(numbers(args)),
      MEDIAN: (...args) => percentile(numbers(args), 0.5),
      "MODE.SNGL": (...args) => {
        const counts = new Map();
        for (const value of numbers(args)) counts.set(value, (counts.get(value) || 0) + 1);
        let best = null;
        for (const [value, count] of counts)
          if (count > 1 && (!best || count > best.count)) best = { value, count };
        if (!best) throw FormulaError.NA;
        return best.value;
      },
      LARGE: (list, position) => {
        const ordered = sorted(numbers([list]));
        const k = Math.ceil(numberArg(position));
        if (!(k >= 1 && k <= ordered.length)) throw FormulaError.NUM;
        return ordered[ordered.length - k];
      },
      SMALL: (list, position) => {
        const ordered = sorted(numbers([list]));
        const k = Math.ceil(numberArg(position));
        if (!(k >= 1 && k <= ordered.length)) throw FormulaError.NUM;
        return ordered[k - 1];
      },
      "RANK.EQ": (...args) => ranked(numberArg(args[0]), args),
      "PERCENTILE.INC": (list, share) => percentile(numbers([list]), numberArg(share)),
      "QUARTILE.INC": (list, quarter) => {
        const part = Math.trunc(numberArg(quarter));
        return percentile(numbers([list]), part / 4);
      },
      "VAR.S": (...args) => variance(args, true),
      "VAR.P": (...args) => variance(args, false),
      "STDEV.S": (...args) => Math.sqrt(variance(args, true)),
      "STDEV.P": (...args) => Math.sqrt(variance(args, false)),
      COUNTA: (...args) => {
        let count = 0;
        for (const arg of args) {
          if (!arg) continue;
          if (arg.omitted) count += 1;
          else for (const row of grid(arg)) for (const value of row) if (value != null) count += 1;
        }
        return count;
      },
      COUNTBLANK: (range) => {
        let count = 0;
        for (const row of grid(range)) for (const value of row) if (value == null || value === "") count += 1;
        return count;
      },
      COUNTIFS: (...pairs) => {
        let count = 0;
        eachMatch(pairs, grid(pairs[0]), () => { count += 1; });
        return count;
      },
      SUMIFS: (target, ...pairs) => total(matchedNumbers(target, pairs)),
      AVERAGEIFS: (target, ...pairs) => {
        const list = matchedNumbers(target, pairs);
        if (!list.length) throw FormulaError.DIV0;
        return total(list) / list.length;
      },
      MAXIFS: (target, ...pairs) => pickMax(matchedNumbers(target, pairs)),
      MINIFS: (target, ...pairs) => pickMin(matchedNumbers(target, pairs)),
      MATCH: (lookup, range, type) => {
        const value = lookupValue(lookup);
        const list = vector(range);
        const mode = numberArg(type, 1);
        if (mode === 0) return found(exactIndex(value, list, { wild: true })) + 1;
        return found(sortedIndex(value, list, mode > 0 ? 1 : -1)) + 1;
      },
      XMATCH: (lookup, range, match, search) =>
        found(modernIndex(lookupValue(lookup), vector(range), match, search)) + 1,
      XLOOKUP: (lookup, range, result, missing, match, search) => {
        const rows = grid(range);
        const list = vector(range);
        const results = grid(result);
        const across = rows.length === 1 && rows[0].length > 1;
        if ((across ? results[0].length : results.length) !== list.length) throw FormulaError.VALUE;
        const index = modernIndex(lookupValue(lookup), list, match, search);
        if (index < 0) {
          if (!given(missing)) throw FormulaError.NA;
          return blankAsZero(single(missing));
        }
        return blankAsZero(across ? results[0][index] : results[index][0]);
      },
      LOOKUP: (lookup, range, result) => {
        if (!given(result)) throw unsupported();
        const index = found(sortedIndex(lookupValue(lookup), vector(range)));
        return blankAsZero(vector(result)[index]);
      },
      SWITCH: (subject, ...rest) => {
        const value = lookupValue(subject);
        let i = 0;
        for (; i + 1 < rest.length; i += 2) {
          const option = blankAsZero(single(rest[i]));
          if (rank(option) === rank(value) && compare(option, value) === 0) return blankAsZero(single(rest[i + 1]));
        }
        if (i < rest.length) return blankAsZero(single(rest[i]));
        throw FormulaError.NA;
      },
      ISODD: (value) => Math.trunc(Math.abs(numberArg(value))) % 2 === 1,
      UPPER: (text) => textArg(text).toUpperCase(),
      VALUE: (text) => toNumber(textArg(text).trim() === "" ? "x" : textArg(text)),
      SUBSTITUTE: (text, from, to, occurrence) => {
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
      },
      TEXTJOIN: (separator, skipBlank, ...parts) => {
        const skip = toNumber(single(skipBlank)) !== 0;
        const list = [];
        for (const part of parts)
          for (const row of grid(part)) for (const value of row) list.push(toText(value));
        return (skip ? list.filter((text) => text !== "") : list).join(textArg(separator));
      },
      PMT: (rateArg, countArg, presentArg, futureArg, typeArg) => {
        const rate = numberArg(rateArg);
        const count = numberArg(countArg);
        const present = numberArg(presentArg);
        const future = numberArg(futureArg, 0);
        const due = numberArg(typeArg, 0) ? 1 : 0;
        if (!count) throw FormulaError.NUM;
        if (!rate) return -(present + future) / count;
        const growth = (1 + rate) ** count;
        return -(rate * (present * growth + future)) / ((1 + rate * due) * (growth - 1));
      },
    };
    const aliases = {
      MODE: "MODE.SNGL",
      RANK: "RANK.EQ",
      PERCENTILE: "PERCENTILE.INC",
      QUARTILE: "QUARTILE.INC",
      VAR: "VAR.S",
      VARP: "VAR.P",
      STDEV: "STDEV.S",
      STDEVP: "STDEV.P",
    };
    for (const [name, target] of Object.entries(aliases)) functions[name] = functions[target];
    return functions;
  }

  return { create };
});
