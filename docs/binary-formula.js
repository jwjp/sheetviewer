// Reads formulas that XLS and XLSB files store as tokens, and writes them as text.
// Only conditional formats and data validation need this; SheetJS reads the formulas of cells.
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.BinaryFormula = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const LAST_ROW = 1048576;
  const LAST_COL = 16384;

  // Functions by number, each following the one before unless it says otherwise.
  // A number after the slash is the count of arguments where it is always the same.
  const LIST =
    "COUNT IF ISNA/1 ISERROR/1 SUM AVERAGE MIN MAX ROW COLUMN NA/0 NPV STDEV DOLLAR FIXED/2 SIN/1 COS/1 TAN/1 " +
    "ATAN/1 PI/0 SQRT/1 EXP/1 LN/1 LOG10/1 ABS/1 INT/1 SIGN/1 ROUND/2 LOOKUP INDEX REPT/2 MID/3 LEN/1 VALUE/1 " +
    "TRUE/0 FALSE/0 AND OR NOT/1 MOD/2 DCOUNT/3 DSUM/3 DAVERAGE/3 DMIN/3 DMAX/3 DSTDEV/3 VAR DVAR/3 TEXT/2 LINEST " +
    "TREND LOGEST GROWTH GOTO/1 55:RETURN/1 PV FV NPER PMT RATE MIRR/3 IRR RAND/0 MATCH DATE/3 TIME/3 DAY/1 " +
    "MONTH/1 YEAR/1 WEEKDAY/1 HOUR/1 MINUTE/1 SECOND/1 NOW/0 AREAS/1 ROWS/1 COLUMNS/1 OFFSET ABSREF/2 RELREF/2 " +
    "ARGUMENT SEARCH TRANSPOSE/1 ERROR STEP/0 TYPE/1 97:ATAN2/2 ASIN/1 ACOS/1 CHOOSE HLOOKUP/3 VLOOKUP/3 " +
    "105:ISREF/1 109:LOG EXEC CHAR/1 LOWER/1 UPPER/1 PROPER/1 LEFT RIGHT EXACT/2 TRIM/1 REPLACE/4 SUBSTITUTE " +
    "CODE/1 124:FIND CELL ISERR/1 ISTEXT/1 ISNUMBER/1 ISBLANK/1 T/1 N/1 140:DATEVALUE/1 TIMEVALUE/1 SLN/3 SYD/4 " +
    "DDB 148:INDIRECT 150:CALL 162:CLEAN/1 MDETERM/1 MINVERSE/1 MMULT/2 167:IPMT PPMT COUNTA 183:PRODUCT FACT/1 " +
    "GET.CELL GET.WORKSPACE/1 GET.WINDOW GET.DOCUMENT DPRODUCT/3 ISNONTEXT/1 193:STDEVP VARP DSTDEVP/3 DVARP/3 " +
    "TRUNC/1 ISLOGICAL/1 DCOUNTA/3 204:YEN FINDB SEARCHB REPLACEB/4 LEFTB RIGHTB MIDB/3 LENB/1 ROUNDUP/2 " +
    "ROUNDDOWN/2 ASC/1 JIS/1 RANK 219:ADDRESS DAYS360/2 TODAY/0 VDB 225:END.IF/0 227:MEDIAN SUMPRODUCT SINH/1 " +
    "COSH/1 TANH/1 ASINH/1 ACOSH/1 ATANH/1 DGET/3 238:LAST.ERROR/0 244:INFO/1 247:DB 252:FREQUENCY/2 " +
    "257:EVALUATE/1 261:ERROR.TYPE/1 APP.TITLE WINDOW.TITLE SAVE.TOOLBAR ENABLE.TOOL/3 PRESS.TOOL/3 REGISTER.ID " +
    "GET.WORKBOOK AVEDEV BETADIST GAMMALN/1 BETAINV BINOMDIST/4 CHIDIST/2 CHIINV/2 COMBIN/2 CONFIDENCE/3 " +
    "CRITBINOM/3 EVEN/1 EXPONDIST/3 FDIST/3 FINV/3 FISHER/1 FISHERINV/1 FLOOR/2 GAMMADIST/4 GAMMAINV/3 CEILING/2 " +
    "HYPGEOMDIST/4 LOGNORMDIST/3 LOGINV/3 NEGBINOMDIST/3 NORMDIST/4 NORMSDIST/1 NORMINV/3 NORMSINV/1 " +
    "STANDARDIZE/3 ODD/1 PERMUT/2 POISSON/3 TDIST/3 WEIBULL/4 SUMXMY2/2 SUMX2MY2/2 SUMX2PY2/2 CHITEST/2 CORREL/2 " +
    "COVAR/2 FORECAST/3 FTEST/2 INTERCEPT/2 PEARSON/2 RSQ/2 STEYX/2 SLOPE/2 TTEST/4 PROB DEVSQ GEOMEAN HARMEAN " +
    "SUMSQ KURT SKEW ZTEST LARGE/2 SMALL/2 QUARTILE/2 PERCENTILE/2 PERCENTRANK MODE TRIMMEAN/2 TINV/2 " +
    "336:CONCATENATE POWER/2 342:RADIANS/1 DEGREES/1 SUBTOTAL SUMIF COUNTIF/2 COUNTBLANK/1 350:ISPMT/4 DATEDIF/3 " +
    "DATESTRING/1 NUMBERSTRING/2 ROMAN 358:GETPIVOTDATA HYPERLINK PHONETIC/1 AVERAGEA MAXA MINA STDEVPA VARPA " +
    "STDEVA VARA 480:IFERROR/2 COUNTIFS SUMIFS AVERAGEIF AVERAGEIFS";
  const FUNCTIONS = new Map();
  let next = 0;
  for (const word of LIST.split(" ")) {
    const [, place, name, count] = /^(?:(\d+):)?([^/]+)(?:\/(\d+))?$/.exec(word);
    if (place) next = Number(place);
    FUNCTIONS.set(next, { name, count: count === undefined ? null : Number(count) });
    next += 1;
  }

  const OPERATORS = { 3: "+", 4: "-", 5: "*", 6: "/", 7: "^", 8: "&", 9: "<", 10: "<=", 11: "=", 12: ">=", 13: ">", 14: "<>", 15: " ", 16: ",", 17: ":" };
  const ERRORS = { 0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A" };

  function columnName(index) {
    let name = "";
    for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26))
      name = String.fromCharCode(65 + ((value - 1) % 26)) + name;
    return name;
  }

  const wrap = (value, size) => ((value % size) + size) % size;

  /**
   * The text of the tokens in `data` from `at` on, `length` bytes long, or null when
   * something in them is not known. `wide` is for XLSB, whose numbers are longer.
   * `origin` is the cell that relative references count from. `sheetOf` and `nameOf`
   * give the names behind the numbers of sheets and defined names.
   */
  function read(data, at, length, { wide = false, origin = { r: 0, c: 0 }, sheetOf, nameOf } = {}) {
    try {
      return tokens(data, at, length, { wide, origin, sheetOf, nameOf });
    } catch {
      return null;
    }
  }

  function tokens(data, start, length, { wide, origin, sheetOf, nameOf }) {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const end = start + length;
    if (!length || end > data.length) return null;
    let at = start;
    const stack = [];
    const byte = () => view.getUint8(at++);
    const word = () => (at += 2, view.getUint16(at - 2, true));
    const long = () => (at += 4, view.getUint32(at - 4, true));
    const stop = () => {
      throw new Error("The formula has an unknown part.");
    };
    const pop = () => (stack.length ? stack.pop() : stop());
    const row = () => (wide ? long() : word());

    // The two highest bits of a column say whether the column and the row move.
    function cell(line, field, relative) {
      const [colMoves, rowMoves] = [field & 0x4000, field & 0x8000];
      let [r, c] = [line, wide ? field & 0x3fff : field & 0xff];
      if (relative) {
        if (rowMoves) r = wrap(origin.r + (wide ? (r << 12) >> 12 : (r << 16) >> 16), LAST_ROW);
        if (colMoves) c = wrap(origin.c + (wide ? (c << 18) >> 18 : (c << 24) >> 24), LAST_COL);
      }
      return `${colMoves ? "" : "$"}${columnName(c)}${rowMoves ? "" : "$"}${r + 1}`;
    }
    function single(relative) {
      const line = row();
      return cell(line, word(), relative);
    }
    function area(relative) {
      const [top, bottom] = [row(), row()];
      const [left, right] = [word(), word()];
      // A whole column keeps its shape in the larger sheets of today.
      const last = !wide && top === 0 && bottom === 0xffff && !(right & 0x8000) ? LAST_ROW - 1 : bottom;
      return `${cell(top, left, relative)}:${cell(last, right, relative)}`;
    }
    function sheet() {
      const name = sheetOf?.(word());
      return name == null ? stop() : `'${name.replaceAll("'", "''")}'!`;
    }
    function call(name, count) {
      if (stack.length < count) stop();
      stack.push(`${name}(${stack.splice(stack.length - count, count).join(",")})`);
    }

    while (at < end) {
      const token = byte();
      const kind = token < 0x20 ? token : (token & 0x1f) | 0x20;
      if (OPERATORS[token]) {
        const right = pop();
        stack.push(pop() + OPERATORS[token] + right);
        continue;
      }
      switch (kind) {
        case 0x12: stack.push(`+${pop()}`); break;
        case 0x13: stack.push(`-${pop()}`); break;
        case 0x14: stack.push(`${pop()}%`); break;
        case 0x15: stack.push(`(${pop()})`); break;
        case 0x16: stack.push(""); break;
        case 0x17: {
          const count = wide ? word() : byte();
          const step = wide || byte() & 1 ? 2 : 1;
          let text = "";
          for (let index = 0; index < count; index += 1) text += String.fromCharCode(step === 2 ? word() : byte());
          stack.push(`"${text.replaceAll('"', '""')}"`);
          break;
        }
        case 0x19: {
          const flags = byte();
          const size = word();
          // The jump table of CHOOSE.
          if (flags & 0x04) at += (size + 1) * 2;
          if (flags & 0x10) call("SUM", 1);
          break;
        }
        case 0x1c: stack.push(ERRORS[byte()] || stop()); break;
        case 0x1d: stack.push(byte() ? "TRUE" : "FALSE"); break;
        case 0x1e: stack.push(String(word())); break;
        case 0x1f: {
          const value = view.getFloat64(at, true);
          at += 8;
          stack.push(Number.isFinite(value) ? String(value) : stop());
          break;
        }
        case 0x21: {
          const known = FUNCTIONS.get(word());
          if (known?.count == null) stop();
          call(known.name, known.count);
          break;
        }
        case 0x22: {
          const count = byte() & 0x7f;
          const number = word() & 0x7fff;
          if (number === 0xff) {
            // A newer function: its name is the first argument.
            if (stack.length < count || !count) stop();
            const [name, ...values] = stack.splice(stack.length - count, count);
            if (!/^[\w.]+$/.test(name)) stop();
            stack.push(`${name}(${values.join(",")})`);
          } else call(FUNCTIONS.get(number)?.name || stop(), count);
          break;
        }
        case 0x23: {
          const name = nameOf?.(wide ? long() : word());
          if (!wide) at += 2;
          stack.push(name || stop());
          break;
        }
        case 0x24: stack.push(single(false)); break;
        case 0x25: stack.push(area(false)); break;
        // A note on how the next reference was worked out.
        case 0x26: at += 6; break;
        case 0x29: at += 2; break;
        case 0x2a: at += wide ? 6 : 4; stack.push("#REF!"); break;
        case 0x2b: at += wide ? 12 : 8; stack.push("#REF!"); break;
        case 0x2c: stack.push(single(true)); break;
        case 0x2d: stack.push(area(true)); break;
        case 0x3a: stack.push(sheet() + single(false)); break;
        case 0x3b: stack.push(sheet() + area(false)); break;
        default: stop();
      }
    }
    return stack.length === 1 && at === end ? stack[0] : null;
  }

  return { read };
});
