// The look of Excel tables: the styles that every Excel has built in, and which part of a
// style falls on which cell. cell-styles.js reads the tables and the styles of a workbook.
// Loaded as a classic script in the browser and as CommonJS from node:test.
//
// A style maps parts to { style, across, down }: the formatting of a cell, whose borders are
// those at the edge of the part, and the borders between its rows (across) and columns (down).
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(node ? require("./legacy-styles.js") : root.LegacyStyles);
  if (node) module.exports = api;
  else root.TableStyles = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (LegacyStyles) {
  "use strict";

  // Used where a workbook has no theme.
  const OFFICE = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

  // The styles as the Office Open XML standard (ECMA-376) defines them. Every row of the gallery
  // has one in black, and then one for each accent, which is written here as A and the next one
  // as B. A part is a list of words: b is bold, c the color of the text, f the fill, and
  // t, m, l, r, h, and v the lines at the top, bottom, left, right, and between rows and columns.
  // A color is its number in the theme and a tint. Lines are thin (1), medium (2), thick (3), or double (4).
  const STRIPES = (fill) => ({ firstRowStripe: `f${fill}`, firstColumnStripe: `f${fill}` });
  const ENDS = (look) => ({ firstColumn: look, lastColumn: look });
  const GALLERY = {
    Light: [
      [
        { wholeTable: "c1 t1:1 m1:1", headerRow: "b c1 m1:1", totalRow: "b c1 t1:1", ...ENDS("b c1"), ...STRIPES("0-0.15") },
        { wholeTable: "cA-0.25 t1:A m1:A", headerRow: "b cA-0.25 m1:A", totalRow: "b cA-0.25 t1:A", ...ENDS("b cA-0.25"), ...STRIPES("A+0.8") },
      ],
      ["1", "A"].map((ink) => ({
        wholeTable: `c1 l1:${ink} r1:${ink} t1:${ink} m1:${ink}`, headerRow: `b c0 f${ink}`, totalRow: `b c1 t4:${ink}`, ...ENDS("b c1"),
        firstRowStripe: `t1:${ink}`, secondRowStripe: `t1:${ink}`, firstColumnStripe: `l1:${ink}`, secondColumnStripe: `l1:${ink}`,
      })),
      [["1", "0-0.15"], ["A", "A+0.8"]].map(([ink, stripe]) => ({
        wholeTable: `c1 l1:${ink} r1:${ink} t1:${ink} m1:${ink} v1:${ink} h1:${ink}`, headerRow: `b c1 m2:${ink}`, totalRow: `b c1 t4:${ink}`,
        ...ENDS("b c1"), ...STRIPES(stripe),
      })),
    ],
    Medium: [
      [["1", "1", "0-0.15"], ["A", "A+0.4", "A+0.8"]].map(([ink, line, stripe]) => ({
        wholeTable: `c1 l1:${line} r1:${line} t1:${line} m1:${line} h1:${line}`, headerRow: `b c0 f${ink}`, totalRow: `b c1 t4:${ink}`,
        ...ENDS("b c1"), ...STRIPES(stripe),
      })),
      [["1", "0-0.15", "0-0.35"], ["A", "A+0.8", "A+0.6"]].map(([ink, fill, stripe]) => ({
        wholeTable: `c1 f${fill} v1:0 h1:0`, headerRow: `b c0 f${ink} m3:0`, totalRow: `b c0 f${ink} t3:0`, ...ENDS(`b c0 f${ink}`), ...STRIPES(stripe),
      })),
      [["1", " l1:1 r1:1 v1:1 h1:1"], ["A", ""]].map(([ink, lines]) => ({
        wholeTable: `c1 t2:1 m2:1${lines}`, headerRow: `b c0 f${ink} m2:1`, totalRow: "t4:1", ...ENDS(`b c0 f${ink}`), ...STRIPES("0-0.15"),
      })),
      [["1", "1", "0-0.15", "0-0.35"], ["A", "A+0.4", "A+0.8", "A+0.6"]].map(([ink, line, fill, stripe]) => ({
        wholeTable: `c1 f${fill} l1:${line} r1:${line} t1:${line} m1:${line} v1:${line} h1:${line}`, headerRow: "b c1", totalRow: `b c1 t2:${ink}`,
        ...ENDS("b c1"), ...STRIPES(stripe),
      })),
    ],
    Dark: [
      [["1+0.45", "1+0.15", "1+0.25"], ["A", "A-0.5", "A-0.25"]].map(([fill, total, stripe]) => ({
        wholeTable: `c0 f${fill}`, headerRow: "b c0 f1 m2:0", totalRow: `b c0 f${total} t2:0`,
        firstColumn: `b c0 f${stripe} r2:0`, lastColumn: `b c0 f${stripe} l2:0`, ...STRIPES(stripe),
      })),
      // These use two accents each.
      [["1", "0-0.15", "0-0.35"], ["B", "A+0.8", "A+0.6"]].map(([ink, fill, stripe]) => ({
        wholeTable: `f${fill}`, headerRow: `c0 f${ink}`, totalRow: "b c1 t4:1", ...ENDS("b c1"), ...STRIPES(stripe),
      })),
    ],
  };
  const LINES = [null, "1px solid", "2px solid", "3px solid", "3px double"];
  const SIDES = { t: "borderTop", m: "borderBottom", l: "borderLeft", r: "borderRight" };

  /** One of the built-in styles, such as TableStyleMedium2, in the colors of the workbook. */
  function builtIn(name, theme = []) {
    const [, family, digits] = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name || "") || [];
    const number = Number(digits);
    if (!number || number > { Light: 21, Medium: 28, Dark: 11 }[family]) return null;
    const group = Math.floor((number - 1) / 7);
    const place = (number - 1) % 7;
    const accent = family === "Dark" && group ? place * 2 + 2 : place + 3;
    const colorOf = (text) => {
      const [, base, tint] = /^(\d|A|B)([+-][\d.]+)?$/.exec(text);
      const index = base === "A" ? accent : base === "B" ? accent + 1 : Number(base);
      return LegacyStyles.tinted(`#${theme[index] || OFFICE[index]}`.toLowerCase(), Number(tint) || 0);
    };
    return Object.fromEntries(Object.entries(GALLERY[family][group][place ? 1 : 0]).map(([part, words]) => {
      const found = { style: {}, across: "", down: "" };
      for (const word of words.split(" ")) {
        const [kind, rest] = [word[0], word.slice(1)];
        if (kind === "b") found.style.fontWeight = "700";
        else if (kind === "c") found.style.color = colorOf(rest);
        else if (kind === "f") Object.assign(found.style, { backgroundColor: colorOf(rest), backgroundPattern: "none" });
        else {
          const line = `${LINES[Number(rest[0])]} ${colorOf(rest.slice(2))}`;
          if (kind === "h") found.across = line;
          else if (kind === "v") found.down = line;
          else found.style[SIDES[kind]] = line;
        }
      }
      return [part, found];
    }));
  }

  function add(target, part, area, r, c) {
    if (!part) return;
    const { borderTop, borderBottom, borderLeft, borderRight, ...rest } = part.style;
    Object.assign(target, rest);
    const set = (name, line) => {
      if (line) target[name] = line;
    };
    set("borderTop", r === area.r1 ? borderTop : part.across);
    set("borderBottom", r === area.r2 ? borderBottom : part.across);
    set("borderLeft", c === area.c1 ? borderLeft : part.down);
    set("borderRight", c === area.c2 ? borderRight : part.down);
  }

  /** The band that a row or column is in: which of the two kinds, and where it starts and ends. */
  /** How many rows are hidden before every row in the body of a table, for `at`. Null when none is. */
  function skippedRows(table, isHidden) {
    const top = table.r1 + table.header;
    const counts = new Uint32Array(Math.max(0, table.r2 - table.totals - top + 1));
    let count = 0;
    for (let index = 0; index < counts.length; index += 1) {
      counts[index] = count;
      if (isHidden(top + index)) count += 1;
    }
    return count ? counts : null;
  }

  function bandOf(index, first, last, sizes) {
    const [one, two] = sizes;
    const start = index - first;
    const inside = start % (one + two);
    const second = inside >= one;
    const from = index - (second ? inside - one : inside);
    return { second, from, to: Math.min(last, from + (second ? two : one) - 1) };
  }

  /**
   * What a table gives to one of its cells, or null outside of it. A table has the area r1, c1,
   * r2, c2 counted from 0, the numbers of header and total rows, the marks firstColumn,
   * lastColumn, rowStripes, and columnStripes, and a look.
   */
  function at(table, r, c, skipped = null) {
    if (r < table.r1 || r > table.r2 || c < table.c1 || c > table.c2) return null;
    const { look, r1, c1, r2, c2 } = table;
    const top = r1 + table.header;
    const bottom = r2 - table.totals;
    const found = {};
    add(found, look.wholeTable, table, r, c);
    const inBody = r >= top && r <= bottom;
    if (inBody && table.columnStripes) {
      const { second, from, to } = bandOf(c, c1, c2, [look.firstColumnStripe?.size || 1, look.secondColumnStripe?.size || 1]);
      add(found, second ? look.secondColumnStripe : look.firstColumnStripe, { r1: top, r2: bottom, c1: from, c2: to }, r, c);
    }
    if (inBody && table.rowStripes) {
      // Only the rows that show count, so the stripes still take turns in a filtered table.
      const [row, last] = [r - (skipped?.[r - top] || 0), bottom - (skipped?.[bottom - top] || 0)];
      const { second, from, to } = bandOf(row, top, last, [look.firstRowStripe?.size || 1, look.secondRowStripe?.size || 1]);
      add(found, second ? look.secondRowStripe : look.firstRowStripe, { r1: from, r2: to, c1, c2 }, row, c);
    }
    if (table.lastColumn && c === c2) add(found, look.lastColumn, { r1, r2, c1: c2, c2 }, r, c);
    if (table.firstColumn && c === c1) add(found, look.firstColumn, { r1, r2, c1, c2: c1 }, r, c);
    if (r < top) add(found, look.headerRow, { r1, r2: top - 1, c1, c2 }, r, c);
    if (r > bottom) add(found, look.totalRow, { r1: bottom + 1, r2, c1, c2 }, r, c);
    return found;
  }

  /**
   * The formatting of a cell in a table. What the cell sets itself wins, but not what it only
   * has because every cell of the workbook has it.
   */
  function under(own, usual, table) {
    const style = { ...usual, ...table };
    for (const [name, value] of Object.entries(own || {})) if (value !== usual?.[name] || !(name in table)) style[name] = value;
    return style;
  }

  return { builtIn, at, under, skippedRows };
});
