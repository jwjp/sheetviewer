// The look of Excel tables: the styles that every Excel has built in, and which part of a
// style falls on which cell. cell-styles.js reads the tables and the styles of a workbook.
// Loaded as a classic script in the browser and as CommonJS from node:test.
//
// A style maps parts to { style, across, down }: the formatting of a cell, whose borders are
// those at the edge of the part, and the borders between its rows (across) and columns (down).
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.TableStyles = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  // Used where a workbook has no theme.
  const OFFICE = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

  function tinted(hex, tint) {
    return `#${[0, 2, 4].map((at) => {
      const value = parseInt(hex.slice(at, at + 2), 16);
      return Math.round(tint < 0 ? value * (1 + tint) : value + (255 - value) * tint).toString(16).padStart(2, "0");
    }).join("")}`;
  }

  const fill = (color) => ({ backgroundColor: color, backgroundPattern: "none" });
  const BOLD = { fontWeight: "700" };
  const box = (line) => ({ borderTop: line, borderBottom: line, borderLeft: line, borderRight: line });

  /** One of the built-in styles, such as TableStyleMedium2, in the colors of the workbook. */
  function builtIn(name, theme = []) {
    const [, family, digits] = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name || "") || [];
    const number = Number(digits);
    if (!number || number > { Light: 21, Medium: 28, Dark: 11 }[family]) return null;
    const themed = (index) => theme[index] || OFFICE[index];
    const [white, black] = [`#${themed(0)}`, `#${themed(1)}`];
    // Every row of the gallery starts with black and goes on with the six accents.
    const place = (number - 1) % 7;
    const plain = place === 0;
    const base = themed(plain ? 1 : place + 3);
    const main = `#${base}`;
    const shade = (light, gray) => (plain ? tinted(themed(0), gray) : tinted(base, light));
    const [pale, middle] = [shade(0.8, -0.15), shade(0.6, -0.35)];
    const thin = `1px solid ${main}`;
    const heading = { ...fill(main), ...BOLD, color: white };
    const group = Math.floor((number - 1) / 7);
    const ends = { firstColumn: { style: BOLD }, lastColumn: { style: BOLD } };
    const doubled = { style: { ...BOLD, borderTop: `3px double ${main}` } };

    if (family === "Light") {
      if (group === 0) return {
        wholeTable: { style: { color: plain ? black : tinted(base, -0.25), borderTop: thin, borderBottom: thin } },
        headerRow: { style: { ...BOLD, borderBottom: thin } }, totalRow: { style: { ...BOLD, borderTop: thin } },
        firstRowStripe: { style: fill(pale) }, firstColumnStripe: { style: fill(pale) }, ...ends,
      };
      if (group === 1) return {
        wholeTable: { style: box(thin) }, headerRow: { style: heading }, totalRow: doubled,
        firstRowStripe: { style: { borderTop: thin, borderBottom: thin } }, firstColumnStripe: { style: { borderLeft: thin, borderRight: thin } }, ...ends,
      };
      return {
        wholeTable: { style: box(thin), across: thin, down: thin }, headerRow: { style: { ...BOLD, borderBottom: `2px solid ${main}` } }, totalRow: doubled,
        firstRowStripe: { style: fill(pale) }, firstColumnStripe: { style: fill(pale) }, ...ends,
      };
    }

    if (family === "Medium") {
      const soft = `1px solid ${plain ? black : tinted(base, 0.4)}`;
      const stripes = (color) => ({ firstRowStripe: { style: fill(color) }, firstColumnStripe: { style: fill(color) } });
      if (group === 0) return { wholeTable: { style: box(soft), across: soft }, headerRow: { style: heading }, totalRow: doubled, ...stripes(pale), ...ends };
      if (group === 1) {
        const gap = `1px solid ${white}`;
        return {
          wholeTable: { style: fill(pale), across: gap, down: gap }, headerRow: { style: { ...heading, borderBottom: `3px solid ${white}` }, down: gap },
          totalRow: { style: { ...heading, borderTop: `3px solid ${white}` }, down: gap }, ...stripes(middle),
          firstColumn: { style: heading, across: gap }, lastColumn: { style: heading, across: gap },
        };
      }
      if (group === 2) {
        const strong = `2px solid ${black}`;
        return {
          wholeTable: { style: { borderTop: strong, borderBottom: strong } }, headerRow: { style: { ...heading, borderBottom: strong } },
          totalRow: { style: { borderTop: `3px double ${black}` } }, ...stripes(tinted(themed(0), -0.15)),
          firstColumn: { style: heading }, lastColumn: { style: heading },
        };
      }
      return {
        wholeTable: { style: { ...fill(pale), ...box(soft) }, across: soft, down: soft }, headerRow: { style: { ...BOLD, ...fill(shade(0.9, -0.05)) } },
        totalRow: { style: { ...BOLD, ...fill(white), borderTop: `2px solid ${black}` } }, ...stripes(middle), ...ends,
      };
    }

    if (group === 0) {
      const edge = `2px solid ${white}`;
      const [body, dark, darkest] = plain ? [tinted(base, 0.45), tinted(base, 0.25), tinted(base, 0.15)] : [main, tinted(base, -0.25), tinted(base, -0.5)];
      return {
        wholeTable: { style: { ...fill(body), color: white } }, headerRow: { style: { ...fill(black), ...BOLD, color: white, borderBottom: edge } },
        totalRow: { style: { ...fill(darkest), ...BOLD, color: white, borderTop: edge } },
        firstRowStripe: { style: fill(dark) }, firstColumnStripe: { style: fill(dark) },
        firstColumn: { style: { ...fill(dark), ...BOLD, borderRight: edge } }, lastColumn: { style: { ...fill(dark), ...BOLD, borderLeft: edge } },
      };
    }
    // The last four use two accents each.
    const [first, second] = number === 8 ? [themed(1), themed(1)] : [themed(number * 2 - 14), themed(number * 2 - 13)];
    const light = (tint, gray) => (number === 8 ? tinted(themed(0), gray) : tinted(first, tint));
    return {
      wholeTable: { style: fill(light(0.8, -0.15)) }, headerRow: { style: { ...fill(`#${second}`), color: white } },
      totalRow: { style: { ...BOLD, borderTop: `3px double ${black}` } },
      firstRowStripe: { style: fill(light(0.6, -0.35)) }, firstColumnStripe: { style: fill(light(0.6, -0.35)) }, ...ends,
    };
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
  function at(table, r, c) {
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
      const { second, from, to } = bandOf(r, top, bottom, [look.firstRowStripe?.size || 1, look.secondRowStripe?.size || 1]);
      add(found, second ? look.secondRowStripe : look.firstRowStripe, { r1: from, r2: to, c1, c2 }, r, c);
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

  return { builtIn, at, under };
});
