// Cell formatting of XLS and ODS files, in the form that cell-styles.js gives for XLSX.
// XLS comes from the FONT, XF, and cell records of BIFF8. ODS comes from the package XML.
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.LegacyStyles = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const MAX_COLS = 1024;
  const MAX_CELLS = 1000000;
  // Formatting can go on far below the last value. The grid shows only a little of that.
  const EXTRA_ROWS = 30;
  const EXTRA_COLS = 12;
  const SIDES = ["Left", "Right", "Top", "Bottom"];

  function columnName(index) {
    let name = "";
    for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26))
      name = String.fromCharCode(65 + ((value - 1) % 26)) + name;
    return name;
  }

  const hex = (red, green, blue) => `#${[red, green, blue].map((part) => part.toString(16).padStart(2, "0")).join("")}`;

  // ---- XLS ----

  // The colors that a file uses when it has no palette of its own, from index 8.
  const PALETTE = (
    "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 " +
    "9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF " +
    "00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 " +
    "003366 339966 003300 333300 993300 993366 333399 333333").toLowerCase().split(" ").map((value) => `#${value}`);
  const LINES = [null, "1px solid", "2px solid", "1px dashed", "1px dotted", "3px solid", "3px double", "1px dotted",
    "2px dashed", "1px dashed", "2px dashed", "1px dashed", "2px dashed", "2px dashed"];
  const PATTERNS = [
    null, null,
    (ink) => `repeating-linear-gradient(45deg, ${ink} 0 2px, transparent 2px 5px)`,
    (ink) => `repeating-linear-gradient(45deg, ${ink} 0 3px, transparent 3px 5px)`,
    (ink) => `repeating-linear-gradient(45deg, ${ink} 0 1px, transparent 1px 4px)`,
    (ink) => `repeating-linear-gradient(0deg, ${ink} 0 3px, transparent 3px 7px)`,
    (ink) => `repeating-linear-gradient(90deg, ${ink} 0 3px, transparent 3px 7px)`,
    (ink) => `repeating-linear-gradient(45deg, ${ink} 0 3px, transparent 3px 7px)`,
    (ink) => `repeating-linear-gradient(-45deg, ${ink} 0 3px, transparent 3px 7px)`,
  ];
  const pattern = (kind, ink) => (PATTERNS[kind] || lightPattern)(ink);
  const lightPattern = (ink) => `repeating-linear-gradient(45deg, ${ink} 0 1px, transparent 1px 6px)`;

  // The colors of the Office theme, which a file of Excel 2007 and later names by number.
  const THEME = "ffffff 000000 eeece1 1f497d 4f81bd c0504d 9bbb59 8064a2 4bacc6 f79646 0000ff 800080".split(" ").map((value) => `#${value}`);

  /**
   * A color such as "#4472c4" made lighter (above 0) or darker (below 0). Excel goes through hue,
   * lightness, and saturation as Windows counts them, in whole numbers up to 240.
   */
  function tinted(color, tint) {
    if (!tint) return color;
    const parts = [1, 3, 5].map((start) => parseInt(color.slice(start, start + 2), 16));
    const [low, high] = [Math.min(...parts), Math.max(...parts)];
    const [sum, span] = [high + low, high - low];
    const light = Math.floor((sum * 240 + 255) / 510);
    let [hue, strength] = [160, 0];
    if (span) {
      strength = light <= 120 ? Math.floor((span * 240 + sum / 2) / sum) : Math.floor((span * 240 + (510 - sum) / 2) / (510 - sum));
      const [red, green, blue] = parts.map((part) => Math.floor(((high - part) * 40 + span / 2) / span));
      hue = parts[0] === high ? blue - green : parts[1] === high ? 80 + red - blue : 160 + green - red;
      hue = (hue + 240) % 240;
    }
    const whole = (value) => Math.floor(value + 0.000001);
    const target = Math.max(0, Math.min(240, tint < 0 ? whole(light * (1 + tint)) : whole(light * (1 - tint)) + 240 - whole(240 * (1 - tint))));
    if (!span) return hex(...parts.map(() => Math.floor((target * 255 + 120) / 240)));
    const top = target <= 120 ? Math.floor((target * (240 + strength) + 120) / 240) : target + strength - Math.floor((target * strength + 120) / 240);
    const bottom = 2 * target - top;
    const part = (at) => {
      const place = (at + 240) % 240;
      if (place < 40) return bottom + Math.floor(((top - bottom) * place + 20) / 40);
      if (place < 120) return top;
      return place < 160 ? bottom + Math.floor(((top - bottom) * (160 - place) + 20) / 40) : bottom;
    };
    return hex(...[hue + 80, hue, hue - 80].map((at) => Math.max(0, Math.min(255, Math.floor((part(at) * 255 + 120) / 240)))));
  }

  /** A color that is stored as a number in a palette (1), as red, green, and blue (2), or by its place in the theme (3). */
  function exactColor(type, value, tint, colorOf) {
    if (type === 1) return colorOf(value);
    const base = type === 2 ? hex(value & 255, (value >>> 8) & 255, (value >>> 16) & 255) : type === 3 ? THEME[value] : null;
    return base ? tinted(base, tint) : null;
  }

  // Records that start with a row, a column, and the format of one cell.
  const SINGLE = new Set([0x0006, 0x0201, 0x0203, 0x0204, 0x0205, 0x00d6, 0x00fd, 0x027e]);

  function readFont(view, at, length) {
    if (length < 16) return {};
    const grbit = view.getUint16(at + 2, true);
    const size = view.getUint16(at, true) / 20;
    const count = view.getUint8(at + 14);
    const wide = view.getUint8(at + 15) & 1;
    let name = "";
    for (let index = 0; index < count && 16 + (index + 1) * (wide + 1) <= length; index += 1)
      name += String.fromCharCode(wide ? view.getUint16(at + 16 + index * 2, true) : view.getUint8(at + 16 + index));
    const style = {};
    if (name) style.fontFamily = name;
    if (size >= 6 && size <= 72) style.fontSize = `${size}pt`;
    if (view.getUint16(at + 6, true) >= 600) style.fontWeight = "700";
    if (grbit & 2) style.fontStyle = "italic";
    const lines = [view.getUint8(at + 10) && "underline", grbit & 8 && "line-through"].filter(Boolean);
    if (lines.length) style.textDecoration = lines.join(" ");
    const script = view.getUint16(at + 8, true);
    if (script === 1 || script === 2) Object.assign(style, { verticalAlign: script === 1 ? "super" : "sub", fontSize: "0.8em" });
    return { style, color: view.getUint16(at + 4, true) };
  }

  function readFormat(view, at, fonts, colorOf) {
    const font = view.getUint16(at, true);
    // There is no font with the number 4.
    const { style: own, color } = fonts[font > 4 ? font - 1 : font] || {};
    const style = { ...own };
    const ink = colorOf(color);
    if (ink) style.color = ink;

    const align = view.getUint8(at + 6);
    const horizontal = [null, "left", "center", "right", "left", "justify", "center"][align & 7];
    if (horizontal) style.textAlign = horizontal;
    const vertical = ["start", "center", "end"][(align >> 4) & 7];
    if (vertical) style.alignContent = vertical;
    if (align & 8) Object.assign(style, { whiteSpace: "pre-wrap", overflowWrap: "anywhere" });
    const turn = view.getUint8(at + 7);
    if (turn >= 1 && turn <= 180) style.rotation = turn <= 90 ? -turn : turn - 90;
    if (turn === 255) style.writingMode = "vertical-rl";
    const more = view.getUint8(at + 8);
    if (more & 15) style[horizontal === "right" ? "paddingRight" : "paddingLeft"] = `${10 + (more & 15) * 12}px`;
    if (more & 16) style.shrinkToFit = true;

    const first = view.getUint32(at + 10, true);
    const second = view.getUint32(at + 14, true);
    const colors = [(first >>> 16) & 127, (first >>> 23) & 127, second & 127, (second >>> 7) & 127];
    SIDES.forEach((side, index) => {
      const line = LINES[(first >>> (index * 4)) & 15];
      if (line) style[`border${side}`] = `${line} ${colorOf(colors[index]) || "#000000"}`;
    });
    const kind = second >>> 26;
    const fills = view.getUint16(at + 18, true);
    const front = colorOf(fills & 127);
    if (kind === 1 && front) Object.assign(style, { backgroundColor: front, backgroundPattern: "none" });
    else if (kind > 1) {
      style.backgroundColor = colorOf((fills >> 7) & 127) || "#ffffff";
      style.backgroundPattern = pattern(kind, front || "#000000");
    }
    return style;
  }

  // Colors outside the palette, which Excel 2007 and later store next to the format.
  function readExact(view, at, length, style, colorOf) {
    const count = view.getUint16(at + 18, true);
    const end = at + length;
    let cursor = at + 20;
    for (let index = 0; index < count && cursor + 4 <= end; index += 1) {
      const kind = view.getUint16(cursor, true);
      const size = view.getUint16(cursor + 2, true);
      if (size < 4 || cursor + size > end) return;
      const type = size >= 20 ? view.getUint16(cursor + 4, true) : 0;
      const value = type === 2 || type === 3
        ? exactColor(type, view.getUint32(cursor + 8, true), view.getInt16(cursor + 6, true) / 32767, colorOf) : null;
      if (value) {
        const side = { 7: "Top", 8: "Bottom", 9: "Left", 10: "Right" }[kind];
        if (kind === 4 && style.backgroundPattern === "none") style.backgroundColor = value;
        else if (kind === 13) style.color = value;
        else if (side && style[`border${side}`]) style[`border${side}`] = style[`border${side}`].replace(/#\w+$/, value);
      }
      cursor += size;
    }
  }

  /** Names that formulas give by number: those of sheets and those that the reader of a file defined. */
  function biffNames(view) {
    const sheets = [];
    const names = [];
    const books = [];
    const links = [];
    return {
      add(op, at, length) {
        if (op === 0x0085 && length >= 8) sheets.push(shortText(view, at + 7, view.getUint8(at + 6), length - 8));
        else if (op === 0x01ae && length >= 4) books.push(view.getUint16(at + 2, true) === 0x0401);
        else if (op === 0x0017 && length >= 2) {
          const count = Math.min(view.getUint16(at, true), Math.floor((length - 2) / 6));
          for (let index = 0; index < count; index += 1)
            links.push([0, 2, 4].map((part) => view.getUint16(at + 2 + index * 6 + part, true)));
        } else if (op === 0x0018 && length >= 15) {
          const builtIn = view.getUint16(at, true) & 0x20;
          names.push(builtIn ? null : shortText(view, at + 14, view.getUint8(at + 3), length - 15));
        }
      },
      sheetOf(number) {
        const [book, first, last] = links[number] || [];
        return books[book] && first === last ? sheets[first] : null;
      },
      nameOf: (number) => names[number - 1],
    };
  }

  /** Letters after a byte that says whether they take one byte or two. */
  function shortText(view, at, count, room) {
    const wide = room >= 0 && count ? view.getUint8(at) & 1 : 0;
    let text = "";
    for (let index = 0; index < count && (index + 1) * (wide + 1) <= room; index += 1)
      text += String.fromCharCode(wide ? view.getUint16(at + 1 + index * 2, true) : view.getUint8(at + 1 + index));
    return text;
  }

  /**
   * The formatting of every sheet in a BIFF8 stream, by the place of its first record.
   * `collect` reads the conditional formats and the objects, see xls-rules.js and xls-objects.js.
   */
  function biffStyles(data, collect = {}) {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const fonts = [];
    const formats = [];
    const exact = [];
    const palette = PALETTE.slice();
    const sheets = new Map();
    let styles = null;
    let usual = [];
    let sheet = null;
    let depth = 0;
    const named = biffNames(view);
    let rules = null;
    let objects = null;
    const drawings = [];
    let drawing = false;
    const collected = [];
    const colorOf = (index) => (index < 8 ? PALETTE[index] : index === 65 ? "#ffffff" : palette[index - 8]) || null;
    // A font in the form that the text of a shape needs.
    const fontOf = (index) => {
      const { style = {}, color } = fonts[index > 4 ? index - 1 : index] || {};
      return { size: parseFloat(style.fontSize) || 0, bold: style.fontWeight === "700", color: (color < 64 && colorOf(color)) || "" };
    };
    const finish = () => {
      styles = formats.map((at) => readFormat(view, at, fonts, colorOf));
      for (const [at, length] of exact) {
        const style = styles[view.getUint16(at + 14, true)];
        if (style) readExact(view, at, length, style, colorOf);
      }
      const base = JSON.stringify(styles[15]);
      usual = styles.map((style, index) => index === 15 || JSON.stringify(style) === base);
    };
    let cells = 0;
    const put = (row, col, format) => {
      // Formats below 15 belong to named styles. The default, 15, only matters over a row or column.
      if (format < 15 || !styles[format] || cells >= MAX_CELLS) return;
      if (usual[format] && !sheet.columns.length && !sheet.rows.size) return;
      sheet.cells.set(columnName(col) + (row + 1), styles[format]);
      cells += 1;
    };
    for (let offset = 0; offset + 4 <= data.length;) {
      const op = view.getUint16(offset, true);
      const length = view.getUint16(offset + 2, true);
      const at = offset + 4;
      if ((!op && !length) || at + length > data.length) break;
      if (op === 0x0809 && length >= 4) {
        if (!sheets.size && !styles && view.getUint16(at, true) !== 0x0600) return sheets;
        depth += 1;
        const kind = depth === 1 ? view.getUint16(at + 2, true) : 0;
        if (depth > 1) objects?.add(op, at, length);
        else if (kind === 0x0020 || kind === 0x0010) {
          if (!styles) finish();
          sheet = { cells: new Map(), rows: new Map(), columns: [], base: styles[15] || {} };
          sheets.set(offset, sheet);
          rules = kind === 0x0010 ? collect.rules?.(data, view, { ...named, colorOf }) : null;
          if (rules) sheet.rules = rules.rules;
          objects = (kind === 0x0010 ? collect.objects : collect.chart)?.(data, view, { ...named, fontOf, colorOf });
          if (objects) collected.push([sheet, objects]);
        }
      } else if (op === 0x000a) {
        if (depth > 1) objects?.add(op, at, length);
        depth = Math.max(0, depth - 1);
        if (!depth) sheet = objects = null;
      } else if (!sheet) {
        named.add(op, at, length);
        if (op === 0x00eb || (op === 0x003c && drawing)) drawings.push(data.subarray(at, at + length));
        drawing = op === 0x00eb || (op === 0x003c && drawing);
        if (op === 0x0031) fonts.push(readFont(view, at, length));
        else if (op === 0x00e0 && length >= 20) formats.push(at);
        else if (op === 0x087d && length >= 20) exact.push([at, length]);
        else if (op === 0x0092 && length >= 2) {
          const count = Math.min(56, view.getUint16(at, true), Math.floor((length - 2) / 4));
          for (let index = 0; index < count; index += 1) {
            const place = at + 2 + index * 4;
            palette[index] = hex(view.getUint8(place), view.getUint8(place + 1), view.getUint8(place + 2));
          }
        }
      } else if (depth > 1) objects?.add(op, at, length);
      else {
        objects?.add(op, at, length);
        rules?.add(op, at, length);
        if (SINGLE.has(op) && length >= 6) put(view.getUint16(at, true), view.getUint16(at + 2, true), view.getUint16(at + 4, true));
        else if ((op === 0x00be || op === 0x00bd) && length >= 6) {
          const step = op === 0x00be ? 2 : 6;
          const row = view.getUint16(at, true);
          const first = view.getUint16(at + 2, true);
          for (let index = 0; 4 + (index + 1) * step + 2 <= length; index += 1)
            put(row, first + index, view.getUint16(at + 4 + index * step, true));
        } else if (op === 0x0208 && length >= 16 && view.getUint16(at + 12, true) & 0x80) {
          const style = styles[view.getUint16(at + 14, true) & 0x0fff];
          if (style) sheet.rows.set(view.getUint16(at, true), style);
        } else if (op === 0x007d && length >= 8) {
          const style = styles[view.getUint16(at + 6, true)];
          if (style) sheet.columns.push({ first: view.getUint16(at, true), last: view.getUint16(at + 2, true), style });
        }
      }
      offset = at + length;
    }
    const pictures = collected.length ? collect.pictures?.(drawings) || [] : [];
    for (const [target, found] of collected) target.objects = found.finish(pictures);
    sheets.pictures = pictures;
    return sheets;
  }

  // ---- ODS ----

  const UNITS = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, px: 0.75 };

  /** A length such as "2.26cm" in points, or 0. */
  function points(text) {
    const [, value, unit] = /^(-?[\d.]+)(\w+)$/.exec(text || "") || [];
    return Number(value) * UNITS[unit] || 0;
  }

  const solid = (text) => (/^#[0-9a-f]{6}$/i.test(text || "") ? text.toLowerCase() : null);

  function odsBorder(text) {
    const [, width, kind, color] = /^(\S+)\s+(\S+)\s+(#[0-9a-f]{6})$/i.exec((text || "").trim()) || [];
    if (!width || kind === "none" || kind === "hidden") return null;
    if (kind.startsWith("double")) return `3px double ${color}`;
    const line = kind.includes("dash") ? "dashed" : kind.includes("dot") ? "dotted" : "solid";
    const size = points(width);
    return `${size >= 2 ? 3 : size >= 1.2 ? 2 : 1}px ${line} ${color}`;
  }

  const kids = (node) => Array.from(node?.childNodes || []).filter((child) => child.nodeType === 1);

  function readOdsStyle(node, fonts, target) {
    for (const part of kids(node)) {
      const get = (name) => part.getAttribute(name) || "";
      if (part.localName === "table-cell-properties") {
        const fill = get("fo:background-color");
        if (solid(fill)) Object.assign(target, { backgroundColor: solid(fill), backgroundPattern: "none" });
        else if (fill === "transparent") {
          delete target.backgroundColor;
          delete target.backgroundPattern;
        }
        for (const side of SIDES) {
          const text = get(`fo:border-${side.toLowerCase()}`) || get("fo:border");
          if (!text) continue;
          const line = odsBorder(text);
          if (line) target[`border${side}`] = line;
          else delete target[`border${side}`];
        }
        const vertical = { top: "start", middle: "center", bottom: "end" }[get("style:vertical-align")];
        if (vertical) target.alignContent = vertical;
        if (get("fo:wrap-option") === "wrap") Object.assign(target, { whiteSpace: "pre-wrap", overflowWrap: "anywhere" });
        if (get("style:shrink-to-fit") === "true") target.shrinkToFit = true;
        const angle = Math.round(parseFloat(get("style:rotation-angle"))) || 0;
        const turn = angle > 180 ? angle - 360 : angle;
        if (turn && Math.abs(turn) <= 90) target.rotation = -turn;
        if (get("style:direction") === "ttb") target.writingMode = "vertical-rl";
        // The kind of value decides the side, as in a cell without formatting.
        if (get("style:text-align-source") === "value-type") target.byValue = true;
        else if (get("style:text-align-source") === "fix") delete target.byValue;
      } else if (part.localName === "paragraph-properties") {
        const side = { start: "left", left: "left", center: "center", end: "right", right: "right", justify: "justify" }[get("fo:text-align")];
        if (side) target.textAlign = side;
        const indent = points(get("fo:margin-left"));
        if (indent > 0) target.paddingLeft = `${10 + Math.min(240, Math.round(indent / 0.75))}px`;
      } else if (part.localName === "text-properties") {
        const family = get("fo:font-family") || fonts.get(get("style:font-name"));
        if (family) target.fontFamily = family.replace(/^['"]|['"]$/g, "");
        const size = points(get("fo:font-size"));
        if (size >= 6 && size <= 72) target.fontSize = `${size}pt`;
        const weight = get("fo:font-weight");
        if (weight) target.fontWeight = weight === "bold" || Number(weight) >= 600 ? "700" : "400";
        const slant = get("fo:font-style");
        if (slant) target.fontStyle = slant === "normal" ? "normal" : "italic";
        if (solid(get("fo:color"))) target.color = solid(get("fo:color"));
        if (get("style:use-window-font-color") === "true") delete target.color;
        const under = get("style:text-underline-style");
        const through = get("style:text-line-through-style");
        if (under || through) {
          const lines = [under && under !== "none" && "underline", through && through !== "none" && "line-through"].filter(Boolean);
          if (lines.length) target.textDecoration = lines.join(" ");
          else delete target.textDecoration;
        }
      }
    }
  }

  /** Reads styles by name. The automatic ones of content.xml come before those of styles.xml. */
  function odsStyleBook(content, shared) {
    const nodes = new Map();
    const defaults = new Map();
    const fonts = new Map();
    // Conditional formats of LibreOffice use the name that people see.
    const shown = new Map();
    const drawn = new Map();
    for (const doc of [shared, content]) {
      for (const group of kids(doc?.documentElement)) {
        if (group.localName === "font-face-decls") {
          for (const face of kids(group)) fonts.set(face.getAttribute("style:name"), face.getAttribute("svg:font-family") || "");
        } else if (["styles", "automatic-styles"].includes(group.localName)) {
          for (const node of kids(group)) {
            const family = node.getAttribute("style:family");
            if (["gradient", "marker", "hatch", "fill-image"].includes(node.localName)) drawn.set(`${node.localName} ${node.getAttribute("draw:name")}`, node);
            if (node.localName === "default-style") defaults.set(family, node);
            else if (node.localName === "style") {
              nodes.set(`${family} ${node.getAttribute("style:name")}`, node);
              if (node.getAttribute("style:display-name")) shown.set(node.getAttribute("style:display-name"), node.getAttribute("style:name"));
            }
          }
        }
      }
    }
    const done = new Map();
    const chainOf = (family, name) => {
      const chain = [];
      for (let node = nodes.get(`${family} ${name}`); node && !chain.includes(node);
        node = nodes.get(`${family} ${node.getAttribute("style:parent-style-name")}`)) chain.unshift(node);
      if (defaults.has(family)) chain.unshift(defaults.get(family));
      return chain;
    };
    return {
      cell(name) {
        if (!done.has(name)) {
          const style = {};
          for (const node of chainOf("table-cell", name)) readOdsStyle(node, fonts, style);
          if (style.byValue) delete style.textAlign;
          delete style.byValue;
          done.set(name, style);
        }
        return done.get(name);
      },
      /** Only what a style of a conditional format adds, without what every cell has. */
      look(name) {
        const style = {};
        for (const node of chainOf("table-cell", nodes.has(`table-cell ${name}`) ? name : shown.get(name)))
          if (node.localName === "style" && node.getAttribute("style:name") !== "Default") readOdsStyle(node, fonts, style);
        delete style.byValue;
        return style;
      },
      maps: (name) => chainOf("table-cell", name).flatMap((node) => kids(node).filter((child) => child.localName === "map")),
      /** A gradient or the end of a line by its name. */
      drawn: (kind, name) => drawn.get(`${kind} ${name}`) || null,
      property(family, name, property) {
        for (const node of chainOf(family, name).reverse())
          for (const part of kids(node)) if (part.getAttribute(property)) return part.getAttribute(property);
        return "";
      },
    };
  }

  const times = (node, name) => Math.max(1, Math.floor(Number(node.getAttribute(name))) || 1);

  /**
   * The formatting, column widths, and row heights of every table, up to a little past its values.
   * `rulesOf` reads the conditional formats, see ods-parts.js.
   */
  function odsStyles(content, shared, ranges, rulesOf) {
    const book = odsStyleBook(content, shared);
    const body = kids(content?.documentElement).find((node) => node.localName === "body");
    const tables = kids(kids(body).find((node) => node.localName === "spreadsheet")).filter((node) => node.localName === "table");
    let cells = 0;
    return tables.map((table, index) => {
      const lastRow = (ranges[index]?.rows || 0) + EXTRA_ROWS;
      const lastCol = Math.min(MAX_COLS, (ranges[index]?.cols || 0) + EXTRA_COLS);
      const sheet = { cells: new Map(), rows: new Map(), columns: [], base: book.cell("Default"), widths: [], heights: [] };
      let r = 0;
      let c = 0;
      const mapped = new Map();
      const readRow = (row) => {
        const count = Math.min(times(row, "table:number-rows-repeated"), lastRow - r);
        const own = row.getAttribute("table:default-cell-style-name");
        const styleName = row.getAttribute("table:style-name");
        const height = points(book.property("table-row", styleName, "style:row-height"));
        // A height that fits the text of another program matters only when it makes room for more lines.
        const fitted = book.property("table-row", styleName, "style:use-optimal-row-height") === "true";
        const runs = [];
        let col = 0;
        for (const cell of kids(row)) {
          if (cell.localName !== "table-cell" && cell.localName !== "covered-table-cell") continue;
          const span = times(cell, "table:number-columns-repeated");
          const name = cell.getAttribute("table:style-name");
          if (name) {
            runs.push([col, Math.min(lastCol, col + span), book.cell(name)]);
            if (!mapped.has(name)) mapped.set(name, { maps: book.maps(name), ranges: [] });
            const { maps, ranges: under } = mapped.get(name);
            if (maps.length) under.push({ s: { r, c: col }, e: { r: r + count - 1, c: Math.min(lastCol, col + span) - 1 } });
          }
          col += span;
          if (col >= lastCol) break;
        }
        for (let step = 0; step < count; step += 1, r += 1) {
          if (own) sheet.rows.set(r, book.cell(own));
          if (height > (fitted ? 25.5 : 0)) sheet.heights[r] = height;
          for (const [first, end, style] of runs) {
            for (let at = first; at < end && cells < MAX_CELLS; at += 1, cells += 1)
              sheet.cells.set(columnName(at) + (r + 1), style);
          }
        }
      };
      const walk = (node) => {
        for (const child of kids(node)) {
          if (child.localName === "table-row") {
            if (r < lastRow) readRow(child);
          } else if (child.localName === "table-column") {
            const last = c + times(child, "table:number-columns-repeated") - 1;
            const name = child.getAttribute("table:default-cell-style-name");
            if (name) sheet.columns.push({ first: c, last, style: book.cell(name) });
            const width = points(book.property("table-column", child.getAttribute("table:style-name"), "style:column-width"));
            for (let at = c; width && at <= last && at < lastCol; at += 1) sheet.widths[at] = Math.round(width / 0.75);
            c = last + 1;
          } else if (/^table-(header-)?(row|column)(s|-group)$/.test(child.localName)) walk(child);
        }
      };
      walk(table);
      sheet.rules = rulesOf?.(table, book.look, Array.from(mapped.values()).filter((entry) => entry.maps.length)) || [];
      return sheet;
    });
  }

  return { biffStyles, odsStyles, odsStyleBook, exactColor, tinted, pattern, LINES };
});
