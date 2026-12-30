// Pictures, text boxes, and charts of XLS files, as a list for each sheet that
// cell-objects.js turns into something to look at. Shapes are in Office drawing
// records (MS-ODRAW) spread over the records of the workbook, and charts are in
// records of their own (MS-XLS).
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(node ? require("./binary-formula.js") : root.BinaryFormula, node ? require("./shape-view.js") : root.ShapeView);
  if (node) module.exports = api;
  else root.XlsObjects = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (BinaryFormula, ShapeView) {
  "use strict";

  const MAX_POINTS = 1000;
  const viewOf = (data) => new DataView(data.buffer, data.byteOffset, data.byteLength);

  function join(parts) {
    const all = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
    let at = 0;
    for (const part of parts) {
      all.set(part, at);
      at += part.length;
    }
    return all;
  }

  // ---- Drawings ----

  /** Calls `visit` with the kind, instance, and place of each part between two places. */
  function eachPart(view, start, end, visit) {
    for (let at = start; at + 8 <= end;) {
      const length = view.getUint32(at + 4, true);
      const last = Math.min(end, at + 8 + length);
      visit(view.getUint16(at + 2, true), at + 8, last, view.getUint16(at, true) >> 4);
      at = last;
    }
  }

  const TYPES = { 0xf01a: "emf", 0xf01b: "wmf", 0xf01d: "jpeg", 0xf01e: "png", 0xf01f: "bmp", 0xf02a: "jpeg" };

  function readPicture(data, view, kind, start, end, instance) {
    const type = TYPES[kind];
    if (!type) return null;
    // One or two sums of 16 bytes come first, depending on the instance.
    const at = start + (instance & 1 ? 32 : 16);
    if (type !== "emf" && type !== "wmf") return { type, data: data.slice(at + 1, end) };
    const size = view.getUint32(at + 28, true);
    return { type, packed: view.getUint8(at + 32) === 0, data: data.slice(at + 34, Math.min(end, at + 34 + size)) };
  }

  /** The pictures that the shapes of all sheets refer to by number. */
  function readPictures(parts) {
    const data = join(parts);
    const view = viewOf(data);
    const pictures = [];
    eachPart(view, 0, data.length, (kind, start, end) => kind === 0xf000 && eachPart(view, start, end, (inner, from, to) => {
      if (inner !== 0xf001) return;
      eachPart(view, from, to, (entry, first, last, instance) => {
        let picture = null;
        if (entry === 0xf007 && last - first > 36) {
          const name = view.getUint8(first + 33);
          eachPart(view, first + 36 + name, last, (...blip) => {
            try {
              picture ||= readPicture(data, view, ...blip);
            } catch {
              // A picture that ends too early is left out.
            }
          });
        } else if (entry !== 0xf007) picture = readPicture(data, view, entry, first, last, instance);
        pictures.push(picture);
      });
    }));
    return pictures;
  }

  function readProperties(view, start, end, count) {
    const values = new Map();
    for (let index = 0; index < count && start + (index + 1) * 6 <= end; index += 1) {
      const at = start + index * 6;
      values.set(view.getUint16(at, true) & 0x3fff, view.getUint32(at + 2, true));
    }
    return values;
  }

  /** Every shape in a drawing, with the place of the mark that ties an object record to it. */
  function readShapes(data) {
    const view = viewOf(data);
    const shapes = [];
    // `outer` holds the anchor of the group on the sheet, and `area` what its children count in.
    const walk = (start, end, outer) => {
      let group = outer;
      let first = true;
      eachPart(view, start, end, (kind, from, to) => {
        if (kind === 0xf003) walk(from, to, group);
        else if (kind === 0xf002) walk(from, to, null);
        else if (kind === 0xf004) {
          const shape = { properties: new Map(), marks: [] };
          let area = null;
          eachPart(view, from, to, (part, at, last, count) => {
            if (part === 0xf009 && last - at >= 16) area = [0, 4, 8, 12].map((step) => view.getInt32(at + step, true));
            else if (part === 0xf00a && last - at >= 8) {
              const flags = view.getUint32(at + 4, true);
              Object.assign(shape, { deleted: Boolean(flags & 8), kind: ShapeView.NUMBERS[count] || "", flipH: Boolean(flags & 0x40), flipV: Boolean(flags & 0x80) });
            }
            else if (part === 0xf00b || part === 0xf122) for (const [id, value] of readProperties(view, at, last, count)) shape.properties.set(id, value);
            else if (part === 0xf010 && last - at >= 18) {
              const [col, dx, row, dy, toCol, toDx, toRow, toDy] = Array.from({ length: 8 }, (_, index) => view.getUint16(at + 2 + index * 2, true));
              shape.anchor = {
                row, col, colPart: dx / 1024, rowPart: dy / 256, toRow, toCol, toColPart: toDx / 1024, toRowPart: toDy / 256,
              };
            } else if (part === 0xf00f && last - at >= 16) shape.child = [0, 4, 8, 12].map((step) => view.getInt32(at + step, true));
            else if (part === 0xf011 || part === 0xf00d) shape.marks.push(last);
          });
          const own = shape.child && outer?.anchor ? { ...outer.anchor, inner: innerOf(outer, shape.child) } : shape.anchor;
          // The first shape of a group is the group itself.
          if (area && first) {
            group = own ? { anchor: own, area, whole: own.inner } : outer;
            shape.group = true;
          }
          shape.place = own;
          shapes.push(shape);
          first = false;
        }
      });
    };
    walk(0, data.length, null);
    return shapes;
  }

  /** Where a child is inside its group, as parts of the width and height of the outermost group. */
  function innerOf({ area, whole = { x: 0, y: 0, w: 1, h: 1 } }, [left, top, right, bottom]) {
    const [width, height] = [area[2] - area[0] || 1, area[3] - area[1] || 1];
    return {
      x: whole.x + ((left - area[0]) / width) * whole.w,
      y: whole.y + ((top - area[1]) / height) * whole.h,
      w: ((right - left) / width) * whole.w,
      h: ((bottom - top) / height) * whole.h,
    };
  }

  function cropOf(properties) {
    const [top, bottom, left, right] = [0x100, 0x101, 0x102, 0x103].map((id) => ((properties.get(id) || 0) | 0) / 65536);
    return [top, bottom, left, right].some((part) => Math.abs(part) > 0.0005) ? { top, bottom, left, right } : null;
  }

  /** How a shape looks, for shape-view.js, or null when its form is not known. */
  function lookOf({ kind, flipH, flipV, properties }, { colorOf = () => null }) {
    if (!kind) return null;
    const color = (id, usual) => {
      if (!properties.has(id)) return usual;
      const value = properties.get(id);
      if (value >>> 24 === 8) return colorOf(value & 0xffff) || usual;
      return value >>> 24 & 0x10 ? usual : `#${[0, 8, 16].map((shift) => ((value >>> shift) & 255).toString(16).padStart(2, "0")).join("")}`;
    };
    // A switch counts only when the bit that says so is set as well.
    const off = (id, bit) => {
      const flags = properties.get(id) || 0;
      return Boolean(flags & (bit << 16)) && !(flags & bit);
    };
    return {
      kind, flipH, flipV, // Patterns and pictures are drawn as the color behind them.
      fill: off(0x1bf, 0x10) ? "" : [1, 2, 3].includes(properties.get(0x180)) ? color(0x183, "#ffffff") : color(0x181, "#ffffff"),
      dashed: (properties.get(0x1ce) || 0) > 0, 
      opacity: properties.has(0x182) ? properties.get(0x182) / 65536 : 1,
      line: off(0x1ff, 0x8) ? "" : color(0x1c0, "#000000"), width: (properties.get(0x1cb) ?? 9525) / 9525,
    };
  }

  function turnOf(properties) {
    const turn = (((properties.get(4) || 0) | 0) / 65536) % 360;
    return turn ? { turn: (turn + 360) % 360, covers: true } : {};
  }

  // ---- Charts ----

  const NAME = 0;
  const VALUES = 1;
  const CATEGORIES = 2;
  const SIZES = 3;

  function readChart(data, view, records, { sheetOf, nameOf }) {
    // A pair of records puts everything between them under the record before.
    const top = { kids: [] };
    const open = [top];
    let last = top;
    const caches = new Map();
    let cache = null;
    for (const [op, at, length] of records) {
      if (op === 0x1033) open.push(last);
      else if (op === 0x1034) {
        if (open.length > 1) open.pop();
      } else if (op === 0x1065 && length >= 2) {
        cache = new Map();
        caches.set(view.getUint16(at, true), cache);
      } else if (cache && (op === 0x0203 || op === 0x0204) && length >= 6) {
        const [point, series] = [view.getUint16(at, true), view.getUint16(at + 2, true)];
        if (point >= MAX_POINTS) continue;
        if (!cache.has(series)) cache.set(series, []);
        const wide = op === 0x0204 && length > 8 && view.getUint8(at + 8) & 1;
        cache.get(series)[point] = op === 0x0203 ? view.getFloat64(at + 6, true) : letters(view, at + 9, view.getUint16(at + 6, true), at + length, wide);
      } else {
        last = { op, at, length, kids: [] };
        open.at(-1).kids.push(last);
      }
    }
    const chart = top.kids.find((node) => node.op === 0x1002) || top;
    const flat = [];
    const spread = (node) => node.kids.forEach((kid) => {
      flat.push(kid);
      spread(kid);
    });
    spread(chart);
    const word = (node, offset) => (offset + 2 <= node.length ? view.getUint16(node.at + offset, true) : 0);
    const color = (node) => `#${[0, 1, 2].map((part) => view.getUint8(node.at + part).toString(16).padStart(2, "0")).join("")}`;

    function textOf(node) {
      const text = node?.kids.find((kid) => kid.op === 0x100d);
      if (!text || text.length < 4) return "";
      return letters(view, text.at + 4, view.getUint8(text.at + 2), text.at + text.length, view.getUint8(text.at + 3) & 1);
    }

    function linkOf(node) {
      const size = word(node, 6);
      if (view.getUint8(node.at + 1) !== 2 || !size || 8 + size > node.length) return null;
      return BinaryFormula.read(data, node.at + 8, size, { sheetOf, nameOf });
    }

    const second = flat.find((node) => node.op === 0x1041 && word(node, 0) === 1)?.kids || [];
    const plots = flat.filter((node) => node.op === 0x1014).map((node) => {
      const plot = { series: [], grouping: "clustered", secondary: second.includes(node) };
      const stacks = (flags) => {
        plot.grouping = flags & 2 ? "percentStacked" : flags & 1 ? "stacked" : "clustered";
      };
      for (const kid of node.kids) {
        if (kid.op === 0x1017) {
          Object.assign(plot, { kind: "bar", horizontal: Boolean(word(kid, 4) & 1) });
          stacks(word(kid, 4) >> 1);
        } else if (kid.op === 0x1018 || kid.op === 0x101a) {
          plot.kind = kid.op === 0x1018 ? "line" : "area";
          stacks(word(kid, 0));
        } else if (kid.op === 0x1019) Object.assign(plot, { kind: "pie", hole: word(kid, 2) / 100 });
        else if (kid.op === 0x1061) plot.kind = "pie";
        else if (kid.op === 0x101b) Object.assign(plot, { kind: word(kid, 4) & 1 ? "bubble" : "scatter", lines: true });
        else if (kid.op === 0x103e || kid.op === 0x1040) Object.assign(plot, { kind: "radar", filled: kid.op === 0x1040 });
        // The look of a group without lines is a line of the kind "none".
        else if (kid.op === 0x1006 && hidesLine(kid)) plot.lines = false;
      }
      return plot;
    });

    function hidesLine(format) {
      const line = format.kids.find((kid) => kid.op === 0x1007);
      return Boolean(line && !(word(line, 8) & 1) && word(line, 4) === 5);
    }

    flat.filter((node) => node.op === 0x1003).forEach((node, index) => {
      // Trend lines and error bars are series that belong to another one.
      if (node.kids.some((kid) => kid.op === 0x104a)) return;
      const group = node.kids.find((kid) => kid.op === 0x1045);
      const plot = plots[group ? word(group, 0) : 0];
      if (!plot?.kind) return;
      const links = {};
      for (const kid of node.kids) if (kid.op === 0x1051 && kid.length >= 8) links[view.getUint8(kid.at)] = linkOf(kid);
      const cached = (kind) => Array.from(caches.get(kind)?.get(index) || [], (value) => value ?? null);
      const series = {
        name: textOf(node), values: cached(VALUES), refs: { name: links[NAME], values: links[VALUES], categories: links[CATEGORIES], sizes: links[SIZES] },
        colors: [], order: index,
      };
      if (plot.kind === "scatter" || plot.kind === "bubble") {
        series.xs = cached(CATEGORIES).map((value) => (typeof value === "number" ? value : null));
        series.sizes = cached(SIZES);
      } else series.categories = cached(CATEGORIES);
      for (const format of node.kids.filter((kid) => kid.op === 0x1006)) {
        const point = word(format, 0);
        if (point === 0xffff) series.order = word(format, 4);
        const [line, area] = [0x1007, 0x100a].map((op) => format.kids.find((kid) => kid.op === op));
        const drawnByLine = ["line", "scatter", "radar"].includes(plot.kind);
        let own = "";
        if (drawnByLine && line && !(word(line, 8) & 1) && word(line, 4) !== 5) own = color(line);
        else if (!drawnByLine && area && !(word(area, 10) & 1) && word(area, 8)) own = color(area);
        if (point === 0xffff) {
          series.color = own;
          if (drawnByLine && hidesLine(format)) series.line = false;
        } else if (own && point < MAX_POINTS) series.colors[point] = own;
      }
      series.colors = Array.from(series.colors, (own) => own || "");
      plot.series.push(series);
    });

    const titles = {};
    for (const node of flat.filter((kid) => kid.op === 0x1025)) {
      const link = node.kids.find((kid) => kid.op === 0x1027);
      const key = { 1: "title", 2: "valueTitle", 3: "categoryTitle" }[link && word(link, 0)];
      if (key) titles[key] ||= textOf(node);
    }
    return { plots: plots.filter((plot) => plot.series.length), ...titles };
  }

  function letters(view, at, count, end, wide) {
    let text = "";
    for (let index = 0; index < count && at + (index + 1) * (wide ? 2 : 1) <= end; index += 1)
      text += String.fromCharCode(wide ? view.getUint16(at + index * 2, true) : view.getUint8(at + index));
    return text;
  }

  // ---- The records of a sheet ----

  const CHART = 5;
  // Notes are shown at their cells, and the arrows of filters and lists are not part of the page.
  const SKIPPED = new Set([0x14, 0x19]);

  /**
   * Collects what is on one sheet. `add` takes every record of the sheet, also those of charts
   * in it, and `finish` returns the objects.
   */
  function collector(data, view, context) {
    const parts = [];
    const objects = [];
    let size = 0;
    let object = null;
    let depth = 0;
    let chart = null;
    let text = null;
    let continues = "";

    function readText(at, length) {
      // Letters come in as many records as they need, and then the fonts.
      if (text.left > 0 && length > 1) {
        const wide = view.getUint8(at) & 1;
        const piece = letters(view, at + 1, text.left, at + length, wide);
        text.value += piece;
        text.left -= piece.length;
      } else if (text.runs > 0) {
        for (let index = 0; index + 8 <= Math.min(length, text.runs); index += 8)
          text.fonts.push({ at: view.getUint16(at + index, true), font: view.getUint16(at + index + 2, true) });
        text.runs -= length;
      }
    }

    function add(op, at, length) {
      if (op === 0x0809) {
        depth += 1;
        if (depth === 1) chart = { records: [] };
        return;
      }
      if (op === 0x000a && depth) {
        depth -= 1;
        if (!depth && object?.kind === CHART) object.chart = chart;
        return;
      }
      if (depth) {
        chart.records.push([op, at, length]);
        return;
      }
      if (op === 0x00ec) {
        parts.push(data.subarray(at, at + length));
        size += length;
        continues = "drawing";
      } else if (op === 0x005d && length >= 8) {
        object = { kind: view.getUint16(at + 4, true), end: size };
        objects.push(object);
        continues = "drawing";
      } else if (op === 0x01b6 && length >= 14) {
        text = { end: size, value: "", left: view.getUint16(at + 10, true), runs: view.getUint16(at + 12, true), fonts: [] };
        objects.push({ text, end: size });
        continues = "text";
      } else if (op === 0x003c && continues) {
        if (continues === "text" && (text.left > 0 || text.runs > 0)) readText(at, length);
        else {
          // Drawings longer than one record go on in the records that follow.
          parts.push(data.subarray(at, at + length));
          size += length;
        }
      } else continues = "";
    }

    function finish(pictures) {
      const items = [];
      let plain = 0;
      for (const shape of readShapes(join(parts))) {
        const own = objects.filter((item) => shape.marks.includes(item.end));
        const kind = own.find((item) => item.kind != null)?.kind;
        const written = own.find((item) => item.text)?.text;
        const flags = shape.properties.get(0x3bf) || 0;
        const hidden = Boolean(flags & 2 && flags & 0x20000);
        if (!shape.place || shape.group || shape.deleted || hidden || SKIPPED.has(kind)) continue;
        const place = shape.place;
        const embedded = own.find((item) => item.chart)?.chart;
        const picture = shape.properties.get(0x104);
        if (embedded) items.push({ type: "chart", ...place, chart: readChart(data, view, embedded.records, context) });
        else if (picture) {
          const crop = cropOf(shape.properties);
          if (pictures[picture - 1]) items.push({ type: "image", ...place, ...(crop ? { crop } : {}), ...turnOf(shape.properties), picture: picture - 1 });
          else plain += 1;
        } else {
          const look = lookOf(shape, context);
          const looks = { ...place, ...turnOf(shape.properties), ...(look ? { shape: look } : {}) };
          if (written?.value.trim()) items.push({ type: "text", ...looks, ...runsOf(written, context) });
          else if (look && (kind == null || kind < 0x0b || kind === 0x1e) && (look.fill || look.line)) items.push({ type: "shape", ...looks });
          else plain += 1;
        }
      }
      return { items, plain };
    }
    return { add, finish };
  }

  /** The text of a shape in pieces of one font each. */
  function runsOf({ value, fonts }, { fontOf }) {
    const clean = (piece) => piece.replace(/\r\n?/g, "\n");
    const runs = fonts.map(({ at, font }, index) => ({ text: clean(value.slice(at, fonts[index + 1]?.at)), ...fontOf(font) }))
      .filter((run) => run.text);
    return { text: clean(value).trim(), runs: runs.length ? runs : [{ text: clean(value), size: 0, bold: false, color: "" }] };
  }

  /** The chart of a sheet that is nothing but a chart. */
  function sheetChart(data, view, context) {
    const records = [];
    return {
      add: (op, at, length) => records.push([op, at, length]),
      finish: () => ({ items: [{ type: "chart", row: 0, col: 0, toRow: 22, toCol: 10, chart: readChart(data, view, records, context) }], plain: 0 }),
    };
  }

  return { collector, sheetChart, readPictures };
});
