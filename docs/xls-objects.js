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

  // The words, points, steps, formulas, room for text, and colors of a shape, and its form in the way of XLSX files.
  const LISTS = new Set([0xc0, 0xc5, 0x145, 0x146, 0x156, 0x157, 0x197, 0x3a9]);

  const ARRAYS = new Set([0x145, 0x146, 0x151, 0x155, 0x156, 0x157, 0x197]);

  function readProperties(view, start, end, count) {
    const values = new Map();
    for (let index = 0; index < count && start + (index + 1) * 6 <= end; index += 1) {
      const at = start + index * 6;
      values.set(view.getUint16(at, true) & 0x3fff, view.getUint32(at + 2, true));
    }
    // Longer values stand after the table, one after the other.
    let from = start + count * 6;
    for (let index = 0; index < count && from < end; index += 1) {
      const at = start + index * 6;
      if (!(view.getUint16(at, true) & 0x8000)) continue;
      let size = view.getUint32(at + 2, true);
      const id = view.getUint16(at, true) & 0x3fff;
      // Some programs leave the six bytes before the items of a list out of its size.
      if (ARRAYS.has(id) && size && from + 6 <= end) {
        const each = view.getUint16(from + 4, true);
        if (view.getUint16(from, true) * (each === 0xfff0 ? 4 : each) === size) size += 6;
      }
      if (LISTS.has(id) && from + size <= end) values.set(`list ${id}`, new DataView(view.buffer, view.byteOffset + from, size));
      from += size;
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
              Object.assign(shape, { number: count, deleted: Boolean(flags & 8), kind: ShapeView.NUMBERS[count] || "", flipH: Boolean(flags & 0x40), flipV: Boolean(flags & 0x80) });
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

  const DEGREE = 65536;
  // Office counts angles in parts of a degree, and LibreOffice writes whole degrees.
  const inParts = (value) => Math.abs(value) > 720;
  const angle = (value) => ((inParts(value) ? value / DEGREE : value) / 180) * Math.PI;
  // What the formulas of a form do with their three numbers.
  const FORMULAS = [
    (a, b, c) => a + b - c, (a, b, c) => (c ? (a * b) / c : 0), (a, b) => (a + b) / 2, (a) => Math.abs(a), (a, b) => Math.min(a, b), (a, b) => Math.max(a, b), (a, b, c) => (a > 0 ? b : c),
    Math.hypot, (a, b) => (Math.atan2(b, a) / Math.PI) * 180 * DEGREE, (a, b) => a * Math.sin(angle(b)), (a, b) => a * Math.cos(angle(b)),
    (a, b, c) => a * Math.cos(Math.atan2(c, b)), (a, b, c) => a * Math.sin(Math.atan2(c, b)), (a) => Math.sqrt(Math.max(0, a)),
    (a, b, c) => a + (b - c) * DEGREE, (a, b, c) => (b ? c * Math.sqrt(Math.max(0, 1 - (a / b) ** 2)) : 0), (a, b) => a * Math.tan(angle(b)),
  ];

  /** The results of the formulas of a form, one after the other. */
  function resultsOf(properties, { left, top, w, h }) {
    const list = properties.get(`list ${0x156}`);
    const count = list && list.byteLength >= 6 ? Math.min(128, list.getUint16(0, true), Math.floor((list.byteLength - 6) / 8)) : 0;
    const results = [];
    const named = { 0x140: left + w / 2, 0x141: top + h / 2, 0x142: w, 0x143: h, 0x1fc: 1, 0x4f7: 1, 0x4f8: w, 0x4f9: h, 0x4fc: w, 0x4fd: h, 0x4fe: w / 2, 0x4ff: h / 2 };
    const valueOf = (word) => (word >= 0x400 && word < 0x480 ? results[word - 0x400] : named[word] ?? (properties.get(word) || 0) | 0) || 0;
    for (let index = 0; index < count; index += 1) {
      const at = 6 + index * 8;
      const word = list.getUint16(at, true);
      const values = [1, 2, 3].map((place) => {
        const value = list.getUint16(at + place * 2, true);
        return word & (0x1000 << place) ? valueOf(value) : value;
      });
      const result = FORMULAS[word & 0x1fff]?.(...values);
      results.push(Number.isFinite(result) ? result : 0);
    }
    return results;
  }

  // The letters of shape-view.js for the steps that are more than lines, curves, moves, and ends.
  const SPECIAL = ["", "T", "U", "A", "B", "W", "V", "X", "Y", "Q", "F", "S"];

  /** The path of a form, in the form that shape-view.js takes, or null. */
  function pathOf(properties) {
    const points = properties.get(`list ${0x145}`);
    if (!points || points.byteLength < 6) return null;
    const step = points.getUint16(4, true);
    const short = step === 4 || step === 0xfff0;
    const size = short ? 4 : 8;
    if (!short && step !== 8) return null;
    const [left, top] = [0x140, 0x141].map((id) => (properties.get(id) || 0) | 0);
    const [right, bottom] = [0x142, 0x143].map((id) => (properties.get(id) ?? 21600) | 0);
    let results = null;
    // The lowest numbers stand for the results of formulas.
    const solve = (value) => {
      if (value > -0x7fffff00) return value;
      results ||= resultsOf(properties, { left, top, w: right - left, h: bottom - top });
      return results[value + 0x80000000] || 0;
    };
    const values = [];
    for (let at = 6; at + size <= points.byteLength; at += size)
      values.push(short ? [points.getInt16(at, true), points.getInt16(at + 2, true)] : [points.getInt32(at, true), points.getInt32(at + 4, true)].map(solve));
    const maker = ShapeView.pathMaker({ x: left, y: top });
    let next = 0;
    const take = (letter, count) => {
      const found = values.slice(next, next + count);
      next += count;
      if (found.length === count) maker.step(letter, found.flat());
    };
    const steps = properties.get(`list ${0x146}`);
    if (steps && steps.byteLength >= 6) {
      for (let at = 6; at + 2 <= steps.byteLength; at += 2) {
        const word = steps.getUint16(at, true);
        const [kind, count] = [word >>> 13, word & 0x1fff];
        if (kind === 0) take("L", Math.max(1, count));
        else if (kind === 1) take("C", Math.max(1, count) * 3);
        else if (kind === 2) take("M", 1);
        else if (kind === 3) maker.step("Z");
        else if (kind === 4) maker.step("N");
        else if (kind === 5) {
          const letter = SPECIAL[(word >>> 8) & 31];
          const amount = word & 255;
          if (letter !== "T" && letter !== "U") {
            if (letter) take(letter, amount);
            continue;
          }
          for (let part = 0; part + 3 <= amount; part += 3) {
            // Office writes where the arc starts and how far it goes, both against the clock.
            const angles = values[next + 2];
            const office = angles?.some(inParts);
            if (office) values[next + 2] = angles.map((value) => (0 - value) / DEGREE);
            take(office ? { T: "R", U: "O" }[letter] : letter, 3);
          }
        }
      }
    } else {
      const form = properties.get(0x144) ?? 1;
      const curved = form === 2 || form === 3;
      take("M", 1);
      take(curved ? "C" : "L", curved ? Math.floor((values.length - 1) / 3) * 3 : values.length - 1);
      if (form === 1 || form === 3) maker.step("Z");
    }
    // LibreOffice writes the arcs of newer shapes as lines, which leaves points over. Nothing can draw those.
    if (results && next !== values.length) return null;
    const form = maker.finish();
    if (!form || !form.paths.some((path) => path.commands.length > 1)) return null;
    // Without an area of its own the path counts from 0 to its farthest points.
    const [w, h] = [right - left, bottom - top].map((length, axis) => length || Math.max(...values.slice(0, 50000).map((point) => point[axis])));
    if (!(w > 0 && h > 0)) return null;
    for (const path of form.paths) Object.assign(path, { w, h });
    // Words stay in the first of the rooms that the form has for them.
    const room = properties.get(`list ${0x157}`);
    if (!room || room.byteLength < 22) return form;
    const sides = [6, 10, 14, 18].map((at, index) => ((solve(room.getInt32(at, true)) - (index % 2 ? top : left)) / (index % 2 ? h : w)) * 100000);
    return { ...form, guides: sides.map((side, index) => [`side${index}`, "*/", index % 2 ? "h" : "w", String(side), "100000"]), text: sides.map((_, index) => `side${index}`) };
  }

  const ENDS = [null, "triangle", "stealth", "diamond", "oval", "arrow"];

  /** How a shape looks, for shape-view.js, or null when its form is not known. */
  /** The colors of a gradient that has more than two. */
  function shadesOf(list, inkOf) {
    if (!list || list.byteLength < 6) return [];
    const count = Math.min(100, list.getUint16(0, true), Math.floor((list.byteLength - 6) / 8));
    return Array.from({ length: count }, (_, index) => ({ at: list.getInt32(10 + index * 8, true) / 65536, color: inkOf(list.getUint32(6 + index * 8, true), "") }))
      .filter((stop) => stop.color);
  }

  /** The rows of a pattern, which such files keep as a small picture, as text for shape-effects.js, or "". */
  function dotsOf(picture) {
    const { type, data } = picture || {};
    if (type !== "dib" && type !== "bmp") return "";
    const view = viewOf(data);
    if (data.length < 80 || view.getUint32(0, true) !== 40 || view.getUint32(4, true) !== 8 || Math.abs(view.getInt32(8, true)) !== 8 || view.getUint16(14, true) !== 1) return "";
    const light = (at) => data[at] + data[at + 1] + data[at + 2];
    // The dark dots take the first color.
    const turned = light(40) < light(44);
    const rows = Array.from({ length: 8 }, (_, row) => data[48 + row * 4] ^ (turned ? 255 : 0));
    return (view.getInt32(8, true) > 0 ? rows.reverse() : rows).map((row) => row.toString(16).padStart(2, "0")).join("");
  }

  /** A pattern or a picture as the fill of a shape. */
  function dressOf(properties, filling, front, back, pictures) {
    const index = (properties.get(0x186) || 0) - 1;
    if (![1, 2, 3].includes(filling) || !pictures[index]) return {};
    const dots = filling === 1 ? dotsOf(pictures[index]) : "";
    if (dots) return { pattern: { dots, front, back } };
    const [w, h] = [0x189, 0x18a].map((id) => (properties.get(id) || 0) / 9525);
    const opacity = properties.has(0x182) ? properties.get(0x182) / 65536 : 1;
    return { picture: { index, ...(opacity < 1 ? { opacity } : {}), ...(filling !== 3 ? { tiled: true, ...(w >= 1 && h >= 1 ? { tile: { w, h } } : {}) } : {}) } };
  }

  /** The shadow and the depth of a shape. */
  function effectsOf(properties, color, off) {
    const on = (id, bit) => {
      const flags = properties.get(id) || 0;
      return Boolean(flags & (bit << 16)) && Boolean(flags & bit);
    };
    const signed = (id, usual) => (properties.has(id) ? properties.get(id) | 0 : usual);
    const found = {};
    if (on(0x23f, 2)) {
      const kind = properties.get(0x200) || 0;
      found.shadow = {
        color: color(0x201, "#808080"), opacity: properties.has(0x204) ? properties.get(0x204) / 65536 : 1,
        dx: signed(0x205, 25400) / 9525, dy: signed(0x206, 25400) / 9525, blur: signed(0x21c, 0) / 9525,
      };
      // Shadows that lie on the ground are leaned and squeezed.
      if (kind === 2) {
        const [across, lean, down] = [[0x243, 65536], [0x244, 0], [0x246, 65536]].map(([id, usual]) => signed(id, usual) / 65536);
        const [x, y] = [0x210, 0x211].map((id) => signed(id, 0) / 65536);
        Object.assign(found.shadow, {
          sx: across, sy: down, kx: (Math.atan(lean) / Math.PI) * 180, corner: `${y < -0.25 ? "t" : y > 0.25 ? "b" : ""}${x < -0.25 ? "l" : x > 0.25 ? "r" : ""}` || "ctr",
        });
      }
    }
    if (on(0x2bf, 8)) {
      const angles = [0x2c1, 0x2c0].map((id) => signed(id, 0) / 65536);
      found.depth = Math.min(400, (signed(0x284, 0) + signed(0x285, 457200)) / 9525);
      if (angles.some((angle) => Math.abs(angle) > 0.5)) found.view = { lat: -angles[0], lon: angles[1], rev: 0, ...(off(0x2ff, 4) ? { distance: Math.abs(signed(0x2ce, 9000000)) / 9525 } : {}) };
      else {
        const [angle, amount] = [(signed(0x2d0, -135 * 65536) / 65536 / 180) * Math.PI, signed(0x2d1, 50) / 100];
        found.view = { slide: [-Math.cos(angle) * amount, Math.sin(angle) * amount] };
      }
      if (on(0x2bf, 2)) found.sides = color(0x287, "");
    }
    return found;
  }

  /** The words of a WordArt shape as an item with a text, or null. */
  function wordsOf(shape, look) {
    const read = (id) => {
      const list = shape.properties.get(`list ${id}`);
      return list ? new TextDecoder("utf-16le").decode(new Uint8Array(list.buffer, list.byteOffset, list.byteLength)).replace(/\0[^]*$/, "") : "";
    };
    const text = read(0xc0).replace(/\r\n?/g, "\n").trim();
    if (!text || !(shape.number >= 136 && shape.number <= 175)) return null;
    const flags = shape.properties.get(0xff) || 0;
    const { fill, gradient, line, width, opacity, shadow } = look || {};
    const old = [0x147, 0x148].map((id) => (shape.properties.has(id) ? shape.properties.get(id) | 0 : null));
    return {
      text, runs: [{ text, size: (shape.properties.get(0xc3) ?? 36 * 65536) / 65536, bold: Boolean(flags & 0x20), color: fill || "#000000" }],
      bend: {
        number: shape.number, old, ...(flags & 0x10 ? { italic: true } : {}), family: read(0xc5), ...(gradient ? { gradient } : {}),
        color: fill || "none", opacity: opacity ?? 1, ...(line ? { stroke: { color: line, width: width || 1 } } : {}), ...(shadow ? { shadow } : {}),
      },
    };
  }

  function lookOf({ kind, flipH, flipV, properties }, { colorOf = () => null }, pictures = []) {
    const path = pathOf(properties);
    if (!kind && !path) return null;
    const rgb = (value) => `#${value.map((part) => Math.round(part).toString(16).padStart(2, "0")).join("")}`;
    const color = (id, usual) => (properties.has(id) ? inkOf(properties.get(id), usual, id) : usual);
    const inkOf = (value, usual, id) => {
      if (value >>> 24 === 8) return colorOf(value & 0xffff) || usual;
      if (!(value >>> 24 & 0x10)) return rgb([0, 8, 16].map((shift) => (value >>> shift) & 255));
      // The color of the fill or the line, made darker or lighter.
      const source = { 0xf0: 0x181, 0xf1: 0x1c0, 0xf2: 0x1c0, 0xf3: 0x181 }[value & 255];
      if (!source || source === id) return usual;
      const [operation, amount] = [(value >>> 8) & 15, (value >>> 16) & 255];
      const base = color(source, usual);
      const parts = [1, 3, 5].map((at) => parseInt(base.slice(at, at + 2), 16));
      if (operation === 1) return rgb(parts.map((part) => (part * amount) / 255));
      return operation === 2 ? rgb(parts.map((part) => 255 - ((255 - part) * amount) / 255)) : base;
    };
    // A switch counts only when the bit that says so is set as well.
    const off = (id, bit) => {
      const flags = properties.get(id) || 0;
      return Boolean(flags & (bit << 16)) && !(flags & bit);
    };
    const filling = properties.get(0x180) || 0;
    const [front, back] = [color(0x181, "#ffffff"), color(0x183, "#ffffff")];
    let gradient = null;
    if (filling >= 4 && filling <= 8) {
      const focus = ((properties.get(0x18c) || 0) | 0) / 100;
      const angle = ((properties.get(0x18b) || 0) | 0) / 65536;
      const radial = filling === 5 || filling === 6;
      const at = (first, second) => [{ at: 0, color: first }, { at: 1, color: second }];
      const stops = Math.abs(focus) >= 0.75 ? at(back, front) : Math.abs(focus) <= 0.25 ? at(front, back)
        : [{ at: 0, color: focus > 0 ? front : back }, { at: 0.5, color: focus > 0 ? back : front }, { at: 1, color: focus > 0 ? front : back }];
      const listed = shadesOf(properties.get(`list ${0x197}`), inkOf);
      if (listed.length > 1) stops.splice(0, stops.length, ...(focus < 0 ? listed.map((stop) => ({ ...stop, at: 1 - stop.at })).reverse() : listed));
      // The first color starts at the bottom, or at the edges of a gradient around the middle.
      gradient = radial ? { radial, stops: stops.map((stop) => ({ ...stop, at: 1 - stop.at })).reverse() } : { stops, angle: 270 - angle };
    }
    const end = (type, w, len) => {
      const name = ENDS[properties.get(type) || 0];
      return name ? { type: name, w: [2, 3, 5][properties.get(w) ?? 1] || 3, len: [2, 3, 5][properties.get(len) ?? 1] || 3 } : null;
    };
    const [start, finish] = [end(0x1d0, 0x1d2, 0x1d3), end(0x1d1, 0x1d4, 0x1d5)];
    const old = Array.from({ length: 8 }, (_, index) => (properties.has(0x147 + index) ? properties.get(0x147 + index) | 0 : null));
    while (old.length && old.at(-1) == null) old.pop();
    return {
      kind, ...(path ? { path } : { old }), flipH, flipV,
      fill: off(0x1bf, 0x10) ? "" : [1, 2, 3].includes(filling) ? back : front, ...(gradient ? { gradient } : {}),
      ...(off(0x1bf, 0x10) ? {} : dressOf(properties, filling, front, back, pictures)), ...effectsOf(properties, color, off),
      opacity: properties.has(0x182) ? properties.get(0x182) / 65536 : 1, dashed: (properties.get(0x1ce) || 0) > 0,
      line: off(0x1ff, 0x8) ? "" : color(0x1c0, "#000000"), width: (properties.get(0x1cb) ?? 9525) / 9525,
      ...(start ? { start } : {}), ...(finish ? { end: finish } : {}),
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
    // Excel 2007 and later also keep the form that XLSX files have. Older programs leave it as it was, so it may be out of date.
    const current = data.length >= 20 && ((view.getUint32(16, true) >>> 8) & 15) >= 4;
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
        text = { end: size, center: ((view.getUint16(at, true) >> 1) & 7) === 2, middle: ((view.getUint16(at, true) >> 4) & 7) === 2, value: "", left: view.getUint16(at + 10, true), runs: view.getUint16(at + 12, true), fonts: [] };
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
          const words = wordsOf(shape, lookOf({ ...shape, kind: "rect" }, context, pictures));
          // Where the form is not known, words keep at least the color behind them.
          const original = current && !words && shape.properties.get(`list ${0x3a9}`);
          const look = words ? null : lookOf(shape, context, pictures) || (original || written?.value.trim() ? lookOf({ ...shape, kind: "rect" }, context, pictures) : null);
          const { turn } = turnOf(shape.properties);
          if (look?.view && turn) look.view.turn = turn;
          if (original) look.original = new Uint8Array(original.buffer, original.byteOffset, original.byteLength).slice();
          const looks = { ...place, ...turnOf(shape.properties), ...(look ? { shape: look } : {}) };
          if (words) items.push({ type: "text", ...looks, ...words });
          else if (written?.value.trim()) items.push({ type: "text", ...looks, ...runsOf(written, context), ...(written.center ? { center: true } : {}), ...(written.middle ? { middle: true } : {}) });
          else if (look && (kind == null || kind < 0x0b || kind === 0x1e) && (look.fill || look.picture || look.line)) items.push({ type: "shape", ...looks });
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
