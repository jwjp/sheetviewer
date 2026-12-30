// Reads the plain cells of a large XLS file ahead of SheetJS, which needs many times as long for
// them. What is left is a shorter file with the same styles and all other cells, so everything
// that is not a plain number or text is still read by SheetJS.
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(node ? require("./cell-pack.js") : root.CellPack);
  if (node) module.exports = api;
  else root.XlsCells = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (CellPack) {
  "use strict";

  const [BOF, EOF, FILEPASS, XF, SHEET, DATE1904] = [0x809, 0x0a, 0x2f, 0xe0, 0x85, 0x22];
  const [NUMBER, RK, MULRK, LABELSST, LABEL, BLANK, MULBLANK, NOTE, LINK] = [0x203, 0x27e, 0xbd, 0xfd, 0x204, 0x201, 0xbe, 0x1c, 0x1b8];
  // The least length of the records of plain cells.
  const PLAIN = new Map([[NUMBER, 14], [RK, 10], [MULRK, 12], [LABELSST, 10], [LABEL, 9], [BLANK, 6], [MULBLANK, 8]]);
  const [IS_NUMBER, IS_TEXT, IS_BLANK] = [0, 1, 2];
  // Every record that starts with the row and column of a cell.
  const CELLS = new Set([...PLAIN.keys(), 0x06, 0x205, 0xd6]);
  const { columnName } = CellPack;

  const scratch = new DataView(new ArrayBuffer(8));
  /** A number that the file keeps in 4 bytes: a whole number, or the upper part of a longer one. */
  function shortNumber(value) {
    let number = value >> 2;
    if (!(value & 2)) {
      scratch.setInt32(4, value & ~3, true);
      number = scratch.getFloat64(0, true);
    }
    return value & 1 ? number / 100 : number;
  }

  /** The text of a cell that is written into the cell itself, or null when it is not a plain one. */
  function textAt(view, at, end) {
    const [count, wide] = [view.getUint16(at, true), view.getUint8(at + 2)];
    if (wide > 1 || at + 3 + count * (wide + 1) !== end) return null;
    let text = "";
    for (let index = 0; index < count; index += 1) text += String.fromCharCode(wide ? view.getUint16(at + 3 + index * 2, true) : view.getUint8(at + 3 + index));
    return text;
  }

  /** The streams in the main folder of a compound file, by name, or null when the file is unusual. */
  function streams(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
    if (bytes.length < 1536 || view.getUint32(0) !== 0xd0cf11e0 || view.getUint16(30, true) !== 9 || view.getUint16(26, true) !== 3) return null;
    const last = Math.floor(bytes.length / 512) - 1;
    const offset = (sector) => 512 + sector * 512;
    const table = [];
    const addTable = (sector) => {
      if (sector < last) for (let step = 0; step < 512; step += 4) table.push(view.getUint32(offset(sector) + step, true));
    };
    let listed = 0;
    const total = view.getUint32(44, true);
    for (; listed < Math.min(109, total); listed += 1) addTable(view.getUint32(76 + listed * 4, true));
    for (let sector = view.getUint32(68, true), turn = 0; listed < total && sector < last && turn < last; turn += 1) {
      for (let step = 0; step < 127 && listed < total; step += 1, listed += 1) addTable(view.getUint32(offset(sector) + step * 4, true));
      sector = view.getUint32(offset(sector) + 508, true);
    }
    const chain = (start, size) => {
      const out = new Uint8Array(size);
      let sector = start;
      for (let at = 0; at < size; at += 512) {
        if (sector > last || (offset(sector) >= bytes.length)) return null;
        out.set(bytes.subarray(offset(sector), offset(sector) + Math.min(512, size - at)), at);
        sector = table[sector];
      }
      return out;
    };
    const lengthOf = (start) => {
      let count = 0;
      for (let sector = start; sector < table.length && count <= last; sector = table[sector]) count += 1;
      return count * 512;
    };
    const directory = chain(view.getUint32(48, true), lengthOf(view.getUint32(48, true)));
    if (!directory?.length) return null;
    const entries = new DataView(directory.buffer);
    const entry = (index) => {
      const at = index * 128;
      const size = Math.max(0, entries.getUint16(at + 64, true) / 2 - 1);
      let name = "";
      for (let step = 0; step < Math.min(31, size); step += 1) name += String.fromCharCode(entries.getUint16(at + step * 2, true));
      return { name, kind: directory[at + 66], left: entries.getUint32(at + 68, true), right: entries.getUint32(at + 72, true), child: entries.getUint32(at + 76, true), start: entries.getUint32(at + 116, true), size: entries.getUint32(at + 120, true) };
    };
    const count = directory.length / 128;
    const main = entry(0);
    const small = chain(main.start, main.size) || new Uint8Array();
    const parts = chain(view.getUint32(60, true), lengthOf(view.getUint32(60, true)));
    const smallTable = parts ? new DataView(parts.buffer) : null;
    const found = new Map();
    const waiting = [main.child];
    const seen = new Set();
    while (waiting.length) {
      const index = waiting.pop();
      if (index >= count || seen.has(index)) continue;
      seen.add(index);
      const { name, kind, left, right, start, size } = entry(index);
      waiting.push(left, right);
      if (kind !== 2 || size > bytes.length) continue;
      let data = null;
      if (size >= 4096) data = chain(start, size);
      else {
        data = new Uint8Array(size);
        for (let at = 0, sector = start; at < size; at += 64) {
          if (!smallTable || sector * 4 + 4 > smallTable.byteLength || (sector + 1) * 64 > small.length + 63) return null;
          data.set(small.subarray(sector * 64, sector * 64 + Math.min(64, size - at)), at);
          sector = smallTable.getUint32(sector * 4, true);
        }
      }
      if (!data) return null;
      found.set(name, data);
    }
    return found;
  }

  /** The places that notes and links need as cells of SheetJS, by the start of the sheet. */
  function keptPlaces(view, size) {
    const kept = new Map();
    let depth = 0;
    let own = null;
    for (let at = 0; at + 4 <= size;) {
      const [kind, length] = [view.getUint16(at, true), view.getUint16(at + 2, true)];
      if (kind === BOF) {
        depth += 1;
        if (depth === 1) kept.set(at, own = []);
      } else if (kind === EOF) depth -= 1;
      else if (depth === 1 && kind === NOTE && length >= 4) {
        const [r, c] = [view.getUint16(at + 4, true), view.getUint16(at + 6, true)];
        own.push([r, r, c, c]);
      } else if (depth === 1 && kind === LINK && length >= 8) own.push([4, 6, 8, 10].map((step) => view.getUint16(at + step, true)));
      at += 4 + length;
    }
    return kept;
  }

  /**
   * Divides the "Workbook" stream of a file into { data, sheets, count }: a shorter stream, and
   * the plain cells of each sheet in the order of the file. Null when the stream has something
   * unusual, such as cells that are out of order.
   */
  function split(data) {
    const size = data.length;
    const view = new DataView(data.buffer, data.byteOffset, size);
    if (size < 8 || view.getUint16(0, true) !== BOF || view.getUint16(4, true) !== 0x600) return null;
    const kept = keptPlaces(view, size);
    const out = new Uint8Array(size);
    const shown = new DataView(out.buffer);
    const [moved, bounds] = [new Map(), []];
    const sheets = [];
    const formats = [];
    let [end, from, depth, count, date1904] = [0, 0, 0, 0, false];
    let sheet = null;
    let [lastRow, lastCol] = [-1, -1];
    const flush = (to) => {
      out.set(data.subarray(from, to), end);
      end += to - from;
    };
    const add = (r, c, format, value, type) => {
      sheet.rows.push(r);
      sheet.cols.push(c);
      sheet.formats.push(format);
      sheet.values.push(value);
      sheet.types.push(type);
      sheet.right = Math.max(sheet.right, c);
      sheet.left = Math.min(sheet.left, c);
    };
    for (let at = 0; at + 4 <= size;) {
      const [kind, length] = [view.getUint16(at, true), view.getUint16(at + 2, true)];
      const next = at + 4 + length;
      if (next > size) return null;
      if (kind === FILEPASS) return null;
      if (kind === BOF) {
        depth += 1;
        if (depth === 1) {
          moved.set(at, end + at - from);
          // Only worksheets, not charts or macros.
          sheet = length >= 4 && view.getUint16(at + 6, true) === 0x10
            ? { start: at, rows: [], cols: [], formats: [], values: [], types: [], samples: new Map(), left: Infinity, right: -1 } : null;
          if (sheet) sheets.push(sheet);
          [lastRow, lastCol] = [-1, -1];
        }
      } else if (kind === EOF) depth -= 1;
      else if (kind === SHEET && length >= 4) bounds.push([end + at - from + 4, view.getUint32(at + 4, true)]);
      else if (kind === XF && depth === 1 && !sheet) formats.push(length >= 4 ? view.getUint16(at + 6, true) : 0);
      else if (kind === DATE1904 && length >= 2) date1904 = view.getUint16(at + 4, true) === 1;
      else if (sheet && depth === 1 && CELLS.has(kind) && length >= 6) {
        const [r, c] = [view.getUint16(at + 4, true), view.getUint16(at + 6, true)];
        if (r < lastRow || (r === lastRow && c <= lastCol)) return null;
        lastRow = r;
        const step = kind === MULRK ? 6 : 2;
        const many = kind === MULRK || kind === MULBLANK;
        lastCol = many ? c + (length - 6) / step - 1 : c;
        if (!Number.isInteger(lastCol)) return null;
        const written = kind === LABEL && length >= 9 ? textAt(view, at + 10, next) : "";
        if (written !== null && length >= PLAIN.get(kind) && !kept.get(sheet.start).some(([top, bottom, left, right]) => r >= top && r <= bottom && lastCol >= left && c <= right)) {
          const cells = many ? lastCol - c + 1 : 1;
          const formatAt = (index) => view.getUint16(at + 8 + index * step, true);
          // SheetJS reads the first cell of each format, and so tells how the others look.
          const fresh = [];
          for (let index = 0; index < cells; index += 1) if (!sheet.samples.has(formatAt(index))) fresh.push(index);
          for (let index = 0; index < cells; index += 1) if (formatAt(index) >= formats.length) return null;
          if (fresh.length) for (const index of fresh) sheet.samples.set(formatAt(index), `${columnName(c + index)}${r + 1}`);
          else {
            if (kind === NUMBER) add(r, c, formatAt(0), view.getFloat64(at + 10, true), IS_NUMBER);
            else if (kind === LABEL) add(r, c, formatAt(0), written, IS_TEXT);
            else if (kind === LABELSST) add(r, c, formatAt(0), view.getUint32(at + 10, true), IS_TEXT);
            else for (let index = 0; index < cells; index += 1) add(r, c + index, formatAt(index), kind === BLANK || kind === MULBLANK ? null : shortNumber(view.getInt32(at + 10 + index * 6, true)), kind === BLANK || kind === MULBLANK ? IS_BLANK : IS_NUMBER);
            count += cells;
            flush(at);
            from = next;
          }
        }
      }
      at = next;
      // What follows the last sheet is only there to fill the file up.
      if (depth < 0) return null;
      if (depth === 0 && kind === EOF && at + 4 <= size && view.getUint16(at, true) !== BOF) break;
    }
    flush(size);
    for (const [place, start] of bounds) {
      if (!moved.has(start)) return null;
      shown.setUint32(place, moved.get(start), true);
    }
    return { data: out.slice(0, end), sheets, starts: bounds.map(([, start]) => start), formats, count, date1904 };
  }

  /** Puts the cells back into the workbook that SheetJS made of the short stream. False when it does not fit. */
  function join(workbook, { sheets, starts, formats, date1904 }, { SSF, utils }) {
    const names = workbook.SheetNames;
    if (names.length !== starts.length || new Set(names).size !== names.length) return false;
    const strings = workbook.Strings || [];
    // SheetJS names the sheets in the order of their places in the file.
    const nameOf = new Map([...starts].sort((a, b) => a - b).map((start, index) => [start, names[index]]));
    const General = "General";
    const known = SSF.get_table();
    const usual = formats.map((format) => format === 0 || known[format] === General);
    for (const sheet of sheets) {
      if (!sheet.rows.length) continue;
      const old = workbook.Sheets[nameOf.get(sheet.start)];
      if (!old) return false;
      const fills = new Map([...sheet.samples].map(([format, address]) => [format, old[address]?.s]));
      const { rows, cols, values } = sheet;
      const cellAt = (index) => {
        const format = sheet.formats[index];
        const fill = fills.get(format);
        if (sheet.types[index] === IS_BLANK) return fill ? { t: "z", s: fill } : { t: "z" };
        const own = values[index];
        const text = sheet.types[index] !== IS_TEXT ? null : typeof own === "string" ? { t: own } : strings[own];
        const value = text ? text.t : own;
        const cell = { v: value, t: text ? "s" : "n" };
        if (text?.h) cell.h = text.h;
        cell.z = known[formats[format]];
        try {
          cell.w = usual[format] ? (text ? value : (value | 0) === value ? String(value) : SSF.format(General, value)) : SSF.format(formats[format], value, { date1904 });
        } catch {
          // SheetJS leaves the shown text out as well.
        }
        if (fill) cell.s = fill;
        return cell;
      };
      if (sheet.types.some((type, index) => type === IS_TEXT && typeof values[index] !== "string" && !strings[values[index]])) return false;
      const area = { s: { r: rows[0], c: sheet.left }, e: { r: rows.at(-1), c: sheet.right } };
      workbook.Sheets[nameOf.get(sheet.start)] = CellPack.merge(old, rows, cols, cellAt, area, utils);
    }
    return true;
  }

  return { split, join, streams };
});
