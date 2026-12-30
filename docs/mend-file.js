// Sets right what is unusual in a workbook but harmless, so that SheetJS can read it: parts whose
// length follows them, parts that programs leave out, and records and themes it does not know.
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(node ? require("./xls-cells.js") : root.XlsCells, node ? require("./vendor/xlsx.full.min.js") : root.XLSX);
  if (node) module.exports = api;
  else root.MendFile = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (XlsCells, XLSX) {
  "use strict";

  const viewOf = (data) => new DataView(data.buffer, data.byteOffset, data.byteLength);

  /** Where the parts of a package are: [place in the list, place of the part]. */
  function placesOf(data) {
    const view = viewOf(data);
    const places = [];
    for (let end = data.length - 22; end >= Math.max(0, data.length - 22 - 65535); end -= 1) {
      if (view.getUint32(end, true) !== 0x06054b50) continue;
      let at = view.getUint32(end + 16, true);
      for (let left = view.getUint16(end + 10, true); left > 0 && at + 46 <= data.length && view.getUint32(at, true) === 0x02014b50; left -= 1) {
        const local = view.getUint32(at + 42, true);
        if (local + 30 <= data.length) places.push([at, local]);
        at += 46 + view.getUint16(at + 28, true) + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
      }
      break;
    }
    return places;
  }

  /**
   * SheetJS cannot read a part whose length stands behind it when it is not compressed, and never comes to an end
   * when it is empty. Writes the lengths in front of such parts. Returns the same bytes when there are none.
   */
  function fillLengths(input) {
    const data = input instanceof Uint8Array ? input : new Uint8Array(input);
    if (data[0] !== 0x50 || data[1] !== 0x4b) return input;
    const view = viewOf(data);
    const late = placesOf(data).filter(([at, local]) => view.getUint16(local + 6, true) & 8 && (!view.getUint32(at + 20, true) || !view.getUint16(at + 10, true)));
    if (!late.length) return input;
    const copy = data.slice();
    const out = viewOf(copy);
    for (const [at, local] of late) {
      for (const flags of [at + 8, local + 6]) out.setUint16(flags, out.getUint16(flags, true) & ~8, true);
      for (const method of [at + 10, local + 8]) out.setUint16(method, 0, true);
      // The sum and both lengths stand in the list of all parts as well.
      copy.copyWithin(local + 14, at + 16, at + 28);
    }
    return copy;
  }

  /** The records of a part of an XLSB file without those of one kind. */
  function withoutRecord(data, unwanted) {
    const kept = [];
    let from = 0;
    for (let at = 0; at < data.length;) {
      const start = at;
      let kind = data[at++];
      if (kind & 128) kind = (kind & 127) | (data[at++] << 7);
      let length = 0;
      for (let shift = 0; shift < 28; shift += 7) {
        const byte = data[at++];
        length |= (byte & 127) << shift;
        if (!(byte & 128)) break;
      }
      at += length;
      if (kind !== unwanted) continue;
      kept.push(data.subarray(from, start));
      from = at;
    }
    if (!from) return data;
    kept.push(data.subarray(from));
    const out = new Uint8Array(kept.reduce((sum, part) => sum + part.length, 0));
    let to = 0;
    for (const part of kept) {
      out.set(part, to);
      to += part.length;
    }
    return out;
  }

  const EMPTY_STYLES = '<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>';

  /** Changes what the message complains about in the parts of a package. Returns whether it did. */
  function mendParts(parts, kind, message) {
    if (kind === "ods" && parts.has("content.xml") && !parts.has("styles.xml")) {
      parts.set("styles.xml", new TextEncoder().encode(EMPTY_STYLES));
      return true;
    }
    const [, record] = /^Unexpected record 0x([0-9a-f]+)/i.exec(message) || [];
    if (record) {
      let changed = false;
      for (const [name, data] of parts) {
        if (!name.endsWith(".bin")) continue;
        const rest = withoutRecord(data, parseInt(record, 16));
        changed ||= rest !== data;
        parts.set(name, rest);
      }
      return changed;
    }
    return false;
  }

  const MOST_TURNS = 30;

  /** Reads a package again and again, each time without what kept SheetJS from reading it. Returns null when that does not help. */
  function readParts(parts, kind, options, message) {
    const { CFB } = XLSX;
    let trouble = message;
    for (let turn = 0; turn < MOST_TURNS; turn += 1) {
      if (!mendParts(parts, kind, trouble)) return null;
      const zip = CFB.utils.cfb_new();
      for (const [name, data] of parts) CFB.utils.cfb_add(zip, `/${name}`, data);
      try {
        return XLSX.read(CFB.write(zip, { fileType: "zip", type: "array" }), { ...options, type: "array" });
      } catch (error) {
        trouble = String(error?.message || error);
      }
    }
    return null;
  }

  // What SheetJS takes for the theme of Excel itself, which it does not read.
  const USUAL_THEME = 124226;

  /** Reads an XLS file without its theme, and without formulas when those are the trouble. Returns null when that does not help. */
  function readXls(input, options, message) {
    const found = XlsCells.streams(input instanceof Uint8Array ? input : new Uint8Array(input));
    const name = ["Workbook", "Book"].find((stream) => found?.get(stream));
    if (!name) return null;
    const content = found.get(name).slice();
    const view = viewOf(content);
    for (let at = 0; at + 8 <= content.length; at += 4 + view.getUint16(at + 2, true))
      if (view.getUint16(at, true) === 0x0896) view.setUint32(at + 4 + 12, USUAL_THEME, true);
    const { CFB } = XLSX;
    const file = CFB.utils.cfb_new();
    CFB.utils.cfb_add(file, `/${name}`, content);
    const formulas = !/ELFs|Formula Token/.test(message);
    const workbook = XLSX.read(CFB.write(file, { type: "array" }), { ...options, ...(formulas ? {} : { cellFormula: false }), bookFiles: false, type: "array" });
    workbook.xlsContent = content;
    return workbook;
  }

  return { fillLengths, readParts, readXls };
});
