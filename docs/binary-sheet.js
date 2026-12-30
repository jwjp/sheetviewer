// Hidden rows, frozen panes, and formatting that SheetJS does not copy onto the sheet.
// XLS comes from BIFF records, XLSB from the same kind of records in a package. ODS comes from the package XML.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const part = (file, name) => (node ? require(file) : root[name]);
  const api = factory(part("./legacy-styles.js", "LegacyStyles"), part("./xls-rules.js", "XlsRules"), part("./xlsb-parts.js", "XlsbParts"),
    part("./xls-objects.js", "XlsObjects"),
    part("./ods-parts.js", "OdsParts"), part("./ods-cells.js", "OdsCells"), part("./xls-cells.js", "XlsCells"), part("./mend-file.js", "MendFile"), part("./vendor/xlsx.full.min.js", "XLSX"));
  if (node) module.exports = api;
  else root.BinarySheet = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (LegacyStyles, XlsRules, XlsbParts, XlsObjects, OdsParts, OdsCells, XlsCells, MendFile, XLSX) {
  "use strict";

  const MAX_REPEAT = 100000;

  function bytesOf(value) {
    if (!value) return new Uint8Array();
    if (value instanceof Uint8Array && value.byteOffset === 0 && value.byteLength === value.buffer.byteLength) {
      return value;
    }
    return new Uint8Array(value);
  }

  function record(view, offset) {
    if (offset + 4 > view.byteLength) return null;
    const op = view.getUint16(offset, true);
    const len = view.getUint16(offset + 2, true);
    if (offset + 4 + len > view.byteLength) return null;
    return { op, len, offset };
  }

  function biffHints(input) {
    const data = bytesOf(input);
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const sheets = [];
    let current = null;
    const finish = (sheet) => {
      if (!sheet?.frozen || !sheet.paneRecord) return;
      if (!sheet.paneRecord.rows && !sheet.paneRecord.cols) return;
      sheet.pane = sheet.paneRecord;
    };
    for (let offset = 0; offset + 4 <= data.length;) {
      const entry = record(view, offset);
      if (!entry || (entry.op === 0 && entry.len === 0)) break;
      if (entry.op === 0x0809 && entry.len >= 4) {
        finish(current);
        const kind = view.getUint16(offset + 6, true);
        current = kind === 0x0010
          ? { hiddenRows: [], pane: null, paneRecord: null, frozen: false, filtering: false }
          : null;
        if (current) sheets.push(current);
      } else if (current && entry.op === 0x0208 && entry.len >= 14) {
        const row = view.getUint16(offset + 4, true);
        const flags = view.getUint16(offset + 16, true);
        if (flags & 0x20) current.hiddenRows.push(row);
      } else if (current && entry.op === 0x009B) {
        current.filtering = true;
      } else if (current && entry.op === 0x0041 && entry.len >= 8) {
        current.paneRecord = {
          cols: view.getUint16(offset + 4, true),
          rows: view.getUint16(offset + 6, true),
          topRow: view.getUint16(offset + 8, true),
          topCol: view.getUint16(offset + 10, true),
        };
      } else if (current && entry.op === 0x023E && entry.len >= 2) {
        current.frozen = Boolean(view.getUint16(offset + 4, true) & 0x0008);
      }
      offset += 4 + entry.len;
    }
    finish(current);
    return sheets.map((sheet) => ({ hiddenRows: sheet.hiddenRows, pane: sheet.pane, filtering: sheet.filtering }));
  }

  function applyHints(workbook, hints) {
    const names = workbook?.SheetNames || [];
    hints.forEach((hint, index) => {
      const sheet = workbook?.Sheets?.[names[index]];
      if (!sheet || !hint) return;
      if (hint.hiddenRows?.length) {
        const rows = sheet["!rows"] ? sheet["!rows"].slice() : [];
        for (const row of hint.hiddenRows) {
          if (row >= MAX_REPEAT) continue;
          rows[row] = { ...(rows[row] || {}), hidden: true };
        }
        sheet["!rows"] = rows;
      }
      if (hint.pane) sheet["!pane"] = hint.pane;
      if (hint.filtering) sheet["!filtering"] = true;
    });
  }

  /** Where the records of each sheet start, in the order of the sheet names. */
  function sheetPlaces(data) {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const places = [];
    for (let offset = 0; ;) {
      const entry = record(view, offset);
      if (!entry || entry.op === 0x000a) return places;
      if (entry.op === 0x0085 && entry.len >= 4) places.push(view.getUint32(offset + 4, true));
      offset += 4 + entry.len;
    }
  }

  /** The package with the theme of an XLS file, or null when it has the theme of Excel itself. */
  function themeFile(data) {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const parts = [];
    let within = false;
    for (let offset = 0; ;) {
      const entry = record(view, offset);
      if (!entry || entry.op === 0x000a) break;
      const from = offset + 4;
      if (entry.op === 0x0896 && entry.len > 16) {
        within = !view.getUint32(from + 12, true);
        if (within) parts.push(data.subarray(from + 16, from + entry.len));
      } else if (within && entry.op === 0x087f && entry.len > 12) parts.push(data.subarray(from + 12, from + entry.len));
      else within = false;
      offset = from + entry.len;
    }
    return parts.length ? new Uint8Array(parts.flatMap((part) => Array.from(part))) : null;
  }

  function applyBiffStyles(workbook, data) {
    const styles = LegacyStyles.biffStyles(data, {
      rules: XlsRules.collector, objects: XlsObjects.collector, chart: XlsObjects.sheetChart, pictures: XlsObjects.readPictures,
    });
    const places = sheetPlaces(data);
    if (places.length !== workbook.SheetNames.length) return;
    places.forEach((place, index) => {
      const sheet = workbook.Sheets[workbook.SheetNames[index]];
      if (!sheet || !styles.has(place)) return;
      const { objects, ...found } = styles.get(place);
      sheet["!styles"] = found;
      if (objects) sheet["!drawings"] = objects;
    });
    workbook.pictures = styles.pictures;
    workbook.theme = themeFile(data);
  }

  function applyBiff(workbook) {
    if (workbook?.xlsContent) {
      applyHints(workbook, biffHints(workbook.xlsContent));
      applyBiffStyles(workbook, workbook.xlsContent);
      return;
    }
    const paths = workbook?.cfb?.FullPaths || [];
    const find = (name) => paths.findIndex((path) => path.toLowerCase().split("/").pop() === name);
    const index = find("workbook") >= 0 ? find("workbook") : find("book");
    const content = workbook?.cfb?.FileIndex?.[index]?.content;
    if (!content) return;
    const data = bytesOf(content);
    applyHints(workbook, biffHints(data));
    applyBiffStyles(workbook, data);
  }

  function attr(node, name) {
    if (!node?.getAttribute) return "";
    return node.getAttribute(name) || node.getAttribute(`table:${name}`) || "";
  }

  function repeated(node, countName) {
    const value = Number(attr(node, countName) || node.getAttribute(`table:${countName}`) || 1);
    if (!Number.isFinite(value) || value < 1) return 1;
    return Math.min(MAX_REPEAT, Math.floor(value));
  }

  function collapsed(node) {
    // LibreOffice marks the rows that a filter hides in a way of its own.
    return ["collapse", "filter"].includes(attr(node, "visibility"));
  }

  function walk(node, rowName, groupNames, into) {
    for (const child of Array.from(node?.children || [])) {
      if (child.localName === rowName) {
        const hide = collapsed(child);
        const count = repeated(child, rowName === "table-row" ? "number-rows-repeated" : "number-columns-repeated");
        for (let index = 0; index < count; index += 1) into.push(hide);
      } else if (groupNames.includes(child.localName)) {
        walk(child, rowName, groupNames, into);
      }
    }
  }

  function configValue(entry, name) {
    const item = Array.from(entry?.children || []).find((node) => node.localName === "config-item" && (
      node.getAttribute("config:name") === name || node.getAttribute("name") === name
    ));
    return item?.textContent?.trim() || "";
  }

  function parseXml(text) {
    const parsed = text ? new DOMParser().parseFromString(text, "application/xml") : null;
    return parsed && !parsed.getElementsByTagName("parsererror").length ? parsed : null;
  }

  function odsSheetHints(content, settings) {
    if (!content) return [];
    const tables = Array.from(content.getElementsByTagName("*")).filter((node) => node.localName === "table");
    const hints = tables.map((table) => {
      const hiddenRows = [];
      const filtering = Array.from(table.getElementsByTagName("*")).some((node) =>
        node.localName === "table-row" && attr(node, "visibility") === "filter");
      const rowFlags = [];
      walk(table, "table-row", ["table-row-group", "table-header-rows"], rowFlags);
      rowFlags.forEach((hidden, index) => {
        if (hidden) hiddenRows.push(index);
      });
      const colFlags = [];
      walk(table, "table-column", ["table-column-group", "table-header-columns"], colFlags);
      const hiddenCols = [];
      colFlags.forEach((hidden, index) => {
        if (hidden) hiddenCols.push(index);
      });
      return { hiddenRows, hiddenCols, pane: null, filtering };
    });
    if (!settings) return hints;
    const views = Array.from(settings.getElementsByTagName("*")).filter((node) => {
      if (node.localName !== "config-item-map-entry") return false;
      return configValue(node, "HorizontalSplitMode") || configValue(node, "VerticalSplitMode");
    });
    const tableNames = tables.map((table) => table.getAttribute("table:name") || table.getAttribute("name") || "");
    views.forEach((view, index) => {
      const name = view.getAttribute("config:name") || view.getAttribute("name") || "";
      const named = name ? tableNames.indexOf(name) : -1;
      const hint = hints[named >= 0 ? named : index];
      if (!hint) return;
      // A horizontal split line freezes rows. A vertical split line freezes columns.
      const rows = configValue(view, "HorizontalSplitMode") === "2"
        ? Number(configValue(view, "HorizontalSplitPosition"))
        : 0;
      const cols = configValue(view, "VerticalSplitMode") === "2"
        ? Number(configValue(view, "VerticalSplitPosition"))
        : 0;
      if ((rows > 0 || cols > 0) && Number.isFinite(rows) && Number.isFinite(cols)) {
        hint.pane = {
          rows: Math.max(0, rows),
          cols: Math.max(0, cols),
          topRow: Math.max(0, rows),
          topCol: Math.max(0, cols),
        };
      }
    });
    return hints;
  }

  function applyOdsHints(workbook, hints) {
    const names = workbook?.SheetNames || [];
    hints.forEach((hint, index) => {
      const sheet = workbook?.Sheets?.[names[index]];
      if (!sheet || !hint) return;
      if (hint.hiddenCols?.length) {
        const cols = sheet["!cols"] ? sheet["!cols"].slice() : [];
        for (const col of hint.hiddenCols) {
          cols[col] = { ...(cols[col] || {}), hidden: true };
        }
        sheet["!cols"] = cols;
      }
    });
    applyHints(workbook, hints);
  }

  async function inflateRaw(input, format = "deflate-raw") {
    if (typeof DecompressionStream !== "function") return null;
    const stream = new Blob([bytesOf(input)]).stream().pipeThrough(new DecompressionStream(format));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  /** Metafiles are compressed inside XLS files. */
  async function unpackPictures(pictures) {
    for (const picture of pictures || []) {
      if (!picture?.packed) continue;
      picture.packed = false;
      picture.data = await inflateRaw(picture.data, "deflate").catch(() => null);
    }
  }

  /** The bytes of the named files in a package, or of all of them. */
  async function zipFiles(input, names) {
    const data = bytesOf(input);
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    let end = -1;
    const min = Math.max(0, data.length - 22 - 65535);
    for (let offset = data.length - 22; offset >= min; offset -= 1) {
      if (view.getUint32(offset, true) === 0x06054b50) {
        end = offset;
        break;
      }
    }
    const found = new Map();
    if (end < 0) return found;
    const count = view.getUint16(end + 10, true);
    let cursor = view.getUint32(end + 16, true);
    const wanted = names && new Set(names);
    for (let index = 0; index < count && cursor + 46 <= data.length; index += 1) {
      if (view.getUint32(cursor, true) !== 0x02014b50) break;
      const method = view.getUint16(cursor + 10, true);
      const size = view.getUint32(cursor + 20, true);
      const nameLen = view.getUint16(cursor + 28, true);
      const extraLen = view.getUint16(cursor + 30, true);
      const commentLen = view.getUint16(cursor + 32, true);
      const local = view.getUint32(cursor + 42, true);
      const name = new TextDecoder().decode(data.subarray(cursor + 46, cursor + 46 + nameLen));
      cursor += 46 + nameLen + extraLen + commentLen;
      if ((wanted ? !wanted.has(name) : name.endsWith("/")) || local + 30 > data.length) continue;
      const localName = view.getUint16(local + 26, true);
      const localExtra = view.getUint16(local + 28, true);
      const start = local + 30 + localName + localExtra;
      const compressed = data.subarray(start, start + size);
      let raw = compressed;
      if (method === 8) {
        raw = await inflateRaw(compressed);
        if (!raw) continue;
      } else if (method !== 0) continue;
      found.set(name, raw);
    }
    return found;
  }

  async function zipText(input, names) {
    return new Map(Array.from(await zipFiles(input, names), ([name, raw]) => [name, new TextDecoder().decode(raw)]));
  }

  function applyOdsStyles(workbook, content, shared) {
    const sheets = workbook.SheetNames.map((name) => workbook.Sheets[name] || {});
    const sizes = sheets.map((sheet) => {
      const [, letters, row] = /([A-Z]+)(\d+)$/.exec(sheet["!ref"] || "") || [, "", 0];
      return { rows: Number(row), cols: Array.from(letters).reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0) };
    });
    LegacyStyles.odsStyles(content, shared, sizes, OdsParts.rulesOf).forEach((found, index) => {
      if (!sheets[index]) return;
      sheets[index]["!styles"] = found;
      if (found.widths.length) sheets[index]["!cols"] = Array.from(found.widths, (width) => (width ? { wpx: width } : {}));
      if (found.heights.length) sheets[index]["!rows"] = Array.from(found.heights, (height) => (height ? { hpt: height } : {}));
    });
  }

  const ODS_PARTS = ["META-INF/manifest.xml", "content.xml", "styles.xml", "meta.xml"];
  // Below this many letters SheetJS alone is fast enough.
  const LONG_ODS = 1000000;
  const LONG_XLS = 500000;

  /** Reads an ODS file with many plain cells in two steps, or returns null when that does not help. */
  async function readLongOds(input, options, shortest = LONG_ODS) {
    const parts = await zipFiles(input, ODS_PARTS);
    if (!parts.has("META-INF/manifest.xml") || (parts.get("content.xml")?.length || 0) < shortest) return null;
    const found = OdsCells.split(new TextDecoder().decode(parts.get("content.xml")));
    if (!found?.count) return null;
    parts.set("content.xml", new TextEncoder().encode(found.xml));
    const { CFB } = XLSX;
    const zip = CFB.utils.cfb_new();
    for (const [name, data] of parts) CFB.utils.cfb_add(zip, `/${name}`, data);
    const workbook = XLSX.read(CFB.write(zip, { fileType: "zip", type: "array" }), { ...options, type: "array" });
    if (!OdsCells.join(workbook, found.tables, XLSX.utils)) return null;
    workbook.odsContent = found.xml;
    return workbook;
  }

  /** Reads an XLS file with many plain cells in two steps, or returns null when that does not help. */
  function readLongXls(input, options, shortest = LONG_XLS) {
    const streams = XlsCells.streams(bytesOf(input));
    const content = streams?.get("Workbook");
    if (!content || content.length < shortest) return null;
    const found = XlsCells.split(content);
    if (!found?.count) return null;
    const { CFB } = XLSX;
    const file = CFB.utils.cfb_new();
    CFB.utils.cfb_add(file, "/Workbook", found.data);
    for (const [name, data] of streams) if (name.endsWith("SummaryInformation")) CFB.utils.cfb_add(file, `/${name}`, data);
    const workbook = XLSX.read(CFB.write(file, { type: "array" }), { ...options, bookFiles: false, type: "array" });
    if (!XlsCells.join(workbook, found, XLSX)) return null;
    workbook.xlsContent = content;
    return workbook;
  }

  /** Reads a workbook with SheetJS. The cells of large sheets are packed, so CellPack.unpack comes next. */
  async function read(source, options, kind) {
    const input = MendFile.fillLengths(source);
    if (kind === "ods" || kind === "xls") {
      try {
        const workbook = kind === "ods" ? await readLongOds(input, options) : readLongXls(input, options);
        if (workbook) return workbook;
      } catch (error) {
        // SheetJS reads the whole file, and its message tells what is wrong with it.
        console.warn("Could not read the cells ahead:", error);
      }
    }
    try {
      return XLSX.read(input, options);
    } catch (error) {
      const workbook = await readMended(input, options, kind, String(error?.message || error)).catch(() => null);
      if (workbook) return workbook;
      throw error;
    }
  }

  /** Reads a file that SheetJS refuses for something that does not matter, or returns null. */
  async function readMended(input, options, kind, message) {
    if (kind === "xls") return MendFile.readXls(input, options, message);
    const parts = await zipFiles(input);
    return parts.size ? MendFile.readParts(parts, kind, options, message) : null;
  }

  async function applyOds(workbook, input) {
    const files = await zipText(input, workbook.odsContent ? ["styles.xml", "settings.xml"] : ["content.xml", "styles.xml", "settings.xml"]);
    if (workbook.odsContent) files.set("content.xml", workbook.odsContent);
    delete workbook.odsContent;
    const [content, shared, settings] = ["content.xml", "styles.xml", "settings.xml"].map((name) => parseXml(files.get(name)));
    if (!content) return;
    applyOdsStyles(workbook, content, shared);
    applyOdsHints(workbook, odsSheetHints(content, settings));
    const paths = OdsParts.neededPaths(content, shared);
    const [body] = Array.from(content.getElementsByTagName("*")).filter((node) => node.localName === "spreadsheet");
    const tables = Array.from(body?.childNodes || []).filter((node) => node.localName === "table");
    const { sheets, pictures } = OdsParts.objectsOf(tables, await zipFiles(input, paths), parseXml, LegacyStyles.odsStyleBook(content, shared));
    sheets.forEach((drawings, index) => {
      const sheet = workbook.Sheets[workbook.SheetNames[index]];
      if (sheet) sheet["!drawings"] = drawings;
    });
    workbook.pictures = pictures;
  }

  async function prepare(workbook, input, kind) {
    try {
      if (kind === "xls") {
        applyBiff(workbook);
        await unpackPictures(workbook.pictures);
      }
      if (kind === "xlsb") XlsbParts.addParts(workbook?.files);
      // A worker cannot read XML, so the page does this part.
      if (kind === "ods" && input && typeof DOMParser !== "undefined") await applyOds(workbook, input);
    } catch (error) {
      console.warn("Failed to read hidden rows, frozen panes, or formatting:", error);
    }
    // Nothing uses these, and they take time to hand over from the worker.
    if (workbook) for (const part of ["cfb", "xlsContent", "Strings", "Preamble"]) delete workbook[part];
    return workbook;
  }

  return {
    biffHints,
    applyBiff,
    odsSheetHints: (content, settings) => odsSheetHints(parseXml(content), parseXml(settings)),
    applyOdsHints,
    read,
    readLongOds,
    readLongXls,
    prepare,
    zipText,
  };
});
