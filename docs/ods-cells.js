// Reads the plain cells of an ODS file ahead of SheetJS, which needs many times as long for them.
// What is left is a short document with the same styles, rows, and columns and all other cells,
// so everything that is not a plain number or text is still read by SheetJS.
// Loaded as a classic script in the page and the worker, and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.OdsCells = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const TABLE = "<table:table ";
  const ROW = "<table:table-row";
  const ROW_END = "</table:table-row>";
  const CELL = "<table:table-cell";
  const PLAIN_END = "</text:p></table:table-cell>";
  const NUMBERS = new Set(["float", "percentage", "currency"]);
  const names = [];

  function columnName(index) {
    if (!names[index]) {
      let name = "";
      for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26)) name = String.fromCharCode(65 + ((value - 1) % 26)) + name;
      names[index] = name;
    }
    return names[index];
  }

  /** The kind and style of a cell with these attributes, or null when there is more to it. */
  function kindOf(attributes) {
    const found = { type: "", style: "" };
    let shown = "";
    const rest = attributes.replace(/\s+([\w:-]+)="([^"]*)"/g, (whole, name, value) => {
      if (name === "table:style-name") found.style = value;
      else if (name === "office:value-type") found.type = value;
      else if (name === "calcext:value-type") shown = value;
      else if (name !== "office:currency") return whole;
      return "";
    });
    const plain = !rest.trim() && (found.type === "string" || found.type === "date" || NUMBERS.has(found.type)) && (!shown || shown === found.type);
    return plain ? found : null;
  }

  // SheetJS joins spaces and reads entities, so text with any of these is left to it.
  const isPlainText = (text) => text !== "" && !/[&\t\r\n]|  |^ | $|_x/.test(text);

  /** The number of a day such as 2026-12-30, or NaN for anything else, such as a day with a time. */
  function dayOf(text) {
    const [, year, month, day] = /^(\d{4})-(\d\d)-(\d\d)$/.exec(text) || [];
    // Excel counts a day too many up to February 1900, which is left to SheetJS.
    return Number(year) > 1900 ? Date.UTC(year, month - 1, day) / 86400000 + 25569 : NaN;
  }

  const repeated = (tag, name) => Number(new RegExp(`\\stable:number-${name}-repeated="(\\d+)"`).exec(tag)?.[1]) || 1;

  /**
   * Takes the plain cells out of content.xml. Returns { xml, tables, count }, where a table has
   * the lists keys, cells, and styles, or null when the document is built in an unusual way.
   */
  function split(content) {
    const first = content.indexOf(TABLE);
    if (first < 0 || content.includes("<!--") || content.includes("<![CDATA[") || content.includes("<table:tracked-changes") ||
        content.includes("table:is-sub-table") || content.includes('"1904-01-01"')) return null;
    // Groups of rows give every row a level, which SheetJS does not give to rows that are written as one.
    const mayJoin = !content.includes("<table:table-row-group");
    const kinds = new Map();
    const seen = new Set();
    const tables = [];
    const out = [content.slice(0, first)];
    let count = 0;
    let at = first;

    function readRow(row, r, table) {
      const parts = [];
      let from = 0;
      let c = 0;
      let run = 0;
      let runStyle = "";
      let bare = true;
      const endRun = () => {
        if (run) parts.push(`${CELL}${runStyle && ` table:style-name="${runStyle}"`}${run > 1 ? ` table:number-columns-repeated="${run}"` : ""}/>`);
        run = 0;
      };
      while (from < row.length) {
        if (!row.startsWith("<table:", from)) {
          // Spaces between the cells.
          const next = row.indexOf("<table:", from);
          if (row.slice(from, next < 0 ? row.length : next).trim()) return null;
          if (next < 0) break;
          from = next;
        }
        const close = row.indexOf(">", from);
        const tag = row.slice(from, close + 1);
        const covered = tag.startsWith("<table:covered-table-cell");
        if (!covered && !tag.startsWith(CELL)) return null;
        let end = close + 1;
        if (!tag.endsWith("/>")) {
          if (!covered && row.startsWith("<text:p>", end)) {
            const start = end + 8;
            const stop = row.indexOf("<", start);
            if (row.startsWith(PLAIN_END, stop)) {
              const text = row.slice(start, stop);
              const dated = tag.indexOf(' office:date-value="');
              const place = dated < 0 ? tag.indexOf(' office:value="') : dated;
              const inside = place + (dated < 0 ? 15 : 20);
              const after = place < 0 ? -1 : tag.indexOf('"', inside);
              const key = place < 0 ? tag.slice(CELL.length, -1) : tag.slice(CELL.length, place) + tag.slice(after + 1, -1);
              let kind = kinds.get(key);
              if (kind === undefined) kinds.set(key, kind = kindOf(key));
              const written = place < 0 ? "" : tag.slice(inside, after);
              const number = dated < 0 ? parseFloat(written) : dayOf(written);
              if (kind && isPlainText(text) && (kind.type === "string" ? place < 0 : Number.isFinite(number) && (kind.type === "date") === (dated >= 0))) {
                // SheetJS reads the first cell of every style, which tells the number format of the others.
                // A day without a format of its own gets one from SheetJS, so days have a first cell of their own.
                const like = kind.type === "date" ? `${kind.style} date` : kind.style;
                if (seen.has(like)) {
                  if (run && runStyle !== kind.style) endRun();
                  runStyle = kind.style;
                  run += 1;
                  table.keys.push(columnName(c) + (r + 1));
                  table.cells.push(kind.type === "string" ? { t: "s", v: text, w: text }
                    : { t: "n", v: number, w: text });
                  table.styles.push(like);
                  table.top = Math.min(table.top, r);
                  table.left = Math.min(table.left, c);
                  table.bottom = r;
                  table.right = Math.max(table.right, c);
                  count += 1;
                  c += 1;
                  from = stop + PLAIN_END.length;
                  continue;
                }
                seen.add(like);
                table.samples.set(like, columnName(c) + (r + 1));
              }
            }
          }
          const ending = covered ? "</table:covered-table-cell>" : "</table:table-cell>";
          const last = row.indexOf(ending, end);
          if (last < 0) return null;
          end = last + ending.length;
          bare = false;
        }
        endRun();
        parts.push(row.slice(from, end));
        c += repeated(tag, "columns");
        from = end;
      }
      endRun();
      return { text: parts.join(""), bare };
    }

    while (at < content.length) {
      const start = content.indexOf(TABLE, at);
      if (start < 0) break;
      const end = content.indexOf("</table:table>", start);
      if (end < 0) return null;
      out.push(content.slice(at, start));
      const table = { keys: [], cells: [], styles: [], samples: new Map(), top: Infinity, left: Infinity, bottom: -1, right: -1 };
      tables.push(table);
      let place = start;
      let r = 0;
      let joined = "";
      let times = 0;
      const endRows = () => {
        if (times) out.push(joined.replace(ROW, times > 1 ? `${ROW} table:number-rows-repeated="${times}"` : ROW));
        times = 0;
      };
      while (place < end) {
        const open = content.indexOf(ROW, place);
        if (open < 0 || open >= end) break;
        // "table-rows" and "table-row-group" start in the same way.
        const next = content[open + ROW.length];
        const close = content.indexOf(">", open);
        if (next !== " " && next !== ">" && next !== "/") {
          endRows();
          out.push(content.slice(place, close + 1));
          place = close + 1;
          continue;
        }
        const between = content.slice(place, open);
        if (between.trim()) {
          endRows();
          out.push(between);
        }
        const tag = content.slice(open, close + 1);
        const rows = repeated(tag, "rows");
        if (tag.endsWith("/>")) {
          endRows();
          out.push(tag);
          place = close + 1;
        } else {
          const last = content.indexOf(ROW_END, close);
          if (last < 0 || last > end) return null;
          place = last + ROW_END.length;
          const read = rows === 1 ? readRow(content.slice(close + 1, last), r, table) : null;
          if (rows === 1 && !read) return null;
          const text = read ? `${tag}${read.text}${ROW_END}` : content.slice(open, place);
          if (mayJoin && read?.bare && times && text === joined) times += 1;
          else {
            endRows();
            if (mayJoin && read?.bare) [joined, times] = [text, 1];
            else out.push(text);
          }
        }
        r += rows;
      }
      endRows();
      out.push(content.slice(place, end));
      at = end;
    }
    out.push(content.slice(at));
    return { xml: out.join(""), tables, count };
  }

  /** Puts the cells back into the workbook that SheetJS made of the rest. False when it does not fit. */
  function join(workbook, tables, utils) {
    if (workbook.SheetNames.length !== tables.length || new Set(workbook.SheetNames).size !== tables.length) return false;
    const formats = new Map();
    tables.forEach((table, index) => {
      for (const [style, address] of table.samples) formats.set(style, workbook.Sheets[workbook.SheetNames[index]][address]?.z);
    });
    tables.forEach((table, index) => {
      if (!table.keys.length) return;
      const name = workbook.SheetNames[index];
      const old = workbook.Sheets[name];
      const rest = Object.keys(old).filter((key) => key[0] !== "!");
      const sheet = {};
      let next = 0;
      let waiting = rest.length ? utils.decode_cell(rest[0]) : null;
      // Both lists go row by row, and so does the sheet that they make.
      table.keys.forEach((key, place) => {
        if (waiting) {
          const { r, c } = utils.decode_cell(key);
          while (waiting && (waiting.r < r || (waiting.r === r && waiting.c < c))) {
            sheet[rest[next]] = old[rest[next]];
            next += 1;
            waiting = next < rest.length ? utils.decode_cell(rest[next]) : null;
          }
        }
        const cell = table.cells[place];
        const format = formats.get(table.styles[place]);
        if (format) cell.z = format;
        sheet[key] = cell;
      });
      for (; next < rest.length; next += 1) sheet[rest[next]] = old[rest[next]];
      for (const key of Object.keys(old)) if (key[0] === "!") sheet[key] = old[key];
      const area = { s: { r: table.top, c: table.left }, e: { r: table.bottom, c: table.right } };
      if (rest.length && old["!ref"]) {
        const known = utils.decode_range(old["!ref"]);
        area.s = { r: Math.min(area.s.r, known.s.r), c: Math.min(area.s.c, known.s.c) };
        area.e = { r: Math.max(area.e.r, known.e.r), c: Math.max(area.e.c, known.e.c) };
      }
      sheet["!ref"] = utils.encode_range(area);
      workbook.Sheets[name] = sheet;
    });
    return true;
  }

  return { split, join };
});
