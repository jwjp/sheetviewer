// Streams CSV, TSV, and TXT into rows of text. Values are not parsed as
// numbers or formulas, matching the viewer's raw text read.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.CsvText = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  function openReader(text, delimiter, options = {}) {
    const source = String(text ?? "");
    const maxRows = options.maxRows ?? 1000000;
    const maxCols = options.maxCols ?? 1024;
    const rows = [];
    let cols = 0;
    let totalRows = 0;
    let storedValues = 0;
    let i = 0;
    const end = source.length;
    let fieldStart = 0;
    let parts = [];
    let row = [];
    let fieldCount = 0;
    let inQuotes = false;
    let truncatedCols = false;
    let finished = false;

    function takeField() {
      const slice = source.slice(fieldStart, i);
      const value = parts.length ? parts.join("") + slice : slice;
      parts = [];
      fieldStart = i;
      return value;
    }

    function pushField() {
      fieldCount += 1;
      if (rows.length < maxRows && fieldCount <= maxCols) row.push(takeField());
      else {
        if (fieldCount > maxCols) truncatedCols = true;
        parts = [];
        fieldStart = i;
      }
    }

    function pushRow() {
      if (fieldCount > cols) cols = fieldCount;
      if (rows.length < maxRows) {
        let width = row.length;
        while (width > 0 && row[width - 1] === "") width -= 1;
        let values = 0;
        for (let c = 0; c < width; c += 1) if (row[c] !== "") values += 1;
        rows.push(width === row.length ? row : row.slice(0, width));
        storedValues += values;
      }
      totalRows += 1;
      row = [];
      fieldCount = 0;
    }

    function finishTail() {
      if (finished) return;
      finished = true;
      if (!end) {
        totalRows = 1;
        cols = Math.max(cols, 1);
        return;
      }
      if (inQuotes || fieldCount > 0 || fieldStart < i || parts.length) {
        pushField();
        pushRow();
      }
      if (!totalRows) {
        totalRows = 1;
        cols = Math.max(cols, 1);
      }
    }

    return {
      read(budget) {
        if (finished) return { done: true };
        const stop = totalRows + (budget > 0 ? budget : 1);
        while (i < end && totalRows < stop) {
          if (inQuotes) {
            const quote = source.indexOf('"', i);
            if (quote < 0) {
              i = end;
              break;
            }
            if (source[quote + 1] === '"') {
              parts.push(source.slice(fieldStart, quote), '"');
              i = quote + 2;
              fieldStart = i;
              continue;
            }
            parts.push(source.slice(fieldStart, quote));
            i = quote + 1;
            fieldStart = i;
            inQuotes = false;
            continue;
          }
          let next = i;
          while (next < end) {
            const ch = source[next];
            if (ch === delimiter || ch === '"' || ch === "\n" || ch === "\r") break;
            next += 1;
          }
          i = next;
          if (i >= end) break;
          const ch = source[i];
          if (ch === '"') {
            if (i === fieldStart && parts.length === 0) {
              inQuotes = true;
              i += 1;
              fieldStart = i;
              continue;
            }
            i += 1;
            continue;
          }
          if (ch === delimiter) {
            pushField();
            i += 1;
            fieldStart = i;
            continue;
          }
          pushField();
          pushRow();
          i += ch === "\r" && source[i + 1] === "\n" ? 2 : 1;
          fieldStart = i;
        }
        if (i < end) return { done: false };
        finishTail();
        return { done: true };
      },
      result() {
        finishTail();
        return {
          rows,
          cols,
          totalRows,
          storedValues,
          truncatedRows: totalRows > rows.length,
          truncatedCols,
        };
      },
    };
  }

  function parseDelimited(text, delimiter, options) {
    const reader = openReader(text, delimiter, options);
    while (!reader.read(65536).done) {
      // One call is enough for a full parse. The loop covers a later budget change.
    }
    return reader.result();
  }

  function textMatches(rows, query, options = {}) {
    const matchCase = Boolean(options.matchCase);
    const wholeCell = Boolean(options.wholeCell);
    const limit = options.limit ?? 100000;
    const needle = matchCase ? query : String(query).toLocaleLowerCase();
    const matches = [];
    let truncated = false;
    for (let r = 0; r < rows.length; r += 1) {
      const row = rows[r];
      if (!row) continue;
      for (let c = 0; c < row.length; c += 1) {
        const value = row[c];
        if (!value) continue;
        const hay = matchCase ? value : value.toLocaleLowerCase();
        if (wholeCell ? hay !== needle : !hay.includes(needle)) continue;
        if (matches.length === limit) {
          truncated = true;
          return { matches, truncated };
        }
        matches.push({ r, c });
      }
    }
    return { matches, truncated };
  }

  const ENCODINGS = [
    "utf-8", "euc-kr", "utf-16le", "utf-16be", "shift_jis", "gb18030", "big5", "windows-1252",
  ];

  // UTF-16 without a byte order mark leaves a zero in every other byte of ASCII text.
  function utf16Order(bytes) {
    const end = Math.min(bytes.length, 4096) & ~1;
    if (end < 4) return "";
    let even = 0;
    let odd = 0;
    for (let i = 0; i < end; i += 2) {
      if (bytes[i] === 0) even += 1;
      if (bytes[i + 1] === 0) odd += 1;
    }
    const pairs = end / 2;
    if (odd > pairs * 0.3 && even < pairs * 0.02) return "utf-16le";
    if (even > pairs * 0.3 && odd < pairs * 0.02) return "utf-16be";
    return "";
  }

  function decodeCsv(buffer, encoding = "") {
    const bytes = new Uint8Array(buffer);
    if (ENCODINGS.includes(encoding)) return new TextDecoder(encoding).decode(bytes);
    if (bytes[0] === 0xff && bytes[1] === 0xfe)
      return new TextDecoder("utf-16le").decode(bytes);
    if (bytes[0] === 0xfe && bytes[1] === 0xff)
      return new TextDecoder("utf-16be").decode(bytes);
    const order = utf16Order(bytes);
    if (order) return new TextDecoder(order).decode(bytes);
    try {
      return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch {
      return new TextDecoder("euc-kr").decode(bytes);
    }
  }

  function detectDelimiter(text, ext) {
    if (ext === "tsv") return "\t";
    const sample = text.slice(0, 65536).split(/\r\n|\r|\n/).slice(0, 8).join("\n");
    const candidates = [",", "\t", ";", "|"];
    let best = ",",
      bestCount = 0;
    for (const delimiter of candidates) {
      let count = 0,
        quoted = false;
      for (let i = 0; i < sample.length; i++) {
        if (sample[i] === '"') {
          if (quoted && sample[i + 1] === '"') i++;
          else quoted = !quoted;
        } else if (!quoted && sample[i] === delimiter) count++;
      }
      if (count > bestCount) {
        best = delimiter;
        bestCount = count;
      }
    }
    return best;
  }

  // Excel writes and reads a first line such as "sep=;" as a setting, not as data.
  function prepareText(buffer, ext, options = {}) {
    let text = decodeCsv(buffer, options.encoding).replace(/^\uFEFF/, "");
    const hint = /^"?sep=([^\r\n"])"?(?:\r\n|\r|\n)/i.exec(text);
    if (hint) text = text.slice(hint[0].length);
    return { text, delimiter: options.delimiter || hint?.[1] || detectDelimiter(text, ext) };
  }

  // Reads a plain decimal number, with optional thousands separators, for statistics.
  function numericText(value) {
    const text = value.trim();
    if (!text || text.length > 40) return null;
    const first = text.charCodeAt(0);
    // Most text fails on its first character: only + - . and digits can start a number.
    if (!((first >= 48 && first <= 57) || first === 43 || first === 45 || first === 46)) return null;
    if (!/^[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?(?:[eE][-+]?\d+)?$/.test(text) || !/\d/.test(text))
      return null;
    const number = Number(text.replaceAll(",", ""));
    return Number.isFinite(number) ? number : null;
  }

  function csvField(value) {
    return /[",\r\n]/.test(value) ? `"${value.replaceAll('"', '""')}"` : value;
  }

  // Yields CSV text in chunks so a tall sheet does not become one string first.
  function* csvChunks({
    rowLimit,
    colLimit,
    hiddenRow = () => false,
    hiddenCol = () => false,
    cellAt,
    rowsPerChunk = 2000,
  }) {
    let lines = [];
    let pendingBlank = [];
    let started = false;
    const takeChunk = () => {
      const chunk = `${started ? "" : "\uFEFF"}${lines.join("")}`;
      started = true;
      lines = [];
      return chunk;
    };
    for (let r = 0; r < rowLimit; r += 1) {
      if (hiddenRow(r)) continue;
      const values = [];
      let last = -1;
      for (let c = 0; c < colLimit; c += 1) {
        if (hiddenCol(c)) continue;
        const text = cellAt(r, c) || "";
        values.push(csvField(text));
        if (text) last = values.length;
      }
      const line = `${last >= 0 ? values.slice(0, last).join(",") : ""}\r\n`;
      if (last < 0) {
        pendingBlank.push(line);
        continue;
      }
      for (const blank of pendingBlank) lines.push(blank);
      lines.push(line);
      pendingBlank = [];
      if (lines.length >= rowsPerChunk) yield takeChunk();
    }
    if (lines.length) yield takeChunk();
  }

  return {
    csvField, csvChunks, decodeCsv, detectDelimiter, numericText, openReader, parseDelimited,
    prepareText, textMatches,
  };
});
