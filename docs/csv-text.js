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

  function decodeCsv(buffer) {
    const bytes = new Uint8Array(buffer);
    if (bytes[0] === 0xff && bytes[1] === 0xfe)
      return new TextDecoder("utf-16le").decode(bytes);
    if (bytes[0] === 0xfe && bytes[1] === 0xff)
      return new TextDecoder("utf-16be").decode(bytes);
    try {
      return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch {
      return new TextDecoder("euc-kr").decode(bytes);
    }
  }

  function detectDelimiter(text, ext) {
    if (ext === "tsv") return "\t";
    const sample = text.split(/\r?\n/).slice(0, 8).join("\n");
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

  function csvField(value) {
    return /[",\r\n]/.test(value) ? `"${value.replaceAll('"', '""')}"` : value;
  }

  // Yields CSV text in chunks so a tall sheet does not become one string first.
  function csvChunks({
    rowLimit,
    colLimit,
    hiddenRow = () => false,
    hiddenCol = () => false,
    cellAt,
    rowsPerChunk = 2000,
  }) {
    const chunks = [];
    let lines = [];
    let pendingBlank = [];
    let started = false;
    const pushChunk = () => {
      if (!lines.length) return;
      chunks.push(`${started ? "" : "\uFEFF"}${lines.join("")}`);
      started = true;
      lines = [];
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
      lines.push(...pendingBlank, line);
      pendingBlank = [];
      if (lines.length >= rowsPerChunk) pushChunk();
    }
    pushChunk();
    return chunks;
  }

  return { csvField, csvChunks, decodeCsv, detectDelimiter, openReader, parseDelimited, textMatches };
});
