// Splits the used range into fixed print pages.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.PrintPages = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  function visibleIndexes(count, hidden) {
    const indexes = [];
    for (let index = 0; index < count; index += 1) {
      if (!hidden(index)) indexes.push(index);
    }
    return indexes;
  }

  function plan({
    rowCount,
    colCount,
    hiddenRow,
    hiddenCol,
    rowsPerPage = 32,
    colsPerPage = 8,
    maxPages = 40,
  }) {
    const rows = visibleIndexes(rowCount, hiddenRow);
    const cols = visibleIndexes(colCount, hiddenCol);
    const pages = [];
    let truncated = false;
    for (let rowStart = 0; rowStart < rows.length; rowStart += rowsPerPage) {
      for (let colStart = 0; colStart < cols.length; colStart += colsPerPage) {
        if (pages.length >= maxPages) {
          truncated = true;
          break;
        }
        pages.push({
          rows: rows.slice(rowStart, rowStart + rowsPerPage),
          cols: cols.slice(colStart, colStart + colsPerPage),
        });
      }
      if (truncated) break;
    }
    return {
      pages,
      truncated,
      rowCount: rows.length,
      colCount: cols.length,
    };
  }

  return { plan };
});
