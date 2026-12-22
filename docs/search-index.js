// Builds the per-sheet text index used by workbook search.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.SearchIndex = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  async function build(sheet, options) {
    const maxRows = options.maxRows;
    const maxCols = options.maxCols;
    const columnName = options.columnName;
    const cellText = options.cellText;
    const formulaText = options.formulaText;
    const yieldEvery = options.yieldEvery || 0;
    const pause = options.yield;
    const text = sheet?.["!text"];
    if (text) {
      if (text.storedValues > maxRows) return null;
      const entries = [];
      const rows = text.rows || [];
      for (let r = 0; r < rows.length; r += 1) {
        const row = rows[r];
        if (row) {
          for (let c = 0; c < row.length; c += 1) {
            const value = row[c];
            if (!value) continue;
            entries.push({
              address: `${columnName(c)}${r + 1}`,
              r,
              c,
              value,
              valueFold: value.toLocaleLowerCase(),
              formula: "",
              formulaFold: "",
            });
          }
        }
        if (pause && yieldEvery && r % yieldEvery === yieldEvery - 1) await pause();
      }
      return entries;
    }
    const entries = [];
    const keys = Object.keys(sheet || {});
    for (let index = 0; index < keys.length; index += 1) {
      const address = keys[index];
      if (address[0] === "!") continue;
      let coordinate;
      try {
        coordinate = options.decodeCell(address);
      } catch {
        continue;
      }
      if (coordinate.r >= maxRows || coordinate.c >= maxCols) continue;
      const cell = sheet[address];
      const value = cellText(cell, coordinate);
      const formula = formulaText(cell, coordinate);
      if (!value && !formula) continue;
      entries.push({
        address,
        r: coordinate.r,
        c: coordinate.c,
        value,
        valueFold: value.toLocaleLowerCase(),
        formula,
        formulaFold: formula.toLocaleLowerCase(),
      });
      if (pause && yieldEvery && index % yieldEvery === yieldEvery - 1) await pause();
    }
    return entries;
  }

  return { build };
});
