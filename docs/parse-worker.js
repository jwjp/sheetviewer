/* Parses a workbook off the UI thread. The page falls back to the main thread
   when this worker cannot start or its result cannot be transferred. */
"use strict";

self.importScripts("./vendor/xlsx.full.min.js", "./legacy-styles.js", "./binary-formula.js",
  "./xls-rules.js", "./shape-view.js", "./xls-objects.js", "./xlsb-parts.js", "./ods-parts.js", "./cell-pack.js", "./ods-cells.js", "./xls-cells.js", "./mend-file.js", "./binary-sheet.js");

function plainClone(value, seen = new WeakSet(), depth = 0) {
  if (value == null || typeof value === "number" || typeof value === "string" || typeof value === "boolean") {
    return value;
  }
  if (ArrayBuffer.isView(value)) return value;
  if (typeof value !== "object" || depth > 8) return undefined;
  if (seen.has(value)) return undefined;
  seen.add(value);
  if (Array.isArray(value)) {
    return value.map((item) => plainClone(item, seen, depth + 1));
  }
  const copy = {};
  for (const key of Object.keys(value)) {
    const next = plainClone(value[key], seen, depth + 1);
    if (next !== undefined) copy[key] = next;
  }
  return copy;
}

self.onmessage = async (event) => {
  const data = event.data || {};
  self.postMessage({ started: true });
  try {
    const workbook = await self.BinarySheet.read(data.input, data.options, data.kind);
    await self.BinarySheet.prepare(workbook, data.input, data.kind);
    const lists = self.CellPack.pack(workbook);
    try {
      self.postMessage({ workbook }, lists);
    } catch {
      try {
        self.postMessage({ workbook: plainClone(workbook) });
      } catch {
        self.postMessage({ fallback: true });
      }
    }
  } catch (error) {
    self.postMessage({
      error: error && error.message ? error.message : "The workbook could not be parsed.",
    });
  }
};
