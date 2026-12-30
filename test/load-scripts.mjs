import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import vm from "node:vm";
import { DOMParser } from "@xmldom/xmldom";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");

let blobSequence = 0;
const urlApi = {
  createObjectURL: () => `blob:test-${++blobSequence}`,
  revokeObjectURL: () => {},
};

const context = vm.createContext({
  window: {},
  DOMParser,
  TextDecoder,
  TextEncoder,
  URL: urlApi,
  Blob,
  XLSX,
  console,
});
context.window = context;

for (const path of ["docs/vendor/metafile.js", "docs/ooxml.js", "docs/legacy-styles.js", "docs/cell-rules.js", "docs/formula-parser.js", "docs/formula-functions.js", "docs/formula-calc.js", "docs/sheet-logic.js", "docs/chart-view.js", "docs/shape-presets.js", "docs/shape-depth.js", "docs/shape-effects.js", "docs/shape-view.js", "docs/word-art.js", "docs/cell-objects.js", "docs/table-styles.js", "docs/cell-styles.js"]) {
  vm.runInContext(readFileSync(new URL(`../${path}`, import.meta.url), "utf8"), context, { filename: path });
}

export { XLSX };
export const CellObjects = context.window.CellObjects;
export const CellStyles = context.window.CellStyles;

export function data(value) {
  return JSON.parse(JSON.stringify(value));
}
