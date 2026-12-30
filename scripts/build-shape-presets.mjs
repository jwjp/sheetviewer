// Writes docs/shape-presets.js from presetShapeDefinitions.xml, which is part of the standard
// ECMA-376 (Office Open XML, part 1, the electronic addenda). It is only needed when that changes:
//   node scripts/build-shape-presets.mjs <path to presetShapeDefinitions.xml>
import { DOMParser } from "@xmldom/xmldom";
import { readFile, writeFile } from "node:fs/promises";

const document = new DOMParser().parseFromString(await readFile(process.argv[2], "utf8"), "application/xml");
const kids = (node) => Array.from(node?.childNodes || []).filter((child) => child.nodeType === 1);
const named = (node, name) => kids(node).find((child) => child.localName === name);
const words = (node, names) => names.map((name) => node.getAttribute(name)).join(" ");
const guides = (list) => kids(list).map((node) => `${node.getAttribute("name")} ${node.getAttribute("fmla").replace(/\s+/g, " ")}`).join(";");
const LETTERS = { moveTo: "M", lnTo: "L", cubicBezTo: "C", quadBezTo: "Q" };

function commands(path) {
  return kids(path).map((step) => {
    if (step.localName === "close") return "Z";
    if (step.localName === "arcTo") return `A ${words(step, ["wR", "hR", "stAng", "swAng"])}`;
    return `${LETTERS[step.localName]} ${kids(step).map((point) => words(point, ["x", "y"])).join(" ")}`;
  }).join(";");
}

const lines = kids(document.documentElement).map((shape) => {
  const paths = kids(named(shape, "pathLst")).map((path) =>
    `${path.getAttribute("w") || 0} ${path.getAttribute("h") || 0} ${path.getAttribute("fill") || "norm"} ${path.getAttribute("stroke") === "false" ? 0 : 1};${commands(path)}`);
  const text = named(shape, "rect");
  return `    ${JSON.stringify(shape.localName)}: ${JSON.stringify([
    guides(named(shape, "avLst")), guides(named(shape, "gdLst")), text ? words(text, ["l", "t", "r", "b"]) : "", ...paths].join("|"))},`;
});

await writeFile(new URL("../docs/shape-presets.js", import.meta.url), `// The preset shapes of Office drawings, as ECMA-376 defines them (from the copy
// that Apache POI distributes under the Apache License 2.0, in a compact form). Built by scripts/build-shape-presets.mjs.
// Parts are divided by "|": the adjustable numbers, the guides, the place of the text, and the paths.
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.ShapePresets = factory();
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  return {
${lines.join("\n")}
  };
});
`);
console.log(`${lines.length} shapes`);
