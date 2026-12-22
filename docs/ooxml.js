// Shared OOXML path and package-relationship helpers.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.Ooxml = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";

  function resolve(base, target) {
    if (!target || /^[a-z]+:/i.test(target)) return null;
    const parts = (target.startsWith("/")
      ? target.slice(1)
      : `${base.slice(0, base.lastIndexOf("/") + 1)}${target}`).split("/");
    const clean = [];
    for (const part of parts) {
      if (part === "..") clean.pop();
      else if (part && part !== ".") clean.push(part);
    }
    return clean.join("/");
  }

  function parseXml(source) {
    if (!source || typeof DOMParser === "undefined") return null;
    const document = new DOMParser().parseFromString(source, "application/xml");
    return document.getElementsByTagName("parsererror").length ? null : document;
  }

  function packageRelations(document) {
    const result = new Map();
    if (!document) return result;
    const nodes = document.getElementsByTagNameNS
      ? document.getElementsByTagNameNS(PKG_REL, "Relationship")
      : [];
    for (const node of Array.from(nodes || [])) {
      if (node.getAttribute("TargetMode") === "External") continue;
      result.set(node.getAttribute("Id"), {
        target: node.getAttribute("Target"),
        type: node.getAttribute("Type"),
      });
    }
    return result;
  }

  return { resolve, parseXml, packageRelations };
});
