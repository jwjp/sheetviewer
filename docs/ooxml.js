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

  // ---- Parts of a package, each read once ----

  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const documents = new WeakMap();
  const STRICT = "http://purl.oclc.org/ooxml/";
  const STRICT_NAMES = /http:\/\/purl\.oclc\.org\/ooxml\/(\w+)\/(\w+)/g;

  function textOf(files, path) {
    const content = files?.[path]?.content;
    if (!content) return "";
    const text = typeof content === "string" ? content : new TextDecoder().decode(content);
    // "Strict" workbooks use other names for the same namespaces.
    return text.slice(0, 4000).includes(STRICT) ? text.replace(STRICT_NAMES, "http://schemas.openxmlformats.org/$1/2006/$2") : text;
  }

  /**
   * Where the rows of a worksheet are in its text. Null when the text is written in a way that
   * only a full reader understands, such as with a prefix on every name.
   */
  function rowsIn(source) {
    const start = source.indexOf("<sheetData>");
    const end = source.indexOf("</sheetData>", start);
    if (start < 0 || end < 0) return null;
    const mark = source.indexOf("<!", start);
    return mark >= 0 && mark < end ? null : { start: start + 11, end };
  }

  /** The text of a worksheet with its rows but without its cells, which are most of a large file. */
  function withoutCells(source) {
    const rows = rowsIn(source);
    if (!rows) return source;
    const marks = source.slice(rows.start, rows.end).match(/<row\s[^>]*>/g) || [];
    return `${source.slice(0, rows.start)}${marks.map((mark) => (mark.endsWith("/>") ? mark : `${mark.slice(0, -1)}/>`)).join("")}${source.slice(rows.end)}`;
  }

  /**
   * The XML of one part, kept for as long as the files are. Worksheets come without their cells,
   * see `sheetCells`. The document is shared, so it must not be changed.
   */
  function part(files, path) {
    if (!files?.[path]?.content) return null;
    if (!documents.has(files)) documents.set(files, new Map());
    const known = documents.get(files);
    if (!known.has(path)) {
      const source = textOf(files, path);
      known.set(path, parseXml(/^xl\/worksheets\//i.test(path) ? withoutCells(source) : source));
    }
    return known.get(path);
  }

  const MARKS = { r: /\sr=["']([^"']*)["']/, s: /\ss=["']([^"']*)["']/, t: /\st=["']([^"']*)["']/ };
  const attribute = (text, name) => MARKS[name].exec(text)?.[1] ?? null;

  /**
   * Calls `visit` with the address, style number, type, and stored value of every cell, and with
   * a function that gives the cell as XML.
   */
  function sheetCells(files, path, visit) {
    const source = textOf(files, path);
    const rows = rowsIn(source);
    if (!rows) {
      for (const node of parseXml(source)?.getElementsByTagNameNS(MAIN, "c") || []) {
        const value = Array.from(node.childNodes).find((child) => child.localName === "v");
        visit(node.getAttribute("r"), Number(node.getAttribute("s") || 0), node.getAttribute("t"), value?.textContent, () => node);
      }
      return;
    }
    const cells = /<c(\s[^>]*)?>/g;
    cells.lastIndex = rows.start;
    for (let match = cells.exec(source); match && match.index < rows.end; match = cells.exec(source)) {
      const marks = match[1] || "";
      const at = cells.lastIndex;
      const type = attribute(marks, "t");
      const last = marks.endsWith("/") ? at : source.indexOf("</c>", at);
      let value;
      if (type === "s" && last > at) {
        const first = source.indexOf("<v>", at);
        if (first >= 0 && first < last) value = source.slice(first + 3, source.indexOf("</v>", first));
      }
      visit(attribute(marks, "r"), Number(attribute(marks, "s") || 0), type, value,
        () => parseXml(`<c xmlns="${MAIN}">${source.slice(at, Math.max(at, last))}</c>`)?.documentElement);
      if (last > at) cells.lastIndex = last;
    }
  }

  return { resolve, parseXml, packageRelations, part, sheetCells, textOf };
});
