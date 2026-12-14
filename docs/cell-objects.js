(() => {
  "use strict";

  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const decoder = new TextDecoder("utf-8");
  const IMAGE_TYPES = new Set(["png", "jpg", "jpeg", "gif", "webp"]);

  function contents(files, name) {
    const data = files[name]?.content;
    if (!data) return null;
    return typeof data === "string" ? data : decoder.decode(data);
  }

  function xml(files, name) {
    const source = contents(files, name);
    if (!source) return null;
    const document = new DOMParser().parseFromString(source, "application/xml");
    return document.getElementsByTagName("parsererror").length ? null : document;
  }

  function resolve(base, target) {
    if (!target || /^[a-z]+:/i.test(target)) return null;
    const parts = (target.startsWith("/")
      ? target.slice(1)
      : `${base.slice(0, base.lastIndexOf("/") + 1)}${target}`
    ).split("/");
    const clean = [];
    for (const part of parts) {
      if (part === "..") clean.pop();
      else if (part && part !== ".") clean.push(part);
    }
    return clean.join("/");
  }

  function relations(files, source) {
    const slash = source.lastIndexOf("/");
    const relsPath = `${source.slice(0, slash + 1)}_rels/${source.slice(slash + 1)}.rels`;
    const document = xml(files, relsPath);
    const result = new Map();
    for (const node of Array.from(document?.getElementsByTagNameNS(PKG_REL, "Relationship") || [])) {
      if (node.getAttribute("TargetMode") === "External") continue;
      const path = resolve(source, node.getAttribute("Target"));
      if (path) result.set(node.getAttribute("Id"), { path, type: node.getAttribute("Type") });
    }
    return result;
  }

  function anchorNumber(node, name) {
    const value = Number(node?.getElementsByTagNameNS(XDR, name)[0]?.textContent);
    return Number.isFinite(value) ? value : 0;
  }

  function anchorPosition(anchor) {
    const from = anchor.getElementsByTagNameNS(XDR, "from")[0];
    const to = anchor.getElementsByTagNameNS(XDR, "to")[0];
    const position = {
      row: anchorNumber(from, "row"),
      col: anchorNumber(from, "col"),
      rowOff: anchorNumber(from, "rowOff"),
      colOff: anchorNumber(from, "colOff"),
    };
    if (to) {
      position.toRow = anchorNumber(to, "row");
      position.toCol = anchorNumber(to, "col");
      position.toRowOff = anchorNumber(to, "rowOff");
      position.toColOff = anchorNumber(to, "colOff");
      return position;
    }
    const extent = anchor.getElementsByTagNameNS(XDR, "ext")[0];
    if (extent) {
      position.extCx = Number(extent.getAttribute("cx")) || 0;
      position.extCy = Number(extent.getAttribute("cy")) || 0;
    }
    return position;
  }

  function imageUrl(files, imagePath, urls, imageUrls) {
    const data = files[imagePath]?.content;
    const extension = imagePath?.split(".").pop()?.toLowerCase();
    if (!data || !IMAGE_TYPES.has(extension)) return "";
    let url = imageUrls.get(imagePath);
    if (!url) {
      const mime = extension === "jpg" ? "image/jpeg" : `image/${extension}`;
      const bytes = typeof data === "string" ? new TextEncoder().encode(data) : data;
      url = URL.createObjectURL(new Blob([bytes], { type: mime }));
      urls.push(url);
      imageUrls.set(imagePath, url);
    }
    return url;
  }

  function chartPreview(files, chartPath, urls, imageUrls) {
    if (!chartPath) return "";
    const chartXml = xml(files, chartPath);
    const embed = chartXml?.getElementsByTagNameNS(DRAWING, "blip")[0]?.getAttributeNS(REL, "embed");
    const imagePath = embed ? relations(files, chartPath).get(embed)?.path : "";
    return imagePath ? imageUrl(files, imagePath, urls, imageUrls) : "";
  }

  function extract(workbook) {
    const files = workbook.files || {};
    const urls = [];
    const imageUrls = new Map();
    const sheets = workbook.SheetNames.map(() => ({
      items: [],
      plainShapes: 0,
      maxRow: -1,
      maxCol: -1,
    }));
    const bookPath = "xl/workbook.xml";
    const bookXml = xml(files, bookPath);
    const bookRels = relations(files, bookPath);
    const sheetNodes = bookXml?.getElementsByTagNameNS(MAIN, "sheet") || [];

    for (let index = 0; index < sheets.length; index++) {
      const relationId = sheetNodes[index]?.getAttributeNS(REL, "id");
      const sheetPath = bookRels.get(relationId)?.path || `xl/worksheets/sheet${index + 1}.xml`;
      const sheetXml = xml(files, sheetPath);
      const sheetRels = relations(files, sheetPath);
      for (const drawingRef of Array.from(sheetXml?.getElementsByTagNameNS(MAIN, "drawing") || [])) {
        const drawingId = drawingRef.getAttributeNS(REL, "id");
        const drawingPath = sheetRels.get(drawingId)?.path;
        if (!drawingPath) continue;
        const drawingXml = xml(files, drawingPath);
        const drawingRels = relations(files, drawingPath);
        for (const anchor of Array.from(drawingXml?.documentElement?.childNodes || []).filter((node) => node.nodeType === 1)) {
          const position = anchorPosition(anchor);
          sheets[index].maxRow = Math.max(sheets[index].maxRow, position.row, position.toRow ?? -1);
          sheets[index].maxCol = Math.max(sheets[index].maxCol, position.col, position.toCol ?? -1);
          for (const picture of Array.from(anchor.getElementsByTagNameNS(XDR, "pic"))) {
            const embed = picture.getElementsByTagNameNS(DRAWING, "blip")[0]?.getAttributeNS(REL, "embed");
            const url = imageUrl(files, drawingRels.get(embed)?.path, urls, imageUrls);
            if (!url) continue;
            const name = picture.getElementsByTagNameNS(XDR, "cNvPr")[0]?.getAttribute("name") || "Image";
            sheets[index].items.push({ type: "image", url, name, ...position });
          }
          for (const shape of Array.from(anchor.getElementsByTagNameNS(XDR, "sp"))) {
            const text = Array.from(shape.getElementsByTagNameNS(DRAWING, "t"))
              .map((node) => node.textContent || "")
              .join(" ")
              .trim();
            if (text) sheets[index].items.push({ type: "text", text, ...position });
            else sheets[index].plainShapes++;
          }
          for (const frame of Array.from(anchor.getElementsByTagNameNS(XDR, "graphicFrame"))) {
            const chartId = frame.getElementsByTagNameNS(CHART, "chart")[0]?.getAttributeNS(REL, "id");
            const preview = chartPreview(files, drawingRels.get(chartId)?.path, urls, imageUrls);
            const name = frame.getElementsByTagNameNS(XDR, "cNvPr")[0]?.getAttribute("name") || "Chart";
            sheets[index].items.push(preview
              ? { type: "image", url: preview, name, chart: true, ...position }
              : { type: "chart", name, ...position });
          }
        }
      }
      sheets[index].items.sort((a, b) => a.row - b.row || a.col - b.col);
    }
    return { sheets, urls };
  }

  window.CellObjects = { extract };
})();
