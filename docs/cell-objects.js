(() => {
  "use strict";

  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const decoder = new TextDecoder("utf-8");
  const IMAGE_TYPES = {
    png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", bmp: "image/bmp", svg: "image/svg+xml",
  };
  const MAX_CELLS = 1000;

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
    return window.Ooxml.resolve(base, target);
  }

  function tags(parent, ns, name) {
    if (!parent?.getElementsByTagNameNS) return [];
    const found = Array.from(parent.getElementsByTagNameNS(ns, name));
    if (found.length) return found;
    if (!parent.getElementsByTagName) return [];
    return Array.from(parent.getElementsByTagName("*")).filter((node) => node.localName === name);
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
    const value = Number(tags(node, XDR, name)[0]?.textContent);
    return Number.isFinite(value) ? value : 0;
  }

  function anchorPosition(anchor) {
    const from = tags(anchor, XDR, "from")[0];
    const to = tags(anchor, XDR, "to")[0];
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
    const extent = tags(anchor, XDR, "ext")[0];
    if (extent) {
      position.extCx = Number(extent.getAttribute("cx")) || 0;
      position.extCy = Number(extent.getAttribute("cy")) || 0;
    }
    return position;
  }

  function imageUrl(files, imagePath, urls, imageUrls) {
    const data = files[imagePath]?.content;
    if (!data) return "";
    const bytes = typeof data === "string" ? new TextEncoder().encode(data) : data;
    return pictureUrl(bytes, imagePath.split(".").pop().toLowerCase(), imagePath, urls, imageUrls);
  }

  /** An address for a picture, or "" when it cannot be shown. `key` stands for the same picture again. */
  function pictureUrl(data, extension, key, urls, imageUrls) {
    if (imageUrls.has(key)) return imageUrls.get(key);
    let type = IMAGE_TYPES[extension];
    let bytes = data;
    if (extension === "emf" || extension === "wmf") {
      bytes = window.Metafile?.metafileToSvg(new Uint8Array(data));
      type = IMAGE_TYPES.svg;
    } else if (extension === "dib") {
      bytes = window.Metafile?.bitmapFile(new Uint8Array(data));
      type = IMAGE_TYPES.bmp;
    }
    const url = bytes && type ? URL.createObjectURL(new Blob([bytes], { type })) : "";
    if (url) urls.push(url);
    imageUrls.set(key, url);
    return url;
  }

  // ---- Numbers of a chart that are only in the cells ----

  /** The cells that a reference such as 'Sales 1'!$B$2:$B$9 names, in order. */
  function cellsOf(workbook, reference) {
    const found = [];
    const areas = /(?:'((?:[^']|'')+)'|([^'!(),\s]+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?/gi;
    for (const [, quoted, plain, ...corners] of String(reference || "").matchAll(areas)) {
      const sheet = workbook.Sheets[quoted?.replace(/''/g, "'") ?? plain];
      if (!sheet) return [];
      const [left, right] = [corners[0], corners[2] || corners[0]].map((name) => window.XLSX.utils.decode_col(name.toUpperCase()));
      const [top, bottom] = [Number(corners[1]), Number(corners[3] || corners[1])];
      for (let row = top; row <= bottom; row += 1)
        for (let col = left; col <= right && found.length < MAX_CELLS; col += 1) found.push(sheet[window.XLSX.utils.encode_cell({ r: row - 1, c: col })]);
    }
    // Columns are often chosen further down than they are filled.
    while (found.length && found.at(-1)?.v == null) found.pop();
    return found;
  }

  const numberOf = (cell) => (typeof cell?.v === "number" && cell.t !== "e" ? cell.v : null);
  const textOf = (cell) => (cell?.v == null ? "" : String(cell.w ?? cell.v).trim());

  /** Fills in what a file does not repeat beside the chart, or repeats without its number format. */
  function completeSeries(workbook, series, points) {
    const refs = series.refs || {};
    const numbers = (own, reference) => (own?.some((value) => value != null) ? own : cellsOf(workbook, reference).map(numberOf));
    const names = series.categories || [];
    const plain = !points && !names.some((value) => typeof value === "string" && value && !Number.isFinite(Number(value)));
    const written = plain ? cellsOf(workbook, refs.categories).map(textOf) : [];
    return {
      ...series,
      name: series.name || cellsOf(workbook, refs.name).map(textOf).filter(Boolean).join(" "),
      values: numbers(series.values, refs.values),
      categories: written.some(Boolean) ? written : names.map((value) => (value == null ? "" : String(value))),
      xs: points ? numbers(series.xs, refs.categories) : [],
      sizes: points ? numbers(series.sizes, refs.sizes) : [],
    };
  }

  function chartData(workbook, { plots, title = "", categoryTitle, valueTitle }) {
    const complete = plots.map((plot) => ({
      ...plot,
      series: plot.series.map((series) => completeSeries(workbook, series, plot.kind === "scatter" || plot.kind === "bubble")),
    }));
    return window.ChartView.model(complete, { title, categoryTitle, valueTitle });
  }

  /** What legacy formats hold, see xls-objects.js and ods-objects.js. */
  function legacyItems(workbook, drawings, urls, imageUrls) {
    let plain = drawings.plain || 0;
    const items = drawings.items.flatMap(({ picture, chart, ...item }) => {
      if (item.type === "chart") {
        const name = item.name || chart?.title || "Chart";
        const drawn = chart?.plots.length ? chartData(workbook, chart) : null;
        return [{ ...item, name, ...(drawn ? { chartData: drawn } : {}) }];
      }
      if (item.type !== "image") return [item];
      const { data, type } = workbook.pictures?.[picture] || {};
      const url = data ? pictureUrl(data, type === "bmp" ? "dib" : type, `picture:${picture}`, urls, imageUrls) : "";
      if (url) return [{ ...item, url, name: item.name || "Image" }];
      plain += 1;
      return [];
    });
    return { items, plain };
  }

  const { MAX_POINTS } = window.ChartView;
  const PLOTS = {
    barChart: "bar",
    bar3DChart: "bar",
    lineChart: "line",
    line3DChart: "line",
    stockChart: "line",
    areaChart: "area",
    area3DChart: "area",
    scatterChart: "scatter",
    bubbleChart: "bubble",
    radarChart: "radar",
    pieChart: "pie",
    pie3DChart: "pie",
    ofPieChart: "pie",
    doughnutChart: "pie",
  };

  function local(node) {
    const name = node?.localName || "";
    const colon = name.indexOf(":");
    return colon === -1 ? name : name.slice(colon + 1);
  }

  function elements(node) {
    return Array.from(node?.childNodes || []).filter((child) => child.nodeType === 1);
  }

  function child(node, name) {
    return elements(node).find((item) => local(item) === name) || null;
  }

  function descendant(node, name) {
    const found = node?.getElementsByTagNameNS?.(CHART, name);
    return found?.length ? found[0] : null;
  }

  // Cached c:pt values only. A formula in c:f is never evaluated.
  function cachedPoints(container, numericOnly) {
    if (!container) return null;
    const names = numericOnly
      ? ["numCache", "numLit"]
      : ["strCache", "numCache", "strLit", "numLit"];
    const cache = names.map((name) => descendant(container, name)).find(Boolean);
    if (!cache) return null;
    const numeric = local(cache) === "numCache" || local(cache) === "numLit";
    const points = [];
    let overflow = false;
    for (const point of elements(cache)) {
      if (local(point) !== "pt") continue;
      const index = Number(point.getAttribute("idx"));
      if (!Number.isInteger(index) || index < 0) continue;
      if (index >= MAX_POINTS) {
        overflow = true;
        continue;
      }
      const raw = (child(point, "v")?.textContent || "").trim();
      let value = null;
      if (numeric) {
        if (raw !== "") {
          const parsed = Number(raw);
          value = Number.isFinite(parsed) ? parsed : null;
        }
      } else if (raw !== "") value = raw;
      points[index] = value;
    }
    if (!points.length && !overflow) return null;
    for (let index = 0; index < points.length; index += 1) {
      if (points[index] === undefined) points[index] = null;
    }
    return { points, overflow };
  }

  function seriesName(series) {
    const text = child(series, "tx");
    if (!text) return "";
    const direct = (child(text, "v")?.textContent || "").trim();
    if (direct) return direct;
    const cached = cachedPoints(text, false);
    const found = cached?.points?.find((point) => point != null && String(point).trim() !== "");
    return found == null ? "" : String(found).trim();
  }

  const formulaOf = (node) => descendant(node, "f")?.textContent?.trim() || "";

  /** The color of a line or a fill, where the file names one. Theme colors keep ours. */
  function ownColor(node, kind) {
    const shape = child(node, "spPr");
    const line = child(shape, "ln");
    const fill = child(["line", "scatter", "radar"].includes(kind) ? line : shape, "solidFill") || child(line, "solidFill");
    const color = child(fill, "srgbClr")?.getAttribute("val") || "";
    return /^[0-9a-f]{6}$/i.test(color) ? `#${color}` : "";
  }

  function readPlot(plot) {
    const kind = PLOTS[local(plot)];
    if (!kind) return null;
    const points = ["scatter", "bubble"].includes(kind);
    const style = child(plot, "scatterStyle")?.getAttribute("val") || "";
    const series = [];
    let overflow = false;
    for (const node of elements(plot)) {
      if (local(node) !== "ser") continue;
      const values = cachedPoints(child(node, points ? "yVal" : "val"), true);
      const categories = cachedPoints(child(node, points ? "xVal" : "cat"), false);
      const sizes = cachedPoints(child(node, "bubbleSize"), true);
      if (values?.overflow || categories?.overflow) overflow = true;
      const order = Number(child(node, "order")?.getAttribute("val"));
      const colors = [];
      for (const point of elements(node).filter((item) => local(item) === "dPt")) {
        const index = Number(child(point, "idx")?.getAttribute("val"));
        if (index >= 0 && index < MAX_POINTS) colors[index] = ownColor(point, "bar");
      }
      series.push({
        name: seriesName(node),
        refs: {
          name: formulaOf(child(node, "tx")),
          values: formulaOf(child(node, points ? "yVal" : "val")),
          categories: formulaOf(child(node, points ? "xVal" : "cat")),
          sizes: formulaOf(child(node, "bubbleSize")),
        },
        order: Number.isFinite(order) ? order : series.length,
        color: ownColor(node, kind),
        colors,
        line: !child(child(child(node, "spPr"), "ln"), "noFill"),
        values: values?.points || [],
        categories: points ? [] : categories?.points || [],
        xs: points ? (categories?.points || []).map((point) => (typeof point === "number" ? point : null)) : [],
        sizes: sizes?.points || [],
      });
    }
    if (!series.length) return null;
    return {
      kind,
      grouping: child(plot, "grouping")?.getAttribute("val") || "clustered",
      horizontal: kind === "bar" && child(plot, "barDir")?.getAttribute("val") === "bar",
      lines: kind === "scatter" && style !== "marker" && style !== "none",
      filled: child(plot, "radarStyle")?.getAttribute("val") === "filled",
      hole: local(plot) === "doughnutChart" ? (Number(child(plot, "holeSize")?.getAttribute("val")) || 50) / 100 : 0,
      series,
      overflow,
    };
  }

  function chartTitle(document) {
    const title = child(descendant(document, "chart"), "title");
    if (!title) return "";
    const rich = Array.from(title.getElementsByTagNameNS(DRAWING, "t"))
      .map((node) => node.textContent || "")
      .join("")
      .trim();
    if (rich) return rich;
    return (descendant(title, "v")?.textContent || "").trim();
  }

  function chartFromXml(document, workbook) {
    const plotArea = descendant(document, "plotArea");
    if (!plotArea) return null;
    // The value axis at the far side belongs to the plots that name it.
    const far = elements(plotArea).filter((node) => local(node) === "valAx" && child(node, "crosses")?.getAttribute("val") === "max")
      .map((node) => child(node, "axId")?.getAttribute("val"));
    const plots = elements(plotArea).map((node) => {
      const plot = readPlot(node);
      if (plot) plot.secondary = elements(node).some((item) => local(item) === "axId" && far.includes(item.getAttribute("val")));
      return plot;
    }).filter(Boolean);
    const [bottom, side] = axisTitles(plotArea);
    return chartData(workbook, { plots, title: chartTitle(document), categoryTitle: bottom, valueTitle: side });
  }

  /** The titles of the axis along the bottom and of the axis at the side. */
  function axisTitles(plotArea) {
    const named = ["catAx", "dateAx"].map((name) => axisLabel(plotArea, name)).find(Boolean);
    const axes = elements(plotArea).filter((node) => local(node) === "valAx");
    // A scatter chart has two value axes, and the first is the one along the bottom.
    if (!descendant(plotArea, "catAx") && !descendant(plotArea, "dateAx") && axes.length > 1) return axes.slice(0, 2).map(titleOf);
    return [named || "", axisLabel(plotArea, "valAx")];
  }

  const axisLabel = (plotArea, name) => titleOf(descendant(plotArea, name));

  function titleOf(axis) {
    const title = child(axis, "title");
    if (!title) return "";
    const rich = tags(title, DRAWING, "t").map((node) => node.textContent || "").join("").trim();
    return rich || (descendant(title, "v")?.textContent || "").trim();
  }

  function chartView(workbook, chartPath, urls, imageUrls) {
    const files = workbook.files || {};
    if (!chartPath) return { preview: "", chartData: null };
    const chartXml = xml(files, chartPath);
    if (!chartXml) return { preview: "", chartData: null };
    const embed = chartXml.getElementsByTagNameNS(DRAWING, "blip")[0]?.getAttributeNS(REL, "embed");
    const imagePath = embed ? relations(files, chartPath).get(embed)?.path : "";
    const preview = imagePath ? imageUrl(files, imagePath, urls, imageUrls) : "";
    return { preview, chartData: preview ? null : chartFromXml(chartXml, workbook) };
  }

  /** Where a shape in a group is, as parts of the width and height of the group on the sheet. */
  function placeInGroup(shape) {
    const number = (node, name) => Number(node?.getAttribute(name)) || 0;
    const frameOf = (node) => {
      const box = tags(node, DRAWING, "xfrm")[0] || tags(node, XDR, "xfrm")[0];
      const [off, ext, childOff, childExt] = ["off", "ext", "chOff", "chExt"].map((name) => child(box, name));
      return { x: number(off, "x"), y: number(off, "y"), w: number(ext, "cx"), h: number(ext, "cy"), left: number(childOff, "x"), top: number(childOff, "y"), width: number(childExt, "cx"), height: number(childExt, "cy") };
    };
    let place = null;
    for (let group = shape.parentNode; local(group) === "grpSp"; group = group.parentNode) {
      const area = frameOf(child(group, "grpSpPr"));
      const own = place || frameOf(child(shape, "spPr") || shape);
      if (!area.width || !area.height) return {};
      const inner = { x: (own.x - area.left) / area.width, y: (own.y - area.top) / area.height, w: own.w / area.width, h: own.h / area.height };
      place = local(group.parentNode) === "grpSp"
        ? { x: area.x + inner.x * area.w, y: area.y + inner.y * area.h, w: inner.w * area.w, h: inner.h * area.h } : inner;
    }
    return place ? { inner: place } : {};
  }

  function cropOf(picture) {
    const node = tags(picture, DRAWING, "srcRect")[0];
    const [left, right, top, bottom] = ["l", "r", "t", "b"].map((name) => (Number(node?.getAttribute(name)) || 0) / 100000);
    return left || right || top || bottom ? { crop: { left, right, top, bottom } } : {};
  }

  function shapeRuns(shape) {
    const paragraphs = tags(shape, DRAWING, "p");
    const blocks = paragraphs.length ? paragraphs : [shape];
    const runs = [];
    for (const paragraph of blocks) {
      if (runs.length) runs.push({ text: "\n", size: 0, bold: false, color: "" });
      const pieces = tags(paragraph, DRAWING, "r");
      const add = (text, props) => {
        if (!text) return;
        const size = Number(props?.getAttribute?.("sz"));
        const color = props ? (tags(props, DRAWING, "srgbClr")[0]?.getAttribute("val") || "") : "";
        runs.push({
          text,
          size: Number.isFinite(size) && size > 0 ? size / 100 : 0,
          bold: props?.getAttribute?.("b") === "1",
          color: /^[0-9a-f]{6}$/i.test(color) ? `#${color}` : "",
        });
      };
      if (pieces.length) {
        for (const piece of pieces) {
          add(tags(piece, DRAWING, "t").map((node) => node.textContent || "").join(""), tags(piece, DRAWING, "rPr")[0]);
        }
      } else {
        add(tags(paragraph, DRAWING, "t").map((node) => node.textContent || "").join(""), null);
      }
    }
    const text = runs.map((run) => run.text).join("").trim();
    return text ? { text, runs } : { text: "", runs: [] };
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
          for (const picture of tags(anchor, XDR, "pic")) {
            const embed = picture.getElementsByTagNameNS(DRAWING, "blip")[0]?.getAttributeNS(REL, "embed");
            const url = imageUrl(files, drawingRels.get(embed)?.path, urls, imageUrls);
            if (!url) continue;
            const name = picture.getElementsByTagNameNS(XDR, "cNvPr")[0]?.getAttribute("name") || "Image";
            sheets[index].items.push({ type: "image", url, name, ...position, ...cropOf(picture), ...placeInGroup(picture) });
          }
          for (const shape of tags(anchor, XDR, "sp")) {
            const shaped = shapeRuns(shape);
            if (shaped.text) sheets[index].items.push({ type: "text", ...shaped, ...position, ...placeInGroup(shape) });
            else sheets[index].plainShapes++;
          }
          for (const frame of tags(anchor, XDR, "graphicFrame")) {
            const chartId = frame.getElementsByTagNameNS(CHART, "chart")[0]?.getAttributeNS(REL, "id");
            const name = frame.getElementsByTagNameNS(XDR, "cNvPr")[0]?.getAttribute("name") || "Chart";
            const view = chartView(workbook, drawingRels.get(chartId)?.path, urls, imageUrls);
            if (view.chartData && !view.chartData.title) view.chartData.title = name;
            sheets[index].items.push(view.preview
              ? { type: "image", url: view.preview, name, chart: true, ...position, ...placeInGroup(frame) }
              : { type: "chart", name, ...(view.chartData ? { chartData: view.chartData } : {}), ...position, ...placeInGroup(frame) });
          }
        }
      }
      const drawings = workbook.Sheets?.[workbook.SheetNames[index]]?.["!drawings"];
      if (drawings) {
        const { items, plain } = legacyItems(workbook, drawings, urls, imageUrls);
        sheets[index].items.push(...items);
        sheets[index].plainShapes += plain;
        for (const item of items) {
          sheets[index].maxRow = Math.max(sheets[index].maxRow, item.row, item.toRow ?? -1);
          sheets[index].maxCol = Math.max(sheets[index].maxCol, item.col, item.toCol ?? -1);
        }
      }
      sheets[index].items.sort((a, b) => a.row - b.row || a.col - b.col);
    }
    return { sheets, urls };
  }

  window.CellObjects = { extract, chartSvg: window.ChartView.svg };
})();
