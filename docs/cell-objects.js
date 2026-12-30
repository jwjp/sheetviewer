(() => {
  "use strict";

  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const IMAGE_TYPES = {
    png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", bmp: "image/bmp", svg: "image/svg+xml",
  };
  const MAX_CELLS = 1000;

  function xml(files, name) {
    return window.Ooxml.part(files, name);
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
    // Without a cell the place counts from the corner of the sheet.
    const corner = from ? null : child(anchor, "pos");
    if (corner) Object.assign(position, { colOff: Number(corner.getAttribute("x")) || 0, rowOff: Number(corner.getAttribute("y")) || 0 });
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
  /** The files in a package that an XLS file holds for a shape or the theme. */
  function packed(bytes) {
    const files = {};
    try {
      const { FullPaths, FileIndex } = window.XLSX.CFB.read(bytes, { type: "array" });
      // The names start with a root of the reader's own.
      FullPaths.forEach((path, index) => { if (FileIndex[index].content) files[path.replace(/^[^/]*\//, "")] = FileIndex[index]; });
    } catch {
      // A package that is cut off counts as empty.
    }
    return files;
  }

  /** How a shape of an XLS file looks in the way of XLSX files, which Excel keeps next to the old one. */
  function originalLook(shape, theme, urls, imageUrls, key) {
    const { original, ...old } = shape;
    const files = packed(original);
    const path = ["drs/shapexml.xml", "drs/connectorxml.xml"].find((name) => files[name]);
    const root = path && xml(files, path)?.documentElement;
    const node = root && Array.from(root.getElementsByTagName("*")).find((item) => ["sp", "cxnSp"].includes(local(item)));
    if (!node) return old;
    const rels = relations(files, path);
    const look = shapeLook(node, theme, (blip) => {
      const target = rels.get(blip.getAttributeNS(REL, "embed"))?.path;
      const data = files[target]?.content;
      return { url: data ? pictureUrl(data, target.split(".").pop().toLowerCase(), `${key}:${target}`, urls, imageUrls) : "", size: data ? pictureSize(data) : null };
    });
    if (!look) return old;
    // Without a theme in the file, only the old records know the lines and shadows that it stands for.
    const usual = theme.lines.length ? {} : { line: old.line, width: old.width, ...(old.shadow && !look.shadow ? { shadow: old.shadow } : {}) };
    return { ...look, ...usual, flipH: old.flipH, flipV: old.flipV };
  }

  function legacyItems(workbook, drawings, urls, imageUrls) {
    let theme = null;
    let plain = drawings.plain || 0;
    const urlOf = (picture) => {
      const { data, type } = workbook.pictures?.[picture] || {};
      return { data, url: data ? pictureUrl(data, type === "bmp" ? "dib" : type, `picture:${picture}`, urls, imageUrls) : "" };
    };
    const items = drawings.items.flatMap(({ picture, chart, ...item }, place) => {
      if (item.shape?.original) {
        theme ||= oldTheme(workbook);
        item.shape = originalLook(item.shape, theme, urls, imageUrls, `original:${imageUrls.size}:${place}`);
        if (item.shape.view && item.turn) item.shape.view.turn = item.turn;
      }
      const filled = item.shape?.picture;
      if (filled && !filled.url) {
        const { index, tiled, tile, ...rest } = filled;
        const { data, url } = urlOf(index);
        const size = tiled && data ? { ...pictureSize(data), ...tile } : null;
        const { picture: _, ...shape } = item.shape;
        item.shape = url ? { ...shape, picture: { ...rest, url, ...(size?.w && size.h ? { tile: size } : {}) } } : shape;
      }
      if (item.type === "chart") {
        const name = item.name || chart?.title || "Chart";
        const drawn = chart?.plots.length ? chartData(workbook, chart) : null;
        return [{ ...item, name, ...(drawn ? { chartData: drawn } : {}) }];
      }
      if (item.type !== "image") return [item];
      const { url } = urlOf(picture);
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

  // ---- Shapes ----

  /** The drawings of one kind, without the simpler copies that some files keep for older programs. */
  function drawnOf(anchor, name) {
    return tags(anchor, XDR, name).filter((node) => {
      for (let above = node.parentNode; above && above !== anchor; above = above.parentNode) {
        if (local(above) !== "Fallback") continue;
        const choice = child(above.parentNode, "Choice");
        return !["sp", "cxnSp", "pic", "graphicFrame"].some((kind) => tags(choice, XDR, kind).length);
      }
      return true;
    });
  }

  const SCHEME = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };

  /** The colors of the theme, and the fills and lines that shapes name by number. */
  function themeOf(files) {
    const theme = xml(files, "xl/theme/theme1.xml");
    const scheme = tags(theme, DRAWING, "clrScheme")[0];
    const listed = (name) => Array.from(tags(theme, DRAWING, name)[0]?.childNodes || []).filter((node) => node.nodeType === 1);
    const color = (name) => {
      const entry = child(scheme, SCHEME[name] || name);
      return child(entry, "srgbClr")?.getAttribute("val") || child(entry, "sysClr")?.getAttribute("lastClr") || "";
    };
    return { color, fills: listed("fillStyleLst"), lines: listed("lnStyleLst"), effects: listed("effectStyleLst") };
  }

  // The colors of the theme that Excel 2007 and 2010 start with, which their XLS files do not hold.
  const USUAL_COLORS = {
    dk1: "000000", lt1: "ffffff", dk2: "1f497d", lt2: "eeece1", accent1: "4f81bd", accent2: "c0504d",
    accent3: "9bbb59", accent4: "8064a2", accent5: "4bacc6", accent6: "f79646", hlink: "0000ff", folHlink: "800080",
  };

  /** The theme of an XLS file. */
  function oldTheme(workbook) {
    const files = workbook.theme ? packed(workbook.theme) : {};
    const path = Object.keys(files).find((name) => /theme\/theme\d*\.xml$/.test(name));
    const theme = themeOf(path ? { "xl/theme/theme1.xml": files[path] } : {});
    return { ...theme, color: (name) => theme.color(name) || USUAL_COLORS[SCHEME[name] || name] || "" };
  }

  const PRESET_COLORS = { black: "000000", white: "ffffff", red: "ff0000", green: "008000", blue: "0000ff", yellow: "ffff00", gray: "808080", orange: "ffa500" };
  const toLight = (part) => (part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4);
  const fromLight = (part) => (part <= 0.0031308 ? part * 12.92 : 1.055 * part ** (1 / 2.4) - 0.055);

  /** Changes the lightness and the strength of a color, given as parts from 0 to 1, and keeps its hue. */
  function withHue(parts, change) {
    const [low, high] = [Math.min(...parts), Math.max(...parts)];
    const light = (low + high) / 2;
    const strength = high === low ? 0 : (high - low) / (1 - Math.abs(2 * light - 1));
    const [target, strong] = change(light, strength).map((value) => Math.max(0, Math.min(1, value)));
    const reach = strong * (1 - Math.abs(2 * target - 1));
    return parts.map((part) => target + (high === low ? 0 : reach * ((part - low) / (high - low) - 0.5)));
  }

  /** The color inside a fill or a style reference, as { color, opacity }. `own` stands for the color that a theme leaves open. */
  function drawnColor(holder, theme, own = "") {
    const node = Array.from(holder?.childNodes || []).find((item) => ["srgbClr", "schemeClr", "sysClr", "prstClr"].includes(local(item)));
    if (!node) return { color: "", opacity: 1 };
    const value = node.getAttribute(local(node) === "sysClr" ? "lastClr" : "val") || "";
    const hex = local(node) === "schemeClr" ? (value === "phClr" ? own.replace("#", "") : theme.color(value))
      : local(node) === "prstClr" ? PRESET_COLORS[value] || "" : value;
    if (!/^[0-9a-f]{6}$/i.test(hex)) return { color: "", opacity: 1 };
    let parts = [0, 2, 4].map((at) => parseInt(hex.slice(at, at + 2), 16) / 255);
    let opacity = 1;
    // The changes are made one after the other.
    for (const change of Array.from(node.childNodes)) {
      const amount = Number(change.getAttribute?.("val")) / 100000;
      if (!Number.isFinite(amount)) continue;
      switch (local(change)) {
        case "lumMod": parts = withHue(parts, (light, strength) => [light * amount, strength]); break;
        case "lumOff": parts = withHue(parts, (light, strength) => [light + amount, strength]); break;
        case "satMod": parts = withHue(parts, (light, strength) => [light, strength * amount]); break;
        case "satOff": parts = withHue(parts, (light, strength) => [light, strength + amount]); break;
        case "tint": parts = parts.map((part) => fromLight(toLight(part) * amount + 1 - amount)); break;
        case "shade": parts = parts.map((part) => fromLight(toLight(part) * amount)); break;
        case "alpha": opacity = amount; break;
        default:
      }
    }
    return { color: `#${parts.map((part) => Math.round(Math.max(0, Math.min(1, part)) * 255).toString(16).padStart(2, "0")).join("")}`, opacity };
  }

  const FILLS = /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/;
  const pixels = (node, name) => (Number(node?.getAttribute(name)) || 0) / 9525;
  const share = (node, name, usual = 0) => (node?.hasAttribute(name) ? Number(node.getAttribute(name)) / 100000 || 0 : usual);

  /** The size in pixels that a picture has by itself, from its first bytes, or null. */
  function pictureSize(data) {
    if (!data || data.length < 30) return null;
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const size = (w, h, dotsX = 96, dotsY = dotsX) => {
      const [across, down] = [dotsX, dotsY].map((dots) => (dots >= 20 && dots <= 5000 ? 96 / dots : 1));
      return w > 0 && h > 0 ? { w: w * across, h: h * down } : null;
    };
    if (view.getUint32(0) === 0x89504e47) {
      let dots = 96;
      for (let at = 8; at + 12 <= data.length;) {
        const [length, kind] = [view.getUint32(at), view.getUint32(at + 4)];
        if (kind === 0x70485973 && at + 17 <= data.length && data[at + 16] === 1) dots = view.getUint32(at + 8) * 0.0254;
        if (kind === 0x49444154) break;
        at += length + 12;
      }
      return size(view.getUint32(16), view.getUint32(20), dots);
    }
    if (view.getUint16(0) === 0xffd8) {
      let dots = 96;
      for (let at = 2; at + 9 < data.length && data[at] === 0xff;) {
        const [kind, length] = [data[at + 1], view.getUint16(at + 2)];
        if (kind === 0xe0 && length >= 16 && data[at + 11]) dots = view.getUint16(at + 12) * (data[at + 11] === 2 ? 2.54 : 1);
        if (kind >= 0xc0 && kind <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(kind)) return size(view.getUint16(at + 7), view.getUint16(at + 5), dots);
        at += length + 2;
      }
      return null;
    }
    if (view.getUint32(0) === 0x47494638) return size(view.getUint16(6, true), view.getUint16(8, true));
    // A bitmap, with its file header or without.
    const header = view.getUint16(0) === 0x424d ? 14 : 0;
    if (view.getUint32(header, true) === 40) return size(view.getInt32(header + 4, true), Math.abs(view.getInt32(header + 8, true)), view.getInt32(header + 24, true) * 0.0254 || 96);
    return null;
  }

  /** A picture as a fill, in the form that shape-effects.js takes, or null. */
  function pictureFill(node, pictureOf) {
    const blip = child(node, "blip");
    const found = blip && pictureOf?.(blip);
    if (!found?.url) return null;
    const alpha = child(blip, "alphaModFix");
    const picture = { url: found.url, ...(alpha ? { opacity: share(alpha, "amt", 1) } : {}) };
    const tile = child(node, "tile");
    if (tile && found.size) {
      return {
        ...picture, tile: { w: found.size.w * share(tile, "sx", 1), h: found.size.h * share(tile, "sy", 1) },
        x: pixels(tile, "tx"), y: pixels(tile, "ty"), corner: tile.getAttribute("algn") || "tl",
      };
    }
    const area = child(child(node, "stretch"), "fillRect");
    const edges = ["l", "t", "r", "b"].map((side) => share(area, side));
    return { ...picture, ...(edges.some(Boolean) ? { edges } : {}) };
  }

  /** A fill as { color, opacity, gradient, pattern, picture }, or null for a kind that is not drawn. */
  function fillOf(node, theme, own, pictureOf) {
    if (local(node) === "solidFill") return drawnColor(node, theme, own);
    if (local(node) === "pattFill") {
      const [front, back] = ["fgClr", "bgClr"].map((name) => drawnColor(child(node, name), theme, own));
      return { color: back.color || "#ffffff", opacity: 1, pattern: { kind: node.getAttribute("prst") || "pct50", front: front.color || "#000000", back: back.opacity ? back.color || "#ffffff" : "" } };
    }
    if (local(node) === "blipFill") {
      const picture = pictureFill(node, pictureOf);
      return picture && { color: "", opacity: 1, picture };
    }
    if (local(node) === "grpFill") {
      let group = node.parentNode;
      while (group && local(group) !== "grpSp") group = group.parentNode;
      const parts = child(group, "grpSpPr");
      const fill = kidsOf(parts).find((item) => FILLS.test(local(item)));
      return fill && fill !== node ? fillOf(fill, theme, own, pictureOf) : null;
    }
    if (local(node) !== "gradFill") return null;
    const stops = tags(node, DRAWING, "gs").map((stop) => ({ at: Number(stop.getAttribute("pos")) / 100000 || 0, ...drawnColor(stop, theme, own) }))
      .filter((stop) => stop.color).sort((a, b) => a.at - b.at);
    if (!stops.length) return null;
    const angle = (Number(child(node, "lin")?.getAttribute("ang")) || 0) / 60000;
    return { color: stops[0].color, opacity: 1, gradient: { stops, ...(child(node, "path") ? { radial: true } : { angle }) } };
  }

  const kidsOf = (node) => Array.from(node?.childNodes || []).filter((item) => item.nodeType === 1);

  /** The path of a freeform, in the form that shape-view.js takes. */
  function ownPath(node) {
    const guides = (name) => kidsOf(child(node, name)).map((guide) => [guide.getAttribute("name"), ...(guide.getAttribute("fmla") || "").trim().split(/\s+/)]);
    const letters = { moveTo: "M", lnTo: "L", cubicBezTo: "C", quadBezTo: "Q" };
    const text = child(node, "rect");
    return {
      guides: [...guides("avLst"), ...guides("gdLst")],
      text: text ? ["l", "t", "r", "b"].map((side) => text.getAttribute(side)) : null,
      paths: kidsOf(child(node, "pathLst")).map((path) => ({
        w: Number(path.getAttribute("w")) || 0, h: Number(path.getAttribute("h")) || 0,
        fill: path.getAttribute("fill") || "norm", stroke: !["0", "false"].includes(path.getAttribute("stroke")),
        commands: kidsOf(path).flatMap((step) => {
          if (local(step) === "close") return [["Z"]];
          if (local(step) === "arcTo") return [["A", ...["wR", "hR", "stAng", "swAng"].map((name) => step.getAttribute(name) || "0")]];
          return letters[local(step)] ? [[letters[local(step)], ...kidsOf(step).flatMap((point) => [point.getAttribute("x") || "0", point.getAttribute("y") || "0"])]] : [];
        }),
      })),
    };
  }

  const SIZES = { sm: 2, med: 3, lg: 5 };

  // The turns that the named cameras stand for: { lat, lon, rev } in degrees.
  const CAMERAS = Object.fromEntries((
    "isometricTopUp 324.6 314.7 60.2 isometricTopDown 324.6 45.3 299.8 isometricBottomUp 35.4 45.3 60.2 isometricBottomDown 35.4 314.7 299.8 isometricLeftUp 325 45 0 isometricLeftDown 35 45 0 " +
    "isometricRightUp 35 315 0 isometricRightDown 325 315 0 isometricOffAxis1Left 18 64 0 isometricOffAxis1Right 18 334 0 isometricOffAxis1Top 301.3 306.5 57.6 " +
    "isometricOffAxis2Left 18 26 0 isometricOffAxis2Right 18 296 0 isometricOffAxis2Top 301.3 53.5 302.4 perspectiveLeft 0 20 0 perspectiveRight 0 340 0 " +
    "perspectiveAbove 340 0 0 perspectiveBelow 20 0 0 perspectiveContrastingLeftFacing 10.4 43.9 356.4 perspectiveContrastingRightFacing 10.4 316.1 3.6 " +
    "perspectiveHeroicLeftFacing 8.1 14.5 357.1 perspectiveHeroicRightFacing 8.1 345.5 2.9 perspectiveHeroicExtremeLeftFacing 8.1 34.5 357.1 " +
    "perspectiveHeroicExtremeRightFacing 8.1 325.5 2.9 perspectiveRelaxed 309.6 0 0 perspectiveRelaxedModerately 324.8 0 0"
  ).match(/\w+( [\d.]+){3}/g).map((line) => line.split(" ")).map(([name, lat, lon, rev]) => [name, { lat: Number(lat), lon: Number(lon), rev: Number(rev) }]));

  /** The way back in a picture taken from a corner, as in obliqueTopLeft. */
  function slideOf(camera) {
    const [, , down = "", across = ""] = /^(legacyO|o)blique(Top|Bottom)?(Left|Right)?/.exec(camera) || [];
    const way = [{ Left: -1, Right: 1 }[across] || 0, { Top: -1, Bottom: 1 }[down] || 0];
    return way.some(Boolean) ? way.map((value) => value * (way[0] && way[1] ? 0.354 : 0.5)) : null;
  }

  /** The effects of a shape, of its style, or of words. A shape that is turned may keep its shadow on the same side. */
  function effectsOf(holders, theme, own, turn = 0) {
    const first = (name) => holders.map((holder) => child(holder, name)).find(Boolean);
    const list = first("effectLst");
    const ink = (node) => {
      const { color, opacity } = drawnColor(node, theme, own);
      return { color: color || "#000000", opacity };
    };
    const away = (node) => {
      const angle = (((Number(node.getAttribute("dir")) || 0) / 60000 - (["0", "false"].includes(node.getAttribute("rotWithShape")) ? turn : 0)) * Math.PI) / 180;
      const distance = pixels(node, "dist");
      return { dx: Math.cos(angle) * distance, dy: Math.sin(angle) * distance };
    };
    const found = {};
    const [shadow, inner, glow, soft, mirror] = ["outerShdw", "innerShdw", "glow", "softEdge", "reflection"].map((name) => child(list, name));
    const outer = shadow || child(list, "prstShdw");
    if (outer) {
      found.shadow = {
        ...ink(outer), ...away(outer), blur: pixels(outer, "blurRad"), sx: share(outer, "sx", 1), sy: share(outer, "sy", 1),
        kx: (Number(outer.getAttribute("kx")) || 0) / 60000, corner: outer.getAttribute("algn") || "b",
      };
    }
    if (inner) found.inner = { ...ink(inner), ...away(inner), blur: pixels(inner, "blurRad") };
    if (glow) found.glow = { ...ink(glow), radius: pixels(glow, "rad") };
    if (soft) found.soft = pixels(soft, "rad");
    if (mirror) found.reflection = { start: share(mirror, "stA", 1), end: share(mirror, "endA"), reach: share(mirror, "endPos", 1), gap: pixels(mirror, "dist"), blur: pixels(mirror, "blurRad") };
    const solid = first("sp3d");
    const bevel = child(solid, "bevelT");
    if (bevel) found.bevel = { w: Number(bevel.getAttribute("w") || 76200) / 9525, h: Number(bevel.getAttribute("h") || 76200) / 9525, kind: bevel.getAttribute("prst") || "circle" };
    const scene = first("scene3d");
    const lamp = child(scene, "lightRig");
    if (solid || lamp) {
      if (lamp) found.light = { rig: lamp.getAttribute("rig") || "threePt", from: lamp.getAttribute("dir") || "t", turn: (Number(child(lamp, "rot")?.getAttribute("rev")) || 0) / 60000 };
      if (solid?.getAttribute("prstMaterial")) found.material = solid.getAttribute("prstMaterial");
      const contour = pixels(solid, "contourW");
      if (contour > 0) found.contour = { width: contour, color: drawnColor(child(solid, "contourClr"), theme).color || "#000000" };
    }
    const camera = child(scene, "camera");
    const turned = child(camera, "rot");
    const name = camera?.getAttribute("prst") || "";
    const view = turned ? Object.fromEntries(["lat", "lon", "rev"].map((key) => [key, (Number(turned.getAttribute(key)) || 0) / 60000])) : CAMERAS[name];
    const slide = slideOf(name);
    if (slide || (view && Object.values(view).some((value) => value % 360))) {
      // Cameras named after a perspective show what is far away smaller. They take in 45 degrees unless the file says otherwise.
      const fov = (Number(camera.getAttribute("fov")) || 0) / 60000 || (/perspective/i.test(name) ? 45 : 0);
      found.view = slide ? { slide } : { ...view, ...(fov ? { fov } : {}) };
      const depth = pixels(solid, "extrusionH");
      if (depth > 0) {
        found.depth = depth;
        const sides = drawnColor(child(solid, "extrusionClr"), theme).color;
        if (sides) found.sides = sides;
      }
    }
    return found;
  }

  /** How a shape looks, for shape-view.js, or null when its form is not known. */
  function shapeLook(shape, theme, pictureOf) {
    const own = child(shape, "spPr");
    const form = child(own, "prstGeom");
    const kind = form?.getAttribute("prst") || "";
    const path = child(own, "custGeom") ? ownPath(child(own, "custGeom")) : null;
    if (!path?.paths.length && !window.ShapeView.known(kind)) return null;
    const style = child(shape, "style");
    const usual = (name, list) => {
      const reference = child(style, name);
      const number = Number(reference?.getAttribute("idx"));
      return number ? { node: list[number - 1], color: drawnColor(reference, theme).color } : { color: "" };
    };
    const [fills, lines] = [usual("fillRef", theme.fills), usual("lnRef", theme.lines)];
    const filled = kidsOf(own).find((node) => FILLS.test(local(node)));
    const none = { color: "", opacity: 1 };
    const fill = (filled ? fillOf(filled, theme, "", pictureOf)
      : (fills.node && fillOf(fills.node, theme, fills.color)) || (fills.color && { color: fills.color, opacity: 1 })) || none;
    const outline = child(own, "ln");
    const stroke = [outline, lines.node].map((node) => kidsOf(node).find((item) => /^(noFill|solidFill|gradFill)$/.test(local(item)))).find(Boolean);
    const line = stroke ? fillOf(stroke, theme, lines.color)?.color || "" : lines.color;
    const adjust = Object.fromEntries(kidsOf(child(form, "avLst")).map((node) => [node.getAttribute("name"), Number((node.getAttribute("fmla") || "").replace("val ", ""))])
      .filter(([, value]) => Number.isFinite(value)));
    const end = (name) => {
      const node = child(outline, name) || child(lines.node, name);
      const type = node?.getAttribute("type");
      return type && type !== "none" ? { type, w: SIZES[node.getAttribute("w")] || 3, len: SIZES[node.getAttribute("len")] || 3 } : null;
    };
    const [start, finish] = [end("headEnd"), end("tailEnd")];
    const frame = child(own, "xfrm");
    const flag = (name) => ["1", "true"].includes(frame?.getAttribute(name));
    const width = Number(outline?.getAttribute("w") || lines.node?.getAttribute("w")) || 9525;
    const effects = usual("effectRef", theme.effects);
    return {
      kind, ...(path ? { path } : {}), ...(Object.keys(adjust).length ? { adjust } : {}),
      fill: fill.color, opacity: fill.opacity, ...Object.fromEntries(["gradient", "pattern", "picture"].filter((name) => fill[name]).map((name) => [name, fill[name]])),
      ...effectsOf([own, effects.node], theme, effects.color, turnOf(shape).turn),
      line, width: width / 9525, dashed: !["", "solid"].includes(child(outline, "prstDash")?.getAttribute("val") || ""),
      ...(start ? { start } : {}), ...(finish ? { end: finish } : {}), flipH: flag("flipH"), flipV: flag("flipV"),
    };
  }

  /** How far a shape or picture is turned, in degrees. */
  function turnOf(shape) {
    const turn = (Number(child(child(shape, "spPr"), "xfrm")?.getAttribute("rot")) || 0) / 60000;
    return turn % 360 ? { turn: ((turn % 360) + 360) % 360 } : {};
  }

  /** The shadow and the glow of a picture. */
  function pictureEffects(picture, theme) {
    const style = Number(child(child(picture, "style"), "effectRef")?.getAttribute("idx"));
    const { shadow, glow } = effectsOf([child(picture, "spPr"), theme.effects[style - 1]], theme, "", turnOf(picture).turn);
    return { ...(shadow ? { shadow } : {}), ...(glow ? { glow } : {}) };
  }

  /** Whether the text of a shape is in the middle, and the form it is bent to. */
  function textPlace(shape) {
    const form = child(tags(shape, DRAWING, "bodyPr")[0], "prstTxWarp");
    const name = form?.getAttribute("prst") || "";
    const settings = Object.fromEntries(kidsOf(child(form, "avLst")).map((node) => [node.getAttribute("name"), Number(/^val (-?\d+)/.exec(node.getAttribute("fmla") || "")?.[1])]));
    return {
      ...(window.WordArt.known(name) ? { bend: { name, settings } } : {}),
      ...(tags(shape, DRAWING, "bodyPr")[0]?.getAttribute("anchor") === "ctr" ? { middle: true } : {}),
      ...(tags(shape, DRAWING, "pPr")[0]?.getAttribute("algn") === "ctr" ? { center: true } : {}),
    };
  }

  function shapeRuns(shape, theme) {
    const usual = drawnColor(child(child(shape, "style"), "fontRef"), theme).color;
    const paragraphs = tags(shape, DRAWING, "p");
    const blocks = paragraphs.length ? paragraphs : [shape];
    const runs = [];
    for (const paragraph of blocks) {
      if (runs.length) runs.push({ text: "\n", size: 0, bold: false, color: "" });
      const pieces = tags(paragraph, DRAWING, "r");
      const add = (text, props) => {
        if (!text) return;
        const size = Number(props?.getAttribute?.("sz"));
        const fill = kidsOf(props).find((node) => /^(solidFill|gradFill)$/.test(local(node)));
        const { gradient, ...ink } = (fill && fillOf(fill, theme)) || {};
        const color = ink.color || usual;
        const outline = child(props, "ln");
        const stroke = drawnColor(child(outline, "solidFill"), theme).color;
        const { shadow, glow } = props?.getAttribute ? effectsOf([props], theme) : {};
        const family = child(props, "latin")?.getAttribute("typeface") || "";
        runs.push({
          text,
          size: Number.isFinite(size) && size > 0 ? size / 100 : 0,
          bold: props?.getAttribute?.("b") === "1",
          color,
          ...(props?.getAttribute?.("i") === "1" ? { italic: true } : {}), ...(family && !family.startsWith("+") ? { family } : {}),
          ...(gradient ? { gradient } : {}), ...(stroke ? { stroke: { color: stroke, width: Math.max(0.5, pixels(outline, "w")) } } : {}),
          ...(shadow ? { shadow } : {}), ...(glow ? { glow } : {}),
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
    const theme = themeOf(files);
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
          const position = { ...anchorPosition(anchor), ...(tags(anchor, XDR, "to").length && !tags(anchor, XDR, "grpSp").length ? { covers: true } : {}) };
          sheets[index].maxRow = Math.max(sheets[index].maxRow, position.row, position.toRow ?? -1);
          sheets[index].maxCol = Math.max(sheets[index].maxCol, position.col, position.toCol ?? -1);
          const pictureOf = (blip) => {
            const path = drawingRels.get(blip.getAttributeNS(REL, "embed"))?.path;
            const data = files[path]?.content;
            return { url: imageUrl(files, path, urls, imageUrls), size: typeof data === "string" ? null : pictureSize(data) };
          };
          for (const picture of drawnOf(anchor, "pic")) {
            const embed = picture.getElementsByTagNameNS(DRAWING, "blip")[0]?.getAttributeNS(REL, "embed");
            const url = imageUrl(files, drawingRels.get(embed)?.path, urls, imageUrls);
            if (!url) continue;
            const name = picture.getElementsByTagNameNS(XDR, "cNvPr")[0]?.getAttribute("name") || "Image";
            sheets[index].items.push({ type: "image", url, name, ...position, ...cropOf(picture), ...turnOf(picture), ...placeInGroup(picture), ...pictureEffects(picture, theme) });
          }
          for (const shape of [...drawnOf(anchor, "sp"), ...drawnOf(anchor, "cxnSp")]) {
            const shaped = shapeRuns(shape, theme);
            const look = shapeLook(shape, theme, pictureOf);
            const placed = { ...(look ? { shape: look } : {}), ...position, ...turnOf(shape), ...placeInGroup(shape) };
            if (shaped.text) sheets[index].items.push({ type: "text", ...shaped, ...textPlace(shape), ...placed });
            else if (!look) sheets[index].plainShapes++;
            else if (look.fill || look.picture || look.line) sheets[index].items.push({ type: "shape", ...placed });
          }
          for (const frame of drawnOf(anchor, "graphicFrame")) {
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
      // What comes later in the file lies on top, but the list goes by place.
      sheets[index].stacked = sheets[index].items.slice();
      sheets[index].items.sort((a, b) => a.row - b.row || a.col - b.col);
    }
    return { sheets, urls };
  }

  window.CellObjects = { extract, cellsOf, chartSvg: window.ChartView.svg };
})();
