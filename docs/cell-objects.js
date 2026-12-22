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

  const MAX_POINTS = 240;
  const MAX_SERIES = 8;
  const COLORS = ["#2f7d8a", "#e07a3d", "#3d8b6e", "#d45d5d", "#6d7ea8", "#c49a3c", "#7d6b8a", "#5f8f4e"];
  const PLOT_KIND = {
    barChart: "bar",
    bar3DChart: "bar",
    lineChart: "line",
    line3DChart: "line",
    pieChart: "pie",
    pie3DChart: "pie",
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

  function escapeXml(text) {
    return String(text).replace(/[&<>"']/g, (ch) => ({
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      "\"": "&quot;",
      "'": "&apos;",
    }[ch]));
  }

  function clipText(text, max) {
    const value = String(text ?? "").replace(/\s+/g, " ").trim();
    return value.length > max ? `${value.slice(0, max - 1)}…` : value;
  }

  function round1(value) {
    return String(Math.round(value * 10) / 10);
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

  function readPlot(plot) {
    const kind = PLOT_KIND[local(plot)];
    if (!kind) return null;
    const series = [];
    let overflow = false;
    for (const node of elements(plot)) {
      if (local(node) !== "ser") continue;
      const values = cachedPoints(child(node, "val"), true);
      if (!values?.points.some((value) => typeof value === "number")) continue;
      if (values.overflow) overflow = true;
      const categories = cachedPoints(child(node, "cat"), false);
      if (categories?.overflow) overflow = true;
      const order = Number(child(node, "order")?.getAttribute("val"));
      series.push({
        name: seriesName(node),
        kind,
        order: Number.isFinite(order) ? order : series.length,
        values: values.points,
        categories: (categories?.points || []).map((point) => (point == null ? "" : String(point))),
      });
    }
    if (!series.length) return null;
    series.sort((a, b) => a.order - b.order);
    return {
      kind,
      grouping: child(plot, "grouping")?.getAttribute("val") || "clustered",
      horizontal: kind === "bar" && child(plot, "barDir")?.getAttribute("val") === "bar",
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

  function categoryLabels(series) {
    const count = Math.max(0, ...series.map((item) => Math.max(item.values.length, item.categories.length)));
    const labels = [];
    for (let index = 0; index < count; index += 1) {
      const found = series.map((item) => item.categories[index]).find((label) => label);
      labels.push(found || String(index + 1));
    }
    return labels;
  }

  function namedSeries(series) {
    return series.map((item, index) => ({
      name: item.name || `Series ${index + 1}`,
      kind: item.kind,
      values: item.values.slice(),
    }));
  }

  function pieChartData(plot, title) {
    const series = plot.series[0];
    if (series.values.some((value) => typeof value === "number" && value < 0)) return null;
    if (!series.values.some((value) => typeof value === "number" && value > 0)) return null;
    return {
      kind: "pie",
      horizontal: false,
      grouping: "clustered",
      title,
      categories: categoryLabels([series]),
      series: namedSeries([series]),
      truncated: plot.overflow || plot.series.length > 1,
    };
  }

  function axisChartData(plots, title) {
    const percent = plots.some((plot) => plot.grouping === "percentStacked");
    if (percent && plots.some((plot) => plot.grouping !== "percentStacked" || plot.kind !== "bar")) return null;
    let truncated = plots.some((plot) => plot.overflow);
    let series = plots.flatMap((plot) => plot.series);
    if (series.length > MAX_SERIES) {
      series = series.slice(0, MAX_SERIES);
      truncated = true;
    }
    series = series.map((item) => ({ ...item, values: item.values.slice() }));
    if (percent) {
      const count = Math.max(...series.map((item) => item.values.length));
      let kept = 0;
      for (let index = 0; index < count; index += 1) {
        const numbers = series.map((item) => item.values[index]).filter((value) => typeof value === "number");
        const complete = numbers.length === series.length && numbers.every((value) => value >= 0);
        const positive = numbers.some((value) => value > 0);
        if (!complete || !positive) {
          if (numbers.length) truncated = true;
          series.forEach((item) => {
            if (index < item.values.length) item.values[index] = null;
          });
        } else kept += 1;
      }
      if (!kept) return null;
    }
    const bars = plots.filter((plot) => plot.kind === "bar");
    let grouping = "clustered";
    if (percent) grouping = "percentStacked";
    else if (bars.length && bars.every((plot) => plot.grouping === "stacked")) grouping = "stacked";
    else if (!bars.length && plots.every((plot) => plot.grouping === "stacked")) grouping = "stacked";
    const prepared = namedSeries(series);
    return {
      kind: prepared.some((item) => item.kind === "bar") ? "bar" : "line",
      horizontal: plots.every((plot) => plot.kind === "bar" && plot.horizontal),
      grouping,
      title,
      categories: categoryLabels(series),
      series: prepared,
      truncated,
    };
  }

  function chartFromXml(document) {
    if (!document) return null;
    const plotArea = descendant(document, "plotArea");
    if (!plotArea) return null;
    const plots = elements(plotArea).map(readPlot).filter(Boolean);
    if (!plots.length) return null;
    const title = chartTitle(document);
    const axes = plots.filter((plot) => plot.kind !== "pie");
    if (!axes.length) return pieChartData(plots.find((plot) => plot.kind === "pie"), title);
    const chart = axisChartData(axes, title);
    if (!chart) return null;
    if (plots.length !== axes.length) chart.truncated = true;
    chart.categoryTitle = axisLabel(plotArea, "catAx");
    chart.valueTitle = axisLabel(plotArea, "valAx");
    return chart;
  }

  function axisLabel(plotArea, name) {
    const title = child(descendant(plotArea, name), "title");
    if (!title) return "";
    const rich = tags(title, DRAWING, "t").map((node) => node.textContent || "").join("").trim();
    if (rich) return rich;
    return (descendant(title, "v")?.textContent || "").trim();
  }

  function formatTick(value, percent) {
    if (percent) return `${Math.round(value * 100)}%`;
    if (!Number.isFinite(value)) return "";
    const abs = Math.abs(value);
    if (abs !== 0 && (abs >= 10000 || abs < 0.01)) return value.toExponential(1).replace("e+", "e");
    const rounded = Math.round(value * 100) / 100;
    return Object.is(rounded, -0) ? "0" : String(rounded);
  }

  function chartFrame(model) {
    const title = clipText(model.title, 48);
    const note = model.truncated ? "Not every cached point is shown." : "";
    const categoryTitle = clipText(model.categoryTitle || "", 24);
    const valueTitle = clipText(model.valueTitle || "", 24);
    const width = 360;
    const height = 200;
    const top = 8 + (title ? 16 : 0);
    const bottom = 28 + (note ? 14 : 0) + (categoryTitle ? 16 : 0);
    return {
      width,
      height,
      title,
      note,
      categoryTitle,
      valueTitle,
      plotL: (model.horizontal ? 78 : 42) + (!model.horizontal && valueTitle ? 14 : 0),
      plotR: width - 12,
      plotT: top,
      plotB: height - bottom,
    };
  }

  function svgShell(model, box, body) {
    const label = escapeXml(clipText(`${box.title || "Chart"} ${model.kind} chart`, 90));
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${box.width} ${box.height}" role="img" aria-label="${label}"><rect width="${box.width}" height="${box.height}" fill="#fff"/>${body}</svg>`;
  }

  function legendMarkup(items, box) {
    const shown = items.slice(0, 4);
    let cursor = box.plotL;
    const y = box.categoryTitle ? box.plotB + 24 : box.height - (box.note ? 22 : 10);
    const marks = shown.map((item) => {
      const text = clipText(item.text, 14);
      const mark = `<rect x="${round1(cursor)}" y="${y - 7}" width="8" height="8" fill="${item.color}"/><text x="${round1(cursor + 11)}" y="${y}" fill="#34505c" font-size="9" font-family="Segoe UI, sans-serif">${escapeXml(text)}</text>`;
      cursor += 22 + text.length * 5.2;
      return mark;
    });
    if (items.length > shown.length) {
      marks.push(`<text x="${round1(cursor)}" y="${y}" fill="#8293a0" font-size="9" font-family="Segoe UI, sans-serif">+${items.length - shown.length}</text>`);
    }
    return marks.join("");
  }

  function chromeMarkup(box) {
    const title = box.title
      ? `<text x="${box.plotL}" y="16" fill="#24343c" font-size="12" font-weight="700" font-family="Segoe UI, sans-serif">${escapeXml(box.title)}</text>`
      : "";
    const note = box.note
      ? `<text x="${box.plotL}" y="${box.height - 6}" fill="#8293a0" font-size="9" font-family="Segoe UI, sans-serif">${escapeXml(box.note)}</text>`
      : "";
    return title + note;
  }

  function valueDomain(model) {
    if (model.grouping === "percentStacked") return { min: 0, max: 1 };
    const bars = model.series.filter((item) => item.kind === "bar");
    const lines = model.series.filter((item) => item.kind === "line");
    const stackBars = model.grouping === "stacked" && bars.length > 0;
    const stackLines = model.grouping === "stacked" && bars.length === 0;
    let min = 0;
    let max = 0;
    const consider = (value) => {
      if (typeof value !== "number") return;
      min = Math.min(min, value);
      max = Math.max(max, value);
    };
    const count = Math.max(...model.series.map((item) => item.values.length));
    for (let index = 0; index < count; index += 1) {
      if (stackBars) {
        let positive = 0;
        let negative = 0;
        for (const item of bars) {
          const value = item.values[index];
          if (typeof value !== "number") continue;
          if (value >= 0) positive += value;
          else negative += value;
        }
        consider(positive);
        consider(negative);
      } else bars.forEach((item) => consider(item.values[index]));
      if (stackLines) {
        let positive = 0;
        let negative = 0;
        for (const item of lines) {
          const value = item.values[index];
          if (typeof value !== "number") continue;
          if (value >= 0) positive += value;
          else negative += value;
        }
        consider(positive);
        consider(negative);
      } else lines.forEach((item) => consider(item.values[index]));
    }
    if (max === min) max = min === 0 ? 1 : min + Math.abs(min);
    return { min, max };
  }

  function stackSpans(series, index, percent) {
    if (percent) {
      const total = series.reduce((sum, item) => {
        const value = item.values[index];
        return typeof value === "number" && value > 0 ? sum + value : sum;
      }, 0);
      let cursor = 0;
      return series.map((item) => {
        const value = item.values[index];
        if (typeof value !== "number" || value <= 0 || total <= 0) return null;
        const start = cursor;
        cursor += value / total;
        return { start, end: cursor };
      });
    }
    let positive = 0;
    let negative = 0;
    return series.map((item) => {
      const value = item.values[index];
      if (typeof value !== "number") return null;
      if (value >= 0) {
        const start = positive;
        positive += value;
        return { start, end: positive };
      }
      const start = negative;
      negative += value;
      return { start, end: negative };
    });
  }

  function axisSvg(model) {
    const box = chartFrame(model);
    const domain = valueDomain(model);
    const count = Math.max(1, model.categories.length);
    const span = domain.max - domain.min || 1;
    const yOf = (value) => box.plotB - ((value - domain.min) / span) * (box.plotB - box.plotT);
    const xOf = (value) => box.plotL + ((value - domain.min) / span) * (box.plotR - box.plotL);
    const bars = model.series.filter((item) => item.kind === "bar");
    const lines = model.series.filter((item) => item.kind === "line");
    const stackBars = model.grouping !== "clustered" && bars.length > 0;
    const stackLines = model.grouping === "stacked" && bars.length === 0;
    const parts = [chromeMarkup(box)];
    const ticks = model.grouping === "percentStacked" ? [0, 0.5, 1] : [0, 1, 2, 3].map((step) => domain.min + span * (step / 3));
    for (const tick of ticks) {
      const label = escapeXml(formatTick(tick, model.grouping === "percentStacked"));
      if (model.horizontal) {
        const x = xOf(tick);
        parts.push(`<line x1="${round1(x)}" y1="${box.plotT}" x2="${round1(x)}" y2="${box.plotB}" stroke="#e4ecee"/>`);
        parts.push(`<text x="${round1(x)}" y="${box.plotB + 12}" fill="#8293a0" font-size="9" text-anchor="middle" font-family="Segoe UI, sans-serif">${label}</text>`);
      } else {
        const y = yOf(tick);
        parts.push(`<line x1="${box.plotL}" y1="${round1(y)}" x2="${box.plotR}" y2="${round1(y)}" stroke="#e4ecee"/>`);
        parts.push(`<text x="${box.plotL - 4}" y="${round1(y + 3)}" fill="#8293a0" font-size="9" text-anchor="end" font-family="Segoe UI, sans-serif">${label}</text>`);
      }
    }
    const labelAt = [];
    if (count <= 6) for (let index = 0; index < count; index += 1) labelAt.push(index);
    else labelAt.push(0, Math.floor((count - 1) / 2), count - 1);
    for (const index of labelAt) {
      const text = escapeXml(clipText(model.categories[index] || String(index + 1), 10));
      if (model.horizontal) {
        const y = box.plotT + ((index + 0.5) * (box.plotB - box.plotT)) / count;
        parts.push(`<text x="${box.plotL - 4}" y="${round1(y + 3)}" fill="#8293a0" font-size="9" text-anchor="end" font-family="Segoe UI, sans-serif">${text}</text>`);
      } else {
        const x = box.plotL + ((index + 0.5) * (box.plotR - box.plotL)) / count;
        parts.push(`<text x="${round1(x)}" y="${box.plotB + 12}" fill="#8293a0" font-size="9" text-anchor="middle" font-family="Segoe UI, sans-serif">${text}</text>`);
      }
    }
    const group = model.horizontal
      ? (box.plotB - box.plotT) / count
      : (box.plotR - box.plotL) / count;
    model.series.forEach((item, seriesIndex) => {
      const color = COLORS[seriesIndex % COLORS.length];
      if (item.kind === "bar") {
        const slot = bars.indexOf(item);
        const slots = Math.max(bars.length, 1);
        const gap = group * (stackBars ? 0.28 : 0.2);
        const thickness = stackBars ? group - gap : (group - gap) / slots;
        for (let index = 0; index < count; index += 1) {
          const value = item.values[index];
          if (typeof value !== "number") continue;
          const spanValue = stackBars ? stackSpans(bars, index, model.grouping === "percentStacked")[slot] : null;
          if (stackBars && !spanValue) continue;
          const start = spanValue ? spanValue.start : 0;
          const end = spanValue ? spanValue.end : value;
          if (model.horizontal) {
            const y = box.plotT + index * group + gap / 2 + (stackBars ? 0 : slot * thickness);
            const x = Math.min(xOf(start), xOf(end));
            const width = Math.abs(xOf(end) - xOf(start));
            if (width < 0.5) continue;
            parts.push(`<rect data-series="${seriesIndex}" data-index="${index}" data-value="${value}" x="${round1(x)}" y="${round1(y)}" width="${round1(width)}" height="${round1(thickness)}" fill="${color}"/>`);
          } else {
            const x = box.plotL + index * group + gap / 2 + (stackBars ? 0 : slot * thickness);
            const y = Math.min(yOf(start), yOf(end));
            const height = Math.abs(yOf(end) - yOf(start));
            if (height < 0.5) continue;
            parts.push(`<rect data-series="${seriesIndex}" data-index="${index}" data-value="${value}" x="${round1(x)}" y="${round1(y)}" width="${round1(thickness)}" height="${round1(height)}" fill="${color}"/>`);
          }
        }
        return;
      }
      const lineIndex = lines.indexOf(item);
      let current = [];
      const flush = () => {
        if (!current.length) return;
        parts.push(`<polyline data-series="${seriesIndex}" fill="none" stroke="${color}" stroke-width="2" points="${current.join(" ")}"/>`);
        current = [];
      };
      for (let index = 0; index < count; index += 1) {
        let value = item.values[index];
        if (stackLines) {
          value = null;
          if (typeof item.values[index] === "number") {
            let sum = 0;
            let open = true;
            for (let lower = 0; lower <= lineIndex; lower += 1) {
              const part = lines[lower].values[index];
              if (typeof part !== "number") {
                open = false;
                break;
              }
              sum += part;
            }
            if (open) value = sum;
          }
        }
        if (typeof value !== "number") {
          flush();
          continue;
        }
        const x = model.horizontal
          ? xOf(value)
          : box.plotL + ((index + 0.5) * (box.plotR - box.plotL)) / count;
        const y = model.horizontal
          ? box.plotT + ((index + 0.5) * (box.plotB - box.plotT)) / count
          : yOf(value);
        current.push(`${round1(x)},${round1(y)}`);
        parts.push(`<circle data-series="${seriesIndex}" data-index="${index}" data-value="${item.values[index]}" cx="${round1(x)}" cy="${round1(y)}" r="2.5" fill="${color}"/>`);
      }
      flush();
    });
    if (box.valueTitle && !model.horizontal) {
      const y = (box.plotT + box.plotB) / 2;
      parts.push(`<text data-axis="value" transform="rotate(-90 12 ${round1(y)})" x="12" y="${round1(y)}" fill="#34505c" font-size="9" text-anchor="middle" font-family="Segoe UI, sans-serif">${escapeXml(box.valueTitle)}</text>`);
    }
    if (box.categoryTitle) {
      parts.push(`<text data-axis="category" x="${round1((box.plotL + box.plotR) / 2)}" y="${box.height - 6}" fill="#34505c" font-size="9" text-anchor="middle" font-family="Segoe UI, sans-serif">${escapeXml(box.categoryTitle)}</text>`);
    }
    parts.push(legendMarkup(model.series.map((item, index) => ({
      color: COLORS[index % COLORS.length],
      text: item.name,
    })), box));
    return svgShell(model, box, parts.join(""));
  }

  function pieSvg(model) {
    const box = chartFrame({ ...model, horizontal: false });
    const values = model.series[0]?.values || [];
    const slices = [];
    let total = 0;
    values.forEach((value, index) => {
      if (typeof value === "number" && value > 0) {
        slices.push({ index, value });
        total += value;
      }
    });
    if (!total) return "";
    const cx = (box.plotL + box.plotR) / 2;
    const cy = (box.plotT + box.plotB) / 2;
    const radius = Math.max(8, Math.min(box.plotR - box.plotL, box.plotB - box.plotT) / 2 - 4);
    const parts = [chromeMarkup(box)];
    if (slices.length === 1) {
      const slice = slices[0];
      parts.push(`<circle data-index="${slice.index}" data-value="${slice.value}" cx="${round1(cx)}" cy="${round1(cy)}" r="${round1(radius)}" fill="${COLORS[slice.index % COLORS.length]}"/>`);
    } else {
      let angle = -Math.PI / 2;
      for (const slice of slices) {
        const sweep = (slice.value / total) * Math.PI * 2;
        const end = angle + sweep;
        const large = sweep > Math.PI ? 1 : 0;
        const startX = cx + radius * Math.cos(angle);
        const startY = cy + radius * Math.sin(angle);
        const endX = cx + radius * Math.cos(end);
        const endY = cy + radius * Math.sin(end);
        parts.push(`<path data-index="${slice.index}" data-value="${slice.value}" d="M ${round1(cx)} ${round1(cy)} L ${round1(startX)} ${round1(startY)} A ${round1(radius)} ${round1(radius)} 0 ${large} 1 ${round1(endX)} ${round1(endY)} Z" fill="${COLORS[slice.index % COLORS.length]}"/>`);
        angle = end;
      }
    }
    parts.push(legendMarkup(slices.map((slice) => ({
      color: COLORS[slice.index % COLORS.length],
      text: model.categories[slice.index] || String(slice.index + 1),
    })), box));
    return svgShell(model, box, parts.join(""));
  }

  function chartSvg(model) {
    if (!model?.series?.length) return "";
    return model.kind === "pie" ? pieSvg(model) : axisSvg(model);
  }

  function chartView(files, chartPath, urls, imageUrls) {
    if (!chartPath) return { preview: "", chartData: null };
    const chartXml = xml(files, chartPath);
    if (!chartXml) return { preview: "", chartData: null };
    const embed = chartXml.getElementsByTagNameNS(DRAWING, "blip")[0]?.getAttributeNS(REL, "embed");
    const imagePath = embed ? relations(files, chartPath).get(embed)?.path : "";
    const preview = imagePath ? imageUrl(files, imagePath, urls, imageUrls) : "";
    return { preview, chartData: preview ? null : chartFromXml(chartXml) };
  }

  function shapeRuns(shape) {
    const paragraphs = tags(shape, DRAWING, "p");
    const blocks = paragraphs.length ? paragraphs : [shape];
    const runs = [];
    for (const paragraph of blocks) {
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
            sheets[index].items.push({ type: "image", url, name, ...position });
          }
          for (const shape of tags(anchor, XDR, "sp")) {
            const shaped = shapeRuns(shape);
            if (shaped.text) sheets[index].items.push({ type: "text", ...shaped, ...position });
            else sheets[index].plainShapes++;
          }
          for (const frame of tags(anchor, XDR, "graphicFrame")) {
            const chartId = frame.getElementsByTagNameNS(CHART, "chart")[0]?.getAttributeNS(REL, "id");
            const name = frame.getElementsByTagNameNS(XDR, "cNvPr")[0]?.getAttribute("name") || "Chart";
            const view = chartView(files, drawingRels.get(chartId)?.path, urls, imageUrls);
            if (view.chartData && !view.chartData.title) view.chartData.title = name;
            sheets[index].items.push(view.preview
              ? { type: "image", url: view.preview, name, chart: true, ...position }
              : { type: "chart", name, ...(view.chartData ? { chartData: view.chartData } : {}), ...position });
          }
        }
      }
      sheets[index].items.sort((a, b) => a.row - b.row || a.col - b.col);
    }
    return { sheets, urls };
  }

  window.CellObjects = { extract, chartSvg };
})();
