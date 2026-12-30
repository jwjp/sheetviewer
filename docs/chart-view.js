// Draws a chart from the numbers that a file stores for it, whatever the format of the file.
// `model` takes plots of { kind, grouping, horizontal, secondary, lines, filled, hole, series: [{ name, order, color,
// colors, values, categories, xs, sizes }], overflow } and returns what `svg` draws, or null.
// Loaded as a classic script in the page and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.ChartView = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const MAX_POINTS = 1000;
  const MAX_SERIES = 30;
  const COLORS = ["#2f7d8a", "#e07a3d", "#3d8b6e", "#d45d5d", "#6d7ea8", "#c49a3c", "#7d6b8a", "#5f8f4e"];
  const FONT = 'font-family="Segoe UI, sans-serif"';
  const isNumber = (value) => typeof value === "number" && Number.isFinite(value);

  function escapeXml(text) {
    return String(text).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&apos;" }[ch]));
  }

  /** The width of text in letters, where a Korean, Chinese, or Japanese one counts as two. */
  const widthOf = (text) => Array.from(text).reduce((sum, sign) => sum + (sign.codePointAt(0) >= 0x1100 ? 2 : 1), 0);

  function clipText(text, max) {
    const value = String(text ?? "").replace(/\s+/g, " ").trim();
    if (widthOf(value) <= max) return value;
    let kept = "";
    for (const sign of value) {
      if (widthOf(kept + sign) >= max) break;
      kept += sign;
    }
    return `${kept}…`;
  }

  const round1 = (value) => String(Math.round(value * 10) / 10);
  const safeColor = (color) => (/^#[0-9a-f]{6}$/i.test(color || "") ? color : "");
  const colorOf = (item, index) => safeColor(item.color) || COLORS[index % COLORS.length];
  const pointColor = (item, index) => safeColor(item.colors?.[index]) || COLORS[index % COLORS.length];

  function label(x, y, text, { anchor = "", color = "#8293a0", size = 9, more = "" } = {}) {
    return `<text ${more}x="${round1(x)}" y="${round1(y)}" fill="${color}" font-size="${size}"${anchor ? ` text-anchor="${anchor}"` : ""} ${FONT}>${escapeXml(text)}</text>`;
  }

  // ---- From the plots of a file to one model ----

  function categoryLabels(series) {
    const count = Math.max(0, ...series.map((item) => Math.max(item.values.length, item.categories?.length || 0)));
    return Array.from({ length: count }, (_, index) =>
      series.map((item) => item.categories?.[index]).find((text) => text) || String(index + 1));
  }

  function pieModel(plot) {
    const [series] = plot.series;
    if (series.values.some((value) => isNumber(value) && value < 0)) return null;
    if (!series.values.some((value) => isNumber(value) && value > 0)) return null;
    return {
      kind: "pie", horizontal: false, grouping: "clustered", hole: plot.hole || 0,
      categories: categoryLabels([series]), series: [series], truncated: Boolean(plot.overflow || plot.series.length > 1),
    };
  }

  /** Empties the places where a share of the whole means nothing. Returns whether any place is left. */
  function keepShares(series) {
    const count = Math.max(...series.map((item) => item.values.length));
    let kept = 0;
    let dropped = false;
    for (let index = 0; index < count; index += 1) {
      const numbers = series.map((item) => item.values[index]).filter(isNumber);
      if (numbers.length === series.length && numbers.every((value) => value >= 0) && numbers.some((value) => value > 0)) kept += 1;
      else {
        dropped ||= numbers.length > 0;
        for (const item of series) if (index < item.values.length) item.values[index] = null;
      }
    }
    return { kept, dropped };
  }

  function axisModel(plots) {
    const percent = plots.some((plot) => plot.grouping === "percentStacked");
    if (percent && plots.some((plot) => plot.grouping !== "percentStacked" || plot.kind !== plots[0].kind)) return null;
    let truncated = plots.some((plot) => plot.overflow);
    let series = plots.flatMap((plot) => plot.series.map((item) => ({ ...item, kind: plot.kind, secondary: Boolean(plot.secondary), values: item.values.slice() })));
    if (series.length > MAX_SERIES) {
      series = series.slice(0, MAX_SERIES);
      truncated = true;
    }
    if (percent) {
      const { kept, dropped } = keepShares(series);
      if (!kept) return null;
      truncated ||= dropped;
    }
    // A second axis means something only beside a first one.
    if (percent || series.every((item) => item.secondary)) for (const item of series) item.secondary = false;
    const bars = plots.filter((plot) => plot.kind === "bar");
    const leading = bars.length ? bars : plots;
    const grouping = percent ? "percentStacked" : leading.every((plot) => plot.grouping === "stacked") ? "stacked" : "clustered";
    return {
      kind: ["bar", "area", "line"].find((kind) => series.some((item) => item.kind === kind)),
      horizontal: plots.every((plot) => plot.kind === "bar" && plot.horizontal),
      grouping, categories: categoryLabels(series), series, truncated: Boolean(truncated),
    };
  }

  function pointModel(plots) {
    const series = plots.flatMap((plot) => plot.series.map((item) => ({ ...item, kind: plot.kind, line: Boolean(plot.lines) && item.line !== false })));
    // Without numbers along the bottom, the points are counted.
    for (const item of series) if (!item.xs?.some(isNumber)) item.xs = item.values.map((_, index) => index + 1);
    if (!series.some((item) => item.values.some((value, index) => isNumber(value) && isNumber(item.xs[index])))) return null;
    return {
      kind: plots[0].kind, horizontal: false, grouping: "clustered", categories: [], series: series.slice(0, MAX_SERIES),
      truncated: series.length > MAX_SERIES || plots.some((plot) => plot.overflow),
    };
  }

  function radarModel(plots) {
    const series = plots.flatMap((plot) => plot.series.map((item) => ({ ...item, kind: "radar", filled: Boolean(plot.filled) })));
    const categories = categoryLabels(series);
    if (categories.length < 3) return null;
    return {
      kind: "radar", horizontal: false, grouping: "clustered", categories, series: series.slice(0, MAX_SERIES),
      truncated: series.length > MAX_SERIES || plots.some((plot) => plot.overflow),
    };
  }

  function model(plots, { title = "", categoryTitle = "", valueTitle = "" } = {}) {
    const usable = plots.map((plot) => {
      const overflow = plot.overflow || plot.series.some((item) => item.values.length > MAX_POINTS);
      const cut = (list) => list?.slice(0, MAX_POINTS);
      const series = plot.series.filter((item) => item.values.some(isNumber))
        .map((item) => ({ ...item, values: cut(item.values), categories: cut(item.categories), xs: cut(item.xs), sizes: cut(item.sizes) }))
        .sort((a, b) => (a.order || 0) - (b.order || 0));
      return { ...plot, series, overflow };
    }).filter((plot) => plot.series.length);
    if (!usable.length) return null;
    const of = (...kinds) => usable.filter((plot) => kinds.includes(plot.kind));
    const [axes, points, radars, pies] = [of("bar", "line", "area"), of("scatter", "bubble"), of("radar"), of("pie")];
    const [chosen, build] = [[axes, axisModel], [points, pointModel], [radars, radarModel], [pies.slice(0, 1), (list) => pieModel(list[0])]]
      .find(([list]) => list.length) || [];
    const found = chosen && build(chosen);
    if (!found) return null;
    const withAxes = found.kind !== "pie" && found.kind !== "radar";
    return {
      ...found,
      title,
      categoryTitle: withAxes ? categoryTitle : "",
      valueTitle: withAxes ? valueTitle : "",
      series: found.series.map((item, index) => ({ ...item, name: item.name || `Series ${index + 1}` })),
      truncated: found.truncated || chosen.length !== usable.length,
    };
  }

  // ---- Parts that every chart has ----

  function formatTick(value, percent) {
    if (percent) return `${Math.round(value * 100)}%`;
    if (!Number.isFinite(value)) return "";
    const abs = Math.abs(value);
    if (abs !== 0 && (abs >= 1000000 || abs < 0.01)) return value.toExponential(1).replace("e+", "e");
    const rounded = Math.round(value * 100) / 100;
    return Object.is(rounded, -0) ? "0" : String(rounded);
  }

  function frame(chart) {
    const title = clipText(chart.title, 48);
    const note = chart.truncated ? "Not every cached point is shown." : "";
    const categoryTitle = clipText(chart.categoryTitle || "", 24);
    const valueTitle = clipText(chart.valueTitle || "", 24);
    const [width, height] = [360, 200];
    return {
      width, height, title, note, categoryTitle, valueTitle,
      plotL: (chart.horizontal ? 78 : 42) + (!chart.horizontal && valueTitle ? 14 : 0),
      plotR: width - (chart.series.some((item) => item.secondary) ? 42 : 12),
      plotT: 8 + (title ? 16 : 0),
      plotB: height - 34 - (note ? 14 : 0) - (categoryTitle ? 16 : 0),
    };
  }

  function shell(chart, box, parts) {
    const name = escapeXml(clipText(`${box.title || "Chart"} ${chart.kind} chart`, 90));
    const title = box.title ? label(box.plotL, 16, box.title, { color: "#24343c", size: 12, more: 'font-weight="700" ' }) : "";
    const note = box.note ? label(box.plotL, box.height - 6, box.note) : "";
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${box.width} ${box.height}" role="img" aria-label="${name}">` +
      `<rect width="${box.width}" height="${box.height}" fill="#fff"/>${title}${note}${parts.join("")}</svg>`;
  }

  function legend(items, box) {
    const shown = [];
    let cursor = box.plotL;
    for (const item of items) {
      cursor += 22 + widthOf(clipText(item.text, 14)) * 5.2;
      if (shown.length && cursor > box.width - 20) break;
      shown.push(item);
    }
    cursor = box.plotL;
    const y = box.categoryTitle ? box.plotB + 24 : box.height - (box.note ? 22 : 10);
    const marks = shown.map((item) => {
      const text = clipText(item.text, 14);
      const mark = `<rect x="${round1(cursor)}" y="${y - 7}" width="8" height="8" fill="${item.color}"/>${label(cursor + 11, y, text, { color: "#34505c" })}`;
      cursor += 22 + widthOf(text) * 5.2;
      return mark;
    });
    if (items.length > shown.length) marks.push(label(cursor, y, `+${items.length - shown.length}`));
    return marks.join("");
  }

  const seriesLegend = (chart, box) => legend(chart.series.map((item, index) => ({ color: colorOf(item, index), text: item.name })), box);

  function axisTitles(box, horizontal) {
    const parts = [];
    if (box.valueTitle && !horizontal) {
      const y = (box.plotT + box.plotB) / 2;
      parts.push(label(12, y, box.valueTitle, { anchor: "middle", color: "#34505c", more: `data-axis="value" transform="rotate(-90 12 ${round1(y)})" ` }));
    }
    if (box.categoryTitle)
      parts.push(label((box.plotL + box.plotR) / 2, box.height - 6, box.categoryTitle, { anchor: "middle", color: "#34505c", more: 'data-axis="category" ' }));
    return parts.join("");
  }

  const upLine = (box, x) => `<line x1="${round1(x)}" y1="${box.plotT}" x2="${round1(x)}" y2="${box.plotB}" stroke="#e4ecee"/>`;
  const acrossLine = (box, y) => `<line x1="${box.plotL}" y1="${round1(y)}" x2="${box.plotR}" y2="${round1(y)}" stroke="#e4ecee"/>`;

  // ---- Bars, lines, and areas ----

  /** Where each series starts and ends at one place when they stand on each other. */
  function spans(series, index, percent) {
    const values = series.map((item) => (isNumber(item.values[index]) ? item.values[index] : null));
    const total = percent ? values.reduce((sum, value) => sum + Math.max(0, value || 0), 0) : 1;
    let positive = 0;
    let negative = 0;
    return values.map((value) => {
      if (value == null || total <= 0) return null;
      const size = value / total;
      const start = size >= 0 ? positive : negative;
      if (size >= 0) positive += size;
      else negative += size;
      return { start, end: start + size };
    });
  }

  function axisSvg(chart) {
    const box = frame(chart);
    const count = Math.max(1, chart.categories.length);
    const percent = chart.grouping === "percentStacked";
    // Bars and areas stand on each other when the file says so. Lines do only on their own.
    const groups = ["bar", "area", "line"].flatMap((kind) => [false, true].map((secondary) =>
      chart.series.filter((item) => item.kind === kind && Boolean(item.secondary) === secondary))).filter((group) => group.length);
    const placed = new Map();
    const scales = [{ min: 0, max: percent ? 1 : 0 }, { min: 0, max: 0 }];
    const scaleOf = (item) => scales[item.secondary ? 1 : 0];
    groups.forEach((group, place) => {
      const stacked = chart.grouping !== "clustered" && place === 0;
      const scale = scaleOf(group[0]);
      group.forEach((item) => placed.set(item, { stacked, spans: [] }));
      for (let index = 0; index < count; index += 1) {
        const found = stacked ? spans(group, index, percent)
          : group.map((item) => (isNumber(item.values[index]) ? { start: 0, end: item.values[index] } : null));
        // A line that stands on a missing value has nowhere to be.
        const gap = stacked && group[0].kind !== "bar" ? found.indexOf(null) : -1;
        found.forEach((span, slot) => {
          const shown = gap >= 0 && slot > gap ? null : span;
          placed.get(group[slot]).spans.push(shown);
          if (shown) Object.assign(scale, { min: Math.min(scale.min, shown.end), max: Math.max(scale.max, shown.end) });
        });
      }
    });
    for (const scale of scales) if (scale.max === scale.min) scale.max = scale.min + 1;
    const share = (value, { min, max }) => (value - min) / (max - min);
    const yOf = (value, scale = scales[0]) => box.plotB - share(value, scale) * (box.plotB - box.plotT);
    const xOf = (value, scale = scales[0]) => box.plotL + share(value, scale) * (box.plotR - box.plotL);
    const ticks = ({ min, max }) => (percent ? [0, 0.5, 1] : [0, 1, 2, 3].map((step) => min + (max - min) * (step / 3)));
    const group = (chart.horizontal ? box.plotB - box.plotT : box.plotR - box.plotL) / count;
    const middle = (index) => (chart.horizontal ? box.plotT : box.plotL) + (index + 0.5) * group;
    const parts = [];
    for (const tick of ticks(scales[0])) {
      const text = formatTick(tick, percent);
      if (chart.horizontal) parts.push(upLine(box, xOf(tick)), label(xOf(tick), box.plotB + 12, text, { anchor: "middle" }));
      else parts.push(acrossLine(box, yOf(tick)), label(box.plotL - 4, yOf(tick) + 3, text, { anchor: "end" }));
    }
    if (chart.series.some((item) => item.secondary))
      for (const tick of ticks(scales[1])) parts.push(label(box.plotR + 4, yOf(tick, scales[1]) + 3, formatTick(tick), { anchor: "start" }));
    for (const index of count <= 6 ? Array.from({ length: count }, (_, place) => place) : [0, Math.floor((count - 1) / 2), count - 1]) {
      const text = clipText(chart.categories[index] || String(index + 1), 10);
      if (chart.horizontal) parts.push(label(box.plotL - 4, middle(index) + 3, text, { anchor: "end" }));
      else parts.push(label(middle(index), box.plotB + 12, text, { anchor: "middle" }));
    }

    const bars = chart.series.filter((item) => item.kind === "bar");
    const drawBars = (item, order) => {
      const { stacked, spans: own } = placed.get(item);
      const gap = group * (stacked ? 0.28 : 0.2);
      const thickness = stacked ? group - gap : (group - gap) / bars.length;
      own.forEach((place, index) => {
        if (!place) return;
        const across = middle(index) - group / 2 + gap / 2 + (stacked ? 0 : bars.indexOf(item) * thickness);
        const at = chart.horizontal ? xOf : yOf;
        const [from, to] = [at(place.start, scaleOf(item)), at(place.end, scaleOf(item))].sort((a, b) => a - b);
        if (to - from < 0.5) return;
        const shape = chart.horizontal
          ? { x: from, y: across, width: to - from, height: thickness }
          : { x: across, y: from, width: thickness, height: to - from };
        parts.push(`<rect data-series="${order}" data-index="${index}" data-value="${item.values[index]}"${
          Object.entries(shape).map(([name, value]) => ` ${name}="${round1(value)}"`).join("")} fill="${safeColor(item.colors?.[index]) || colorOf(item, order)}"/>`);
      });
    };
    const drawLine = (item, order) => {
      const color = colorOf(item, order);
      const run = [];
      const flush = () => {
        if (run.length && item.kind === "area") {
          const edge = [...run.map(([x, , top]) => `${x},${top}`), ...run.map(([x, bottom]) => `${x},${bottom}`).reverse()];
          parts.push(`<polygon data-series="${order}" fill="${color}" fill-opacity="0.75" points="${edge.join(" ")}"/>`);
        } else if (run.length && item.line !== false) {
          parts.push(`<polyline data-series="${order}" fill="none" stroke="${color}" stroke-width="2" points="${run.map(([x, , y]) => `${x},${y}`).join(" ")}"/>`);
        }
        run.length = 0;
      };
      placed.get(item).spans.forEach((place, index) => {
        if (!place) {
          flush();
          return;
        }
        const x = round1(middle(index));
        const y = round1(yOf(place.end, scaleOf(item)));
        run.push([x, round1(yOf(place.start, scaleOf(item))), y]);
        if (item.kind === "line")
          parts.push(`<circle data-series="${order}" data-index="${index}" data-value="${item.values[index]}" cx="${x}" cy="${y}" r="${count > 60 ? 1 : 2.5}" fill="${color}"/>`);
      });
      flush();
    };
    // Areas lie at the back, so that they do not hide the rest.
    for (const kind of ["area", "bar", "line"])
      chart.series.forEach((item, order) => item.kind === kind && (kind === "bar" ? drawBars : drawLine)(item, order));
    parts.push(axisTitles(box, chart.horizontal), seriesLegend(chart, box));
    return shell(chart, box, parts);
  }

  // ---- Points at two numbers ----

  function rangeOf(values) {
    let [min, max] = [Math.min(...values), Math.max(...values)];
    // An axis starts at zero unless the values are close together far from it.
    if (min > 0 && min < max * 0.8) min = 0;
    if (max < 0 && max > min * 0.8) max = 0;
    if (min === max) [min, max] = [min - 1, max + 1];
    return { min, max };
  }

  function pointSvg(chart) {
    const box = frame(chart);
    const points = chart.series.map((item) => item.values
      .map((y, index) => ({ x: item.xs[index], y, size: item.sizes?.[index], index })).filter(({ x, y }) => isNumber(x) && isNumber(y)));
    const across = rangeOf(points.flat().map((point) => point.x));
    const up = rangeOf(points.flat().map((point) => point.y));
    const xOf = (value) => box.plotL + ((value - across.min) / (across.max - across.min)) * (box.plotR - box.plotL);
    const yOf = (value) => box.plotB - ((value - up.min) / (up.max - up.min)) * (box.plotB - box.plotT);
    const largest = Math.max(...points.flat().map((point) => (isNumber(point.size) ? Math.abs(point.size) : 0)));
    const parts = [];
    for (let step = 0; step <= 3; step += 1) {
      const [x, y] = [across.min + (across.max - across.min) * (step / 3), up.min + (up.max - up.min) * (step / 3)];
      parts.push(upLine(box, xOf(x)), label(xOf(x), box.plotB + 12, formatTick(x), { anchor: "middle" }));
      parts.push(acrossLine(box, yOf(y)), label(box.plotL - 4, yOf(y) + 3, formatTick(y), { anchor: "end" }));
    }
    chart.series.forEach((item, order) => {
      const color = colorOf(item, order);
      if (item.line && points[order].length > 1)
        parts.push(`<polyline data-series="${order}" fill="none" stroke="${color}" stroke-width="1.5" points="${points[order].map(({ x, y }) => `${round1(xOf(x))},${round1(yOf(y))}`).join(" ")}"/>`);
      for (const { x, y, size, index } of points[order]) {
        // The area of a bubble shows its size.
        const radius = item.kind === "bubble" && largest ? Math.max(1, 18 * Math.sqrt(Math.abs(size || 0) / largest)) : 3;
        parts.push(`<circle data-series="${order}" data-index="${index}" data-value="${y}" cx="${round1(xOf(x))}" cy="${round1(yOf(y))}" r="${round1(radius)}" fill="${color}"${item.kind === "bubble" ? ' fill-opacity="0.65"' : ""}/>`);
      }
    });
    parts.push(axisTitles(box, false), seriesLegend(chart, box));
    return shell(chart, box, parts);
  }

  // ---- Round charts ----

  function radarSvg(chart) {
    const box = frame(chart);
    const [cx, cy] = [(box.plotL + box.plotR) / 2, (box.plotT + box.plotB) / 2 + 4];
    const radius = (box.plotB - box.plotT) / 2 - 12;
    const count = chart.categories.length;
    const values = chart.series.flatMap((item) => item.values.filter(isNumber));
    const [min, max] = [Math.min(0, ...values), Math.max(0, ...values)];
    const place = (index, share) => {
      const angle = (index / count) * Math.PI * 2 - Math.PI / 2;
      return [cx + radius * share * Math.cos(angle), cy + radius * share * Math.sin(angle)];
    };
    const ring = (share) => chart.categories.map((_, index) => place(index, share).map(round1).join(",")).join(" ");
    const parts = [1 / 3, 2 / 3, 1].map((share) => `<polygon fill="none" stroke="#e4ecee" points="${ring(share)}"/>`);
    chart.categories.forEach((text, index) => {
      const [x, y] = place(index, 1);
      parts.push(`<line x1="${round1(cx)}" y1="${round1(cy)}" x2="${round1(x)}" y2="${round1(y)}" stroke="#e4ecee"/>`);
      if (count > 12) return;
      const [tx, ty] = place(index, 1 + 9 / radius);
      parts.push(label(tx, ty + 3, clipText(text, 12), { anchor: Math.abs(tx - cx) < 4 ? "middle" : tx > cx ? "start" : "end" }));
    });
    chart.series.forEach((item, order) => {
      const color = colorOf(item, order);
      const points = chart.categories.map((_, index) => place(index, ((isNumber(item.values[index]) ? item.values[index] : min) - min) / (max - min || 1)));
      parts.push(`<polygon data-series="${order}" fill="${item.filled ? color : "none"}" fill-opacity="0.45" stroke="${color}" stroke-width="2" points="${points.map((point) => point.map(round1).join(",")).join(" ")}"/>`);
    });
    parts.push(seriesLegend(chart, box));
    return shell(chart, box, parts);
  }

  function pieSvg(chart) {
    const box = frame(chart);
    const [item] = chart.series;
    const slices = item.values.map((value, index) => ({ index, value })).filter(({ value }) => isNumber(value) && value > 0);
    const total = slices.reduce((sum, { value }) => sum + value, 0);
    if (!total) return "";
    const [cx, cy] = [(box.plotL + box.plotR) / 2, (box.plotT + box.plotB) / 2];
    const radius = Math.max(8, Math.min(box.plotR - box.plotL, box.plotB - box.plotT) / 2 - 4);
    const parts = [];
    let angle = -Math.PI / 2;
    for (const { index, value } of slices) {
      const marks = `data-index="${index}" data-value="${value}"`;
      if (slices.length === 1) {
        parts.push(`<circle ${marks} cx="${round1(cx)}" cy="${round1(cy)}" r="${round1(radius)}" fill="${pointColor(item, index)}"/>`);
        break;
      }
      const end = angle + (value / total) * Math.PI * 2;
      const [from, to] = [angle, end].map((turn) => `${round1(cx + radius * Math.cos(turn))} ${round1(cy + radius * Math.sin(turn))}`);
      parts.push(`<path ${marks} d="M ${round1(cx)} ${round1(cy)} L ${from} A ${round1(radius)} ${round1(radius)} 0 ${end - angle > Math.PI ? 1 : 0} 1 ${to} Z" fill="${pointColor(item, index)}"/>`);
      angle = end;
    }
    if (chart.hole > 0) parts.push(`<circle data-hole="" cx="${round1(cx)}" cy="${round1(cy)}" r="${round1(radius * Math.min(0.9, chart.hole))}" fill="#fff"/>`);
    parts.push(legend(slices.map(({ index }) => ({ color: pointColor(item, index), text: chart.categories[index] || String(index + 1) })), box));
    return shell(chart, box, parts);
  }

  function svg(chart) {
    if (!chart?.series?.length) return "";
    if (chart.kind === "pie") return pieSvg(chart);
    if (chart.kind === "radar") return radarSvg(chart);
    return ["scatter", "bubble"].includes(chart.kind) ? pointSvg(chart) : axisSvg(chart);
  }

  /**
   * The small chart inside a cell. `kind` is line, column, or stacked, where stacked only tells
   * gains from losses. `marks` holds the colors of the points that stand out: first, last, high,
   * low, and negative. `dates` has a day for every value, which then stands at its place in time.
   * The drawing stretches to the size of the cell.
   */
  function sparkline({ kind, color, marks = {}, markers, axis, low, high, width = 0.75, empty = "gap", backwards, dates }, values) {
    let points = values.slice(0, MAX_POINTS).map((value) => (Number.isFinite(value) ? value : null));
    let days = null;
    if (dates?.some(Number.isFinite)) {
      const dated = points.map((value, index) => [dates[index], value]).filter(([day]) => Number.isFinite(day)).sort((a, b) => a[0] - b[0]);
      points = dated.map(([, value]) => value);
      days = dated.map(([day]) => day);
    }
    if (!points.some((value) => value != null)) return "";
    if (empty === "zero") points = points.map((value) => value ?? 0);
    if (backwards) points.reverse();
    // Where each point is, from 0 to 1, and how wide a column may be.
    const span = days ? days.at(-1) - days[0] : 0;
    const gap = span ? Math.max(span / MAX_POINTS, days.reduce((least, day, index) => (index && day > days[index - 1] ? Math.min(least, day - days[index - 1]) : least), span)) : 0;
    const shares = span ? days.map((day) => (backwards ? days.at(-1) - day : day - days[0]) / span) : null;
    if (backwards) shares?.reverse();
    const numbers = points.filter((value) => value != null);
    const [w, h] = [100, 30];
    const ink = (value, usual) => (/^#[0-9a-f]{6}$/i.test(value || "") ? value : usual);
    const main = ink(color, "#376092");
    const round = (value) => Math.round(value * 100) / 100;
    const [least, most] = [Math.min(...numbers), Math.max(...numbers)];
    const [first, last] = [points.findIndex((value) => value != null), points.findLastIndex((value) => value != null)];
    // The later ones win where a point is more than one of them.
    const inkAt = (value, index, usual) => {
      const found = [[value < 0, marks.negative], [index === (backwards ? last : first), marks.first], [index === (backwards ? first : last), marks.last], [value === least, marks.low], [value === most, marks.high]]
        .filter(([is, own]) => is && own).at(-1);
      return found ? ink(found[1], main) : usual;
    };
    let body = "";
    const line = (at) => `<path d="M0 ${round(at)}H${w}" stroke="${ink(axis, "#808080")}" stroke-width="0.75"/>`;
    if (kind === "line") {
      const [min, max] = [low ?? least, high ?? most];
      const x = (index) => round(points.length > 1 ? 2 + (shares ? shares[index] : index / (points.length - 1)) * (w - 4) : w / 2);
      const y = (value) => round(max <= min ? h / 2 : h - 3 - ((Math.max(min, Math.min(max, value)) - min) / (max - min)) * (h - 6));
      if (axis && min < 0 && max > 0) body += line(y(0));
      let open = false;
      const path = points.map((value, index) => {
        if (value == null) {
          if (empty !== "span") open = false;
          return "";
        }
        const step = `${open ? "L" : "M"}${x(index)} ${y(value)}`;
        open = true;
        return step;
      }).join("");
      body += `<path d="${path}" fill="none" stroke="${main}" stroke-width="${round(Math.max(1, Math.min(6, (width * 4) / 3)))}" stroke-linejoin="round"/>`;
      // A line of no length with round ends stays a dot when the drawing is stretched.
      const dots = new Map();
      points.forEach((value, index) => {
        const own = value == null ? "" : inkAt(value, index, markers ? ink(markers, main) : numbers.length === 1 ? main : "");
        if (own) dots.set(own, `${dots.get(own) || ""}M${x(index)} ${y(value)}h0.01`);
      });
      for (const [own, places] of dots) body += `<path d="${places}" stroke="${own}" stroke-width="4" stroke-linecap="round"/>`;
    } else {
      const signs = kind === "stacked";
      const heights = points.map((value) => (value == null ? 0 : signs ? Math.sign(value) : value));
      const [min, max] = signs ? [-1, 1] : [Math.min(0, low ?? least), Math.max(0, high ?? most)];
      const y = (value) => (max === min ? h - 1 : 1 + ((max - Math.max(min, Math.min(max, value))) / (max - min)) * (h - 2));
      const step = shares ? w / (span / gap + 1) : w / points.length;
      const left = (index) => (shares ? shares[index] * (w - step) : index * step);
      heights.forEach((value, index) => {
        if (!value) return;
        const [top, bottom] = [Math.min(y(value), y(0)), Math.max(y(value), y(0))];
        body += `<rect x="${round(left(index) + step * 0.1)}" y="${round(top)}" width="${round(step * 0.8)}" height="${round(Math.max(0.75, bottom - top))}" fill="${inkAt(points[index], index, main)}"/>`;
      });
      if (axis && min < 0 && max > 0) body += line(y(0));
    }
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" preserveAspectRatio="none" aria-hidden="true">${body}</svg>`;
  }

  return { model, svg, sparkline, MAX_POINTS };
});
