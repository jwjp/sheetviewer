// Draws the common shapes of Office drawings as SVG. A shape has a kind, which is its name in
// XLSX files, a fill and a line color or "", the width of the line in pixels, whether it is dashed, and flips.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.ShapeView = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  // Corners as parts of the width and height.
  const CORNERS = {
    triangle: [[0.5, 0], [1, 1], [0, 1]], rtTriangle: [[0, 0], [1, 1], [0, 1]], diamond: [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]],
    pentagon: [[0.5, 0], [1, 0.38], [0.81, 1], [0.19, 1], [0, 0.38]],
    star5: [[0.5, 0], [0.62, 0.38], [1, 0.38], [0.69, 0.62], [0.81, 1], [0.5, 0.76], [0.19, 1], [0.31, 0.62], [0, 0.38], [0.38, 0.38]],
  };
  const SAME = {
    flowChartProcess: "rect", flowChartDecision: "diamond", flowChartTerminator: "roundRect", flowChartAlternateProcess: "roundRect",
    flowChartInputOutput: "parallelogram", flowChartPreparation: "hexagon", flowChartConnector: "ellipse", flowChartMerge: "flowChartMerge",
    wedgeRectCallout: "rect", wedgeRoundRectCallout: "roundRect", wedgeEllipseCallout: "ellipse", textBox: "rect",
    round1Rect: "roundRect", round2SameRect: "roundRect", line: "line", straightConnector1: "line", bentConnector2: "corner", bentConnector3: "bend",
    curvedConnector3: "curve",
  };
  // How far the slope or the point of a shape goes in, as a part of its shorter side.
  const SLOPED = new Set(["parallelogram", "trapezoid", "hexagon", "octagon", "plus", "homePlate", "chevron", "rightArrow", "leftArrow", "upArrow", "downArrow", "leftRightArrow"]);
  const OPEN = new Set(["line", "corner", "bend", "curve"]);

  /** The numbers that XLS files and old ODS files have for the same shapes. */
  const NUMBERS = {
    1: "rect", 2: "roundRect", 3: "ellipse", 4: "diamond", 5: "triangle", 6: "rtTriangle", 7: "parallelogram", 8: "trapezoid", 9: "hexagon",
    10: "octagon", 11: "plus", 12: "star5", 13: "rightArrow", 15: "homePlate", 20: "line", 32: "line", 33: "bentConnector2", 34: "bentConnector3",
    38: "curvedConnector3", 55: "chevron", 56: "pentagon", 61: "rect", 62: "roundRect", 63: "ellipse", 66: "leftArrow", 67: "downArrow",
    68: "upArrow", 69: "leftRightArrow", 109: "rect", 110: "diamond", 111: "parallelogram", 116: "roundRect", 117: "hexagon", 120: "ellipse",
    176: "roundRect", 202: "rect",
  };

  /** The name that is drawn for a kind, or "" when the shape is not known. */
  function known(kind) {
    const name = SAME[kind] || kind;
    return name === "rect" || name === "roundRect" || name === "ellipse" || Object.hasOwn(CORNERS, name) || SLOPED.has(name) || OPEN.has(name) ? name : "";
  }

  function sloped(name, w, h) {
    const side = Math.min(w, h) / 4;
    const half = Math.min(w, h) / 2;
    const [mid, down] = [w / 2, h / 2];
    switch (name) {
      case "parallelogram": return [[side, 0], [w, 0], [w - side, h], [0, h]];
      case "trapezoid": return [[side, 0], [w - side, 0], [w, h], [0, h]];
      case "hexagon": return [[side, 0], [w - side, 0], [w, down], [w - side, h], [side, h], [0, down]];
      case "octagon": return [[side, 0], [w - side, 0], [w, side], [w, h - side], [w - side, h], [side, h], [0, h - side], [0, side]];
      case "plus": return [[side, 0], [w - side, 0], [w - side, side], [w, side], [w, h - side], [w - side, h - side], [w - side, h], [side, h], [side, h - side], [0, h - side], [0, side], [side, side]];
      case "homePlate": return [[0, 0], [w - half, 0], [w, down], [w - half, h], [0, h]];
      case "chevron": return [[0, 0], [w - half, 0], [w, down], [w - half, h], [0, h], [half, down]];
      case "rightArrow": return [[0, h / 4], [w - half, h / 4], [w - half, 0], [w, down], [w - half, h], [w - half, (h * 3) / 4], [0, (h * 3) / 4]];
      case "leftRightArrow": return [[0, down], [half, 0], [half, h / 4], [w - half, h / 4], [w - half, 0], [w, down], [w - half, h], [w - half, (h * 3) / 4], [half, (h * 3) / 4], [half, h]];
      case "leftArrow": return sloped("rightArrow", w, h).map(([x, y]) => [w - x, y]);
      case "downArrow": return sloped("rightArrow", h, w).map(([x, y]) => [y, x]);
      default: return mid && sloped("downArrow", w, h).map(([x, y]) => [x, h - y]);
    }
  }

  function svg(shape, width, height) {
    const name = known(shape.kind);
    if (!name) return "";
    const thick = shape.line ? Math.max(0.75, Math.min(20, shape.width || 1)) : 0;
    // The line lies on the edge, so half of it needs room inside.
    const [w, h] = [Math.max(0.5, width - thick), Math.max(0.5, height - thick)];
    const round = (value) => Math.round(value * 100) / 100;
    const path = (points, close = "Z") => `<path d="M${points.map((point) => point.map(round).join(" ")).join("L")}${close}"/>`;
    let body;
    if (name === "rect" || name === "roundRect") body = `<rect width="${round(w)}" height="${round(h)}"${name === "rect" ? "" : ` rx="${round(Math.min(w, h) / 6)}"`}/>`;
    else if (name === "ellipse") body = `<ellipse cx="${round(w / 2)}" cy="${round(h / 2)}" rx="${round(w / 2)}" ry="${round(h / 2)}"/>`;
    else if (name === "line") body = path([[0, 0], [w, h]], "");
    else if (name === "corner") body = path([[0, 0], [w, 0], [w, h]], "");
    else if (name === "bend") body = path([[0, 0], [w / 2, 0], [w / 2, h], [w, h]], "");
    else if (name === "curve") body = `<path d="M0 0C${round(w / 2)} 0 ${round(w / 2)} ${round(h)} ${round(w)} ${round(h)}"/>`;
    else body = path(CORNERS[name]?.map(([x, y]) => [x * w, y * h]) || sloped(name, w, h));
    const color = (value) => (/^#[0-9a-f]{6}$/i.test(value || "") ? value : "none");
    const flips = [shape.flipH ? `translate(${round(w)} 0) scale(-1 1)` : "", shape.flipV ? `translate(0 ${round(h)}) scale(1 -1)` : ""].join(" ").trim();
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${round(width)}" height="${round(height)}" aria-hidden="true">` +
      `<g transform="translate(${thick / 2} ${thick / 2})${flips && ` ${flips}`}" fill="${OPEN.has(name) ? "none" : color(shape.fill)}"` +
      `${shape.opacity < 1 ? ` fill-opacity="${round(shape.opacity)}"` : ""} stroke="${color(shape.line)}" stroke-width="${thick}"${shape.dashed ? ` stroke-dasharray="${round(thick * 4)} ${round(thick * 3)}"` : ""}>${body}</g></svg>`;
  }

  return { svg, known, NUMBERS, isOpen: (kind) => OPEN.has(known(kind)) };
});
