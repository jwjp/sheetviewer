// Draws the shapes of Office drawings as SVG. A shape has a kind, which is the name of a preset
// shape in XLSX files, or a path of its own; a fill and a line color or ""; and the width of the
// line in pixels. It may also have a gradient, a dashed line, ends with arrowheads, and flips, and
// the fills and effects of shape-effects.js.
// Loaded as a classic script in the browser and as CommonJS from node:test. The worker loads it
// without shape-presets.js and shape-effects.js, since it only needs NUMBERS.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory((node ? require("./shape-presets.js") : root.ShapePresets) || {}, node ? require("./shape-effects.js") : root.ShapeEffects);
  if (node) module.exports = api;
  else root.ShapeView = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (ShapePresets, ShapeEffects) {
  "use strict";

  const DEGREE = 60000;
  const FULL = 360 * DEGREE;
  const MAX_COMMANDS = 20000;
  // How many straight pieces stand for a curve or a quarter of an ellipse where only points will do.
  const PARTS = 14;

  /** A point of a curve with one or two points that pull on it. */
  function bent(values, at) {
    const points = [];
    for (let index = 0; index < values.length; index += 2) points.push([values[index], values[index + 1]]);
    while (points.length > 1) points.splice(0, points.length, ...points.slice(1).map((point, index) => point.map((value, axis) => points[index][axis] * (1 - at) + value * at)));
    return points[0];
  }

  /** The names of the numbers that XLS files and some ODS files have for the same shapes. */
  const NUMBERS = Object.fromEntries((
    "1 rect 2 roundRect 3 ellipse 4 diamond 5 triangle 6 rtTriangle 7 parallelogram 8 trapezoid 9 hexagon 10 octagon 11 plus 12 star5 " +
    "13 rightArrow 15 homePlate 16 cube 19 arc 20 line 21 plaque 22 can 23 donut 32 straightConnector1 33 bentConnector2 34 bentConnector3 " +
    "35 bentConnector4 36 bentConnector5 37 curvedConnector2 38 curvedConnector3 39 curvedConnector4 40 curvedConnector5 53 ribbon 54 ribbon2 " +
    "55 chevron 56 pentagon 57 noSmoking 58 star8 59 star16 60 star32 61 wedgeRectCallout 62 wedgeRoundRectCallout 63 wedgeEllipseCallout " +
    "64 wave 65 foldedCorner 66 leftArrow 67 downArrow 68 upArrow 69 leftRightArrow 70 upDownArrow 71 irregularSeal1 72 irregularSeal2 " +
    "73 lightningBolt 74 heart 75 rect 76 quadArrow 77 leftArrowCallout 78 rightArrowCallout 79 upArrowCallout 80 downArrowCallout " +
    "81 leftRightArrowCallout 82 upDownArrowCallout 83 quadArrowCallout 84 bevel 85 leftBracket 86 rightBracket 87 leftBrace 88 rightBrace " +
    "89 leftUpArrow 90 bentUpArrow 91 bentArrow 92 star24 93 stripedRightArrow 94 notchedRightArrow 95 blockArc 96 smileyFace 97 verticalScroll " +
    "98 horizontalScroll 99 circularArrow 101 uturnArrow 102 curvedRightArrow 103 curvedLeftArrow 104 curvedUpArrow 105 curvedDownArrow " +
    "106 cloudCallout 107 ellipseRibbon 108 ellipseRibbon2 109 flowChartProcess 110 flowChartDecision 111 flowChartInputOutput " +
    "112 flowChartPredefinedProcess 113 flowChartInternalStorage 114 flowChartDocument 115 flowChartMultidocument 116 flowChartTerminator " +
    "117 flowChartPreparation 118 flowChartManualInput 119 flowChartManualOperation 120 flowChartConnector 121 flowChartPunchedCard " +
    "122 flowChartPunchedTape 123 flowChartSummingJunction 124 flowChartOr 125 flowChartCollate 126 flowChartSort 127 flowChartExtract " +
    "128 flowChartMerge 129 flowChartOfflineStorage 130 flowChartOnlineStorage 131 flowChartMagneticTape 132 flowChartMagneticDisk " +
    "133 flowChartMagneticDrum 134 flowChartDisplay 135 flowChartDelay 176 flowChartAlternateProcess 177 flowChartOffpageConnector " +
    "182 leftRightUpArrow 183 sun 184 moon 185 bracketPair 186 bracePair 187 star4 188 doubleWave 189 actionButtonBlank 190 actionButtonHome " +
    "191 actionButtonHelp 192 actionButtonInformation 193 actionButtonForwardNext 194 actionButtonBackPrevious 195 actionButtonEnd " +
    "196 actionButtonBeginning 197 actionButtonReturn 198 actionButtonDocument 199 actionButtonSound 200 actionButtonMovie 202 rect"
  ).match(/\d+ \w+/g).map((pair) => pair.split(" ")));

  // ---- Forms ----

  const parsed = new Map();

  /** A preset shape as { adjusts, guides, text, paths }, or null. */
  function preset(kind) {
    if (!Object.hasOwn(ShapePresets, kind)) return null;
    if (!parsed.has(kind)) {
      const [adjusts, guides, text, ...paths] = ShapePresets[kind].split("|");
      const lines = (part) => part.split(";").filter(Boolean).map((line) => line.split(" "));
      parsed.set(kind, {
        adjusts: lines(adjusts).map(([name, , value]) => [name, value]), guides: lines(guides), text: text ? text.split(" ") : null,
        paths: paths.map((path) => {
          const [[w, h, fill, stroke], ...commands] = lines(path);
          return { w: Number(w), h: Number(h), fill, stroke: stroke === "1", commands };
        }),
      });
    }
    return parsed.get(kind);
  }

  const known = (kind) => (preset(kind) ? kind : "");

  // Angles of the standard are in parts of a degree.
  const radians = (angle) => (angle / DEGREE / 180) * Math.PI;
  const angleOf = (y, x) => (Math.atan2(y, x) / Math.PI) * 180 * DEGREE;
  const OPERATIONS = {
    val: (x) => x, "*/": (x, y, z) => (z ? (x * y) / z : 0), "+-": (x, y, z) => x + y - z, "+/": (x, y, z) => (z ? (x + y) / z : 0),
    "?:": (x, y, z) => (x > 0 ? y : z), abs: Math.abs, at2: (x, y) => angleOf(y, x), cos: (x, y) => x * Math.cos(radians(y)),
    sin: (x, y) => x * Math.sin(radians(y)), tan: (x, y) => x * Math.tan(radians(y)), max: Math.max, min: Math.min,
    cat2: (x, y, z) => x * Math.cos(Math.atan2(z, y)), sat2: (x, y, z) => x * Math.sin(Math.atan2(z, y)),
    mod: (x, y, z) => Math.hypot(x, y, z), pin: (x, y, z) => (y < x ? x : y > z ? z : y), sqrt: (x) => Math.sqrt(Math.max(0, x)),
  };

  /** Gives the numbers behind the names in a form of this size. */
  function numbersOf(form, adjust, w, h) {
    const [ss, ls] = [Math.min(w, h), Math.max(w, h)];
    const found = new Map(Object.entries({ w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss, ls, cd2: FULL / 2, cd4: FULL / 4, cd8: FULL / 8, "3cd4": FULL * 0.75, "3cd8": FULL * 0.375, "5cd8": FULL * 0.625, "7cd8": FULL * 0.875 }));
    const get = (word) => {
      if (found.has(word)) return found.get(word);
      const number = Number(word);
      if (word !== "" && Number.isFinite(number)) return number;
      const [, side, part] = /^(w|h|ss)d(\d+)$/.exec(word) || [];
      return side ? found.get(side) / Number(part) : 0;
    };
    for (const [name, value] of form.adjusts || []) found.set(name, Number(adjust?.[name] ?? value) || 0);
    for (const [name, operation, ...values] of form.guides || []) {
      const result = OPERATIONS[operation]?.(...values.map(get));
      found.set(name, Number.isFinite(result) ? result : 0);
    }
    return get;
  }

  const round = (value) => Math.round(value * 100) / 100;

  /** A path of a form as the text of an SVG path, stretched to the size of the shape. */
  function pathText(path, get, w, h, trace = () => {}) {
    const [across, down] = [path.w ? w / path.w : 1, path.h ? h / path.h : 1];
    const [left, top] = [path.x || 0, path.y || 0];
    const parts = [];
    let [x, y] = [0, 0];
    let [startX, startY] = [0, 0];
    for (const [letter, ...words] of path.commands.slice(0, MAX_COMMANDS)) {
      const values = words.map((word) => (typeof word === "number" ? word : get(word)));
      if (values.some((value) => !Number.isFinite(value))) return "";
      if (letter === "Z") {
        parts.push("Z");
        [x, y] = [startX, startY];
      } else if (letter === "A") {
        const [rx, ry] = [Math.abs(values[0] * across), Math.abs(values[1] * down)];
        // The angles are those that one sees, and an ellipse needs those of the circle behind it.
        const inner = (angle) => Math.atan2(Math.abs(values[0]) * Math.sin(radians(angle)), Math.abs(values[1]) * Math.cos(radians(angle)));
        const sweep = Math.max(-FULL, Math.min(FULL, values[3]));
        const first = inner(values[2]);
        const [middleX, middleY] = [x - rx * Math.cos(first), y - ry * Math.sin(first)];
        const count = Math.max(1, Math.ceil(Math.abs(sweep) / (FULL / 4)));
        for (let step = 1; step <= count; step += 1) {
          const at = inner(values[2] + (sweep * step) / count);
          [x, y] = [middleX + rx * Math.cos(at), middleY + ry * Math.sin(at)];
          for (let part = 1; part <= PARTS; part += 1) {
            const angle = inner(values[2] + (sweep * (step - 1 + part / PARTS)) / count);
            trace(middleX + rx * Math.cos(angle), middleY + ry * Math.sin(angle));
          }
          parts.push(`A${round(rx)} ${round(ry)} 0 0 ${sweep < 0 ? 0 : 1} ${round(x)} ${round(y)}`);
        }
      } else {
        const points = values.map((value, index) => (index % 2 ? (value - top) * down : (value - left) * across));
        if (letter === "C" || letter === "Q") {
          const all = [x, y, ...points];
          for (let part = 1; part <= PARTS; part += 1) trace(...bent(all, part / PARTS));
        }
        [x, y] = points.slice(-2);
        if (letter === "M") [startX, startY] = [x, y];
        if (letter === "M" || letter === "L") trace(x, y, letter === "M");
        parts.push(letter + points.map(round).join(" "));
      }
    }
    return parts.join("");
  }

  // ---- Paths of ODS and XLS files ----

  const COUNTS = { M: 2, L: 2, C: 6, Q: 4, T: 6, U: 6, A: 8, B: 8, W: 8, V: 8, X: 2, Y: 2, G: 4, R: 6, O: 6 };

  /**
   * Builds the paths of a form from the commands of ODS files, which are those of XLS files as well.
   * R and O are T and U with the turn in place of the last angle. `area` is what the numbers count in. `step` takes a command with its numbers, and `finish` returns { paths } or null.
   */
  function pathMaker(area) {
    const paths = [];
    const fresh = () => ({ ...area, fill: "norm", stroke: true, commands: [] });
    let path = fresh();
    let [x, y] = [0, 0];
    const degrees = (down, across) => angleOf(down, across) / DEGREE;
    const add = (...command) => {
      path.commands.push(command);
      if (command[0] !== "Z" && command[0] !== "A") [x, y] = command.slice(-2);
    };
    // A part of an ellipse around a middle, from one angle on. `joined` draws a line to its start.
    const round = (middleX, middleY, rx, ry, start, sweep, joined) => {
      const place = (angle) => {
        const inner = Math.atan2(rx * Math.sin((angle / 180) * Math.PI), ry * Math.cos((angle / 180) * Math.PI));
        return [middleX + rx * Math.cos(inner), middleY + ry * Math.sin(inner)];
      };
      add(joined ? "L" : "M", ...place(start));
      add("A", rx, ry, start * DEGREE, sweep * DEGREE);
      [x, y] = place(start + sweep);
    };
    function step(letter, values = []) {
      if (letter === "Z") add("Z");
      else if (letter === "N") {
        if (path.commands.length) paths.push(path);
        path = fresh();
      } else if (letter === "F") path.fill = "none";
      else if (letter === "S") path.stroke = false;
      const count = COUNTS[letter];
      if (!count) return;
      for (let at = 0, turn = 0; at + count <= values.length; at += count, turn += 1) {
        const part = values.slice(at, at + count);
        if (letter === "M") add(at ? "L" : "M", ...part);
        else if ("LCQ".includes(letter)) add(letter, ...part);
        else if (letter === "R" || letter === "O") round(...part, letter === "R" && path.commands.length);
        else if (letter === "T" || letter === "U") {
          const [middleX, middleY, rx, ry, from, to] = part;
          const sweep = Math.abs(to - from) >= 360 ? 360 : (((to - from) % 360) + 360) % 360;
          round(middleX, middleY, rx, ry, from, sweep, letter === "T" && path.commands.length);
        } else if ("ABWV".includes(letter)) {
          const [x1, y1, x2, y2, x3, y3, x4, y4] = part;
          const [middleX, middleY] = [(x1 + x2) / 2, (y1 + y2) / 2];
          const [from, to] = [degrees(y3 - middleY, x3 - middleX), degrees(y4 - middleY, x4 - middleX)];
          const forward = (((to - from) % 360) + 360) % 360;
          const sweep = letter === "W" || letter === "V" ? forward || 360 : forward ? forward - 360 : -360;
          round(middleX, middleY, Math.abs(x2 - x1) / 2, Math.abs(y2 - y1) / 2, from, sweep, (letter === "A" || letter === "W") && path.commands.length);
        } else if (letter === "G") {
          const [rx, ry, from, sweep] = part;
          const inner = Math.atan2(rx * Math.sin((from / 180) * Math.PI), ry * Math.cos((from / 180) * Math.PI));
          round(x - rx * Math.cos(inner), y - ry * Math.sin(inner), rx, ry, from, sweep, true);
        } else {
          // A quarter of an ellipse. The ones that follow leave the other way.
          const [toX, toY] = part;
          const flat = (letter === "X") !== Boolean(turn % 2);
          const bend = 0.5523;
          if (flat) add("C", x + (toX - x) * bend, y, toX, toY - (toY - y) * bend, toX, toY);
          else add("C", x, y + (toY - y) * bend, toX - (toX - x) * bend, toY, toX, toY);
        }
      }
    }
    const finish = () => {
      step("N");
      return paths.length ? { paths } : null;
    };
    return { step, finish };
  }

  // ---- Shapes of XLS files ----

  // Where XLS files have the numbers of a shape by other rules: how to turn them into those of the
  // presets, and what they are when the file does not say. They are parts of 21600.
  const beside = (usual, across, turned) => [[usual], ([value], w, h) => ({ adj: ((turned ? 1 - value : value) * (across ? w : h)) / Math.min(w, h) })];
  const arrow = (usual, across, turned) => [usual, ([neck, shaft], w, h) => ({
    adj1: 1 - 2 * shaft, adj2: ((turned ? 1 - neck : neck) * (across ? w : h)) / Math.min(w, h),
  })];
  const pointing = [[1350, 25920], ([x, y]) => ({ adj1: x - 0.5, adj2: y - 0.5 })];
  const OLD = {
    rightArrow: arrow([16200, 5400], true, true), leftArrow: arrow([5400, 5400], true, false), upArrow: arrow([5400, 5400], false, false),
    downArrow: arrow([16200, 5400], false, true), leftRightArrow: arrow([4320, 5400], true, false), upDownArrow: arrow([5400, 4320], false, false),
    parallelogram: beside(5400, true), trapezoid: beside(5400, true), hexagon: beside(5400, true), homePlate: beside(16200, true, true), chevron: beside(16200, true, true),
    can: beside(5400, false), wedgeRectCallout: pointing, wedgeRoundRectCallout: pointing, wedgeEllipseCallout: pointing, cloudCallout: pointing,
    ...Object.fromEntries(["roundRect", "octagon", "plus", "triangle", "plaque", "bevel", "cube", "donut", "noSmoking", "moon", "bracketPair", "bracePair"].map((kind) => [kind, [[], ([adj]) => (adj == null ? {} : { adj })]])),
    ...Object.fromEntries(["bentConnector3", "curvedConnector3"].map((kind) => [kind, [[], ([adj1]) => (adj1 == null ? {} : { adj1 })]])),
  };
  // The up and down arrow has its numbers the other way around.
  OLD.upDownArrow = [[5400, 4320], ([shaft, neck], w, h) => ({ adj1: 1 - 2 * shaft, adj2: (neck * h) / Math.min(w, h) })];

  function adjustsOf({ kind, adjust, old }, w, h) {
    if (!old || !OLD[kind]) return adjust;
    const [usual, turn] = OLD[kind];
    const values = Array.from({ length: Math.max(usual.length, old.length) }, (_, index) => {
      const value = old[index] ?? usual[index];
      return value == null ? null : value / 21600;
    });
    return Object.fromEntries(Object.entries(turn(values, w, h)).map(([name, value]) => [name, value * 100000]));
  }

  // ---- Drawing ----

  const color = (value) => (/^#[0-9a-f]{6}$/i.test(value || "") ? value : "none");
  const SHADES = { darken: ["#000000", 0.4], darkenLess: ["#000000", 0.2], lighten: ["#ffffff", 0.4], lightenLess: ["#ffffff", 0.2] };
  let count = 0;

  /** The end of a line, whose size counts in widths of the line. */
  function endOf({ type, w = 3, len = 3 }, id, line, thick) {
    const forms = {
      triangle: "M0 0L10 5L0 10Z", stealth: "M0 0L10 5L0 10L3.5 5Z", diamond: "M0 5L5 0L10 5L5 10Z", oval: "M0 5A5 5 0 1 1 10 5A5 5 0 1 1 0 5Z", arrow: "M1 1L9 5L1 9",
    };
    if (!forms[type]) return "";
    const unit = Math.max(thick, 2);
    const centered = type === "diamond" || type === "oval";
    const look = type === "arrow" ? `fill="none" stroke="${line}" stroke-width="${round(20 / (w + len))}" stroke-linecap="round" stroke-linejoin="round"` : `fill="${line}"`;
    return `<marker id="${id}" viewBox="0 0 10 10" refX="${centered ? 5 : 9}" refY="5" markerUnits="userSpaceOnUse" markerWidth="${round(len * unit)}" markerHeight="${round(w * unit)}" preserveAspectRatio="none" orient="auto-start-reverse"><path d="${forms[type]}" ${look}/></marker>`;
  }

  function gradientOf({ stops, angle = 0, radial }, id, w, h) {
    const list = stops.map(({ at, color: ink, opacity = 1 }) =>
      `<stop offset="${round(Math.max(0, Math.min(1, at)))}" stop-color="${color(ink)}"${opacity < 1 ? ` stop-opacity="${round(opacity)}"` : ""}/>`).join("");
    if (radial) return `<radialGradient id="${id}" cx="0.5" cy="0.5" r="0.71">${list}</radialGradient>`;
    const [x, y] = [Math.cos((angle / 180) * Math.PI), Math.sin((angle / 180) * Math.PI)];
    const reach = (Math.abs(w * x) + Math.abs(h * y)) / 2;
    return `<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${round(w / 2 - x * reach)}" y1="${round(h / 2 - y * reach)}" x2="${round(w / 2 + x * reach)}" y2="${round(h / 2 + y * reach)}">${list}</linearGradient>`;
  }

  // The line lies on the edge, so half of it needs room inside.
  function sizeOf(shape, width, height) {
    const thick = shape.line ? Math.max(0.75, Math.min(40, shape.width || 1)) : 0;
    return [Math.max(0.01, width - thick), Math.max(0.01, height - thick), thick];
  }

  /** The color of the sides of a shape with depth. */
  /** The outlines of what is filled, as { path, lines }: the text of one path, and a list of points for every line. */
  function edgesOf(form, get, w, h, { flipH, flipV }) {
    const lines = [];
    const texts = [];
    // A form that is not filled anywhere counts with its lines.
    const filled = form.paths.filter((path) => path.fill !== "none");
    for (const path of filled.length ? filled : form.paths) {
      const own = [];
      const text = pathText(path, get, w, h, (x, y, starts) => {
        if (starts || !own.length) own.push([]);
        own.at(-1).push([flipH ? w - x : x, flipV ? h - y : y]);
      });
      // Parts that only darken what is there already have no sides of their own.
      if (!text || texts.includes(text) || (texts.length && SHADES[path.fill])) continue;
      texts.push(text);
      lines.push(...own);
    }
    return { path: lines.map((line) => `M${line.map((point) => point.map(round).join(" ")).join("L")}Z`).join(""), lines };
  }

  /** The lines of a form as the text of SVG paths, one for each line that starts anew. */
  function outlines(shape, w, h) {
    const form = shape.path || preset(shape.kind);
    if (!form) return [];
    const get = numbersOf(form, adjustsOf(shape, w, h), w, h);
    return form.paths.flatMap((path) => pathText(path, get, w, h).match(/M[^M]+/g) || []);
  }

  function svg(shape, width, height) {
    const form = shape.path || preset(shape.kind);
    if (!form) return "";
    const [w, h, thick] = sizeOf(shape, width, height);
    const get = numbersOf(form, adjustsOf(shape, w, h), w, h);
    const id = `shape-${count += 1}`;
    const line = color(shape.line);
    const stops = shape.gradient?.stops?.length > 1 && color(shape.fill) !== "none";
    const special = ShapeEffects.fillOf(shape, `${id}-fill`, w, h);
    const fill = stops || special ? `url(#${id}-fill)` : color(shape.fill);
    const defs = [special || (stops ? gradientOf(shape.gradient, `${id}-fill`, w, h) : "")];
    const ends = ["start", "end"].map((side) => {
      const end = shape[side] && line !== "none" ? endOf(shape[side], `${id}-${side}`, line, thick) : "";
      defs.push(end);
      return end ? ` marker-${side}="url(#${id}-${side})"` : "";
    }).join("");
    const body = form.paths.map((path) => {
      const text = pathText(path, get, w, h);
      if (!text) return "";
      const open = !text.includes("Z");
      const shade = path.fill !== "none" && fill !== "none" && SHADES[path.fill];
      const drawn = `<path d="${text}"${path.fill === "none" ? ' fill="none"' : ""}${path.stroke === false || shade ? ' stroke="none"' : open ? ends : ""}/>`;
      return shade ? `${drawn}<path d="${text}" fill="${shade[0]}" fill-opacity="${shade[1]}"${path.stroke === false ? ' stroke="none"' : ""}/>` : drawn;
    }).join("");
    if (!body) return "";
    // Trapezoids of XLS files have their long side at the top.
    const flipV = Boolean(shape.flipV) !== Boolean(shape.old && shape.kind === "trapezoid");
    const flips = [shape.flipH ? `translate(${round(w)} 0) scale(-1 1)` : "", flipV ? `translate(0 ${round(h)}) scale(1 -1)` : ""].join(" ").trim();
    const inner = `<g${flips && ` transform="${flips}"`} fill="${fill}"` +
      `${shape.opacity < 1 ? ` fill-opacity="${round(shape.opacity)}"` : ""} stroke="${line}" stroke-width="${thick}"${shape.dashed ? ` stroke-dasharray="${round(thick * 4)} ${round(thick * 3)}"` : ""}>${body}</g>`;
    const solid = shape.view || shape.bevel || shape.contour;
    const sides = color(color(shape.fill) === "none" ? line : shape.fill);
    const done = ShapeEffects.apply(shape, id, w, h, inner, sides === "none" ? "#808080" : sides, solid ? edgesOf(form, get, w, h, { flipH: shape.flipH, flipV }) : undefined);
    const drawing = (defined, content, style = "") => `<svg xmlns="http://www.w3.org/2000/svg" width="${round(width)}" height="${round(height)}" aria-hidden="true"${style}>${defined && `<defs>${defined}</defs>`}` +
      `<g transform="translate(${thick / 2} ${thick / 2})">${content}</g></svg>`;
    if (!done.front) return drawing(defs.join("") + done.defs, done.body);
    const { transform } = done.front;
    return drawing(done.defs, done.body) + drawing(defs.join("") + done.front.defs, done.front.body, transform && ` style="transform-origin:0 0;transform:${transform}"`);
  }

  /** The room for text inside a shape, as the distances { left, top, right, bottom } from its edges in pixels. */
  function textRoom(shape, width, height) {
    const form = shape.path || preset(shape.kind);
    if (!form?.text) return { left: 0, top: 0, right: 0, bottom: 0 };
    const [w, h] = sizeOf(shape, width, height);
    const [left, top, right, bottom] = form.text.map(numbersOf(form, adjustsOf(shape, w, h), w, h));
    const room = { left, top, right: w - right, bottom: h - bottom };
    if (shape.flipH) [room.left, room.right] = [room.right, room.left];
    if (shape.flipV) [room.top, room.bottom] = [room.bottom, room.top];
    const fits = Object.values(room).every((value) => value >= 0) && room.left + room.right < w && room.top + room.bottom < h;
    return fits ? room : { left: 0, top: 0, right: 0, bottom: 0 };
  }

  return { svg, textRoom, outlines, known, pathMaker, NUMBERS };
});
