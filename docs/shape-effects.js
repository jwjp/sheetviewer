// What the shapes of Office drawings have beyond a color: patterns, hatches, and pictures as fills,
// shadows, glows, soft edges, and reflections. Depth and rounded edges come from shape-depth.js, and
// shape-view.js draws the shapes and asks here for the parts. All lengths are pixels.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const node = typeof module === "object" && module.exports;
  const api = factory(node ? require("./shape-depth.js") : root.ShapeDepth);
  if (node) module.exports = api;
  else root.ShapeEffects = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (ShapeDepth) {
  "use strict";

  const round = (value) => Math.round(value * 100) / 100;
  const color = (value, usual = "#000000") => (/^#[0-9a-f]{6}$/i.test(value || "") ? value : usual);
  const number = (value, low, high, usual = 0) => (Number.isFinite(value) ? Math.max(low, Math.min(high, value)) : usual);

  // ---- Fills ----

  // The patterns of Windows, eight rows of eight dots each, from the top row down.
  const DOTS = Object.fromEntries((
    "horz ff00000000000000 vert 8080808080808080 dnDiag 8040201008040201 upDiag 0102040810204080 cross ff80808080808080 lgGrid ff80808080808080 " +
    "diagCross 8142241818244281 pct5 8000000008000000 pct10 8000080080000800 pct20 8800220088002200 pct25 8822882288228822 pct30 aa44aa11aa44aa11 " +
    "pct40 aa55aa51aa55aa15 pct50 aa55aa55aa55aa55 pct60 ee55bb55ee55bb55 pct70 77dd77dd77dd77dd pct75 77ffddff77ffddff pct80 effffeffeffffeff " +
    "pct90 fffffff7ffffff7f ltDnDiag 8844221188442211 ltUpDiag 1122448811224488 dkDnDiag cc663399cc663399 dkUpDiag 3366cc993366cc99 " +
    "wdDnDiag c1e070381c0e0783 wdUpDiag 83070e1c3870e0c1 ltVert 8888888888888888 ltHorz ff000000ff000000 narVert 5555555555555555 " +
    "narHorz ff00ff00ff00ff00 dkVert cccccccccccccccc dkHorz ffff0000ffff0000 dashDnDiag 0000884422110000 dashUpDiag 0000112244880000 " +
    "dashHorz f00000000f000000 dashVert 8080808008080808 smConfetti 8008400210012004 lgConfetti b130031bd8c00c8d zigZag 8142241881422418 " +
    "wave 001825c0001825c0 diagBrick 0102040818244281 horzBrick ff808080ff080808 weave 8854224588142251 plaid aa55aa55f0f0f0f0 " +
    "divot 0010081000800180 dotGrid aa00800080008000 dotDmnd 8000220008002200 shingle 038448300c020101 trellis ff66ff99ff66ff99 " +
    "sphere 77898f8f7798f8f8 smGrid ff888888ff888888 smCheck 9966669999666699 lgCheck f0f0f0f00f0f0f0f openDmnd 8244281028448201 solidDmnd 10387cfe7c381000"
  ).match(/\w+ [0-9a-f]{16}/g).map((pair) => pair.split(" ")));

  const patternOf = (id, x, y, w, h, body, turned = "") =>
    `<pattern id="${id}" patternUnits="userSpaceOnUse" x="${round(x)}" y="${round(y)}" width="${round(w)}" height="${round(h)}"${turned}>${body}</pattern>`;

  /** Eight by eight dots in two colors. `kind` names a pattern, and `dots` has the rows of another one. */
  function dotted({ kind, dots, front, back }, id) {
    const rows = String(dots || (Object.hasOwn(DOTS, kind) ? DOTS[kind] : DOTS.pct50)).match(/[0-9a-f]{2}/gi) || [];
    let marks = "";
    rows.slice(0, 8).forEach((row, y) => {
      const bits = parseInt(row, 16);
      for (let x = 0; x < 8; x += 1) {
        const first = x;
        while (x < 8 && bits & (128 >> x)) x += 1;
        if (x > first) marks += `M${first} ${y}h${x - first}v1h${first - x}z`;
      }
    });
    return patternOf(id, 0, 0, 8, 8, `${back ? `<rect width="8" height="8" fill="${color(back, "#ffffff")}"/>` : ""}<path d="${marks}" fill="${color(front)}" shape-rendering="crispEdges"/>`);
  }

  /** Thin lines over a color, or over nothing. `turns` are the angles of the lines, counted against the clock from level ones. */
  function hatched({ turns, gap, ink, back }, id, w, h) {
    const step = number(gap, 2, 500, 4);
    const lines = turns.slice(0, 3).map((angle, index) => patternOf(`${id}-${index}`, 0, 0, step, step,
      `<path d="M0 ${round(step / 2)}H${round(step)}" stroke="${color(ink)}" stroke-width="1"/>`, ` patternTransform="rotate(${round(-number(angle, -3600, 3600))})"`));
    const areas = lines.map((_, index) => `<rect width="${round(w)}" height="${round(h)}" fill="url(#${id}-${index})" stroke="none"/>`).join("");
    return `${lines.join("")}${patternOf(id, 0, 0, w, h, `${back ? `<rect width="${round(w)}" height="${round(h)}" fill="${color(back, "#ffffff")}" stroke="none"/>` : ""}${areas}`)}`;
  }

  const attribute = (text) => String(text).replace(/[<>&"]/g, (sign) => `&#${sign.charCodeAt(0)};`);

  /** A picture that fills the shape, or repeats when it has a `tile` with the size of one copy. */
  function pictured({ url, tile, edges, corner = "tl", x = 0, y = 0, opacity = 1 }, id, w, h) {
    const image = (wide, high, left = 0, top = 0) => `<image href="${attribute(url)}" x="${round(left)}" y="${round(top)}" width="${round(wide)}" height="${round(high)}" preserveAspectRatio="none"${opacity < 1 ? ` opacity="${round(opacity)}"` : ""}/>`;
    if (tile?.w >= 1 && tile.h >= 1) {
      const start = (room, size, near, far) => (far.test(corner) ? room - size : near.test(corner) ? 0 : (room - size) / 2);
      return patternOf(id, start(w, tile.w, /l$/, /r$/) + x, start(h, tile.h, /^t/, /^b/) + y, tile.w, tile.h, image(tile.w, tile.h));
    }
    const [left, top, right, bottom] = edges || [0, 0, 0, 0];
    return patternOf(id, 0, 0, w, h, image(Math.max(1, w * (1 - left - right)), Math.max(1, h * (1 - top - bottom)), w * left, h * top));
  }

  /** The definition of a fill that is more than a color or a gradient, or "". */
  function fillOf(shape, id, w, h) {
    if (shape.pattern) return dotted(shape.pattern, id);
    if (shape.hatch) return hatched(shape.hatch, id, w, h);
    return /^(?:blob:|data:image\/)/.test(shape.picture?.url || "") ? pictured(shape.picture, id, w, h) : "";
  }

  // ---- Effects ----

  /** Paints what there is in one color. */
  const paint = (ink, opacity, from) => {
    const parts = [1, 3, 5].map((at) => round(parseInt(color(ink).slice(at, at + 2), 16) / 255));
    return `<feColorMatrix${from ? ` in="${from}"` : ""} type="matrix" values="${parts.map((part) => `0 0 0 0 ${part}`).join(" ")} 0 0 0 ${round(number(opacity, 0, 1, 1))} 0"/>`;
  };
  const blurred = (radius) => (radius > 0.2 ? `<feGaussianBlur stdDeviation="${round(radius / 2)}"/>` : "");

  /** The shadow that lies inside the edge. */
  const inside = (ink, opacity, dx, dy, blur, result) =>
    `<feComponentTransfer in="SourceAlpha"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer><feOffset dx="${round(dx)}" dy="${round(dy)}"/>${blurred(blur)}` +
    `${paint(ink, opacity)}<feComposite in2="SourceAlpha" operator="in" result="${result}"/>`;

  const has = ({ shadow, glow, soft, inner, bevel, reflection, view, contour }) => Boolean(shadow || glow || soft || inner || bevel || reflection || view || contour);

  /**
   * Puts the effects around a drawn shape. `body` is the markup of the shape in its own place, and `ink` the color of
   * its sides. `form` has its outlines as { path, lines }: the text of a path, and lists of points.
   * Returns { defs, body, front }. A shape that is seen from the side has its front apart, to be moved by CSS.
   */
  function apply(shape, id, w, h, body, ink, form = { path: "", lines: [] }) {
    if (!has(shape)) return { defs: "", body };
    const limit = Math.max(w, h, 50) * 2;
    const { shadow, glow, inner, reflection, contour } = shape;
    const blur = number(shadow?.blur, 0, 200);
    const [dx, dy] = [number(shadow?.dx, -limit, limit), number(shadow?.dy, -limit, limit)];
    const soft = Math.min(number(shape.soft, 0, 200), Math.min(w, h) / 2);
    const defs = [];
    const room = blur * 2 + number(glow?.radius, 0, 200) * 2 + 20 + (shape.view ? Math.max(w, h) + number(shape.depth, 0, 400) : 0);
    const filter = (name, steps, more = room) => {
      const text = `<filter id="${id}-${name}" filterUnits="userSpaceOnUse" x="${round(-more)}" y="${round(-more)}" width="${round(w + 2 * more)}" height="${round(h + 2 * more)}" color-interpolation-filters="sRGB">${steps}</filter>`;
      return [text, `filter="url(#${id}-${name})"`];
    };
    const filtered = (...values) => {
      const [text, use] = filter(...values);
      defs.push(text);
      return use;
    };
    // The steps on the shape itself, one after the other.
    const steps = [];
    if (inner) {
      steps.push(inside(inner.color, inner.opacity, number(inner.dx, -limit, limit), number(inner.dy, -limit, limit), number(inner.blur, 0, 200), "inner"),
        '<feMerge result="done"><feMergeNode in="SourceGraphic"/><feMergeNode in="inner"/></feMerge>');
    }
    if (soft > 0.5) steps.push(`<feMorphology in="SourceAlpha" operator="erode" radius="${round(soft * 0.6)}"/><feGaussianBlur stdDeviation="${round(soft * 0.35)}" result="edge"/><feComposite in="${inner ? "done" : "SourceGraphic"}" in2="edge" operator="in"/>`);
    steps.push(ShapeDepth.frontLight(shape, w, h));
    const edge = shape.bevel ? ShapeDepth.edgeOf(shape, form.path, id, w, h) : { defs: "", body: "" };
    const [lookFilter, look] = steps.join("") ? filter("look", steps.join(""), 20) : ["", ""];
    const rim = contour && form.path ? `<path d="${form.path}" fill="none" stroke="${color(contour.color)}" stroke-width="${round(number(contour.width, 0, 50) * 2)}" stroke-linejoin="round"/>` : "";
    const drawn = `${rim}<g${look && ` ${look}`}>${body}${edge.body}</g>`;
    const parts = [];
    const solid = shape.view ? ShapeDepth.solidOf(shape, form.lines, w, h, color(shape.sides || ink)) : null;
    // What casts the shadow and has the glow.
    const use = solid ? `<path d="${solid.outline.front}${solid.outline.rear}"/><path d="${solid.outline.walls}"/>` : `<use href="#${id}-body"/>`;
    if (shadow) {
      const [across, down, lean] = [number(shadow.sx, -5, 5, 1), number(shadow.sy, -5, 5, 1), Math.tan((number(shadow.kx, -80, 80) * Math.PI) / 180)];
      const corner = shadow.corner || "b";
      const [atX, atY] = [/l$/.test(corner) ? 0 : /r$/.test(corner) ? w : w / 2, /^t/.test(corner) ? 0 : /^b/.test(corner) ? h : h / 2];
      const moved = across !== 1 || down !== 1 || lean ? `translate(${round(atX + dx)} ${round(atY + dy)}) matrix(${round(across)} 0 ${round(lean)} ${round(down)} 0 0) translate(${round(-atX)} ${round(-atY)})` : `translate(${round(dx)} ${round(dy)})`;
      parts.push(`<g transform="${moved}"><g ${filtered("shadow", blurred(blur) + paint(shadow.color, shadow.opacity, blur > 0.2 ? "" : "SourceGraphic"))}>${use}</g></g>`);
    }
    if (reflection && !solid) {
      const fade = [[0, reflection.start], [number(reflection.reach, 0.01, 1, 1), reflection.end], [1, 0]]
        .map(([at, opacity]) => `<stop offset="${round(at)}" stop-color="#ffffff" stop-opacity="${round(number(opacity, 0, 1))}"/>`).join("");
      defs.push(`<linearGradient id="${id}-fade" gradientUnits="userSpaceOnUse" x1="0" y1="${round(h)}" x2="0" y2="0">${fade}</linearGradient>` +
        `<mask id="${id}-mask" maskUnits="userSpaceOnUse" x="-20" y="-20" width="${round(w + 40)}" height="${round(h + 40)}"><rect x="-20" y="-20" width="${round(w + 40)}" height="${round(h + 40)}" fill="url(#${id}-fade)"/></mask>`);
      parts.push(`<g transform="translate(0 ${round(2 * h + number(reflection.gap, 0, limit))}) scale(1 -1)"><g mask="url(#${id}-mask)"${reflection.blur > 0.5 ? ` ${filtered("mirror", blurred(number(reflection.blur, 0, 50)))}` : ""}>${use}</g></g>`);
    }
    if (glow) {
      const radius = number(glow.radius, 0, 200);
      parts.push(`<g ${filtered("glow", `<feMorphology in="SourceAlpha" operator="dilate" radius="${round(radius * 0.5)}"/><feGaussianBlur stdDeviation="${round(radius * 0.35)}"/>${paint(glow.color, glow.opacity)}`)}>${use}</g>`);
    }
    if (!solid) {
      defs.push(lookFilter, edge.defs, `<g id="${id}-body">${drawn}</g>`);
      return { defs: defs.join(""), body: `${parts.join("")}${use}` };
    }
    // A back that hides the front leaves nothing else to see.
    parts.push(solid.hides ? `<g${shape.opacity < 1 ? ` opacity="${round(shape.opacity)}"` : ""}>${solid.sides}</g>` : solid.sides);
    return {
      defs: defs.join(""), body: parts.join(""),
      front: solid.hides ? null : { defs: `${lookFilter}${edge.defs}`, body: drawn, transform: ShapeDepth.transformOf(shape, w, h) },
    };
  }

  /** A shadow and a glow as a CSS filter, for words and pictures. */
  function css({ shadow, glow }) {
    const mix = (ink, opacity) => `${color(ink)}${Math.round(number(opacity, 0, 1, 1) * 255).toString(16).padStart(2, "0")}`;
    return [
      glow ? `drop-shadow(0 0 ${round(number(glow.radius, 0, 100) / 2)}px ${mix(glow.color, glow.opacity)})` : "",
      shadow ? `drop-shadow(${round(number(shadow.dx, -300, 300))}px ${round(number(shadow.dy, -300, 300))}px ${round(number(shadow.blur, 0, 100) / 2)}px ${mix(shadow.color, shadow.opacity)})` : "",
    ].filter(Boolean).join(" ");
  }

  return { fillOf, apply, css, DOTS };
});
