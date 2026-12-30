// What the shapes of Office drawings have beyond a color: patterns, hatches, and pictures as fills,
// shadows, glows, soft edges, reflections, bevels, and shapes with depth that are seen from the side.
// shape-view.js draws the shapes and asks here for the parts. All lengths are pixels.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.ShapeEffects = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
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

  // ---- Shapes seen from the side ----

  const DEPTH_STEPS = 60;
  const FLAT = [1, 0, 0, 1, 0, 0];

  /**
   * How the front of a shape lies on the screen, as an SVG matrix, and the way that leads to its back.
   * `view` has the turns `lat`, `lon`, and `rev` in degrees, or `slide`, the way on the screen that one step back takes.
   * `turn` is how far the shape was turned before that, in degrees.
   */
  function tiltOf({ view }, w, h) {
    if (!view) return { matrix: null, back: [0, 0] };
    // Where the file turns the shape before it is seen from the side, the page still turns all of it afterwards.
    const first = (number(view.turn, -3600, 3600) * Math.PI) / 180;
    const undo = ([x, y]) => [x * Math.cos(first) + y * Math.sin(first), y * Math.cos(first) - x * Math.sin(first)];
    if (view.slide) return { matrix: null, back: undo(view.slide) };
    const [lat, lon, rev] = ["lat", "lon", "rev"].map((name) => (number(view[name], -3600, 3600) * Math.PI) / 180);
    const turn = ([x, y]) => [x * Math.cos(rev) + y * Math.sin(rev), y * Math.cos(rev) - x * Math.sin(rev)];
    const lean = ([x, y]) => undo(turn([x * Math.cos(lon), x * Math.sin(lon) * Math.sin(lat) + y * Math.cos(lat)]));
    const across = lean([Math.cos(first), Math.sin(first)]);
    const down = lean([-Math.sin(first), Math.cos(first)]);
    const front = undo(turn([-Math.sin(lon), Math.cos(lon) * Math.sin(lat)]));
    const matrix = [...across, ...down, w / 2 - (across[0] * w + down[0] * h) / 2, h / 2 - (across[1] * w + down[1] * h) / 2];
    const same = matrix.every((value, index) => Math.abs(value - FLAT[index]) < 0.001);
    return { matrix: same ? null : matrix.map((value) => Math.round(value * 10000) / 10000), back: front.map((value) => -value) };
  }

  // ---- Effects ----

  /** Paints what there is in one color. */
  const paint = (ink, opacity, from) => {
    const parts = [1, 3, 5].map((at) => round(parseInt(color(ink).slice(at, at + 2), 16) / 255));
    return `<feColorMatrix${from ? ` in="${from}"` : ""} type="matrix" values="${parts.map((part) => `0 0 0 0 ${part}`).join(" ")} 0 0 0 ${round(number(opacity, 0, 1, 1))} 0"/>`;
  };
  const blurred = (radius) => (radius > 0.2 ? `<feGaussianBlur stdDeviation="${round(radius / 2)}"/>` : "");

  /** What lies inside the edge on one side: the shadow of all that is around the shape. */
  const inside = (ink, opacity, dx, dy, blur, result) =>
    `<feComponentTransfer in="SourceAlpha"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer><feOffset dx="${round(dx)}" dy="${round(dy)}"/>${blurred(blur)}` +
    `${paint(ink, opacity)}<feComposite in2="SourceAlpha" operator="in" result="${result}"/>`;

  const has = ({ shadow, glow, soft, inner, bevel, reflection, view, depth }) => Boolean(shadow || glow || soft || inner || bevel || reflection || view || depth);

  /**
   * Puts the effects around a drawn shape. `body` is the markup of the shape in its own place,
   * and `ink` the color of its sides. Returns { defs, body }.
   */
  function apply(shape, id, w, h, body, ink) {
    if (!has(shape)) return { defs: "", body };
    const limit = Math.max(w, h, 50) * 2;
    const [shadow, glow, inner, bevel, reflection] = [shape.shadow, shape.glow, shape.inner, shape.bevel, shape.reflection];
    const blur = number(shadow?.blur, 0, 200);
    const [dx, dy] = [number(shadow?.dx, -limit, limit), number(shadow?.dy, -limit, limit)];
    const soft = Math.min(number(shape.soft, 0, 200), Math.min(w, h) / 2);
    const defs = [];
    const room = blur * 2 + number(glow?.radius, 0, 200) * 2 + 20;
    const filter = (name, steps, more = room) => {
      defs.push(`<filter id="${id}-${name}" filterUnits="userSpaceOnUse" x="${round(-more)}" y="${round(-more)}" width="${round(w + 2 * more)}" height="${round(h + 2 * more)}" color-interpolation-filters="sRGB">${steps}</filter>`);
      return `filter="url(#${id}-${name})"`;
    };
    // The steps on the shape itself, one after the other.
    const steps = [];
    const layers = [];
    if (bevel) {
      const [wide, high] = [number(bevel.w, 0, Math.min(w, h) / 2), number(bevel.h, 0, 100, 6)];
      const strength = Math.min(1, 0.35 + high / 40);
      steps.push(inside("#ffffff", 0.75 * strength, wide * 0.35, wide * 0.6, wide * 0.7, "light"), inside("#000000", 0.55 * strength, -wide * 0.35, -wide * 0.6, wide * 0.7, "dark"));
      layers.push("light", "dark");
    }
    if (inner) {
      steps.push(inside(inner.color, inner.opacity, number(inner.dx, -limit, limit), number(inner.dy, -limit, limit), number(inner.blur, 0, 200), "inner"));
      layers.push("inner");
    }
    if (layers.length) steps.push(`<feMerge result="done"><feMergeNode in="SourceGraphic"/>${layers.map((name) => `<feMergeNode in="${name}"/>`).join("")}</feMerge>`);
    if (soft > 0.5) steps.push(`<feMorphology in="SourceAlpha" operator="erode" radius="${round(soft * 0.6)}"/><feGaussianBlur stdDeviation="${round(soft * 0.35)}" result="edge"/><feComposite in="${layers.length ? "done" : "SourceGraphic"}" in2="edge" operator="in"/>`);
    const look = steps.length ? ` ${filter("look", steps.join(""))}` : "";
    const { matrix, back } = tiltOf(shape, w, h);
    const depth = number(shape.depth, 0, 400);
    const use = `<use href="#${id}-body"/>`;
    const parts = [];
    // The sides are many copies of the shape, the one at the back first.
    const [backX, backY] = [back[0] * depth, back[1] * depth];
    const count = Math.min(DEPTH_STEPS, Math.ceil(Math.hypot(backX, backY)));
    const place = (x, y) => ` transform="${x || y ? `translate(${round(x)} ${round(y)})` : ""}${matrix ? `matrix(${matrix.join(" ")})` : ""}"`;
    const drawn = `<g id="${id}-body"${look}>${body}</g>`;
    if (shadow) {
      const [across, down, lean] = [number(shadow.sx, -5, 5, 1), number(shadow.sy, -5, 5, 1), Math.tan((number(shadow.kx, -80, 80) * Math.PI) / 180)];
      const corner = shadow.corner || "b";
      const [atX, atY] = [/l$/.test(corner) ? 0 : /r$/.test(corner) ? w : w / 2, /^t/.test(corner) ? 0 : /^b/.test(corner) ? h : h / 2];
      const moved = across !== 1 || down !== 1 || lean ? `translate(${round(atX + dx)} ${round(atY + dy)}) matrix(${round(across)} 0 ${round(lean)} ${round(down)} 0 0) translate(${round(-atX)} ${round(-atY)})` : `translate(${round(dx)} ${round(dy)})`;
      parts.push(`<g transform="${moved}"><g ${filter("shadow", blurred(blur) + paint(shadow.color, shadow.opacity, blur > 0.2 ? "" : "SourceGraphic"))}>${count > 1 ? `<g${place(backX, backY)}>${use}</g>` : ""}<g${place(0, 0)}>${use}</g></g></g>`);
    }
    if (reflection) {
      const fade = [[0, reflection.start], [number(reflection.reach, 0.01, 1, 1), reflection.end], [1, 0]]
        .map(([at, opacity]) => `<stop offset="${round(at)}" stop-color="#ffffff" stop-opacity="${round(number(opacity, 0, 1))}"/>`).join("");
      defs.push(`<linearGradient id="${id}-fade" gradientUnits="userSpaceOnUse" x1="0" y1="${round(h)}" x2="0" y2="0">${fade}</linearGradient>` +
        `<mask id="${id}-mask" maskUnits="userSpaceOnUse" x="-20" y="-20" width="${round(w + 40)}" height="${round(h + 40)}"><rect x="-20" y="-20" width="${round(w + 40)}" height="${round(h + 40)}" fill="url(#${id}-fade)"/></mask>`);
      parts.push(`<g transform="translate(0 ${round(2 * h + number(reflection.gap, 0, limit))}) scale(1 -1)"><g mask="url(#${id}-mask)"${reflection.blur > 0.5 ? ` ${filter("mirror", blurred(number(reflection.blur, 0, 50)))}` : ""}>${use}</g></g>`);
    }
    if (glow) {
      const radius = number(glow.radius, 0, 200);
      parts.push(`<g ${filter("glow", `<feMorphology in="SourceAlpha" operator="dilate" radius="${round(radius * 0.5)}"/><feGaussianBlur stdDeviation="${round(radius * 0.35)}"/>${paint(glow.color, glow.opacity)}`)}><g${place(0, 0)}>${use}</g></g>`);
    }
    if (count > 1) {
      const copies = Array.from({ length: count }, (_, index) => `<g${place(backX * (1 - index / count), backY * (1 - index / count))}>${use}</g>`).join("");
      parts.push(`<g ${filter("sides", paint(shape.sides || ink, 1, "SourceGraphic"), Math.hypot(backX, backY) + limit)}>${copies}</g>`);
    }
    parts.push(`<g${place(0, 0)}>${use}</g>`);
    defs.push(drawn);
    return { defs: defs.join(""), body: parts.join("") };
  }

  /** A shadow and a glow as a CSS filter, for words and pictures. */
  function css({ shadow, glow }) {
    const mix = (ink, opacity) => `${color(ink)}${Math.round(number(opacity, 0, 1, 1) * 255).toString(16).padStart(2, "0")}`;
    return [
      glow ? `drop-shadow(0 0 ${round(number(glow.radius, 0, 100) / 2)}px ${mix(glow.color, glow.opacity)})` : "",
      shadow ? `drop-shadow(${round(number(shadow.dx, -300, 300))}px ${round(number(shadow.dy, -300, 300))}px ${round(number(shadow.blur, 0, 100) / 2)}px ${mix(shadow.color, shadow.opacity)})` : "",
    ].filter(Boolean).join(" ");
  }

  return { fillOf, apply, tiltOf, css, DOTS };
});
