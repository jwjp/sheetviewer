// Shapes with depth: where their front lies when it is seen from the side, their sides, the light
// on them, and rounded edges. shape-effects.js puts the parts together. All lengths are pixels.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.ShapeDepth = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const round = (value) => Math.round(value * 100) / 100;
  const number = (value, low, high, usual = 0) => (Number.isFinite(value) ? Math.max(low, Math.min(high, value)) : usual);
  const radians = (angle) => (number(angle, -3600, 3600) * Math.PI) / 180;
  const dot = (a, b) => a[0] * b[0] + a[1] * b[1] + a[2] * b[2];
  const unit = (a) => {
    const length = Math.hypot(...a) || 1;
    return a.map((value) => value / length);
  };

  // ---- Where the shape lies ----

  const DEPTH = 400;

  /**
   * The axes of a shape in the room, x to the right, y down, and z towards the eye: `across` and `down` lie in its
   * front, and `back` leads one step behind it. `view` has the turns `lat`, `lon`, and `rev` in degrees, or `slide`,
   * the way on the screen that one step back takes. `view.turn` is how far the shape was turned before that, which the
   * page still does to all of it afterwards. `eye` is how far away the eye is, or 0 when far things are not smaller.
   */
  function frameOf({ view, depth }, w, h) {
    const far = number(depth, 0, DEPTH);
    if (!view) return { across: [1, 0, 0], down: [0, 1, 0], back: [0, 0, -1], eye: 0, far, slides: false };
    const first = radians(view.turn);
    const undo = ([x, y, z]) => [x * Math.cos(first) + y * Math.sin(first), y * Math.cos(first) - x * Math.sin(first), z];
    if (view.slide) return { across: [1, 0, 0], down: [0, 1, 0], back: undo([...view.slide.map((value) => number(value, -5, 5)), -1]), eye: 0, far, slides: true };
    const [lat, lon, rev] = [radians(view.lat), radians(view.lon), radians(view.rev)];
    const turned = ([x, y, z]) => undo([x * Math.cos(rev) + y * Math.sin(rev), y * Math.cos(rev) - x * Math.sin(rev), z]);
    const [right, below] = [[Math.cos(lon), Math.sin(lon) * Math.sin(lat), Math.sin(lon) * Math.cos(lat)], [0, Math.cos(lat), -Math.sin(lat)]];
    const mix = (x, y) => turned(right.map((value, index) => value * x + below[index] * y));
    const across = mix(Math.cos(first), Math.sin(first));
    const down = mix(-Math.sin(first), Math.cos(first));
    const back = turned([Math.sin(lon), -Math.cos(lon) * Math.sin(lat), -Math.cos(lon) * Math.cos(lat)]);
    // The eye never comes so close that a corner would be behind it.
    const near = (Math.abs(across[2]) * w + Math.abs(down[2]) * h) / 2 + Math.max(0, back[2] * far);
    const wanted = view.distance > 0 ? number(view.distance, 1, 1e6) : view.fov > 0 ? Math.max(w, h) / 2 / Math.tan(radians(number(view.fov, 1, 170)) / 2) : 0;
    return { across, down, back, eye: wanted && Math.max(wanted, near * 1.25), far, slides: false };
  }

  /** Where a point of the front lands on the screen, `behind` pixels further back, as x, y, and z. */
  function placeOf({ across, down, back, eye }, w, h) {
    return (x, y, behind = 0) => {
      const [fromX, fromY] = [x - w / 2, y - h / 2];
      const [rightX, downY, z] = [0, 1, 2].map((axis) => across[axis] * fromX + down[axis] * fromY + back[axis] * behind);
      const size = eye ? eye / (eye - z) : 1;
      return [w / 2 + rightX * size, h / 2 + downY * size, z];
    };
  }

  /** The front as a CSS transform around its middle, or "" when it lies flat. */
  function transformOf(shape, w, h) {
    const { across, down, eye } = frameOf(shape, w, h);
    const column = ([x, y, z]) => [x, y, 0, eye ? -z / eye : 0];
    const values = [...column(across), ...column(down), 0, 0, 1, 0, 0, 0, 0, 1];
    const flat = [1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1];
    if (values.every((value, index) => Math.abs(value - flat[index]) < 1e-6)) return "";
    return `matrix3d(${values.map((value) => Number(value.toFixed(7))).join(", ")})`;
  }

  // ---- Light ----

  // For every kind of light: how much comes from all around, how much from the lamp, and its color.
  const RIGS = {
    threePt: [0.62, 0.5], balanced: [0.62, 0.45], soft: [0.7, 0.35], harsh: [0.3, 0.85], flood: [0.72, 0.4], contrasting: [0.35, 0.75], twoPt: [0.45, 0.65],
    flat: [1, 0], brightRoom: [0.75, 0.35], glow: [0.7, 0.35], morning: [0.55, 0.55, [1, 0.97, 0.9]], sunrise: [0.5, 0.6, [1, 0.93, 0.84]],
    sunset: [0.45, 0.65, [1, 0.88, 0.74]], chilly: [0.55, 0.55, [0.93, 0.96, 1]], freezing: [0.55, 0.55, [0.88, 0.94, 1]],
  };
  // How strongly a surface shines, how small the shine is, and how much of the light around it takes.
  const MATERIALS = {
    matte: [0, 1, 1], warmMatte: [0.12, 6, 1], plastic: [0.45, 22, 1], metal: [0.6, 14, 0.75], softmetal: [0.4, 8, 0.85], dkEdge: [0.25, 14, 0.7], softEdge: [0.2, 8, 1],
    flat: [0, 1, 1], powder: [0.05, 3, 1.05], translucentPowder: [0.1, 5, 1.05], clear: [0.5, 30, 1.05],
    legacyMatte: [0, 1, 1], legacyPlastic: [0.4, 18, 1], legacyMetal: [0.55, 12, 0.75], legacyWireframe: [0, 1, 1],
  };
  const known = (list, name, usual) => (Object.hasOwn(list, name) ? list[name] : list[usual]);

  /** The light on a surface: `from` is the way to the lamp, and `level` how bright a surface is that looks to one side. */
  function lightOf({ light, material }) {
    const [ambient, lamp, tint = [1, 1, 1]] = known(RIGS, light?.rig, "threePt");
    const [shine, small, takes] = known(MATERIALS, material, "warmMatte");
    const side = /^(?:[tb][lr]?|[lr])$/.test(light?.from) ? light.from : "t";
    const [x, y] = [/l$/.test(side) ? -0.6 : /r$/.test(side) ? 0.6 : 0, /^t/.test(side) ? -0.7 : /^b/.test(side) ? 0.7 : 0];
    const turn = radians(light?.turn);
    const from = unit([x * Math.cos(turn) - y * Math.sin(turn), y * Math.cos(turn) + x * Math.sin(turn), 0.8]);
    const plain = ambient + lamp * from[2];
    return { from, shine, small, tint, level: (normal) => (ambient * takes + lamp * Math.max(0, dot(normal, from))) / plain };
  }

  /** A color as it looks with some of the light on it. */
  function lit(ink, level, tint) {
    return `#${[1, 3, 5].map((at, index) => {
      const part = parseInt(ink.slice(at, at + 2), 16) * tint[index];
      const value = level <= 1 ? part * Math.max(0.25, level) : part + (255 - part) * Math.min(0.6, (level - 1) * 0.8);
      return Math.round(Math.max(0, Math.min(255, value))).toString(16).padStart(2, "0");
    }).join("")}`;
  }

  // ---- Sides ----

  const MAX_POINTS = 6000;
  const text = (points) => points.map(([x, y], index) => `${index ? "L" : "M"}${round(x)} ${round(y)}`).join("");

  /**
   * The sides of a shape, and its back when that is what one sees. `lines` are the outlines of the front as lists of
   * points. Returns { sides, hides, outline }: markup, whether the back covers the front, and all of it as one path.
   */
  function solidOf(shape, lines, w, h, ink) {
    const frame = frameOf(shape, w, h);
    const place = placeOf(frame, w, h);
    const { level, tint } = lightOf(shape);
    const { across, down, back, far, slides } = frame;
    const turnedAway = !slides && back[2] > 0;
    const shown = lines.filter((line) => line.length > 1);
    const front = shown.map((line) => `${text(line.map(([x, y]) => place(x, y)))}Z`).join("");
    const rear = shown.map((line) => `${text(line.map(([x, y]) => place(x, y, far)))}Z`).join("");
    const strips = [];
    let left = MAX_POINTS;
    if (far > 0.5) for (const line of shown) {
      const points = line.slice(0, left);
      left -= points.length;
      const near = points.map(([x, y]) => place(x, y));
      const behind = points.map(([x, y]) => place(x, y, far));
      let strip = null;
      for (let index = 0; index < points.length; index += 1) {
        const next = (index + 1) % points.length;
        const [dx, dy] = [points[next][0] - points[index][0], points[next][1] - points[index][1]];
        const length = Math.hypot(dx, dy);
        if (length < 0.01) continue;
        // Which way the side looks. Only those that look at the eye can be seen.
        let normal = [0, 1, 2].map((axis) => (across[axis] * dy - down[axis] * dx) / length);
        if ((slides ? dot(normal, [back[0], back[1], 0]) : normal[2]) < 0) normal = normal.map((value) => -value);
        // Sides that slide back are lit as if they looked at the eye a little as well.
        const shade = Math.round(level(slides ? unit([normal[0], normal[1], 0.35]) : normal) * 24) / 24;
        const order = slides ? ((points[index][0] + points[next][0]) * back[0] + (points[index][1] + points[next][1]) * back[1]) / 2
          : (near[index][2] + near[next][2] + behind[index][2] + behind[next][2]) / 4;
        // Neighbors of the same brightness are one piece, so no lines show between them.
        if (strip && strip.shade === shade && strip.last === index && strip.near.length < 12) {
          strip.near.push(near[next]);
          strip.behind.push(behind[next]);
          strip.order += (order - strip.order) / strip.near.length;
          strip.last = next;
        } else {
          strip = { shade, order, near: [near[index], near[next]], behind: [behind[index], behind[next]], last: next };
          strips.push(strip);
        }
      }
    }
    strips.sort((a, b) => a.order - b.order);
    const paint = (path, shade) => {
      const color = lit(ink, shade, tint);
      return `<path d="${path}" fill="${color}" stroke="${color}" stroke-width="0.7" stroke-linejoin="round"/>`;
    };
    const drawn = strips.map((strip) => paint(`${text([...strip.near, ...strip.behind.reverse()])}Z`, strip.shade));
    const walls = strips.map((strip) => `${text([...strip.near, ...strip.behind])}Z`).join("");
    const hides = turnedAway && far > 0.5;
    if (hides) drawn.push(paint(rear, level(back)));
    // The front in one color, for browsers that do not move the real one in perspective. Elsewhere it is hidden.
    else if (/^#[0-9a-f]{6}$/i.test(shape.fill || "") && !(shape.opacity < 1) && !shape.soft) {
      const plain = lit(shape.fill, slides || !shape.view ? 1 : level(back.map((value) => (turnedAway ? value : -value))), slides ? [1, 1, 1] : tint);
      drawn.push(`<path d="${front}" fill="${plain}"/>`);
    }
    return { sides: drawn.join(""), hides, outline: { front, rear: far > 0.5 ? rear : "", walls } };
  }

  /** A filter step that puts the light on the front of a shape that is seen from the side, or "". */
  function frontLight(shape, w, h) {
    if (!shape.view || shape.view.slide) return "";
    const { level, tint } = lightOf(shape);
    const { back } = frameOf(shape, w, h);
    const bright = level(back.map((value) => (back[2] > 0 ? value : -value)));
    const dim = Math.max(0.25, Math.min(1, bright));
    const more = Math.min(0.6, Math.max(0, bright - 1) * 0.8);
    if (Math.abs(bright - 1) < 0.02 && tint.every((part) => part === 1)) return "";
    // The last column counts in parts of the opacity, or see-through places would turn white.
    const rows = tint.map((part, index) => [0, 1, 2].map((at) => (at === index ? round(part * dim * (1 - more)) : 0)).concat(round(more), 0).join(" "));
    return `<feColorMatrix type="matrix" values="${rows.join(" ")} 0 0 0 1 0"/>`;
  }

  // ---- Rounded edges ----

  const between = (...points) => (at) => {
    const next = points.findIndex(([x]) => x >= at);
    if (next <= 0) return points.at(next)[1];
    const [[x1, y1], [x2, y2]] = [points[next - 1], points[next]];
    return y1 + ((y2 - y1) * (at - x1)) / (x2 - x1 || 1);
  };
  // How high the edge is, from its rim (0) to where the front is flat (1).
  const PROFILES = {
    circle: (at) => Math.sqrt(1 - (1 - at) ** 2), relaxedInset: (at) => at * at * (3 - 2 * at), slope: (at) => 1 - (1 - at) ** 1.6, softRound: (at) => Math.sin((at * Math.PI) / 2) ** 1.5,
    angle: (at) => at, coolSlant: between([0, 0.35], [0.1, 0.35], [1, 1]), convex: (at) => at ** 0.6, cross: between([0, 0], [0.35, 0.7], [0.65, 0.7], [1, 1]),
    divot: between([0, 1], [0.5, 0.3], [1, 1]), riblet: (at) => 0.5 + 0.5 * Math.sin(at * Math.PI) ** 2, hardEdge: between([0, 0], [0.3, 0.85], [1, 1]), artDeco: between([0, 0], [0.3, 0.35], [0.4, 0.75], [0.7, 0.8], [1, 1]),
  };
  const STEPS = 28;

  /**
   * The light on the rounded edge of a shape, to lie over it. `path` is the outline of what is filled. The height of the
   * edge is drawn in grays, as lines around the outline that get thinner and darker, and a filter turns it into light.
   */
  function edgeOf(shape, path, id, w, h) {
    const wide = Math.min(number(shape.bevel?.w, 0, 400, 8), Math.min(w, h) / 2);
    const high = number(shape.bevel?.h, 0, 400, 8);
    if (!path || wide < 0.5 || high < 0.2) return { defs: "", body: "" };
    const profile = known(PROFILES, shape.bevel?.kind, "circle");
    const count = Math.max(4, Math.min(STEPS, Math.ceil(wide * 2)));
    const gray = (at) => `rgb(${Array(3).fill(Math.round(255 * number(profile(at), 0, 1))).join(",")})`;
    const lines = Array.from({ length: count }, (_, index) => {
      const at = (count - index) / count;
      return `<path d="${path}" stroke="${gray(at - 0.5 / count)}" stroke-width="${round(at * wide * 2)}"/>`;
    }).join("");
    const { from, shine, small, tint } = lightOf(shape);
    const { across, down, back, slides } = frameOf(shape, w, h);
    // The lamp stays where it is when the shape turns, so on the front it comes from somewhere else.
    const own = slides || !shape.view ? from : unit([dot(from, across), dot(from, down), Math.max(0.15, -dot(from, back))]);
    const lamp = `<feDistantLight azimuth="${round((Math.atan2(own[1], own[0]) * 180) / Math.PI)}" elevation="${round((Math.asin(Math.max(-1, Math.min(1, own[2]))) * 180) / Math.PI)}"/>`;
    const level = own[2];
    const [ambient, strength] = known(RIGS, shape.light?.rig, "threePt");
    const contrast = Math.min(1.2, strength / (ambient + strength * level));
    // The flat part of the front has the light that it had before: only what is darker or lighter is drawn.
    const tone = (value, slope) => `0 0 0 0 ${value[0]} 0 0 0 0 ${value[1]} 0 0 0 0 ${value[2]} ${round(slope)} 0 0 0 ${round(-slope * level)}`;
    const glint = shine > 0 ? `<feSpecularLighting in="height" surfaceScale="${round(high)}" specularConstant="${round(shine)}" specularExponent="${small}" lighting-color="#ffffff" result="glint">${lamp}</feSpecularLighting>` +
      // What shines on the flat part as well belongs to the color of the shape.
      `<feColorMatrix in="glint" type="matrix" values="0 0 0 0 1 0 0 0 0 1 0 0 0 0 1 0 0 0 1 ${round(-shine * Math.max(0, unit([own[0], own[1], own[2] + 1])[2]) ** small)}" result="spark"/>` : "";
    const filter = `<filter id="${id}-edge" filterUnits="userSpaceOnUse" x="-2" y="-2" width="${round(w + 4)}" height="${round(h + 4)}" color-interpolation-filters="sRGB">` +
      `<feColorMatrix type="matrix" values="0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 1 0 0 0 0"/><feGaussianBlur stdDeviation="${round(Math.min(1, 0.3 + wide / 24))}" result="height"/>` +
      `<feDiffuseLighting in="height" surfaceScale="${round(high)}" diffuseConstant="1" lighting-color="#ffffff" result="lit">${lamp}</feDiffuseLighting>` +
      `<feColorMatrix in="lit" type="matrix" values="${tone([0, 0, 0], -contrast)}" result="dark"/><feColorMatrix in="lit" type="matrix" values="${tone(tint, contrast * 0.9)}" result="light"/>` +
      `${glint}<feMerge><feMergeNode in="dark"/><feMergeNode in="light"/>${glint && '<feMergeNode in="spark"/>'}</feMerge></filter>`;
    return {
      defs: `${filter}<clipPath id="${id}-inside"><path d="${path}"/></clipPath>`,
      body: `<g clip-path="url(#${id}-inside)"><g filter="url(#${id}-edge)" fill="none" stroke-linejoin="round"><rect x="-4" y="-4" width="${round(w + 8)}" height="${round(h + 8)}" fill="${gray(1)}"/>${lines}</g></g>`,
    };
  }

  return { frameOf, placeOf, transformOf, lightOf, lit, solidOf, frontLight, edgeOf };
});
