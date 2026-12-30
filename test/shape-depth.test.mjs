import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const ShapeDepth = require("../docs/shape-depth.js");
const ShapeView = require("../docs/shape-view.js");

const [W, H] = [120, 80];
const look = (more) => ({ kind: "rect", fill: "#4472c4", line: "", ...more });

/** Where a CSS matrix3d around the middle puts a point of the flat front. */
function moved(transform, left, top) {
  const [x, y] = [left - W / 2, top - H / 2];
  const m = transform.match(/-?[\d.]+(?:e-?\d+)?/g).slice(1).map(Number);
  const weight = m[3] * x + m[7] * y + m[15];
  return [W / 2 + (m[0] * x + m[4] * y + m[12]) / weight, H / 2 + (m[1] * x + m[5] * y + m[13]) / weight];
}

test("words and sides agree on where the front of a turned shape is", () => {
  for (const view of [{ lat: 20, lon: 30, rev: 0 }, { lat: 309.6, lon: 0, rev: 0, fov: 45 }, { lat: 10.4, lon: 43.9, rev: 356.4, fov: 80, turn: 25 }, { lat: 0, lon: 150, rev: 0, distance: 200 }]) {
    const shape = look({ view, depth: 40 });
    const transform = ShapeDepth.transformOf(shape, W, H);
    const place = ShapeDepth.placeOf(ShapeDepth.frameOf(shape, W, H), W, H);
    for (const [x, y] of [[0, 0], [W, 0], [W, H], [0, H], [30, 60]]) {
      const [atX, atY] = moved(transform, x, y);
      const [wantX, wantY] = place(x, y);
      assert.ok(Math.hypot(atX - wantX, atY - wantY) < 0.01, `${JSON.stringify(view)} ${x},${y}: ${atX},${atY} is not ${wantX},${wantY}`);
    }
  }
  assert.equal(ShapeDepth.transformOf(look({}), W, H), "");
  assert.equal(ShapeDepth.transformOf(look({ view: { slide: [0.3, -0.3] }, depth: 20 }), W, H), "");
});

test("in perspective the far edge of a shape is the shorter one", () => {
  const width = (view, y) => {
    const place = ShapeDepth.placeOf(ShapeDepth.frameOf(look({ view }), W, H), W, H);
    return place(W, y)[0] - place(0, y)[0];
  };
  const leaning = { lat: 309.6, lon: 0, rev: 0 };
  assert.ok(width({ ...leaning, fov: 45 }, 0) < width({ ...leaning, fov: 45 }, H) * 0.7);
  assert.ok(Math.abs(width(leaning, 0) - width(leaning, H)) < 0.001);
  // An eye inside the shape would turn it inside out.
  assert.ok(Number.isFinite(width({ ...leaning, fov: 170 }, H)) && width({ ...leaning, fov: 170 }, H) > 0);
});

test("the sides of a shape follow the light, and its back hides the front when it is turned away", () => {
  const colors = (shape) => [...ShapeView.svg(shape, W, H).matchAll(/stroke-width="0\.7"/g)].length;
  const turned = look({ view: { lat: 30, lon: 30, rev: 0 }, depth: 30 });
  const drawn = ShapeView.svg(turned, W, H);
  assert.equal(drawn.match(/<svg /g).length, 2);
  assert.match(drawn, /transform:matrix3d\(/);
  const inks = new Set([...drawn.matchAll(/fill="(#[0-9a-f]{6})" stroke="\1"/g)].map((match) => match[1]));
  assert.ok(inks.size >= 2, [...inks].join());
  assert.equal(ShapeView.svg(look({ view: { lat: 0, lon: 180, rev: 0 }, depth: 30 }), W, H).match(/<svg /g).length, 1);
  // A round shape has many sides, but not one for every point.
  assert.ok(colors({ ...turned, kind: "ellipse" }) < 40);
});

test("rounded edges are lit, and unknown names count as the usual ones", () => {
  const drawn = (more) => ShapeView.svg(look({ bevel: { w: 10, h: 8, kind: "circle" }, ...more }), W, H);
  assert.match(drawn({}), /<feDiffuseLighting[^>]*surfaceScale="8"/);
  assert.match(drawn({}), /<feDistantLight azimuth="-90"/);
  assert.doesNotMatch(drawn({ material: "matte" }), /feSpecularLighting/);
  const same = (more) => drawn(more).replace(/shape-\d+/g, "");
  assert.equal(same({ material: "constructor", light: { rig: "toString", from: '"><script>', turn: NaN } }), same({}));
  assert.doesNotMatch(drawn({ bevel: { w: '"><script>', h: Infinity, kind: "__proto__" }, contour: { color: '"><script>', width: NaN } }), /script|NaN|Infinity/);
});
