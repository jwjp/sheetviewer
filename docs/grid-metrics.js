// Pure grid measurements shared by the viewer and the Node tests.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.GridMetrics = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  function indexAtOffset(offsets, count, position) {
    let low = 0;
    let high = count;
    while (low < high) {
      const middle = Math.floor((low + high) / 2);
      if (offsets[middle + 1] <= position) low = middle + 1;
      else high = middle;
    }
    return low;
  }

  function columnWindow({
    scrollLeft,
    viewWidth,
    count,
    freezeStart,
    freezeCount,
    overscan,
    offsets,
  }) {
    const frozenEnd = freezeStart + freezeCount;
    const width = viewWidth || 1200;
    const firstHit = indexAtOffset(offsets, count, scrollLeft);
    const lastHit = indexAtOffset(offsets, count, scrollLeft + width) + 1;
    return {
      frozenEnd,
      first: Math.max(frozenEnd, firstHit - overscan),
      last: Math.min(count, Math.max(frozenEnd, lastHit + overscan)),
    };
  }

  return { indexAtOffset, columnWindow };
});
