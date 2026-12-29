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

  // Browsers cap how tall an element can be, so a very tall sheet is laid out in
  // a shorter scroll area. Both ends map one to one, and the middle is stretched.
  function scrollScale(total, view, max, edge = 100000) {
    const contentEnd = Math.max(0, total - view);
    if (total <= max) {
      return { height: total, scaled: false, toContent: (y) => y, toScroll: (y) => y };
    }
    const scrollEnd = Math.max(1, max - view);
    const zone = Math.min(edge, scrollEnd / 4);
    const ratio = (contentEnd - 2 * zone) / (scrollEnd - 2 * zone);
    return {
      height: max,
      scaled: true,
      toContent(y) {
        if (y <= zone) return Math.max(0, y);
        if (y >= scrollEnd - zone) return Math.min(contentEnd, contentEnd - (scrollEnd - y));
        return zone + (y - zone) * ratio;
      },
      toScroll(y) {
        if (y <= zone) return Math.max(0, y);
        if (y >= contentEnd - zone) return Math.min(scrollEnd, scrollEnd - (contentEnd - y));
        return zone + (y - zone) / ratio;
      },
    };
  }

  return { indexAtOffset, columnWindow, scrollScale };
});
