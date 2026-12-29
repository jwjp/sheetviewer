// Remembers the last sheet, zoom, and view filter for files opened on this device.
// Paths are display hints. The desktop shell decides whether a path can be read again.
// Loaded as a classic script in the browser and as CommonJS from node:test.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.SessionStore = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  function create(storage, key = "sheetview.view.v1", limit = 8) {
    function read() {
      try {
        const parsed = JSON.parse(storage.getItem(key) || "[]");
        return Array.isArray(parsed) ? parsed : [];
      } catch {
        return [];
      }
    }

    function write(entries) {
      try {
        storage.setItem(key, JSON.stringify(entries.slice(0, limit)));
      } catch {
        // A full or blocked store must not stop the file from opening.
      }
    }

    // The desktop shell hands over bytes, so its files have no stable modified
    // time. Their path identifies them instead.
    function fileId(file) {
      if (file?.sheetviewPath) return `path:${file.sheetviewPath}`;
      return [file?.name || "", file?.size || 0, file?.lastModified || 0].join(":");
    }

    function recall(file) {
      const id = fileId(file);
      return read().find((entry) => entry.id === id) || null;
    }

    function remember(file, view = {}) {
      if (!file?.name) return null;
      const id = fileId(file);
      const previous = read().find((entry) => entry.id === id) || {};
      const entry = {
        id,
        name: file.name,
        size: file.size || 0,
        modified: file.lastModified || 0,
        sheet: view.sheet || previous.sheet || "",
        zoom: Number(view.zoom || previous.zoom || 1),
        viewQuery: view.viewQuery ?? previous.viewQuery ?? "",
        path: view.path || previous.path || "",
      };
      write([entry, ...read().filter((item) =>
        item.id !== id && !(entry.path && item.path === entry.path))]);
      return entry;
    }

    function list() {
      return read().slice(0, limit);
    }

    function clear() {
      write([]);
    }

    return { recall, remember, list, clear, fileId };
  }

  const store = typeof localStorage !== "undefined" ? create(localStorage) : null;
  return {
    create,
    recall: (file) => store?.recall(file) || null,
    remember: (file, view) => store?.remember(file, view) || null,
    list: () => store?.list() || [],
    clear: () => store?.clear(),
  };
});
