// Only in the web version, where every page exists in both languages. It runs
// before the page is drawn and before the viewer reads the language.
(() => {
  "use strict";
  const KEY = "sheetview.language";
  const page = document.documentElement;
  const { other, home } = page.dataset;
  let chosen = null;
  try {
    chosen = localStorage.getItem(KEY);
  } catch { /* Storage is off. */ }
  const installed = matchMedia("(display-mode: standalone)").matches;
  // The first page has no language in its address, so it follows the reader.
  // Everywhere else the address decides.
  const wanted = chosen || (/^ko\b/i.test(navigator.language) ? "ko" : "en");
  if (installed) window.SheetviewPage = { language: wanted };
  else if (home !== undefined && wanted !== page.lang) {
    location.replace(other);
    return;
  } else window.SheetviewPage = { language: page.lang, other };
  window.launchQueue?.setConsumer(async ({ files }) => {
    if (files[0]) window.dispatchEvent(new CustomEvent("sheetview-open", { detail: await files[0].getFile() }));
  });
  addEventListener("load", () => {
    navigator.serviceWorker?.register(`${page.dataset.site}sw.js`).catch(() => { /* It works online without it. */ });
  });
})();
