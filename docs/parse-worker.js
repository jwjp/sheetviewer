/* Parses a workbook off the UI thread. The page falls back to the main thread
   when this worker cannot start or its result cannot be transferred. */
"use strict";

self.importScripts("./vendor/xlsx.full.min.js");

self.onmessage = (event) => {
  const data = event.data || {};
  try {
    const workbook = self.XLSX.read(data.input, data.options);
    try {
      self.postMessage({ workbook });
    } catch {
      self.postMessage({ fallback: true });
    }
  } catch (error) {
    self.postMessage({
      error: error && error.message ? error.message : "The workbook could not be parsed.",
    });
  }
};
