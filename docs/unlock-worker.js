/* Takes the password off a workbook away from the page, because the check is
   slow on purpose. The page does the work itself when this worker cannot start. */
"use strict";

self.importScripts("./vendor/unlock.js");

self.onmessage = async ({ data: { bytes, kind, password } }) => {
  try {
    const result = await self.SheetUnlock.open(bytes, kind, password);
    self.postMessage({ bytes: result }, [result.buffer]);
  } catch (error) {
    self.postMessage({ code: error?.code || "damaged", message: String(error?.message ?? error) });
  }
};
