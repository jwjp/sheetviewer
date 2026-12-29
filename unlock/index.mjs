// Takes the password off a workbook. scripts/build-vendor.mjs bundles this file
// into docs/vendor/unlock.js, which the page loads for protected files only.
import { hasLockedParts, unlockOdf } from "./odf.mjs";
import { unlockOffice } from "./office.mjs";
import { openOle } from "./ole.mjs";
import { protectionOf, unlockXls } from "./xls.mjs";

// Excel uses this password for files that are encrypted but open for everyone.
const OPEN_TO_ALL = "VelvetSweatshop";

/** How the file is protected: "office", "xls", "odf", or null. */
export async function lockOf(bytes) {
  if (bytes[0] === 0x50 && bytes[1] === 0x4b) return (await hasLockedParts(bytes)) ? "odf" : null;
  const file = openOle(bytes);
  if (!file) return null;
  if (file.has("EncryptedPackage")) return "office";
  return protectionOf(file) ? "xls" : null;
}

/**
 * The bytes of an ordinary workbook. An error has the code "wrong" when the password
 * does not fit and "unsupported" for other kinds of protection.
 */
export async function open(bytes, kind, password) {
  if (kind === "odf") return unlockOdf(bytes, password);
  return kind === "xls" ? unlockXls(bytes, password) : unlockOffice(bytes, password);
}

export { OPEN_TO_ALL };
