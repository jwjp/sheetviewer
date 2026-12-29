import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import test from "node:test";
import { contents } from "../scripts/build-vendor.mjs";
import { lockOf, open } from "../unlock/index.mjs";
import { lockOdf, lockOffice, lockXls, makeOle } from "./locked-files.mjs";

const require = createRequire(import.meta.url);
const XLSX = require("../docs/vendor/xlsx.full.min.js");

function book(bookType, rows = [["이름", "값"], ["가", 12]]) {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), "시트");
  return XLSX.write(workbook, { bookType, type: "buffer" });
}

const text = (bytes) => {
  const workbook = XLSX.read(bytes, { type: "array" });
  return XLSX.utils.sheet_to_csv(workbook.Sheets[workbook.SheetNames[0]]);
};

async function opensOnlyWith(password, locked, kind, expected) {
  const bytes = new Uint8Array(locked);
  assert.equal(await lockOf(bytes), kind);
  assert.throws(() => XLSX.read(bytes, { type: "array" }));
  await assert.rejects(open(bytes, kind, `${password}x`), { code: "wrong" });
  assert.equal(text(await open(bytes, kind, password)), expected);
}

test("XLSX files open with their password only", async () => {
  for (const agile of [true, false])
    await opensOnlyWith("비밀 Pass1!", lockOffice(book("xlsx"), "비밀 Pass1!", { agile }), "office", "이름,값\n가,12");
});

test("XLS files open with their password only", async () => {
  const rows = Array.from({ length: 800 }, (_, index) => [`행 ${index}`, index]);
  const plain = book("biff8", rows);
  const stream = Buffer.from(XLSX.CFB.find(XLSX.CFB.read(plain, { type: "buffer" }), "Workbook").content);
  for (const old of [true, false])
    await opensOnlyWith("비밀1", lockXls(stream, "비밀1", { old }), "xls", rows.map((row) => row.join(",")).join("\n"));
});

test("ODS files open with their password only", async () => {
  for (const whole of [true, false])
    await opensOnlyWith("비밀", await lockOdf(book("ods"), "비밀", { whole }), "odf", "이름,값\n가,12");
});

test("ordinary, damaged, and other files are told apart", async () => {
  for (const kind of ["xlsx", "biff8", "ods"]) assert.equal(await lockOf(new Uint8Array(book(kind))), null);
  assert.equal(await lockOf(new TextEncoder().encode("a,b")), null);
  const rights = new Uint8Array(makeOle({ EncryptedPackage: Buffer.alloc(5000) }));
  await assert.rejects(open(rights, "office", "x"), { code: "unsupported" });
  const file = new Uint8Array(lockOffice(book("xlsx"), "a"));
  for (let seed = 1; seed < 100; seed += 1) {
    const broken = file.slice();
    for (let step = 0; step < 12; step += 1) broken[8 + ((seed * 7919 + step * 104729) % 2000)] = (seed * 31 + step * 17) & 255;
    await open(broken, "office", "b").catch((error) => assert.ok(error instanceof Error));
  }
});

test("the bundled script matches its sources", async () => {
  for (const [path, expected] of Object.entries(await contents())) {
    const found = (await readFile(path, "utf8")).replaceAll("\r\n", "\n");
    assert.ok(found === expected, `Run npm run vendor: ${path} is out of date.`);
  }
});
