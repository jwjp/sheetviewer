import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

const require = createRequire(import.meta.url);
const i18n = require("../docs/i18n.js");

function memory() {
  const values = new Map();
  return {
    getItem: (key) => (values.has(key) ? values.get(key) : null),
    setItem: (key, value) => values.set(key, String(value)),
  };
}

test("the interface defaults to Korean and can switch to English", () => {
  const store = i18n.create(memory());
  assert.equal(store.language(), "ko");
  assert.equal(store.locale(), "ko-KR");
  assert.equal(store.t("freeze"), "고정");
  assert.equal(store.t("language.switch"), "English");
  assert.equal(store.t("count.sheet.one", { n: "1" }), "시트 1개");
  assert.equal(store.t("calc.partial"), "일부 수식은 저장된 값을 그대로 보여 줍니다.");
  store.setLanguage("en");
  assert.equal(store.language(), "en");
  assert.equal(store.locale(), "en-US");
  assert.equal(store.t("freeze"), "Freeze");
  assert.equal(store.t("unfreeze"), "Unfreeze");
  assert.equal(store.t("language.switch"), "한국어");
  assert.equal(store.t("count.row.many", { n: "3" }), "3 rows");
});

test("a stored language is kept", () => {
  const storage = memory();
  storage.setItem("sheetview.language", "en");
  const store = i18n.create(storage);
  assert.equal(store.language(), "en");
  store.setLanguage("ko");
  assert.equal(storage.getItem("sheetview.language"), "ko");
});
