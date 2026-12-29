import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, stat } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { addressOf, buildSite } from "../scripts/build-site.mjs";
import { pages, site } from "../site/pages.mjs";

test("every page of the web version is complete and its files exist", async (t) => {
  const dist = await mkdtemp(join(tmpdir(), "sheetview-site-"));
  t.after(() => rm(dist, { recursive: true, force: true }));
  await buildSite(dist);
  const titles = new Set();
  const sitemap = await readFile(join(dist, "sitemap.xml"), "utf8");
  const worker = await readFile(join(dist, "sw.js"), "utf8");
  assert.doesNotMatch(worker, /__[A-Z]+__/);
  for (const page of pages) {
    for (const language of ["en", "ko"]) {
      const address = addressOf(page, language);
      const html = await readFile(join(dist, address, "index.html"), "utf8");
      assert.match(html, new RegExp(`<html lang="${language}"`));
      assert.ok(html.includes(`<link rel="canonical" href="${site}${address}" />`));
      assert.ok(sitemap.includes(`<loc>${site}${address}</loc>`));
      assert.ok(worker.includes(`"${address}":"sha256-`));
      assert.equal(html.match(/<h1 id="emptyTitle"/g).length, 1);
      if (language === "ko") assert.ok(html.includes("파일 선택"));
      titles.add(/<title>(.*?)<\/title>/.exec(html)[1]);
      assert.ok(page[language].description.length <= 165, `${address} description is too long`);
      for (const [, link] of html.matchAll(/(?:src|href|data-other)="(\.{1,2}\/[^"]*)"/g)) {
        const path = join(dist, address, link);
        const found = await stat(link.endsWith("/") ? join(path, "index.html") : path).catch(() => null);
        assert.ok(found, `${address} links to ${link}`);
      }
    }
  }
  assert.equal(titles.size, pages.length * 2);
});
