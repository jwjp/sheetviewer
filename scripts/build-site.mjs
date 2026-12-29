// Builds the web version in dist/ from docs/ and site/: one page per format and
// language, a sitemap, and the service worker. The Windows app uses docs/ as it is.
import { createHash } from "node:crypto";
import { cp, mkdir, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { join, relative } from "node:path";
import { pathToFileURL } from "node:url";
import { pages, shared, site } from "../site/pages.mjs";

const { create } = createRequire(import.meta.url)("../docs/i18n.js");
const root = join(import.meta.dirname, "..");
const LANGUAGES = ["en", "ko"];
const REPOSITORY = "https://github.com/jwjp/sheetviewer";

const escape = (text) => text.replaceAll("&", "&amp;").replaceAll('"', "&quot;").replaceAll("<", "&lt;");
const hashOf = (body) => `sha256-${createHash("sha256").update(body).digest("base64")}`;
export const addressOf = (page, language) => (language === "ko" ? "ko/" : "") + (page.path && `${page.path}/`);

function replaceOnce(text, search, value) {
  const found = typeof search === "string" ? text.split(search).length - 1 : [...text.matchAll(search)].length;
  if (found !== 1) throw new Error(`Expected ${search} exactly once, found ${found}.`);
  return text.replace(search, () => value);
}

function guideOf(page, language, up) {
  const own = page[language];
  const words = shared[language];
  const list = (items) => `<ul>${items.map((item) => `<li>${escape(item)}</li>`).join("")}</ul>`;
  const links = pages.filter((other) => other !== page)
    .map((other) => `<a href="${up}${addressOf(other, language)}">${escape(other.name ?? words.home)}</a>`);
  return `<div class="guide">
            <p>${escape(own.intro)}</p>
            <p>${escape(words.privacy)}</p>
            <h2>${words.can}</h2>${list(own.can)}
            <h2>${words.know}</h2>${list([...own.know, words.offline])}
            <h2>${words.more}</h2><nav aria-label="${words.more}">${links.join("")}</nav>
            <nav aria-label="GitHub"><a href="${REPOSITORY}/releases/latest">${words.windows}</a><a href="${REPOSITORY}">${words.source}</a></nav>
          </div>`;
}

function pageOf(template, page, language) {
  const own = page[language];
  const address = addressOf(page, language);
  const up = "../".repeat(address.split("/").length - 1) || "./";
  const other = addressOf(page, LANGUAGES.find((name) => name !== language));
  const { t } = create({ getItem: () => language });
  let html = template;
  if (own.heading) {
    html = replaceOnce(html, /<h1 id="emptyTitle">[\s\S]*?<\/h1>/g, `<h1 id="emptyTitle" class="format-title">${escape(own.heading)}</h1>`);
    html = replaceOnce(html, '<span class="preview-badge">.xlsx</span>', `<span class="preview-badge">${page.badge}</span>`);
  }
  // The texts are in the page itself, so it reads the same before the viewer starts.
  html = html.replace(/(<([a-z][a-z0-9]*)\b[^<>]*\sdata-i18n="([\w.]+)"[^<>]*>)[^<>]*(<\/\2)/g, (_, tag, _name, key, end) => tag + escape(t(key)) + end);
  const [end] = /<div class="empty-bottom">[\s\S]*?<\/div>/.exec(html);
  html = replaceOnce(html, end, `${end}\n          ${guideOf(page, language, up)}`);
  html = replaceOnce(html, '<html lang="en">', `<html lang="${language}" data-site="${up}" data-other="${up}${other}"${page.path || language !== "en" ? "" : " data-home"}>`);
  html = replaceOnce(html, "connect-src ipc: http://ipc.localhost", "connect-src 'none'");
  html = replaceOnce(html, /<meta\s+name="description"[^>]*>/g, `<meta name="description" content="${escape(own.description)}" />`);
  html = replaceOnce(html, /<title>[^<]*<\/title>/g, [
    `<title>${escape(own.title)}</title>`,
    `<link rel="canonical" href="${site}${address}" />`,
    ...LANGUAGES.map((name) => `<link rel="alternate" hreflang="${name}" href="${site}${addressOf(page, name)}" />`),
    `<link rel="alternate" hreflang="x-default" href="${site}${addressOf(page, "en")}" />`,
    '<meta property="og:type" content="website" />',
    '<meta property="og:site_name" content="Sheetview" />',
    `<meta property="og:url" content="${site}${address}" />`,
    `<meta property="og:title" content="${escape(own.title)}" />`,
    `<meta property="og:description" content="${escape(own.description)}" />`,
    `<meta property="og:image" content="${site}og-${language}.png" />`,
    '<meta property="og:image:width" content="1200" />',
    '<meta property="og:image:height" content="630" />',
    '<meta name="twitter:card" content="summary_large_image" />',
    '<link rel="manifest" href="./manifest.webmanifest" />',
    '<link rel="apple-touch-icon" href="./icon-192.png" />',
    '<script src="./site.js"></script>',
  ].join("\n    "));
  html = replaceOnce(html, '<link rel="stylesheet" href="./style.css" />', '<link rel="stylesheet" href="./style.css" />\n    <link rel="stylesheet" href="./site.css" />');
  // The files lie next to the first page, one or two folders up from the others.
  return html.replace(/(src|href)="\.\/([\w./-]+\.\w+)"/g, (_, name, file) => `${name}="${up}${file}"`);
}

export async function buildSite(dist) {
  await rm(dist, { recursive: true, force: true });
  await cp(join(root, "docs"), dist, { recursive: true });
  for (const name of await readdir(join(root, "site")))
    if (!["pages.mjs", "sw.js"].includes(name)) await cp(join(root, "site", name), join(dist, name));

  const template = (await readFile(join(root, "docs/index.html"), "utf8")).replaceAll("\r\n", "\n");
  for (const page of pages) {
    for (const language of LANGUAGES) {
      await mkdir(join(dist, addressOf(page, language)), { recursive: true });
      await writeFile(join(dist, addressOf(page, language), "index.html"), pageOf(template, page, language));
    }
  }
  await writeFile(join(dist, "sitemap.xml"), [
    '<?xml version="1.0" encoding="UTF-8"?>', '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">',
    ...pages.flatMap((page) => LANGUAGES.map((language) => `  <url><loc>${site}${addressOf(page, language)}</loc></url>`)),
    "</urlset>", "",
  ].join("\n"));

  const names = (await readdir(dist, { recursive: true, withFileTypes: true }))
    .filter((entry) => entry.isFile())
    .map((entry) => relative(dist, join(entry.parentPath, entry.name)).replaceAll("\\", "/"))
    .filter((name) => !/LICENSE|sitemap|og-/.test(name))
    .sort();
  const files = JSON.stringify(Object.fromEntries(await Promise.all(names.map(async (name) =>
    [name.replace(/(^|\/)index\.html$/, "$1"), hashOf(await readFile(join(dist, name)))]))));
  await writeFile(join(dist, "sw.js"), (await readFile(join(root, "site/sw.js"), "utf8"))
    .replace("__VERSION__", createHash("sha256").update(files).digest("hex").slice(0, 12))
    .replace("__FILES__", () => files));
  return { pages: pages.length * LANGUAGES.length, files: names.length };
}

if (import.meta.url === pathToFileURL(process.argv[1]).href) {
  const result = await buildSite(join(root, "dist"));
  console.log(`${result.pages} pages, ${result.files} files kept for offline use`);
}
