// Bundles unlock/ (with the libraries it needs) and metafile/ into docs/vendor/.
// The results are committed, because the page runs without a build. Run
// `npm run vendor` after a change here or an update of one of the libraries.
import { build } from "esbuild";
import { readFile, readdir, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { pathToFileURL } from "node:url";

const root = join(import.meta.dirname, "..");
const vendor = (name) => join(root, "docs/vendor", name);

async function licenses(inputs) {
  const names = Object.keys(inputs).map((path) => /node_modules\/((?:@[^/]+\/)?[^/]+)\/(?!.*node_modules)/.exec(path)?.[1]).filter(Boolean);
  const parts = [];
  for (const name of [...new Set(names)].sort()) {
    const home = join(root, "node_modules", name);
    const { version } = JSON.parse(await readFile(join(home, "package.json"), "utf8"));
    const file = (await readdir(home)).find((entry) => /^licen[cs]e/i.test(entry));
    if (!file) throw new Error(`${name} has no license file.`);
    parts.push(`${name} ${version}\n\n${(await readFile(join(home, file), "utf8")).trim()}`);
  }
  return `${parts.join(`\n\n${"-".repeat(72)}\n\n`)}\n`.replaceAll("\r\n", "\n");
}

async function bundle(entry, globalName, banner) {
  const { outputFiles, metafile } = await build({
    entryPoints: [join(root, entry)],
    bundle: true,
    format: "iife",
    globalName,
    minify: true,
    target: "es2022",
    legalComments: "eof",
    logLevel: "warning",
    write: false,
    metafile: true,
    banner: { js: `/* ${banner}Built by scripts/build-vendor.mjs. */` },
  });
  return { text: outputFiles[0].text, inputs: metafile.inputs };
}

export async function contents() {
  const unlock = await bundle("unlock/index.mjs", "SheetUnlock", "Licenses: LICENSE.unlock.txt. ");
  const metafile = await bundle("metafile/index.mjs", "Metafile", "");
  return {
    [vendor("unlock.js")]: unlock.text,
    [vendor("LICENSE.unlock.txt")]: await licenses(unlock.inputs),
    [vendor("metafile.js")]: metafile.text,
  };
}

if (import.meta.url === pathToFileURL(process.argv[1]).href)
  for (const [path, text] of Object.entries(await contents())) await writeFile(path, text);
