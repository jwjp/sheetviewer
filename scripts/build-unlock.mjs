// Bundles unlock/ and the libraries it needs into docs/vendor/unlock.js.
// The result is committed, because the page runs without a build. Run
// `npm run vendor` after a change here or an update of one of the libraries.
import { build } from "esbuild";
import { readFile, readdir, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { pathToFileURL } from "node:url";

const root = join(import.meta.dirname, "..");
const target = join(root, "docs/vendor/unlock.js");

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

export async function contents() {
  const { outputFiles, metafile } = await build({
    entryPoints: [join(root, "unlock/index.mjs")],
    bundle: true,
    format: "iife",
    globalName: "SheetUnlock",
    minify: true,
    target: "es2022",
    legalComments: "eof",
    logLevel: "warning",
    write: false,
    metafile: true,
    banner: { js: "/* Licenses: LICENSE.unlock.txt. Built by scripts/build-unlock.mjs. */" },
  });
  return { [target]: outputFiles[0].text, [join(root, "docs/vendor/LICENSE.unlock.txt")]: await licenses(metafile.inputs) };
}

if (import.meta.url === pathToFileURL(process.argv[1]).href)
  for (const [path, text] of Object.entries(await contents())) await writeFile(path, text);
