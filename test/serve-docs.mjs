import { createServer } from "node:http";
import { readFile } from "node:fs/promises";
import { extname, join, normalize, relative, sep } from "node:path";

const root = join(import.meta.dirname, "..", process.env.ROOT || "docs");
const types = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".webmanifest": "application/manifest+json",
};

const port = Number(process.env.PORT || 4173);
const server = createServer(async (request, response) => {
  try {
    const url = new URL(request.url || "/", "http://127.0.0.1");
    const requested = decodeURIComponent(url.pathname);
    const name = (requested.endsWith("/") ? `${requested}index.html` : requested).replace(/^[/\\]+/, "");
    const path = normalize(join(root, name));
    const fromRoot = relative(root, path);
    if (fromRoot.startsWith("..") || fromRoot.split(sep).includes("..")) {
      response.writeHead(403);
      response.end();
      return;
    }
    const body = await readFile(path);
    response.writeHead(200, { "content-type": types[extname(path)] || "application/octet-stream" });
    response.end(body);
  } catch {
    response.writeHead(404);
    response.end();
  }
});

server.listen(port, "127.0.0.1");
