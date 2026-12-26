#!/usr/bin/env node
/**
 * Zero-dependency static server for local development.
 * Usage: npm run serve   (PORT=4173 by default)
 */
import { createServer } from "node:http";
import { createReadStream, existsSync, statSync } from "node:fs";
import { extname, join, normalize, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = resolve(fileURLToPath(new URL("..", import.meta.url)));
const PORT = Number(process.env.PORT || 4173);
const HOST = process.env.HOST || "127.0.0.1";
const TYPES = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".webmanifest": "application/manifest+json; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".woff2": "font/woff2",
  ".txt": "text/plain; charset=utf-8",
  ".xml": "application/xml; charset=utf-8",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  ".xls": "application/vnd.ms-excel",
};

const server = createServer((request, response) => {
  try {
    const requestUrl = new URL(request.url || "/", `http://${request.headers.host || "localhost"}`);
    let pathname = decodeURIComponent(requestUrl.pathname);
    if (pathname.endsWith("/")) pathname += "index.html";

    const relative = normalize(pathname).replace(/^([/\\])+/, "");
    const absolute = resolve(join(ROOT, relative));
    if (absolute !== ROOT && !absolute.startsWith(ROOT + sep)) {
      response.writeHead(403).end("Forbidden");
      return;
    }

    let target = existsSync(absolute) ? absolute : null;
    if (target && statSync(target).isDirectory()) target = join(target, "index.html");
    if (!target || !existsSync(target) || !statSync(target).isFile()) {
      const notFound = join(ROOT, "404.html");
      response.writeHead(404, { "Content-Type": "text/html; charset=utf-8" });
      if (existsSync(notFound)) createReadStream(notFound).pipe(response);
      else response.end("Not found");
      return;
    }

    response.writeHead(200, {
      "Content-Type": TYPES[extname(target).toLowerCase()] || "application/octet-stream",
      "Cache-Control": "no-cache",
      "X-Content-Type-Options": "nosniff",
    });
    createReadStream(target).pipe(response);
  } catch {
    response.writeHead(500, { "Content-Type": "text/plain; charset=utf-8" }).end("Internal server error");
  }
});

server.listen(PORT, HOST, () => {
  console.log(`مساند ريمارك omr يعمل محليًا على http://${HOST}:${PORT}/`);
});
