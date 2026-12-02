import { readFile } from "node:fs/promises";
import { createServer } from "node:https";
import { extname, join } from "node:path";

const port = 3000;
const certificateDirectory = ".local/https";
const { ABS_TLS_CERT, ABS_TLS_KEY } = process.env;
if (Boolean(ABS_TLS_CERT) !== Boolean(ABS_TLS_KEY)) {
  throw new Error("Set ABS_TLS_CERT and ABS_TLS_KEY together.");
}
const certPath = ABS_TLS_CERT || join(certificateDirectory, "localhost.crt");
const keyPath = ABS_TLS_KEY || join(certificateDirectory, "localhost.key");

const [cert, key] = await Promise.all([readFile(certPath), readFile(keyPath)])
  .catch((cause) => {
    throw new Error("Local HTTPS certificate unavailable. Run npm run certs:install.", { cause });
  });

const types = new Map([
  [".html", "text/html; charset=utf-8"],
  [".js", "text/javascript; charset=utf-8"],
  [".css", "text/css; charset=utf-8"],
  [".png", "image/png"],
  [".json", "application/json; charset=utf-8"],
]);

async function serveFile(request, response) {
  if (request.method !== "GET" && request.method !== "HEAD") {
    response.writeHead(405, { Allow: "GET, HEAD" }).end();
    return;
  }

  const pathname = request.url?.split("?")[0];
  const path = pathname === "/" ? "/index.html" : pathname;
  // The Mac test harness supplies this file separately from the product build.
  const testShortcuts = path === "/shortcuts.json";
  if (!path || (!testShortcuts &&
      !/^\/(?:index\.html|main\.js|styles\.css|assets\/(?:[a-z0-9-]+\/)*[a-z0-9-]+\.png)$/.test(path))) {
    response.writeHead(404).end();
    return;
  }

  try {
    const content = await readFile(join(testShortcuts ? "dist/local-test" : "dist/public", path));
    response.writeHead(200, {
      "Content-Type": types.get(extname(path)),
      "Content-Length": content.length,
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff",
    }).end(request.method === "HEAD" ? undefined : content);
  } catch (error) {
    if (error.code === "ENOENT") {
      response.writeHead(404).end();
      return;
    }
    console.error(error);
    response.writeHead(500).end();
  }
}

// Keep the add-in available over both loopback families without binding a LAN address.
await Promise.all(["127.0.0.1", "::1"].map((host) => new Promise((resolve, reject) => {
  const server = createServer({ cert, key }, serveFile);
  server.once("error", reject);
  server.listen(port, host, resolve);
})));
console.log("ABS XLSX Turbo is serving https://localhost:" + port);
