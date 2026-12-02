import { cp, mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { join, posix } from "node:path";
import AdmZip from "adm-zip";
import { build } from "esbuild";

const publicDirectory = "dist/public";
await rm(publicDirectory, { recursive: true, force: true });
await mkdir(publicDirectory, { recursive: true });

const manifestBytes = await readFile("manifest.json");
const manifest = JSON.parse(manifestBytes);
const archive = new AdmZip();
const stableZipDate = new Date(2000, 0, 1);
archive.addFile("manifest.json", manifestBytes);
for (const path of [manifest.icons.color, manifest.icons.outline]) {
  if (!path || path.startsWith("/") || path.includes("\\") ||
      path !== posix.normalize(path) || path === ".." || path.startsWith("../")) {
    throw new Error("Invalid package icon path: " + path);
  }
  archive.addFile(path, await readFile(path));
}
for (const entry of archive.getEntries()) {
  entry.header.time = stableZipDate;
}

await Promise.all([
  build({
    entryPoints: ["src/main.ts"],
    outfile: join(publicDirectory, "main.js"),
    bundle: true,
    target: ["safari16.4", "chrome109"],
    minify: true,
  }),
  cp("index.html", join(publicDirectory, "index.html")),
  cp("src/styles.css", join(publicDirectory, "styles.css")),
  cp("assets", join(publicDirectory, "assets"), { recursive: true }),
]);

const packagePath = "dist/abs-xlsx-turbo.zip";
await writeFile(packagePath, archive.toBuffer());
console.log("Built " + publicDirectory + " and " + packagePath);
