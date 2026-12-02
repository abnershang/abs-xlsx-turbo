import assert from "node:assert/strict";
import { copyFile, lstat, mkdir, mkdtemp, readFile, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import test from "node:test";
import AdmZip from "adm-zip";
import { generateStartupWorkbook, startupWorkbookName } from "../scripts/local-startup.mjs";

const referencePath = "xl/webextensions/webextension.xml";
const testId = "3905b8ac-e187-4d33-bba9-4756dc9f3baf";

async function testCatalog(t) {
  const root = await mkdtemp(join(tmpdir(), "abs-local-startup-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const folders = { startupFolder: join(root, "Startup", "Excel"), wefFolder: join(root, "wef") };
  return {
    folders,
    async clone(name) {
      const checkout = join(root, name);
      await mkdir(join(checkout, "scripts"), { recursive: true });
      for (const path of [
        "manifest.json",
        "scripts/local-manifest.mjs",
        "scripts/make-local-test-manifest.mjs",
        "scripts/local-startup.mjs",
      ]) {
        await copyFile(new URL("../" + path, import.meta.url), join(checkout, path));
      }
      await symlink(fileURLToPath(new URL("../node_modules", import.meta.url)), join(checkout, "node_modules"), "dir");
      const { updateLocalManifest } = await import(pathToFileURL(join(checkout, "scripts/local-manifest.mjs")).href);
      const { updateLocalStartup } = await import(pathToFileURL(join(checkout, "scripts/local-startup.mjs")).href);
      return { checkout, updateLocalManifest, updateLocalStartup };
    },
  };
}

test("generates a reproducible macro-free startup workbook for the installed add-in", () => {
  const bytes = generateStartupWorkbook("2026.12.6");
  assert.deepEqual(generateStartupWorkbook("2026.12.6"), bytes);
  assert.throws(() => generateStartupWorkbook('2026.12.6"'), /three-part/);
  const zip = new AdmZip(bytes);
  assert.equal(zip.test(), true);
  assert.deepEqual(zip.getEntries().map(entry => entry.entryName).sort(), [
    "[Content_Types].xml",
    "_rels/.rels",
    "xl/_rels/workbook.xml.rels",
    "xl/webextensions/_rels/taskpanes.xml.rels",
    "xl/webextensions/taskpanes.xml",
    referencePath,
    "xl/workbook.xml",
    "xl/worksheets/sheet.xml",
  ]);
  const book = zip.readAsText("xl/workbook.xml");
  assert.match(book, /<x:bookViews><x:workbookView visibility="hidden"\/><\/x:bookViews>/);
  assert.doesNotMatch(book, /macroEnabled/);
  assert.match(zip.readAsText("xl/worksheets/sheet.xml"), /<x:sheetData\/>/);
  assert.match(zip.readAsText("xl/webextensions/taskpanes.xml"), /<wetp:taskpane [^>]*visibility="0"/);
  const reference = zip.readAsText(referencePath);
  assert.ok(reference.includes('<we:reference id="' + testId + '" version="2026.12.6.0" store="developer" storeType="Registry"/>'));
  assert.match(reference, /local test checkout: [a-f0-9]{64}/);
  assert.match(reference, /uri="{0858819E-0033-43BF-8937-05EC82904868}"/);
  assert.match(reference, /<we:backgroundApp state="1" runtimeId="Runtime\.Url"\/>/);
  for (const entry of zip.getEntries()) {
    assert.equal(entry.header.time.getTime(), new Date(2000, 0, 1).getTime());
  }
});

test("startup install requires the current WEF registration and upgrades its own workbook", async (t) => {
  const { folders, clone } = await testCatalog(t);
  const owner = await clone("owner");
  const file = join(folders.startupFolder, startupWorkbookName);
  await assert.rejects(owner.updateLocalStartup("add", folders), /Install the local add-in/);
  await assert.rejects(lstat(file), { code: "ENOENT" });

  const wef = await owner.updateLocalManifest("add", folders.wefFolder);
  assert.equal(await owner.updateLocalStartup("add", folders), file);
  const firstBytes = await readFile(file);
  const initial = await lstat(file);
  assert.equal(initial.mode & 0o777, 0o444);
  await owner.updateLocalStartup("add", folders);
  assert.equal(initial.ino, (await lstat(file)).ino);

  const manifestFile = join(owner.checkout, "manifest.json");
  const newerManifest = JSON.parse(await readFile(manifestFile, "utf8"));
  newerManifest.version = "2099.8.5";
  await writeFile(manifestFile, JSON.stringify(newerManifest));
  await assert.rejects(owner.updateLocalStartup("add", folders), /installed local manifest does not match/);
  assert.deepEqual(await readFile(file), firstBytes);
  await owner.updateLocalManifest("add", folders.wefFolder);

  await rm(join(owner.checkout, "dist"), { recursive: true });
  await owner.updateLocalStartup("add", folders);
  const upgraded = await lstat(file);
  assert.notEqual(upgraded.ino, initial.ino);
  assert.equal(upgraded.mode & 0o777, 0o444);
  assert.match(new AdmZip(await readFile(file)).readAsText(referencePath), /version="2099\.8\.5\.0"/);

  await rm(join(owner.checkout, "dist"), { recursive: true });
  assert.equal(await owner.updateLocalStartup("remove", folders), file);
  await assert.rejects(lstat(file), { code: "ENOENT" });
  assert.equal(await owner.updateLocalStartup("remove", folders), undefined);
  assert.match(await readFile(wef, "utf8"), /2099\.8\.5/);
});

test("startup install and cleanup preserve edited workbooks, other clones, and unrelated files", async (t) => {
  const { folders, clone } = await testCatalog(t);
  const owner = await clone("owner");
  const other = await clone("other");
  const wef = await owner.updateLocalManifest("add", folders.wefFolder);
  const entry = await owner.updateLocalStartup("add", folders);
  const untouchedWef = await readFile(wef);
  const unrelated = join(folders.startupFolder, "Book.xltx");
  await writeFile(unrelated, "user template");

  for (const action of ["add", "remove"]) {
    await assert.rejects(other.updateLocalStartup(action, folders), /foreign or has changed/);
  }
  const workbook = new AdmZip(await readFile(entry));
  workbook.updateFile("xl/worksheets/sheet.xml", Buffer.from("<worksheet>user edit</worksheet>"));
  const edited = workbook.toBuffer();
  await rm(entry);
  await writeFile(entry, edited);
  for (const action of ["add", "remove"]) {
    await assert.rejects(owner.updateLocalStartup(action, folders), /foreign or has changed/);
    assert.deepEqual(await readFile(entry), edited);
  }
  assert.deepEqual(await readFile(wef), untouchedWef);
  assert.equal(await readFile(unrelated, "utf8"), "user template");
});

test("startup setup rejects a colliding symlink and leaves its target alone", async (t) => {
  const { folders, clone } = await testCatalog(t);
  const owner = await clone("owner");
  await owner.updateLocalManifest("add", folders.wefFolder);
  await mkdir(folders.startupFolder, { recursive: true });
  const otherFile = join(folders.startupFolder, "another workbook.xlsx");
  await writeFile(otherFile, "other workbook");
  const entry = join(folders.startupFolder, startupWorkbookName);
  await symlink(otherFile, entry);

  for (const action of ["add", "remove"]) {
    await assert.rejects(owner.updateLocalStartup(action, folders), /foreign or has changed/);
  }
  assert.equal((await lstat(entry)).isSymbolicLink(), true);
  assert.equal(await readFile(otherFile, "utf8"), "other workbook");
});
