import assert from "node:assert/strict";
import { copyFile, link, lstat, mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import test from "node:test";

async function testCatalog(t) {
  const root = await mkdtemp(join(tmpdir(), "abs-local-manifest-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  return {
    folder: join(root, "wef"),
    async clone(name) {
      const checkout = join(root, name);
      const scripts = join(checkout, "scripts");
      await mkdir(scripts, { recursive: true });
      for (const path of ["manifest.json", "scripts/local-manifest.mjs", "scripts/make-local-test-manifest.mjs"]) {
        await copyFile(new URL("../" + path, import.meta.url), join(checkout, path));
      }
      const { updateLocalManifest } = await import(pathToFileURL(join(scripts, "local-manifest.mjs")).href);
      return { checkout, updateLocalManifest };
    },
  };
}

test("the owning checkout can refresh and remove its registration after cleaning dist", async (t) => {
  const { clone, folder } = await testCatalog(t);
  const owner = await clone("owner");
  const target = await owner.updateLocalManifest("add", folder);
  const generated = join(owner.checkout, "dist/local-test/manifest.xml");
  const originalInode = (await lstat(target)).ino;
  assert.equal((await lstat(generated)).ino, originalInode);

  await owner.updateLocalManifest("add", folder);
  assert.equal((await lstat(target)).ino, originalInode);

  await rm(join(owner.checkout, "dist"), { recursive: true });
  await owner.updateLocalManifest("add", folder);
  assert.notEqual((await lstat(target)).ino, originalInode);
  assert.equal((await lstat(target)).ino, (await lstat(generated)).ino);

  await rm(join(owner.checkout, "dist"), { recursive: true });
  await owner.updateLocalManifest("remove", folder);
  await assert.rejects(lstat(target), { code: "ENOENT" });
  assert.equal(await owner.updateLocalManifest("remove", folder), undefined);
});

test("a clone cannot replace or remove another checkout's local manifest", async (t) => {
  const { clone, folder } = await testCatalog(t);
  const owner = await clone("owner");
  const other = await clone("other");
  const target = await owner.updateLocalManifest("add", folder);
  const unrelated = join(folder, "another-add-in.xml");
  const expected = await readFile(target, "utf8");
  await writeFile(unrelated, "another add-in");
  await rm(join(owner.checkout, "dist"), { recursive: true });

  for (const action of ["add", "remove"]) {
    await assert.rejects(other.updateLocalManifest(action, folder), /different file already owns/);
    assert.equal(await readFile(target, "utf8"), expected);
  }
  await owner.updateLocalManifest("remove", folder);
  assert.equal(await readFile(unrelated, "utf8"), "another add-in");
});

test("an upgrade gives Excel a new shortcut URL and preserves the installed add-in ID", async (t) => {
  const { clone, folder } = await testCatalog(t);
  const owner = await clone("owner");
  const manifestFile = join(owner.checkout, "manifest.json");
  const manifest = JSON.parse(await readFile(manifestFile, "utf8"));
  for (const version of ["1.0.0", "1.0.1"]) {
    await writeFile(manifestFile, JSON.stringify({ ...manifest, version }));
    const xml = await readFile(await owner.updateLocalManifest("add", folder), "utf8");
    assert.ok(xml.includes("<Id>3905b8ac-e187-4d33-bba9-4756dc9f3baf</Id>"));
    assert.ok(xml.includes(`<Version>${version}.0</Version>`));
    const url = new URL(xml.match(/<ExtendedOverrides Url="([^"]+)"/)[1]);
    assert.equal(url.pathname, "/shortcuts.json");
    assert.equal(url.searchParams.get("v"), version);
  }
});

test("generates separate Home and ABS ribbon extension points in the same runtime", async (t) => {
  const { clone, folder } = await testCatalog(t);
  const owner = await clone("owner");
  const xml = await readFile(await owner.updateLocalManifest("add", folder), "utf8");
  const surfaces = Array.from(
    xml.matchAll(/<ExtensionPoint xsi:type="PrimaryCommandSurface">\s*([\s\S]*?)<\/ExtensionPoint>/g),
    ([, body]) => body,
  );
  assert.equal(surfaces.length, 2);
  const custom = surfaces.find(body => body.startsWith('<CustomTab id="absTab">'));
  const home = surfaces.find(body => body.startsWith('<OfficeTab id="TabHome">'));
  assert.ok(custom && home);
  assert.doesNotMatch(custom, /<OfficeTab/);
  assert.doesNotMatch(home, /<CustomTab/);
  assert.match(custom, /<FunctionName>ribbonFill<\/FunctionName>/);
  assert.match(home, /<Group id="absHome">/);
  assert.match(home, /<Control xsi:type="Button" id="ABS\.Home\.Open">/);
  assert.match(home, /<Title resid="ABS\.Home\.Open\.Title"\/>/);

  const showPane = /<Action xsi:type="ShowTaskpane"><SourceLocation resid="Runtime\.Url"\/><\/Action>/;
  assert.match(custom, showPane);
  assert.match(home, /<Action xsi:type="ExecuteFunction"><FunctionName>openAbsHome<\/FunctionName><\/Action>/);
  assert.equal((xml.match(/<Runtime resid="Runtime\.Url" lifetime="long"\/>/g) ?? []).length, 1);
  assert.match(xml, /<bt:String id="ABS\.Home\.Open\.Title" DefaultValue="Open ABS XLSX Turbo"\/>/);
  assert.doesNotMatch(xml, /<TaskpaneId>/i);
});

test("an earlier unmarked hard link is migrated only by its originating checkout", async (t) => {
  const { clone, folder } = await testCatalog(t);
  const owner = await clone("owner");
  const other = await clone("other");
  const generatedFolder = join(owner.checkout, "dist/local-test");
  await mkdir(generatedFolder, { recursive: true });
  await mkdir(folder);
  const generated = join(generatedFolder, "manifest.xml");
  const target = join(folder, "3905b8ac-e187-4d33-bba9-4756dc9f3baf.abs-local-test.xml");
  await writeFile(generated, "<legacy manifest/>");
  await link(generated, target);

  await assert.rejects(other.updateLocalManifest("add", folder), /different file already owns/);
  assert.equal(await readFile(target, "utf8"), "<legacy manifest/>");

  await owner.updateLocalManifest("add", folder);
  assert.match(await readFile(target, "utf8"), /local test checkout: [a-f0-9]{64}/);
  assert.equal((await lstat(target)).ino, (await lstat(generated)).ino);
});
