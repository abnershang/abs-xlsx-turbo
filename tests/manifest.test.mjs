import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";

const root = new URL("../", import.meta.url);
const manifest = JSON.parse(readFileSync(new URL("manifest.json", root), "utf8"));
const [extension] = manifest.extensions;
const [runtime] = extension.runtimes;
const [tab] = extension.ribbons[0].tabs;
const controls = tab.groups.flatMap(({ controls }) => controls);
const shortcuts = extension.keyboardShortcuts.flatMap(({ shortcuts }) => shortcuts);
const actions = new Map(runtime.actions.map((action) => [action.id, action]));
const ribbonAction = (id) => "ribbon" + id[0].toUpperCase() + id.slice(1);

test("the workbook ribbon and shortcuts target the same shared runtime", () => {
  assert.deepEqual(extension.requirements.scopes, ["workbook"]);
  assert.equal(extension.runtimes.length, 1);
  assert.equal(runtime.lifetime, "long");
  assert.equal(tab.label, "ABS");
  assert.equal(actions.size, runtime.actions.length);

  const about = controls.find((control) => control.actionId === "about");
  assert.ok(about);
  assert.equal(actions.get(about.actionId)?.type, "openPage");
  assert.deepEqual(
    controls.filter((control) => control !== about).map((control) => control.actionId).sort(),
    shortcuts.map(({ actionId }) => ribbonAction(actionId)).sort(),
  );
  assert.equal(shortcuts.length, 9);

  for (const { key, actionId } of shortcuts) {
    const action = actions.get(actionId);
    assert.equal(action?.type, "executeFunction");
    assert.ok(action.displayName);
    assert.match(key.default, /^(?:[a-z]+\+)+[a-z0-9]$/i);
    assert.match(key.mac, /^(?:[a-z]+\+)+[a-z0-9]$/i);
  }

  for (const control of controls.filter((control) => control !== about)) {
    assert.equal(actions.get(control.actionId)?.type, "executeFunction");
  }
  assert.equal(new Set(shortcuts.map(({ key }) => key.mac)).size, shortcuts.length);
});

test("Mac shortcuts use Control and Shift with the expected keys and tooltips", () => {
  assert.deepEqual(Object.fromEntries(shortcuts.map(({ actionId, key }) => [actionId, key])), {
    font: { default: "Ctrl+Shift+C", mac: "Ctrl+Shift+T" },
    fill: { default: "Ctrl+Shift+V", mac: "Ctrl+Shift+V" },
    border: { default: "Ctrl+Shift+B", mac: "Ctrl+Shift+R" },
    number: { default: "Ctrl+Shift+N", mac: "Ctrl+Shift+N", web: "Ctrl+Alt+Shift+N" },
    align: { default: "Ctrl+Shift+M", mac: "Ctrl+Shift+M" },
    decimalUp: { default: "Ctrl+Alt+Shift+9", mac: "Ctrl+Shift+9" },
    decimalDown: { default: "Ctrl+Alt+Shift+0", mac: "Ctrl+Shift+0" },
    zoomIn: { default: "Ctrl+Shift+K", mac: "Ctrl+Shift+K" },
    zoomOut: { default: "Ctrl+Shift+L", mac: "Ctrl+Shift+L" },
  });
  for (const { actionId, key } of shortcuts) {
    const control = controls.find((control) => control.actionId === ribbonAction(actionId));
    const macKeys = key.mac.replace("Ctrl", "Control");
    assert.ok(control?.supertip.description.endsWith(macKeys + "."), actionId);
  }
});

function assertSquarePng(relativePath, size) {
  const png = readFileSync(new URL(relativePath, root));
  assert.equal(png.subarray(0, 8).toString("hex"), "89504e470d0a1a0a", relativePath);
  assert.equal(png.readUInt32BE(16), size, relativePath);
  assert.equal(png.readUInt32BE(20), size, relativePath);
}

test("the app package and ribbon reference real PNGs at Microsoft's required sizes", () => {
  assertSquarePng(manifest.icons.color, 192);
  assertSquarePng(manifest.icons.outline, 32);

  const page = new URL(runtime.code.page);
  for (const { icons } of [...tab.groups, ...controls]) {
    assert.deepEqual(icons.map(({ size }) => size), [16, 32, 80]);
    for (const { size, url } of icons) {
      const icon = new URL(url);
      assert.equal(icon.origin, page.origin);
      assertSquarePng(icon.pathname.slice(1), size);
    }
  }
});
