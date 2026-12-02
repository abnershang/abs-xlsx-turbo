import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { setImmediate } from "node:timers/promises";
import { runInNewContext } from "node:vm";
import { build } from "esbuild";

const [{ outputFiles: [bundle] }, manifestText] = await Promise.all([
  build({ entryPoints: ["src/main.ts"], bundle: true, write: false, format: "iife" }),
  readFile(new URL("../manifest.json", import.meta.url), "utf8"),
]);
const manifest = JSON.parse(manifestText);

class PageElement {
  children = [];
  attributes = new Map();
  className = "";
  textContent = "";
  hidden = true;

  append(...children) { this.children.push(...children); }
  replaceChildren(fragment) { this.children = fragment.children; }
  setAttribute(name, value) { this.attributes.set(name, value); }
}

function createRuntime({ beforeCapture = async () => {} } = {}) {
  const shortcuts = new PageElement();
  const error = new PageElement();
  const version = new PageElement();
  const elements = new Map([["#shortcuts", shortcuts], ["#command-error", error], ["#version", version]]);
  const handlers = new Map();
  const trace = [];
  const writes = [];
  const writtenAddresses = [];
  const cells = new Map();
  const sheetId = "test-sheet-id";
  const worksheet = {
    id: sheetId,
    load() { return this; },
    getRange(address) {
      if (!cells.has(address)) {
        cells.set(address, {
          address: `Test!${address}`,
          format: { fill: {
            pattern: "None",
            currentColor: "",
            load() { return this; },
            clear() { this.pattern = "None"; this.color = ""; },
            get color() { return this.currentColor; },
            set color(value) {
              this.currentColor = value;
              writes.push(value);
              writtenAddresses.push(address);
            },
          } },
        });
      }
      return cells.get(address);
    },
  };
  let selectedAddress = "A2";
  let ready;
  let onVisibility;
  let currentBindings = {};
  let paneOpens = 0;
  let runs = 0;

  runInNewContext(bundle.text, {
    console,
    Error,
    document: {
      querySelector(selector) { return elements.get(selector); },
      createDocumentFragment() { return new PageElement(); },
      createElement() { return new PageElement(); },
      getElementById() { return null; },
    },
    location: { hash: "" },
    HTMLDetailsElement: class {},
    Office: {
      HostType: { Excel: "Excel" },
      PlatformType: { Mac: "Mac" },
      VisibilityMode: { taskpane: "Taskpane" },
      context: { requirements: { isSetSupported: () => true } },
      onReady(callback) { ready = callback; return Promise.resolve(); },
      actions: {
        associate(id, handler) { handlers.set(id, handler); },
        async getShortcuts() { return currentBindings; },
      },
      addin: {
        async showAsTaskpane() { paneOpens++; },
        async onVisibilityModeChanged(callback) { onVisibility = callback; },
      },
    },
    Excel: {
      async run(callback) {
        const run = ++runs;
        trace.push(`start ${run}`);
        let isFirstSync = true;
        try {
          await callback({
            workbook: {
              getSelectedRanges() {
                const range = worksheet.getRange(selectedAddress);
                trace.push(`capture ${run} ${selectedAddress}`);
                return { worksheet, areas: { items: [range], load() { return this; } } };
              },
              worksheets: {
                getItem(id) {
                  assert.equal(id, sheetId);
                  return worksheet;
                },
              },
            },
            async sync() {
              if (isFirstSync) {
                isFirstSync = false;
                await beforeCapture(run);
              }
            },
          });
        } finally {
          trace.push(`end ${run}`);
        }
      },
    },
  });

  return {
    error, version, handlers, trace, writes, writtenAddresses,
    get paneOpens() { return paneOpens; },
    async ready() { await ready({ host: "Excel", platform: "Mac" }); },
    setBindings(bindings) { currentBindings = bindings; },
    select(address) { selectedAddress = address; },
    showPane() { onVisibility({ visibilityMode: "Taskpane" }); },
    shortcut(label) {
      const row = shortcuts.children.find(({ children: [title] }) => title.textContent === label);
      assert.ok(row, `Expected ${label} in the shortcut list`);
      const value = row.children[1];
      return value.textContent || value.children.map((chip) => chip.textContent).join("+");
    },
  };
}

test("Fill ribbon and shortcut write successive colors even when invoked together", async () => {
  const gate = Promise.withResolvers();
  const runtime = createRuntime({ beforeCapture: (run) => run === 1 ? gate.promise : Promise.resolve() });
  let completed = 0;
  const ribbon = runtime.handlers.get("ribbonFill")({ completed: () => { completed++; } });
  const shortcut = runtime.handlers.get("fill")();

  await setImmediate();
  assert.deepEqual(runtime.trace, ["start 1", "capture 1 A2", "start 2", "capture 2 A2"]);
  assert.deepEqual(runtime.writes, []);
  assert.equal(completed, 0);
  gate.resolve();
  await Promise.all([ribbon, shortcut]);

  assert.deepEqual(runtime.trace, ["start 1", "capture 1 A2", "start 2", "capture 2 A2", "end 1", "end 2"]);
  assert.deepEqual(runtime.writes, ["#FFFF99", "#CCFFFF"]);
  assert.equal(completed, 1);
});

test("A queued command keeps the selection it received when invoked", async () => {
  const gate = Promise.withResolvers();
  const runtime = createRuntime({ beforeCapture: (run) => run === 1 ? gate.promise : Promise.resolve() });
  const ribbon = runtime.handlers.get("ribbonFill")({ completed() {} });
  runtime.select("B2");
  const shortcut = runtime.handlers.get("fill")();
  runtime.select("C2");

  await setImmediate();
  assert.deepEqual(runtime.trace, ["start 1", "capture 1 A2", "start 2", "capture 2 B2"]);
  assert.deepEqual(runtime.writes, []);
  gate.resolve();
  await Promise.all([ribbon, shortcut]);

  assert.deepEqual(runtime.writtenAddresses, ["A2", "B2"]);
  assert.deepEqual(runtime.writes, ["#FFFF99", "#FFFF99"]);
});

test("A failed ribbon action completes once and the following shortcut still runs", async () => {
  const gate = Promise.withResolvers();
  const runtime = createRuntime({
    async beforeCapture(run) {
      if (run === 1) throw new Error("The selection is protected.");
      await gate.promise;
    },
  });
  let completed = 0;
  const ribbon = runtime.handlers.get("ribbonFill")({ completed: () => { completed++; } });
  const shortcut = runtime.handlers.get("fill")();
  await ribbon;
  assert.equal(completed, 1);
  assert.equal(runtime.error.hidden, false);
  assert.match(runtime.error.textContent, /Fill.*protected/);
  assert.equal(runtime.paneOpens, 1);
  assert.deepEqual(runtime.writes, []);

  gate.resolve();
  await shortcut;
  assert.equal(completed, 1);
  assert.equal(runtime.error.hidden, true);
  assert.deepEqual(runtime.writes, ["#FFFF99"]);
});

test("Home opens the shortcut pane without altering any cells", async () => {
  const runtime = createRuntime();
  let completions = 0;
  await runtime.handlers.get("openAbsHome")({ completed: () => { completions++; } });
  assert.equal(completions, 1);
  assert.equal(runtime.paneOpens, 1);
  assert.deepEqual(runtime.writes, []);
});

test("About shows manifest defaults and refreshes Excel's resolved bindings", async () => {
  const runtime = createRuntime();
  const extension = manifest.extensions[0];
  const about = extension.runtimes[0].actions.find(({ id }) => id === "about");
  const aboutButton = extension.ribbons[0].tabs[0].groups
    .flatMap(({ controls }) => controls).find(({ actionId }) => actionId === "about");
  assert.equal(about.type, "openPage");
  assert.equal(aboutButton.label, "About");
  assert.equal(runtime.version.textContent, `Version ${manifest.version}`);
  const { shortcuts } = extension.keyboardShortcuts[0];
  const fillKeys = shortcuts.find(({ actionId }) => actionId === "fill").key;
  assert.equal(runtime.shortcut("Fill"), fillKeys.default);
  await runtime.ready();
  assert.equal(runtime.shortcut("Fill"), fillKeys.mac.replaceAll("Alt", "Option"));

  runtime.setBindings({ fill: "Ctrl+Alt+Shift+Y", zoomOut: null });
  runtime.showPane();
  await setImmediate();
  assert.equal(runtime.shortcut("Fill"), "Ctrl+Option+Shift+Y");
  assert.equal(runtime.shortcut("Zoom Out"), "Unassigned");

  runtime.setBindings({ zoomOut: "Ctrl+Alt+Shift+U" });
  runtime.showPane();
  await setImmediate();
  assert.equal(runtime.shortcut("Fill"), fillKeys.mac.replaceAll("Alt", "Option"));
  assert.equal(runtime.shortcut("Zoom Out"), "Ctrl+Option+Shift+U");
});
