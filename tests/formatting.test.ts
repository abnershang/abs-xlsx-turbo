import assert from "node:assert/strict";
import test, { type TestContext } from "node:test";
import { executeFormatting } from "../src/formatting";

function officeHost(t: TestContext, { desktopZoom = true, platform = "Mac" } = {}) {
  let pending: (() => void)[] = [];
  const writes: { key: string | symbol; value: unknown }[] = [];

  function client<State extends object, Methods extends object>(
    state: State,
    methods: Methods,
    applyWrite?: (key: string | symbol, value: unknown) => void,
  ): State & Methods & { load: (properties: string) => State } {
    const loaded = new Set<string>();
    const proxy = new Proxy(state, {
      get(target, key) {
        if (key === "load") {
          return (properties: string) => {
            pending.push(() => {
              for (const property of properties.split(",")) {
                loaded.add(property);
              }
              loaded.add("isNullObject");
            });
            return proxy;
          };
        }
        if (Reflect.has(methods, key)) {
          return Reflect.get(methods, key);
        }
        assert.equal(loaded.has(String(key)), true, `Read ${String(key)} before loading and syncing`);
        return Reflect.get(target, key);
      },
      set(target, key, value: unknown) {
        pending.push(() => {
          writes.push({ key, value });
          if (applyWrite) {
            applyWrite(key, value);
          } else {
            Reflect.set(target, key, value);
          }
        });
        return true;
      },
    });
    // The fake returns the same SDK object from load and implements only the surface we use.
    return proxy as State & Methods & { load: (properties: string) => State };
  }

  const ranges: object[] = [];
  const worksheets = new Map<string, Map<string, object>>();
  let activeSelection = { id: "original-sheet", ranges };
  function range<State extends { address: string }, Methods extends object>(
    state: State,
    methods: Methods,
    applyWrite?: (key: string | symbol, value: unknown) => void,
    worksheetId = "original-sheet",
  ): object {
    const target = client(state, methods, applyWrite);
    const sheet = worksheets.get(worksheetId) ?? new Map<string, object>();
    sheet.set(state.address.slice(state.address.lastIndexOf("!") + 1), target);
    worksheets.set(worksheetId, sheet);
    return target;
  }

  const windowState = { name: "Original workbook", windowNumber: 1, zoom: 398 };
  const otherWindowState = { name: "Other workbook", windowNumber: 1, zoom: 135 };
  const windows = [client(windowState, {}), client(otherWindowState, {})];
  let activeWindowIndex = 0;
  const context = {
    workbook: {
      getSelectedRanges: t.mock.fn(() => {
        const items = [...activeSelection.ranges];
        const areas = {
          items,
          load(properties: string) {
            for (const range of items) {
              (range as { load: (keys: string) => void }).load(properties);
            }
            return areas;
          },
        };
        return { areas, worksheet: client({ id: activeSelection.id }, {}) };
      }),
      worksheets: {
        getItem: t.mock.fn((id: string) => ({
          getRange(address: string) {
            const target = worksheets.get(id)?.get(address);
            assert.ok(target, `Expected worksheet ${id} to have captured range ${address}`);
            return target;
          },
        })),
      },
      application: {
        get activeWindow() {
          return windows[activeWindowIndex]!;
        },
        windows: {
          load(properties: string) {
            windows.forEach((window) => window.load(properties));
            return { items: windows };
          },
        },
      },
    },
    sync: t.mock.fn(async () => {
      const batch = pending;
      pending = [];
      for (const operation of batch) operation();
    }),
  };
  const requirements = { isSetSupported: t.mock.fn(() => desktopZoom) };
  const run = t.mock.fn(async (action: (request: typeof context) => Promise<void>) => action(context));
  const office = { context: { platform, requirements }, PlatformType: { OfficeOnline: "OfficeOnline" } };
  for (const [key, value] of Object.entries({ Excel: { run }, Office: office })) {
    const before = Object.getOwnPropertyDescriptor(globalThis, key);
    Object.defineProperty(globalThis, key, { configurable: true, value });
    t.after(() => {
      if (before) {
        Object.defineProperty(globalThis, key, before);
      } else {
        Reflect.deleteProperty(globalThis, key);
      }
    });
  }

  return {
    client, range, ranges, context, writes, run, requirements, windowState, otherWindowState,
    selectOtherSheet: (otherRanges: object[]) => { activeSelection = { id: "other-sheet", ranges: otherRanges }; },
    selectOtherWindow: () => { activeWindowIndex = 1; },
  };
}

function deferredCommand() {
  let resolve!: () => void;
  const promise = new Promise<void>((complete) => { resolve = complete; });
  return { promise, resolve };
}

test("Fill advances every selected area and keeps the formula and its calculated value", async (t) => {
  const host = officeHost(t);
  const formula = { formulas: [["=1+2"]], values: [[3]], address: "Sheet1!A2" };
  const first = { pattern: null as string | null, color: "" };
  const second = { pattern: null, color: "#CCFFFF" };
  for (const [index, fill] of [first, second].entries()) {
    host.ranges.push(host.range({ ...formula, address: `Sheet1!A${index + 2}` }, {
      format: { fill: host.client(fill, {}) },
    }));
  }

  await executeFormatting("fill");
  assert.equal(host.context.workbook.getSelectedRanges.mock.callCount(), 1);
  assert.equal(first.color, "#FFFF99");
  assert.equal(second.color, "#C0C0C0");
  assert.deepEqual(host.writes.map(({ key }) => key), ["pattern", "color", "pattern", "color"]);
  assert.deepEqual(formula.formulas, [["=1+2"]]);
  assert.deepEqual(formula.values, [[3]]);
});

test("changes decimals cell by cell and broadcasts the next Number preset over a mixed range", async (t) => {
  const host = officeHost(t);
  const state = {
    address: "Sheet1!A2:B3",
    cellCount: 4,
    numberFormat: [["$#,##0.0_);($#,##0.0)", "0%"], ["0.00", "m/d/yyyy"]],
    formulas: [["=12*-2", "=1/4"], ["", ""]],
    values: [[-24, 0.25], [2.345, 45888]],
  };
  const untouched = structuredClone({ values: state.values, formulas: state.formulas });
  host.ranges.push(host.range(state, {}, (key, value) => {
    assert.equal(key, "numberFormat");
    const patch = value as (string | null)[][];
    const broadcast = patch.length === 1 && patch[0]?.length === 1;
    state.numberFormat = state.numberFormat.map((row, rowIndex) =>
      row.map((format, colIndex) => (broadcast ? patch[0]?.[0] : patch[rowIndex]?.[colIndex]) ?? format));
  }));

  await executeFormatting("decimalUp");
  assert.deepEqual(state.numberFormat, [["$#,##0.00_);($#,##0.00)", "0.0%"], ["0.000", "m/d/yyyy"]]);
  assert.equal((host.writes[0]?.value as (string | null)[][])[1]?.[1], null);
  await executeFormatting("decimalDown");
  assert.deepEqual(state.numberFormat, [["$#,##0.0_);($#,##0.0)", "0%"], ["0.00", "m/d/yyyy"]]);
  await executeFormatting("number");
  const grouped = "#,##0.0_);(#,##0.0)";
  assert.deepEqual(host.writes[2]?.value, [[grouped]]);
  assert.deepEqual(state.numberFormat, [[grouped, grouped], [grouped, grouped]]);
  state.numberFormat[1]![1] = "#,##0.0_);\\(#,##0.0\\)";
  await executeFormatting("number");
  const currency = "$#,##0.0_);($#,##0.0)";
  assert.deepEqual(state.numberFormat, [[currency, currency], [currency, currency]]);
  assert.deepEqual({ values: state.values, formulas: state.formulas }, untouched);
});

test("declines a full column before requesting any number-format matrix", async (t) => {
  const host = officeHost(t);
  host.ranges.push(host.range({ address: "Sheet1!A:A", cellCount: 1_048_576 }, {}));
  await assert.rejects(executeFormatting("decimalUp"), /Select 100,000 cells or fewer/);
  assert.equal(host.context.sync.mock.callCount(), 1);
  assert.deepEqual(host.writes, []);
});

test("alignment unmerges only a selection that exactly matches the merged range", async (t) => {
  const host = officeHost(t);
  const format = { horizontalAlignment: "General" };
  const unmerge = t.mock.fn();
  const getCell = t.mock.fn(() => ({
    getMergedAreasOrNullObject: () => host.client({ address: "Sheet1!A2:B2", isNullObject: false }, {}),
  }));
  for (const address of ["Sheet1!A2:B2", "Sheet1!A2:D3"]) {
    host.ranges.push(host.range({ address }, {
      format: host.client({ ...format }, {}),
      getCell,
      unmerge,
    }));
  }

  await executeFormatting("align");
  assert.deepEqual(getCell.mock.calls.map(({ arguments: args }) => args), [[0, 0], [0, 0]]);
  assert.equal(unmerge.mock.callCount(), 1);
  assert.deepEqual(host.writes, [
    { key: "horizontalAlignment", value: "CenterAcrossSelection" },
    { key: "horizontalAlignment", value: "CenterAcrossSelection" },
  ]);
});

test("queued Fill keeps the original worksheet selection and reads color after the preceding command", async (t) => {
  const host = officeHost(t);
  const originalFill = { pattern: "None", color: "" };
  const otherFill = { pattern: "None", color: "" };
  host.ranges.push(host.range({ address: "'More! Data'!A2" }, { format: { fill: host.client(originalFill, {}) } }));
  const otherRange = host.range(
    { address: "Sheet2!A2" }, { format: { fill: host.client(otherFill, {}) } }, undefined, "other-sheet",
  );
  const predecessor = deferredCommand();
  const command = executeFormatting("fill", predecessor.promise);
  await Promise.resolve();
  host.selectOtherSheet([otherRange]);
  originalFill.pattern = "Solid";
  originalFill.color = "#FFFF99";
  predecessor.resolve();

  await command;
  assert.equal(originalFill.color, "#CCFFFF");
  assert.equal(otherFill.color, "");
  assert.deepEqual(host.context.workbook.worksheets.getItem.mock.calls[0]?.arguments, ["original-sheet"]);
});

test("Zoom checks desktop support before accessing Excel", async (t) => {
  const host = officeHost(t, { desktopZoom: false });
  await assert.rejects(executeFormatting("zoomIn"), /supported version of desktop Excel/);
  assert.equal(host.run.mock.callCount(), 0);
  assert.deepEqual(host.requirements.isSetSupported.mock.calls[0]?.arguments, ["ExcelApiDesktop", "1.1"]);
});

test("Zoom hits the host window and clamps to the supported range", async (t) => {
  const host = officeHost(t);
  await executeFormatting("zoomIn");
  assert.equal(host.windowState.zoom, 400);
  await executeFormatting("zoomOut");
  assert.equal(host.windowState.zoom, 395);
  assert.equal(host.context.workbook.getSelectedRanges.mock.callCount(), 0);
});

test("queued Zoom writes to the original window even after changing the active window", async (t) => {
  const host = officeHost(t);
  const predecessor = deferredCommand();
  const command = executeFormatting("zoomOut", predecessor.promise);
  await Promise.resolve();
  host.selectOtherWindow();
  host.windowState.zoom = 100;
  predecessor.resolve();

  await command;
  assert.equal(host.windowState.zoom, 95);
  assert.equal(host.otherWindowState.zoom, 135);
});
