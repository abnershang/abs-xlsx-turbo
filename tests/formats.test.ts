import assert from "node:assert/strict";
import test from "node:test";
import {
  adjustDecimals,
  FILL_COLORS,
  FONT_COLORS,
  nextAlignment,
  nextBorder,
  nextFillColor,
  nextNumberFormat,
  nextZoom,
  normalizeColor,
} from "../src/formats";

test("uses the standard Excel palette colors for the VBA fill and font cycles", () => {
  assert.deepEqual(FILL_COLORS, [null, "#FFFF99", "#CCFFFF", "#C0C0C0"]);
  assert.deepEqual(FONT_COLORS, ["#0000FF", "#008000", "#FF0000", "#000000"]);
  assert.equal(normalizeColor("ccffff"), "#CCFFFF");
  assert.equal(nextFillColor("None", null), "#FFFF99");
  assert.equal(nextFillColor(null, ""), "#FFFF99");
  assert.equal(nextFillColor(null, "#FFFF99"), "#CCFFFF");
  assert.equal(nextFillColor(null, "#FFFFFF"), null);
  assert.equal(nextFillColor("Solid", "#FFFF99"), "#CCFFFF");
  assert.equal(nextFillColor("Solid", "#CCFFFF"), "#C0C0C0");
  assert.equal(nextFillColor("Solid", "#C0C0C0"), null);
  assert.equal(nextFillColor("Solid", "#FFFFFF"), null);
  assert.equal(nextFillColor("Solid", null), null);
});

test("cycles the outside top and right border independently of other edges", () => {
  let border = { top: false, right: false };
  for (const expected of [
    { top: true, right: false },
    { top: false, right: true },
    { top: true, right: true },
    { top: false, right: false },
  ]) {
    border = nextBorder(border.top, border.right);
    assert.deepEqual(border, expected);
  }
});

test("cycles general, center across selection, left and right alignment", () => {
  let alignment = "General";
  for (const expected of ["CenterAcrossSelection", "Left", "Right", "General"]) {
    alignment = nextAlignment(alignment);
    assert.equal(alignment, expected);
  }
});

test("cycles the legacy grouped, currency, percentage and multiple formats", () => {
  let format: string | undefined;
  for (const expected of [
    "#,##0.0_);(#,##0.0)",
    "$#,##0.0_);($#,##0.0)",
    "#0.0%_);(#0.0%)",
    '#0.0"x"',
    "#,##0.0_);(#,##0.0)",
  ]) {
    format = nextNumberFormat(format);
    assert.equal(format, expected);
  }
  assert.equal(nextNumberFormat("#0.0x"), "#,##0.0_);(#,##0.0)");
  assert.equal(nextNumberFormat("#,##0.0_);\\(#,##0.0\\)"), "$#,##0.0_);($#,##0.0)");
  assert.equal(nextNumberFormat('\\$#,##0.0_);\\("$"#,##0.0\\)'), "#0.0%_);(#0.0%)");
});

test("changes one decimal per numeric section while preserving currency and negative formats", () => {
  for (const [before, after] of [
    ["$#,##0.0_);($#,##0.0)", "$#,##0.00_);($#,##0.00)"],
    ["#0%_);(#0%)", "#0.0%_);(#0.0%)"],
    ['#0"x"', '#0.0"x"'],
    ['[Blue]0"; unit";[Red](0);0;@', '[Blue]0.0"; unit";[Red](0.0);0.0;@'],
    ["[$€-2] #,##0.00", "[$€-2] #,##0.000"],
    ["0,,", "0.0,,"],
    ["0.00E+00", "0.000E+00"],
  ] as const) {
    assert.equal(adjustDecimals(before, 1), after);
    assert.equal(adjustDecimals(after, -1), before);
  }
  assert.equal(adjustDecimals("General", 1), "0.0");
  assert.equal(adjustDecimals("0.0", -1), "0");
  assert.equal(adjustDecimals("0", -1), "0");
});

test("leaves date, time, fraction and text formats in place", () => {
  for (const format of ["m/d/yyyy", "h:mm:ss.00", "[h]:mm:ss", "# ??/??", "0 ?/8", "@"]) {
    assert.equal(adjustDecimals(format, 1), format);
    assert.equal(adjustDecimals(format, -1), format);
  }
});

test("changes zoom by five percentage points with Excel's minimum and maximum", () => {
  assert.equal(nextZoom(100, 1), 105);
  assert.equal(nextZoom(105, -1), 100);
  assert.equal(nextZoom(398, 1), 400);
  assert.equal(nextZoom(12, -1), 10);
});
