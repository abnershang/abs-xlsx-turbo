import {
  adjustDecimals,
  FONT_COLORS,
  nextAlignment,
  nextBorder,
  nextFillColor,
  nextNumberFormat,
  nextZoom,
  normalizeColor,
  normalizeNumberFormat,
} from "./formats";

export type FormatCommand =
  | "font"
  | "fill"
  | "border"
  | "number"
  | "align"
  | "decimalUp"
  | "decimalDown"
  | "zoomIn"
  | "zoomOut";

export function supportsDesktopZoom(): boolean {
  return Office.context.requirements.isSetSupported("ExcelApiDesktop", "1.1");
}

async function changeZoom(direction: 1 | -1, predecessor: Promise<void>): Promise<void> {
  if (!supportsDesktopZoom()) {
    throw new Error("Zoom commands require a supported version of desktop Excel.");
  }
  await Excel.run(async (context) => {
    const { application } = context.workbook;
    const activeWindow = application.activeWindow.load("name,windowNumber");
    await context.sync();
    const { name, windowNumber } = activeWindow;

    await predecessor;
    const windows = application.windows.load("name,windowNumber,zoom");
    await context.sync();
    const matches = windows.items.filter((item) => item.name === name && item.windowNumber === windowNumber);
    if (matches.length !== 1) {
      throw new Error("Excel could not find the original window for this zoom command.");
    }
    const window = matches[0]!;
    const zoom = nextZoom(window.zoom, direction);
    if (zoom !== window.zoom) {
      window.zoom = zoom;
      await context.sync();
    }
  });
}

function setBorder(border: Excel.RangeBorder, visible: boolean): void {
  border.style = visible ? "Continuous" : "None";
  if (visible) {
    border.weight = "Thin";
    border.color = "#000000";
  }
}

function localAddress(address: string): string {
  return address.slice(address.lastIndexOf("!") + 1);
}

export async function executeFormatting(
  command: FormatCommand,
  predecessor: Promise<void> = Promise.resolve(),
): Promise<void> {
  if (command === "zoomIn" || command === "zoomOut") {
    await changeZoom(command === "zoomIn" ? 1 : -1, predecessor);
    return;
  }

  await Excel.run(async (context) => {
    const readsNumberFormats = command === "number" || command === "decimalUp" || command === "decimalDown";
    const selection = context.workbook.getSelectedRanges();
    const selectedWorksheet = selection.worksheet.load("id");
    const areas = selection.areas.load(readsNumberFormats ? "address,cellCount" : "address");
    await context.sync();
    // Keep the target of this invocation even if the next command changes the selection.
    const worksheetId = selectedWorksheet.id;
    const addresses = areas.items.map((range) => localAddress(range.address));
    const selectedCells = readsNumberFormats ? areas.items.reduce((total, range) =>
      total + (range.cellCount < 0 ? Infinity : range.cellCount), 0) : 0;

    await predecessor;
    const worksheet = context.workbook.worksheets.getItem(worksheetId);
    const ranges = addresses.map((address) => worksheet.getRange(address));

    switch (command) {
      case "font": {
        const fonts = ranges.map((range) => range.format.font.load("color"));
        await context.sync();
        for (const font of fonts) {
          const index = FONT_COLORS.indexOf(normalizeColor(font.color) ?? "");
          font.color = FONT_COLORS[(index + 1) % FONT_COLORS.length]!;
        }
        break;
      }
      case "fill": {
        const fills = ranges.map((range) => range.format.fill.load("color,pattern"));
        await context.sync();
        for (const fill of fills) {
          const color = nextFillColor(fill.pattern, fill.color);
          if (color) {
            fill.pattern = "Solid";
            fill.color = color;
          } else {
            fill.clear();
          }
        }
        break;
      }
      case "border": {
        const borders = ranges.map(({ format: { borders } }) => ({
          top: borders.getItem("EdgeTop").load("style"),
          right: borders.getItem("EdgeRight").load("style"),
        }));
        await context.sync();
        for (const { top, right } of borders) {
          const next = nextBorder(Boolean(top.style && top.style !== "None"), Boolean(right.style && right.style !== "None"));
          setBorder(top, next.top);
          setBorder(right, next.right);
        }
        break;
      }
      case "number":
      case "decimalUp":
      case "decimalDown": {
        // Number-format reads return a string for every cell. Bound the total work
        // before queuing those reads, including the 5 MB payload limit on Excel web.
        const maximum = Office.context.platform === Office.PlatformType.OfficeOnline ? 4_000 : 100_000;
        if (selectedCells > maximum) {
          throw new Error(`Select ${maximum.toLocaleString()} cells or fewer for number and decimal formatting.`);
        }
        for (const range of ranges) {
          range.load("numberFormat");
        }
        await context.sync();
        const currentFormats = ranges.map((range) => {
          const formats: unknown[][] = range.numberFormat;
          if (!Array.isArray(formats)) {
            throw new Error("Excel could not read the selected number formats. Try a smaller selection.");
          }
          return formats;
        });
        for (const [index, range] of ranges.entries()) {
          const formats = currentFormats[index]!;
          if (command === "number") {
            const firstFormat = formats[0]?.[0];
            const first = typeof firstFormat === "string" ? normalizeNumberFormat(firstFormat) : undefined;
            const uniform = first !== undefined && formats.every((row) => row.every((format) =>
              typeof format === "string" && normalizeNumberFormat(format) === first));
            const next = nextNumberFormat(uniform ? first : undefined);
            // A one-cell number-format matrix broadcasts across the range.
            range.numberFormat = [[next]];
          } else {
            const step = command === "decimalUp" ? 1 : -1;
            const changes = formats.map((row) => row.map((format) => {
              const changed = typeof format === "string" ? adjustDecimals(format, step) : null;
              return changed === format ? null : changed;
            }));
            if (changes.some((row) => row.some((format) => format !== null))) {
              range.numberFormat = changes;
            }
          }
        }
        break;
      }
      case "align": {
        const alignments = ranges.map((range, index) => ({
          range,
          address: addresses[index],
          format: range.format.load("horizontalAlignment"),
          merged: range.getCell(0, 0).getMergedAreasOrNullObject().load("address"),
        }));
        await context.sync();
        for (const { range, address, format, merged } of alignments) {
          // Match the VBA behavior for a selected merged cell without unmerging adjacent cells.
          if (!merged.isNullObject && localAddress(merged.address) === address) {
            range.unmerge();
          }
          format.horizontalAlignment = nextAlignment(format.horizontalAlignment);
        }
        break;
      }
    }

    await context.sync();
  });
}
