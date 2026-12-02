// RGB equivalents of the legacy VBA ColorIndex values in Excel's standard palette.
export const FONT_COLORS: readonly string[] = ["#0000FF", "#008000", "#FF0000", "#000000"];
export const FILL_COLORS: readonly (string | null)[] = [null, "#FFFF99", "#CCFFFF", "#C0C0C0"];

const NUMBER_FORMATS = [
  "#,##0.0_);(#,##0.0)",
  "$#,##0.0_);($#,##0.0)",
  "#0.0%_);(#0.0%)",
  '#0.0"x"',
];

export function normalizeColor(color: string | null): string | null {
  if (!color) {
    return null;
  }
  return `#${color.replace(/^#/, "").toUpperCase()}`;
}

export function nextFillColor(pattern: string | null, current: string | null): string | null {
  // Excel for Mac can report a blank cell as an empty color and a null pattern.
  if (pattern === "None" || (pattern === null && !current)) {
    return FILL_COLORS[1]!;
  }
  const color = normalizeColor(current);
  if (!color) {
    return null;
  }
  const index = FILL_COLORS.indexOf(color);
  return index < 0 ? null : FILL_COLORS[(index + 1) % FILL_COLORS.length]!;
}

export function normalizeNumberFormat(format: string): string {
  // Excel can quote or escape punctuation in the saved format.
  return format.replace(/\\([()$])|"([()$])"/g, "$1$2").replace(/(?:\\x|"x"|x)$/i, '"x"');
}

export function nextNumberFormat(current: string | undefined): string {
  const index = NUMBER_FORMATS.indexOf(current === undefined ? "" : normalizeNumberFormat(current));
  return NUMBER_FORMATS[(index + 1) % NUMBER_FORMATS.length]!;
}

export function nextBorder(
  top: boolean,
  right: boolean,
): { top: boolean; right: boolean } {
  return { top: !top, right: top !== right };
}

export function nextAlignment(
  current: string | null,
): "General" | "CenterAcrossSelection" | "Left" | "Right" {
  switch (current) {
    case "General":
      return "CenterAcrossSelection";
    case "CenterAcrossSelection":
      return "Left";
    case "Left":
      return "Right";
    default:
      return "General";
  }
}

export function nextZoom(current: number, direction: 1 | -1): number {
  return Math.max(10, Math.min(400, current + 5 * direction));
}

function adjustNumericSection(section: string, mask: string, direction: 1 | -1): string {
  if (mask.trim().toLowerCase() === "general") {
    return direction === 1 ? section.replace(/general/i, "0.0") : section;
  }

  // Date, time, fraction and text sections don't have an ordinary decimal mantissa.
  if (/[ymdhs@]|[0#?]\s*\/\s*[0#?1-9]/i.test(mask)) {
    return section;
  }

  const match = /[0#?][0#?,]*(?:\.[0#?]+)?|\.[0#?]+/.exec(mask);
  if (!match) {
    return section;
  }

  const token = match[0];
  const dot = token.indexOf(".");
  const decimalPlaces = dot < 0 ? 0 : token.length - dot - 1;
  if (direction === 1 && decimalPlaces === 30) {
    return section;
  }

  let nextToken = token;
  if (direction === 1 && dot < 0) {
    nextToken = token.replace(/,*$/, (scalingCommas) => `.0${scalingCommas}`);
  } else if (direction === 1) {
    nextToken = token.slice(0, dot + 1) + "0" + token.slice(dot + 1);
  } else if (decimalPlaces === 1) {
    nextToken = token.slice(0, dot) || "0";
  } else if (decimalPlaces > 1) {
    nextToken = token.slice(0, -1);
  }

  return section.slice(0, match.index) + nextToken + section.slice(match.index + token.length);
}

export function adjustDecimals(format: string, direction: 1 | -1): string {
  // Preserve literal separators, currency/condition tags, escapes and padding.
  const mask = format.replace(/"(?:[^"]|"")*"|[\\_*].|\[[^\]]*\]/g, (token) =>
    /^\[[hms]+\]$/i.test(token) ? token : " ".repeat(token.length));
  let start = 0;
  return mask.split(";").map((section) => {
    const end = start + section.length;
    const adjusted = adjustNumericSection(format.slice(start, end), section, direction);
    start = end + 1;
    return adjusted;
  }).join(";");
}
