// Colours as RRGGBB (ECMA-376 Part 1): rgb, a legacy palette index, or a theme colour with a tint. A font with
// no colour, or auto, is null: the window text colour.
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { attr, isEl, kid, num } from "./xml.ts";

/** The default palette of ECMA-376 Part 1 18.8.27; 64 and 65 are the system foreground and background. */
const DEFAULT_PALETTE: readonly string[] = (
  "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF " +
  "800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF " +
  "000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 " +
  "3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333 " +
  "000000 FFFFFF"
).split(" ");
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
/** Excel's theme index order: the scheme's dk1 and lt1, and dk2 and lt2, swap places. */
export const THEME_ORDER: readonly string[] = [
  "lt1",
  "dk1",
  "lt2",
  "dk2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
];

export interface Palette {
  readonly indexed: readonly string[];
  /** By Excel's theme index. */
  readonly theme: readonly (string | null)[];
}

function hex6(value: string | undefined): string | null {
  if (value === undefined) return null;
  const v = value.trim().toUpperCase();
  if (/^[0-9A-F]{8}$/u.test(v)) return v.slice(2);
  return /^[0-9A-F]{6}$/u.test(v) ? v : null;
}

/** The theme's colour scheme, in Excel's index order. */
export function themeColors(t: XmlTokens): (string | null)[] {
  const elements = kid(t, t.root, "themeElements", A);
  const scheme = elements === undefined ? undefined : kid(t, elements, "clrScheme", A);
  if (scheme === undefined) return [];
  const byName = new Map<string, string | null>();
  for (const c of childElements(t, scheme)) {
    const value = childElements(t, c)[0];
    if (value === undefined) continue;
    const v = isEl(t, value, "sysClr", A) ? attr(t, value, "lastClr") : attr(t, value, "val");
    byName.set(localName(tagName(t, c)), hex6(v));
  }
  return THEME_ORDER.map((n) => byName.get(n) ?? null);
}

/** <colors><indexedColors> replaces the default palette when present. */
export function paletteOf(t: XmlTokens | null, theme: readonly (string | null)[]): Palette {
  const colors = t === null ? undefined : kid(t, t.root, "colors");
  const list = colors === undefined || t === null ? undefined : kid(t, colors, "indexedColors");
  if (list === undefined || t === null) return { indexed: DEFAULT_PALETTE, theme };
  const custom = childElements(t, list).map((c) => hex6(attr(t, c, "rgb")) ?? "000000");
  return { indexed: [...custom, ...DEFAULT_PALETTE.slice(custom.length)], theme };
}

function hls(rgb: string): [number, number, number] {
  const [r, g, b] = [0, 2, 4].map((k) => Number.parseInt(rgb.slice(k, k + 2), 16) / 255) as [
    number,
    number,
    number,
  ];
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, l, 0];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h =
    max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, l, s];
}

function channel(p: number, q: number, t: number): number {
  const x = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
  if (x < 1 / 6) return p + (q - p) * 6 * x;
  if (x < 1 / 2) return q;
  return x < 2 / 3 ? p + (q - p) * (2 / 3 - x) * 6 : p;
}

function rgbOf(h: number, l: number, s: number): string {
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const out =
    s === 0 ? [l, l, l] : [channel(p, q, h + 1 / 3), channel(p, q, h), channel(p, q, h - 1 / 3)];
  return out
    .map((c) =>
      Math.round(c * 255)
        .toString(16)
        .padStart(2, "0")
        .toUpperCase(),
    )
    .join("");
}

/** ECMA-376 Part 1 18.8.3 tint: a negative tint darkens the luminance by its share, a positive one lightens it. */
export function applyTint(rgb: string, tint: number): string {
  if (tint === 0) return rgb;
  const [h, l, s] = hls(rgb);
  const lum = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  return rgbOf(h, lum, s);
}

/** A colour element's RRGGBB, or null for auto or none. */
export function colorOf(t: XmlTokens, i: number | undefined, palette: Palette): string | null {
  if (i === undefined || attr(t, i, "auto") === "1" || attr(t, i, "auto") === "true") return null;
  const tint = num(attr(t, i, "tint")) ?? 0;
  const rgb = hex6(attr(t, i, "rgb"));
  if (rgb !== null) return applyTint(rgb, tint);
  const theme = num(attr(t, i, "theme"));
  if (theme !== null) {
    const base = palette.theme[theme] ?? null;
    return base === null ? null : applyTint(base, tint);
  }
  const indexed = num(attr(t, i, "indexed"));
  return indexed === null ? null : (palette.indexed[indexed] ?? null);
}

export const NAMED: readonly (readonly [string, string])[] = [
  ["black", "000000"],
  ["white", "FFFFFF"],
  ["red", "FF0000"],
  ["dark red", "C00000"],
  ["green", "00B050"],
  ["dark green", "006100"],
  ["blue", "0070C0"],
  ["dark blue", "002060"],
  ["yellow", "FFFF00"],
  ["dark yellow", "9C5700"],
  ["orange", "FFC000"],
  ["purple", "7030A0"],
  ["grey", "808080"],
  ["light grey", "D9D9D9"],
  ["light blue", "DDEBF7"],
  ["light green", "E2EFDA"],
  ["light red", "FFC7CE"],
  ["light yellow", "FFF2CC"],
];

/** The nearest of a few plain colour names, for labels only. */
export function colorName(rgb: string): string {
  const parts = (x: string): number[] =>
    [0, 2, 4].map((k) => Number.parseInt(x.slice(k, k + 2), 16));
  const [r, g, b] = parts(rgb);
  let best = NAMED[0]?.[0] ?? "";
  let distance = Number.POSITIVE_INFINITY;
  for (const [name, value] of NAMED) {
    const [x, y, z] = parts(value);
    const d = ((r ?? 0) - (x ?? 0)) ** 2 + ((g ?? 0) - (y ?? 0)) ** 2 + ((b ?? 0) - (z ?? 0)) ** 2;
    if (d < distance) [best, distance] = [name, d];
  }
  return best;
}
