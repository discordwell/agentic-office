// The colours of a chart's series, past those the theme's six accents tell apart. Excel and PowerPoint draw the accents
// again, each round darker or lighter (the variations of their colour style 10, "Colorful": lumMod and lumOff,
// ECMA-376 Part 1). In some themes a shade comes out as another accent, as accent4 at 60% does as accent1 in Office's
// own of 2023, so each new series takes the first shade a person tells from every colour the chart draws, and from what
// is under it.
import { applyMods } from "../pml/color.ts";

/** A theme's accent, 1 to 6, at a share of its luminance and that much lighter, in thousandths of a percent. */
export interface Shade {
  readonly accent: number;
  readonly mod: number;
  readonly off: number;
}
/** What the colours of a chart are seen in and on. */
export interface Ground {
  /** A theme colour by its name, as RRGGBB; null where the file has none. */
  readonly colour: (slot: string) => string | null;
  /** The colour under the chart, as RRGGBB. */
  readonly under: string;
  /** How much lighter each accent is drawn as it is, on a dark slide; absent: not. */
  readonly lighter?: readonly number[];
}

const WHOLE = 100_000;
const ROUNDS: readonly (readonly [mod: number, off: number])[] = [
  [WHOLE, 0],
  [60_000, 0],
  [80_000, 20_000],
  [80_000, 0],
  [60_000, 40_000],
  [50_000, 0],
  [70_000, 30_000],
  [70_000, 0],
  [50_000, 50_000],
];
/** How many colours there are to choose from. */
export const SHADES: number = ROUNDS.length * 6;

/** The nth colour in that order, from 0: the accents as they are, then each round of their shades. */
export function shadeAt(n: number, lighter?: readonly number[]): Shade {
  const [k, round] = [n % 6, Math.floor(n / 6) % ROUNDS.length];
  const more = lighter?.[k] ?? 0;
  const [mod, off] = round === 0 && more > 0 ? [WHOLE - more, more] : (ROUNDS[round] ?? [WHOLE, 0]);
  return { accent: k + 1, mod, off };
}
/** A shade's transforms as DrawingML in prefix `a`; "" for the accent as it is. */
export const shadeMods = (s: Shade, a: string): string =>
  `${s.mod === WHOLE ? "" : `<${a}lumMod val="${s.mod}"/>`}${s.off === 0 ? "" : `<${a}lumOff val="${s.off}"/>`}`;
/** The shade of a colour, as RRGGBB. */
export const shaded = (hex: string, s: Shade): string => applyMods(hex, [`lumMod=${s.mod}`, `lumOff=${s.off}`]);

/** The RRGGBB a colour element draws on the ground, its transforms applied; null where it names none there. */
export function hexOf(xml: string, g: Ground): string | null {
  const m = /<(?:[\w.-]+:)?(?:(schemeClr|srgbClr)\s[^>]*?\bval|sysClr\s[^>]*?\blastClr)="([^"]*)"[^>]*>/u.exec(xml);
  if (m === null) return null;
  const base = m[1] === "schemeClr" ? g.colour(m[2] ?? "") : (m[2] ?? "").toUpperCase();
  if (base === null || !/^[0-9A-F]{6}$/u.test(base)) return null;
  const mods = [...xml.slice(m.index + m[0].length).matchAll(/<(?:[\w.-]+:)?(\w+)\s+val="(-?\d+)"/gu)];
  return applyMods(base, mods.map((x) => `${x[1] ?? ""}=${x[2] ?? ""}`));
}

/** A colour's CIE L*a*b* values (D65), in which a distance is about how far apart two colours look. */
function lab(hex: string): readonly [number, number, number] {
  const [r = 0, g = 0, b = 0] = [0, 2, 4].map((k) => {
    const v = Number.parseInt(hex.slice(k, k + 2), 16) / 255;
    return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  });
  const f = (v: number): number => (v > 0.008856 ? Math.cbrt(v) : 7.787 * v + 16 / 116);
  const [x, y, z] = [
    f((0.4124 * r + 0.3576 * g + 0.1805 * b) / 0.95047),
    f(0.2126 * r + 0.7152 * g + 0.0722 * b),
    f((0.0193 * r + 0.1192 * g + 0.9505 * b) / 1.08883),
  ];
  return [116 * y - 16, 500 * (x - y), 200 * (y - z)];
}
/** How far apart two colours look: under 3 the same at a glance, over 15 two colours of a legend. */
export function apart(a: string, b: string): number {
  const [p, q] = [lab(a), lab(b)];
  return Math.hypot(p[0] - q[0], p[1] - q[1], p[2] - q[2]);
}

/** The least two colours of a legend stand apart, and the least two of the theme's own accents do. */
const TOLD = 15;
const OWN = 5;
/** Whether a colour shows on the one under it: lighter or darker by a fifth of the way from black to white. */
const shows = (hex: string, under: string): boolean => Math.abs(lab(hex)[0] - lab(under)[0]) >= 20;

/**
 * The place of the first of `colours` a new series takes: free, told from every colour in `used`, and, past the accents
 * as they are, seen on `under`. Where none is left, the one that stands farthest from those used.
 */
export function pickColour(
  colours: readonly (string | null)[],
  free: (k: number) => boolean,
  used: readonly string[],
  under: string,
): number {
  let best = { k: -1, d: -1 };
  for (const [k, c] of colours.entries()) {
    if (c === null || !free(k)) continue;
    if (k >= 6 && !shows(c, under)) continue;
    const d = Math.min(...used.map((u) => apart(c, u)), Number.MAX_VALUE);
    if (d >= (k < 6 ? OWN : TOLD)) return k;
    if (d > best.d) best = { k, d };
  }
  return best.k;
}

/** A series' colour: a shade of an accent, or a colour element of its own in prefix a:. */
export type SeriesInk = Shade | string;

/**
 * The colours of a new chart's first `n` series, or slices, on `g`: those `own` gives by place, and for the rest the
 * first shades told from them and from each other.
 */
export function shadesFor(n: number, g: Ground, own: readonly (string | null)[] = []): SeriesInk[] {
  const drawn = Array.from({ length: SHADES }, (_, k) => {
    const s = shadeAt(k, g.lighter);
    const base = g.colour(`accent${s.accent}`);
    return base === null ? null : shaded(base, s);
  });
  const used = own.slice(0, n).flatMap((c) => (c === null ? [] : (hexOf(c, g) ?? [])));
  const taken = new Set<number>();
  return Array.from({ length: n }, (_, i) => {
    const mine = own[i] ?? null;
    if (mine !== null) return mine;
    const free = pickColour(drawn, (k) => !taken.has(k), used, g.under);
    const k = free < 0 ? i : free;
    taken.add(k);
    used.push(drawn[k] ?? "000000");
    return shadeAt(k, g.lighter);
  });
}
