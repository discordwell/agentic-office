// A picture's crop in words, `crop left 10% bottom 12.5%`: how much of the image is cut off at each side, in parts of a
// hundred of it (a:srcRect, ECMA-376 Part 1, 20.1.8.55, in thousandths of a percent). Below nought a side has room past
// the image. And the crops that draw an image at its own proportions in a frame.
import type { Crop } from "./model.ts";

const SIDES = { l: "left", t: "top", r: "right", b: "bottom" } as const;
type Side = keyof typeof SIDES;
const ALL: readonly Side[] = ["l", "t", "r", "b"];
const UNIT = 1000;

const tenth = (v: number): number => Math.round(v / (UNIT / 10)) / 10;

/** The crop as a picture's line says it, to a tenth of a percent; null where nothing of the image is cut off. */
export function cropWords(c: Crop): string | null {
  const said = ALL.flatMap((k) => (tenth(c[k]) === 0 ? [] : [`${SIDES[k]} ${tenth(c[k])}%`]));
  return said.length === 0 ? null : `crop ${said.join(" ")}`;
}

const PART = /^(left|top|right|bottom|[ltrb])[ :=]*(-?\d+(?:\.\d+)?) ?%?(?:[ ,]+|$)/iu;
const FOUR = /^(-?\d+(?:\.\d+)?)%?[ ,]+(-?\d+(?:\.\d+)?)%?[ ,]+(-?\d+(?:\.\d+)?)%?[ ,]+(-?\d+(?:\.\d+)?)%?$/u;

const whole = (c: Crop): Crop | null => (c.l + c.r < 100 * UNIT && c.t + c.b < 100 * UNIT ? c : null);

/** The crop that words after `crop` give, by its sides or as four numbers, left, top, right and bottom; null for any others. */
export function cropRead(words: string): Crop | null {
  const four = FOUR.exec(words.trim());
  if (four !== null) {
    const [l = 0, t = 0, r = 0, b = 0] = four.slice(1).map((v) => Math.round(Number(v) * UNIT));
    return whole({ l, t, r, b });
  }
  const got = new Map<string, number>();
  let rest = words.trim();
  while (rest !== "") {
    const m = PART.exec(rest);
    const side = m?.[1]?.[0]?.toLowerCase();
    if (m === null || side === undefined || got.has(side)) return null;
    got.set(side, Math.round(Number(m[2]) * UNIT));
    rest = rest.slice(m[0].length);
  }
  if (got.size === 0) return null;
  const at = (k: Side): number => got.get(k) ?? 0;
  return whole({ l: at("l"), t: at("t"), r: at("r"), b: at("b") });
}

interface Size {
  readonly w: number;
  readonly h: number;
}

/** What of an image a crop shows, in the image's own units. */
export const shownOf = (image: Size, c: Crop): Size => ({
  w: image.w * (1 - (c.l + c.r) / (100 * UNIT)),
  h: image.h * (1 - (c.t + c.b) / (100 * UNIT)),
});

/**
 * The crop that fills a frame with an image at its own proportions: of what `within` shows of it, the side that
 * overhangs is cut alike at both ends.
 */
export function fillCrop(frame: Size, image: Size, within: Crop = { l: 0, t: 0, r: 0, b: 0 }): Crop {
  const shown = shownOf(image, within);
  const [fa, ia] = [frame.w / frame.h, shown.w / shown.h];
  if (Math.abs(fa - ia) < 1e-9) return within;
  const cut = (part: number, lo: number, hi: number): number => Math.round(((1 - part) / 2) * (100 * UNIT - lo - hi));
  if (ia > fa) {
    const side = cut(fa / ia, within.l, within.r);
    return { ...within, l: within.l + side, r: within.r + side };
  }
  const side = cut(ia / fa, within.t, within.b);
  return { ...within, t: within.t + side, b: within.b + side };
}
