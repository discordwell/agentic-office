// The turn a page line asks for, in the words people write it with: `turn right`, `turn 90`, `rotated 90° clockwise`,
// `turned upside down`. Degrees with no side are clockwise, as a viewer's rotate is. And what a page line says beyond
// the words page-order.md gave it, so nothing written on one is passed over without a word.
import type { PageTurn } from "@agentic-office/types";

const ALIKE: readonly (readonly [RegExp, string])[] = [
  [/\b(?:counter|anti)[\s-]?clockwise\b|\bccw\b/gu, " left "],
  [/\bclockwise\b|\bcw\b/gu, " right "],
  [/\bupside[\s-]?down\b|\b(?:a)?round\b/gu, " over "],
  [/\bquarter\b/gu, " 90 "],
  [/\bhalf\b/gu, " 180 "],
  [/(\d)\s*(?:°|degrees?\b|deg\b)/gu, "$1 "],
  [/\b(?:turn(?:ed)?|rotat(?:ed?|ion)|a|the|this|page|to|by|it)\b|[.,:;]/gu, " "],
];
const TURNING = /\bturn|\brotat|clockwise|\bc?cw\b|\bupside/u;

/** The turn the words ask for, or null when they ask for none or cannot be read as one. */
export function turnOf(words: string): PageTurn | null {
  const lower = words.toLowerCase();
  if (!TURNING.test(lower)) return null;
  const parts = ALIKE.reduce((s, [from, to]) => s.replace(from, to), lower).split(/\s+/u).filter((t) => t !== "");
  const sides = parts.filter((t) => t === "right" || t === "left" || t === "over");
  const degrees = parts.filter((t) => /^[+-]?\d+$/u.test(t)).map(Number);
  if (parts.length === 0 || sides.length > 1 || degrees.length > 1 || sides.length + degrees.length < parts.length)
    return null;
  const [side, by = side === "over" ? 180 : 90] = [sides[0], degrees[0]];
  if (side === "over" && Math.abs(by) !== 180) return null;
  const turn = (((side === "left" ? -by : by) % 360) + 360) % 360;
  return turn === 0 || turn === 90 || turn === 180 || turn === 270 ? turn : null;
}

const partsOf = (s: string): string[] =>
  s.replace(/^page\s+\d+/iu, "").split("·").map((p) => p.replace(/\s+/gu, " ").trim());

/**
 * What a page line says beyond the words it was laid out with, `laid`, both without the anchor: each part between two
 * `·`, or what follows a laid part's words. Its page number, a part taken out and a `#` remark ask for nothing.
 */
export function askedOn(line: string, laid: string): string[] {
  const left = partsOf(laid).filter((p) => p !== "");
  const out: string[] = [];
  for (const part of partsOf(line)) {
    const same = left.indexOf(part);
    const start = same >= 0 ? same : left.findIndex((l) => part.startsWith(`${l} `));
    const ask = start < 0 ? part : part.slice(left[start]?.length).trim();
    if (start >= 0) left.splice(start, 1);
    if (ask !== "" && !ask.startsWith("#")) out.push(ask);
  }
  return out;
}
