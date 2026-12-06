// The bullet each paragraph shows: its character, or for an automatic number the number it draws, counted per
// level from the scheme's start and reset by a paragraph of a lower level or one with another bullet.
import {
  effectivePara,
  type DeckModel,
  type ParagraphModel,
  type SlideModel,
  type TextAt,
} from "../pml/index.ts";
import { isEmptyParagraph } from "./groups.ts";

const ROMAN: readonly (readonly [number, string])[] = [
  [1000, "m"],
  [900, "cm"],
  [500, "d"],
  [400, "cd"],
  [100, "c"],
  [90, "xc"],
  [50, "l"],
  [40, "xl"],
  [10, "x"],
  [9, "ix"],
  [5, "v"],
  [4, "iv"],
  [1, "i"],
];

function roman(n: number): string {
  let out = "";
  let left = n;
  for (const [v, s] of ROMAN)
    while (left >= v) {
      out += s;
      left -= v;
    }
  return out;
}

function alpha(n: number): string {
  let out = "";
  for (let k = n; k > 0; k = Math.floor((k - 1) / 26))
    out = String.fromCharCode(97 + ((k - 1) % 26)) + out;
  return out;
}

/** An automatic number as ECMA-376's ST_TextAutonumberScheme draws it: "arabicPeriod" 3 is "3.". */
export function autoNumber(scheme: string, n: number): string {
  const body = scheme.startsWith("roman")
    ? roman(n)
    : scheme.startsWith("alpha")
      ? alpha(n)
      : String(n);
  const cased = /^(roman|alpha)Uc/u.test(scheme) ? body.toUpperCase() : body;
  if (scheme.endsWith("ParenBoth")) return `(${cased})`;
  if (scheme.endsWith("ParenR")) return `${cased})`;
  if (scheme.endsWith("Period")) return `${cased}.`;
  if (scheme.endsWith("Minus")) return `- ${cased} -`;
  return cased;
}

export function shownBullets(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  paragraphs: readonly ParagraphModel[],
): (string | null)[] {
  const counters = new Map<number, { scheme: string; n: number }>();
  return paragraphs.map((p, i) => {
    if (isEmptyParagraph(p)) return null;
    for (const level of counters.keys()) if (level > p.level) counters.delete(level);
    const b = effectivePara(deck, slide, at, i).bullet;
    if (b.kind !== "auto") {
      counters.delete(p.level);
      return b.kind === "char" ? b.char : b.kind === "picture" ? "•" : null;
    }
    const prior = counters.get(p.level);
    const n = prior !== undefined && prior.scheme === b.scheme ? prior.n + 1 : b.start;
    counters.set(p.level, { scheme: b.scheme, n });
    return autoNumber(b.scheme, n);
  });
}
