// The signs of arithmetic that Helvetica's WinAnsiEncoding has no code for, π and the minus sign among them, drawn in
// Symbol: like Helvetica one of the standard 14 fonts every viewer has (ISO 32000-1 9.6.2.2), so no file need embed
// it. A printed note's font is Helvetica that gives each such sign a code past its 256, and its drawing shows a run of
// them in Symbol, its own code for each, and goes back to Helvetica after.
import { literalOf, num } from "../fill/appearance.ts";
import type { DrawFont } from "../fill/fonts.ts";

/** Each sign's code in Symbol's built-in encoding and its width in thousandths, from Adobe's Core14 Symbol.afm. */
const SIGNS: ReadonlyMap<string, readonly [number, number]> = new Map([
  ["π", [0x70, 549]],
  ["−", [0x2d, 549]],
  ["≤", [0xa3, 549]],
  ["≥", [0xb3, 549]],
  ["√", [0xd6, 549]],
  ["≠", [0xb9, 549]],
  ["≈", [0xbb, 549]],
  ["∞", [0xa5, 713]],
]);
const OF_CODE = new Map([...SIGNS].map(([c, [code, w]]) => [code, { c, w }]));
/** Where a sign's code starts in a printed note's codes: past the 256 of Helvetica's. */
const PAST = 256;

/** Whether a printed note draws `c` in Symbol. */
export const isSign = (c: string): boolean => SIGNS.has(c);

/** Helvetica that also encodes each sign, at a code past its own, with Symbol's width. */
export function withSigns(helvetica: DrawFont): DrawFont {
  return {
    ...helvetica,
    encode(text) {
      if (!Array.from(text).some(isSign)) return helvetica.encode(text);
      const codes: number[] = [];
      const missing: string[] = [];
      for (const ch of text) {
        const sign = SIGNS.get(ch);
        const e = sign === undefined ? helvetica.encode(ch) : { codes: [PAST + sign[0]], missing: [] };
        codes.push(...e.codes);
        missing.push(...e.missing);
      }
      return { codes, missing };
    },
    width: (code) => (code < PAST ? helvetica.width(code) : (OF_CODE.get(code - PAST)?.w ?? 500)),
    char: (code) => (code < PAST ? helvetica.char(code) : (OF_CODE.get(code - PAST)?.c ?? null)),
  };
}

/**
 * The operators that show a printed note's codes at `size` from where the text matrix stands: Helvetica's as a
 * string, each run of signs in Symbol, as /Sym, and Helvetica, as /Helv, set again after it.
 */
export function shown(codes: readonly number[], size: number): string {
  const out: string[] = [];
  for (let k = 0; k < codes.length;) {
    const sign = (codes[k] ?? 0) >= PAST;
    let j = k;
    while (j < codes.length && (codes[j] ?? 0) >= PAST === sign) j++;
    const run = codes.slice(k, j);
    out.push(
      sign
        ? `/Sym ${num(size)} Tf ${literalOf(run.map((c) => c - PAST))} Tj /Helv ${num(size)} Tf`
        : `${literalOf(run)} Tj`,
    );
    k = j;
  }
  return out.join(" ");
}
