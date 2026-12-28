// Where a place of one deck stands in the other, by the pairs a comparison of the two found.
import type { Place } from "./acts.ts";
import type { DeckDiff } from "./deck.ts";

const samePath = (x: readonly number[], y: readonly number[]): boolean => x.length === y.length && x.every((n, k) => n === y[k]);

/** `turned`: from the comparison's second deck to its first. Null where it is gone there, as it is for what no slide has. */
export function placeAcross(d: DeckDiff, turned: boolean, at: Place): Place | null {
  if (at.slide === null) return null;
  const across = (pairs: Iterable<readonly [number, number]>, n: number): number | null => {
    for (const [a, b] of pairs) if ((turned ? b : a) === n) return turned ? a : b;
    return null;
  };
  const slide = across(d.slidePairs, at.slide);
  if (slide === null) return null;
  const s = d.slides.find((x) => (turned ? x.b : x.a) === at.slide);
  // A slide with nothing else on it.
  if (s === undefined || at.unit === "slide" || at.unit === "notes") return { ...at, slide };
  const lineIn = (body: { readonly pairs: readonly { readonly a: number; readonly b: number }[] } | string | null, to: Place): Place | null => {
    if (body === null || typeof body === "string" || at.at === undefined) return to;
    const n = across(body.pairs.map((k) => [k.a, k.b] as const), at.at);
    return n === null ? null : { ...to, at: n };
  };
  if (at.path[0] === -1) return lineIn(s.notes, { ...at, slide });
  const pair = [...s.sheet.pairs].find(([a, b]) => samePath((turned ? b : a).path, at.path));
  if (pair === undefined) return null;
  const to: Place = { ...at, slide, path: pair[turned ? 0 : 1].path };
  const p = s.sheet.pieces.find((x) => x.a === pair[0]);
  if (p === undefined) return to;
  if (at.unit === "paragraph") return lineIn(p.body, to);
  if (p.table === null) return to;
  const { rows, cols } = p.table;
  if (at.cell !== undefined) {
    const [r, c] = [across(rows.pairs, at.cell[0]), across(cols.pairs, at.cell[1])];
    return r === null || c === null ? null : { ...to, cell: [r, c] };
  }
  const n = at.at === undefined ? null : across((at.unit === "row" ? rows : cols).pairs, at.at);
  return at.unit !== "row" && at.unit !== "column" ? to : n === null ? null : { ...to, at: n };
}
