// origin, of a PDF: which of some earlier versions it was made from. A program that adds to a PDF leaves the bytes it had
// first in the file; of one that another program wrote anew, it is the version from which the fewest things are different.
import type { Origin, Refused } from "../types.ts";
import { between, isAnother, statesOf, type State } from "./between.ts";

const begins = (a: Uint8Array, b: Uint8Array): boolean => a.length >= b.length && Buffer.compare(a.subarray(0, b.length), b) === 0;

export async function originPdf(theirs: Uint8Array, earlier: readonly Uint8Array[]): Promise<Origin | Refused> {
  const equal = earlier.flatMap((e, k) => (e.length === theirs.length && begins(theirs, e) ? [k] : []));
  if (equal.length > 0) return { ok: true, format: "pdf", index: equal.at(-1) ?? null, sure: equal.length === 1 };
  const held = earlier.flatMap((e, index) => (e.length > 0 && begins(theirs, e) ? [{ index, size: e.length }] : [])).sort((a, b) => b.size - a.size || b.index - a.index);
  if (held[0] !== undefined) return { ok: true, format: "pdf", index: held[0].index, sure: held[1]?.size !== held[0].size };
  const own = await statesOf([theirs]);
  if (!own.ok) return { ok: false, refused: own.refused };
  const all: { readonly index: number; readonly apart: number }[] = [];
  for (const [index, e] of earlier.entries()) {
    // A version that does not read as a PDF is not the one.
    const r = await statesOf([e, theirs]);
    if (!r.ok) continue;
    const [was, now] = r.states as [State, State];
    const { pages, found } = between(was, now);
    if (!isAnother(was, now, pages)) all.push({ index, apart: found.length });
  }
  all.sort((a, b) => a.apart - b.apart || b.index - a.index);
  const [best, next] = all;
  return { ok: true, format: "pdf", index: best?.index ?? null, sure: best !== undefined && next?.apart !== best.apart };
}
