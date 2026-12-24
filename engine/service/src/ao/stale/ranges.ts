// "Slides 3 to 6", "clauses 4-7": such words name all that stands between their ends too. Where the four stand in another
// order the range holds them still, and where one of them went elsewhere its new number is no end of the range.
const RANGE = /(?<![\d.])(?<from>\d+)(?<to> ?[–—-] ?| (?:to|through|bis|à|a|al|tot|til|till|do) )(?<end>\d+)$/iu;
/** Numbers a range may span, past which nobody means each of them. */
const SPAN = 500;

const between = (a: number, b: number): number[] => Array.from({ length: Math.max(0, b - a - 1) }, (_, k) => a + 1 + k);

/**
 * The range that `text` ends in, with the numbers of now, "slides 3-5, 9" where one of them went apart; null where it ends
 * in none or one of its numbers is not known. `now`: the number of now of what had this one, "gone" where that is
 * not there any more; `isNew`: whether what has a number now was not there before.
 */
export function rangeNow(text: string, now: (n: number) => number | "gone" | null, isNew: (n: number) => boolean): string | null {
  const m = RANGE.exec(text);
  const { from = "", to = "", end = "" } = m?.groups ?? {};
  const [first, last] = [Number(from), Number(end)];
  if (m === null || first >= last || last - first > SPAN) return null;
  const all = [first, ...between(first, last), last].map(now);
  if (all.includes(null)) return null;
  const runs: [number, number][] = [];
  for (const n of all.filter((x) => typeof x === "number").toSorted((a, b) => a - b)) {
    const run = runs.at(-1);
    if (run !== undefined && between(run[1], n).every(isNew)) run[1] = n;
    else runs.push([n, n]);
  }
  return text.slice(0, m.index) + runs.map(([a, b]) => (a === b ? String(a) : `${a}${to}${b}`)).join(", ");
}
