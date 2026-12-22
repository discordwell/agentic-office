// How much two lines of a page's file have in common, and of a run of lines written again which is now which.

const wordsIn = (l: string): string[] => (/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u.test(l) ? [...l.replace(/\s/gu, "")] : l.split(" "));
/** How much of two lines is the same, 0 to 1. */
export function alike(a: string, b: string): number {
  const [x, y] = [wordsIn(a), wordsIn(b)];
  const left = [...y];
  const same = x.filter((w) => {
    const k = left.indexOf(w);
    if (k >= 0) left.splice(k, 1);
    return k >= 0;
  });
  return (2 * same.length) / Math.max(1, x.length + y.length);
}

/** Of a run of changed lines, the new one each old one is now, in order, as much alike as can be; -1 for one gone. */
export function matched(was: readonly string[], now: readonly string[]): number[] {
  if (was.length === now.length) return was.map((_, k) => k);
  const best = Array.from({ length: was.length + 1 }, () => Array<number>(now.length + 1).fill(0));
  const at = (i: number, k: number): number => best[i]?.[k] ?? 0;
  // A line is likelier changed beyond likeness than gone where another stands in its place.
  const pair = (i: number, k: number): number => 0.01 + alike(was[i] ?? "", now[k] ?? "");
  for (let i = was.length - 1; i >= 0; i--)
    for (let k = now.length - 1; k >= 0; k--) {
      const row = best[i];
      if (row !== undefined) row[k] = Math.max(pair(i, k) + at(i + 1, k + 1), at(i + 1, k), at(i, k + 1));
    }
  const out: number[] = was.map(() => -1);
  for (let i = 0, k = 0; i < was.length && k < now.length;) {
    if (at(i, k) === pair(i, k) + at(i + 1, k + 1)) out[i++] = k++;
    else if (at(i, k) === at(i + 1, k)) i++;
    else k++;
  }
  return out;
}
