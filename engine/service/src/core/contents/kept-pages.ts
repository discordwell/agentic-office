// The page number an entry of a table of contents keeps where no layout gives one: that of the old entry of the same
// heading, found by the heading's words in the order the table had them, since a heading's number may have changed.
// One that moved, or is new, has none that anything measured: it takes the number of the entries beside it where both
// show the same, or 1 above an entry on page 1, and else shows none until Word's Update Table.
import type { ContentsHeld } from "@agentic-office/types";

type Pages = ContentsHeld["pages"];

/** The pairs [i, j] of the longest run, in order, of old entries `was` whose words the headings `now` have. */
export function inOrder(was: readonly string[], now: readonly string[]): [number, number][] {
  const wide = now.length + 1;
  const longest = new Uint32Array((was.length + 1) * wide);
  const at = (i: number, j: number): number => longest[i * wide + j] ?? 0;
  for (let i = was.length - 1; i >= 0; i--)
    for (let j = now.length - 1; j >= 0; j--)
      longest[i * wide + j] =
        was[i] === now[j] ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1));
  const out: [number, number][] = [];
  for (let i = 0, j = 0; i < was.length && j < now.length; )
    if (was[i] === now[j]) out.push([i++, j++]);
    else if (at(i + 1, j) >= at(i, j + 1)) i++;
    else j++;
  return out;
}

/** Each heading's page by its old entry, null for none: between two kept ones, as many new as old are the old renamed. */
function byEntry(was: Pages, now: readonly string[]): (string | null)[] {
  const out = now.map((): string | null => null);
  const texts = was.map((e) => e.text);
  let [i, j] = [0, 0];
  for (const [a, b] of [...inOrder(texts, now), [was.length, now.length] as const]) {
    if (a - i === b - j) for (let k = 0; j + k < b; k++) out[j + k] = was[i + k]?.page ?? null;
    if (b < now.length) out[b] = was[a]?.page ?? null;
    [i, j] = [a + 1, b + 1];
  }
  return out.map((p) => (p === "" ? null : p));
}

/** The page each of these headings keeps from what the table held, "" where it is not known. */
export function keptPages(was: Pages, now: readonly string[]): string[] {
  const own = byEntry(was, now);
  return own.map((page, k) => {
    if (page !== null) return page;
    const before = own.slice(0, k).findLast((p) => p !== null) ?? "1";
    const after = own.slice(k + 1).find((p) => p !== null);
    return before === after ? before : "";
  });
}
