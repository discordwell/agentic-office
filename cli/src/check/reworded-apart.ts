// A line that read alike in several places of a file, its pages' foot or its slides', and was given new words in some
// of them only: "Issue 3" on one page and "Issue 2" on the next. What is made of the places is the caller's.

/** One of the places of a line that read alike in them all, where it stands and what it says now. */
export interface Place<At> {
  readonly at: At;
  readonly now: string;
}
export interface Apart<At> {
  /** The places that keep the old words, and those with the new ones. */
  readonly left: readonly At[];
  readonly put: readonly At[];
  /** The old and the new words, quoted where they differ. */
  readonly old: string;
  readonly new: string;
}

/** Words before those that differ that a quote keeps, and so few after them that it keeps them too. */
const [BEFORE, AFTER] = [3, 2];
const QUOTED = { part: 60, whole: 90 };
/** What stands for a figure that counts pages. */
export const COUNTED = "#";

const cut = (t: string, most: number): string => (t.length <= most ? t : `${t.slice(0, most - 1).trimEnd()}…`);

function quoted(a: string, b: string): [string, string] {
  const [x, y] = [a.split(" "), b.split(" ")];
  const least = Math.min(x.length, y.length);
  let head = 0;
  while (head < least && x[head] === y[head]) head++;
  let tail = 0;
  while (tail < least - head && x.at(-1 - tail) === y.at(-1 - tail)) tail++;
  // Words only taken out show in the whole line.
  if (head + tail === least) return [`"${cut(a, QUOTED.whole)}"`, `"${cut(b, QUOTED.whole)}"`];
  const counted = x.slice(0, head).findLastIndex((w) => w.includes(COUNTED)) + 1;
  const near = Math.max(counted, head - BEFORE);
  const from = near < 2 ? counted : near;
  const after = tail <= AFTER && !x.slice(x.length - tail).some((w) => w.includes(COUNTED)) ? 0 : tail;
  const part = (w: readonly string[]): string => `"${from > 0 ? "…" : ""}${cut(w.slice(from, w.length - after).join(" "), QUOTED.part)}${after > 0 ? "…" : ""}"`;
  return [part(x), part(y)];
}

/** Whether a line has all the letters of `old` in their order yet: words put after it fill it in, as a name after "Initials" does, and a stamp over it is no wording. */
function holdsAll(now: string, old: string): boolean {
  let k = 0;
  const letters = [...old.replace(/\s/gu, "")];
  for (const ch of now) if (ch === letters[k]) k++;
  return k === letters.length;
}

const MONTH = /^(?:jan|feb|mar|mär|mrt|apr|avr|mai|maj|may|mei|jun|juin|jul|juil|aug|aoû|ago|sep|set|okt|oct|out|nov|dec|dez|des|déc|dic)\p{L}{0,7}$/u;
/** The words of a line with any figure for any other, and any month. */
const kinds = (text: string): string[] =>
  (text.toLowerCase().match(/[\p{L}\p{M}]+|\d+/gu) ?? []).map((w) => (/^\d/u.test(w) ? "0" : MONTH.test(w) ? "month" : w));
/** Whether a line is the old one with something else in it, and not another in its place, as the header of a chapter is. */
function isSameLine(old: string, now: string): boolean {
  const [a, b] = [kinds(old), kinds(now)];
  const rest = [...b];
  const both = a.filter((w) => {
    const k = rest.indexOf(w);
    if (k >= 0) rest.splice(k, 1);
    return k >= 0;
  }).length;
  return both * 2 >= Math.max(a.length, b.length);
}

/** Where the line `old` was reworded in some of its places only; null where all or none were, or each otherwise. */
export function apart<At>(old: string, places: readonly Place<At>[]): Apart<At> | null {
  const [left, put] = [places.filter((p) => p.now === old), places.filter((p) => p.now !== old)];
  const now = put[0]?.now;
  if (now === undefined || left.length === 0 || put.some((p) => p.now !== now) || holdsAll(now, old) || !isSameLine(old, now)) return null;
  const [was, is] = quoted(old, now);
  return { left: left.map((p) => p.at), put: put.map((p) => p.at), old: was, new: is };
}
