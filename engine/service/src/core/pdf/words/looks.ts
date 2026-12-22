// A word set in letters of more than one look: a large first letter that heads its paragraph, or the raised "st" after
// a figure. New words are drawn as the letter they stand for is, so an edit over such a word is one edit a look.
import type { Letter, LineEdit } from "./onlines.ts";

/** Letters whose size or baseline differs by more than this share of the size are of two looks. */
const DIFFERS = 0.08;

function alike(a: Letter | undefined, b: Letter | undefined): boolean {
  if (a === undefined || b === undefined) return true;
  const size = Math.max(a.c.size, b.c.size, 1);
  const [p, q] = [a.glyphs[0]?.from ?? a.c.origin, b.glyphs[0]?.from ?? b.c.origin];
  const across = Math.min(Math.abs(p.x - q.x), Math.abs(p.y - q.y));
  return Math.abs(a.c.size - b.c.size) <= DIFFERS * size && across <= DIFFERS * size;
}

const kindOf = (ch: string | undefined): string => (/\p{L}/u.test(ch ?? "") ? "letter" : "sign");

/** The new letters each run of `runs` old ones takes; null where it cannot be told. */
function shares(runs: readonly (readonly Letter[])[], text: readonly string[]): string[] | null {
  const count = runs.reduce((n, r) => n + r.length, 0);
  if (text.length === count) {
    let k = 0;
    return runs.map((r) => text.slice(k, (k += r.length)).join(""));
  }
  // "9th" made "21st": the figure takes the figure, the raised letters the letters.
  const kinds = text.flatMap((ch, k) => (k > 0 && kindOf(ch) === kindOf(text[k - 1]) ? [] : [k]));
  const same = runs.every((r, n) => r.every((l) => kindOf(l.c.ch) === kindOf(text[kinds[n] ?? -1])));
  if (same && kinds.length === runs.length) return kinds.map((k, n) => text.slice(k, kinds[n + 1]).join(""));
  // A large first letter takes the first letter.
  return runs.length === 2 && runs[0]?.length === 1 ? [text.slice(0, 1).join(""), text.slice(1).join("")] : null;
}

/** The edit as one for each look its letters have; null where its new letters cannot be shared out among them. */
export function byLook(letters: readonly Letter[], e: LineEdit): LineEdit[] | null {
  const runs: Letter[][] = [];
  for (const l of letters.slice(e.a, e.b)) {
    const run = runs.at(-1);
    if (run !== undefined && alike(run.at(-1), l)) run.push(l);
    else runs.push([l]);
  }
  if (runs.length < 2 || e.text === "") return [e];
  const texts = shares(runs, [...e.text]);
  if (texts === null) return null;
  let a = e.a;
  return runs.map((r, n) => {
    const part = { a, b: a + r.length, opens: n === 0 && e.opens, shuts: n === runs.length - 1 && e.shuts, text: texts[n] ?? "" };
    a = part.b;
    return part;
  });
}
