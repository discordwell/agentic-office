// A block's text as its page's file printed it against the text it is to print: the words that differ, each run of them
// as a span of the old text and what stands there now. What the file puts between a table's cells, its rows or a
// heading's lines is no word: a text with another number of them changes no words.

/** A span of the old text, in UTF-16 units, and the text that takes its place; an empty span adds, empty text removes. */
export interface Edit {
  readonly from: number;
  readonly to: number;
  readonly text: string;
}
interface Word {
  readonly text: string;
  readonly from: number;
  readonly to: number;
}

const wordsIn = (text: string, base = 0): Word[] =>
  [...text.matchAll(/\S+/gu)].map((m) => ({
    text: m[0],
    from: base + m.index,
    to: base + m.index + m[0].length,
  }));

/** Which words of `a` stand in `b` in the same order: for each of `a` its place in `b`, or -1. */
export function kept(a: readonly string[], b: readonly string[]): number[] {
  const best = Array.from({ length: a.length + 1 }, () => new Uint32Array(b.length + 1));
  for (let i = a.length - 1; i >= 0; i--)
    for (let k = b.length - 1; k >= 0; k--) {
      const row = best[i];
      if (row === undefined) continue;
      row[k] =
        a[i] === b[k]
          ? (best[i + 1]?.[k + 1] ?? 0) + 1
          : Math.max(best[i + 1]?.[k] ?? 0, row[k + 1] ?? 0);
    }
  const out: number[] = [];
  let k = 0;
  for (let i = 0; i < a.length; i++) {
    const here = best[i]?.[k] ?? 0;
    while (a[i] !== b[k] && k < b.length && (best[i]?.[k + 1] ?? 0) === here) k++;
    const same = k < b.length && a[i] === b[k] && here === (best[i + 1]?.[k + 1] ?? 0) + 1;
    out.push(same ? k++ : -1);
  }
  return out;
}

/** The edits that make the words `was` read `now`; a word put in or taken out goes with the blank beside it. */
function editsOf(was: readonly Word[], now: readonly Word[], start: number): Edit[] {
  const place = kept(
    was.map((w) => w.text),
    now.map((w) => w.text),
  );
  const out: Edit[] = [];
  let [i, k] = [0, 0];
  while (i < was.length || k < now.length) {
    if (place[i] === k) {
      i++;
      k++;
      continue;
    }
    const [i0, k0] = [i, k];
    while (i < was.length && (place[i] ?? -1) < 0) i++;
    k = i < was.length ? (place[i] ?? now.length) : now.length;
    const text = now.slice(k0, k).map((w) => w.text).join(" ");
    const [before, after] = [was[i0 - 1], was[i]];
    const [first, last] = [was[i0], was[i - 1]];
    // As many words for as many: each takes the look of the one it replaces.
    if (i > i0 && i - i0 === k - k0)
      for (let n = 0; n < i - i0; n++) {
        const [old, word] = [was[i0 + n], now[k0 + n]];
        if (old !== undefined && word !== undefined) out.push({ from: old.from, to: old.to, text: word.text });
      }
    else if (i > i0 && k > k0) out.push({ from: first?.from ?? start, to: last?.to ?? start, text });
    else if (i > i0)
      out.push({
        from: before?.to ?? first?.from ?? start,
        to: before === undefined ? (after?.from ?? last?.to ?? start) : (last?.to ?? start),
        text: "",
      });
    else if (before !== undefined) out.push({ from: before.to, to: before.to, text: ` ${text}` });
    else out.push({ from: after?.from ?? start, to: after?.from ?? start, text: after === undefined ? text : `${text} ` });
  }
  return out;
}

const BETWEEN = / [|·] /gu;

/** The edits from `was` to `now`; null where they part their cells or lines differently. `parted`: that some are. */
export function wordEdits(was: string, now: string, parted: boolean): Edit[] | null {
  if (!parted) return editsOf(wordsIn(was), wordsIn(now), 0);
  const marks = (s: string): string[] => [...s.matchAll(BETWEEN)].map((m) => m[0]);
  const [a, b] = [marks(was), marks(now)];
  if (a.length !== b.length || a.some((m, i) => m !== b[i])) return null;
  const cells = now.split(BETWEEN);
  let at = 0;
  return was.split(BETWEEN).flatMap((cell, i) => {
    const edits = editsOf(wordsIn(cell, at), wordsIn(cells[i] ?? ""), at);
    at += cell.length + 3;
    return edits;
  });
}

/** An edit less the letters both texts start and end with: "£1,200" made "£1,250" is a 5 for a 0. */
export function trimmed(was: string, e: Edit): Edit {
  const old = [...was.slice(e.from, e.to)];
  const text = [...e.text];
  const least = Math.min(old.length, text.length);
  let head = 0;
  while (head < least && old[head] === text[head]) head++;
  let tail = 0;
  while (tail < least - head && old.at(-1 - tail) === text.at(-1 - tail)) tail++;
  const size = (s: readonly string[]): number => s.join("").length;
  return {
    from: e.from + size(old.slice(0, head)),
    to: e.to - size(old.slice(old.length - tail)),
    text: text.slice(head, text.length - tail).join(""),
  };
}

/** A text with edits made in it, in their order. */
const edited = (was: string, edits: readonly Edit[]): string => edits.toReversed().reduce((t, e) => t.slice(0, e.from) + e.text + t.slice(e.to), was);

/**
 * What two sides each did to a text, as one text: words that both changed, each its own way, as the side `first` has
 * them. Null where what one of them did is not told in words, as other line breaks are not.
 */
export function mergedWords(was: string, sides: readonly [string, string], first: 0 | 1): { readonly text: string; readonly clash: boolean } | null {
  const [a, b] = sides.map((s) => wordEdits(was, s, /[|\u00b7]/u.test(was)));
  if (a == null || b == null || edited(was, a) !== sides[0] || edited(was, b) !== sides[1]) return null;
  const [mine, others] = first === 0 ? [a, b] : [b, a];
  const same = (x: Edit, y: Edit): boolean => x.from === y.from && x.to === y.to && x.text === y.text;
  // Two that meet at a point are at one place where either puts words in there.
  const meet = (x: Edit, y: Edit): boolean => (x.from < y.to && y.from < x.to) || ((x.from === x.to || y.from === y.to) && x.from <= y.to && y.from <= x.to);
  const rest = others.filter((o) => !mine.some((m) => same(m, o)));
  const apart = rest.filter((o) => !mine.some((m) => meet(m, o)));
  return { text: edited(was, [...mine, ...apart].sort((x, y) => x.from - y.from)), clash: apart.length < rest.length };
}
