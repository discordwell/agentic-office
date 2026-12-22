// A contents entry: its title, dots from there, and its page number at the text's right side. Every entry's dots stand
// on one grid measured from that side and end before a column wide enough for a number of three figures, so those of
// one entry stand under those of the one before.
import type { SetRun } from "./choose.ts";
import { rowsOf, rowWidth } from "./place.ts";

/** An entry's parts, set in one font where one holds them all. */
interface EntrySet {
  readonly title: readonly SetRun[];
  readonly dot: readonly SetRun[];
  readonly number: readonly SetRun[];
}

/** The letters from `from` up to `to` of a text set. */
function part(runs: readonly SetRun[], from: number, to: number): SetRun[] {
  let at = 0;
  return runs.flatMap((r) => {
    const letters = r.letters.slice(Math.max(0, from - at), Math.max(0, to - at));
    at += r.letters.length;
    return letters.length === 0 ? [] : [{ ...r, letters }];
  });
}

/** An entry's parts, from its title of `length` letters, a dot and its number set as one text. */
export const entryOf = (runs: readonly SetRun[], length: number): EntrySet => ({
  title: part(runs, 0, length),
  dot: part(runs, length, length + 1),
  number: part(runs, length + 1, Infinity),
});

/** In sizes: the number's column, from one dot to the next, and the least room between the title or a number and a dot. */
const [COLUMN, STEP, CLEAR] = [1.7, 0.5, 0.35];

const move = (font: SetRun["font"], w: number): SetRun => ({ font, letters: [{ ch: " ", code: -1, w }] });

/** The entry's rows, from its title's left to the side `room` points right of it; null where a word is wider. */
export function entryRows(e: EntrySet, size: number, room: number): (readonly SetRun[])[] | null {
  const number = rowWidth(e.number, size) / size;
  const column = Math.max(COLUMN, number + CLEAR);
  const rows = rowsOf(e.title, size, room - (column + 2 * STEP + CLEAR) * size);
  const last = rows?.at(-1);
  const [dot, font] = [rowWidth(e.dot, size) / size, e.dot[0]?.font];
  if (rows === null || last === undefined || font === undefined) return null;
  const [from, end] = [rowWidth(last, size) / size, room / size];
  const count = Math.floor((end - column - dot - from - CLEAR) / STEP) + 1;
  const first = end - column - dot - (count - 1) * STEP;
  const dots = Array.from({ length: count }, (_, k) => [...(k === 0 ? [] : [move(font, STEP - dot)]), ...e.dot]).flat();
  return [...rows.slice(0, -1), [...last, move(font, first - from), ...dots, move(font, column - number), ...e.number]];
}
