// What stands on a table's lines, before any column is known: its runs of words, with the dots that lead the eye from
// a name to its figures left out and a sign set apart from its figure beside it, which runs are figures, dates or years,
// and how many first lines are headings by that: words over figures, and years or dates over plain numbers.
import { baselines } from "../word-from-pdf/grid.ts";
import type { TextLine } from "../../core/pdf/read/index.ts";
import type { Row, Word } from "../word-from-pdf/rows.ts";
import { dayOf } from "./day.ts";
import { figureOf } from "./figure.ts";

export const wordsText = (words: readonly Word[]): string => words.map((w) => w.line.text.slice(w.from, w.to)).join(" ");

const DOTS = /^[.\u2026_\u00b7]+$/u;
/** Dots fewer than these are a cell's own, "..." for a figure there is none of. */
const LEADERS = 4;

const SIGN = /^[-+\u2212\u2013]$/u;
const MONEY = /^(?:[A-Z]{1,2}\$|\p{Sc})$/u;
const BARE = /^\d[\d,.]*%?$/u;

/**
 * Rows with each sign and currency set apart from its figure put right before it. A minus is a sign only where the
 * lines have a plus so set: else it may stand for no figure.
 */
function signsBeside(rows: readonly Row[]): Row[] {
  const alone = (r: Row, k: number, form: RegExp): boolean => {
    const [w, next, prior] = [r.words[k], r.words[k + 1], r.words[k - 1]];
    if (w === undefined || next === undefined || !form.test(wordsText([w])) || !BARE.test(wordsText([next]))) return false;
    return next.x0 - w.x1 > 0.4 * w.size && !(prior !== undefined && w.x0 - prior.x1 < 0.5 * w.size);
  };
  const plus = rows.some((r) => r.words.some((_, k) => alone(r, k, /^\+$/u)));
  return rows.map((r) => ({
    ...r,
    words: r.words.map((w, k) => {
      const next = r.words[k + 1];
      if (next === undefined || !(alone(r, k, MONEY) || (plus && alone(r, k, SIGN)))) return w;
      const x1 = next.x0 - 0.1 * w.size;
      return { ...w, x0: x1 - (w.x1 - w.x0), x1 };
    }),
  }));
}

/** Lines grouped by baseline, the leaders between their words left out; `led`: the rows that had some. */
export function rowsWithout(lines: readonly TextLine[]): { readonly rows: Row[]; readonly led: ReadonlySet<Row> } {
  const led = new Set<Row>();
  const dotted = lines.some((l) => /(?:[.\u2026_\u00b7]\s?){5,}/u.test(l.text));
  const rows = signsBeside(baselines(lines)).map((r) => {
    const drop = new Set<Word>(dotted ? r.words.filter((w) => wordsText([w]) === ".") : []);
    let run: Word[] = [];
    const end = (): void => {
      if (run.reduce((n, w) => n + w.to - w.from, 0) >= LEADERS) for (const w of run) drop.add(w);
      run = [];
    };
    for (const w of r.words) {
      if (DOTS.test(wordsText([w]))) run.push(w);
      else end();
    }
    end();
    const glued = r.words.some((w) => /[.\u2026_]{4,}$/u.test(wordsText([w])));
    const row = drop.size === 0 || drop.size === r.words.length ? r : { ...r, words: r.words.filter((w) => !drop.has(w)) };
    if (glued || row !== r) led.add(row);
    return row;
  });
  return { rows, led };
}

/** Words that stand apart across a row, those of its lines over one another taken together. */
export function runsOf(row: Pick<Row, "words">): Word[][] {
  const out: Word[][] = [];
  let right = -Infinity;
  for (const w of [...row.words].sort((a, b) => a.x0 - b.x0)) {
    if (w.x0 - right > 0.8 * w.size) out.push([w]);
    else out.at(-1)?.push(w);
    right = Math.max(right, w.x1);
  }
  return out;
}

type Kind = "number" | "date" | "words";

function kindOf(text: string): Kind {
  if (dayOf(text) !== null || /^(?:19|20)\d\d$/u.test(text)) return "date";
  return figureOf(text) === null ? "words" : "number";
}

/** Words taken as values where they are one: a date of up to four words, a figure with its sign; every other word by itself. */
function valuesOf(words: readonly Word[]): { readonly text: string; readonly value: boolean }[] {
  const out: { text: string; value: boolean }[] = [];
  for (let k = 0; k < words.length; ) {
    const [day, signed] = [[4, 3, 2].find((n) => k + n <= words.length && dayOf(wordsText(words.slice(k, k + n))) !== null), SIGN.test(wordsText(words.slice(k, k + 1)))];
    const n = day ?? (signed && k + 1 < words.length ? 2 : 1);
    const text = signed && n === 2 ? wordsText(words.slice(k, k + 2)).replace(" ", "") : wordsText(words.slice(k, k + n));
    out.push({ text, value: day !== undefined || kindOf(text) !== "words" });
    k += n;
  }
  return out;
}

/** The texts of a line's runs, a run of nothing but values as each of them. */
export const runTexts = (row: Pick<Row, "words">): string[] =>
  runsOf(row).flatMap((run) => {
    const values = valuesOf(run);
    return values.every((v) => v.value) ? values.map((v) => v.text) : [wordsText(run)];
  });

/** How many values a cell's words hold side by side, or one under another; two or more are two cells the reading did not part. */
export function valuesTogether(words: readonly Word[]): number {
  const [first] = words;
  const oneLine = words.every((w, k) => w.line.base === first?.line.base && (k === 0 || w.x0 - (words[k - 1]?.x1 ?? 0) < 0.5 * w.size));
  if (oneLine && (figureOf(wordsText(words)) !== null || dayOf(wordsText(words)) !== null)) return 1;
  let [most, here] = [0, 0];
  for (const v of valuesOf(words)) {
    here = v.value ? here + 1 : 0;
    most = Math.max(most, here);
  }
  return most;
}

const share = (row: readonly string[]): number => row.filter((t) => kindOf(t) !== "words").length / Math.max(1, row.length);

/** Whether a row with values among its words still names columns: years or dates over plain numbers, or "90 days" among words over rows full of figures. */
function names(row: readonly string[], later: readonly (readonly string[])[]): boolean {
  const kinds = row.map(kindOf);
  const under = later.filter((r) => share(r) > 0);
  if (under.length === 0) return false;
  // A year alone on its row names the rows under it.
  const dates = !kinds.includes("number") && (row.length > 1 || dayOf(row[0] ?? "") !== null);
  if (dates) return under.filter((r) => r.map(kindOf).includes("number")).length >= 0.6 * under.length;
  const units = row.every((t) => kindOf(t) === "words" || figureOf(t)?.unit === true);
  const most = under.map(share).sort((a, b) => a - b)[Math.floor(under.length / 2)] ?? 0;
  return units && share(row) < 0.5 * most;
}

/** How many of `at` heading rows are left without the name of the first group of rows under them: words alone on their row, at the table's left (`first`), under one that heads each column with figures. */
export function beforeSection(rows: readonly (readonly string[])[], at: number, first: (k: number) => boolean): number {
  const full = Math.max(0, ...rows.slice(at, at + 3).map((r) => r.length));
  let k = at;
  while (k > 1 && rows[k - 1]?.length === 1 && first(k - 1) && kindOf(rows[k - 1]?.[0] ?? "") === "words" && (rows[k - 2]?.length ?? 0) >= Math.max(2, full - 1)) k--;
  return k;
}

/** Most first rows that head a table's columns. */
export const MOST_HEADS = 6;

/** How many of a table's first rows, each its cells' texts, stand over its figures; 0 where they start at once, or few rows hold any. `first`: whether a row's words start at the table's left. */
export function headsOverFigures(rows: readonly (readonly string[])[], first: (k: number) => boolean): number {
  let at = rows.findIndex((r) => share(r) > 0);
  if (at < 0) return 0;
  while (at < rows.length && (share(rows[at] ?? []) === 0 || names(rows[at] ?? [], rows.slice(at + 1)))) at++;
  at = beforeSection(rows, at, first);
  const held = rows.slice(at).filter((r) => share(r) > 0).length;
  return at <= MOST_HEADS && held >= 0.6 * (rows.length - at) ? at : 0;
}
