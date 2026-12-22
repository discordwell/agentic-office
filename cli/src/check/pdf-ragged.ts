// Amounts set after their words with a run of spaces, as a script does that writes for a screen: in letters of many
// widths each then starts and ends at another place, where a reader expects a column. A column that agrees in its left
// ends, its right ends, its middles or its points is none of these, nor are two columns side by side.
import { cut, pageName, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PageModel, TextLine } from "@agentic-office/service/core/pdf/read";
import { fresh, type PdfLook } from "./parts.ts";

const AMOUNT = /(?:^|\s)([-–−(]?[£$€]?\d[\d.,]*\)?(?:\s?[%€])?)$/u;
/** Money or a measure, where a bare number can be a page's or a year. */
const SUM = /[£$€%]|\d[.,]\d/u;
/** Rows that make a column, and the share of them that stand each at a place of its own. */
const ROWS = 3;
const APART = 0.75;
/** Two ends nearer than this, in points, are one place. */
const SAME = 0.5;
/** A gap this many times the letters' size is no space between two words; rows further apart are no list. */
const GAP = 1;
const PITCH = 2.2;

interface Entry {
  readonly words: string;
  readonly amount: string;
  readonly x0: number;
  readonly base: number;
  readonly size: number;
  /** Where the amount starts, ends, and has its point. */
  readonly ends: readonly [number, number];
  readonly point: number;
}

interface Letter {
  readonly ch: string;
  readonly x0: number;
  readonly x1: number;
}
const lettersOf = (l: TextLine): Letter[] =>
  l.spans.flatMap((s) => [...s.text].map((ch, i) => ({ ch, x0: s.xs[2 * i] ?? 0, x1: s.xs[2 * i + 1] ?? 0 }))).filter((c) => c.ch.trim() !== "");

/** The words of a line and the amount far to the right of them, which the reader gives as one line or as two. */
function entryOf(l: TextLine, beside: TextLine | undefined): Entry | null {
  const [own, amount] = [l.text.trim(), AMOUNT.exec((beside ?? l).text.trim())?.[1]];
  if (amount === undefined) return null;
  const words = beside === undefined ? own.slice(0, own.length - amount.length).trim() : own;
  const drawn = lettersOf(beside ?? l).slice(-amount.replace(/\s+/gu, "").length);
  const [first, last] = [drawn[0], drawn.at(-1)];
  const before = beside === undefined ? lettersOf(l).at(-drawn.length - 1)?.x1 : l.rect.x1;
  const size = l.spans[0]?.size ?? 0;
  if (!/\p{L}{2}/u.test(words) || first === undefined || last === undefined || before === undefined || first.x0 - before < GAP * size) return null;
  return { words, amount, x0: l.rect.x0, base: l.base, size, ends: [first.x0, last.x1], point: drawn.findLast((c) => c.ch === "." || c.ch === ",")?.x0 ?? last.x1 };
}

/** The rows of a page that end in an amount, those of one list together. */
function listsOn(page: PageModel): Entry[][] {
  const lines = page.lines.filter((l) => l.dir === 0 && l.aslant !== true && !l.invisible).sort((a, b) => a.base - b.base || a.rect.x0 - b.rect.x0);
  const lists: Entry[][] = [];
  lines.forEach((l, k) => {
    const near = lines.slice(Math.max(0, k - 4), k + 5).filter((o) => o !== l && Math.abs(o.base - l.base) < 1);
    const beside = near.filter((o) => o.rect.x0 > l.rect.x1);
    const entry = near.length > 1 ? null : entryOf(l, beside[0]);
    if (entry === null) return;
    const list = lists.find((all) => {
      const last = all.at(-1);
      return last !== undefined && Math.abs(last.x0 - entry.x0) < 2 && entry.base - last.base > 0 && entry.base - last.base < PITCH * entry.size;
    });
    if (list === undefined) lists.push([entry]);
    else list.push(entry);
  });
  return lists;
}

/** How many places the values stand at. */
const places = (at: readonly number[]): number => [...at].sort((a, b) => a - b).filter((x, i, all) => i === 0 || x - (all[i - 1] ?? 0) > SAME).length;

/** No way of setting a column holds for the rows: each stands at a place of its own by all of them. */
const ragged = (list: readonly Entry[]): boolean =>
  list.filter((e) => SUM.test(e.amount)).length >= ROWS &&
  [(e: Entry) => e.ends[0], (e: Entry) => e.ends[1], (e: Entry) => (e.ends[0] + e.ends[1]) / 2, (e: Entry) => e.point].every((of) => {
    const n = places(list.map(of));
    return n >= ROWS && n >= APART * list.length;
  });

const raggedIn = ({ model }: PdfRead): Finding[] =>
  model.pages.flatMap((page) =>
    listsOn(page)
      .filter(ragged)
      .map((list): Finding => ({
        key: `ragged ${list.map((e) => e.words).join("|")}`,
        at: pageName(model, page),
        seen: `the amounts beside ${some(list.map((e) => `"${cut(e.words, 32)}"`))} stand out of line, each starting and ending at another place`,
        fix: "Set the amounts in a column of their own, their right ends at one place, not after a run of spaces",
        rank: 2,
      })),
  );

export const raggedAmounts = (at: PdfLook): Finding[] => fresh(at, raggedIn);
