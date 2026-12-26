// Lines of a PDF's page that stand in one another without lying on one baseline: a title of 24 pt whose lines are 12 pt
// apart, as ReportLab sets one whose style names a `fontSize` and no `leading`, or the text under such a title that
// begins in its foot. What lies on one height is another's to name (pdf-overprint.ts). Each letter is taken as high as
// its shape is, so that lines set close whose letters keep clear of one another are none.
import type { PageModel, TextSpan } from "../../core/pdf/read/index.ts";
import type { Faces } from "./pdf-put-in.ts";
import { behind, lettersOf, type Letter } from "./pdf-overprint.ts";
import { cut, type Finding } from "./things.ts";

/** How far up from the baseline and down from it letters reach, in shares of their size. */
const UP = { tall: 0.68, low: 0.48 };
const DOWN = 0.19;
const TALL = /[\p{Lu}\p{Nd}bdfhkltß]/u;
const LONG = /[gjpqyQ]/u;
const topOf = (l: Letter): number => l.base - (TALL.test(l.c) ? UP.tall : UP.low) * l.size;
const footOf = (l: Letter): number => l.base + (LONG.test(l.c) ? DOWN * l.size : 0);
/** How deep two letters stand in one another to be seen so, and how much of the narrower one's width they share. */
const DEEP = 0.05;
const SHARED = 0.3;
/** Letters that do so from which on the lines are not to be read well, and the share of the shorter line's. */
const LEAST = 4;
const PART = 0.1;

/** What stands on one baseline in one size: lines set too close are read as one, whose spans take turns. */
interface Row {
  readonly text: string;
  readonly letters: readonly Letter[];
  readonly size: number;
  readonly base: number;
}
/** The room between two spans from which on it parts words, as a share of the size. */
const GAP = 0.15;
const textOf = (spans: readonly TextSpan[]): string =>
  spans.reduce((said, s, i) => {
    const room = (s.xs[0] ?? 0) - (spans[i - 1]?.xs.at(-1) ?? Number.POSITIVE_INFINITY);
    return `${said}${room > GAP * s.size && !said.endsWith(" ") ? " " : ""}${s.text}`;
  }, "").trim();

const rowsOn = (page: PageModel, faceOf: Faces): Row[] =>
  page.lines.filter((l) => l.covered.length === 0).flatMap((l) =>
    [...Map.groupBy(l.spans, (s) => `${s.size.toFixed(1)} ${s.rise.toFixed(1)}`).values()].flatMap((spans): Row[] => {
      const letters = lettersOf({ ...l, spans }, faceOf);
      const [first] = letters;
      return first === undefined ? [] : [{ text: textOf(spans), letters, size: first.size, base: first.base }];
    }),
  );

/** Baselines nearer than this share of the smaller size are one height, whose words pdf-overprint.ts reads. */
const LEVEL = 0.12;

const meets = (a: Letter, b: Letter): boolean => {
  const [up, down] = a.base <= b.base ? [a, b] : [b, a];
  const deep = Math.min(footOf(up), footOf(down)) - Math.max(topOf(up), topOf(down));
  const shared = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0);
  return deep > DEEP * Math.min(a.size, b.size) && shared > SHARED * Math.min(a.x1 - a.x0, b.x1 - b.x0) && !behind(a, b) && !behind(b, a);
};

const inOneAnother = (upper: Row, lower: Row): boolean => {
  if (lower.base - lower.size > upper.base + upper.size * DOWN || lower.base - upper.base < LEVEL * Math.min(upper.size, lower.size)) return false;
  const count = upper.letters.filter((a) => lower.letters.some((b) => meets(a, b))).length;
  return count >= LEAST && count >= PART * Math.min(upper.letters.length, lower.letters.length);
};

/** The first two lines of a page that stand in one another; `old`: the page as it was, whose own such lines are left; `faceOf`: the new file's typefaces. */
export function crowded(at: string, page: PageModel, old: PageModel | null, faceOf: Faces): Finding[] {
  const had = new Set((old === null ? [] : rowsOn(old, faceOf)).map((r) => r.text));
  const rows = rowsOn(page, faceOf).toSorted((a, b) => a.base - b.base);
  for (const [k, upper] of rows.entries()) {
    const lower = rows.slice(k + 1).find((o) => !(had.has(upper.text) && had.has(o.text)) && inOneAnother(upper, o));
    if (lower !== undefined)
      return [{ key: `crowded ${at}`, at, seen: `the lines "${cut(upper.text)}" and "${cut(lower.text)}" stand in one another`, fix: old === null ? "Set them further apart (ReportLab: a style that sets `fontSize` needs a `leading` of about 1.2 times it)" : "Set the new words clear of the others", rank: 1 }];
  }
  return [];
}
