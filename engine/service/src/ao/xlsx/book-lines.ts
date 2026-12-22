// book.md's lines as the agent left them: each the number and the name it gives and how its sheet shows and prints. A
// line with a word no sheet's line takes is refused and held, so its sheet stays as it is.
import { columnNumber } from "@agentic-office/types";
import { bookLine, type SheetLine } from "./book.ts";
import type { Problem, SheetEdit } from "./edits.ts";

export type Look = Omit<SheetLine, "n" | "name">;
export type Held = Pick<Line, "n" | "name" | "line">;
/** A line of book.md: the number and the name it gives, and how the sheet shows and prints. */
export interface Line {
  readonly line: number;
  readonly n: number | null;
  readonly name: string;
  readonly look: Look;
  readonly text: string;
}

export const BOOK = "book.md";
const TITLES = /^prints rows? (\d+)(?: to (\d+))? atop each page$/u;
const LEFT = /^prints columns? ([A-Z]{1,3})(?: to ([A-Z]{1,3}))? at the left of each page$/iu;

/** The words after a name as a sheet's look, or the first word no form takes. */
function lookOf(words: readonly string[]): Look | string {
  const look = {
    hidden: false,
    frozen: null as string | null,
    titleRows: null as Look["titleRows"],
    titleCols: null as Look["titleCols"],
    fitWidth: false,
    landscape: false,
  };
  for (const w of words) {
    const titles = TITLES.exec(w);
    const left = LEFT.exec(w);
    if (w === "hidden") look.hidden = true;
    else if (w === "one page wide") look.fitWidth = true;
    else if (w === "landscape") look.landscape = true;
    else if (w.startsWith("frozen at ")) look.frozen = w.slice(10).trim().toUpperCase();
    else if (titles !== null)
      look.titleRows = { first: Number(titles[1]), last: Number(titles[2] ?? titles[1]) };
    else if (left !== null) {
      const [a, z] = [columnNumber(left[1] ?? ""), columnNumber(left[2] ?? left[1] ?? "")];
      if (z < a) return w;
      look.titleCols = { first: a, last: z };
    } else return w;
  }
  return look;
}

/** What a sheet's line that asks for a copy of another is answered with: the lines that make one; null for other words. */
function copyAsked(word: string, name: string): string | null {
  const of = /^(?:copy|duplicate) of "?(.+?)"?$/iu.exec(word)?.[1];
  if (of === undefined) return null;
  return `a sheet is not copied on its line: write the line as \`${name}\` alone, copy sheets/${of}.md to sheets/${name}.md, and in format.md the lines under \`## ${of}\` to a \`## ${name}\` at its end. Conditional formats and merged cells do not come with them, and charts are added in charts.md`;
}

/** The file's sheet lines; `held` takes each line refused, whose sheet stays as it is. */
export function linesOf(text: string, problems: Problem[], held: Held[]): Line[] {
  const out: Line[] = [];
  for (const [k, raw] of text.replace(/\n$/u, "").split("\n").entries()) {
    const t = raw.trim();
    if (t === "" || t.startsWith("#")) continue;
    const m = /^(\d+)\.\s+(.*)$/u.exec(t);
    const [name = "", ...words] = (m === null ? t : (m[2] ?? "")).split(" · ").map((w) => w.trim());
    const look = lookOf(words);
    if (typeof look === "string") {
      held.push({ n: m === null ? null : Number(m[1]), name, line: k + 1 });
      problems.push({
        file: BOOK,
        line: k + 1,
        text: t,
        why:
          copyAsked(look, name) ??
          `"${look}" is no word of a sheet's line: hidden, frozen at A5, prints row 1 atop each page, prints column A at the left of each page, one page wide, landscape`,
      });
      continue;
    }
    out.push({ line: k + 1, n: m === null ? null : Number(m[1]), name, look, text: t });
  }
  return out;
}

export const from = (l: Line | null, base: SheetLine | null): SheetEdit["from"] => ({
  file: BOOK,
  lines: l === null ? [] : [l.line],
  before: base === null ? "" : bookLine(base),
  after: l?.text ?? "",
});
