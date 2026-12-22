// book.md's lines as the agent left them: each the number and the name it gives and how its sheet shows and prints. A
// line with a word no sheet's line takes is refused and held, so its sheet stays as it is.
import { columnNumber } from "@agentic-office/types";
import { pageRead, pagesRead } from "../../core/printing/index.ts";
import { NO_PRINT } from "../../core/sml/index.ts";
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

/** The forms a line takes, for a refusal. */
const FORMS =
  'hidden, frozen at A5, prints row 1 atop each page, prints column A at the left of each page, one page wide, landscape, A4 (or Letter, Legal, A3), one page tall or 2 pages tall, scale 80%, margins 0.5 in, prints only A1:F40, header "&CStock", footer "&CPage &P of &N", centred across the page, gridlines printed';

/** A line's words, parted at each ` · ` outside quotes. */
function parted(text: string): string[] {
  const quotes: string[] = [];
  const bare = text.replace(/"(?:\\.|[^"\\])*"/gu, (q) => `"${quotes.push(q) - 1}"`);
  return bare.split(" · ").map((w) => w.replace(/"(\d+)"/gu, (_, n: string) => quotes[Number(n)] ?? "").trim());
}

/** The words after `name` as its sheet's look, or why they give none. */
function lookOf(words: readonly string[], name: string): Look | { readonly why: string } {
  const look = {
    hidden: false,
    frozen: null as string | null,
    titleRows: null as Look["titleRows"],
    titleCols: null as Look["titleCols"],
    fitWidth: false,
    landscape: false,
    page: NO_PRINT.page,
  };
  for (const w of words) {
    const titles = TITLES.exec(w);
    const left = LEFT.exec(w);
    const page = pageRead(w);
    if (w === "hidden") look.hidden = true;
    else if (pagesRead(w, "wide") === 1) look.fitWidth = true;
    else if (w === "landscape") look.landscape = true;
    else if (w === "portrait") look.landscape = false;
    else if (w.startsWith("frozen at ")) look.frozen = w.slice(10).trim().toUpperCase();
    else if (titles !== null)
      look.titleRows = { first: Number(titles[1]), last: Number(titles[2] ?? titles[1]) };
    else if (left !== null && columnNumber(left[2] ?? left[1] ?? "") >= columnNumber(left[1] ?? ""))
      look.titleCols = {
        first: columnNumber(left[1] ?? ""),
        last: columnNumber(left[2] ?? left[1] ?? ""),
      };
    else if (page !== null) look.page = { ...look.page, ...page };
    else return { why: copyAsked(w, name) ?? `"${w}" is no word of a sheet's line: ${FORMS}` };
  }
  const { wide, tall, scale } = look.page;
  if (look.fitWidth && wide !== null)
    return { why: `it is to print both one page wide and ${wide} pages wide: write one of them` };
  if (scale !== null && (look.fitWidth || wide !== null || tall !== null))
    return {
      why: `a sheet prints at a scale or fitted to a number of pages, not both: take out \`scale ${scale}%\`, or the words that fit it to pages`,
    };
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
    const body = m === null ? t : (m[2] ?? "");
    const cut = body.indexOf(" · ");
    const name = (cut < 0 ? body : body.slice(0, cut)).trim();
    const look = lookOf(cut < 0 ? [] : parted(body.slice(cut + 3)), name);
    if ("why" in look) {
      held.push({ n: m === null ? null : Number(m[1]), name, line: k + 1 });
      problems.push({
        file: BOOK,
        line: k + 1,
        text: t,
        why: look.why,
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
