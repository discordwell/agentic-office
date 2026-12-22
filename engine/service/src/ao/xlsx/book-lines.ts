// book.md's lines as the agent left them: each the number and the name it gives, the sheet it is a copy of where it
// says one, and how its sheet shows and prints. A line with a word no sheet's line takes is refused and held, so its
// sheet stays as it is.
import { columnNumber, parseA1 } from "@agentic-office/types";
import { pageRead, pagesRead } from "../../core/printing/index.ts";
import { NO_PRINT } from "../../core/sml/index.ts";
import { bookLine, OPENS, type SheetLine } from "./book.ts";
import { bookTyped } from "./typed-book.ts";
import type { Problem, SheetEdit } from "./edits.ts";

export type Look = Omit<SheetLine, "n" | "name">;
export type Held = Pick<Line, "n" | "name" | "line">;
/** `copy of April, figures empty`: the sheet a new one is a copy of, and whether its typed numbers are emptied. */
export interface CopyOf {
  readonly of: string;
  readonly empty: boolean;
}
/** A line of book.md: the number and the name it gives, and how the sheet shows and prints. */
export interface Line {
  readonly line: number;
  readonly n: number | null;
  readonly name: string;
  readonly look: Look;
  readonly copy: CopyOf | null;
  readonly text: string;
}

export const BOOK = "book.md";
const TITLES = /^prints rows? (\d+)(?: to (\d+))? atop each page$/u;
const LEFT = /^prints columns? ([A-Z]{1,3})(?: to ([A-Z]{1,3}))? at the left of each page$/iu;

/** The forms a line takes, for a refusal. */
const FORMS =
  'hidden, frozen at A5, prints row 1 atop each page, prints column A at the left of each page, one page wide, landscape, A4 (or Letter, Legal, A3), one page tall or 2 pages tall, scale 80%, margins 0.5 in, prints only A1:F40, header "&CStock", footer "&CPage &P of &N", centred across the page, gridlines printed, opens here on the one sheet the file opens on; and on a new sheet\'s line copy of April, or copy of April, figures empty';

const EMPTY = String.raw`(?:with )?(?:(?:the|its|all) )?figures (?:empty|emptied)`;
const COPY = new RegExp(String.raw`^(?:an? )?(?:copy|duplicate) of (.+?)(,? ${EMPTY})?$`, "iu");
const EMPTIED = new RegExp(`^${EMPTY}$`, "iu");

/** The words that make a sheet a copy, and the rest of the line's words. */
function copyOf(words: readonly string[]): {
  readonly copy: CopyOf | null;
  readonly rest: readonly string[];
} {
  const said = words.map((w) => COPY.exec(w)).find((m) => m !== null);
  if (said === undefined) return { copy: null, rest: words };
  const of = (said[1] ?? "").replace(/^(["'])(.*)\1$/u, "$2");
  return {
    copy: { of, empty: said[2] !== undefined || words.some((w) => EMPTIED.test(w)) },
    rest: words.filter((w) => w !== said[0] && !EMPTIED.test(w)),
  };
}

/** A line's words, parted at each ` · ` outside quotes. */
function parted(text: string): string[] {
  const quotes: string[] = [];
  const bare = text.replace(/"(?:\\.|[^"\\])*"/gu, (q) => `"${quotes.push(q) - 1}"`);
  return bare.split(" · ").map((w) => w.replace(/"(\d+)"/gu, (_, n: string) => quotes[Number(n)] ?? "").trim());
}

/** The words after a sheet's name as its look, or why they give none. */
function lookOf(words: readonly string[]): Look | { readonly why: string } {
  const look = {
    hidden: false,
    frozen: null as string | null,
    titleRows: null as Look["titleRows"],
    titleCols: null as Look["titleCols"],
    fitWidth: false,
    landscape: false,
    page: NO_PRINT.page,
    opens: false,
  };
  for (const w of words.map(bookTyped)) {
    const titles = TITLES.exec(w);
    const left = LEFT.exec(w);
    const page = pageRead(w);
    if (w === "hidden") look.hidden = true;
    else if (w === OPENS) look.opens = true;
    else if (pagesRead(w, "wide") === 1) look.fitWidth = true;
    else if (w === "landscape") look.landscape = true;
    else if (w === "portrait") look.landscape = false;
    else if (w.startsWith("frozen at ")) {
      look.frozen = w.slice(10).trim().toUpperCase();
      if (!parseA1(look.frozen).ok)
        return { why: `"${w}" names no cell of a sheet: write the first cell that scrolls, as frozen at B2 to keep row 1 and column A in view` };
    }
    else if (titles !== null)
      look.titleRows = { first: Number(titles[1]), last: Number(titles[2] ?? titles[1]) };
    else if (left !== null && columnNumber(left[2] ?? left[1] ?? "") >= columnNumber(left[1] ?? ""))
      look.titleCols = {
        first: columnNumber(left[1] ?? ""),
        last: columnNumber(left[2] ?? left[1] ?? ""),
      };
    else if (page !== null) look.page = { ...look.page, ...page };
    else return { why: `"${w}" is no word of a sheet's line: ${FORMS}` };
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

/** Words of a sheet's line as the folder writes them; null for text that is none. */
export function bookWords(text: string): string | null {
  const words = parted(text).map(bookTyped);
  return "why" in lookOf(words) ? null : words.join(" · ");
}

/** Whether a line with no sheet's number sets up a sheet and names none: one word with a capital, `Letter`, is a name. */
export const setsUp = (t: string): boolean => /\s|^[a-z]/u.test(t) && bookWords(t) !== null;

/** What a word of a sheet's line sets: its freeze, its paper, how many pages tall it prints. */
function setBy(word: string): string[] {
  if (/^(?:portrait|landscape)$/u.test(word)) return ["landscape"];
  const [none, look] = [lookOf([]), lookOf([bookTyped(word)])];
  if ("why" in look || "why" in none) return [];
  const { page, ...rest } = look;
  const { page: noPage, ...noRest } = none;
  const set = (a: object, b: object): string[] =>
    Object.entries(a).flatMap(([k, v]) => (JSON.stringify(v) === JSON.stringify(Reflect.get(b, k)) ? [] : [k]));
  return [...set(rest, noRest), ...set(page, noPage)].map((k) => (k === "fitWidth" ? "wide" : k));
}

/** A sheet's line with `words` in it, each in place of what set the same before. */
export function withBookWords(line: string, words: string): string {
  const [name = "", ...had] = parted(line);
  const given = parted(words);
  const sets = new Set(given.flatMap(setBy));
  return [name, ...had.filter((w) => !setBy(w).some((k) => sets.has(k))), ...given].join(" · ");
}

/** The file's sheet lines; `held` takes each line refused, whose sheet stays as it is. */
export function linesOf(text: string, problems: Problem[], held: Held[]): Line[] {
  const out: Line[] = [];
  for (const [k, raw] of text.replace(/\n$/u, "").split("\n").entries()) {
    const t = raw.trim();
    if (t === "" || t.startsWith("#")) continue;
    const m = /^(\d+)\.\s+(.*)$/u.exec(t);
    if (m === null && setsUp(t)) {
      problems.push({ file: BOOK, line: k + 1, text: t, why: `it names no sheet: write \` · ${bookWords(t) ?? t}\` at the end of the line of each sheet it is for` });
      continue;
    }
    const body = m === null ? t : (m[2] ?? "");
    const cut = body.indexOf(" · ");
    const called = (cut < 0 ? body : body.slice(0, cut)).trim();
    // A new sheet typed as an item of a list, `- Costs`.
    const name = m === null ? called.replace(/^[-*•+] +(?=\S)/u, "") : called;
    const { copy, rest } = copyOf(cut < 0 ? [] : parted(body.slice(cut + 3)));
    const look = lookOf(rest);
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
    out.push({ line: k + 1, n: m === null ? null : Number(m[1]), name, look, copy, text: t });
  }
  return out;
}

export const from = (l: Line | null, base: SheetLine | null): SheetEdit["from"] => ({
  file: BOOK,
  lines: l === null ? [] : [l.line],
  before: base === null ? "" : bookLine(base),
  after: l?.text ?? "",
});
