// page-order.md read back as the page list a save writes: each `{anchor}` line is the file's own page, where it now
// stands, turned when the line ends `· turn right`, `· turn left` or `· turn over`, or says so in other words
// (page-turns.ts); a line `all of "x.pdf"`, `pages 2-5, 8 of "x.pdf"` or `page 3 of "x.pdf"` brings those pages in there,
// and `new page` a blank one (new-page.ts).
// A line that brings in what is not there is left out with its reason and the rest is written. A Word file, workbook
// or deck brought in is drawn as pages with the print settings written after it, `all of "talk.pptx" · 3 slides a
// page`, and its pages are the drawing's. A line the save cannot read as either, a page line that asks for something
// else, a page listed twice, or no page left holds the whole list: nothing of it is written, since a page line read
// wrong would take a page out.
import type { BlankPage, PageTurn, PrintSettings } from "@agentic-office/types";
import { pagesIn, spansOf, type PageSpan } from "../../core/pdf/pages/index.ts";
import { printKind, readPrint } from "../../print/index.ts";
import { newPageOf } from "./new-page.ts";
import { askedOn, turnOf } from "./page-turns.ts";
import type { PageEntry } from "./pages.ts";

/**
 * What the save found of a file a line names: its page count (a drawn file's, as drawn), or why its pages cannot
 * come in, `refused` with what drawing it found, `nearest` with the names nearest to one that no file has.
 */
export type SourceRead =
  | { readonly count: number }
  | { readonly refused: string }
  | { readonly nearest: readonly string[] }
  | "encrypted"
  | "unreadable";

/** A file a line brings pages in from, with the print settings it is drawn with; null for a PDF. */
export interface Named {
  readonly name: string;
  readonly print: PrintSettings | null;
}

/** One page of the list, with the line that gave it. */
export interface ListedLine {
  readonly line: number;
  /** The file's own page number before the save; null for a page brought in or new. */
  readonly own: number | null;
  /** The file a page comes from when brought in; null for the file's own page and a new one. */
  readonly file: string | null;
  /** What a new page's line says of it, a page with nothing on it; null for a page there is. */
  readonly blank: BlankPage | null;
  /** The print settings a Word file, workbook or deck brought in is drawn with; null for a PDF's page. */
  readonly print: PrintSettings | null;
  /** Its number in the file it is of; 0 for a new page. */
  readonly page: number;
  readonly turn: PageTurn;
}

/** A line not written: its number, its words and why, with what to write instead. */
export interface PageProblem {
  readonly line: number | null;
  readonly name: string;
  readonly why: string;
  /** It holds the whole list. */
  readonly whole: boolean;
}

export interface PageOrder {
  readonly list: readonly ListedLine[];
  readonly problems: readonly PageProblem[];
  /** The list differs from the file's pages as they are. */
  readonly changed: boolean;
}

const OWN = /^\{([^}\s]*)\}\s*/u;
const BRING = /^(?:all|pages?\s+([^"]+?))\s+of\s+"([^"]+)"\s*(·.*)?$/iu;
/** A turn written after a file's name with no `·` before it. */
const UNDOTTED = /^((?:all|pages?\s[^"]*)\s+of\s+"[^"]+")\s+([^·"]+)$/iu;
const TURN_FORMS = "`· turn right`, `· turn left` or `· turn over`";

const FORMS =
  'a page line as page-order.md gave it, its {anchor} first, or a line `all of "other.pdf"`, `pages 2-5 of "other.pdf"` or `page 3 of "other.pdf"`, or `new page`';

/** Why nothing comes in from a file that is not there, with the names nearest to its. */
function missingWhy(name: string, nearest: readonly string[]): string {
  const what = printKind(name) === null ? "PDF" : "file";
  const names = nearest.length === 0 ? "" : `. The nearest names there are: ${nearest.map((n) => `"${n}"`).join(", ")}`;
  const where = /[\\/]/u.test(name) ? "" : " in this file's folder";
  return `there is no ${what} "${name}"${where}: nothing was brought in from it. Write its name, or its path from this file's folder${names}`;
}

const SOURCE_WHY: Readonly<Record<Extract<SourceRead, string>, (name: string) => string>> =
  {
    encrypted: (name) =>
      `"${name}" is encrypted, and ao does not read or change an encrypted PDF's pages: nothing was brought in from it. Give a copy of it saved without its password`,
    unreadable: (name) => `"${name}" does not read as a PDF: nothing was brought in from it`,
  };

/** A bring-in line, its turn, and the words after the file's name that ask for no turn. */
interface Bring {
  readonly name: string;
  readonly pages: readonly PageSpan[];
  readonly turn: PageTurn;
  readonly words: string;
}

/** The line as one that brings pages in, or null when it is none. */
function bringOf(line: string): Bring | null {
  const undotted = UNDOTTED.exec(line);
  const m = BRING.exec(undotted !== null && turnOf(undotted[2] ?? "") !== null ? `${undotted[1]} · ${undotted[2]}` : line);
  const pages = m === null || m[1] === undefined ? [{ from: 1, to: null }] : spansOf(m[1]);
  if (m === null || pages === null) return null;
  const parts = (m[3] ?? "").split("·").map((p) => p.trim()).filter((p) => p !== "");
  const turns = parts.flatMap((p) => turnOf(p) ?? []);
  return { name: m[2] ?? "", pages, turn: turns.at(-1) ?? 0, words: parts.filter((p) => turnOf(p) === null).join(" · ") };
}

/** A bring-in line's file and print settings, or why the settings are not read. */
function namedOf({ name, words }: Bring): Named | string {
  const kind = printKind(name);
  if (kind === null)
    return words.trim() === ""
      ? { name, print: null }
      : `print settings are for a Word file, workbook or deck, and a PDF's pages come as they are: write \`all of "${name}"\`, with nothing after it but a turn, ${TURN_FORMS}`;
  const read = readPrint(kind, words);
  return read.ok ? { name, print: read.settings } : read.why;
}

/** The files page-order.md's lines bring pages in from, each with its print settings, each once. */
export function namedFiles(text: string): Named[] {
  const out = new Map<string, Named>();
  for (const raw of text.split("\n")) {
    const bring = bringOf(raw.trim());
    const named = bring === null ? null : namedOf(bring);
    if (named !== null && typeof named !== "string") out.set(namedKey(named), named);
  }
  return [...out.values()];
}

/** A file and its print settings as one key. */
export const namedKey = (n: Named): string =>
  n.print === null ? n.name : `${n.name}\u0000${JSON.stringify(n.print)}`;

/** The turn a page's own line asks for, against the line as it was laid out, or why what it asks for is not done. */
function ownTurn(line: string, laid: string): PageTurn | string {
  const asks = askedOn(line, laid);
  const turns = asks.flatMap((a) => turnOf(a) ?? []);
  const other = asks.find((a) => turnOf(a) === null);
  if (other !== undefined)
    return `"${short(other)}" is not something a page line does: a page is moved, taken out, or turned with ${TURN_FORMS} at the line's end, and its other words stay as page-order.md gave them`;
  return turns.length > 1 ? `it asks for ${turns.length} turns: write one, ${TURN_FORMS}` : (turns[0] ?? 0);
}

/**
 * page-order.md as the agent left it, against the layout's entries and its text `laid`; `source` reads a file a line
 * names.
 */
export function pageOrderDiff(
  text: string,
  laid: string,
  entries: readonly PageEntry[],
  source: (named: Named) => SourceRead,
): PageOrder {
  const laidLines = new Map(
    laid.split("\n").flatMap((l) => {
      const own = OWN.exec(l);
      return own === null ? [] : [[own[1] ?? "", l.slice(own[0].length)] as const];
    }),
  );
  const byAnchor = new Map(entries.map((e) => [e.anchor, e]));
  const list: ListedLine[] = [];
  const problems: PageProblem[] = [];
  const seen = new Map<string, number>();
  for (const [i, raw] of text.split("\n").entries()) {
    const line = i + 1;
    const trimmed = raw.trim();
    if (trimmed === "" || trimmed.startsWith("#")) continue;
    const own = OWN.exec(trimmed);
    if (own !== null) {
      const anchor = own[1] ?? "";
      const turn = ownTurn(trimmed.slice(own[0].length), laidLines.get(anchor) ?? "");
      const e = byAnchor.get(anchor);
      const twice = seen.get(anchor);
      if (e === undefined)
        problems.push({
          line,
          name: `{${anchor}}`,
          why: `no page of this file has the anchor {${anchor}}: write ${FORMS}`,
          whole: true,
        });
      else if (twice !== undefined)
        problems.push({
          line,
          name: `page ${e.page}`,
          why: `line ${twice} lists page ${e.page} too: a page's own line goes in once, where the page goes, and a second copy of it is a line \`page ${e.page} of\` with this file's name in quotes`,
          whole: true,
        });
      else if (typeof turn === "string") problems.push({ line, name: `page ${e.page}`, why: turn, whole: true });
      else {
        seen.set(anchor, line);
        list.push({ line, own: e.page, file: null, blank: null, print: null, page: e.page, turn });
      }
      continue;
    }
    const blank = newPageOf(trimmed);
    if (typeof blank === "string") {
      problems.push({ line, name: short(trimmed), why: blank, whole: true });
      continue;
    }
    if (blank !== null) {
      list.push({ line, own: null, file: null, blank, print: null, page: 0, turn: 0 });
      continue;
    }
    const bring = bringOf(trimmed);
    if (bring === null) {
      problems.push({ line, name: short(trimmed), why: `not a line the save reads: write ${FORMS}`, whole: true });
      continue;
    }
    const named = namedOf(bring);
    if (typeof named === "string") {
      problems.push({ line, name: trimmed, why: named, whole: false });
      continue;
    }
    const name = named.name;
    const read = source(named);
    const pages =
      typeof read === "string"
        ? SOURCE_WHY[read](name)
        : "nearest" in read
          ? missingWhy(name, read.nearest)
        : "refused" in read
          ? read.refused
          : pagesIn(bring.pages, read.count, `"${name}"`);
    if (typeof pages === "string") {
      const why = typeof read === "object" && "count" in read ? `${pages}: nothing was brought in from it` : pages;
      problems.push({ line, name: trimmed, why, whole: false });
      continue;
    }
    for (const page of pages) list.push({ line, own: null, file: name, blank: null, print: named.print, page, turn: bring.turn });
  }
  if (list.length === 0 && !problems.some((p) => p.whole))
    problems.push({
      line: null,
      name: "",
      why: "no page is left in it, and a PDF has one page at least. Keep the line of each page the file keeps",
      whole: true,
    });
  const changed =
    list.length !== entries.length ||
    list.some((l, i) => l.own !== i + 1 || l.turn !== 0);
  return { list, problems, changed };
}

const short = (s: string): string => (s.length <= 60 ? s : `${s.slice(0, 59).trimEnd()}…`);
