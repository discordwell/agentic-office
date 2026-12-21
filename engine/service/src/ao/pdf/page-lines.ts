// page-order.md read back as the page list a save writes: each `{anchor}` line is the file's own page, where it now
// stands, turned when the line ends `· turn right`, `· turn left` or `· turn over`; a line `all of "x.pdf"`,
// `pages 2-5 of "x.pdf"` or `page 3 of "x.pdf"` brings those pages in there. A line that brings in what is not there
// is left out with its reason and the rest is written. A line the save cannot read as either, a page listed twice,
// or no page left holds the whole list: nothing of it is written, since a page line read wrong would take a page out.
import type { PageTurn } from "@agentic-office/types";
import type { PageEntry } from "./pages.ts";

/** What the save found of a file a line names: its page count, or why its pages cannot come in. */
export type SourceRead = { readonly count: number } | "missing" | "encrypted" | "unreadable";

/** One page of the list, with the line that gave it. */
export interface ListedLine {
  readonly line: number;
  /** The file's own page number before the save; null for a page brought in. */
  readonly own: number | null;
  /** The file a page comes from when brought in; null for the file's own page. */
  readonly file: string | null;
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

const TURNS: Readonly<Record<string, PageTurn>> = { right: 90, left: 270, over: 180 };
const TURN = /\s*·\s*turn\s+(right|left|over)\s*$/iu;
const OWN = /^\{([^}\s]*)\}/u;
const BRING = /^(?:(all)|pages?\s+(\d+)(?:\s*[-–]\s*(\d+))?)\s+of\s+"([^"]+)"$/iu;

const FORMS =
  'a page line as page-order.md gave it, its {anchor} first, or a line `all of "other.pdf"`, `pages 2-5 of "other.pdf"` or `page 3 of "other.pdf"`';

const SOURCE_WHY: Readonly<Record<Exclude<SourceRead, { count: number }>, (name: string) => string>> =
  {
    missing: (name) =>
      `there is no PDF "${name}" in this file's folder: nothing was brought in from it. Put the PDF beside this file, or write its name as the folder lists it`,
    encrypted: (name) =>
      `"${name}" is encrypted, and ao does not read or change an encrypted PDF's pages: nothing was brought in from it. Give a copy of it saved without its password`,
    unreadable: (name) => `"${name}" does not read as a PDF: nothing was brought in from it`,
  };

/** The pages a bring-in line asks of a file of `count` pages, or why it cannot. */
function span(m: RegExpExecArray, count: number, name: string): number[] | string {
  if (m[1] !== undefined) return Array.from({ length: count }, (_, i) => i + 1);
  const from = Number(m[2]);
  const to = m[3] === undefined ? from : Number(m[3]);
  if (from < 1 || to < from)
    return `a span runs from its first page to its last, as \`pages 2-5 of "${name}"\``;
  if (to > count) {
    const asked = from === to ? `page ${from} is` : `pages ${from}-${to} are`;
    return `"${name}" has ${count} ${count === 1 ? "page" : "pages"}, so ${asked} not in it: nothing was brought in from it`;
  }
  return Array.from({ length: to - from + 1 }, (_, i) => from + i);
}

/** The files page-order.md's lines bring pages in from, by name, each once. */
export function namedFiles(text: string): string[] {
  const names = text.split("\n").flatMap((raw) => {
    const trimmed = raw.trim();
    const t = TURN.exec(trimmed);
    const m = BRING.exec(t === null ? trimmed : trimmed.slice(0, t.index).trim());
    return m === null ? [] : [m[4] ?? ""];
  });
  return [...new Set(names)];
}

/** page-order.md as the agent left it, against the layout's entries; `source` reads a file a line names. */
export function pageOrderDiff(
  text: string,
  entries: readonly PageEntry[],
  source: (name: string) => SourceRead,
): PageOrder {
  const byAnchor = new Map(entries.map((e) => [e.anchor, e]));
  const list: ListedLine[] = [];
  const problems: PageProblem[] = [];
  const seen = new Map<string, number>();
  for (const [i, raw] of text.split("\n").entries()) {
    const line = i + 1;
    const trimmed = raw.trim();
    if (trimmed === "" || trimmed.startsWith("#")) continue;
    const t = TURN.exec(trimmed);
    const turn = t === null ? 0 : (TURNS[(t[1] ?? "").toLowerCase()] ?? 0);
    const body = t === null ? trimmed : trimmed.slice(0, t.index).trim();
    const own = OWN.exec(body);
    if (own !== null) {
      const anchor = own[1] ?? "";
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
          why: `line ${twice} lists page ${e.page} too: a page is listed once, where it goes`,
          whole: true,
        });
      else {
        seen.set(anchor, line);
        list.push({ line, own: e.page, file: null, page: e.page, turn });
      }
      continue;
    }
    const m = BRING.exec(body);
    if (m === null) {
      problems.push({ line, name: short(trimmed), why: `not a line the save reads: write ${FORMS}`, whole: true });
      continue;
    }
    const name = m[4] ?? "";
    const read = source(name);
    const pages = typeof read === "string" ? SOURCE_WHY[read](name) : span(m, read.count, name);
    if (typeof pages === "string") {
      problems.push({ line, name: trimmed, why: pages, whole: false });
      continue;
    }
    for (const page of pages) list.push({ line, own: null, file: name, page, turn });
  }
  if (list.length === 0 && !problems.some((p) => p.whole))
    problems.push({
      line: null,
      name: "page-order.md",
      why: "no page is left in it, and a PDF has one page at least: nothing was written. Keep the line of each page the file keeps",
      whole: true,
    });
  const changed =
    list.length !== entries.length ||
    list.some((l, i) => l.own !== i + 1 || l.turn !== 0);
  return { list, problems, changed };
}

const short = (s: string): string => (s.length <= 60 ? s : `${s.slice(0, 59).trimEnd()}…`);
