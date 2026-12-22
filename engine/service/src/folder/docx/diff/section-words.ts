// A section's [ ] words read as a page setup, in the forms render/sections.ts writes and a few more a writer may use:
// a paper by name or in points, centimetres, millimetres or inches, how it lies, the margins, of every side or of one
// in a word of its own ("top 10 pt"), the text columns, the number its pages start from, and whether its header and
// its footer are its own or the section before's.
import { POINTS_IN } from "@agentic-office/contracts/marks";
import type { HeadersAndFooters, PageLayout, PageSetup } from "@agentic-office/types";
import { FIRST_PAGE, NUMBERS_FROM, PAPERS } from "../render/sections.ts";

type Link = "linked" | "own";
export interface SetupWords extends PageLayout {
  /** What its header words say: the section before's, or its own; absent when its line says nothing of it. */
  readonly header?: Link;
  readonly footer?: Link;
  /** "different first page": Word's Different First Page. */
  readonly firstPage?: true;
  /** "page numbers from N": the section's pages are numbered from N. */
  readonly numbersFrom?: number;
}

const UNITS: Readonly<Record<string, number>> = { ...POINTS_IN, '"': 72 };
const LENGTH = /^(\d+(?:[.,]\d+)?)\s*(pt|cm|mm|in|")$/iu;
const SIDES = ["top", "right", "bottom", "left"] as const;
type Side = (typeof SIDES)[number];

/** A length in points, or null. */
function points(text: string): number | null {
  const m = LENGTH.exec(text.trim());
  if (m === null) return null;
  return (
    Math.round(
      Number((m[1] ?? "0").replace(",", ".")) * (UNITS[(m[2] ?? "pt").toLowerCase()] ?? 1) * 10,
    ) / 10
  );
}

const LIES = /^(?:(.+?)\s+)?(portrait|landscape)$/iu;
/** "page numbers from 1": a restart's number, up to Word's largest. */
const NUMBERS = new RegExp(`^${NUMBERS_FROM} (\\d{1,5})$`, "iu");

/** "A4 landscape", "Letter", "landscape", "612 × 792 pt": a paper and how it lies. */
function paperOf(word: string): Pick<SetupWords, "paper" | "orientation"> | null {
  const lies = LIES.exec(word);
  const size = (lies === null ? word : (lies[1] ?? "")).trim();
  const orientation = lies?.[2]?.toLowerCase() as SetupWords["orientation"] | undefined;
  const named = PAPERS.find(([name]) => name.toLowerCase() === size.toLowerCase());
  const dims = /^(\d+(?:[.,]\d+)?)\s*[×x]\s*(\d+(?:[.,]\d+)?)\s*(pt|cm|mm|in|")$/iu.exec(size);
  const lay = orientation === undefined ? {} : { orientation };
  if (size === "") return orientation === undefined ? null : lay;
  if (named !== undefined) return { paper: [named[1] / 20, named[2] / 20], ...lay };
  if (dims === null) return null;
  const w = points(`${dims[1] ?? ""} ${dims[3] ?? ""}`);
  const h = points(`${dims[2] ?? ""} ${dims[3] ?? ""}`);
  if (w === null || h === null || w <= 0 || h <= 0) return null;
  const implied =
    w === h ? {} : { orientation: w > h ? ("landscape" as const) : ("portrait" as const) };
  return { paper: [w, h], ...implied, ...lay };
}

const NAMED = `(?:${SIDES.join("|")})(?:\\s+and\\s+(?:${SIDES.join("|")}))*`;
const SIDE_LAST = new RegExp(`^(.+?)\\s+(${NAMED})(?:\\s+margins?)?$`, "iu");
const SIDE_FIRST = new RegExp(`^(${NAMED})(?:\\s+margins?)?\\s+(.+)$`, "iu");

/** "10 pt top and bottom", "top and bottom 10 pt" or "top margin 10 pt": the margin of each side it names, or null. */
function sideMargins(word: string): SetupWords["margins"] | null {
  const last = SIDE_LAST.exec(word);
  const first = SIDE_FIRST.exec(word);
  const [sides, size] = last !== null ? [last[2], last[1]] : [first?.[1], first?.[2]];
  const value = points(size ?? "");
  if (sides === undefined || value === null) return null;
  return Object.fromEntries(sides.toLowerCase().split(/\s+and\s+/u).map((s) => [s, value]));
}

/** "margins 72 pt", "margins 72 pt top, 54 pt right", "margins 2 cm top and bottom": each side named. */
function marginsOf(word: string): SetupWords["margins"] | null {
  const m = /^margins?\s+(.+)$/iu.exec(word);
  if (m === null) return null;
  let out: SetupWords["margins"] = {};
  for (const part of (m[1] ?? "").split(",").map((x) => x.trim())) {
    const all = points(part);
    const named =
      all === null ? sideMargins(part) : { top: all, right: all, bottom: all, left: all };
    if (named === null) return null;
    out = { ...out, ...named };
  }
  return out;
}

/** Each word that says whose header or footer a section shows, and what it says of each. */
const LINKS: ReadonlyMap<string, Pick<SetupWords, "header" | "footer">> = new Map([
  ["header and footer as the section before", { header: "linked", footer: "linked" }],
  ["header as the section before", { header: "linked" }],
  ["footer as the section before", { footer: "linked" }],
  ["own header and footer", { header: "own", footer: "own" }],
  ["own header", { header: "own" }],
  ["own footer", { footer: "own" }],
]);

/** The words a section's [ ] holds as a page setup, and the first word that names none (null: every word reads). */
export function readSetupWords(meta: readonly string[]): {
  readonly words: SetupWords;
  readonly wrong: string | null;
} {
  let words: SetupWords = {};
  // A side's margin in words of its own is that side's, before the word for every side or after it.
  let sides: SetupWords["margins"] = {};
  for (const raw of meta) {
    const m = raw.trim();
    const link = LINKS.get(m.toLowerCase());
    if (link !== undefined) {
      words = { ...words, ...link };
      continue;
    }
    if (m.toLowerCase() === FIRST_PAGE) {
      words = { ...words, firstPage: true };
      continue;
    }
    const from = NUMBERS.exec(m)?.[1];
    if (from !== undefined && Number(from) <= 32767) {
      words = { ...words, numbersFrom: Number(from) };
      continue;
    }
    const side = sideMargins(m);
    if (side !== null) {
      sides = { ...sides, ...side };
      continue;
    }
    const columns = /^(\d+) columns?$|^columns? (\d+)$/iu.exec(m);
    const paper = columns === null ? paperOf(m) : null;
    const margins = columns === null && paper === null ? marginsOf(m) : null;
    if (columns !== null) words = { ...words, columns: Number(columns[1] ?? columns[2]) };
    else if (paper !== null) words = { ...words, ...paper };
    else if (margins !== null) words = { ...words, margins: { ...words.margins, ...margins } };
    else return { words, wrong: m };
  }
  const margins = { ...words.margins, ...sides };
  return { words: Object.keys(margins).length === 0 ? words : { ...words, margins }, wrong: null };
}

/** The page a new section break's words ask for, its link words aside. */
export function asSetup(w: SetupWords): PageLayout {
  return {
    ...(w.orientation === undefined ? {} : { orientation: w.orientation }),
    ...(w.paper === undefined ? {} : { paper: w.paper }),
    ...(w.margins === undefined ? {} : { margins: w.margins }),
    ...(w.columns === undefined ? {} : { columns: w.columns }),
  };
}

const samePaper = (a: readonly [number, number], b: readonly [number, number]): boolean => {
  const [x, y] = [[...a].sort((p, q) => p - q), [...b].sort((p, q) => p - q)];
  return Math.abs((x[0] ?? 0) - (y[0] ?? 0)) < 0.6 && Math.abs((x[1] ?? 0) - (y[1] ?? 0)) < 0.6;
};

/** The kinds whose words turned to `to`, as set_section names them: a header, a footer, or both (true). */
function turned(was: SetupWords, now: SetupWords, to: Link): { readonly k?: HeadersAndFooters } {
  const header = now.header === to && was.header !== to;
  const footer = now.footer === to && was.footer !== to;
  if (header && footer) return { k: true };
  return header ? { k: "header" } : footer ? { k: "footer" } : {};
}

/**
 * What a section line's words change from its base line's: only the fields the words wrote anew. Own words a line
 * gains ask for the section's own (a copy, set_section `own`); words that turn own to the section before's link it.
 */
export function changedSetup(was: SetupWords, now: SetupWords): PageSetup {
  const margins: { -readonly [K in Side]?: number } = {};
  for (const s of SIDES) {
    const v = now.margins?.[s];
    if (v !== undefined && v !== was.margins?.[s]) margins[s] = v;
  }
  const own = turned(was, now, "own").k;
  const owned: SetupWords = { header: was.header ?? "own", footer: was.footer ?? "own" };
  const linked = turned(owned, now, "linked").k;
  return {
    ...(now.orientation === undefined || now.orientation === was.orientation
      ? {}
      : { orientation: now.orientation }),
    ...(now.paper === undefined || (was.paper !== undefined && samePaper(now.paper, was.paper))
      ? {}
      : { paper: now.paper }),
    ...(Object.keys(margins).length === 0 ? {} : { margins }),
    ...(now.columns === undefined || now.columns === (was.columns ?? 1)
      ? {}
      : { columns: now.columns }),
    ...(linked === undefined ? {} : { linked }),
    ...(own === undefined ? {} : { own }),
    ...(now.firstPage === was.firstPage ? {} : { firstPage: now.firstPage === true }),
    ...(now.numbersFrom === was.numbersFrom ? {} : { pageNumbersFrom: now.numbersFrom ?? null }),
  };
}

const START_SAID: Readonly<Record<string, string>> = {
  nextPage: "a new page",
  continuous: "the same page",
  evenPage: "the next even page",
  oddPage: "the next odd page",
};

/** A page setup in the folder's words, for a receipt: "landscape · margins 72 pt". */
export function setupSaid(s: PageSetup): string {
  const m = s.margins;
  const sides =
    m === undefined ? [] : SIDES.flatMap((k) => (m[k] === undefined ? [] : [`${m[k]} pt ${k}`]));
  const even = m !== undefined && SIDES.every((k) => m[k] === m.top) ? m.top : undefined;
  const margins =
    even !== undefined
      ? [`margins ${even} pt`]
      : sides.length === 0
        ? []
        : [`margins ${sides.join(", ")}`];
  return [
    ...(s.paper === undefined ? [] : [paperSaid(s.paper)]),
    ...(s.orientation === undefined ? [] : [s.orientation]),
    ...margins,
    ...(s.columns === undefined ? [] : [`${s.columns} ${s.columns === 1 ? "column" : "columns"}`]),
    ...(s.linked === undefined ? [] : [`${kindsSaid(s.linked)} as the section before`]),
    ...(s.own === undefined ? [] : [`own ${kindsSaid(s.own)}`]),
    ...(s.firstPage === undefined ? [] : [s.firstPage ? FIRST_PAGE : `no ${FIRST_PAGE}`]),
    ...(s.pageNumbersFrom === undefined ? [] : [numbersSaid(s.pageNumbersFrom)]),
  ].join(" · ");
}

/** A restart of a section's page numbers, or their going on, in a receipt's words. */
const numbersSaid = (from: number | null): string =>
  from === null ? "page numbers going on from the section before" : `${NUMBERS_FROM} ${from}`;

/** "header", "footer", or "header and footer" for true. */
export const kindsSaid = (k: HeadersAndFooters): string => (k === true ? "header and footer" : k);

/** A paper by its name where it has one, as the folder's line names it, else its sides in points. */
function paperSaid(paper: readonly [number, number]): string {
  const [short, long] = [Math.min(...paper), Math.max(...paper)];
  const named = PAPERS.find(
    ([, s, l]) => Math.abs(s / 20 - short) < 1 && Math.abs(l / 20 - long) < 1,
  );
  return named === undefined ? `${paper[0]} × ${paper[1]} pt paper` : named[0];
}

/** Where the lines after a new break go, in a receipt's words. */
export const startSaid = (start: string): string => START_SAID[start] ?? "a new page";
