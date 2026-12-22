// A Word file's lists of contents: one that names other headings than the text has, or gives them other numbers, and
// one whose page numbers cannot be right, as a program that writes the list and lays out no page leaves them, "1" on
// every line.
import type { OpenDocument } from "@agentic-office/contracts";
import { contentsHeld } from "../../core/contents/held.ts";
import { contentsListed, type ContentsListed, type ListedEntry } from "../../core/contents/entries.ts";
import { words as plainWords } from "../../core/contents/parted.ts";
import { attr, child, sectionProps, type WPara } from "../../core/index.ts";
import { withoutError } from "./error-texts.ts";
import { cut, listed as inWords, some, type Finding } from "./things.ts";
import { breaks, wordRead, type TextPara, type WordRead } from "./word-read.ts";
import { keptWords } from "./word-words.ts";

const NAMED = 3;
const more = (n: number): string => (n > NAMED ? ` and ${n - NAMED} more` : "");

/** The number an entry or a heading starts with; the stop that closes it, and what parts it from the words, is no part of it. */
const LEAD = /^\(?(\d+(?:\.\d+)*|\p{L}|[ivxlc]+|[IVXLC]+)[.):]*\s+(?=\S)/u;
interface Parted {
  readonly number: string;
  readonly words: string;
  /** The words as they compare. */
  readonly text: string;
  readonly level: number | null;
}
function apart({ words, level }: Pick<ListedEntry, "words" | "level">): Parted {
  const [lead = "", number = ""] = LEAD.exec(words) ?? [];
  const rest = words.slice(lead.length);
  return { number, words: rest, level, text: rest.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim() };
}

/** An entry's words, or a heading's, as they compare. */
export const headingText = (words: string): string => apart({ words, level: null }).text;

/** What a list of contents says that its headings do not: each kind of fault in words, by its kind; `are`: what it lists.
 *  `all`: every heading of the text, those of a level the list does not take too. */
function unlike(shows: readonly Parted[], wants: readonly Parted[], are: string, all: readonly Parted[]): Map<string, string> {
  const kept = keptWords(shows, wants);
  const [had, has] = [new Set(kept.map(([i]) => i)), new Set(kept.map(([, j]) => j))];
  const [extra, lacks] = [shows.filter((_, i) => !had.has(i)), wants.filter((_, j) => !has.has(j))];
  const known = (xs: readonly Parted[]) => (x: Parted): boolean => xs.some((y) => y.text === x.text);
  const [pairs, out] = [kept.map(([i, j]) => [shows[i] as Parted, wants[j] as Parted] as const), new Map<string, string>()];
  const say = <T>(kind: string, all: readonly T[], one: (x: T) => string, whole: (said: string) => string): void => {
    if (all.length > 0) out.set(kind, whole(`${all.slice(0, NAMED).map(one).join(", ")}${more(all.length)}`));
  };
  const quote = (x: Parted): string => `"${cut(x.words, 40)}"`;
  say("lacks", lacks.filter((x) => !known(extra)(x)), quote, (said) => `lacks ${said}`);
  const times = (xs: readonly Parted[], x: Parted): number => xs.filter((y) => y.text === x.text).length;
  const strange = extra.filter((x) => x.text !== "" && !known(lacks)(x) && times(shows, x) > times(all, x));
  say("lists", strange, quote, (said) => `lists ${said}, which ${strange.length === 1 ? `is no ${are}` : `are no ${are}s`} of the text`);
  say("place", extra.filter(known(lacks)), quote, (said) => `has ${said} in another place than the text`);
  const numbered = pairs.filter(([a, b]) => a.number !== "" && b.number !== "" && a.number !== b.number);
  say("number", numbered, ([a, b]) => `${quote(b)} ${a.number}, not ${b.number}`, (said) => `numbers ${said}`);
  say("level", pairs.filter(([a, b]) => a.level !== null && a.level !== b.level), ([, b]) => quote(b), (said) => `sets ${said} at another level than the ${are}`);
  return out;
}

/** The word before a caption's number, "Figure 3: Boats", which is no part of what tells it from the others. */
const LABEL = /^\p{L}+\.?\s+(?=\d)/u;

/** The faults of a list, by their kind. `r`: the file it stands in. */
function faultsOf(r: WordRead, { shows, wants, captions }: ContentsListed): Map<string, string> {
  const bare = (e: ListedEntry): Parted => apart({ ...e, words: captions === null ? e.words : e.words.replace(LABEL, "") });
  const headings = captions === null ? r.paras.flatMap((p) => (p.heading === null ? [] : [apart({ words: p.words, level: p.heading })])) : [];
  return unlike(shows.map((e) => bare({ ...e, words: withoutError(e.words) })), wants.map(bare), captions === null ? "heading" : "caption", headings);
}

function contentsStale(was: WordRead | null, now: WordRead): Finding[] {
  const held = was === null ? [] : contentsHeld(was.doc);
  const faults = (r: WordRead): { readonly of: string | null; readonly said: Map<string, string> }[] =>
    contentsListed(r.doc, held).map((c) => ({ of: c.captions, said: faultsOf(r, c) }));
  // A list that was wrong in one way before is its owner's to put right, and with none to go by a number may be one this
  // program counts otherwise than Word.
  const had = new Set(was === null ? ["number"] : faults(was).flatMap((f) => [...f.said.keys()]));
  return faults(now).flatMap((f, k): Finding[] => {
    const said = [...f.said].flatMap(([kind, words]) => (had.has(kind) ? [] : [words]));
    if (said.length === 0) return [];
    const [at, from] = f.of === null ? ["the contents list", "headings"] : [`the list of each ${f.of}`, "captions"];
    return [{ key: `contents stale ${k}`, at, seen: `it ${inWords(said)}`, fix: `Write its entries again from the ${from}, each with its page`, rank: 1 }];
  });
}

/** An entry of a list of contents that gives a page. */
interface Entry {
  readonly words: string;
  readonly page: number;
  /** It stands for none of the headings the list takes, which is said of the list itself. */
  readonly strange?: true;
}

/** The entries of a list that Word fills, but those with no page number. */
function filled({ shows, wants }: ContentsListed): Entry[] {
  const known = new Set(keptWords(shows.map(apart), wants.map(apart)).map(([i]) => i));
  return shows.flatMap(({ words, page }, i): Entry[] => (/^\d+$/u.test(page) ? [{ words, page: Number(page), ...(known.has(i) ? {} : { strange: true }) }] : []));
}

/** An entry typed as text: its words, a tab or a row of dots, and a number. */
const TYPED = /^(.+?)(?:\s*(?:⇥|[.…·]{3,}))+\s*(\d{1,4})$/u;

/** The lists typed as plain text, by lines one after another that each name a heading and a page. */
function typedLists(r: WordRead): Entry[][] {
  const headings = new Set(r.paras.filter((p) => p.heading !== null).map((p) => headingText(p.words)));
  const entry = (p: TextPara): Entry | null => {
    const [, words = "", page = ""] = TYPED.exec(p.body?.text.trim() ?? "") ?? [];
    return page !== "" && headings.has(headingText(plainWords(words))) ? { words: plainWords(words), page: Number(page) } : null;
  };
  const out: Entry[][] = [];
  let open: Entry[] = [];
  for (const p of r.paras) {
    const e = p.words === "" ? null : entry(p);
    if (e !== null) open.push(e);
    else if (p.words !== "") {
      if (open.length > 0) out.push(open);
      open = [];
    }
  }
  return open.length > 0 ? [...out, open] : out;
}

const listsOf = (r: WordRead): Entry[][] => [
  ...contentsListed(r.doc, []).filter((c) => c.captions === null).map(filled),
  ...typedLists(r),
];

/** Fewer entries than this on one page is a short list of a short file. */
const SEVERAL = 3;
/** A page holds no more words than this, so headings with more between them stand on two. */
export const PAGE = 700;

export const wordsIn = (p: TextPara): number => p.words.split(" ").filter((w) => w !== "").length;


/** Whether the headings a list names stand on two pages at least: a break between them, or more words than a page holds. */
export function spread(r: WordRead, list: readonly Pick<Entry, "words">[]): boolean {
  const named = new Set(list.map((e) => headingText(e.words)));
  const at = r.paras.filter((p) => p.heading !== null && named.has(headingText(p.words)));
  const [first, last] = [at[0], at.at(-1)];
  if (first === undefined || last === undefined) return false;
  const between = r.paras.slice(first.index + 1, last.index + 1);
  return between.some(({ para }) => breaks(para)) || between.reduce((n, p) => n + wordsIn(p), 0) > PAGE;
}

/** Whether a section counts its pages anew, so that a later page may give a lower number. */
const restarts = ({ view }: WordRead): boolean => {
  const n = view.wdoc.stories.find((s) => s.scope === "body")?.named;
  return n !== undefined && sectionProps(n).some((sect) => attr(n, child(n, sect, "w:pgNumType"), "w", "start") !== undefined);
};

/** What is wrong with a list's page numbers, null for nothing that shows without a layout. */
function wrongPages(r: WordRead, list: readonly Entry[]): string | null {
  const [first] = list;
  if (first === undefined || list.length < SEVERAL) return null;
  if (list.every((e) => e.page === first.page)) return spread(r, list) ? `each of its ${list.length} entries gives page ${first.page}, and they stand on several` : null;
  if (restarts(r)) return null;
  const back = list.findIndex((e, k) => k > 0 && e.page < (list[k - 1]?.page ?? 0));
  const before = list[back - 1];
  if (before === undefined) return null;
  const behind = list.slice(back).filter((e) => e.page < before.page);
  const pages = [...Map.groupBy(behind, (e) => e.page)].map(([page, all]) => `page ${page} for ${some(all.map((e) => `"${cut(e.words, 40)}"`))}`);
  return `it gives ${inWords(pages)}, which come${behind.length === 1 ? "s" : ""} after "${cut(before.words, 40)}" on page ${before.page}`;
}

export function contentsFindings(was: WordRead | null, now: WordRead): Finding[] {
  const before = was === null ? [] : listsOf(was).map((l) => wrongPages(was, l));
  const pages = listsOf(now).flatMap((l, k): Finding[] => {
    const seen = wrongPages(now, l);
    if (seen === null || (before[k] ?? null) !== null) return [];
    return [{ key: `contents pages ${k}`, at: "the contents list", seen, fix: "Write the page each heading stands on, or have Word update the list, as it numbers its pages", rank: 1 }];
  });
  return [...contentsStale(was, now), ...pages];
}

/** An entry with the words of its heading as they compare, and the page it gives. */
export interface PagedEntry {
  readonly words: string;
  readonly text: string;
  readonly page: number;
}
/** A file's lists of contents whose pages a layout can weigh, and whether its page numbers start anew somewhere. */
export interface PagedContents {
  readonly restarts: boolean;
  /** Each list; empty for one whose pages are wrong whatever the layout. */
  readonly lists: readonly (readonly PagedEntry[])[];
}
export function pagedContents(doc: OpenDocument): PagedContents {
  const r = wordRead(doc);
  const paged = ({ words, page }: Entry): PagedEntry => ({ words, page, text: headingText(words) });
  return { restarts: restarts(r), lists: listsOf(r).map((l) => (wrongPages(r, l) === null ? l.filter((e) => e.strange !== true).map(paged) : [])) };
}
