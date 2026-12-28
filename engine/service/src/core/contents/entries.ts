// The entries a table of contents should show: each paragraph its switches collect, in reading order, a table cell's
// and a block content control's included, as its list label, its words and its page number, the label parted from the
// words as the old entries do (parted.ts). A page a layout gave is written; else the one the heading's old entry showed
// (kept-pages.ts). A heading inside a control takes the control's first page, its own only where the control fits on
// that page, so it is counted as not checked. The table is current when its entries read so now, each at its level.
import type { OpenDocument } from "@agentic-office/contracts";
import type { ContentsHeld } from "@agentic-office/types";
import type { ViewBlock } from "../projection/model.ts";
import { replaceParts } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { paragraphStyleName, type StyleSheet } from "../styles/index.ts";
import type { Named, WDoc, WPara } from "../wml/index.ts";
import { attributesOf, spliceXml } from "../xml/index.ts";
import { tocFields, type TocField } from "./fields.ts";
import { keptWith } from "../kept.ts";
import { candidates, inPart, levelOf, titles, type Candidate, type Levelled } from "./headings.ts";
import { contentsHeld, contentsIn, heldFor, LISTED_UNDER, levelsHeld, NOTHING_HELD, numberShown } from "./held.ts";
import { keptPages } from "./kept-pages.ts";
import { parted, unnumbered as withoutNumber, words } from "./parted.ts";

export interface Entry {
  readonly level: number;
  /** Its number and words, in match notation: ⇥ a tab. */
  readonly words: string;
  /** Its page number; "" for an entry that shows none. */
  readonly page: string;
  /** The paragraph it stands for, by its token, and the block of the body it stands in. */
  readonly heading: number;
  readonly block: number;
}

export const entryText = (e: Entry): string => (e.page === "" ? e.words : `${e.words}⇥${e.page}`);

/** A field's wanted entries, and how many show a page number no layout checked though a layout was given. */
export interface Wanted {
  readonly entries: readonly Entry[];
  /** Entries whose heading sits inside a block content control. */
  readonly held: number;
  /** Entries on no page drawn, or in a section that numbers its pages in a form the core does not write. */
  readonly unnumbered: number;
}

const inRange = (range: readonly [number, number] | null, level: number | null): boolean =>
  range !== null && level !== null && level >= range[0] && level <= range[1];

/** A paragraph a table lists, and its level there. */
interface AtLevel {
  readonly c: Candidate;
  readonly level: number;
}
const listedBy = keptWith<readonly AtLevel[]>();
/** Those of the paragraphs that a table holding `held` lists. */
function listedAt(runs: readonly Levelled[], held: ContentsHeld): AtLevel[] {
  const [level, by] = [levelsHeld(held), JSON.stringify([held.keeps, held.leaves, held.takes])];
  return runs.flatMap(({ all, levels }) =>
    listedBy(all, [levels, by], () =>
      all.flatMap((c, k) => {
        const own = level(c, levels[k] ?? null);
        return own === null ? [] : [{ c, level: own }];
      }),
    ),
  );
}

/**
 * The entries `f` should show, from the body's blocks. `pages`: the page of a heading as its number reads (pages.ts),
 * which a layout gave where `laid`. The counts say which entries no layout checks: always those held in a control
 * or in a numbering not written; with a layout, also those on no page drawn. `held`: what the table held before the
 * save, which it goes on holding.
 */
export function wantedEntries(
  f: TocField,
  sheet: StyleSheet,
  blocks: readonly ViewBlock[],
  pages: (heading: Candidate) => string | null | undefined,
  laid: boolean,
  held: ContentsHeld = NOTHING_HELD,
): Wanted {
  const old = f.entries.map((e) => ({ text: words(e.words), page: e.page }));
  // A caption's number stands in its words, and is another where one was put in before it.
  const same = f.switches.captions === null ? words : withoutNumber;
  const listed = listedAt(candidates(f, sheet, blocks).runs, held).flatMap(({ c, level }) => {
    const text = c.words;
    const label = numberShown(held, c);
    const key = words(`${label} ${text}`);
    return titles(f, sheet, c.para) && !old.some((e) => e.text === key) ? [] : [{ c, text, level, label, key }];
  });
  const kept =
    held.pages.length > 0
      ? keptPages(held.pages, listed.map((x) => x.text))
      : keptPages(old.map((e) => ({ ...e, text: same(e.text) })), listed.map((x) => same(x.key)));
  let inControl = 0;
  let unnumbered = 0;
  const out = listed.map(({ c, text, level, label }, k): Entry => {
    const numbered = pages(c);
    const given = laid ? numbered : undefined;
    const checked = typeof given === "string" && !c.held;
    const bare = inRange(f.switches.noPages, level);
    if (!bare && c.held) inControl++;
    else if (!bare && !checked && (laid || numbered === null)) unnumbered++;
    const page = bare ? "" : typeof given === "string" ? given : (kept[k] ?? "");
    return { level, words: parted(f.entries, level, label, text, held.starts), page, heading: c.para.at, block: c.block };
  });
  return { entries: out, held: inControl, unnumbered };
}

/**
 * Whether the field shows these entries now, each at its level, their words compared space for space. Where no
 * paragraph is collected, one line with no page number is current: Word's "No table of contents entries found.", in
 * the document's language.
 */
export function showsNow(f: TocField, entries: readonly Entry[]): boolean {
  if (entries.length === 0) return f.entries.length <= 1 && f.entries.every((e) => e.page === "");
  return (
    f.entries.length === entries.length &&
    entries.every((e, k) => {
      const o = f.entries[k];
      if (o === undefined || o.level !== e.level) return false;
      return words(entryText(e)) === words(o.page === "" ? o.words : `${o.words}⇥${o.page}`);
    })
  );
}

/** The begin token of each table of contents a save keeps to the headings, in story `n` of `wdoc`. */
export function keptContents(wdoc: WDoc, n: Named): Set<number> {
  const story = wdoc.stories.find((s) => s.named === n);
  if (story?.scope !== "body") return new Set();
  const name = (p: WPara): string => paragraphStyleName(wdoc.sheet, p.styleId);
  const kept = tocFields(n, story.blocks, name).filter((f) => f.unsupported === null);
  return new Set(kept.map((f) => f.begin));
}

/** A table of contents of the body as the folder tells of it: current, out of date, or left as it is and why. */
export type ContentsShown = "current" | "stale" | { readonly left: string };

/** Each table of contents of the body with what it held and the entries it should show, its pages as it shows them. */
function contentsOf(
  doc: OpenDocument,
  before: readonly ContentsHeld[],
): { readonly f: TocField; readonly held: ContentsHeld; readonly entries: readonly Entry[] }[] {
  const view = viewOf(doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const blocks = view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  if (story === undefined) return [];
  const sheet = view.wdoc.sheet;
  const fields = contentsIn(story, sheet, blocks);
  return fields.map((f) => {
    const held = heldFor(before, f, fields);
    return { f, held, entries: wantedEntries(f, sheet, blocks, () => undefined, false, held).entries };
  });
}

const OWN = new WeakMap<OpenDocument, ReturnType<typeof contentsOf>>();
/** contentsOf by what the tables hold now. */
function contentsNow(doc: OpenDocument): ReturnType<typeof contentsOf> {
  const own = OWN.get(doc) ?? contentsOf(doc, contentsHeld(doc));
  OWN.set(doc, own);
  return own;
}

/** The body's tables of contents as the folder tells of them; none when none. */
export const contentsShown = (doc: OpenDocument): ContentsShown[] =>
  contentsNow(doc).map(({ f, held, entries }) => {
    const left = f.unsupported ?? held.off;
    return left !== null ? { left } : showsNow(f, entries) ? "current" : "stale";
  });

/** The begin token of each table of contents of the body that a save brings to the headings. */
export const contentsRebuilt = (doc: OpenDocument): Set<number> =>
  new Set(
    contentsNow(doc).flatMap(({ f, held }) =>
      (f.unsupported ?? held.off) === null ? [f.begin] : [],
    ),
  );

/** An entry as it shows, or as its heading would have it show: its level, null where its style tells none. */
export interface ListedEntry {
  readonly level: number | null;
  readonly words: string;
  /** Its page number, "" for none. */
  readonly page: string;
}

/** What a table of contents a save keeps shows beside what its headings would have it show. */
export interface ContentsListed {
  readonly shows: readonly ListedEntry[];
  readonly wants: readonly ListedEntry[];
  /** The captions it lists, "figure", in place of headings; null for a list of headings. */
  readonly captions: string | null;
}
/** `before`: what the tables held in the file as it was, which a table of that file's still goes by. */
export function contentsListed(doc: OpenDocument, before: readonly ContentsHeld[]): ContentsListed[] {
  const held = [...before, ...contentsHeld(doc).filter((h) => before.every((b) => b.instr !== h.instr))];
  const listed = (e: ListedEntry): ListedEntry => ({ level: e.level, words: words(e.words), page: e.page });
  const { stories, wdoc: { sheet } } = viewOf(doc);
  const blocks = stories.find((s) => s.scope === "body")?.blocks ?? [];
  return contentsOf(doc, held).flatMap(({ f, entries }) => {
    if (f.unsupported !== null) return [];
    const shows = f.entries.map(listed);
    // The heading the table stands under is its title, which it does not list unless it did.
    const title = candidates(f, sheet, blocks).all.findLast((c) => c.para.at < (f.paras[0]?.at ?? 0))?.para.at;
    const wants = entries.filter((e) => e.heading !== title || shows.some((x) => x.words === words(e.words))).map(listed);
    return [{ shows, wants, captions: f.switches.captions }];
  });
}

/** What the tables of contents a save keeps collect: headings, captions, or each in a table of its own. */
export function contentsCollect(doc: OpenDocument): ("headings" | "captions")[] {
  const kept = contentsNow(doc).filter(({ f }) => f.unsupported === null);
  return [...new Set(kept.map(({ f }) => (f.switches.captions === null ? "headings" : "captions")))].sort().reverse();
}

/** The entries of the tables a save keeps that show no page number, where others of the table do and its \n names none. */
export const entriesUnpaged = (doc: OpenDocument): string[] =>
  contentsNow(doc).flatMap(({ f, held, entries }) =>
    (f.unsupported ?? held.off) !== null || entries.every((e) => e.page === "")
      ? []
      : f.entries.flatMap((e) =>
          e.page !== "" || inRange(f.switches.noPages, e.level) ? [] : [words(e.words)],
        ),
  );

/**
 * Why each table of contents a save cannot number is left as it is, of those whose headings the save changed. One that
 * goes on in lines of the text is told of with those (ao/contents-by-hand.ts).
 */
export function contentsBehind(before: OpenDocument, now: OpenDocument): string[] {
  const held = contentsHeld(before);
  if (held.every((h) => h.off === null)) return [];
  const listed = (doc: OpenDocument): Map<string, string> =>
    new Map(
      contentsOf(doc, held).flatMap((x) =>
        x.held.off === null || x.held.off === LISTED_UNDER
          ? []
          : [[x.held.off, JSON.stringify(x.entries.map(entryText))]],
      ),
    );
  const was = listed(before);
  return [...listed(now)].flatMap(([why, entries]) => (was.get(why) === entries ? [] : [why]));
}

/** A heading or a caption that an entry does not show whole. */
export interface Unlisted {
  /** Its paragraph, by its token. */
  readonly at: number;
  /** What it shows that the entry goes without, each kind once: "an equation"; nothing for a heading of a number alone. */
  readonly left: readonly string[];
  /** It has no entry, as nothing else is in it. */
  readonly none: boolean;
}

/** What the first list of the body that begins after token `from` goes without of what it collects. */
export function contentsUnlisted(doc: OpenDocument, from: number): Unlisted[] {
  const view = viewOf(doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const blocks = view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const f = story && contentsIn(story, view.wdoc.sheet, blocks).find((x) => x.begin > from);
  return f === undefined
    ? []
    : inPart(f, blocks).flatMap(({ para, text, left, label }) => {
        const none = words(text) === "";
        const whole = left.length === 0 && !(none && /[\p{L}\p{N}]/u.test(label ?? ""));
        return whole || levelOf(f.switches, view.wdoc.sheet, para) === null ? [] : [{ at: para.at, left, none }];
      });
}

/** A list of contents or captions, and what the pages it shows are of. */
export interface ContentsList {
  /** Where its field begins, by its token. */
  readonly at: number;
  /** Why no save brings it up to date; null where one does. */
  readonly left: string | null;
  /** The paragraphs whose pages its entries show, by their tokens, each with the block of the body it stands in. */
  readonly paged: readonly { readonly at: number; readonly block: number }[];
}

/** The lists of the body, in reading order. `before`: what they held in the file as it was. */
export const contentsLists = (doc: OpenDocument, before: readonly ContentsHeld[]): ContentsList[] =>
  contentsOf(doc, before).map(({ f, held, entries }) => ({
    at: f.begin,
    left: f.unsupported ?? held.off,
    paged: entries.flatMap((e) => (inRange(f.switches.noPages, e.level) ? [] : [{ at: e.heading, block: e.block }])),
  }));

/** What each list of the body shows, by where its field begins: the words of its entries, and their page numbers, "" for none. */
export const contentsShow = (doc: OpenDocument): { readonly at: number; readonly entries: readonly { readonly words: string; readonly page: string }[] }[] =>
  contentsNow(doc).map(({ f }) => ({ at: f.begin, entries: f.entries.map((e) => ({ words: words(e.words), page: e.page })) }));

/** `doc` whose lists that begin at these tokens no more ask Word to bring them up to date on opening (w:dirty). */
export function contentsSettled(doc: OpenDocument, at: readonly number[]): OpenDocument {
  const story = viewOf(doc).wdoc.stories.find((s) => s.scope === "body");
  if (story === undefined) return doc;
  const { t, scope } = story.named;
  const splices = at.flatMap((begin) =>
    attributesOf(t, begin).flatMap((a) => {
      if (!a.name.endsWith(":dirty") || scope[begin]?.get(a.name.slice(0, -6)) !== "w") return [];
      const from = t.source.lastIndexOf(a.name, a.valueStart);
      return [{ from: from - 1, to: a.valueEnd + 1, text: "" }];
    }),
  );
  if (splices.length === 0) return doc;
  const r = replaceParts(doc, [{ part: story.part, text: spliceXml(t.source, splices) }]);
  if (!r.ok) throw new RangeError(r.refusal.detail);
  return r.doc;
}

/** A list of contents or captions that the changes to a file left behind. */
export interface ContentsMissed {
  /** Where its field begins, by its token in the changed file. */
  readonly at: number;
  /** The captions it lists, "figure"; null for a list of headings. */
  readonly captions: string | null;
  /** Why no save brings it up to date; null where one does. */
  readonly left: string | null;
}

/** The lists of `before` whose headings or captions read otherwise in `now`, or stand otherwise, and that do not show it. */
export function contentsMissed(before: OpenDocument, now: OpenDocument): ContentsMissed[] {
  const held = contentsHeld(before);
  if (held.length === 0) return [];
  const read = (all: readonly { readonly level: number | null; readonly words: string }[]): string =>
    JSON.stringify(all.map((e) => [e.level, words(e.words)]));
  const was = Map.groupBy(contentsOf(before, held), (x) => x.f.instr);
  const nth = new Map<string, number>();
  return contentsOf(now, held).flatMap(({ f, held: own, entries }) => {
    const k = nth.get(f.instr) ?? 0;
    nth.set(f.instr, k + 1);
    const old = was.get(f.instr)?.[k];
    const wants = read(entries);
    if (old === undefined || wants === read(old.entries) || wants === read(f.entries)) return [];
    return [{ at: f.begin, captions: f.switches.captions, left: f.unsupported ?? own.off }];
  });
}
