// The entries a table of contents should show: each paragraph its switches collect, in reading order, a table cell's
// and a block content control's included, as its list label, its words and its page number, a tab between each. A
// page a layout gave is written; else the one the old entry of the same words showed; else the entry before's. A
// heading inside a control takes the control's first page, its own only where the control fits on that page, so it is
// counted as not checked. The table is current when its entries read so now, each at its level.
import type { OpenDocument } from "@agentic-office/contracts";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import {
  headingLevel,
  paragraphStyleName,
  styleHeadingLevel,
  type StyleSheet,
} from "../styles/index.ts";
import type { Named, WDoc, WPara } from "../wml/index.ts";
import { tocFields, type TocField, type TocSwitches } from "./fields.ts";

export interface Entry {
  readonly level: number;
  /** In match notation: ⇥ a tab. */
  readonly text: string;
}

/** A field's wanted entries, and how many show a page number no layout checked though a layout was given. */
export interface Wanted {
  readonly entries: readonly Entry[];
  /** Entries whose heading sits inside a block content control. */
  readonly held: number;
  /** Entries on no page drawn, or in a section that numbers its pages in a form the core does not write. */
  readonly unnumbered: number;
}

/** A heading's words as an entry shows them: no object, a tab or a break a space. */
export const words = (text: string): string =>
  text
    .replace(/⟦[^⟧]*⟧/gu, "")
    .replace(/[⇥↵\t\n]/gu, " ")
    .replace(/\s+/gu, " ")
    .trim();

/**
 * The level `f` collects a paragraph at: a style \t names at its level; with \u, the paragraph's own outline level
 * where it has one; else, within \o's levels, the level its style gives. Null when it is not collected.
 */
function levelOf(sw: TocSwitches, sheet: StyleSheet, p: WPara): number | null {
  const styled = sw.styles.get(paragraphStyleName(sheet, p.styleId).toLowerCase());
  if (styled !== undefined) return styled;
  const pStyle = p.styleId ?? sheet.defaultParagraph;
  const own = sw.outline && p.outlineLvl !== null && p.outlineLvl >= 0 && p.outlineLvl <= 9;
  const range = sw.levels ?? (own ? ([1, 9] as const) : null);
  if (range === null) return null;
  const h = own ? headingLevel(sheet, pStyle, p.outlineLvl) : styleHeadingLevel(sheet, pStyle);
  return h !== null && h >= range[0] && h <= range[1] ? h : null;
}

/**
 * Whether `p` is in Word's "TOC Heading" style, the one that titles a table of contents, and no \t switch names that
 * style. Word gives the style the outline level of body text; one that inherits Heading 1's level still titles the
 * table, so it is collected only where the table listed it before.
 */
const titles = (f: TocField, sheet: StyleSheet, p: WPara): boolean => {
  const name = paragraphStyleName(sheet, p.styleId).toLowerCase();
  return name === "toc heading" && !f.switches.styles.has(name);
};

/** A paragraph a table may collect: its words and label, the block it shows in, and whether a control holds it. */
interface Candidate {
  readonly para: WPara;
  readonly text: string;
  readonly label: string | null;
  readonly block: number;
  readonly held: boolean;
}

function candidates(blocks: readonly ViewBlock[]): Candidate[] {
  return blocks.flatMap((b, block): Candidate[] => {
    if (b.body.k === "text" && b.source.k === "p") {
      const label = b.body.list?.label ?? null;
      return [{ para: b.source.para, text: b.body.text, label, block, held: false }];
    }
    if (b.body.k !== "opaque") return [];
    return (b.body.held ?? []).map((h) => ({ ...h, block, held: true }));
  });
}

/**
 * The entries `f` should show, from the body's blocks. `pages`: each block's page as its number reads (pages.ts),
 * which a layout gave where `laid`. The counts say which entries no layout checks: always those held in a control
 * or in a numbering not written; with a layout, also those on no page drawn.
 */
export function wantedEntries(
  f: TocField,
  sheet: StyleSheet,
  blocks: readonly ViewBlock[],
  pages: readonly (string | null | undefined)[],
  laid: boolean,
): Wanted {
  const own = new Set(f.paras.map((p) => p.at));
  const old = new Map(f.entries.map((e) => [words(e.words), e.page] as const));
  const out: Entry[] = [];
  let held = 0;
  let unnumbered = 0;
  let page = f.entries.find((e) => e.page !== "")?.page ?? "1";
  for (const c of candidates(blocks)) {
    if (own.has(c.para.at)) continue;
    const level = levelOf(f.switches, sheet, c.para);
    const text = words(c.text);
    if (level === null || text === "") continue;
    const label = c.label?.trim() ?? "";
    const key = label === "" ? text : `${label}⇥${text}`;
    if (titles(f, sheet, c.para) && !old.has(words(key))) continue;
    const given = laid ? pages[c.block] : undefined;
    const checked = typeof given === "string" && !c.held;
    page = typeof given === "string" ? given : (old.get(words(key)) ?? page);
    const plain = f.switches.noPages;
    const bare = plain !== null && level >= plain[0] && level <= plain[1];
    if (!bare && c.held) held++;
    else if (!bare && !checked && (laid || pages[c.block] === null)) unnumbered++;
    out.push({ level, text: bare ? key : `${key}⇥${page}` });
  }
  return { entries: out, held, unnumbered };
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
      return words(e.text) === words(o.page === "" ? o.words : `${o.words}⇥${o.page}`);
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

/** The body's tables of contents as the folder tells of them, its page numbers as each shows them; none when none. */
export function contentsShown(doc: OpenDocument): ContentsShown[] {
  const view = viewOf(doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const blocks = view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  if (story === undefined) return [];
  const sheet = view.wdoc.sheet;
  const name = (p: WPara): string => paragraphStyleName(sheet, p.styleId);
  const pages = blocks.map(() => undefined);
  return tocFields(story.named, story.blocks, name).map((f) => {
    if (f.unsupported !== null) return { left: f.unsupported };
    return showsNow(f, wantedEntries(f, sheet, blocks, pages, false).entries) ? "current" : "stale";
  });
}
