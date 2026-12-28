// The paragraphs a table of contents may collect, and which of them its switches name: a style \t gives at its level,
// a heading of \o's levels, a paragraph's own outline level where \u asks for it, or a caption of \c's series.
import { keptWith } from "../kept.ts";
import type { ViewBlock } from "../projection/model.ts";
import {
  headingLevel,
  paragraphStyleName,
  styleHeadingLevel,
  type StyleSheet,
} from "../styles/index.ts";
import type { WPara } from "../wml/index.ts";
import { countsIn, seriesOf } from "./captions.ts";
import type { TocField, TocSwitches } from "./fields.ts";
import { listedIn } from "./listed.ts";
import { words } from "./parted.ts";

/**
 * The level `f` collects a paragraph at: a style \t names at its level; with \u, the paragraph's own outline level
 * where it has one; else, within \o's levels, the level its style gives. A list of captions is all of one level. Null
 * when it is not collected.
 */
export function levelOf(sw: TocSwitches, sheet: StyleSheet, p: WPara): number | null {
  if (sw.captions !== null) return countsIn(p).some((f) => seriesOf(f.instr) === sw.captions) ? 1 : null;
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
export const titles = (f: TocField, sheet: StyleSheet, p: WPara): boolean => {
  const name = paragraphStyleName(sheet, p.styleId).toLowerCase();
  return name === "toc heading" && !f.switches.styles.has(name);
};

/**
 * A paragraph a table may collect: its words and label, whether a list numbers it in a form not worked out, the block
 * it shows in, and whether a control holds it.
 */
export interface Candidate {
  readonly para: WPara;
  /** Its words as an entry has them, and what it shows beside them that no entry holds (listed.ts). */
  readonly text: string;
  readonly left: readonly string[];
  readonly label: string | null;
  readonly uncounted: boolean;
  readonly block: number;
  readonly held: boolean;
}

/** The paragraphs of the text with words that `f` may collect: those of its part, its own apart. */
export const candidates = (f: TocField, blocks: readonly ViewBlock[]): Candidate[] => inPart(f, blocks).filter((c) => words(c.text) !== "");

/** The same with those that have none. */
export function inPart(f: TocField, blocks: readonly ViewBlock[]): Candidate[] {
  const own = new Set(f.paras.map((p) => p.at));
  return listed(blocks, [], () => listedOf(blocks)).filter(({ para }) => !own.has(para.at) && para.at >= f.part.from && para.at < f.part.to);
}
const listed = keptWith<readonly Candidate[]>();

/** The paragraphs of a story's blocks. */
const listedOf = (blocks: readonly ViewBlock[]): Candidate[] =>
  blocks.flatMap((b, block): Candidate[] => {
    if (b.body.k === "text" && b.source.k === "p") {
      const label = b.body.list?.label ?? null;
      const uncounted = b.body.list !== null && label === null;
      return [{ para: b.source.para, ...listedIn(b.source.para.pieces), label, uncounted, block, held: false }];
    }
    if (b.body.k !== "opaque") return [];
    return (b.body.held ?? []).map(({ para, label }) => ({ para, ...listedIn(para.pieces), label, uncounted: false, block, held: true }));
  });
