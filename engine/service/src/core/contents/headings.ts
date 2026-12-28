// The paragraphs a table of contents may collect, and which of them its switches name: a style \t gives at its level,
// a heading of \o's levels, a paragraph's own outline level where \u asks for it, or a caption of \c's series.
import { remembering } from "@agentic-office/contracts/marks";
import { keptBy, keptInPlace, keptWith } from "../kept.ts";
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
 * A paragraph a table may collect: its text and label, whether a list numbers it in a form not worked out, the block it
 * shows in, and whether a control holds it; its text as entries compare it, the last word of that, which its entry ends
 * in, and its kind, by style, own outline level and whether a list numbers it.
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
  readonly words: string;
  readonly tail: string;
  readonly kind: string;
}

/** The last word of a paragraph. */
export const tailOf = (text: string): string => text.slice(text.lastIndexOf(" ") + 1);

/** Paragraphs that a table may collect, each with the level its switches give it, or null. */
export interface Levelled {
  readonly all: readonly Candidate[];
  readonly levels: readonly (number | null)[];
}
/** Those of the text, and the same in runs, of which each is the very one it was where no edit touched it. */
export interface Collected extends Levelled {
  readonly runs: readonly Levelled[];
}

/** The paragraphs of the text with words that `f` may collect: those of its part, its own apart. */
export function candidates(f: TocField, sheet: StyleSheet, blocks: readonly ViewBlock[]): Collected {
  const { styles, ...others } = f.switches;
  const by = JSON.stringify([f.paras.map((p) => p.at), f.part, others, ...styles]);
  return collectedBy(blocks, by, () => collected(f, sheet, blocks));
}
/** By a story's blocks, which stand in one draft and so by one style sheet. */
const collectedBy = keptBy<Collected>();

function collected(f: TocField, sheet: StyleSheet, blocks: readonly ViewBlock[]): Collected {
  const own = new Set(f.paras.map((p) => p.at));
  const [first, last] = [Math.min(...own), Math.max(...own)];
  const { styles, levels: range, outline, captions } = f.switches;
  const levelled = levelsBy(JSON.stringify([range, outline, captions, ...styles]));
  const runs = listedOf(blocks).flatMap((run) => {
    const all = worded(run, [], () => run.filter((c) => c.words !== ""));
    const [a, b] = [all[0]?.para.at, all.at(-1)?.para.at];
    if (a === undefined || b === undefined) return [];
    const levels = levelled(all, [sheet], () => all.map((c) => levelOf(f.switches, sheet, c.para)));
    if (a >= f.part.from && b < f.part.to && (b < first || a > last)) return [{ all, levels }];
    const within = all.map(({ para }) => ofPart(f, own, para));
    return [{ all: all.filter((_, k) => within[k]), levels: levels.filter((_, k) => within[k]) }];
  });
  return { runs, all: runs.flatMap((r) => r.all), levels: runs.flatMap((r) => r.levels) };
}
const worded = keptWith<readonly Candidate[]>();
/** The levels of a run's paragraphs, by the switches that give them. */
const levelsBy = remembering(() => keptWith<readonly (number | null)[]>());

const ofPart = (f: TocField, own: ReadonlySet<number>, para: WPara): boolean => !own.has(para.at) && para.at >= f.part.from && para.at < f.part.to;

/** The same with those that have none. */
export function inPart(f: TocField, blocks: readonly ViewBlock[]): Candidate[] {
  const own = new Set(f.paras.map((p) => p.at));
  return listedOf(blocks).flat().filter(({ para }) => ofPart(f, own, para));
}

const listedBy = keptInPlace<readonly Candidate[]>();
/** The paragraphs of a story's blocks, run by run. */
const listedOf = (blocks: readonly ViewBlock[]): readonly (readonly Candidate[])[] => [
  ...listedBy(blocks, [], [], (from, to) => blocks.slice(from, to).flatMap((b, k) => paragraphsOf(b, from + k))),
];

function paragraphsOf(b: ViewBlock, block: number): Candidate[] {
  const of = (para: WPara, label: string | null, uncounted: boolean, held: boolean): Candidate => {
    const { text, left } = listedIn(para.pieces);
    const shown = words(text);
    const kind = `${para.styleId ?? ""}|${para.outlineLvl ?? ""}|${label === null ? "" : "numbered"}`;
    return { para, text, left, label, uncounted, block, held, words: shown, tail: tailOf(shown), kind };
  };
  if (b.body.k === "text" && b.source.k === "p") {
    const label = b.body.list?.label ?? null;
    return [of(b.source.para, label, b.body.list !== null && label === null, false)];
  }
  return b.body.k !== "opaque" ? [] : (b.body.held ?? []).map((h) => of(h.para, h.label, false, true));
}
