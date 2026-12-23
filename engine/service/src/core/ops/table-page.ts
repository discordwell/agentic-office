// The text's width and height where a new table goes, which its columns and its keeps fit: those of the section it goes
// into, one a break of the same batch ends included, or as the save sets that section up after the insert, and of one
// column where the section's text runs in several.
import type { DocOp, InsertBlocks, PageLayout } from "@agentic-office/types";
import {
  attr,
  child,
  children,
  sectionProps,
  setupOf,
  type Named,
  type SectionSetup,
} from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { bodyChild, sectionFrom, sourceAt } from "./section.ts";
import { pageOf, type Page } from "./section-markup.ts";
import { locateTarget, type Context, type Target } from "./targets.ts";

/** Lengths in twentieths of a point. */
export interface TextArea {
  readonly width: number;
  readonly height: number;
}
/** What a new table's look is worked out in: the batch's document, and the text it goes into. */
export interface TableContext extends Context {
  readonly text: TextArea;
}

/** US Letter less one-inch margins: the text of a body that names no section. */
const LETTER_TEXT: TextArea = { width: 9360, height: 12960 };
/** Word's space between two columns where the section names none. */
const COLUMN_SPACE = 720;

/** The widths of a page's columns of text, and the widest space between two; those of section `sect` where it sets them apart. */
export function columnsOf(n: Named, sect: number, page: Pick<Page, "width" | "margins" | "columns">): { readonly widths: readonly number[]; readonly space: number } {
  const across = page.width - page.margins.left - page.margins.right;
  if (page.columns < 2) return { widths: [across], space: 0 };
  const cols = child(n, sect, "w:cols");
  const each = children(n, cols).filter((c) => n.name[c] === "w:col");
  const own = each.map((c) => intAttr(n, c, "w", "w") ?? 0);
  const even = !["0", "false", "off"].includes(attr(n, cols, "w", "equalWidth") ?? "1");
  if (!even && own.length === page.columns && own.every((w) => w > 0)) return { widths: own, space: Math.max(...each.map((c) => intAttr(n, c, "w", "space") ?? 0)) };
  const space = intAttr(n, cols, "w", "space") ?? COLUMN_SPACE;
  return { widths: Array.from({ length: page.columns }, () => (across - (page.columns - 1) * space) / page.columns), space };
}
const columnOf = (...of: Parameters<typeof columnsOf>): number => Math.min(...columnsOf(...of).widths);

/** The place among the body's blocks where an op puts its own: beside the body's child `element`, by its index. */
type Spot = readonly [number, number];
const spotOf = (element: number, where: "before" | "after", index: number): Spot => [
  element + (where === "after" ? 0.5 : -0.5),
  index,
];

/** The page of the first new break of the batch after `spot` in the section `sect` ends; null for none. */
function brokenAt(c: Context, n: Named, sect: number, was: SectionSetup, spot: Spot): Page | null {
  const breaks = (c.batch ?? []).flatMap((op: DocOp, index) => {
    if (op.op !== "insert_blocks") return [];
    const setup = (op as InsertBlocks).blocks.find((b) => b.section !== undefined)?.section?.setup;
    const has = op.blocks.some((b) => b.section !== undefined);
    const t = has ? locateTarget(c, op.anchor) : null;
    if (t === null || !t.ok || t.value.block.scope !== "body") return [];
    const at = bodyChild(n, sourceAt(t.value.block));
    if (at < 0 || sectionFrom(n, at, op.where === "after") !== sect) return [];
    return [{ spot: spotOf(at, op.where, index), page: pageOf(was, setup ?? {}) }];
  });
  const after = breaks
    .filter(({ spot: s }) => s[0] > spot[0] || (s[0] === spot[0] && s[1] > spot[1]))
    .sort((a, b) => a.spot[0] - b.spot[0] || a.spot[1] - b.spot[1]);
  return after[0]?.page ?? null;
}

/** A table narrower than its text by more than this share does not fill it: widths in whole points do. */
const SHORT = 0.01;

/** Whether the table at element `at` of part `n`, `width` wide, fills the text of its section; false outside the body. */
export function fillsText(c: Context, n: Named, at: number, width: number): boolean {
  if (c.wdoc.stories.find((s) => s.scope === "body")?.named !== n) return false;
  const element = bodyChild(n, at);
  const sect = element < 0 ? -1 : sectionFrom(n, element);
  return sect >= 0 && width >= columnOf(n, sect, setupOf(n, sect)) * (1 - SHORT);
}

/**
 * The text a new table beside `t`, of the batch's op `index`, goes into; a header's or a note's, the last section's.
 * `given`: the page a later operation of the save gives the section (NewBlock.page).
 */
export function textAt(
  c: Context,
  t: Target,
  where: "before" | "after",
  index: number,
  given: PageLayout = {},
): TextArea {
  const n = c.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return LETTER_TEXT;
  const element = t.block.scope === "body" ? bodyChild(n, sourceAt(t.block)) : -1;
  const own = element < 0 ? -1 : sectionFrom(n, element, where === "after");
  const sect = own >= 0 ? own : (sectionProps(n).at(-1) ?? -1);
  if (sect < 0) return LETTER_TEXT;
  const was = setupOf(n, sect);
  const page =
    (own < 0 ? null : brokenAt(c, n, sect, was, spotOf(element, where, index))) ??
    pageOf(was, given);
  const width = Math.floor(columnOf(n, sect, page));
  const height = page.height - page.margins.top - page.margins.bottom;
  return {
    width: width > 0 ? width : LETTER_TEXT.width,
    height: height > 0 ? height : LETTER_TEXT.height,
  };
}
