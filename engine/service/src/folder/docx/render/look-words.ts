// A paragraph's spacing, alignment, border and fill in the folder's words: a style's on its styles.md line, and a
// paragraph's own, where it differs from its style's, in its line's [ ], so a reader sees they are kept.
// diff/styles.ts reads every word back.
import { borderOf, edgeOf, type WPara } from "../../../core/index.ts";

/** A paragraph look as a style gives it: points, lines (null when exact or at least), and w:jc's value. */
export interface SpacingLook {
  readonly before: number;
  readonly after: number;
  readonly line: number | null;
  /** No space shows between its paragraphs. */
  readonly close?: boolean | undefined;
  readonly keep: boolean;
  readonly pageBreak: boolean;
  /** Keep lines together (w:keepLines). */
  readonly lines: boolean;
  readonly align: string;
  /** Its paragraphs run from right to left, whose own do not say. */
  readonly bidi?: boolean | undefined;
  readonly border: ReturnType<typeof borderOf>;
  /** Upper-case hex, or "none". */
  readonly fill: string;
}

export function sizeWords(points: number | null): string | null {
  return points === null ? null : String(Math.round(points * 10) / 10);
}

/** Each alignment but left as its line says it. */
export const ALIGNED: Readonly<Record<string, string>> = {
  center: "centered",
  right: "right-aligned",
  both: "justified",
};

/** A border as its line says it; a save's result reads these words back too. */
export const BORDER_WORDS: Readonly<Record<string, string>> = {
  box: "boxed",
  top: "top rule",
  bottom: "bottom rule",
  left: "left bar",
};

/** "boxed in 2F5496", "top rule"; null for none or sides no word names. */
export function borderWords(b: SpacingLook["border"]): string | null {
  const words = BORDER_WORDS[b.sides];
  if (words === undefined) return null;
  return b.color === "AUTO" ? words : `${words} in ${b.color}`;
}

/** w:jc's value as the folder names it: "start" is left, "end" right. */
export const alignOf = (jc: string): string =>
  jc === "start" ? "left" : jc === "end" ? "right" : jc;

/**
 * A paragraph's own look words: each value its own properties set apart from its style's, which no word means. A
 * value no word says (no border under a boxed style) is not shown.
 */
export function ownLookWords(para: WPara["para"], style: SpacingLook): string[] {
  return [...spaceWords(para, style), ...markWords(para, style)].filter(
    (w): w is string => w !== null,
  );
}

/**
 * Its own space before and after, and its line spacing where it is in lines. The space its style gives as well is its
 * own where the style's paragraphs show none between them and this one does.
 */
function spaceWords(
  para: { readonly [K in "before" | "after" | "line" | "lineRule" | "close"]?: WPara["para"][K] | undefined },
  style: Pick<SpacingLook, "before" | "after" | "line" | "close">,
): (string | null)[] {
  const parted = style.close === true && para.close === false;
  const pt = (twips: number | undefined, base: number, word: string): string | null =>
    twips === undefined || (twips / 20 === base && !parted) ? null : `${sizeWords(twips / 20) ?? ""} pt ${word}`;
  const lines =
    para.line === undefined || (para.lineRule ?? "auto") !== "auto"
      ? null
      : Math.round((para.line / 240) * 100) / 100;
  return [
    pt(para.before, style.before, "before"),
    pt(para.after, style.after, "after"),
    lines === null || lines === (style.line ?? 1) ? null : `line ${lines}`,
  ];
}

/** The space before and after and the lines, in w:spacing's units, a table's cell paragraphs share (table-look.ts). */
export type SharedSpace = Pick<WPara["para"], "before" | "after" | "line">;

/**
 * A cell paragraph's own space words: where it states more than none, or lines other than single, that neither its
 * style gives nor the paragraphs of its table share (`shared`), which would crowd each cell with one look.
 */
export function cellSpaceWords(
  para: WPara["para"],
  style: Pick<SpacingLook, "before" | "after" | "line" | "close">,
  shared: SharedSpace | undefined,
): (string | null)[] {
  const own = (k: keyof SharedSpace, none: number): number | undefined =>
    para[k] === none || para[k] === shared?.[k] ? undefined : para[k];
  const space = { before: own("before", 0), after: own("after", 0), line: own("line", 240) };
  return spaceWords({ ...space, lineRule: para.lineRule, close: para.close }, style);
}

/** Its own alignment's word, as the page shows it, where it differs from its style's; null where none does or no word says it. */
export function ownAlignWord(para: WPara["para"], style: Pick<SpacingLook, "align" | "bidi">): string | null {
  if (para.align === undefined || alignOf(para.align) === style.align) return null;
  const align = edgeOf(alignOf(para.align), para.bidi ?? style.bidi);
  return align === "left" ? "left-aligned" : (ALIGNED[align] ?? null);
}

/** A paragraph told not to keep with the next, where its style keeps. */
export const NOT_KEPT = "not kept with next";

/** Its own keep with next, page break, alignment, border and fill. */
function markWords(para: WPara["para"], style: SpacingLook): (string | null)[] {
  const border = para.borders === undefined ? null : borderOf(para);
  const bordered =
    border !== null && (border.sides !== style.border.sides || border.color !== style.border.color);
  const fill = para.fill === undefined || para.fill === "none" ? style.fill : para.fill;
  return [
    para.keepNext === true && !style.keep ? "keep with next" : null,
    para.keepNext === false && style.keep ? NOT_KEPT : null,
    para.keepLines === true && !style.lines ? "keep lines together" : null,
    para.pageBreak === true && !style.pageBreak ? "page break before" : null,
    ownAlignWord(para, style),
    bordered ? borderWords(border) : null,
    fill === style.fill ? null : `shaded ${fill}`,
  ];
}
