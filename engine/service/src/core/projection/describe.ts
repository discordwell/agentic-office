// What a paragraph is to a reader: a heading of some level, an item of some list with its computed label, and
// the facts a section mark shows.
import {
  effectiveProps,
  headingLevel,
  listLevel,
  styleLevel,
  styleNumbering,
  styleParaProps,
  type ListCounter,
  type ParaProps,
  type StyleSheet,
} from "../styles/index.ts";
import { attr, child, wVal, type Named, type WDoc, type WPara } from "../wml/index.ts";
import type { ViewText } from "./model.ts";

export function headingOf(sheet: StyleSheet, p: WPara, pStyle: string | null): number | null {
  return headingLevel(sheet, pStyle, p.outlineLvl);
}

/** The list a paragraph belongs to: its own numPr, else its style's. numId 0 removes numbering. */
export function numberingOf(
  wdoc: WDoc,
  p: WPara,
  pStyle: string | null,
): { readonly numId: number; readonly ilvl: number } | null {
  const direct = p.numPr;
  if (direct?.numId === 0) return null;
  const style = styleNumbering(wdoc.sheet, pStyle);
  const numId = direct?.numId ?? style?.numId ?? null;
  if (numId === null || numId === 0) return null;
  const own = direct !== null && direct.numId !== null;
  const ilvl =
    direct?.ilvl ??
    (own ? 0 : (style?.ilvl ?? styleLevel(wdoc.numbering, wdoc.sheet, numId, pStyle)));
  return { numId, ilvl };
}

/**
 * A list item's indent in twentieths of a point, as Word lays it out: its own w:ind, else its list level's, else its
 * style's; null for a paragraph in no list. `first`: its first line's, or minus its hanging indent.
 */
export function listIndent(
  wdoc: WDoc,
  p: WPara,
  pStyle: string | null,
): Pick<ParaProps, "left" | "first"> | null {
  const num = numberingOf(wdoc, p, pStyle);
  if (num === null) return null;
  const level = listLevel(wdoc.numbering, wdoc.sheet, num.numId, num.ilvl)?.indent ?? {};
  const style = styleParaProps(wdoc.sheet, pStyle);
  const left = p.para.left ?? level.left ?? style.left;
  const first = p.para.first ?? level.first ?? style.first;
  return { ...(left === undefined ? {} : { left }), ...(first === undefined ? {} : { first }) };
}

/**
 * The size in points a paragraph's number is drawn in by a size its mark states of its own; null where the mark states
 * none, the list level sets one, or no number is drawn.
 */
export function numberDrawn(wdoc: WDoc, p: WPara, pStyle: string | null): number | null {
  const size = Number(p.markProps.sz ?? NaN) / 2;
  const num = Number.isFinite(size) ? numberingOf(wdoc, p, pStyle) : null;
  const level = num === null ? undefined : listLevel(wdoc.numbering, wdoc.sheet, num.numId, num.ilvl);
  return level === undefined || level.sized || ["bullet", "none"].includes(level.fmt) ? null : size;
}

/** The language of a paragraph's mark, which its list label is written in: its own, its style's, the defaults'. */
function markLang(wdoc: WDoc, p: WPara, pStyle: string | null): string | null {
  return effectiveProps(wdoc.sheet, pStyle, null, p.markProps).lang ?? null;
}

/** Advances the story's list counter for a shown paragraph and returns its list membership. */
export function listOf(
  wdoc: WDoc,
  counter: ListCounter,
  p: WPara,
  pStyle: string | null,
): ViewText["list"] {
  const num = numberingOf(wdoc, p, pStyle);
  if (num === null) return null;
  const next = counter.next(num.numId, num.ilvl, markLang(wdoc, p, pStyle));
  return next === null ? null : { listId: num.numId, level: num.ilvl, label: next.label };
}

const SECTION_TYPES: Readonly<Record<string, string>> = {
  nextPage: "next page",
  continuous: "continuous",
  evenPage: "even page",
  oddPage: "odd page",
  nextColumn: "next column",
};

/** "next page", "continuous, landscape": how the section that ends here starts the next. */
export function sectionFacts(n: Named, sect: number): string {
  const type = child(n, sect, "w:type");
  const facts = [
    SECTION_TYPES[(type < 0 ? undefined : wVal(n, type)) ?? "nextPage"] ?? "next page",
  ];
  const size = child(n, sect, "w:pgSz");
  if (size >= 0 && attr(n, size, "w", "orient") === "landscape") facts.push("landscape");
  return facts.join(", ");
}
