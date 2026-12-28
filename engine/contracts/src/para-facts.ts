// A paragraph's spacing, keep with next and alignment as a receipt names them, in points and lines, its border and
// fill, and the words a result says them in.
import { z } from "zod";
import type { ParagraphBorder } from "@agentic-office/types";
import type { Schema } from "@agentic-office/tools";
import { opt } from "./schemas.ts";

export interface ParaFacts {
  readonly spaceBefore: number;
  readonly spaceAfter: number;
  /** "1 line", "1.15 lines", "exactly 12 pt" or "at least 12 pt". */
  readonly lineSpacing: string;
  readonly keepWithNext: boolean;
  /** "left", "center", "right" or "justify". */
  readonly align: string;
  /** "box", "line above", "line below", "bar at left" or "other sides", with " in 2F5496" for a colour; absent: none. */
  readonly border?: string;
  /** Its fill, six hex digits; absent: none. */
  readonly shade?: string;
  /** It starts a new page (w:pageBreakBefore); absent: it does not. */
  readonly pageBreak?: true;
  /** Its lines stay on one page (w:keepLines); absent: they need not. */
  readonly keepLines?: true;
}

export const ParaFactsSchema: Schema<ParaFacts> = z.strictObject({
  spaceBefore: z.number(),
  spaceAfter: z.number(),
  lineSpacing: z.string(),
  keepWithNext: z.boolean(),
  align: z.string(),
  border: opt(z.string()),
  shade: opt(z.string()),
  pageBreak: opt(z.literal(true)),
  keepLines: opt(z.literal(true)),
});

/** The paragraph properties a paragraph format sets. */
export interface ParaSetEffect {
  /** Here and in every look below that takes null: null takes the paragraph's own off, so its style's shows. */
  readonly before?: number | null;
  readonly after?: number | null;
  readonly line?: number | null;
  /** No space between it and a paragraph of its style beside it (w:contextualSpacing). */
  readonly close?: boolean | null;
  readonly keepNext?: boolean | null;
  /** Its lines stay on one page (w:keepLines). */
  readonly keepLines?: boolean | null;
  /** The paragraph starts a new page. */
  readonly pageBreak?: boolean | null;
  readonly align?: "left" | "center" | "right" | "both" | null;
  /** Its border's sides and their colour, six hex digits or "auto". */
  readonly border?: { readonly sides: ParagraphBorder; readonly color: string } | null;
  /** Its fill, six upper-case hex digits, or "none". */
  readonly shade?: string | null;
  /** Its own indent in twentieths of a point, `first` negative for hanging; null for none. */
  readonly indent?: {
    readonly left?: number;
    readonly right?: number;
    readonly first?: number;
  } | null;
  /** Its own tab stops, each place in twentieths of a point; null for none. */
  readonly tabs?:
    | readonly {
        readonly pos: number;
        readonly align?: string;
        readonly leader?: string;
      }[]
    | null;
  readonly toStyle?: true;
  /** The id of the style they are, where it is another than the block's (SetParagraph.ofStyle). */
  readonly ofStyle?: string;
}

/** "space before 0 pt · after 8 pt · line spacing 1.15 lines · keep with next · left", then a border and fill it has. */
export function paraText(p: ParaFacts): string {
  const keep = p.keepWithNext ? "keep with next" : "not kept with next";
  const look = [
    ...(p.border === undefined ? [] : [` · border ${p.border}`]),
    ...(p.shade === undefined ? [] : [` · shaded ${p.shade}`]),
  ].join("");
  return `space before ${p.spaceBefore} pt · after ${p.spaceAfter} pt · line spacing ${p.lineSpacing} · ${keep} · ${p.align}${look}`;
}
