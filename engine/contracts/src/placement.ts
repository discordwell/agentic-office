// Where a header or footer shows: each section that draws it, on which pages, and whether that section names none of
// its own and shows the previous section's, which Word calls "Same as Previous".
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";

/**
 * every: every page of the section. other: every page but the first, which has its own (w:titlePg). odd and even:
 * the document sets odd and even pages apart (w:evenAndOddHeaders). first: the section's first page.
 */
export type PageKind = "every" | "other" | "odd" | "even" | "first";
export interface StoryPlace {
  /** From 1, in the order the document's section properties come. */
  readonly section: number;
  readonly pages: PageKind;
  readonly linked: boolean;
}
export const StoryPlaceSchema: Schema<StoryPlace> = z.strictObject({
  section: z.number().int().min(1),
  pages: z.enum(["every", "other", "odd", "even", "first"]),
  linked: z.boolean(),
});
