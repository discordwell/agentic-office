// A section's page setup and set_section's schemas.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { PageLayout, SetSection } from "@agentic-office/types";
import { AnchorIdSchema, opt } from "./schemas.ts";

/** A page's side or a margin in points: up to 22 inches, Word's largest page. */
const pagePoints = z.number().min(0).max(1584);
const PAGE_LAYOUT = {
  orientation: opt(z.enum(["portrait", "landscape"])),
  paper: opt(z.tuple([pagePoints.positive(), pagePoints.positive()])),
  margins: opt(
    z.strictObject({
      top: opt(pagePoints),
      right: opt(pagePoints),
      bottom: opt(pagePoints),
      left: opt(pagePoints),
    }),
  ),
  columns: opt(z.number().int().min(1).max(16)),
};
const headersAndFooters = z.union([z.literal(true), z.enum(["header", "footer"])]);
export const PageLayoutSchema: Schema<PageLayout> = z.strictObject(PAGE_LAYOUT);
export const SetSectionSchema: Schema<SetSection> = z.strictObject({
  op: z.literal("set_section"),
  anchor: AnchorIdSchema,
  after: opt(z.literal(true)),
  start: opt(z.enum(["nextPage", "continuous", "evenPage", "oddPage"])),
  ...PAGE_LAYOUT,
  linked: opt(headersAndFooters),
  own: opt(headersAndFooters),
  firstPage: opt(z.boolean()),
  pageNumbersFrom: opt(z.number().int().min(0).max(32767).nullable()),
  make: opt(
    z
      .array(
        z.strictObject({
          which: z.enum(["header", "footer"]),
          pages: z.enum(["every", "first", "even"]),
          copy: opt(z.literal(true)),
        }),
      )
      .min(1)
      .max(4),
  ),
  keepWidths: opt(z.array(AnchorIdSchema).min(1)),
});
