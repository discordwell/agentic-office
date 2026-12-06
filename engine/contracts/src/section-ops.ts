// A section's page setup and set_section's schemas.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { PageSetup, SetSection } from "@agentic-office/types";
import { AnchorIdSchema, opt } from "./schemas.ts";

/** A page's side or a margin in points: up to 22 inches, Word's largest page. */
const pagePoints = z.number().min(0).max(1584);
const PAGE_SETUP = {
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
  linked: opt(z.literal(true)),
};
export const PageSetupSchema: Schema<PageSetup> = z.strictObject(PAGE_SETUP);
export const SetSectionSchema: Schema<SetSection> = z.strictObject({
  op: z.literal("set_section"),
  anchor: AnchorIdSchema,
  ...PAGE_SETUP,
});
