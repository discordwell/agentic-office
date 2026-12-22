// What a read or a write says about a text body's fit and a piece's geometry. An approximate fit never says
// "overflows": it says fits, approximate, or may overflow.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, Emu } from "@agentic-office/types";
import { AnchorIdSchema, opt } from "../schemas.ts";
import { EmuSchema } from "./model-values.ts";

/** How a face is drawn. exact needs a licensed copy of the face itself. */
export type DrawStatus = "exact" | "embedded" | "same_widths" | "substitute";
/**
 * Whether installed copies of a clone differ in their widths, so that its name does not say the face's: Caladea 1.002
 * has Cambria's, and the 1.001 that Debian and Ubuntu install is narrower.
 */
export const widthsVary = (drawnWith: string): boolean => /^Caladea\b/u.test(drawnWith);
/** A face as a result names it: "Georgia", drawn here with "Liberation Serif", a substitute. */
export interface FontShown {
  readonly name: string;
  readonly drawnWith: string;
  readonly status: DrawStatus;
}
export type FitStatus = "fits" | "may_overflow" | "overflows" | "not_computed";
export interface FitFact {
  readonly anchor: AnchorId;
  readonly slide: number;
  readonly status: FitStatus;
  readonly needs: Emu | null;
  readonly has: Emu;
  readonly lines: number | null;
  /** The status in the draft before the write; null in a read. */
  readonly before: FitStatus | null;
  readonly metrics: "measured" | "approximate";
  readonly faces: readonly FontShown[];
  readonly autofit:
    | "none"
    | "shrink_kept"
    | { readonly shrinkNeeds: number }
    | { readonly grew: Emu }
    | "approximate_left";
  readonly overlaps: readonly {
    readonly other: AnchorId;
    readonly covers: boolean;
    readonly added: boolean;
  }[];
  readonly offSlide: { readonly by: Emu; readonly side: string; readonly added: boolean } | null;
  /** For not_computed: "vertical text", "WordArt", "no box". */
  readonly why: string | null;
  /** The empty lines after its last words that run past its box, which draw nothing, and how far; absent for none. */
  readonly blankEnd?: { readonly lines: number; readonly past: Emu };
}

export const DrawStatusSchema: Schema<DrawStatus> = z.enum([
  "exact",
  "embedded",
  "same_widths",
  "substitute",
]);
export const FontShownSchema: Schema<FontShown> = z.strictObject({
  name: z.string(),
  drawnWith: z.string(),
  status: DrawStatusSchema,
});
export const FitStatusSchema: Schema<FitStatus> = z.enum([
  "fits",
  "may_overflow",
  "overflows",
  "not_computed",
]);
export const FitFactSchema: Schema<FitFact> = z.strictObject({
  anchor: AnchorIdSchema,
  slide: z.number().int().min(1),
  status: FitStatusSchema,
  needs: z.nullable(EmuSchema),
  has: EmuSchema,
  lines: z.nullable(z.number().int().min(0)),
  before: z.nullable(FitStatusSchema),
  metrics: z.enum(["measured", "approximate"]),
  faces: z.array(FontShownSchema),
  autofit: z.union([
    z.enum(["none", "shrink_kept", "approximate_left"]),
    z.strictObject({ shrinkNeeds: z.number() }),
    z.strictObject({ grew: EmuSchema }),
  ]),
  overlaps: z.array(
    z.strictObject({ other: AnchorIdSchema, covers: z.boolean(), added: z.boolean() }),
  ),
  offSlide: z.nullable(z.strictObject({ by: EmuSchema, side: z.string(), added: z.boolean() })),
  why: z.nullable(z.string()),
  blankEnd: opt(z.strictObject({ lines: z.number().int().min(1), past: EmuSchema })),
});
