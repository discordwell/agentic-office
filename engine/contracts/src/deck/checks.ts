// What the turn-end checks say about a deck, apart from checks.ts as the workbook's are: the package, scope, layout
// and round-trip statements, each from the closed catalogue. No layout statement fails by itself; hiding it is what
// fails (claims).
import { z } from "zod";
import { ToolActorSchema, type Schema } from "@agentic-office/tools";
import type { AnchorId, Box, Emu, PartName, ToolActor } from "@agentic-office/types";
import { AnchorIdSchema, PartNameSchema } from "../schemas.ts";
import { BoxSchema, EmuSchema } from "./model-values.ts";

/** The package statements are the package check's; the rest name their check before the dot. */
export type DeckStatement =
  | {
      readonly kind: "deck.slide_id_invalid";
      readonly id: number;
      readonly why: "duplicate" | "below_256" | "too_large";
    }
  /** A duplicate on one slide that the base did not hold. */
  | { readonly kind: "deck.shape_id_duplicate"; readonly slide: number; readonly id: number }
  | { readonly kind: "deck.layout_link_broken"; readonly slide: number }
  | { readonly kind: "deck.notes_link_broken"; readonly slide: number }
  | { readonly kind: "deck.timing_target_missing"; readonly slide: number; readonly spid: number }
  | {
      readonly kind: "deck.text_range_invalid";
      readonly slide: number;
      readonly spid: number;
      readonly range: string;
    }
  | { readonly kind: "deck.section_orphan"; readonly section: string; readonly id: number }
  /** Two slides reach one chart, SmartArt or OLE part that the base did not share. */
  | {
      readonly kind: "deck.graphic_shared";
      readonly part: PartName;
      readonly slides: readonly number[];
    }
  | { readonly kind: "deck.content_type_missing"; readonly part: PartName }
  /** A unit differs from the base under the same anchor and no receipt names it. */
  | {
      readonly kind: "scope.unreceipted_unit";
      readonly anchor: AnchorId;
      readonly unit: "paragraph" | "piece" | "notes" | "slide";
    }
  | {
      readonly kind: "layout.overflow_added";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly by: Emu;
    }
  | {
      readonly kind: "layout.overlap_added";
      readonly anchor: AnchorId;
      readonly other: AnchorId;
      readonly slide: number;
    }
  | {
      readonly kind: "layout.off_slide_added";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly side: "left" | "right" | "top" | "bottom";
    }
  | {
      readonly kind: "layout.fit_not_computed";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly why: string;
    }
  /** The reopened draft projects a unit differently. */
  | {
      readonly kind: "round_trip.unit_differs";
      readonly anchor: AnchorId;
      readonly before: string;
      readonly after: string;
    };
/** One unit a deck turn changed, as the turn statement lists it. */
export type DeckChangedUnit =
  | {
      readonly change: "text";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly before: string;
      readonly after: string;
      readonly actor: ToolActor;
    }
  | {
      readonly change: "inserted";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly after: string;
      readonly actor: ToolActor;
    }
  | {
      readonly change: "deleted";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly before: string;
      readonly actor: ToolActor;
    }
  | {
      readonly change: "piece";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly before: Box | null;
      readonly after: Box | null;
      readonly actor: ToolActor;
    }
  /** A paragraph moved into another box, or among its box's paragraphs; `from` is its slide's number before. */
  | {
      readonly change: "moved";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly from: number;
      readonly text: string;
      readonly actor: ToolActor;
    }
  /** A unit whose words and box are as they were and whose look changed; `text` is its words, a line per paragraph. */
  | {
      readonly change: "look";
      readonly anchor: AnchorId;
      readonly slide: number;
      readonly text: string;
      readonly actor: ToolActor;
    }
  | {
      readonly change: "slide";
      readonly anchor: AnchorId;
      /** "added", "moved from 5 to 4", "layout Two Content" */
      readonly what: string;
      readonly actor: ToolActor;
    }
  /** A chart whose words or points changed: what a person would say changed, and its words and points now. */
  | {
      readonly change: "chart";
      readonly anchor: AnchorId;
      readonly slide: number;
      /** "series \"Q3 2026\" added", "title reworded" */
      readonly what: readonly string[];
      readonly text: string;
      readonly actor: ToolActor;
    };

const DECK_KINDS: ReadonlySet<string> = new Set([
  "scope.unreceipted_unit",
  "layout.overflow_added",
  "layout.overlap_added",
  "layout.off_slide_added",
  "layout.fit_not_computed",
  "round_trip.unit_differs",
]);
export const isDeckStatement = (s: { readonly kind: string }): s is DeckStatement =>
  s.kind.startsWith("deck.") || DECK_KINDS.has(s.kind);

const inches = (e: Emu): string => (e / 914_400).toFixed(2);

function packageText(s: PackageStatement): string {
  switch (s.kind) {
    case "deck.slide_id_invalid":
      return `slide id ${s.id} is ${s.why === "duplicate" ? "used twice" : s.why === "below_256" ? "below 256" : "2^31 or more"}`;
    case "deck.shape_id_duplicate":
      return `shape id ${s.id} is used twice on slide ${s.slide}`;
    case "deck.layout_link_broken":
      return `slide ${s.slide} does not reach a layout of a listed master`;
    case "deck.notes_link_broken":
      return `slide ${s.slide} and its notes slide do not point at each other`;
    case "deck.timing_target_missing":
      return `an animation on slide ${s.slide} names shape ${s.spid}, which is not on the slide`;
    case "deck.text_range_invalid":
      return `an animation on slide ${s.slide} names paragraphs ${s.range} of shape ${s.spid}, past its last paragraph`;
    case "deck.section_orphan":
      return `section "${s.section}" names slide id ${s.id}, which is not in the deck`;
    case "deck.graphic_shared":
      return `slides ${s.slides.join(" and ")} reach one ${s.part}, which the base did not share`;
    case "deck.content_type_missing":
      return `${s.part} has no content type`;
  }
}

type PackageStatement = Extract<DeckStatement, { readonly kind: `deck.${string}` }>;
const isPackage = (s: DeckStatement): s is PackageStatement => s.kind.startsWith("deck.");

export function deckStatementText(s: DeckStatement): string {
  return isPackage(s) ? packageText(s) : otherText(s);
}

function otherText(s: Exclude<DeckStatement, PackageStatement>): string {
  switch (s.kind) {
    case "scope.unreceipted_unit":
      return `{${s.anchor}}, a ${s.unit}, changed and no result names it`;
    case "layout.overflow_added":
      return `the text of {${s.anchor}} on slide ${s.slide} now overflows its box by ${inches(s.by)} in`;
    case "layout.overlap_added":
      return `{${s.anchor}} on slide ${s.slide} now overlaps {${s.other}}`;
    case "layout.off_slide_added":
      return `{${s.anchor}} on slide ${s.slide} now sits off the ${s.side} of the slide`;
    case "layout.fit_not_computed":
      return `the fit of {${s.anchor}} on slide ${s.slide} was not computed (${s.why})`;
    case "round_trip.unit_differs":
      return `{${s.anchor}} reads "${s.after}" after a save and reopen, not "${s.before}"`;
  }
}

const slide = z.number().int().min(1);
const side = z.enum(["left", "right", "top", "bottom"]);
export const DeckStatementSchema: Schema<DeckStatement> = z.discriminatedUnion("kind", [
  z.strictObject({
    kind: z.literal("deck.slide_id_invalid"),
    id: z.number().int(),
    why: z.enum(["duplicate", "below_256", "too_large"]),
  }),
  z.strictObject({ kind: z.literal("deck.shape_id_duplicate"), slide, id: z.number().int() }),
  z.strictObject({ kind: z.literal("deck.layout_link_broken"), slide }),
  z.strictObject({ kind: z.literal("deck.notes_link_broken"), slide }),
  z.strictObject({ kind: z.literal("deck.timing_target_missing"), slide, spid: z.number().int() }),
  z.strictObject({
    kind: z.literal("deck.text_range_invalid"),
    slide,
    spid: z.number().int(),
    range: z.string(),
  }),
  z.strictObject({
    kind: z.literal("deck.section_orphan"),
    section: z.string(),
    id: z.number().int(),
  }),
  z.strictObject({
    kind: z.literal("deck.graphic_shared"),
    part: PartNameSchema,
    slides: z.array(slide),
  }),
  z.strictObject({ kind: z.literal("deck.content_type_missing"), part: PartNameSchema }),
  z.strictObject({
    kind: z.literal("scope.unreceipted_unit"),
    anchor: AnchorIdSchema,
    unit: z.enum(["paragraph", "piece", "notes", "slide"]),
  }),
  z.strictObject({
    kind: z.literal("layout.overflow_added"),
    anchor: AnchorIdSchema,
    slide,
    by: EmuSchema,
  }),
  z.strictObject({
    kind: z.literal("layout.overlap_added"),
    anchor: AnchorIdSchema,
    other: AnchorIdSchema,
    slide,
  }),
  z.strictObject({
    kind: z.literal("layout.off_slide_added"),
    anchor: AnchorIdSchema,
    slide,
    side,
  }),
  z.strictObject({
    kind: z.literal("layout.fit_not_computed"),
    anchor: AnchorIdSchema,
    slide,
    why: z.string(),
  }),
  z.strictObject({
    kind: z.literal("round_trip.unit_differs"),
    anchor: AnchorIdSchema,
    before: z.string(),
    after: z.string(),
  }),
]);
export const DeckChangedUnitSchema: Schema<DeckChangedUnit> = z.union([
  z.strictObject({
    change: z.literal("text"),
    anchor: AnchorIdSchema,
    slide,
    before: z.string(),
    after: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("inserted"),
    anchor: AnchorIdSchema,
    slide,
    after: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("deleted"),
    anchor: AnchorIdSchema,
    slide,
    before: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("piece"),
    anchor: AnchorIdSchema,
    slide,
    before: z.nullable(BoxSchema),
    after: z.nullable(BoxSchema),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("moved"),
    anchor: AnchorIdSchema,
    slide,
    from: slide,
    text: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("look"),
    anchor: AnchorIdSchema,
    slide,
    text: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("slide"),
    anchor: AnchorIdSchema,
    what: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("chart"),
    anchor: AnchorIdSchema,
    slide,
    what: z.array(z.string()),
    text: z.string(),
    actor: ToolActorSchema,
  }),
]);
