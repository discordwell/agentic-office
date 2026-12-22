// A deck's receipt and the effect its guard verifies. DeckApplied extends the shared AppliedEnvelope, so the
// outcome, the key, the actor, the draft and the ledger are one shape in every format.
import { z } from "zod";
import {
  CallIdSchema,
  ToolActorSchema,
  UnknownSchema,
  type Schema,
  type Unknown,
} from "@agentic-office/tools";
import type {
  AnchorId,
  Box,
  ClassId,
  DeckNodeKind,
  DeckOp,
  Emu,
  OpId,
  PartName,
} from "@agentic-office/types";
import { TurnLedgerSchema } from "../ledger.ts";
import { PersonChangeNoteSchema } from "../projection.ts";
import { RefusedSchema, type AppliedEnvelope, type Refused } from "../receipt.ts";
import {
  AnchorIdSchema,
  DeckNodeKindSchema,
  DraftRevSchema,
  IdempotencyKeySchema,
  OpIdSchema,
  PartNameSchema,
} from "../schemas.ts";
import { FitFactSchema, type FitFact } from "./fit.ts";
import {
  BoxSchema,
  ClassIdSchema,
  EmuSchema,
  ClassLookSchema,
  DeckDepartureSchema,
  type ClassLook,
  type DeckDeparture,
} from "./model-values.ts";
import { DeckNoteSchema, type DeckNote } from "./receipt-notes.ts";

/** What a deck receipt's `asked` names: an op of the batch, or the revert a doc.revert receipt reports. */
export type DeckAskedKind = DeckOp["op"] | "revert_ops";
/** The surfaces a receipt names, as for Word, with a slide, a part, and the deck-wide parts a person names. */
export type DeckReceiptSurface =
  | { readonly slide: AnchorId }
  | { readonly part: PartName }
  | { readonly named: "layouts" | "masters" | "theme" | "notes_master" };
export type DeckSurfaceFact =
  | {
      readonly surface: DeckReceiptSurface;
      readonly state: "proven_changed";
      readonly proof: "unit_diff";
    }
  | {
      readonly surface: DeckReceiptSurface;
      readonly state: "proven_unchanged";
      readonly proof: "bytes_equal" | "units_equal";
    }
  | { readonly surface: DeckReceiptSurface; readonly state: "not_proven" };
export interface DeckApplied extends AppliedEnvelope<DeckNote> {
  readonly format: "pptx";
  readonly mode: "direct";
  readonly asked: readonly {
    readonly op: OpId;
    readonly kind: DeckAskedKind;
    readonly anchors: readonly AnchorId[];
    readonly slide: number;
    readonly label: string;
    readonly guard: "expect" | "label" | "text_only";
    /** The class of the unit it wrote, a paragraph's or a one-paragraph piece's; null where it has none. */
    readonly klass: ClassId | null;
  }[];
  readonly words: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly before: string;
    readonly after: string;
    readonly landed: { readonly inserted: number; readonly deleted: number };
  }[];
  readonly pieces: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly before: Box | null;
    readonly after: Box | null;
    readonly what: string;
    /** A connector led by the pieces it joins, or the words beside one, led by it: no op named it. */
    readonly led?: "arrow" | "label";
  }[];
  readonly slides: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly change:
      | "added"
      | "duplicated"
      | "moved"
      | "deleted"
      | "hidden"
      | "unhidden"
      | "relayout";
    readonly number: { readonly before: number | null; readonly after: number | null };
  }[];
  /** New anchors, each with the op that made it; a duplicate's each mapped from its source's. */
  readonly made: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly kind: DeckNodeKind;
    readonly slide: number;
    readonly label: string;
    readonly from: AnchorId | null;
  }[];
  /** Every changed box, and every box a change now overlaps. */
  readonly fit: readonly FitFact[];
  readonly departures: {
    readonly added: readonly DeckDeparture[];
    readonly fixed: readonly DeckDeparture[];
    readonly left: readonly DeckDeparture[];
  };
  /** "2 animation effects of {g3y5pq}", "the link on slide 2 to slide 4", "the old image, which nothing else used" */
  readonly removedWith: readonly string[];
  /** A class or theme write: how far it went. */
  readonly reach: { readonly slides: number; readonly pieces: number } | null;
  readonly surfaces: readonly DeckSurfaceFact[];
  /** Each changed box as a read shows it, "6 bullets, 1 sub-point", with its facts: "builds one bullet at a time". */
  readonly boxes: readonly {
    readonly anchor: AnchorId;
    readonly slide: number;
    readonly summary: string;
    readonly facts: readonly string[];
    /** How far its text ran over before the write; null when it fitted. */
    readonly wasOver: Emu | null;
    /** Its paragraphs after the write as a read prints them, so a write is checked without a read. */
    readonly paragraphs: readonly {
      readonly anchor: AnchorId | null;
      readonly level: number;
      readonly bullet: string | null;
      readonly text: string;
    }[];
  }[];
  /** Every slide whose number the batch changed and that no slide row names: a slide after an added one. */
  readonly order: readonly {
    readonly anchor: AnchorId;
    readonly title: string | null;
    readonly before: number | null;
    readonly after: number | null;
  }[];
  /**
   * What the core says beside the facts: what a copy carried, a layout kept, the class moved bullets took. A class or
   * theme write's own line starts "deck-wide: ", a revert's look line "look back ", and the receipt lists `members`
   * under the last one.
   */
  readonly said: readonly string[];
  /** Each piece a class write moved or a revert restyled: where a read shows it, and its look now, "colour accent1". */
  readonly members: readonly {
    readonly anchor: AnchorId;
    readonly slide: number;
    readonly label: string;
    readonly look: string;
  }[];
}
/** What a deck write returns: exactly one of applied, refused or unknown. */
export type DeckWriteResult = DeckApplied | Refused | Unknown;
/** One unit a batch declared, with what it must hold after the batch; null where the batch declares nothing. */
export interface DeclaredDeckUnit {
  readonly op: OpId;
  readonly anchor: AnchorId;
  readonly kind: DeckNodeKind;
  /** Its line as the projection prints it. */
  readonly text: string | null;
  readonly box: Box | null;
  readonly look: ClassLook | null;
  /** The parts and addresses the links the op wrote on its words name. */
  readonly links?: readonly string[];
}
/**
 * What a deck batch did, for the effect guard: every unit it declared, the anchors it made and removed, the slide order
 * after it, the fit it computed, and every part it may change. Anything else that differs refuses with core_fault.
 */
export interface DeckEffect {
  readonly format: "pptx";
  readonly declared: readonly DeclaredDeckUnit[];
  readonly made: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly kind: DeckNodeKind;
    readonly from: AnchorId | null;
  }[];
  readonly removed: readonly { readonly op: OpId; readonly anchor: AnchorId }[];
  readonly slideOrder: readonly AnchorId[];
  readonly fit: readonly FitFact[];
  readonly parts: readonly PartName[];
}

const n = z.number().int().min(0);
const DeckReceiptSurfaceSchema: Schema<DeckReceiptSurface> = z.union([
  z.strictObject({ slide: AnchorIdSchema }),
  z.strictObject({ part: PartNameSchema }),
  z.strictObject({ named: z.enum(["layouts", "masters", "theme", "notes_master"]) }),
]);
export const DeckSurfaceFactSchema: Schema<DeckSurfaceFact> = z.union([
  z.strictObject({
    surface: DeckReceiptSurfaceSchema,
    state: z.literal("proven_changed"),
    proof: z.literal("unit_diff"),
  }),
  z.strictObject({
    surface: DeckReceiptSurfaceSchema,
    state: z.literal("proven_unchanged"),
    proof: z.enum(["bytes_equal", "units_equal"]),
  }),
  z.strictObject({ surface: DeckReceiptSurfaceSchema, state: z.literal("not_proven") }),
]);
const DECK_ASKED_KINDS = [
  "replace_words",
  "insert_paragraphs",
  "delete_units",
  "deck_format_runs",
  "set_level",
  "move_bullets",
  "add_table",
  "edit_table",
  "add_shapes",
  "add_picture",
  "add_drawing",
  "place",
  "connect",
  "replace_picture",
  "set_look",
  "match",
  "set_theme",
  "set_file",
  "chart_data",
  "add_chart",
  "chart_look",
  "set_footers",
  "add_master_picture",
  "edit_master_piece",
  "set_drawn_picture",
  "set_drawn_words",
  "add_slide",
  "duplicate_slide",
  "move_slide",
  "delete_slide",
  "set_background",
  "hide_slide",
  "unhide_slide",
  "apply_layout",
  "add_placeholder",
  "section_start",
  "section_rename",
  "section_delete",
  "revert_ops",
] as const satisfies readonly DeckAskedKind[];
const departures = z.array(DeckDepartureSchema);
export const DeckAppliedSchema: Schema<DeckApplied> = z.strictObject({
  format: z.literal("pptx"),
  outcome: z.literal("applied"),
  call: CallIdSchema,
  key: IdempotencyKeySchema,
  replayed: z.boolean(),
  actor: ToolActorSchema,
  mode: z.literal("direct"),
  via: z.literal("core"),
  draft: z.strictObject({ before: DraftRevSchema, after: DraftRevSchema }),
  asked: z.array(
    z.strictObject({
      op: OpIdSchema,
      kind: z.enum(DECK_ASKED_KINDS),
      anchors: z.array(AnchorIdSchema),
      slide: z.number().int().min(1),
      label: z.string(),
      guard: z.enum(["expect", "label", "text_only"]),
      klass: z.nullable(ClassIdSchema),
    }),
  ),
  words: z.array(
    z.strictObject({
      op: OpIdSchema,
      anchor: AnchorIdSchema,
      before: z.string(),
      after: z.string(),
      landed: z.strictObject({ inserted: n, deleted: n }),
    }),
  ),
  pieces: z.array(
    z.strictObject({
      op: OpIdSchema,
      anchor: AnchorIdSchema,
      before: z.nullable(BoxSchema),
      after: z.nullable(BoxSchema),
      what: z.string(),
      led: z.exactOptional(z.enum(["arrow", "label"])),
    }),
  ),
  slides: z.array(
    z.strictObject({
      op: OpIdSchema,
      anchor: AnchorIdSchema,
      change: z.enum(["added", "duplicated", "moved", "deleted", "hidden", "unhidden", "relayout"]),
      number: z.strictObject({
        before: z.nullable(z.number().int().min(1)),
        after: z.nullable(z.number().int().min(1)),
      }),
    }),
  ),
  made: z.array(
    z.strictObject({
      op: OpIdSchema,
      anchor: AnchorIdSchema,
      kind: DeckNodeKindSchema,
      slide: z.number().int().min(1),
      label: z.string(),
      from: z.nullable(AnchorIdSchema),
    }),
  ),
  fit: z.array(FitFactSchema),
  departures: z.strictObject({ added: departures, fixed: departures, left: departures }),
  removedWith: z.array(z.string()),
  reach: z.nullable(z.strictObject({ slides: n, pieces: n })),
  surfaces: z.array(DeckSurfaceFactSchema),
  boxes: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      slide: z.number().int().min(1),
      summary: z.string(),
      facts: z.array(z.string()),
      wasOver: z.nullable(EmuSchema),
      paragraphs: z.array(
        z.strictObject({
          anchor: z.nullable(AnchorIdSchema),
          level: z.number().int().min(1),
          bullet: z.nullable(z.string()),
          text: z.string(),
        }),
      ),
    }),
  ),
  order: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      title: z.nullable(z.string()),
      before: z.nullable(z.number().int().min(1)),
      after: z.nullable(z.number().int().min(1)),
    }),
  ),
  said: z.array(z.string()),
  members: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      slide: z.number().int().min(1),
      label: z.string(),
      look: z.string(),
    }),
  ),
  notes: z.array(DeckNoteSchema),
  changedSinceBase: z.array(PersonChangeNoteSchema),
  turn: TurnLedgerSchema,
});
export const DeckWriteResultSchema: Schema<DeckWriteResult> = z.union([
  DeckAppliedSchema,
  RefusedSchema,
  UnknownSchema,
]);
export const DeclaredDeckUnitSchema: Schema<DeclaredDeckUnit> = z.strictObject({
  op: OpIdSchema,
  anchor: AnchorIdSchema,
  kind: DeckNodeKindSchema,
  text: z.nullable(z.string()),
  box: z.nullable(BoxSchema),
  look: z.nullable(ClassLookSchema),
});
