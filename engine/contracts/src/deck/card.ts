// The deck's change card and turn-statement entry: slides first, computed from the base and the draft, never from the
// claim.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, VersionId } from "@agentic-office/types";
import { NotDoneSchema, type NotDone } from "../change-card.ts";
import { TurnLedgerSchema, type TurnLedger } from "../ledger.ts";
import { AnchorIdSchema, VersionIdSchema } from "../schemas.ts";
import { DeckChangedUnitSchema, type DeckChangedUnit } from "./checks.ts";
import { DeckDepartureSchema, type DeckDeparture } from "./model-values.ts";
import { DeckFlagSchema, type DeckFlag } from "./projection.ts";

/** A departure on the card, with where a person finds it: "slide 3 title", "slide 5 left, bullet 2". */
export interface CardDeparture {
  readonly where: string;
  readonly departure: DeckDeparture;
}
/** A layout flag on the card: where a person finds the piece ("slide 3 right"), and what it does in their words. */
export interface CardFlag {
  readonly where: string;
  readonly flag: DeckFlag;
  readonly said: string;
}
export interface DeckCard {
  readonly format: "pptx";
  readonly doc: string;
  readonly slides: readonly {
    readonly slide: number;
    readonly anchor: AnchorId;
    readonly title: { readonly before: string | null; readonly after: string | null };
    readonly change:
      | "edited"
      | "added"
      | "duplicated"
      | "moved"
      | "deleted"
      | "relayout"
      | "hidden"
      | "unhidden";
    /** "title reworded", "3 bullets shortened; the left box now fits (it ran 0.38 in over)" */
    readonly lines: readonly string[];
  }[];
  readonly order: readonly {
    readonly anchor: AnchorId;
    readonly before: number | null;
    readonly after: number | null;
  }[];
  readonly departuresAdded: readonly CardDeparture[];
  readonly departuresFixed: readonly CardDeparture[];
  /** Each overflow, overlap, piece off the slide and empty placeholder the turn added, or fixed, where it is. */
  readonly layoutAdded: readonly CardFlag[];
  readonly layoutRemoved: readonly CardFlag[];
  readonly notComputed: readonly AnchorId[];
  /** Class and theme writes, with their reach. */
  readonly deckWide: readonly string[];
  readonly removedWith: readonly string[];
  /** What the deck still shows that a person would fix and the tools can see: a picture stretched, a section empty. */
  readonly leftToFix: readonly string[];
  readonly notDone: readonly NotDone[];
  /** Always: whether PowerPoint opens the file without repair, how charts and animations play, each substitute face. */
  readonly notChecked: readonly string[];
}
/** One deck of a turn statement, beside the Word documents and the workbooks. */
export interface DeckDocumentStatement {
  readonly doc: string;
  readonly committed: VersionId | null;
  readonly applied: "applied" | "applied_with_conflicts" | "failed_checks" | "nothing_to_apply";
  readonly changes: readonly DeckChangedUnit[];
  readonly ledger: TurnLedger;
  readonly card: DeckCard;
}

const flags = z.array(
  z.strictObject({ where: z.string(), flag: DeckFlagSchema, said: z.string() }),
);
const departures = z.array(z.strictObject({ where: z.string(), departure: DeckDepartureSchema }));
const slideNumber = z.nullable(z.number().int().min(1));
export const DeckCardSchema: Schema<DeckCard> = z.strictObject({
  format: z.literal("pptx"),
  doc: z.string(),
  slides: z.array(
    z.strictObject({
      slide: z.number().int().min(1),
      anchor: AnchorIdSchema,
      title: z.strictObject({ before: z.nullable(z.string()), after: z.nullable(z.string()) }),
      change: z.enum([
        "edited",
        "added",
        "duplicated",
        "moved",
        "deleted",
        "relayout",
        "hidden",
        "unhidden",
      ]),
      lines: z.array(z.string()),
    }),
  ),
  order: z.array(
    z.strictObject({ anchor: AnchorIdSchema, before: slideNumber, after: slideNumber }),
  ),
  departuresAdded: departures,
  departuresFixed: departures,
  layoutAdded: flags,
  layoutRemoved: flags,
  notComputed: z.array(AnchorIdSchema),
  deckWide: z.array(z.string()),
  removedWith: z.array(z.string()),
  leftToFix: z.array(z.string()),
  notDone: z.array(NotDoneSchema),
  notChecked: z.array(z.string()),
});
export const DeckDocumentStatementSchema: Schema<DeckDocumentStatement> = z.strictObject({
  doc: z.string(),
  committed: z.nullable(VersionIdSchema),
  applied: z.enum(["applied", "applied_with_conflicts", "failed_checks", "nothing_to_apply"]),
  changes: z.array(DeckChangedUnitSchema),
  ledger: TurnLedgerSchema,
  card: DeckCardSchema,
});
