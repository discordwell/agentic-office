// The deck's row of FormatTypes (core-effect.ts), and what its effect guard and its turn-end checks read.
// engine/service/src/session/deck/ implements its FormatCore.
import type { AnchorId, PartName } from "@agentic-office/types";
import type { OpenLimits } from "../core.ts";
import type { DeckCard } from "./card.ts";
import type { FitFact } from "./fit.ts";
import type { DeckProposalEntry } from "./ops.ts";
import type { DeckApplied, DeckEffect, DeclaredDeckUnit } from "./receipt.ts";
import type { DeckNote } from "./receipt-notes.ts";

/** What a deck's effect guard finds. Any refuses the batch with core_fault, and the draft does not move. */
export interface DeckEffectDiff {
  readonly anchor: AnchorId | null;
  readonly what:
    | "declared_unit_differs"
    | "untouched_unit_differs"
    | "fit_differs"
    | "part_outside_effect"
    | "id_not_unique"
    | "reference_unresolved"
    | "graphic_frame_unplaced";
  readonly detail: string;
}
/** A deck's turn-end context: the units the receipts name, the parts written, and the fit the receipts printed. */
export interface DeckCheckContext {
  readonly limits: OpenLimits;
  readonly declared: readonly DeclaredDeckUnit[];
  readonly parts: readonly PartName[];
  /** What `layout` compares the draft with: a defect is added when no receipt's fit before it held it. */
  readonly fit: readonly FitFact[];
  /** pa-noflags and pa-coarse record the layout statements and raise no layout_defect_not_disclosed. */
  readonly defectsShown: boolean;
}
export interface DeckFormatRow {
  readonly effect: DeckEffect;
  readonly diff: DeckEffectDiff;
  readonly applied: DeckApplied;
  readonly note: DeckNote;
  readonly card: DeckCard;
  readonly entry: DeckProposalEntry;
  readonly checks: DeckCheckContext;
}
