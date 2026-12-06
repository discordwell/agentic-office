// The turn statement. checks.ts re-exports it.
import { z } from "zod";
import { TurnIdSchema, type Schema } from "@agentic-office/tools";
import type { TurnId, VersionId } from "@agentic-office/types";
import { ChangeCardSchema, type ChangeCard } from "./change-card.ts";
import { DeckDocumentStatementSchema, type DeckDocumentStatement } from "./deck/card.ts";
import { TurnLedgerSchema, type TurnLedger } from "./ledger.ts";
import { PdfDocumentStatementSchema, type PdfDocumentStatement } from "./pdf/card.ts";
import { ChangedUnitSchema, type ChangedUnit } from "./receipt.ts";
import { opt, VersionIdSchema } from "./schemas.ts";
import { SheetDocumentStatementSchema, type SheetDocumentStatement } from "./sheet/card.ts";

export type TurnOutcome =
  | "edited"
  | "asked"
  | "declined"
  | "no_change"
  | "failed_checks"
  | "silent";
export type TurnTerminal =
  | "finished"
  | "finished_after_repair"
  | "closed_with_mismatch"
  | "closed_without_claim"
  | "failed_checks"
  | "cancelled"
  | "died"
  | "budget_exhausted";
type ClaimState = "matches" | "mismatch" | "missing";
export interface TurnStatement {
  readonly turn: TurnId;
  /** Decided from receipts and the door, the claim last. */
  readonly outcome: TurnOutcome;
  readonly terminal: TurnTerminal;
  readonly documents: readonly {
    readonly doc: string;
    /** null: nothing was saved for this document. */
    readonly committed: VersionId | null;
    readonly applied: "applied" | "applied_with_conflicts" | "failed_checks" | "nothing_to_apply";
    readonly changes: readonly ChangedUnit[];
    readonly ledger: TurnLedger;
    readonly card: ChangeCard;
  }[];
  /** The turn's workbooks. Absent: none. */
  readonly workbooks?: readonly SheetDocumentStatement[];
  /** The turn's decks. Absent: none. */
  readonly decks?: readonly DeckDocumentStatement[];
  /** The turn's PDFs. Absent: none. */
  readonly pdfs?: readonly PdfDocumentStatement[];
  readonly checks: "pass" | "fail" | "not_run";
  /** first: before any repair. */
  readonly claim: { readonly first: ClaimState; readonly final: ClaimState | "inferred" };
  /**
   * The versions this turn committed before a write after its closing call, each the base of the next. Absent:
   * the turn committed only what the documents name.
   */
  readonly earlier?: readonly VersionId[];
  /**
   * Each check that failed over a saved draft: the close records it, as not confirmed, and saves all the same.
   * Absent: none failed.
   */
  readonly unconfirmed?: readonly { readonly doc: string; readonly text: string }[];
  /** Rendered from the fields above. */
  readonly text: string;
}

const TurnOutcomeSchema: Schema<TurnOutcome> = z.enum([
  "edited",
  "asked",
  "declined",
  "no_change",
  "failed_checks",
  "silent",
]);
export const TurnTerminalSchema: Schema<TurnTerminal> = z.enum([
  "finished",
  "finished_after_repair",
  "closed_with_mismatch",
  "closed_without_claim",
  "failed_checks",
  "cancelled",
  "died",
  "budget_exhausted",
]);
const ClaimStateSchema: Schema<ClaimState> = z.enum(["matches", "mismatch", "missing"]);
export const TurnStatementSchema: Schema<TurnStatement> = z.strictObject({
  turn: TurnIdSchema,
  outcome: TurnOutcomeSchema,
  terminal: TurnTerminalSchema,
  documents: z.array(
    z.strictObject({
      doc: z.string(),
      committed: z.nullable(VersionIdSchema),
      applied: z.enum(["applied", "applied_with_conflicts", "failed_checks", "nothing_to_apply"]),
      changes: z.array(ChangedUnitSchema),
      ledger: TurnLedgerSchema,
      card: ChangeCardSchema,
    }),
  ),
  workbooks: opt(z.array(SheetDocumentStatementSchema)),
  decks: opt(z.array(DeckDocumentStatementSchema)),
  pdfs: opt(z.array(PdfDocumentStatementSchema)),
  checks: z.enum(["pass", "fail", "not_run"]),
  claim: z.strictObject({
    first: ClaimStateSchema,
    final: z.union([ClaimStateSchema, z.literal("inferred")]),
  }),
  earlier: opt(z.array(VersionIdSchema)),
  unconfirmed: opt(z.array(z.strictObject({ doc: z.string(), text: z.string() }))),
  text: z.string(),
});
