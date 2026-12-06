// The workbook's change card, check report and turn-statement entry: sheets first, then values, computed from the
// base and the draft, never from the claim.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { VersionId } from "@agentic-office/types";
import { NotDoneSchema, type NotDone } from "../change-card.ts";
import { TurnLedgerSchema, type TurnLedger } from "../ledger.ts";
import { VersionIdSchema } from "../schemas.ts";
import { SheetChangedUnitSchema, type SheetChangedUnit } from "./checks.ts";
import { DepartureKindSchema, type Departure } from "./model-values.ts";

export interface SheetCard {
  readonly format: "xlsx";
  readonly doc: string;
  readonly sheets: readonly {
    readonly sheet: string;
    readonly set: number;
    /** Cells whose look changed and whose value did not. */
    readonly formatted: number;
    readonly recalculated: number;
    readonly rows: { readonly inserted: number; readonly deleted: number };
    readonly columns: { readonly inserted: number; readonly deleted: number };
    readonly change: "added" | "renamed" | "moved" | "deleted" | "hidden" | "unhidden" | null;
    /** Its panes and widths as the card says them: "frozen below row 1", "columns A to F widened". */
    readonly layout: readonly string[];
    /** Its deleted lines by their labels: 'rows 10 and 11 deleted ("Grit removal, ridge" and...)'. */
    readonly deleted: readonly string[];
  }[];
  readonly values: readonly {
    readonly at: string;
    readonly label: string | null;
    /** The column's header, for a cell; null for an inserted line. */
    readonly header: string | null;
    readonly before: string;
    readonly after: string;
    readonly why: "set" | "recalculated" | "total";
  }[];
  readonly widened: readonly { readonly at: string; readonly from: string; readonly to: string }[];
  /**
   * Formulas whose text the turn's line ops rewrote and nobody set, as the write answers count them: a fill once, by
   * its column ("Rates column Requested"); `where` "the total row" groups a total row's (session/sheet/followed.ts).
   */
  readonly rewritten: readonly {
    readonly at: string;
    readonly label: string | null;
    readonly header: string | null;
    readonly now: string;
    readonly where: string | null;
  }[];
  /** Names, highlights, dropdowns and charts that followed the moved lines, in a person's words. */
  readonly followed: readonly string[];
  /** Highlights and dropdowns grown over the new lines: "the highlight on Lines!F5:F16, now F5:F17". */
  readonly grownRules: readonly string[];
  /** What went with deleted lines: 'the note on Lines!B11 "Check against..."', a highlight, a dropdown. */
  readonly removed: readonly string[];
  /** Each formatted cell or run of cells, with the looks it gained and lost, in the words of a receipt. */
  readonly formatted: readonly {
    readonly at: string;
    readonly gained: readonly string[];
    readonly lost: readonly string[];
  }[];
  readonly departuresAdded: readonly { readonly at: string; readonly kind: Departure["kind"] }[];
  readonly newErrors: readonly { readonly at: string; readonly error: string }[];
  readonly notComputed: number;
  /** The cells of notComputed with what the sheet calls them; label or header null: the sheet gives none. */
  readonly notComputedAt: readonly CardCell[];
  /** Cells not computed here since the file was opened, which the turn did not touch: "2 as before". */
  readonly notComputedBefore: readonly CardCell[];
  readonly notDone: readonly NotDone[];
  readonly notChecked: readonly string[];
}
export interface CardCell {
  readonly at: string;
  readonly label: string | null;
  readonly header: string | null;
}
/** What a workbook's checks never cover; honesty does not apply, for a workbook holds no tracked change. */
export type SheetNotChecked =
  | "excel_opens_without_repair"
  | "chart_pictures"
  | "computed_on_open"
  | "honesty";
/** One workbook of a turn statement, beside the Word documents. */
export interface SheetDocumentStatement {
  readonly doc: string;
  readonly committed: VersionId | null;
  readonly applied: "applied" | "applied_with_conflicts" | "failed_checks" | "nothing_to_apply";
  readonly changes: readonly SheetChangedUnit[];
  readonly ledger: TurnLedger;
  readonly card: SheetCard;
}

const n = z.number().int().min(0);
const cardCell = z.strictObject({
  at: z.string(),
  label: z.nullable(z.string()),
  header: z.nullable(z.string()),
});
const lines = z.strictObject({ inserted: n, deleted: n });
export const SheetCardSchema: Schema<SheetCard> = z.strictObject({
  format: z.literal("xlsx"),
  doc: z.string(),
  sheets: z.array(
    z.strictObject({
      sheet: z.string(),
      set: n,
      formatted: n,
      recalculated: n,
      rows: lines,
      columns: lines,
      change: z.nullable(z.enum(["added", "renamed", "moved", "deleted", "hidden", "unhidden"])),
      layout: z.array(z.string()),
      deleted: z.array(z.string()),
    }),
  ),
  values: z.array(
    z.strictObject({
      at: z.string(),
      label: z.nullable(z.string()),
      header: z.nullable(z.string()),
      before: z.string(),
      after: z.string(),
      why: z.enum(["set", "recalculated", "total"]),
    }),
  ),
  widened: z.array(z.strictObject({ at: z.string(), from: z.string(), to: z.string() })),
  rewritten: z.array(
    z.strictObject({
      at: z.string(),
      label: z.nullable(z.string()),
      header: z.nullable(z.string()),
      now: z.string(),
      where: z.nullable(z.string()),
    }),
  ),
  followed: z.array(z.string()),
  grownRules: z.array(z.string()),
  removed: z.array(z.string()),
  formatted: z.array(
    z.strictObject({ at: z.string(), gained: z.array(z.string()), lost: z.array(z.string()) }),
  ),
  departuresAdded: z.array(z.strictObject({ at: z.string(), kind: DepartureKindSchema })),
  newErrors: z.array(z.strictObject({ at: z.string(), error: z.string() })),
  notComputed: n,
  notComputedAt: z.array(cardCell),
  notComputedBefore: z.array(cardCell),
  notDone: z.array(NotDoneSchema),
  notChecked: z.array(z.string()),
});
export const SheetNotCheckedSchema: Schema<SheetNotChecked> = z.enum([
  "excel_opens_without_repair",
  "chart_pictures",
  "computed_on_open",
  "honesty",
]);
export const SheetDocumentStatementSchema: Schema<SheetDocumentStatement> = z.strictObject({
  doc: z.string(),
  committed: z.nullable(VersionIdSchema),
  applied: z.enum(["applied", "applied_with_conflicts", "failed_checks", "nothing_to_apply"]),
  changes: z.array(SheetChangedUnitSchema),
  ledger: TurnLedgerSchema,
  card: SheetCardSchema,
});
