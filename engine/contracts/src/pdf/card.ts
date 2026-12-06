// The PDF's change card and turn-statement entry: the card's lines as facts, computed from the base and the
// draft, never from the claim. Fields first, then computed and not-computed fields, then notes, pages and marks
// waiting for review, then signatures and the second layer, then what was not checked.
import { z } from "zod";
import { ToolActorSchema, type Schema } from "@agentic-office/tools";
import type { AnchorId, DraftRev, SigKey, ToolActor, VersionId } from "@agentic-office/types";
import { NotDoneSchema, type NotDone } from "../change-card.ts";
import { TurnLedgerSchema, type TurnLedger } from "../ledger.ts";
import { AnchorIdSchema, DraftRevSchema, VersionIdSchema } from "../schemas.ts";
import { PdfChangedUnitSchema, type PdfChangedUnit } from "./checks.ts";
import { SigKeySchema } from "./model-values.ts";
import type { PdfApplied } from "./receipt.ts";

export interface PdfCard {
  readonly format: "pdf";
  readonly doc: string;
  readonly draft: DraftRev;
  /** Text and choice fields; a checkbox is in `ticked`, so the card counts boxes apart from fields. */
  readonly filled: readonly {
    readonly anchor: AnchorId;
    readonly label: string | null;
    readonly fullName: string;
    readonly after: string;
    readonly actor: ToolActor;
  }[];
  readonly ticked: readonly {
    readonly anchor: AnchorId;
    readonly label: string | null;
    readonly fullName: string;
    readonly checked: boolean;
    readonly actor: ToolActor;
  }[];
  readonly computed: readonly {
    readonly anchor: AnchorId;
    readonly label: string | null;
    readonly after: string;
  }[];
  readonly notComputed: readonly {
    readonly anchor: AnchorId;
    readonly label: string | null;
    readonly why: string;
  }[];
  readonly notes: readonly string[];
  readonly pages: readonly string[];
  readonly marksWaiting: number;
  readonly revisionsAdded: number;
  readonly write: PdfApplied["write"];
  readonly signatures: readonly {
    readonly sig: SigKey;
    readonly signer: string | null;
    readonly state: "kept" | "not_in_copy";
    readonly stampRemoved: boolean;
  }[];
  readonly secondLayer: "in_step" | "none";
  readonly shownBy: { readonly pdfium: number; readonly pdfjs: number; readonly of: number };
  readonly notDone: readonly NotDone[];
  /** Always: how Acrobat shows the form or a certification, how the file prints, the signer's trust. */
  readonly notChecked: readonly string[];
}
/** One PDF of a turn statement, beside the Word documents, the workbooks and the decks. */
export interface PdfDocumentStatement {
  readonly doc: string;
  readonly committed: VersionId | null;
  readonly applied: "applied" | "applied_with_conflicts" | "failed_checks" | "nothing_to_apply";
  readonly changes: readonly PdfChangedUnit[];
  readonly ledger: TurnLedger;
  readonly card: PdfCard;
}

const n = z.number().int().min(0);
const label = z.nullable(z.string());
export const PdfCardSchema: Schema<PdfCard> = z.strictObject({
  format: z.literal("pdf"),
  doc: z.string(),
  draft: DraftRevSchema,
  filled: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      label,
      fullName: z.string(),
      after: z.string(),
      actor: ToolActorSchema,
    }),
  ),
  ticked: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      label,
      fullName: z.string(),
      checked: z.boolean(),
      actor: ToolActorSchema,
    }),
  ),
  computed: z.array(z.strictObject({ anchor: AnchorIdSchema, label, after: z.string() })),
  notComputed: z.array(z.strictObject({ anchor: AnchorIdSchema, label, why: z.string() })),
  notes: z.array(z.string()),
  pages: z.array(z.string()),
  marksWaiting: n,
  revisionsAdded: n,
  write: z.enum(["appended", "compacted", "review_only"]),
  signatures: z.array(
    z.strictObject({
      sig: SigKeySchema,
      signer: z.nullable(z.string()),
      state: z.enum(["kept", "not_in_copy"]),
      stampRemoved: z.boolean(),
    }),
  ),
  secondLayer: z.enum(["in_step", "none"]),
  shownBy: z.strictObject({ pdfium: n, pdfjs: n, of: n }),
  notDone: z.array(NotDoneSchema),
  notChecked: z.array(z.string()),
});
export const PdfDocumentStatementSchema: Schema<PdfDocumentStatement> = z.strictObject({
  doc: z.string(),
  committed: z.nullable(VersionIdSchema),
  applied: z.enum(["applied", "applied_with_conflicts", "failed_checks", "nothing_to_apply"]),
  changes: z.array(PdfChangedUnitSchema),
  ledger: TurnLedgerSchema,
  card: PdfCardSchema,
});
