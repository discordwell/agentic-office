// A PDF's receipt. PdfApplied extends the shared AppliedEnvelope, so the outcome, the key, the actor, the draft and the
// ledger are one shape in every format. It is rendered under the session's PdfViewSwitches: plain prints `fullName`
// wherever fb prints `label`.
import { z } from "zod";
import {
  CallIdSchema,
  ToolActorSchema,
  UnknownSchema,
  type Schema,
  type Unknown,
} from "@agentic-office/tools";
import type { AnchorId, OpId, PdfOp, SigKey } from "@agentic-office/types";
import { TurnLedgerSchema } from "../ledger.ts";
import { PersonChangeNoteSchema } from "../projection.ts";
import { RefusedSchema, type AppliedEnvelope, type Refused } from "../receipt.ts";
import { AnchorIdSchema, DraftRevSchema, IdempotencyKeySchema, OpIdSchema } from "../schemas.ts";
import { SignatureKindSchema, type SignatureKind } from "./model-facts.ts";
import { SigKeySchema } from "./model-values.ts";
import { PagesFactsSchema, type PagesFacts } from "./pages-facts.ts";
import { PdfNoteSchema, type PdfNote } from "./receipt-notes.ts";
import { OpFamilySchema, type OpFamily } from "./rights.ts";
import { StampFactSchema, type StampFact } from "./stamp-view.ts";

/** What a PDF receipt's `asked` names: an op of the batch, or the revert a doc.revert receipt reports. */
export type PdfAskedKind = PdfOp["op"] | "revert_ops";
/** The surfaces a receipt names, as for Word, with a page as one. */
export type PdfReceiptSurface =
  | { readonly page: number }
  /** count: how many the surface holds (for fields, those the write did not name); null where none is counted. */
  | {
      readonly named: "fields" | "notes" | "bookmarks" | "metadata" | "second_layer";
      readonly count: number | null;
    };
export type PdfSurfaceFact =
  | {
      readonly surface: PdfReceiptSurface;
      readonly state: "proven_changed";
      readonly proof: "object_diff";
    }
  | {
      readonly surface: PdfReceiptSurface;
      readonly state: "proven_unchanged";
      readonly proof: "bytes_equal" | "values_equal";
    }
  | { readonly surface: PdfReceiptSurface; readonly state: "not_proven" };
export interface PdfApplied extends AppliedEnvelope<PdfNote> {
  readonly format: "pdf";
  readonly mode: "direct";
  /** review_only: redaction marks, no byte changed. */
  readonly write: "appended" | "compacted" | "review_only";
  /** One per op, in the order sent: what the kernel's repeat rule reads. target: an anchor, or "page 3". */
  readonly asked: readonly {
    readonly op: OpId;
    readonly kind: PdfAskedKind;
    readonly target: string;
  }[];
  readonly fields: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly label: string | null;
    readonly fullName: string;
    readonly page: number;
    readonly before: string;
    readonly after: string;
    readonly stored: string;
    readonly repaired: string | null;
    readonly skipped: boolean;
    readonly guard: "expect" | "label" | "empty";
    /** Fields written with this one because they share its XFA node. */
    readonly xfaShared: readonly AnchorId[];
  }[];
  /**
   * Each field written with one of `fields` because they share its XFA node, such as a read-only copy on a later page,
   * as the reopened draft shows it. `of`: the field it was written with.
   */
  readonly shared: readonly {
    readonly anchor: AnchorId;
    readonly label: string | null;
    readonly fullName: string;
    readonly page: number;
    readonly after: string;
    readonly readOnly: boolean;
    readonly of: AnchorId;
  }[];
  /** label and fullName: as `fields` names a field, so fb and plain each name it their way. */
  readonly computed: readonly {
    readonly anchor: AnchorId;
    readonly label: string | null;
    readonly fullName: string;
    readonly before: string;
    readonly after: string;
    /** The value as stored, which a viewer that runs no form script shows. */
    readonly stored: string;
    readonly of: readonly AnchorId[];
  }[];
  /** shown: the value it still shows, as the form view prints it. */
  readonly notComputed: readonly {
    readonly anchor: AnchorId;
    readonly label: string | null;
    readonly fullName: string;
    readonly shown: string;
    readonly reads: readonly AnchorId[];
  }[];
  /** taken_out: the XFA layer is out of the form, so every viewer draws its fields (FillPlan.xfaOut). */
  readonly secondLayer: {
    readonly state: "in_step" | "none" | "taken_out";
    readonly fields: number;
  };
  /** The notes and highlights a write added, replied to or removed; `notes` is the envelope's receipt notes. */
  readonly annotations: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly page: number;
    readonly kind: string;
    readonly on: string | null;
    readonly change: "added" | "replied" | "changed" | "removed";
    /** The note's text after the write; before it, for a removal. */
    readonly text: string | null;
    /** Where an added note's mark went when not in the margin level with what it is about; a changed one's new ink. */
    readonly place: string | null;
  }[];
  /** The stamps a write printed or took out, one a stamp op. */
  readonly stamps: readonly StampFact[];
  /**
   * The answers a write wrote into, changed in or took out of the places its pages print for them, as part of the page:
   * the place by its anchor, the answer's text (before the write, for a removal), and how it is laid out there.
   */
  readonly answers: readonly {
    readonly op: OpId;
    readonly place: AnchorId;
    readonly page: number;
    readonly change: "added" | "changed" | "removed";
    readonly text: string;
    readonly laid: string | null;
  }[];
  /** What a page list carried with its pages and what it could not; null for any other write. */
  readonly pages: PagesFacts | null;
  readonly marks: readonly { readonly anchor: AnchorId; readonly target: string }[];
  readonly marksElsewhere: readonly string[];
  /** Any miss refuses the call as core_fault. */
  readonly readBack: { readonly pdfium: number; readonly pdfjs: number; readonly of: number };
  /** The kept prefix and the objects the update wrote; null for review_only. */
  readonly written: { readonly prefixBytes: number; readonly objects: number } | null;
  readonly signatures: readonly {
    readonly sig: SigKey;
    readonly kind: SignatureKind;
    readonly signer: string | null;
    readonly state: "bytes_unchanged" | "not_in_copy";
    readonly family: OpFamily;
    /** It has a FieldMDP lock, after which pyHanko 0.38 rates any added revision OTHER. */
    readonly locks: boolean;
    /** The revision adds, changes or removes a note, which pyHanko 0.38 rates OTHER under any signature. */
    readonly annotated: boolean;
  }[];
  /** The fonts each drawn value was drawn in, "Helv 10". */
  readonly drawnIn: readonly string[];
  /**
   * Each field whose value its box does not show whole: as this write drew it ("2 lines written; the box shows 1 at
   * 12 pt"), or, for a several-line field an earlier save of ours wrote, as Preview lays it out at its /DA size.
   */
  readonly cut: readonly { readonly anchor: AnchorId; readonly what: string }[];
  /**
   * Each field whose /DA size the fill set, `from` the size it held `to` the size viewers lay the value out at: the size
   * drawn under the form's, or the form's own; or whose /DA already held the size drawn under the form's. `form`: the
   * size the form itself sets, where an earlier save stored another. 0 is automatic.
   */
  readonly resized: readonly {
    readonly anchor: AnchorId;
    readonly from: number;
    readonly to: number;
    readonly form?: number | undefined;
  }[];
  /**
   * What the saved file keeps of the values and notes this turn replaced or removed: "dropped", written whole;
   * "kept_signed", a signed file keeps every revision; "kept", the file did not read back the same written whole, so it
   * keeps every revision; null when the turn replaced none.
   */
  readonly withdrawn: "dropped" | "kept_signed" | "kept" | null;
  /** The fields this write gives a new value where they held one other than their default (/DV). */
  readonly replaced: readonly AnchorId[];
  /** The saved file is what came in plus one revision of ours: the earlier ones are folded into it. */
  readonly folded: boolean;
  /** Each one-line box set to wrap, since no readable size showed its value on one line. */
  readonly wrapped: readonly {
    readonly anchor: AnchorId;
    readonly lines: number;
    readonly size: number;
  }[];
  /** Each box grown within the printed cell it sits in, its width and height before and after. */
  readonly widened: readonly {
    readonly anchor: AnchorId;
    readonly from: number;
    readonly to: number;
    readonly fromHeight: number;
    readonly toHeight: number;
  }[];
  /**
   * Each box this write gave back what the form itself sets, which an earlier save of ours had changed to fit another
   * value: `line`, it is one line again; `box`, it has its own size again.
   */
  readonly restored: readonly {
    readonly anchor: AnchorId;
    readonly line: boolean;
    readonly box: boolean;
  }[];
  /**
   * Each value drawn a point or more under the text printed level with its box: the size drawn, the printed size, and
   * the box it was drawn in. `automatic`: the form sets no size, so the size drawn is the one ao gave it.
   */
  readonly belowPrinted: readonly {
    readonly anchor: AnchorId;
    readonly size: number;
    readonly automatic: boolean;
    readonly printed: number;
    readonly width: number;
    readonly height: number;
  }[];
  /**
   * Each several-line field drawn below the words printed in its box, by this write or an earlier save of ours, whose
   * value does not start with a line break: a viewer that lays the value out itself starts at the box's top, over
   * them.
   */
  readonly underPrint: readonly AnchorId[];
  /**
   * Each several-line field drawn between the rules printed across its box, by this write or an earlier save of ours,
   * whose value PDFKit, laying it out itself from the box's top, runs over one of them.
   */
  readonly overRules: readonly AnchorId[];
  readonly surfaces: readonly PdfSurfaceFact[];
}
/** What a PDF write returns: exactly one of applied, refused or unknown. */
export type PdfWriteResult = PdfApplied | Refused | Unknown;

const PDF_ASKED_KINDS = [
  "fill",
  "markup",
  "reply",
  "remove_note",
  "note",
  "edit_note",
  "stamp",
  "unstamp",
  "answer",
  "pages",
  "bookmark",
  "mark",
  "withdraw_mark",
  "fix_text",
  "revert_ops",
] as const satisfies readonly PdfAskedKind[];
const n = z.number().int().min(0);
const page = z.number().int().min(1);
const anchors = z.array(AnchorIdSchema);
const PdfReceiptSurfaceSchema: Schema<PdfReceiptSurface> = z.union([
  z.strictObject({ page }),
  z.strictObject({
    named: z.enum(["fields", "notes", "bookmarks", "metadata", "second_layer"]),
    count: z.nullable(n),
  }),
]);
export const PdfSurfaceFactSchema: Schema<PdfSurfaceFact> = z.union([
  z.strictObject({
    surface: PdfReceiptSurfaceSchema,
    state: z.literal("proven_changed"),
    proof: z.literal("object_diff"),
  }),
  z.strictObject({
    surface: PdfReceiptSurfaceSchema,
    state: z.literal("proven_unchanged"),
    proof: z.enum(["bytes_equal", "values_equal"]),
  }),
  z.strictObject({ surface: PdfReceiptSurfaceSchema, state: z.literal("not_proven") }),
]);
export const PdfAppliedSchema: Schema<PdfApplied> = z.strictObject({
  format: z.literal("pdf"),
  outcome: z.literal("applied"),
  call: CallIdSchema,
  key: IdempotencyKeySchema,
  replayed: z.boolean(),
  actor: ToolActorSchema,
  mode: z.literal("direct"),
  via: z.literal("core"),
  write: z.enum(["appended", "compacted", "review_only"]),
  asked: z.array(
    z.strictObject({ op: OpIdSchema, kind: z.enum(PDF_ASKED_KINDS), target: z.string() }),
  ),
  draft: z.strictObject({ before: DraftRevSchema, after: DraftRevSchema }),
  fields: z.array(
    z.strictObject({
      op: OpIdSchema,
      anchor: AnchorIdSchema,
      label: z.nullable(z.string()),
      fullName: z.string(),
      page,
      before: z.string(),
      after: z.string(),
      stored: z.string(),
      repaired: z.nullable(z.string()),
      skipped: z.boolean(),
      guard: z.enum(["expect", "label", "empty"]),
      xfaShared: anchors,
    }),
  ),
  shared: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      label: z.nullable(z.string()),
      fullName: z.string(),
      page,
      after: z.string(),
      readOnly: z.boolean(),
      of: AnchorIdSchema,
    }),
  ),
  computed: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      label: z.nullable(z.string()),
      fullName: z.string(),
      before: z.string(),
      after: z.string(),
      stored: z.string(),
      of: anchors,
    }),
  ),
  notComputed: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      label: z.nullable(z.string()),
      fullName: z.string(),
      shown: z.string(),
      reads: anchors,
    }),
  ),
  secondLayer: z.strictObject({ state: z.enum(["in_step", "none", "taken_out"]), fields: n }),
  annotations: z.array(
    z.strictObject({
      op: OpIdSchema,
      anchor: AnchorIdSchema,
      page,
      kind: z.string(),
      on: z.nullable(z.string()),
      change: z.enum(["added", "replied", "changed", "removed"]),
      text: z.nullable(z.string()),
      place: z.nullable(z.string()),
    }),
  ),
  stamps: z.array(StampFactSchema),
  answers: z.array(
    z.strictObject({
      op: OpIdSchema,
      place: AnchorIdSchema,
      page,
      change: z.enum(["added", "changed", "removed"]),
      text: z.string(),
      laid: z.nullable(z.string()),
    }),
  ),
  pages: z.nullable(PagesFactsSchema),
  marks: z.array(z.strictObject({ anchor: AnchorIdSchema, target: z.string() })),
  marksElsewhere: z.array(z.string()),
  readBack: z.strictObject({ pdfium: n, pdfjs: n, of: n }),
  written: z.nullable(z.strictObject({ prefixBytes: n, objects: n })),
  signatures: z.array(
    z.strictObject({
      sig: SigKeySchema,
      kind: SignatureKindSchema,
      signer: z.nullable(z.string()),
      state: z.enum(["bytes_unchanged", "not_in_copy"]),
      family: OpFamilySchema,
      locks: z.boolean(),
      annotated: z.boolean(),
    }),
  ),
  drawnIn: z.array(z.string()),
  cut: z.array(z.strictObject({ anchor: AnchorIdSchema, what: z.string() })),
  resized: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      from: z.number().nonnegative(),
      to: z.number().nonnegative(),
      form: z.optional(z.number().nonnegative()),
    }),
  ),
  withdrawn: z.nullable(z.enum(["dropped", "kept_signed", "kept"])),
  replaced: anchors,
  folded: z.boolean(),
  wrapped: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      lines: z.number().int().positive(),
      size: z.number().positive(),
    }),
  ),
  widened: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      from: z.number().positive(),
      to: z.number().positive(),
      fromHeight: z.number().positive(),
      toHeight: z.number().positive(),
    }),
  ),
  restored: z.array(
    z.strictObject({ anchor: AnchorIdSchema, line: z.boolean(), box: z.boolean() }),
  ),
  belowPrinted: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      size: z.number().positive(),
      automatic: z.boolean(),
      printed: z.number().positive(),
      width: z.number().positive(),
      height: z.number().positive(),
    }),
  ),
  underPrint: anchors,
  overRules: anchors,
  surfaces: z.array(PdfSurfaceFactSchema),
  notes: z.array(PdfNoteSchema),
  changedSinceBase: z.array(PersonChangeNoteSchema),
  turn: TurnLedgerSchema,
});
export const PdfWriteResultSchema: Schema<PdfWriteResult> = z.union([
  PdfAppliedSchema,
  RefusedSchema,
  UnknownSchema,
]);
