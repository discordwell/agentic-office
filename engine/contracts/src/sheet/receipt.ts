// A workbook's receipt and the effect the guard verifies. SheetApplied extends the shared AppliedEnvelope, so the
// outcome, the key, the actor, the draft and the ledger are one shape in every format.
import { z } from "zod";
import { CallIdSchema, ToolActorSchema, type Schema } from "@agentic-office/tools";
import type {
  CellAt,
  ChartKind,
  OpId,
  PartName,
  RangeAt,
  SheetKey,
  SheetOp,
  StyleClassId,
  XfIndex,
} from "@agentic-office/types";
import { TurnLedgerSchema } from "../ledger.ts";
import { PersonChangeNoteSchema } from "../projection.ts";
import type { AppliedEnvelope } from "../receipt.ts";
import {
  DraftRevSchema,
  IdempotencyKeySchema,
  OpIdSchema,
  opt,
  PartNameSchema,
} from "../schemas.ts";
import { DraftCoordinatesSchema, type DraftCoordinates } from "./coordinates.ts";
import {
  CellAtSchema,
  CellInputSchema,
  ErrorValueSchema,
  RangeAtSchema,
  SheetKeySchema,
  StyleClassIdSchema,
  XfIndexSchema,
  type CellInput,
  type ErrorValue,
} from "./model-values.ts";
import { ShownCellSchema, type ShownCell } from "./projection.ts";
import {
  ChartKindSchema,
  ChartSeriesLineSchema,
  LayoutEffectSchema,
  NoteEffectSchema,
  SheetChartFactSchema,
  SheetLayoutFactSchema,
  SheetNoteFactSchema,
  type LayoutEffect,
  type NoteEffect,
  type ChartSeriesLine,
  type SheetChartFact,
  type SheetLayoutFact,
  type SheetNoteFact,
} from "./receipt-layout.ts";
import { SheetReceiptNoteSchema, type SheetReceiptNote } from "./receipt-notes.ts";

export type NotComputedWhy =
  | "engine_lacks"
  | "disagreed_at_open"
  | "risky_feature"
  | "external_link"
  | "deadline"
  | "load_failed"
  | "depends_on_not_computed"
  | "spill_resized"
  | "not_checked_at_open";
/**
 * Why a region's Excel reads a text otherwise than a US English one: a date in numbers whose day and month a
 * day-first region swaps (3/4/2026, 14/12/2026), a currency sign other than $ and € (£5), a decimal comma (1,5).
 */
export type TextRegion = "day_first" | "currency" | "decimal_comma";
export type RecalcFacts =
  | {
      readonly ran: true;
      readonly engine: string;
      readonly ms: number;
      /** Formula cells whose value differs from the draft before, the batch's own cells excluded. */
      readonly changed: number;
      readonly bySheet: readonly { readonly sheet: string; readonly cells: number }[];
      /** At most 12: other sheets first, then the largest relative change. */
      readonly top: readonly {
        readonly at: string;
        readonly label: string | null;
        readonly header: string | null;
        readonly before: string;
        readonly after: string;
      }[];
      /** All, up to 20, then a count. cause: the #REF! reference, the #DIV/0! divisor cell. */
      readonly newErrors: readonly {
        readonly at: string;
        readonly error: ErrorValue | "circular";
        readonly formula: string;
        readonly cause: string | null;
      }[];
      readonly fixedErrors: number;
      readonly notComputed: readonly {
        readonly at: string;
        readonly why: NotComputedWhy;
        readonly detail: string;
      }[];
      /**
       * The formula cells that keep the value the file has though they may read what the batch changed: ao cannot tell
       * what they read, nor work them out. Absent when there is none.
       */
      readonly stood?: readonly string[];
      /**
       * Each formula cell worked out whose value the reader's region decides, by a text it reads as a number: a
       * date in numbers, a currency other than $ and €, or a decimal comma. Absent when there is none.
       */
      readonly regional?: readonly {
        readonly at: string;
        readonly text: string;
        readonly region: TextRegion;
      }[];
    }
  | {
      readonly ran: false;
      readonly why: "deadline" | "load_failed" | "engine_fault";
      readonly detail: string;
      readonly blanked: number;
      /** As where it ran. */
      readonly stood?: readonly string[];
    };
/** The surfaces a receipt names, as for Word, with a sheet and the workbook-wide parts a person names. */
export type SheetReceiptSurface =
  | { readonly sheet: string }
  | { readonly part: PartName }
  | { readonly named: "styles" | "names" | "charts" | "notes" };
export type SheetSurfaceFact =
  | {
      readonly surface: SheetReceiptSurface;
      readonly state: "proven_changed";
      readonly proof: "cell_diff";
    }
  | {
      readonly surface: SheetReceiptSurface;
      readonly state: "proven_unchanged";
      readonly proof: "bytes_equal";
    }
  | { readonly surface: SheetReceiptSurface; readonly state: "not_proven" };
/** Where a sort left a block's rows. */
export interface SortedRows {
  readonly sheet: SheetKey;
  readonly first: number;
  readonly cols: readonly [number, number];
  /** The row each of the rows from `first` on was before. */
  readonly from: readonly number[];
  /** The columns whose formulas read the rows above them, as a running total does: they stay, and work out again. */
  readonly running: readonly number[];
}
/** A structural op's facts: what moved, every reference it rewrote, and every range an insert widened. */
export interface StructureFact {
  readonly op: OpId;
  /** "Lines row 187 inserted after row 186 ("Bioswale upkeep"), in region A4:F213". */
  readonly what: string;
  /** "rows 187 to 212 are now 188 to 213". */
  readonly moved: string;
  /** A sheet made as a copy of another: `facts` say what the copy holds. */
  readonly copied?: true;
  readonly sorted?: SortedRows;
  readonly rewritten: {
    readonly formulas: number;
    readonly names: number;
    readonly ranges: number;
    readonly tables: number;
    readonly keptParts: number;
  };
  /** Each rewritten reference, its holder and where it sits: { at "C213", holder "cells", where "the total row" }. */
  readonly rewrites: readonly {
    readonly at: string;
    readonly holder: string;
    readonly now: string;
    readonly where: string | null;
  }[];
  readonly widened: readonly { readonly at: string; readonly from: string; readonly to: string }[];
  /** What went with the deleted lines: "conditional format F5:F211". */
  readonly removed: readonly string[];
  /** "classes from row 186", "the total row is 213". */
  readonly facts: readonly string[];
  /** Cells of a running total under new rows, whose formula reads past these: the one each keeps, and the one that goes on from them. */
  readonly past?: readonly { readonly at: string; readonly keeps: string; readonly on: string }[];
}
export interface SheetApplied extends AppliedEnvelope<SheetReceiptNote> {
  readonly format: "xlsx";
  readonly mode: "direct";
  /** sent "D150 in draft 1", landed "D151". */
  readonly asked: readonly {
    readonly op: OpId;
    readonly kind: SheetOp["op"];
    readonly sent: string;
    readonly landed: string;
    readonly label: string | null;
    readonly header: string | null;
    readonly guard: "expect" | "labels" | "base_only";
  }[];
  /** Addresses after the batch. how filled: a formula column filled itself. */
  readonly cells: readonly {
    readonly op: OpId;
    readonly at: string;
    readonly before: ShownCell;
    readonly after: ShownCell;
    readonly style: StyleClassId;
    /** What the cell's class looks like, when it is not its column's own: a class no read may have printed. */
    readonly looks?: string;
    readonly how: "written" | "filled";
  }[];
  readonly structure: readonly StructureFact[];
  readonly recalc: RecalcFacts;
  readonly departures: { readonly added: readonly string[]; readonly fixed: readonly string[] };
  readonly layout: readonly SheetLayoutFact[];
  readonly charts: readonly SheetChartFact[];
  /** The notes the batch wrote; absent when it wrote none. */
  readonly cellNotes?: readonly SheetNoteFact[];
  readonly surfaces: readonly SheetSurfaceFact[];
}
/**
 * What a workbook batch did, for the effect guard: every cell it declared, at its address after the batch, with its
 * input and xf; the batch's shifts and renames; every formula cell recalculation changed or blanked; every part whose
 * bytes changed. Anything else that differs refuses the batch with core_fault.
 */
export interface SheetEffect {
  readonly format: "xlsx";
  readonly cells: readonly {
    readonly op: OpId;
    readonly at: CellAt;
    readonly input: CellInput;
    readonly xf: XfIndex;
  }[];
  readonly coordinates: DraftCoordinates;
  readonly recalculated: readonly CellAt[];
  readonly parts: readonly PartName[];
  readonly layout?: readonly LayoutEffect[];
  /** Each table the batch made: its part, name and range. */
  readonly tables?: readonly {
    readonly sheet: SheetKey;
    readonly part: PartName;
    readonly name: string;
    readonly range: RangeAt;
  }[];
  readonly notes?: readonly NoteEffect[];
  /** Each chart the batch added, changed or deleted, by its part, as its sheet must hold it after the batch. */
  readonly charts?: readonly {
    readonly sheet: SheetKey;
    readonly part: PartName;
    readonly deleted: boolean;
    readonly kind: ChartKind | null;
    readonly title: string | null;
    readonly series: readonly ChartSeriesLine[];
  }[];
}

const count = z.number().int().min(0);
const text = z.string();
export const RecalcFactsSchema: Schema<RecalcFacts> = z.union([
  z.strictObject({
    ran: z.literal(true),
    engine: text,
    ms: z.number().min(0),
    changed: count,
    bySheet: z.array(z.strictObject({ sheet: text, cells: count })),
    top: z.array(
      z.strictObject({
        at: text,
        label: z.nullable(text),
        header: z.nullable(text),
        before: text,
        after: text,
      }),
    ),
    newErrors: z.array(
      z.strictObject({
        at: text,
        error: z.union([ErrorValueSchema, z.literal("circular")]),
        formula: text,
        cause: z.nullable(text),
      }),
    ),
    fixedErrors: count,
    notComputed: z.array(
      z.strictObject({
        at: text,
        why: z.enum([
          "engine_lacks",
          "disagreed_at_open",
          "risky_feature",
          "external_link",
          "deadline",
          "load_failed",
          "depends_on_not_computed",
          "spill_resized",
          "not_checked_at_open",
        ]),
        detail: text,
      }),
    ),
    regional: opt(
      z.array(
        z.strictObject({
          at: text,
          text,
          region: z.enum(["day_first", "currency", "decimal_comma"]),
        }),
      ),
    ),
  }),
  z.strictObject({
    ran: z.literal(false),
    why: z.enum(["deadline", "load_failed", "engine_fault"]),
    detail: text,
    blanked: count,
  }),
]);
const SheetReceiptSurfaceSchema: Schema<SheetReceiptSurface> = z.union([
  z.strictObject({ sheet: text }),
  z.strictObject({ part: PartNameSchema }),
  z.strictObject({ named: z.enum(["styles", "names", "charts", "notes"]) }),
]);
export const SheetSurfaceFactSchema: Schema<SheetSurfaceFact> = z.union([
  z.strictObject({
    surface: SheetReceiptSurfaceSchema,
    state: z.literal("proven_changed"),
    proof: z.literal("cell_diff"),
  }),
  z.strictObject({
    surface: SheetReceiptSurfaceSchema,
    state: z.literal("proven_unchanged"),
    proof: z.literal("bytes_equal"),
  }),
  z.strictObject({ surface: SheetReceiptSurfaceSchema, state: z.literal("not_proven") }),
]);
export const StructureFactSchema: Schema<StructureFact> = z.strictObject({
  op: OpIdSchema,
  what: text,
  moved: text,
  copied: opt(z.literal(true)),
  sorted: opt(
    z.strictObject({
      sheet: SheetKeySchema,
      first: count,
      cols: z.tuple([count, count]),
      from: z.array(count),
      running: z.array(count),
    }),
  ),
  rewritten: z.strictObject({
    formulas: count,
    names: count,
    ranges: count,
    tables: count,
    keptParts: count,
  }),
  rewrites: z.array(z.strictObject({ at: text, holder: text, now: text, where: z.nullable(text) })),
  widened: z.array(z.strictObject({ at: text, from: text, to: text })),
  removed: z.array(text),
  facts: z.array(text),
  past: opt(z.array(z.strictObject({ at: text, keeps: text, on: text }))),
});
const OP_KINDS = [
  "set_cells",
  "fill",
  "insert",
  "delete",
  "join_rows",
  "format",
  "add_sheet",
  "rename_sheet",
  "move_sheet",
  "delete_sheet",
  "hide_sheet",
  "unhide_sheet",
  "open_sheet",
  "add_chart",
  "edit_chart",
  "delete_chart",
  "set_notes",
  "sort_rows",
] as const;
export const SheetAppliedSchema: Schema<SheetApplied> = z.strictObject({
  outcome: z.literal("applied"),
  call: CallIdSchema,
  key: IdempotencyKeySchema,
  replayed: z.boolean(),
  actor: ToolActorSchema,
  via: z.literal("core"),
  draft: z.strictObject({ before: DraftRevSchema, after: DraftRevSchema }),
  notes: z.array(SheetReceiptNoteSchema),
  changedSinceBase: z.array(PersonChangeNoteSchema),
  turn: TurnLedgerSchema,
  format: z.literal("xlsx"),
  mode: z.literal("direct"),
  asked: z.array(
    z.strictObject({
      op: OpIdSchema,
      kind: z.enum(OP_KINDS),
      sent: text,
      landed: text,
      label: z.nullable(text),
      header: z.nullable(text),
      guard: z.enum(["expect", "labels", "base_only"]),
    }),
  ),
  cells: z.array(
    z.strictObject({
      op: OpIdSchema,
      at: text,
      before: ShownCellSchema,
      after: ShownCellSchema,
      style: StyleClassIdSchema,
      looks: opt(text),
      how: z.enum(["written", "filled"]),
    }),
  ),
  structure: z.array(StructureFactSchema),
  recalc: RecalcFactsSchema,
  departures: z.strictObject({ added: z.array(text), fixed: z.array(text) }),
  layout: z.array(SheetLayoutFactSchema),
  charts: z.array(SheetChartFactSchema),
  cellNotes: opt(z.array(SheetNoteFactSchema)),
  surfaces: z.array(SheetSurfaceFactSchema),
});
export const SheetEffectSchema: Schema<SheetEffect> = z.strictObject({
  format: z.literal("xlsx"),
  cells: z.array(
    z.strictObject({ op: OpIdSchema, at: CellAtSchema, input: CellInputSchema, xf: XfIndexSchema }),
  ),
  coordinates: DraftCoordinatesSchema,
  recalculated: z.array(CellAtSchema),
  parts: z.array(PartNameSchema),
  layout: opt(z.array(LayoutEffectSchema)),
  tables: opt(
    z.array(
      z.strictObject({
        sheet: SheetKeySchema,
        part: PartNameSchema,
        name: text,
        range: RangeAtSchema,
      }),
    ),
  ),
  charts: opt(
    z.array(
      z.strictObject({
        sheet: SheetKeySchema,
        part: PartNameSchema,
        deleted: z.boolean(),
        kind: z.nullable(ChartKindSchema),
        title: z.nullable(text),
        series: z.array(ChartSeriesLineSchema),
      }),
    ),
  ),
  notes: opt(z.array(NoteEffectSchema)),
});
