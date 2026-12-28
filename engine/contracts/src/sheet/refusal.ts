// The workbook refusal reasons. They join RefusalReason in ../refusal.ts, and their codes join REFUSAL_CODES
// in ../codes.ts. Each says what is there now and what to send instead.
import { z } from "zod";
import {
  CorrectedCallSchema,
  ToolActorSchema,
  type CorrectedCall,
  type Schema,
} from "@agentic-office/tools";
import type { DraftRev, Expect, OpId, PartName, ToolActor } from "@agentic-office/types";
import { DraftRevSchema, OpIdSchema, opt, PartNameSchema } from "../schemas.ts";
import { ExpectSchema } from "../tools/sheet-inputs.ts";
import { KeptKindSchema, type KeptKind } from "./model-values.ts";
import { ShownCellSchema, type ShownCell } from "./projection.ts";

export type SheetRefusal =
  | {
      readonly code: "sheet_not_found";
      readonly sheet: string;
      readonly candidates: readonly string[];
    }
  | {
      readonly code: "address_malformed";
      readonly given: string;
      readonly why: "syntax" | "beyond_sheet";
      readonly didYouMean: string | null;
    }
  | {
      readonly code: "expected_value_mismatch";
      readonly at: string;
      readonly expect: Expect;
      readonly now: ShownCell;
      readonly label: string | null;
      readonly header: string | null;
      readonly holders: readonly { readonly at: string; readonly label: string | null }[];
    }
  | {
      readonly code: "address_shifted";
      readonly at: string;
      readonly base: DraftRev;
      readonly current: DraftRev;
      readonly readings: readonly {
        readonly at: string;
        readonly holds: ShownCell;
        readonly call: CorrectedCall;
      }[];
    }
  | {
      readonly code: "stale_cell";
      readonly at: string;
      readonly base: DraftRev;
      readonly current: DraftRev;
      readonly now: ShownCell;
      readonly by:
        | { readonly kind: "your_op"; readonly op: OpId }
        | { readonly kind: "person"; readonly actor: ToolActor };
    }
  | {
      readonly code: "target_deleted";
      readonly at: string;
      readonly byOp: OpId;
      readonly inDraft: DraftRev;
    }
  | {
      readonly code: "formula_column";
      readonly at: string;
      readonly column: string;
      readonly formula: string;
      readonly options: readonly [CorrectedCall, CorrectedCall];
    }
  | {
      readonly code: "type_mismatch";
      readonly at: string;
      readonly column: string;
      readonly columnType: "number" | "codes";
      readonly sent: string;
      readonly options: readonly CorrectedCall[];
    }
  /** problem "implicit_intersection" among the others. */
  | {
      readonly code: "formula_invalid";
      readonly at: string;
      readonly formula: string;
      readonly position: number;
      readonly problem: string;
      /** The argument the problem is with: its function, its number from 1 and its text, empty where nothing stands. */
      readonly argument?: { readonly of: string; readonly number: number; readonly given: string };
      /**
       * A function given more or fewer arguments than it takes: how many, and how many it takes, `most` null for any
       * number; `together`: how many of the last belong together, a range and its test, where one of them is left out.
       */
      readonly count?: {
        readonly of: string;
        readonly sent: number;
        readonly least: number;
        readonly most: number | null;
        readonly together: number | null;
      };
    }
  | {
      readonly code: "function_unknown";
      readonly at: string;
      readonly name: string;
      readonly nearest: readonly string[];
    }
  /** A formula into another workbook: one the file has no link to, `links` being those it has, or a cell it has no value for. */
  | {
      readonly code: "link_unknown";
      readonly at: string;
      readonly reads: string;
      readonly why: "no_link" | "no_value";
      readonly links: readonly string[];
    }
  | {
      readonly code: "name_unknown";
      readonly at: string;
      readonly name: string;
      readonly nearest: readonly string[];
      /** The formula reads a column of it, so it can only be a table. */
      readonly table?: true | undefined;
    }
  | { readonly code: "formula_unparsed"; readonly op: number; readonly cells: readonly string[] }
  | {
      readonly code: "read_only_cell";
      readonly at: string;
      readonly why:
        | "spill"
        | "array"
        | "data_table"
        | "pivot"
        | "table_header"
        | "table_totals"
        | "rich_value";
      readonly owner: string;
    }
  | { readonly code: "rich_text_cell"; readonly at: string; readonly runs: number }
  | {
      readonly code: "in_merged_cell";
      readonly range: string;
      readonly merge: string;
      readonly topLeft: string;
    }
  | { readonly code: "circular_reference"; readonly at: string; readonly cycle: readonly string[] }
  /** `free`: the first cells its owner left open, which alone are written, and how many more areas of them there are. */
  | { readonly code: "protected_sheet"; readonly sheet: string; readonly free?: readonly string[] | undefined; readonly more?: number | undefined }
  | {
      readonly code: "read_only_sheet";
      readonly sheet: string;
      readonly kind: "chartsheet" | "dialogsheet" | "macrosheet";
    }
  | {
      /** free: the first line where the op moves none of the part's cells, or null. */
      readonly code: "kept_part_refers";
      readonly op: number;
      readonly part: PartName;
      readonly kind: KeptKind;
      readonly description: string;
      readonly reads: readonly string[];
      readonly occupies: readonly string[];
      readonly free: string | null;
    }
  | {
      readonly code: "would_break_references";
      readonly op: number;
      readonly readers: readonly {
        readonly at: string;
        readonly formula: string;
        readonly reads: string;
        readonly label: string | null;
      }[];
      readonly more: number;
    }
  | { readonly code: "would_split_array"; readonly op: number; readonly array: string }
  | {
      readonly code: "three_d_reference";
      readonly op: number;
      readonly formulas: readonly string[];
    }
  | {
      readonly code: "column_not_found";
      readonly key: string;
      readonly headers: readonly string[];
      /** The cell whose formula names the column. */
      readonly at?: string;
    }
  | {
      readonly code: "sheet_name_invalid";
      readonly name: string;
      readonly why: "too_long" | "bad_character" | "apostrophe" | "reserved" | "taken" | "empty";
      readonly free: string;
    }
  | {
      readonly code: "duplicate_header";
      readonly table: string;
      readonly header: string;
      readonly names: readonly string[];
    }
  | { readonly code: "last_visible_sheet"; readonly sheet: string }
  | { readonly code: "fill_would_overwrite"; readonly cells: readonly ShownCell[] }
  | {
      readonly code: "ambiguous_label";
      readonly axis: "row" | "column";
      readonly label: string;
      readonly matches: readonly { readonly at: string; readonly row: string }[];
    }
  | {
      readonly code: "label_not_found";
      readonly axis: "row" | "column";
      readonly label: string;
      readonly closest: readonly { readonly at: string; readonly text: string }[];
    };

const at = z.string();
const op = z.number().int().min(0);
const names = z.array(z.string());
const axis = z.enum(["row", "column"]);

const OPTIONS = [
  z.strictObject({ code: z.literal("sheet_not_found"), sheet: z.string(), candidates: names }),
  z.strictObject({
    code: z.literal("address_malformed"),
    given: z.string(),
    why: z.enum(["syntax", "beyond_sheet"]),
    didYouMean: z.nullable(z.string()),
  }),
  z.strictObject({
    code: z.literal("expected_value_mismatch"),
    at,
    expect: ExpectSchema,
    now: ShownCellSchema,
    label: z.nullable(z.string()),
    header: z.nullable(z.string()),
    holders: z.array(z.strictObject({ at, label: z.nullable(z.string()) })),
  }),
  z.strictObject({
    code: z.literal("address_shifted"),
    at,
    base: DraftRevSchema,
    current: DraftRevSchema,
    readings: z.array(z.strictObject({ at, holds: ShownCellSchema, call: CorrectedCallSchema })),
  }),
  z.strictObject({
    code: z.literal("stale_cell"),
    at,
    base: DraftRevSchema,
    current: DraftRevSchema,
    now: ShownCellSchema,
    by: z.union([
      z.strictObject({ kind: z.literal("your_op"), op: OpIdSchema }),
      z.strictObject({ kind: z.literal("person"), actor: ToolActorSchema }),
    ]),
  }),
  z.strictObject({
    code: z.literal("target_deleted"),
    at,
    byOp: OpIdSchema,
    inDraft: DraftRevSchema,
  }),
  z.strictObject({
    code: z.literal("formula_column"),
    at,
    column: z.string(),
    formula: z.string(),
    options: z.tuple([CorrectedCallSchema, CorrectedCallSchema]),
  }),
  z.strictObject({
    code: z.literal("type_mismatch"),
    at,
    column: z.string(),
    columnType: z.enum(["number", "codes"]),
    sent: z.string(),
    options: z.array(CorrectedCallSchema),
  }),
  z.strictObject({
    code: z.literal("formula_invalid"),
    at,
    formula: z.string(),
    position: op,
    problem: z.string(),
    argument: opt(z.strictObject({ of: z.string(), number: op, given: z.string() })),
    count: opt(
      z.strictObject({ of: z.string(), sent: op, least: op, most: op.nullable(), together: op.nullable() }),
    ),
  }),
  z.strictObject({ code: z.literal("function_unknown"), at, name: z.string(), nearest: names }),
  z.strictObject({ code: z.literal("link_unknown"), at, reads: z.string(), why: z.enum(["no_link", "no_value"]), links: names }),
  z.strictObject({
    code: z.literal("name_unknown"),
    at,
    name: z.string(),
    nearest: names,
    table: z.literal(true).optional(),
  }),
  z.strictObject({ code: z.literal("formula_unparsed"), op, cells: names }),
  z.strictObject({
    code: z.literal("read_only_cell"),
    at,
    why: z.enum([
      "spill",
      "array",
      "data_table",
      "pivot",
      "table_header",
      "table_totals",
      "rich_value",
    ]),
    owner: z.string(),
  }),
  z.strictObject({ code: z.literal("rich_text_cell"), at, runs: op }),
  z.strictObject({
    code: z.literal("in_merged_cell"),
    range: z.string(),
    merge: z.string(),
    topLeft: z.string(),
  }),
  z.strictObject({ code: z.literal("circular_reference"), at, cycle: names }),
  z.strictObject({ code: z.literal("protected_sheet"), sheet: z.string(), free: z.array(z.string()).optional(), more: z.number().int().optional() }),
  z.strictObject({
    code: z.literal("read_only_sheet"),
    sheet: z.string(),
    kind: z.enum(["chartsheet", "dialogsheet", "macrosheet"]),
  }),
  z.strictObject({
    code: z.literal("kept_part_refers"),
    op,
    part: PartNameSchema,
    kind: KeptKindSchema,
    description: z.string(),
    reads: names,
    occupies: names,
    free: z.nullable(z.string()),
  }),
  z.strictObject({
    code: z.literal("would_break_references"),
    op,
    readers: z.array(
      z.strictObject({ at, formula: z.string(), reads: z.string(), label: z.nullable(z.string()) }),
    ),
    more: op,
  }),
  z.strictObject({ code: z.literal("would_split_array"), op, array: z.string() }),
  z.strictObject({ code: z.literal("three_d_reference"), op, formulas: names }),
  z.strictObject({
    code: z.literal("column_not_found"),
    key: z.string(),
    headers: names,
    at: opt(z.string()),
  }),
  z.strictObject({
    code: z.literal("sheet_name_invalid"),
    name: z.string(),
    why: z.enum(["too_long", "bad_character", "apostrophe", "reserved", "taken", "empty"]),
    free: z.string(),
  }),
  z.strictObject({
    code: z.literal("duplicate_header"),
    table: z.string(),
    header: z.string(),
    names,
  }),
  z.strictObject({ code: z.literal("last_visible_sheet"), sheet: z.string() }),
  z.strictObject({ code: z.literal("fill_would_overwrite"), cells: z.array(ShownCellSchema) }),
  z.strictObject({
    code: z.literal("ambiguous_label"),
    axis,
    label: z.string(),
    matches: z.array(z.strictObject({ at, row: z.string() })),
  }),
  z.strictObject({
    code: z.literal("label_not_found"),
    axis,
    label: z.string(),
    closest: z.array(z.strictObject({ at, text: z.string() })),
  }),
] as const;
export const SheetRefusalSchema: Schema<SheetRefusal> = z.discriminatedUnion("code", OPTIONS);
