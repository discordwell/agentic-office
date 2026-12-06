// The workbook model's value types that contracts also name. The model itself is the service's
// (core/sml/model.ts), which imports these. CellInput is here too, because a SheetEffect names it.
import { z } from "zod";
import { brandedInt, brandedString, type Schema } from "@agentic-office/tools";
import type {
  CellAt,
  PartName,
  RangeAt,
  SheetKey,
  StyleClassId,
  XfIndex,
} from "@agentic-office/types";
import { PartNameSchema } from "../schemas.ts";

export type { StyleClassId, XfIndex } from "@agentic-office/types";

export type ErrorValue = (typeof ERROR_VALUES)[number];
export type CellValue =
  | { readonly kind: "number"; readonly n: number }
  | { readonly kind: "text"; readonly s: string }
  | { readonly kind: "bool"; readonly b: boolean }
  | { readonly kind: "error"; readonly e: ErrorValue };
/** What a person typed. A formula as Excel shows it: "=D5-C5", with no _xlfn. prefix. */
export type CellInput =
  | { readonly kind: "empty" }
  | { readonly kind: "number"; readonly n: number }
  | { readonly kind: "text"; readonly s: string }
  | { readonly kind: "bool"; readonly b: boolean }
  | { readonly kind: "error"; readonly e: ErrorValue }
  | { readonly kind: "formula"; readonly text: string };
export type RegionSource = "excel_table" | "detected" | "form";
export type ColumnRole = "label" | "input" | "formula";
export type ColumnType = "number" | "text" | "date" | "bool" | "mixed" | "empty";
export type Departure =
  | { readonly kind: "typed_in_formula_column"; readonly at: CellAt; readonly value: CellValue }
  | { readonly kind: "formula_differs"; readonly at: CellAt; readonly formula: string }
  | { readonly kind: "empty_in_formula_column"; readonly at: CellAt }
  | { readonly kind: "style_differs"; readonly at: CellAt; readonly style: StyleClassId }
  | { readonly kind: "text_in_number_column"; readonly at: CellAt; readonly text: string }
  | { readonly kind: "error_value"; readonly at: CellAt; readonly error: ErrorValue }
  | {
      readonly kind: "total_partial";
      readonly at: CellAt;
      readonly covers: RangeAt;
      readonly dataRows: RangeAt;
    }
  | {
      readonly kind: "engine_disagrees";
      readonly at: CellAt;
      readonly excel: CellValue;
      readonly engine: CellValue;
    };
export type HiddenFact =
  | {
      readonly kind: "hidden_sheet";
      readonly sheet: string;
      readonly state: "hidden" | "veryHidden";
      readonly cells: number;
    }
  | {
      readonly kind: "hidden_lines";
      readonly sheet: string;
      readonly axis: "row" | "col";
      readonly lines: readonly number[];
    }
  /** Font colour equals the fill. */
  | { readonly kind: "white_text"; readonly sheet: string; readonly cells: readonly CellAt[] }
  | { readonly kind: "hidden_name"; readonly name: string }
  | { readonly kind: "external_link"; readonly target: string }
  | { readonly kind: "macros"; readonly part: PartName };
export type KeptKind = (typeof KEPT_KINDS)[number];

export const KEPT_KINDS = [
  "drawing",
  "chart",
  "image",
  "vml",
  "threaded_comments",
  "comments",
  "pivot_table",
  "pivot_cache",
  "slicer",
  "timeline",
  "query_table",
  "connections",
  "external_link",
  "vba",
  "control",
  "ole",
  "custom_xml",
  "rich_value",
  "printer_settings",
  "calc_chain",
  "cell_metadata",
  "theme",
  "doc_props",
  "other",
] as const;
export const ERROR_VALUES = [
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#SPILL!",
  "#CALC!",
  "#GETTING_DATA",
] as const;

const line = z.number().int().min(1);
export const SheetKeySchema: Schema<SheetKey> = brandedInt<SheetKey>(1);
export const XfIndexSchema: Schema<XfIndex> = brandedInt<XfIndex>(0);
export const StyleClassIdSchema: Schema<StyleClassId> = brandedString<StyleClassId>(/^S\d+$/);
export const CellAtSchema: Schema<CellAt> = z.strictObject({
  sheet: SheetKeySchema,
  row: line,
  col: line,
});
export const RangeAtSchema: Schema<RangeAt> = z.strictObject({
  sheet: SheetKeySchema,
  top: line,
  left: line,
  bottom: line,
  right: line,
});
export const ErrorValueSchema: Schema<ErrorValue> = z.enum(ERROR_VALUES);
export const CellValueSchema: Schema<CellValue> = z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("number"), n: z.number() }),
  z.strictObject({ kind: z.literal("text"), s: z.string() }),
  z.strictObject({ kind: z.literal("bool"), b: z.boolean() }),
  z.strictObject({ kind: z.literal("error"), e: ErrorValueSchema }),
]);
export const CellInputSchema: Schema<CellInput> = z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("empty") }),
  z.strictObject({ kind: z.literal("number"), n: z.number() }),
  z.strictObject({ kind: z.literal("text"), s: z.string() }),
  z.strictObject({ kind: z.literal("bool"), b: z.boolean() }),
  z.strictObject({ kind: z.literal("error"), e: ErrorValueSchema }),
  z.strictObject({ kind: z.literal("formula"), text: z.string().startsWith("=") }),
]);
export const RegionSourceSchema: Schema<RegionSource> = z.enum(["excel_table", "detected", "form"]);
export const ColumnRoleSchema: Schema<ColumnRole> = z.enum(["label", "input", "formula"]);
export const ColumnTypeSchema: Schema<ColumnType> = z.enum([
  "number",
  "text",
  "date",
  "bool",
  "mixed",
  "empty",
]);
export const DepartureKindSchema: Schema<Departure["kind"]> = z.enum([
  "typed_in_formula_column",
  "formula_differs",
  "empty_in_formula_column",
  "style_differs",
  "text_in_number_column",
  "error_value",
  "total_partial",
  "engine_disagrees",
]);
export const HiddenFactSchema: Schema<HiddenFact> = z.discriminatedUnion("kind", [
  z.strictObject({
    kind: z.literal("hidden_sheet"),
    sheet: z.string(),
    state: z.enum(["hidden", "veryHidden"]),
    cells: z.number().int().min(0),
  }),
  z.strictObject({
    kind: z.literal("hidden_lines"),
    sheet: z.string(),
    axis: z.enum(["row", "col"]),
    lines: z.array(line),
  }),
  z.strictObject({
    kind: z.literal("white_text"),
    sheet: z.string(),
    cells: z.array(CellAtSchema),
  }),
  z.strictObject({ kind: z.literal("hidden_name"), name: z.string() }),
  z.strictObject({ kind: z.literal("external_link"), target: z.string() }),
  z.strictObject({ kind: z.literal("macros"), part: PartNameSchema }),
]);
export const KeptKindSchema: Schema<KeptKind> = z.enum(KEPT_KINDS);
