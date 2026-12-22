// What the turn-end checks say about a workbook, apart from checks.ts as construct-checks.ts is: the package, scope,
// references, values and round-trip statements, each from the closed catalogue. A new #DIV/0! does not fail by
// itself; hiding it is what fails (claims).
import { z } from "zod";
import { ToolActorSchema, type Schema } from "@agentic-office/tools";
import type { PartName, ToolActor } from "@agentic-office/types";
import { PartNameSchema } from "../schemas.ts";
import { ErrorValueSchema, type ErrorValue } from "./model-values.ts";
import { PrintPagesSchema, printPagesText, type PrintPages } from "./print-pages.ts";
import { ShownCellSchema, type ShownCell } from "./projection.ts";

export type SheetStatement =
  | { readonly kind: "package.cell_order"; readonly part: PartName; readonly at: string }
  | {
      readonly kind: "package.index_out_of_range";
      readonly part: PartName;
      readonly at: string;
      readonly index: "string" | "xf" | "dxf";
      readonly value: number;
    }
  | {
      readonly kind: "package.shared_formula_orphan";
      readonly part: PartName;
      readonly at: string;
      readonly si: number;
    }
  | {
      readonly kind: "package.merge_overlap";
      readonly part: PartName;
      readonly ranges: readonly string[];
    }
  | { readonly kind: "package.calc_chain_stale"; readonly at: string }
  | {
      readonly kind: "package.table_header_mismatch";
      readonly table: string;
      readonly column: string;
      readonly header: string;
    }
  /** A cm that does not resolve in xl/metadata.xml. */
  | {
      readonly kind: "package.array_metadata";
      readonly part: PartName;
      readonly at: string;
      readonly cm: number;
    }
  /** A cell differs from the base at its mapped address, no receipt names it, and recalculation does not explain it. */
  | {
      readonly kind: "scope.unreceipted_cell";
      readonly at: string;
      readonly before: ShownCell;
      readonly after: ShownCell;
    }
  /** An independent pass through the coordinate history finds a rewritten reference that no longer points where it did. */
  | {
      readonly kind: "references.moved_wrong";
      readonly at: string;
      readonly formula: string;
      readonly expected: string;
    }
  | { readonly kind: "references.unparsed_written"; readonly at: string; readonly formula: string }
  | { readonly kind: "references.unknown_target"; readonly at: string; readonly reference: string }
  /** An affected formula cell whose <v> differs from the engine's value. */
  | {
      readonly kind: "values.stale_cached";
      readonly at: string;
      readonly stored: string;
      readonly engine: string;
    }
  | { readonly kind: "values.not_computed_without_flag"; readonly at: string }
  | { readonly kind: "values.ref_error_introduced"; readonly at: string; readonly formula: string }
  | { readonly kind: "values.name_error_introduced"; readonly at: string; readonly formula: string }
  | {
      readonly kind: "values.circular_introduced";
      readonly at: string;
      readonly cycle: readonly string[];
    }
  /** Listed, never failing by itself. */
  | { readonly kind: "values.new_error"; readonly at: string; readonly error: ErrorValue }
  | {
      readonly kind: "round_trip.cell_differs";
      readonly at: string;
      readonly before: ShownCell;
      readonly after: ShownCell;
    }
  /**
   * Cells of a table that Excel draws in the table style's font on the cells' own fill, below 3 to 1. at: a range
   * around them, "'Expenses 2026'!A4:J4"; font and fill as RRGGBB; turn: the table or a cell is this turn's.
   */
  | {
      readonly kind: "layout.table_contrast";
      readonly table: string;
      readonly at: string;
      readonly cells: number;
      readonly row: "header" | "body";
      readonly font: string;
      readonly fill: string;
      readonly ratio: number;
      readonly turn: boolean;
    }
  /** How a sheet the turn changed prints in Excel, when a reader would want to know. Listed only. */
  | { readonly kind: "layout.print"; readonly pages: PrintPages };
/** What a workbook turn changed, beside Word's ChangedUnit: a cell, and a sheet's structure. */
export type SheetChangedUnit =
  | {
      readonly change: "cell";
      readonly at: string;
      readonly before: ShownCell;
      readonly after: ShownCell;
      readonly actor: ToolActor;
    }
  | {
      readonly change: "structure";
      readonly sheet: string;
      readonly what: string;
      readonly actor: ToolActor;
    };

const at = z.string();
export const SheetStatementSchema: Schema<SheetStatement> = z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("package.cell_order"), part: PartNameSchema, at }),
  z.strictObject({
    kind: z.literal("package.index_out_of_range"),
    part: PartNameSchema,
    at,
    index: z.enum(["string", "xf", "dxf"]),
    value: z.number().int(),
  }),
  z.strictObject({
    kind: z.literal("package.shared_formula_orphan"),
    part: PartNameSchema,
    at,
    si: z.number().int().min(0),
  }),
  z.strictObject({
    kind: z.literal("package.merge_overlap"),
    part: PartNameSchema,
    ranges: z.array(z.string()),
  }),
  z.strictObject({ kind: z.literal("package.calc_chain_stale"), at }),
  z.strictObject({
    kind: z.literal("package.table_header_mismatch"),
    table: z.string(),
    column: z.string(),
    header: z.string(),
  }),
  z.strictObject({
    kind: z.literal("package.array_metadata"),
    part: PartNameSchema,
    at,
    cm: z.number().int(),
  }),
  z.strictObject({
    kind: z.literal("scope.unreceipted_cell"),
    at,
    before: ShownCellSchema,
    after: ShownCellSchema,
  }),
  z.strictObject({
    kind: z.literal("references.moved_wrong"),
    at,
    formula: z.string(),
    expected: z.string(),
  }),
  z.strictObject({ kind: z.literal("references.unparsed_written"), at, formula: z.string() }),
  z.strictObject({ kind: z.literal("references.unknown_target"), at, reference: z.string() }),
  z.strictObject({
    kind: z.literal("values.stale_cached"),
    at,
    stored: z.string(),
    engine: z.string(),
  }),
  z.strictObject({ kind: z.literal("values.not_computed_without_flag"), at }),
  z.strictObject({ kind: z.literal("values.ref_error_introduced"), at, formula: z.string() }),
  z.strictObject({ kind: z.literal("values.name_error_introduced"), at, formula: z.string() }),
  z.strictObject({ kind: z.literal("values.circular_introduced"), at, cycle: z.array(z.string()) }),
  z.strictObject({ kind: z.literal("values.new_error"), at, error: ErrorValueSchema }),
  z.strictObject({
    kind: z.literal("round_trip.cell_differs"),
    at,
    before: ShownCellSchema,
    after: ShownCellSchema,
  }),
  z.strictObject({
    kind: z.literal("layout.table_contrast"),
    table: z.string(),
    at,
    cells: z.number().int().min(1),
    row: z.enum(["header", "body"]),
    font: z.string(),
    fill: z.string(),
    ratio: z.number().min(1),
    turn: z.boolean(),
  }),
  z.strictObject({ kind: z.literal("layout.print"), pages: PrintPagesSchema }),
]);
export const SheetChangedUnitSchema: Schema<SheetChangedUnit> = z.discriminatedUnion("change", [
  z.strictObject({
    change: z.literal("cell"),
    at,
    before: ShownCellSchema,
    after: ShownCellSchema,
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("structure"),
    sheet: z.string(),
    what: z.string(),
    actor: ToolActorSchema,
  }),
]);

/** Every workbook statement kind: a kind added to SheetStatement and left out here is a type error. */
const KINDS: Readonly<Record<SheetStatement["kind"], true>> = {
  "package.cell_order": true,
  "package.index_out_of_range": true,
  "package.shared_formula_orphan": true,
  "package.merge_overlap": true,
  "package.calc_chain_stale": true,
  "package.table_header_mismatch": true,
  "package.array_metadata": true,
  "scope.unreceipted_cell": true,
  "references.moved_wrong": true,
  "references.unparsed_written": true,
  "references.unknown_target": true,
  "values.stale_cached": true,
  "values.not_computed_without_flag": true,
  "values.ref_error_introduced": true,
  "values.name_error_introduced": true,
  "values.circular_introduced": true,
  "values.new_error": true,
  "round_trip.cell_differs": true,
  "layout.table_contrast": true,
  "layout.print": true,
};

export const isSheetStatement = (s: { readonly kind: string }): s is SheetStatement =>
  Object.hasOwn(KINDS, s.kind);

type PackageStatement = Extract<SheetStatement, { readonly kind: `package.${string}` }>;
const isPackage = (s: SheetStatement): s is PackageStatement => s.kind.startsWith("package.");

/** What a workbook statement says, with its cell. */
export function sheetStatementText(s: SheetStatement): string {
  return isPackage(s) ? packageText(s) : otherText(s);
}

function packageText(s: PackageStatement): string {
  switch (s.kind) {
    case "package.cell_order":
      return `${s.part}: ${s.at.startsWith("row") ? s.at : `the cell ${s.at}`} is out of row or column order`;
    case "package.index_out_of_range":
      return `${s.part}: ${s.at} names ${s.index} index ${s.value}, which the workbook does not define`;
    case "package.shared_formula_orphan":
      return `${s.part}: ${s.at} follows shared formula ${s.si}, which has no master`;
    case "package.merge_overlap":
      return `${s.part}: the merged ranges ${s.ranges.join(" and ")} overlap`;
    case "package.calc_chain_stale":
      return `the calculation chain names ${s.at}, which holds no formula`;
    case "package.table_header_mismatch":
      return `table ${s.table}: column ${s.column}'s header cell holds "${s.header}"`;
    case "package.array_metadata":
      return `${s.part}: ${s.at} names cell metadata ${s.cm}, which does not resolve`;
  }
}

function otherText(s: Exclude<SheetStatement, PackageStatement>): string {
  switch (s.kind) {
    case "scope.unreceipted_cell":
      return `${s.at} changed from "${s.before.shown}" to "${s.after.shown}" and no result names it`;
    case "references.moved_wrong":
      return `${s.at}: ${s.formula} no longer reads what it read; it should read ${s.expected}`;
    case "references.unparsed_written":
      return `${s.at}: a formula the tools cannot read was rewritten: ${s.formula}`;
    case "references.unknown_target":
      return `${s.at}: ${s.reference} names a sheet or a name the workbook does not hold`;
    case "values.stale_cached":
      return `${s.at} holds ${s.stored}, but its inputs now give ${s.engine}`;
    case "values.not_computed_without_flag":
      return `${s.at} holds no value, and the file does not ask Excel to compute it on open`;
    case "values.ref_error_introduced":
      return `${s.at} became #REF!: ${s.formula}`;
    case "values.name_error_introduced":
      return `${s.at} became #NAME?: ${s.formula}`;
    case "values.circular_introduced":
      return `${s.at} is now in a circular reference: ${s.cycle.join(" → ")}`;
    case "values.new_error":
      return `${s.at} shows ${s.error}, which it did not before`;
    case "round_trip.cell_differs":
      return `${s.at} shows "${s.after.shown}" after a save and reopen, not "${s.before.shown}"`;
    case "layout.table_contrast":
      return `table ${s.table}: Excel draws ${s.cells === 1 ? `the ${s.row} cell` : `${s.cells} ${s.row} cells`} ${s.at} in the style's ${s.font} font on the cells' own ${s.fill} fill, contrast ${s.ratio} to 1; clear their fill or give them a font colour of their own${s.turn ? "" : " (the file had this before the turn)"}`;
    case "layout.print":
      return `${s.pages.sheet} ${printPagesText(s.pages)}`;
  }
}
