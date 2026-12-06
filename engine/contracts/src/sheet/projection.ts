// One projection value of a workbook, rendered as X-A or X-B by @agentic-office/contracts/sheet-view. It holds
// every fact either view prints, so the arm changes the rendering and never the value. fixtures/sheet/README.md
// names the render rules the golden texts follow.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { DraftRev, FileId } from "@agentic-office/types";
import { PersonChangeNoteSchema, type PersonChangeNote } from "../projection.ts";
import { DraftRevSchema, FileIdSchema, opt } from "../schemas.ts";
import { SheetReadInputSchema, type SheetReadInput } from "../tools/sheet-inputs.ts";
import {
  ColumnRoleSchema,
  ColumnTypeSchema,
  HiddenFactSchema,
  RegionSourceSchema,
  StyleClassIdSchema,
  type ColumnRole,
  type ColumnType,
  type HiddenFact,
  type RegionSource,
  type StyleClassId,
} from "./model-values.ts";
import {
  NarrowColumnLineSchema,
  SheetNoteLineSchema,
  SheetValidationLineSchema,
  type NarrowColumnLine,
  type SheetNoteLine,
  type SheetValidationLine,
} from "./sheet-lines.ts";

/** Set by the arm file through DocPolicy.sheetView, never by the model. */
export type SheetViewArm = "x_a" | "x_b";
/** classes false: arm wb-noclass, no classes line, no class names, no ⚑. */
export interface SheetViewSwitches {
  readonly view: SheetViewArm;
  readonly classes: boolean;
}
/**
 * One cell as a person sees it. `shown`: its value under its number format. `raw`: the value as stored, as X-B prints
 * it. `merge`: the merged range it anchors. `names`: the defined names that refer to it alone.
 */
export interface ShownCell {
  readonly at: string;
  readonly shown: string;
  readonly raw: string;
  readonly formula: string | null;
  readonly numberFormat: string;
  readonly style: StyleClassId;
  readonly merge: string | null;
  readonly names: readonly string[];
  readonly flags: readonly string[];
}
export interface WorkbookHeader {
  readonly doc: string;
  readonly file: FileId;
  readonly draft: DraftRev;
  readonly sheets: readonly {
    readonly name: string;
    readonly state: "visible" | "hidden" | "veryHidden";
    readonly used: string | null;
    readonly layout: "regions" | "form" | "irregular";
  }[];
  readonly names: readonly {
    readonly name: string;
    readonly refersTo: string;
    readonly shows: string | null;
  }[];
  readonly kept: readonly {
    readonly description: string;
    readonly onStructuralEdit: "shifted" | "refused";
  }[];
  readonly hidden: readonly HiddenFact[];
  /** How many formula cells the recalculation engine computes as Excel last saved them, and which it does not trust. */
  readonly engine: {
    readonly agreed: number;
    readonly formulas: number;
    readonly untrusted: readonly string[];
    readonly state: "checked" | "not_computed";
  };
  /** The classes this result prints, once. */
  readonly classes: readonly { readonly id: StyleClassId; readonly label: string }[];
  /** The class of xf 0, which X-A leaves unnamed beside a cell outside a region. */
  readonly defaultClass: StyleClassId;
  readonly changedSinceBase: readonly PersonChangeNote[];
}
export interface ColumnLine {
  readonly col: string;
  readonly header: string | null;
  /** The header cell's own class, which X-A prints on the region line; null with no header. */
  readonly headerStyle: StyleClassId | null;
  readonly role: ColumnRole;
  /** The key column of its region. */
  readonly key: boolean;
  readonly type: ColumnType;
  readonly style: StyleClassId | null;
  readonly formula: string | null;
  /** "F5, same to F211": where the formula starts and the rows it fills. */
  readonly fills: string | null;
  readonly facts: readonly string[];
  readonly departures: readonly string[];
  /** Conditional formats on the column, each its summary and range: "red fill when F5>0.1, on F5:F211". */
  readonly rules: readonly string[];
}
export interface TotalLine {
  readonly row: number;
  readonly style: StyleClassId | null;
  readonly cells: readonly {
    readonly col: string;
    readonly text: string | null;
    readonly formula: string | null;
    readonly shown: string;
  }[];
}
export interface RegionView {
  readonly range: string;
  readonly source: RegionSource;
  readonly table: string | null;
  readonly header: number | null;
  readonly data: { readonly first: number; readonly last: number };
  readonly total: number | null;
  /** null when the header row is outside this window: the result names the call that prints them. */
  readonly columns: readonly ColumnLine[] | null;
  readonly totals: TotalLine | null;
}
export interface RowLine {
  readonly row: number;
  readonly cells: readonly {
    readonly col: string;
    readonly shown: string;
    readonly flag: string | null;
  }[];
  readonly hidden: boolean;
}
/** The rows a sheet's content spans, its used range's first to last: what reading on pages through. */
export interface LineSpan {
  readonly first: number;
  readonly last: number;
}
export interface RowWindow {
  readonly first: number;
  readonly last: number;
  readonly of: LineSpan;
  /** Each column's letter and header: "A Fund". */
  readonly columns: readonly string[];
  readonly rows: readonly RowLine[];
}
/** A label and its value beside it, in a form: "A4 "Base fee per month" → C4 $6.50". */
export interface FormPair {
  readonly label: ShownCell;
  readonly value: ShownCell;
}
/** A chart on the sheet as a read lists it; kept: why the tools cannot change it, null when they can. */
export interface ChartLine {
  readonly n: number;
  readonly title: string | null;
  /** "column", or the plots of a chart kept as it is: "scatterChart". */
  readonly type: string;
  readonly at: string | null;
  readonly series: readonly {
    readonly name: string | null;
    readonly categories: string | null;
    readonly values: string | null;
  }[];
  readonly kept: string | null;
  /** Its axis titles; null when it has none. */
  readonly axes: { readonly categories: string | null; readonly values: string | null } | null;
}
export type SheetView =
  | {
      readonly view: "regions";
      readonly sheet: string;
      readonly used: string;
      readonly frozen: string | null;
      /** How it prints, "row 1 atop each page, one page wide, landscape"; null when as a new sheet does. */
      readonly print?: string | null;
      readonly narrow: readonly NarrowColumnLine[];
      readonly charts: readonly ChartLine[];
      readonly notes: readonly SheetNoteLine[];
      readonly validations?: readonly SheetValidationLine[];
      /** Cells with content on the sheet. */
      readonly filled: number;
      /** Cells above the first region, within its columns: titles. */
      readonly above: readonly ShownCell[];
      readonly forms: readonly FormPair[];
      readonly regions: readonly RegionView[];
      /** Cells beside a region, outside its columns. */
      readonly outside: readonly ShownCell[];
      readonly window: RowWindow | null;
      /** Cells below the last region. */
      readonly below: readonly ShownCell[];
      /** Every cell with content up to the window's last row, for X-B. */
      readonly cells: readonly ShownCell[];
    }
  /** X-B's own, and X-A's irregular fallback. */
  | {
      readonly view: "cells";
      readonly sheet: string;
      readonly used: string;
      readonly frozen: string | null;
      /** How it prints, "row 1 atop each page, one page wide, landscape"; null when as a new sheet does. */
      readonly print?: string | null;
      readonly narrow: readonly NarrowColumnLine[];
      readonly charts: readonly ChartLine[];
      readonly notes: readonly SheetNoteLine[];
      readonly validations?: readonly SheetValidationLine[];
      readonly filled: number;
      readonly cells: readonly ShownCell[];
      readonly more: boolean;
    };
/** Each sheet's state at the END line, and the call that reads on. */
export interface SheetFooter {
  readonly sheets: readonly {
    readonly sheet: string;
    readonly complete: boolean;
    readonly first: number | null;
    readonly last: number | null;
    readonly of: LineSpan | null;
  }[];
  readonly next: SheetReadInput | null;
}
export interface SheetProjection {
  readonly header: WorkbookHeader;
  readonly sheets: readonly SheetView[];
  readonly footer: SheetFooter;
}

export const SheetViewSwitchesSchema: Schema<SheetViewSwitches> = z.strictObject({
  view: z.enum(["x_a", "x_b"]),
  classes: z.boolean(),
});
const count = z.number().int().min(0);
export const ShownCellSchema: Schema<ShownCell> = z.strictObject({
  at: z.string(),
  shown: z.string(),
  raw: z.string(),
  formula: z.nullable(z.string()),
  numberFormat: z.string(),
  style: StyleClassIdSchema,
  merge: z.nullable(z.string()),
  names: z.array(z.string()),
  flags: z.array(z.string()),
});
export const WorkbookHeaderSchema: Schema<WorkbookHeader> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  draft: DraftRevSchema,
  sheets: z.array(
    z.strictObject({
      name: z.string(),
      state: z.enum(["visible", "hidden", "veryHidden"]),
      used: z.nullable(z.string()),
      layout: z.enum(["regions", "form", "irregular"]),
    }),
  ),
  names: z.array(
    z.strictObject({ name: z.string(), refersTo: z.string(), shows: z.nullable(z.string()) }),
  ),
  kept: z.array(
    z.strictObject({ description: z.string(), onStructuralEdit: z.enum(["shifted", "refused"]) }),
  ),
  hidden: z.array(HiddenFactSchema),
  engine: z.strictObject({
    agreed: count,
    formulas: count,
    untrusted: z.array(z.string()),
    state: z.enum(["checked", "not_computed"]),
  }),
  classes: z.array(z.strictObject({ id: StyleClassIdSchema, label: z.string() })),
  defaultClass: StyleClassIdSchema,
  changedSinceBase: z.array(PersonChangeNoteSchema),
});
export const ColumnLineSchema: Schema<ColumnLine> = z.strictObject({
  col: z.string(),
  header: z.nullable(z.string()),
  headerStyle: z.nullable(StyleClassIdSchema),
  role: ColumnRoleSchema,
  key: z.boolean(),
  type: ColumnTypeSchema,
  style: z.nullable(StyleClassIdSchema),
  formula: z.nullable(z.string()),
  fills: z.nullable(z.string()),
  facts: z.array(z.string()),
  departures: z.array(z.string()),
  rules: z.array(z.string()),
});
const line = z.number().int().min(1);
export const RegionViewSchema: Schema<RegionView> = z.strictObject({
  range: z.string(),
  source: RegionSourceSchema,
  table: z.nullable(z.string()),
  header: z.nullable(line),
  data: z.strictObject({ first: line, last: line }),
  total: z.nullable(line),
  columns: z.nullable(z.array(ColumnLineSchema)),
  totals: z.nullable(
    z.strictObject({
      row: line,
      style: z.nullable(StyleClassIdSchema),
      cells: z.array(
        z.strictObject({
          col: z.string(),
          text: z.nullable(z.string()),
          formula: z.nullable(z.string()),
          shown: z.string(),
        }),
      ),
    }),
  ),
});
export const RowLineSchema: Schema<RowLine> = z.strictObject({
  row: line,
  cells: z.array(
    z.strictObject({ col: z.string(), shown: z.string(), flag: z.nullable(z.string()) }),
  ),
  hidden: z.boolean(),
});
const span = z.strictObject({ first: line, last: line });
export const RowWindowSchema: Schema<RowWindow> = z.strictObject({
  first: line,
  last: line,
  of: span,
  columns: z.array(z.string()),
  rows: z.array(RowLineSchema),
});
const sheetBase = {
  sheet: z.string(),
  used: z.string(),
  frozen: z.nullable(z.string()),
  print: opt(z.nullable(z.string())),
  narrow: z.array(NarrowColumnLineSchema),
  charts: z.array(
    z.strictObject({
      n: z.number().int().min(1),
      title: z.nullable(z.string()),
      type: z.string(),
      at: z.nullable(z.string()),
      series: z.array(
        z.strictObject({
          name: z.nullable(z.string()),
          categories: z.nullable(z.string()),
          values: z.nullable(z.string()),
        }),
      ),
      kept: z.nullable(z.string()),
      axes: z.nullable(
        z.strictObject({ categories: z.nullable(z.string()), values: z.nullable(z.string()) }),
      ),
    }),
  ),
  notes: z.array(SheetNoteLineSchema),
  validations: opt(z.array(SheetValidationLineSchema)),
  filled: count,
  cells: z.array(ShownCellSchema),
};
export const SheetViewSchema: Schema<SheetView> = z.discriminatedUnion("view", [
  z.strictObject({
    view: z.literal("regions"),
    ...sheetBase,
    above: z.array(ShownCellSchema),
    forms: z.array(z.strictObject({ label: ShownCellSchema, value: ShownCellSchema })),
    regions: z.array(RegionViewSchema),
    outside: z.array(ShownCellSchema),
    window: z.nullable(RowWindowSchema),
    below: z.array(ShownCellSchema),
  }),
  z.strictObject({ view: z.literal("cells"), ...sheetBase, more: z.boolean() }),
]);
export const SheetFooterSchema: Schema<SheetFooter> = z.strictObject({
  sheets: z.array(
    z.strictObject({
      sheet: z.string(),
      complete: z.boolean(),
      first: z.nullable(line),
      last: z.nullable(line),
      of: z.nullable(span),
    }),
  ),
  next: z.nullable(SheetReadInputSchema),
});
export const SheetProjectionSchema: Schema<SheetProjection> = z.strictObject({
  header: WorkbookHeaderSchema,
  sheets: z.array(SheetViewSchema),
  footer: SheetFooterSchema,
});
