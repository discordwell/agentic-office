// The nine workbook tools' wire shapes, each a flat object at the root. Addresses are A1 text as the model
// reads them; the session parses them into SheetOps.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import {
  LOOK_PARTS,
  type ColumnWidth,
  type Expect,
  type FormatProps,
  type LookPart,
  type ValueInput,
} from "@agentic-office/types";
import { opt } from "../schemas.ts";
import {
  BorderLinesSchema,
  FreezeInputSchema,
  NotesInputSchema,
  PrintInputSchema,
  type FreezeInput,
  type NoteInput,
  type PrintInput,
} from "./sheet-format-inputs.ts";

export type { FreezeInput, NoteInput, PrintInput } from "./sheet-format-inputs.ts";
export {
  ChartItemSchema,
  SheetChartInputSchema,
  type ChartItem,
  type ChartSeriesInput,
  type SheetChartInput,
} from "./sheet-chart-inputs.ts";

export interface SheetReadInput {
  readonly doc?: string;
  readonly sheet?: string;
  readonly rows?: string;
  readonly cells?: string;
  readonly cols?: string;
}
/** Exactly one kind. */
export interface FindQuery {
  readonly text?: string;
  readonly anyText?: readonly string[];
  readonly number?: number;
  readonly formula?: string;
  readonly error?: string;
  readonly departures?: boolean;
  readonly dependents?: string;
  readonly precedents?: string;
  readonly matchCase?: boolean;
}
export interface SheetFindInput {
  readonly doc?: string;
  readonly query: FindQuery;
  readonly sheet?: string;
  readonly column?: string;
  readonly limit?: number;
}
/** row and column: in the schema of arm wb-label only. */
export interface CellItem {
  readonly at?: string;
  readonly value?: ValueInput;
  readonly values?: readonly (readonly ValueInput[])[];
  readonly expect?: Expect;
  readonly departure?: boolean;
  readonly row?: string;
  readonly column?: string;
}
export interface SheetSetInput {
  readonly doc?: string;
  readonly base: number;
  readonly sheet?: string;
  readonly cells: readonly CellItem[];
  readonly note?: string;
}
export interface SheetFillItem {
  readonly range: string;
  readonly formula?: string;
  readonly like?: string;
  readonly expect?: Expect;
  readonly overwrites?: readonly string[];
}
export interface SheetFillInput {
  readonly doc?: string;
  readonly base: number;
  readonly sheet?: string;
  readonly fills: readonly SheetFillItem[];
  readonly note?: string;
}
/** Exactly one of rows and columns; in each, exactly one of after and before. */
export interface SheetInsertInput {
  readonly doc?: string;
  readonly base: number;
  readonly sheet: string;
  readonly rows?: {
    readonly after?: number;
    readonly before?: number;
    readonly count?: number;
    readonly values?: readonly Readonly<Record<string, ValueInput>>[];
  };
  readonly columns?: {
    readonly after?: string;
    readonly before?: string;
    readonly count?: number;
    readonly header?: string;
    readonly formula?: string;
    readonly numberFormat?: string;
  };
  readonly note?: string;
}
export interface SheetDeleteInput {
  readonly doc?: string;
  readonly base: number;
  readonly sheet: string;
  /** at: 140 or "140-141". */
  readonly rows?: readonly {
    readonly at: number | string;
    readonly expect: string | readonly string[];
  }[];
  readonly columns?: readonly {
    readonly at: string;
    readonly expect: string | readonly string[];
  }[];
  readonly note?: string;
}
export type FormatTargetInput = {
  readonly range: string;
  readonly like?: string;
  /** With like: each cell keeps the number format it has, and takes the rest of the named cell's look. */
  readonly keepNumber?: true;
  /** With like: each cell keeps its own look and takes only these parts of the named cell's. */
  readonly only?: readonly LookPart[];
  readonly style?: string;
  /** The width of the range's columns, in characters, or "fit". */
  readonly width?: ColumnWidth;
  /** The range made an Excel table, its first row the header: true, or its name and style. */
  readonly table?: true | { readonly name?: string; readonly style?: string };
} & FormatProps;
/** targets, freeze, print, notes, or any of them. */
export interface SheetFormatInput {
  readonly doc?: string;
  readonly base: number;
  readonly sheet?: string;
  readonly targets?: readonly FormatTargetInput[];
  readonly freeze?: FreezeInput;
  readonly print?: PrintInput;
  readonly notes?: readonly NoteInput[];
  readonly note?: string;
}
/** Exactly one verb field per op. */
export interface TabItem {
  readonly add?: string;
  readonly rename?: string;
  readonly move?: string;
  readonly delete?: string;
  readonly hide?: string;
  readonly unhide?: string;
  /** The sheet the workbook opens on. */
  readonly open?: string;
  readonly after?: string;
  readonly to?: string;
  readonly expect?: string;
}
export interface SheetTabsInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly TabItem[];
  readonly note?: string;
}

const doc = opt(z.string().min(1));
const note = opt(z.string());
const base = z.number().int().min(0);
const scalar = z.union([z.number(), z.string(), z.boolean(), z.null()]);
export const ValueInputSchema: Schema<ValueInput> = z.union([
  z.number(),
  z.string(),
  z.boolean(),
  z.null(),
  z.strictObject({ text: z.string() }),
  z.strictObject({ date: z.string().regex(/^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2})?)?$/u) }),
  z.strictObject({ number: z.number(), format: z.string().min(1) }),
]);
export const ExpectSchema: Schema<Expect> = z.union([scalar, z.array(z.array(scalar))]);

export const SheetReadInputSchema: Schema<SheetReadInput> = z.strictObject({
  doc,
  sheet: opt(z.string().min(1)),
  rows: opt(z.string().regex(/^\d+(-\d+)?$/u)),
  cells: opt(z.string().min(1)),
  cols: opt(z.string().min(1)),
});
export const FindQuerySchema: Schema<FindQuery> = z
  .strictObject({
    text: opt(z.string().min(1)),
    anyText: opt(z.array(z.string().min(1)).min(1).max(100)),
    number: opt(z.number()),
    formula: opt(z.string().min(1)),
    error: opt(z.string().min(1)),
    departures: opt(z.literal(true)),
    dependents: opt(z.string().min(1)),
    precedents: opt(z.string().min(1)),
    matchCase: opt(z.boolean()),
  })
  .refine((q) => Object.keys(q).filter((k) => k !== "matchCase").length === 1, {
    message:
      "give exactly one of text, anyText, number, formula, error, departures, dependents and precedents",
  });
export const SheetFindInputSchema: Schema<SheetFindInput> = z.strictObject({
  doc,
  query: FindQuerySchema,
  sheet: opt(z.string().min(1)),
  column: opt(z.string().min(1)),
  limit: opt(z.number().int().min(1).max(500)),
});
const cellFields = {
  value: opt(ValueInputSchema),
  values: opt(z.array(z.array(ValueInputSchema))),
  expect: opt(ExpectSchema),
  departure: opt(z.boolean()),
};
export const CellItemSchema: Schema<CellItem> = z.strictObject({
  at: z.string().min(1),
  ...cellFields,
});
/** Arm wb-label (T1): a cell named by `at`, or by `row` and `column` labels. */
export const CellItemByLabelSchema: Schema<CellItem> = z.strictObject({
  at: opt(z.string().min(1)),
  ...cellFields,
  row: opt(z.string().min(1)),
  column: opt(z.string().min(1)),
});
const setFields = { doc, base, sheet: opt(z.string().min(1)), note };
export const SheetSetInputSchema: Schema<SheetSetInput> = z.strictObject({
  ...setFields,
  cells: z.array(CellItemSchema).min(1),
});
export const SheetSetInputByLabelSchema: Schema<SheetSetInput> = z.strictObject({
  ...setFields,
  cells: z.array(CellItemByLabelSchema).min(1),
});
export const SheetFillItemSchema: Schema<SheetFillItem> = z.strictObject({
  range: z.string().min(1),
  formula: opt(z.string().startsWith("=")),
  like: opt(z.string().min(1)),
  expect: opt(ExpectSchema),
  overwrites: opt(z.array(z.string().min(1))),
});
export const SheetFillInputSchema: Schema<SheetFillInput> = z.strictObject({
  ...setFields,
  fills: z.array(SheetFillItemSchema).min(1),
});
const lines = opt(z.number().int().min(1).max(1_000));
export const SheetInsertInputSchema: Schema<SheetInsertInput> = z.strictObject({
  doc,
  base,
  sheet: z.string().min(1),
  rows: opt(
    z.strictObject({
      after: opt(z.number().int().min(0)),
      before: opt(z.number().int().min(1)),
      count: lines,
      values: opt(z.array(z.record(z.string(), ValueInputSchema))),
    }),
  ),
  columns: opt(
    z.strictObject({
      after: opt(z.string().min(1)),
      before: opt(z.string().min(1)),
      count: lines,
      header: opt(z.string()),
      formula: opt(z.string().startsWith("=")),
      numberFormat: opt(z.string().min(1)),
    }),
  ),
  note,
});
const expectLabels = z.union([z.string(), z.array(z.string())]);
export const SheetDeleteInputSchema: Schema<SheetDeleteInput> = z.strictObject({
  doc,
  base,
  sheet: z.string().min(1),
  rows: opt(
    z.array(
      z.strictObject({
        at: z.union([z.number().int().min(1), z.string().regex(/^\d+-\d+$/u)]),
        expect: expectLabels,
      }),
    ),
  ),
  columns: opt(z.array(z.strictObject({ at: z.string().min(1), expect: expectLabels }))),
  note,
});
const props = {
  numberFormat: opt(z.string().min(1)),
  bold: opt(z.boolean()),
  italic: opt(z.boolean()),
  fill: opt(z.nullable(z.string().regex(/^[0-9A-Fa-f]{6}$/u))),
  color: opt(z.nullable(z.string().regex(/^[0-9A-Fa-f]{6}$/u))),
  align: opt(z.enum(["left", "center", "right"])),
  wrap: opt(z.boolean()),
  size: opt(z.number().min(1).max(409)),
  indent: opt(z.number().int().min(0).max(250)),
  border: opt(z.union([z.boolean(), BorderLinesSchema])),
  underline: opt(z.boolean()),
  strike: opt(z.boolean()),
  font: opt(z.string().min(1).max(31)),
  vertical: opt(z.enum(["top", "center", "bottom"])),
  rotate: opt(z.number().int().min(-90).max(90)),
};
/** The widest column a width target sets, in characters, as Excel's widest column. */
export const WIDEST_COLUMN = 255;
const width = opt(z.union([z.number().min(1).max(WIDEST_COLUMN), z.literal("fit")]));
const table = opt(
  z.union([
    z.literal(true),
    z.strictObject({ name: opt(z.string().min(1)), style: opt(z.string().min(1)) }),
  ]),
);
export const FormatTargetInputSchema: Schema<FormatTargetInput> = z.strictObject({
  range: z.string().min(1),
  like: opt(z.string().min(1)),
  keepNumber: opt(z.literal(true)),
  only: opt(z.array(z.enum(LOOK_PARTS)).min(1)),
  style: opt(z.string().regex(/^S\d+$/u)),
  ...props,
  width,
  table,
});
/** Arm wb-noclass: no style classes, so no `style`. */
export const FormatTargetNoClassSchema: Schema<FormatTargetInput> = z.strictObject({
  range: z.string().min(1),
  like: opt(z.string().min(1)),
  keepNumber: opt(z.literal(true)),
  only: opt(z.array(z.enum(LOOK_PARTS)).min(1)),
  ...props,
  width,
  table,
});
export const SheetFormatInputSchema: Schema<SheetFormatInput> = z.strictObject({
  ...setFields,
  targets: opt(z.array(FormatTargetInputSchema).min(1)),
  freeze: opt(FreezeInputSchema),
  print: opt(PrintInputSchema),
  notes: opt(NotesInputSchema),
});
export const SheetFormatInputNoClassSchema: Schema<SheetFormatInput> = z.strictObject({
  ...setFields,
  targets: opt(z.array(FormatTargetNoClassSchema).min(1)),
  freeze: opt(FreezeInputSchema),
  print: opt(PrintInputSchema),
  notes: opt(NotesInputSchema),
});
const name = opt(z.string());
export const TabItemSchema: Schema<TabItem> = z.strictObject({
  add: name,
  rename: name,
  move: name,
  delete: name,
  hide: name,
  unhide: name,
  open: name,
  after: name,
  to: name,
  expect: name,
});
export const SheetTabsInputSchema: Schema<SheetTabsInput> = z.strictObject({
  doc,
  base,
  ops: z.array(TabItemSchema).min(1),
  note,
});
