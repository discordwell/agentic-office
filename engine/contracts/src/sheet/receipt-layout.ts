// A workbook receipt's layout and chart facts: a width, a frozen pane or a table the batch set, and a chart it added,
// changed or deleted. SheetApplied (receipt.ts) lists them.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { ChartKind, OpId, PageSettings, SheetKey } from "@agentic-office/types";
import { opt, OpIdSchema } from "../schemas.ts";
import { SheetKeySchema } from "./model-values.ts";
import { PageSettingsSchema } from "./page-settings.ts";
import { PrintPagesSchema, type PrintPages } from "./print-pages.ts";

/**
 * A column width or a frozen pane the batch changed. why "shown": widened so a value the batch changed shows whole,
 * not as "###"; "text": widened so text the batch changed is not cut off by a filled neighbour; "fit": as wide as its
 * values; "set": the width the call named. hashes: cells that show "###" at the width now. Widths are in Excel's unit;
 * frozen is "below row 1", null when not frozen.
 */
export type SheetLayoutFact =
  | {
      readonly fact: "width";
      readonly sheet: string;
      /** "C", or a run of columns with the same change: "C:E". */
      readonly cols: string;
      readonly from: number;
      readonly to: number;
      readonly why: "set" | "fit" | "shown" | "text";
      readonly hashes: number;
    }
  /**
   * Rows heightened so wrapped text the batch changed shows whole, in points; from null: the sheet's default
   * height.
   */
  | {
      readonly fact: "height";
      readonly sheet: string;
      readonly rows: readonly number[];
      readonly from: number | null;
      readonly to: number;
    }
  | {
      readonly fact: "frozen";
      readonly sheet: string;
      readonly from: string | null;
      readonly to: string | null;
    }
  /** A range made an Excel table: "A1:K235". */
  | {
      readonly fact: "table";
      readonly sheet: string;
      readonly name: string;
      readonly range: string;
      readonly style: string;
      /** The range of the sheet's own filter buttons, which the table took over. */
      readonly filter?: string | undefined;
      /** Its headings that were not its columns' names as text and are now, "C1 (was =B1+1)". */
      readonly headings?: readonly string[] | undefined;
      /** The range the table had before it grew to `range`. */
      readonly grown?: string | undefined;
    }
  /**
   * How a sheet prints now: the rows repeated atop each page, "1" or "1:3", null for none; set "default" when the
   * tools chose it for a sheet they filled from nothing; pages, Excel's pages; off, the page settings taken off, in
   * the words of their lines, absent for none.
   */
  | {
      readonly fact: "print";
      readonly sheet: string;
      readonly rows: string | null;
      readonly fitWidth: boolean;
      readonly landscape: boolean;
      readonly set: "asked" | "default";
      readonly pages: PrintPages;
      readonly off?: readonly string[];
      /** Set where the sheet was filled from nothing and no one named its paper: the paper it has, or none, is ours. */
      readonly paperChosen?: true;
      /** Set where the set-up asked for names no rows and the tools chose `rows`, the header of a sheet they filled from
       * nothing that prints more than one page down. */
      readonly rowsChosen?: true;
    };
/** A cell note the batch wrote: its cell, "B4", and its text now, null when deleted. */
export interface SheetNoteFact {
  readonly op: OpId;
  readonly sheet: string;
  readonly at: string;
  readonly did: "added" | "changed" | "deleted";
  readonly text: string | null;
}
/** A chart's series as stored: "Summary!$C$4:$C$9", a typed name in quotes, null for none. */
export interface ChartSeriesLine {
  readonly name: string | null;
  readonly categories: string | null;
  readonly values: string | null;
}
/**
 * What a reader sees of a chart the batch added or changed, read back from its part: its axis titles (null for a
 * pie), the value axis's number format, its first categories in the order it draws them and how many it has, how
 * many values fall below zero, and whether the category labels sit at the bottom, clear of them.
 */
export interface ChartSees {
  readonly axes: { readonly categories: string | null; readonly values: string | null } | null;
  readonly valuesAs: string | null;
  readonly first: readonly string[];
  readonly categories: number;
  readonly below: number;
  readonly labelsLow: boolean;
}
/** A chart the batch added, changed or deleted, by its number on its sheet before the batch. */
export interface SheetChartFact {
  readonly op: OpId;
  readonly sheet: string;
  readonly chart: number;
  readonly did: "added" | "changed" | "deleted";
  readonly kind: ChartKind | null;
  readonly title: string | null;
  /** The cells it covers, "J3:Q17"; null for a deleted chart. */
  readonly at: string | null;
  /** A moved chart's cells before the move. */
  readonly from?: string;
  readonly series: readonly ChartSeriesLine[];
  /** What a changed chart's colours, labels and marks went by where a series that stays has another place. */
  readonly looks?: "place" | "name";
  readonly sees?: ChartSees;
  /** The pages across it prints on, when more than one. */
  readonly across?: readonly number[];
  /** The categories it draws in colour over grey, and whether each point carries its value. */
  readonly marked?: readonly string[];
  readonly labels?: boolean;
  /** What of the ranges given it does not draw as points: the rest of whole columns, a heading, its series' name. */
  readonly read?: readonly ("whole" | "heading")[];
  /** Its bars' value labels print over each other at the least size: the cells it would take, null where none do. */
  readonly crowd?: { readonly at: string | null };
}
const count = z.number().int().min(0);
const text = z.string();
export const SheetLayoutFactSchema: Schema<SheetLayoutFact> = z.discriminatedUnion("fact", [
  z.strictObject({
    fact: z.literal("width"),
    sheet: text,
    cols: text,
    from: z.number().min(0),
    to: z.number().min(0),
    why: z.enum(["set", "fit", "shown", "text"]),
    hashes: count,
  }),
  z.strictObject({
    fact: z.literal("height"),
    sheet: text,
    rows: z.array(z.number().int().min(1)),
    from: z.nullable(z.number().min(0)),
    to: z.number().min(0),
  }),
  z.strictObject({
    fact: z.literal("frozen"),
    sheet: text,
    from: z.nullable(text),
    to: z.nullable(text),
  }),
  z.strictObject({ fact: z.literal("table"), sheet: text, name: text, range: text, style: text, filter: text.optional(), headings: opt(z.array(text)), grown: text.optional() }),
  z.strictObject({
    fact: z.literal("print"),
    sheet: text,
    rows: z.nullable(text),
    fitWidth: z.boolean(),
    landscape: z.boolean(),
    set: z.enum(["asked", "default"]),
    pages: PrintPagesSchema,
    off: opt(z.array(text)),
    paperChosen: opt(z.literal(true)),
    rowsChosen: opt(z.literal(true)),
  }),
]);
export const ChartKindSchema: Schema<ChartKind> = z.enum([
  "column",
  "bar",
  "line",
  "pie",
  "area",
  "scatter",
]);
export const SheetNoteFactSchema: Schema<SheetNoteFact> = z.strictObject({
  op: OpIdSchema,
  sheet: text,
  at: text,
  did: z.enum(["added", "changed", "deleted"]),
  text: z.nullable(text),
});
export const ChartSeriesLineSchema: Schema<ChartSeriesLine> = z.strictObject({
  name: z.nullable(text),
  categories: z.nullable(text),
  values: z.nullable(text),
});
const ChartSeesSchema: Schema<ChartSees> = z.strictObject({
  axes: z.nullable(z.strictObject({ categories: z.nullable(text), values: z.nullable(text) })),
  valuesAs: z.nullable(text),
  first: z.array(text),
  categories: count,
  below: count,
  labelsLow: z.boolean(),
});
export const SheetChartFactSchema: Schema<SheetChartFact> = z.strictObject({
  op: OpIdSchema,
  sheet: text,
  chart: z.number().int().min(1),
  did: z.enum(["added", "changed", "deleted"]),
  kind: z.nullable(ChartKindSchema),
  title: z.nullable(text),
  at: z.nullable(text),
  from: opt(text),
  series: z.array(ChartSeriesLineSchema),
  looks: opt(z.enum(["place", "name"])),
  sees: opt(ChartSeesSchema),
  across: opt(z.array(z.number().int().min(1))),
  marked: opt(z.array(z.string())),
  labels: opt(z.boolean()),
  read: opt(z.array(z.enum(["whole", "heading"]))),
  crowd: opt(z.strictObject({ at: z.nullable(text) })),
});

/** A sheet whose widths, panes or print set-up a batch changed, as the effect guard checks it (SheetEffect.layout). */
export interface LayoutEffect {
  readonly sheet: SheetKey;
  readonly widths: readonly { readonly col: number; readonly width: number }[];
  /** Rows the batch heightened, in points. */
  readonly heights?: readonly { readonly row: number; readonly height: number }[];
  /** Rows and columns the batch hid, or showed again. */
  readonly hidden?: readonly { readonly axis: "rows" | "cols"; readonly line: number; readonly hidden: boolean }[];
  /** Set when the batch froze or unfroze the panes; null is not frozen. */
  readonly frozen?: { readonly rows: number; readonly cols: number } | null;
  /** Set when the batch changed how the sheet prints. */
  readonly print?: {
    readonly titleRows: { readonly first: number; readonly last: number } | null;
    /** Absent where an effect was declared before columns could repeat: none. */
    readonly titleCols?: { readonly first: number; readonly last: number } | null;
    readonly fitWidth: boolean;
    readonly landscape: boolean;
    /** Absent where an effect was declared before a batch could set them: not compared. */
    readonly page?: PageSettings;
  };
}
/** A note a batch wrote, at its cell, with its text after the batch; null: deleted. */
export interface NoteEffect {
  readonly sheet: SheetKey;
  readonly row: number;
  readonly col: number;
  readonly text: string | null;
}
const line = z.number().int().min(1);
export const LayoutEffectSchema: Schema<LayoutEffect> = z.strictObject({
  sheet: SheetKeySchema,
  widths: z.array(z.strictObject({ col: line, width: z.number().min(0) })),
  heights: opt(z.array(z.strictObject({ row: line, height: z.number().min(0) }))),
  hidden: opt(z.array(z.strictObject({ axis: z.enum(["rows", "cols"]), line, hidden: z.boolean() }))),
  frozen: opt(
    z.nullable(z.strictObject({ rows: z.number().int().min(0), cols: z.number().int().min(0) })),
  ),
  print: opt(
    z.strictObject({
      titleRows: z.nullable(z.strictObject({ first: line, last: line })),
      titleCols: opt(z.nullable(z.strictObject({ first: line, last: line }))),
      fitWidth: z.boolean(),
      landscape: z.boolean(),
      page: opt(PageSettingsSchema),
    }),
  ),
});
export const NoteEffectSchema: Schema<NoteEffect> = z.strictObject({
  sheet: SheetKeySchema,
  row: line,
  col: line,
  text: z.nullable(text),
});
