// What a workbook receipt notes beside its changes: a repair with one right answer, an address that moved since
// base, a range an inserted row did not widen, a dropped calculation chain, a range a structured reference names, a
// rule a fill carried, a value its cell's validation does not take, text Excel cuts off, and a typed value among
// formulas; each with its line as the receipt prints it.
import { z } from "zod";
import { CorrectedCallSchema, type CorrectedCall, type Schema } from "@agentic-office/tools";
import type { DraftRev } from "@agentic-office/types";
import { DraftRevSchema } from "../schemas.ts";

export type SheetReceiptNote =
  | {
      readonly note: "address_normalized" | "sheet_quoted" | "function_case" | "field_alias";
      readonly field: string;
      readonly from: string;
      readonly to: string;
    }
  | { readonly note: "sheet_defaulted"; readonly field: string; readonly to: string }
  /** A write into an inner cell of a merge went to its top-left cell, where expect was checked. */
  | {
      readonly note: "merged_anchor";
      readonly from: string;
      readonly to: string;
      readonly merge: string;
    }
  | {
      readonly note: "number_from_text";
      readonly at: string;
      readonly from: string;
      readonly to: number;
    }
  /** A number typed in a form, as 12.5%, written into a cell whose format was General: the cell takes the form's. */
  | { readonly note: "format_typed"; readonly at: string; readonly format: string }
  /** Cells written in a column added to a table took the look of the table's cells beside them: "Lots!F1:F9", "E1:E9". */
  | { readonly note: "look_beside"; readonly at: string; readonly like: string }
  /** A formula written over a value of General takes the number format of the cells it reads. */
  | { readonly note: "format_taken"; readonly at: string; readonly format: string }
  /** "Lines!D150 in draft 1 is Lines!D151 now". */
  | {
      readonly note: "address_moved";
      readonly sent: string;
      readonly base: DraftRev;
      readonly now: string;
    }
  /** An insert widens ranges only in a region of high confidence: the call that widens the range. */
  | { readonly note: "range_not_widened"; readonly range: string; readonly call: CorrectedCall }
  | { readonly note: "calc_chain_removed" }
  /** Pivot tables whose list changed: they show what it held before, and Excel brings them up to date as it opens the file. */
  | { readonly note: "pivot_older"; readonly pivots: readonly { readonly name: string; readonly sheet: string; readonly counts: string }[] }
  /** A range that is exactly a table's data, or its columns' data rows, and the structured reference that names it. */
  | {
      readonly note: "table_reference";
      /** The first cell whose formula reads it, and how many in the batch do. */
      readonly at: string;
      readonly cells: number;
      readonly range: string;
      readonly use: string;
    }
  /**
   * A conditional format or a validation a fill carried to the cells it filled, or a format moved; or filter buttons,
   * or cells merged or parted. `from` "": a new drop-down list, or new merged cells. `test`: a conditional format's formula as the new ranges' first cell holds it,
   * where that cell is another than before.
   */
  | {
      readonly note: "rule_extended";
      readonly what: "conditional" | "validation" | "filter" | "merge";
      readonly from: string;
      readonly to: string;
      readonly test?: string | undefined;
      /** Filter buttons taken off: the rows their criteria hid, "3 to 4, 6", which show again. */
      readonly shows?: string | undefined;
    }
  /** Headings of a table typed over, which name its columns, and the formula cells that named them, spelled anew. */
  | {
      readonly note: "heading_renamed";
      readonly table: string;
      readonly columns: readonly { readonly at: string; readonly from: string; readonly to: string }[];
      readonly formulas: number;
      /** The first of those formula cells. */
      readonly first?: string | undefined;
    }
  /** A table's last row, which totals the rows above it, made its totals row: "Store row 6". */
  | { readonly note: "totals_row"; readonly table: string; readonly at: string }
  /** A merge undone, as a write gave a cell of it past its first a value of its own. */
  | { readonly note: "merge_undone"; readonly merge: string }
  /** A constant written where the cell's data validation does not take it; the write stands. */
  | {
      readonly note: "outside_validation";
      /** The first such cell, its value as sent, and how many in the batch break the same validation. */
      readonly at: string;
      readonly sent: string;
      readonly cells: number;
      /** The validation's cells, "Budget!A23:A37", and its rule as a read shows it. */
      readonly range: string;
      readonly rule: string;
    }
  /** Text a written cell or its merged block will not show whole in Excel, as it does not wrap. */
  | {
      readonly note: "text_cut";
      /** "Commentary!A5", and the cells it shows in: "A5:J5", or its own cell. */
      readonly at: string;
      readonly within: string;
      /** About how many of its characters show. */
      readonly shows: number;
      readonly of: number;
    }
  /** A constant written over a formula, or among formulas of one pattern; the write stands. */
  | {
      readonly note: "typed_among_formulas";
      /** The first such cell, and how many in the batch. */
      readonly at: string;
      readonly cells: number;
      /** The formula it held; null when it held none. */
      readonly held: string | null;
      /** The neighbours of one pattern, "F119 and F121", and the nearer one's formula; null when none. */
      readonly beside: { readonly cells: string; readonly formula: string } | null;
    };

export const SheetReceiptNoteSchema: Schema<SheetReceiptNote> = z.union([
  z.strictObject({
    note: z.enum(["address_normalized", "sheet_quoted", "function_case", "field_alias"]),
    field: z.string(),
    from: z.string(),
    to: z.string(),
  }),
  z.strictObject({ note: z.literal("sheet_defaulted"), field: z.string(), to: z.string() }),
  z.strictObject({
    note: z.literal("merged_anchor"),
    from: z.string(),
    to: z.string(),
    merge: z.string(),
  }),
  z.strictObject({
    note: z.literal("number_from_text"),
    at: z.string(),
    from: z.string(),
    to: z.number(),
  }),
  z.strictObject({ note: z.literal("format_typed"), at: z.string(), format: z.string() }),
  z.strictObject({ note: z.literal("look_beside"), at: z.string(), like: z.string() }),
  z.strictObject({ note: z.literal("format_taken"), at: z.string(), format: z.string() }),
  z.strictObject({
    note: z.literal("address_moved"),
    sent: z.string(),
    base: DraftRevSchema,
    now: z.string(),
  }),
  z.strictObject({
    note: z.literal("range_not_widened"),
    range: z.string(),
    call: CorrectedCallSchema,
  }),
  z.strictObject({ note: z.literal("calc_chain_removed") }),
  z.strictObject({
    note: z.literal("pivot_older"),
    pivots: z.array(z.strictObject({ name: z.string(), sheet: z.string(), counts: z.string() })),
  }),
  z.strictObject({
    note: z.literal("table_reference"),
    at: z.string(),
    cells: z.number().int().positive(),
    range: z.string(),
    use: z.string(),
  }),
  z.strictObject({
    note: z.literal("rule_extended"),
    what: z.enum(["conditional", "validation", "filter", "merge"]),
    from: z.string(),
    to: z.string(),
    test: z.string().optional(),
    shows: z.string().optional(),
  }),
  z.strictObject({
    note: z.literal("heading_renamed"),
    table: z.string(),
    columns: z.array(z.strictObject({ at: z.string(), from: z.string(), to: z.string() })),
    formulas: z.number().int().min(0),
    first: z.string().optional(),
  }),
  z.strictObject({ note: z.literal("totals_row"), table: z.string(), at: z.string() }),
  z.strictObject({ note: z.literal("merge_undone"), merge: z.string() }),
  z.strictObject({
    note: z.literal("outside_validation"),
    at: z.string(),
    sent: z.string(),
    cells: z.number().int().positive(),
    range: z.string(),
    rule: z.string(),
  }),
  z.strictObject({
    note: z.literal("text_cut"),
    at: z.string(),
    within: z.string(),
    shows: z.number().int().min(0),
    of: z.number().int().positive(),
  }),
  z.strictObject({
    note: z.literal("typed_among_formulas"),
    at: z.string(),
    cells: z.number().int().positive(),
    held: z.nullable(z.string()),
    beside: z.nullable(z.strictObject({ cells: z.string(), formula: z.string() })),
  }),
]);

const more = (at: string, cells: number, one: string, many: string): string =>
  cells === 1 ? `${at} ${one}` : `${at} and ${cells - 1} more cells ${many}`;

/** A typed value over a formula, or among formulas of one pattern: what the cell held and what is beside it. */
function typedText(n: Extract<SheetReceiptNote, { note: "typed_among_formulas" }>): string {
  const held = n.held === null ? "" : ` in place of ${n.held}`;
  const beside =
    n.beside === null
      ? ""
      : `, where ${n.beside.cells} hold formulas of one pattern (${n.beside.formula})`;
  return `note: ${more(n.at, n.cells, "holds", "hold")} a typed value${held}${beside}`;
}

/** At most this many of a table's new names are said. */
const NAMES = 4;

/** `table Berths: its column "Column1" is now "Phone", and 3 formulas from Sums!B2 on name it so`. */
export function headingsText(n: Extract<SheetReceiptNote, { note: "heading_renamed" }>): string {
  const names = n.columns.slice(0, NAMES).map((c) => `"${c.from}" is now "${c.to}"`);
  const rest = n.columns.length - names.length;
  const what = `table ${n.table}: ${n.columns.length === 1 ? "its column" : "column"} ${names.join(", ")}${rest > 0 ? ` and ${rest} more` : ""}`;
  if (n.first === undefined) return what;
  const them = n.columns.length === 1 ? "it" : "them";
  const read = n.formulas === 1 ? `the formula in ${n.first} names` : `${n.formulas} formulas from ${n.first} on name`;
  return `${what}, and ${read} ${them} so`;
}

/** `Sums!A1:D1 is one merged cell`, or `the merged cells Sums!A1:D1 are parted`. */
export const mergeText = (n: { readonly from: string; readonly to: string }): string =>
  n.to === ""
    ? `the merged cells ${n.from} are parted, and what they held stays in the first`
    : `${n.to} is one merged cell${n.from === "" ? "" : `, in place of ${n.from}`}`;

/** "Store row 6 is the totals row of table Harvest now, which formulas over the table's columns leave out". */
export const totalsText = (n: Extract<SheetReceiptNote, { note: "totals_row" }>): string =>
  `${n.at} is the totals row of table ${n.table} now, which formulas over the table's columns leave out`;

/** The pivot tables that show what their list held before a write, and when that ends. */
export function pivotsText(pivots: Extract<SheetReceiptNote, { note: "pivot_older" }>["pivots"]): string {
  const [first] = pivots;
  const each = pivots.map((p) => `"${p.name}" on ${p.sheet}`);
  const who = each.length < 2 ? `the pivot table ${each.join("")}` : `the pivot tables ${each.slice(0, -1).join(", ")} and ${each.at(-1) ?? ""}`;
  const one = each.length < 2;
  return `${who} ${one ? "counts" : "count"} rows that changed, ${[...new Set(pivots.map((p) => p.counts))].join(" and ") || (first?.counts ?? "")}: ${one ? "it shows" : "they show"} the figures from before until Excel opens the file, which brings ${one ? "it" : "them"} up to date`;
}

export function sheetNoteText(n: SheetReceiptNote): string {
  switch (n.note) {
    case "address_normalized":
    case "sheet_quoted":
    case "function_case":
    case "field_alias":
      return `note: ${n.field} "${n.from}" was read as "${n.to}" (${n.note.replaceAll("_", " ")})`;
    case "sheet_defaulted":
      return `note: no sheet was named, so ${n.field} went to the only worksheet, "${n.to}"`;
    case "merged_anchor":
      return `note: ${n.from} is inside the merged range ${n.merge}; the write went to ${n.to}`;
    case "number_from_text":
      return `note: ${n.at} "${n.from}" was written as the number ${n.to}`;
    case "format_typed":
      return `note: ${n.at} takes the number format ${n.format}, the form its number was typed in`;
    case "look_beside":
      return `note: ${n.at} took the look of ${n.like} beside it`;
    case "format_taken":
      return `note: ${n.at} takes the number format ${n.format} of the cells its formula reads`;
    case "address_moved":
      return `note: ${n.sent} in draft ${n.base} is ${n.now} now`;
    case "range_not_widened":
      return `note: ${n.range} was not grown to the new rows; to grow it, send ${n.call.tool} ${JSON.stringify(n.call.input)}`;
    case "calc_chain_removed":
      return "note: the calculation chain was removed; Excel rebuilds it when it opens the file";
    case "pivot_older":
      return `note: ${pivotsText(n.pivots)}`;
    case "table_reference": {
      const who = n.cells === 1 ? `${n.at} reads` : `${n.at} and ${n.cells - 1} more read`;
      return `note: ${who} ${n.range}, which leaves out a row added to the table; write ${n.use} in its place to count it`;
    }
    case "rule_extended":
      if (n.what === "merge") return `note: ${mergeText(n)}`;
      return n.what === "filter"
        ? n.to === ""
          ? `note: the filter buttons on ${n.from} are taken off`
          : `note: ${n.from === "" ? `${n.to} has filter buttons` : `the filter buttons on ${n.from} now cover ${n.to}`}`
        : n.from === ""
          ? `note: a new drop-down list covers ${n.to}`
          : `note: the ${n.what === "conditional" ? "conditional format" : "validation"} on ${n.from} now covers ${n.to}, as the fill copies it`;
    case "heading_renamed":
      return `note: ${headingsText(n)}`;
    case "totals_row":
      return `note: ${totalsText(n)}`;
    case "merge_undone":
      return `note: the merge ${n.merge} is undone, as its cells hold values of their own now`;
    case "outside_validation":
      return `note: ${more(`${n.at} "${n.sent}"`, n.cells, "is", "are")} outside the validation on ${n.range} (${n.rule})`;
    case "text_cut":
      return `note: ${n.at} shows about ${n.shows} of its ${n.of} characters in ${n.within} in Excel, as it does not wrap; the rest is cut off`;
    case "typed_among_formulas":
      return typedText(n);
  }
}
