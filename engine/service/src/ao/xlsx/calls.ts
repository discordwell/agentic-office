// A save's calls: each edit as an item of one of the workbook tools' input lists, and the items gathered into
// calls under the tools' limit of cells a call.
import type { ChartLookIn, SheetKey, SheetOp } from "@agentic-office/types";
import { formulaReads } from "./waiting.ts";
import type { SheetEdit } from "./edits.ts";

export type Tool =
  | "sheet.set"
  | "sheet.fill"
  | "sheet.insert"
  | "sheet.delete"
  | "sheet.format"
  | "sheet.tabs"
  | "sheet.chart";

export interface Item {
  readonly edit: SheetEdit;
  /** The input's list it goes in, or "view" for freeze and print. */
  readonly field: string;
  readonly wire: Readonly<Record<string, unknown>>;
  readonly cells: number;
  /** An insert's or a delete's op in the core's terms, which a batch call sends. */
  readonly op?: SheetOp;
  /**
   * A rule's op, by its sheet's key: made once the batches before have made the sheets the save adds (sheetKey).
   */
  readonly keyed?: (key: SheetKey) => SheetOp;
  /** A chart line's legend and labels, which sheet.chart's wire lacks: laid on the op the item parses to. */
  readonly look?: ChartLookIn;
}

/** Each chart op with its item's legend and labels; a call's items parse to its ops one for one. */
export const withLooks = (ops: readonly SheetOp[], items: readonly Item[]): SheetOp[] =>
  ops.map((op, k) => {
    const look = items[k]?.look;
    return look === undefined || (op.op !== "add_chart" && op.op !== "edit_chart")
      ? op
      : { ...op, ...look };
  });

/** "batch": one sheet's inserts and deletes as one batch of core ops, all at the folder's draft (one recalculation). */
export interface Call {
  readonly tool: Tool | "batch";
  readonly sheet: string | null;
  readonly items: readonly Item[];
}

/** The most cells one call writes, under the tools' 5,000. */
export const CELLS = 4_000;

export const item = (
  edit: SheetEdit,
  field: string,
  wire: Record<string, unknown>,
  cells = 1,
): Item => ({ edit, field, wire, cells });

/** The addresses an item's line names: its cell or range, the cell its look is like, the cells its chart draws. */
export function addressesOf(i: Item): string[] {
  const w = i.wire;
  const series = Array.isArray(w["series"]) ? (w["series"] as readonly Record<string, unknown>[]) : [];
  const all = [w["at"], w["range"], w["like"], w["categories"], ...series.flatMap((s) => [s["values"], s["name"]])];
  return all.filter((x): x is string => typeof x === "string");
}

/**
 * Whether the item's formula, the cell whose look its look is like, or a range its chart draws is of sheet `name`, by
 * any case: a refusal of a sheet the book lacks names it.
 */
export function readsSheet(i: Item, name: string): boolean {
  const f = i.wire["value"] ?? i.wire["formula"];
  return (
    (typeof f === "string" && f.startsWith("=") && formulaReads(f, name)) ||
    addressesOf(i).some((a) => formulaReads(a, name))
  );
}

/** Items in calls of at most `most` cells, or `count` items. */
export function chunks(
  tool: Tool,
  sheet: string,
  items: readonly Item[],
  most: number,
  count: number = Number.MAX_SAFE_INTEGER,
): Call[] {
  const out: Call[] = [];
  let now: Item[] = [];
  let cells = 0;
  for (const i of items) {
    if (now.length > 0 && (cells + i.cells > most || now.length >= count)) {
      out.push({ tool, sheet, items: now });
      [now, cells] = [[], 0];
    }
    now.push(i);
    cells += i.cells;
  }
  return now.length === 0 ? out : [...out, { tool, sheet, items: now }];
}
