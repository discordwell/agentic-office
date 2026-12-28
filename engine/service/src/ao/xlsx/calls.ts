// A save's calls: each edit as an item of one of the workbook tools' input lists, and the items gathered into
// calls under the tools' limit of cells a call.
import type { ChartLookIn, SetNotes, SheetKey, SheetOp } from "@agentic-office/types";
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
  /** An insert that goes without its values, whose cells go after it. */
  readonly apart?: true;
}

/** Whether the item's cells undo the merges they are in. */
const splits = (i: Item | undefined): boolean =>
  (i?.edit.kind === "set" || i?.edit.kind === "fill") && i.edit.split === true;

/** Whether an item takes a sheet out whatever reads it. */
const breaks = (i: Item | undefined): boolean => i?.edit.kind === "tab" && i.edit.breaks === true;

/** What an item's note says beside its words: the name it is signed with, who writes it and what for, and whether it is a link. */
function signed(i: Item | undefined): Partial<Pick<SetNotes["items"][number], "author" | "link" | "by" | "answer">> {
  if (i?.edit.kind !== "note") return {};
  const { author, link, by, answer } = i.edit;
  return { ...(author === undefined ? {} : { author }), ...(link === undefined ? {} : { link }), ...(by === undefined ? {} : { by }), ...(answer === undefined ? {} : { answer }) };
}

/** Whether a call's items say more than its tool's wire holds: a chart's look, a merge undone, a note's author, a link, a sheet out for good. */
export const saysMore = (items: readonly Item[]): boolean =>
  items.some((i) => i.look !== undefined || splits(i) || breaks(i) || Object.keys(signed(i)).length > 0);

/**
 * A call's ops with what its items say and the wire lacks: each chart op with its legend and labels, as a call's
 * charts parse to its ops one for one, each cell or fill that undoes the merges it is in and each note with its author,
 * as the cells, fills or notes of a call parse to those of its one op.
 */
export const withMore = (ops: readonly SheetOp[], items: readonly Item[]): SheetOp[] =>
  ops.map((op, k) => {
    const split = (j: number): { split?: true } => (splits(items[j]) ? { split: true } : {});
    if (op.op === "set_cells") return { ...op, items: op.items.map((x, j) => ({ ...x, ...split(j) })) };
    if (op.op === "fill") return { ...op, fills: op.fills.map((x, j) => ({ ...x, ...split(j) })) };
    if (op.op === "set_notes") {
      const notes = items.filter((i) => i.field === "notes");
      return { ...op, items: op.items.map((x, j) => ({ ...x, ...signed(notes[j]) })) };
    }
    if (op.op === "delete_sheet") return breaks(items[k]) ? { ...op, breaks: true } : op;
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
