// The receipt's line on what a save wrote off a drop-down's choices. A thing the work gave a new name in every row is
// not among them: its drop-down is to take that name, which a line of its own asks for (stale/rules.ts), where this one
// would ask for the old word back.
import type { SheetApplied } from "@agentic-office/contracts";
import { parseA1, type Area, type CellAt } from "@agentic-office/types";
import { shownText, takes, validationAt, valueOf } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { NewName } from "../stale/index.ts";

type Off = Extract<SheetApplied["notes"][number], { note: "outside_validation" }>;

/** What a call wrote, and the saved workbook. */
export interface Wrote {
  readonly after: WorkbookModel;
  readonly cells: SheetApplied["cells"];
  /** New names of things their drop-downs do not offer yet, by their columns. */
  readonly names: readonly NewName[];
}

/** Whether the cell holds a value its validation is known not to take. */
function isOff(after: WorkbookModel, sheet: SheetModel, { row, col }: Place): boolean {
  const v = validationAt(sheet, row, col);
  const c = sheet.cells.get(row, col);
  const value = c === undefined ? null : valueOf(c);
  return v !== null && value !== null && value.kind !== "error" && takes(after, sheet, v, value) === false;
}
type Place = Pick<CellAt, "row" | "col">;
const within = (a: Area, { row, col }: Place): boolean => row >= a.top && row <= a.bottom && col >= a.left && col <= a.right;

/** The cell of an address of the saved workbook; null where it has none there. */
function cellOf(after: WorkbookModel, a1: string): { readonly sheet: SheetModel; readonly at: Place } | null {
  const p = parseA1(a1);
  const sheet = p.ok ? after.sheets.find((s) => s.name === p.sheet) : undefined;
  return !p.ok || sheet === undefined ? null : { sheet, at: { row: p.range.top, col: p.range.left } };
}

/**
 * The cells a call wrote on the list of `n` that are off it in the saved workbook too, but for those that hold a new
 * name: a list given that choice, or a cell its range reads written, in the same save is checked as the save leaves it.
 * null where none of its cells is found there, as a later call moved them.
 */
function stillOff(n: Off, { after, cells, names }: Wrote): { readonly at: string; readonly sent: string }[] | null {
  const areas = n.range.split(" ").flatMap((a) => {
    const p = parseA1(a);
    return p.ok ? [p] : [];
  });
  const on = cells.flatMap(({ at }) => {
    const c = cellOf(after, at);
    return c !== null && areas.some((p) => p.sheet === c.sheet.name && within(p.range, c.at)) ? [{ ...c, a1: at }] : [];
  });
  if (on.length === 0) return null;
  return on.flatMap(({ a1, sheet, at }) => {
    if (!isOff(after, sheet, at)) return [];
    const cell = sheet.cells.get(at.row, at.col);
    const sent = a1 === n.at || cell === undefined ? n.sent : shownText(cell, after).shown;
    const isNew = names.some((x) => x.line.sheet === sheet.key && within(x.line, at) && x.word.toLowerCase() === sent.toLowerCase());
    return isNew ? [] : [{ at: a1, sent }];
  });
}

export function offLine(n: Off, x: Wrote): string | null {
  const off = stillOff(n, x);
  const [first, cells] = off === null ? [n, n.cells] : [off[0], off.length];
  if (first === undefined) return null;
  const more = cells > 1 ? `, and ${cells - 1} more cells` : "";
  return `${first.at} took ${first.sent}, which is not one of its list's choices (${n.rule}${more}): write one of them`;
}
