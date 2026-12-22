// What a save's receipt says of the header and the formula an insert line gives its new column: the cells they went to
// and the formula as saved, and, where the formula names the new column by the letter another column had, that it reads
// the new one (core/refs/column-formula.ts) and the line to write for the other.
import { shownFormula } from "../../core/formula/index.ts";
import { columnBlock, ownRefs } from "../../core/refs/index.ts";
import type { CellModel, Region, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1 } from "@agentic-office/types";
import { anchored, mapped, origin } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";
import { lineOp } from "./line-ops.ts";
import { linesMoved } from "./lines-moved.ts";
import { newLineFormula } from "./new-formula.ts";
import { cellKey } from "./sheet.ts";

type Insert = Extract<SheetEdit, { kind: "insert" }>;

/** The workbook before the save and after it, whose name of each sheet `named` gives, and the edits the save wrote. */
export interface Written {
  readonly before: WorkbookModel;
  readonly after: WorkbookModel;
  readonly edits: readonly SheetEdit[];
  readonly named: (sheet: string) => string;
}

interface Put {
  /** The block of rows whose header row and data rows took them, as laid out. */
  readonly block: Region;
  /** The new column's header cell, "D1", when it holds the header the line gives. */
  readonly header: string | null;
  /** The cells that hold the formula, "D2:D6", and what the first of them holds. */
  readonly filled: { readonly at: string; readonly formula: string } | null;
}

const rowsOf = ({ data }: Region): number[] =>
  Array.from({ length: Math.max(0, data.last - data.first + 1) }, (_, k) => data.first + k);

/** Where the save put the header and the formula of insert `e`; null for one that gives neither, or on no block. */
function putOf(x: Written, e: Insert): Put | null {
  if (e.axis !== "cols" || (e.header === null && e.formula === null)) return null;
  const sheet = x.before.sheets.find((s) => s.name === e.sheet);
  const now = x.after.sheets.find((s) => s.name === x.named(e.sheet));
  const moves = linesMoved(x.edits, e.sheet);
  const op = sheet === undefined ? null : lineOp(x.before, sheet, e, moves);
  if (sheet === undefined || now === undefined || op?.op !== "insert") return null;
  const block = columnBlock(x.before, sheet, op);
  if (block === null) return null;
  const left = anchored(e.after, "cols", moves) + 1;
  const right = left + e.count - 1;
  const cell = (row: number): CellModel | undefined => now.cells.get(row, left);
  const head = block.headerRow === null ? null : mapped(block.headerRow, "rows", moves);
  const top = cell(head ?? 0)?.input;
  const header = head !== null && top?.kind === "text" && top.s === e.header;
  // A cell of the new column with a line of its own holds what that line gives.
  const own = new Set(x.edits.flatMap((o) => (o.kind === "set" && o.sheet === e.sheet && o.under?.axis === "cols" ? [o.at] : [])));
  const rows = rowsOf(block).filter((row) => !own.has(cellKey(row, e.after + 1)));
  const kept = rows.flatMap((row) => mapped(row, "rows", moves) ?? []);
  let [first, last] = [kept[0], kept.at(-1)];
  // The rows the save put in at either end are filled too.
  const added = (row: number): boolean => origin(row, "rows", moves) === null && cell(row)?.formula != null;
  while (first !== undefined && added(first - 1)) first--;
  while (last !== undefined && added(last + 1)) last++;
  const formula = first === undefined ? null : cell(first)?.formula;
  return {
    block,
    header: header ? formatA1({ top: head, bottom: head, left, right }, null) : null,
    filled:
      e.formula === null || first === undefined || last === undefined || formula == null
        ? null
        : { at: formatA1({ top: first, bottom: last, left, right }, null), formula: `=${shownFormula(formula.stored)}` },
  };
}

/** After the words that a column went in: the cell its header went to and those its formula fills, as saved. */
export function columnPut(x: Written, e: SheetEdit): string {
  const put = e.kind === "insert" ? putOf(x, e) : null;
  if (e.kind !== "insert" || put === null) return "";
  const { header, filled } = put;
  const parts = [
    ...(header === null ? [] : [`${header} → ${e.header}`]),
    ...(filled === null ? [] : [`${filled.at} filled with ${filled.formula}`]),
  ];
  return parts.length === 0 ? "" : `: ${parts.join(", ")}`;
}

/** The receipt's line for each new column's formula that reads the new column by a letter another column had. */
export function ownLetters(x: Written): string[] {
  return x.edits.flatMap((e) => {
    const put = e.kind === "insert" && e.formula !== null ? putOf(x, e) : null;
    if (e.kind !== "insert" || e.formula === null || put === null || put.filled === null) return [];
    const { block, filled } = put;
    if (ownRefs(e.formula, e.sheet, { before: e.after + 1, count: e.count }, block).size === 0) return [];
    const at = cellKey(block.data.first, e.after + 1);
    const cell = {
      kind: "set",
      sheet: e.sheet,
      at,
      value: e.formula,
      expect: null,
      departure: false,
      from: e.from,
      under: { axis: "cols", after: e.after },
    } as const;
    const read = newLineFormula(x.before, x.edits, cell, filled.at);
    return read?.kind === "written" ? read.said : [];
  });
}
