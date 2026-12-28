// Which line of a sheet's file shows a cell, and the words of a row's own line, for who asks for a few of them: laying out
// the whole sheet writes every line of it.
import { formatA1, type Area } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { blocksOf, type Block } from "./blocks.ts";
import { blockRow, cellKey, linedIn, runsOf } from "./sheet.ts";

export class LinePlaces {
  readonly #model: WorkbookModel;
  readonly #sheet: SheetModel;
  readonly #blocks: readonly Block[];
  readonly #lined = new Map<Block, ReadonlySet<string>>();
  readonly #runs = new Map<Block | null, ReadonlyMap<string, Area>>();

  constructor(model: WorkbookModel, sheet: SheetModel) {
    this.#model = model;
    this.#sheet = sheet;
    this.#blocks = blocksOf(sheet, model);
  }

  #blockOf = (row: number): Block | undefined => this.#blocks.find((b) => b.top <= row && row <= b.bottom);

  /** The cells of the line that shows this one: "7:7" for a row of a block, "C5:N5" for a formula along cells, "B7". */
  showing(row: number, col: number): string {
    const b = this.#blockOf(row);
    if (b !== undefined && b.left <= col && col <= b.right) return `${row}:${row}`;
    if (b === undefined)
      for (const a of this.#runsBy(row).values()) if (a.top <= row && row <= a.bottom && a.left <= col && col <= a.right) return formatA1(a, null);
    return cellKey(row, col);
  }

  /** The line of a row of a block and the cells it is about; null for a row that has no line of its own. */
  row(row: number): { readonly text: string; readonly cells: string } | null {
    const b = this.#blockOf(row);
    if (b === undefined) return null;
    const lined = this.#lined.get(b) ?? linedIn(b);
    this.#lined.set(b, lined);
    const text = blockRow(this.#model, this.#sheet, b, lined, row);
    return text === null ? null : { text, cells: formatA1({ top: row, bottom: row, left: b.left, right: b.right }, null) };
  }

  /** The runs among the rows between two blocks that this one stands with. */
  #runsBy(row: number): ReadonlyMap<string, Area> {
    const above = this.#blocks.findLast((b) => b.bottom < row);
    const had = this.#runs.get(above ?? null);
    if (had !== undefined) return had;
    const below = this.#blocks.find((b) => b.top > row);
    const rows = this.#sheet.cells.rowNumbers().filter((r) => r > (above?.bottom ?? 0) && r < (below?.top ?? Infinity));
    const made = runsOf(this.#sheet, new Set(rows), rows, above);
    this.#runs.set(above ?? null, made);
    return made;
  }
}

const known = new WeakMap<SheetModel, LinePlaces>();
/** The lines of a sheet, found once for as long as it is held. */
export function linePlaces(model: WorkbookModel, sheet: SheetModel): LinePlaces {
  const made = known.get(sheet) ?? new LinePlaces(model, sheet);
  known.set(sheet, made);
  return made;
}
