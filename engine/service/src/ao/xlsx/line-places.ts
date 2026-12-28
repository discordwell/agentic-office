// Which line of a sheet's file shows a cell, and the words of a row's own line, for who asks for a few of them: laying out
// the whole sheet writes every line of it.
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { withSheets, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { blocksOf, type Block } from "./blocks.ts";
import { cutRound, LONG, type Cut } from "./long-sheet.ts";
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

  /** The whole sheet is looked at as it is. */
  readonly expect = (): void => undefined;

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

/** What tells which line shows a cell, and the words of a row's line. */
export interface Places extends Pick<LinePlaces, "showing" | "row"> {
  /** Says beforehand which rows are asked for, so that one look at the sheet does for all of them. */
  readonly expect: (rows: readonly number[]) => void;
}

/** The places of a long sheet, each found in what is round its row (long-sheet.ts). */
export class LongPlaces implements Places {
  readonly #model: WorkbookModel;
  readonly #sheet: SheetModel;
  readonly #sizes: { readonly head: number; readonly round: number } | undefined;
  readonly #known: { readonly cut: Cut; readonly places: LinePlaces }[] = [];
  #whole: LinePlaces | null = null;

  constructor(model: WorkbookModel, sheet: SheetModel, sizes?: { readonly head: number; readonly round: number }) {
    [this.#model, this.#sheet, this.#sizes] = [model, sheet, sizes];
  }

  expect(rows: readonly number[]): void {
    if (rows.length > 1 && this.#whole === null) this.#cut(rows);
  }

  #cut(rows: readonly number[]): { readonly cut: Cut; readonly places: LinePlaces } | null {
    const cut = cutRound(this.#sheet, rows, this.#sizes);
    if (cut.length * 2 > this.#sheet.cells.rowNumbers().length && rows.length > 1) {
      this.#whole = new LinePlaces(this.#model, this.#sheet);
      return null;
    }
    // What looks a sheet up in its book finds the short one there.
    const model = withSheets(this.#model, this.#model.sheets.map((s) => (s === this.#sheet ? cut.sheet : s)));
    const made = { cut, places: new LinePlaces(model, cut.sheet) };
    this.#known.push(made);
    return made;
  }

  #round(row: number): { readonly cut: Cut; readonly places: LinePlaces; readonly at: number } | null {
    for (const k of this.#known) {
      const at = k.cut.at(row);
      if (at !== null && k.cut.at(row - 1) === at - 1 && k.cut.at(row + 1) === at + 1) return { ...k, at };
    }
    const made = this.#cut([row]);
    return made === null ? null : { ...made, at: made.cut.at(row) ?? row };
  }

  showing(row: number, col: number): string {
    const round = this.#whole === null ? this.#round(row) : null;
    if (round === null) return (this.#whole ?? new LinePlaces(this.#model, this.#sheet)).showing(row, col);
    const { cut, places, at } = round;
    const said = parseA1(places.showing(at, col));
    if (!said.ok) return cellKey(row, col);
    const { range } = said;
    return formatA1({ ...range, top: cut.from(range.top), bottom: cut.from(range.bottom) }, null);
  }

  row(row: number): ReturnType<LinePlaces["row"]> {
    const round = this.#whole === null ? this.#round(row) : null;
    if (round === null) return (this.#whole ?? new LinePlaces(this.#model, this.#sheet)).row(row);
    const { cut, places, at } = round;
    const line = places.row(at);
    const cells = line === null ? null : parseA1(line.cells);
    if (line === null || cells?.ok !== true) return null;
    return { text: line.text.replace(/^\d+/u, String(row)), cells: formatA1({ ...cells.range, top: cut.from(cells.range.top), bottom: cut.from(cells.range.bottom) }, null) };
  }
}

const known = new WeakMap<SheetModel, Places>();
/** The lines of a sheet, found once for as long as it is held. */
export function linePlaces(model: WorkbookModel, sheet: SheetModel): Places {
  const made = known.get(sheet) ?? (sheet.cells.rowNumbers().length > LONG ? new LongPlaces(model, sheet) : new LinePlaces(model, sheet));
  known.set(sheet, made);
  return made;
}
