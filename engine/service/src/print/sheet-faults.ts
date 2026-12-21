// The numbers a workbook's drawing shows as ### and the errors it shows, each named by its cell. LibreOffice draws a
// sheet's cells one by one, so a mark's place is told by its neighbours: the cell in whose row and column the texts
// drawn beside and above it belong.
import { shownText } from "../core/regions/shown.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../core/sml/index.ts";
import type { ReadPage, ReadPiece } from "./pages-read.ts";
import { printedCells } from "./sheet-cells.ts";
import type { SheetDrawn } from "./sheet-words.ts";

/** A cell the drawing does not show as the file holds it, and what it shows: "###", "#NAME?", "Err:502". */
export interface Fault {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  readonly mark: string;
}

const HASHES = /^#+$/u;
/** Whether the mark is the ### of a number wider than its column. */
export const isHashes = (mark: string): boolean => HASHES.test(mark);
const ERROR = /^(?:#(?:NAME\?|VALUE!|REF!|DIV\/0!|NUM!|NULL!|N\/A)|Err:\d{3})$/u;

const bare = (text: string): string => text.replace(/\s+/gu, "");
const overlap = (a0: number, a1: number, b0: number, b1: number): boolean =>
  Math.min(a1, b1) - Math.max(a0, b0) > 0.4 * Math.min(a1 - a0, b1 - b0);

/** The texts of a sheet's cells, by row and by column. */
class Texts {
  private readonly rows = new Map<number, Set<string>>();
  private readonly cols = new Map<number, Set<string>>();
  readonly cells: readonly { readonly cell: CellModel; readonly text: string }[];

  constructor(model: WorkbookModel, sheet: SheetModel) {
    this.cells = printedCells(model, sheet).map((cell) => ({ cell, text: bare(shownText(cell, model).shown) }));
    for (const { cell, text } of this.cells) {
      if (text === "") continue;
      for (const [map, n] of [[this.rows, cell.at.row], [this.cols, cell.at.col]] as const) {
        const set = map.get(n) ?? new Set();
        map.set(n, set.add(text));
      }
    }
  }

  /** The cells whose text is not drawn as often as cells hold it: one that shows a mark is among them. */
  undrawn(pages: readonly ReadPage[]): ReadonlySet<CellModel> {
    const left = new Map<string, number>();
    const add = (text: string, n: number): void => void left.set(text, (left.get(text) ?? 0) + n);
    for (const { text } of this.cells) add(text, 1);
    for (const page of pages) for (const p of page.pieces) add(bare(p.text), -1);
    return new Set(this.cells.filter((c) => c.text === "" || (left.get(c.text) ?? 0) > 0).map((c) => c.cell));
  }

  /** How many of the texts drawn beside and above a mark are of the cell's row and column. */
  near(c: CellModel, beside: readonly string[], above: readonly string[]): number {
    const [row, col] = [this.rows.get(c.at.row) ?? new Set<string>(), this.cols.get(c.at.col) ?? new Set<string>()];
    // A text its neighbour cuts off is drawn as far as it shows.
    const cut = (t: string): boolean => t.length > 2 && row.values().some((x) => x.startsWith(t));
    return beside.filter((t) => row.has(t) || cut(t)).length + above.filter((t) => col.has(t)).length;
  }
}

interface Mark {
  readonly piece: ReadPiece;
  readonly page: ReadPage;
}

/** The cell of each mark, of those that could show it: the one its neighbours speak for, the first of equals. */
function placed(marks: readonly Mark[], cells: readonly CellModel[], texts: Texts): [string, CellModel][] {
  const free = new Set(cells);
  return marks.flatMap(({ piece, page }): [string, CellModel][] => {
    const r = piece.rect;
    const others = page.pieces.filter((p) => p !== piece);
    const beside = others.filter((p) => overlap(r.top, r.bottom, p.rect.top, p.rect.bottom)).map((p) => bare(p.text));
    const above = others.filter((p) => overlap(r.x0, r.x1, p.rect.x0, p.rect.x1)).map((p) => bare(p.text));
    let best: CellModel | null = null;
    let most = marks.length === cells.length ? -1 : 0;
    for (const c of free) {
      const n = texts.near(c, beside, above);
      if (n > most) [best, most] = [c, n];
    }
    if (best === null) return [];
    free.delete(best);
    return [[bare(piece.text), best]];
  });
}

const isNumber = (c: CellModel): boolean => (c.cached?.kind ?? c.input.kind) === "number";

function sheetFaults(
  model: WorkbookModel,
  { sheet, pages }: SheetDrawn,
  stored: ReadonlySet<CellModel>,
): Fault[] {
  const marks = (what: RegExp): Mark[] =>
    pages.flatMap((page) =>
      page.pieces.filter((p) => what.test(bare(p.text))).map((piece) => ({ piece, page })),
    );
  const [hashes, errors] = [marks(HASHES), marks(ERROR)];
  if (hashes.length + errors.length === 0) return [];
  const texts = new Texts(model, sheet);
  /** The mark each cell is to show: an error, or ### itself, that the file stores. */
  const own = new Map(texts.cells.map(({ cell, text }) => [cell, ERROR.test(text) || HASHES.test(text) ? text : null]));
  const missing = texts.undrawn(pages);
  const able = (is: (c: CellModel) => boolean): CellModel[] =>
    texts.cells.map((c) => c.cell).filter((c) => own.get(c) !== null || (missing.has(c) && is(c)));
  const drawn = [
    ...placed(hashes, able((c) => isNumber(c) || (c.formula !== null && c.cached === null)), texts),
    ...placed(errors, able((c) => c.formula !== null && !stored.has(c)), texts),
  ];
  return drawn.flatMap(([mark, cell]) => (own.get(cell) === mark ? [] : [{ sheet, cell, mark }]));
}

/** `stored`: the cells drawn from their stored value alone, which show no error but that value. */
export function faultsOf(
  model: WorkbookModel,
  drawn: readonly SheetDrawn[],
  stored: readonly CellModel[],
): Fault[] {
  const kept = new Set(stored);
  return drawn.flatMap((d) => sheetFaults(model, d, kept));
}
