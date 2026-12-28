// Where a list goes on past the empty rows that end its region (core/regions, two in a row): the rows under them that
// fill its columns with the kinds of value it holds, as the months of a log set apart by blank rows, each under a band.
// The sheet's file reads them a row a line, as it reads the rows over them.
import { MAX_COLS } from "@agentic-office/types";
import { gridOf, isFilled, kindOf, kindSeen } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";

/** A list's last row and its last data row: a total may end it. */
export interface ListEnd {
  readonly bottom: number;
  readonly data: number;
}

/** Empty rows between two parts of one list, at most. */
const GAP = 5;
/** Rows of the region's own scan under its end: a full row there is one it saw and ended the region at. */
const SCANNED = 2;
/** Filled rows between two full ones, at most: a part's totals and note, and the next one's title and band. */
const BETWEEN = 4;
/** Full rows under the gap that make them the list's, at least: one alone may be a total or a signature. */
const FULL = 2;

/** What a list's data rows hold: its columns, the kinds of value in each, and how many cells most rows fill. */
interface Typical {
  readonly left: number;
  readonly right: number;
  readonly width: number;
  readonly kinds: ReadonlyMap<number, ReadonlySet<string>>;
}

const cellsOf = (sheet: SheetModel, row: number): CellModel[] => sheet.cells.row(row).filter(isFilled);

function typicalOf(sheet: SheetModel, model: WorkbookModel, first: number, last: number): Typical | null {
  const widths = new Map<number, number>();
  const kinds = new Map<number, Set<string>>();
  const grid = gridOf(sheet, model.styles);
  for (let row = first; row <= last; row++) {
    const { count, cols, codes } = grid.line(row, 1, MAX_COLS);
    if (count < 2) continue;
    widths.set(count, (widths.get(count) ?? 0) + 1);
    for (let k = 0; k < count; k++) {
      const col = cols[k] ?? 0;
      const own = kinds.get(col) ?? new Set();
      if (own.size === 0) kinds.set(col, own);
      own.add(kindSeen(codes[k] ?? 0));
    }
  }
  const most = [...widths].toSorted((a, b) => b[1] - a[1] || b[0] - a[0])[0];
  if (most === undefined) return null;
  const cols = [...kinds.keys()];
  return { left: Math.min(...cols), right: Math.max(...cols), width: most[0], kinds };
}

/** A row that fills at least three in four of the cells most rows do, more than half with a kind its column holds. */
function full(cells: readonly CellModel[], t: Typical, model: WorkbookModel): boolean {
  const known = cells.filter((c) => t.kinds.get(c.at.col)?.has(kindOf(c, model.styles)) === true);
  return cells.length >= 2 && cells.length * 4 >= t.width * 3 && known.length * 2 > cells.length;
}

/**
 * The end of the list whose region has its data in rows `first` to `from.data` and ends at `from.bottom`; `end` is the
 * first row under it that something else holds. `from` where nothing under it goes on.
 */
export function endOf(
  sheet: SheetModel,
  model: WorkbookModel,
  first: number,
  from: ListEnd,
  end: number,
): ListEnd {
  const typical = typicalOf(sheet, model, first, from.data);
  if (typical === null) return from;
  let to = from;
  let [rows, since, prev] = [0, 0, from.bottom];
  for (const row of sheet.cells.rowNumbers()) {
    const cells = row <= from.bottom ? [] : cellsOf(sheet, row);
    if (cells.length === 0) continue;
    const outside = cells.some((c) => c.at.col < typical.left || c.at.col > typical.right);
    if (row >= end || row - prev - 1 > GAP || outside) break;
    if (full(cells, typical, model)) {
      if (row <= from.bottom + SCANNED) break;
      to = { bottom: row, data: row };
      since = 0;
      rows++;
    } else {
      if (rows > 0 && cells.length > 1 && to.bottom === row - 1) to = { ...to, bottom: row };
      if (++since > BETWEEN) break;
    }
    prev = row;
  }
  return rows >= FULL ? to : from;
}
