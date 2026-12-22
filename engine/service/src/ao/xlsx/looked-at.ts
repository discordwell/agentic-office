// Which of the figures a save moved a reader looks at: those at the end of what follows from the change, a total, an
// answer, another sheet's summary, that no other moved figure is worked out from; then the ones they are worked out
// from, nearest first. A share of a total and a check on it read the total and leave it the figure looked at.
import { graphOf } from "../../core/regions/index.ts";
import { placeOf } from "../../core/sheet-ops/context.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { RangeAt, SheetKey } from "@agentic-office/types";

/** Characters of a label shown; a longer one is cut. */
const LABEL = 40;
/** Formulas of their own that are held against what reads them; past this many the rest count as read. */
const LONE = 500;
/** Steps back from the end looked for figures with a label. */
const LEVELS = 40;

/** A formula cell of the saved file whose value the save moved. */
export interface Moved {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  /** Its sheet is one the save wrote cells on. */
  readonly own: boolean;
  /** How far it moved, against what it was. */
  readonly by: number;
}

const textIn = (c: CellModel | undefined): string | null =>
  c?.cached?.kind === "text" && c.cached.s.trim() !== "" ? c.cached.s.trim() : null;

/** The words that say what the cell is: its row's, its column's header, or those right above it; null for none. */
function labelOf(model: WorkbookModel, { sheet, cell }: Moved): string | null {
  const { label, header } = placeOf(model, cell.at);
  return label ?? header ?? textIn(sheet.cells.get(cell.at.row - 1, cell.at.col));
}

/** ` ("Total")` for a cell's label, "" for none or one that is the cell's own words. */
export function labelSaid(model: WorkbookModel, m: Moved): string {
  const label = labelOf(model, m);
  if (label === null || label === textIn(m.cell)) return "";
  return ` ("${label.length > LABEL ? `${label.slice(0, LABEL - 1)}…` : label}")`;
}

/** Whether no cell beside it holds the same formula. */
function alone({ sheet, cell }: Moved): boolean {
  const { row, col } = cell.at;
  const same = (r: number, c: number): boolean =>
    sheet.cells.get(r, c)?.formula?.relative === cell.formula?.relative;
  return !same(row - 1, col) && !same(row + 1, col) && !same(row, col - 1) && !same(row, col + 1);
}

const several = (r: RangeAt): boolean => r.top < r.bottom || r.left < r.right;
const overlap = (a: RangeAt, b: RangeAt): boolean =>
  a.sheet === b.sheet && a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
const keyOf = ({ cell: { at } }: Moved): string => `${String(at.sheet)}!${at.row},${at.col}`;

/** The place in a column of its first cell on `row` or under it. */
function placeFrom(cells: readonly Moved[], row: number): number {
  let [low, high] = [0, cells.length];
  while (low < high) {
    const mid = (low + high) >> 1;
    if ((cells[mid]?.cell.at.row ?? 0) < row) low = mid + 1;
    else high = mid;
  }
  return low;
}

/** The moved cells by sheet and column, each column's from the top. */
class Columns<M extends Moved> {
  readonly #by = new Map<SheetKey, Map<number, M[]>>();

  constructor(moved: readonly M[]) {
    for (const m of moved.toSorted((a, b) => a.cell.at.row - b.cell.at.row)) {
      const { sheet, col } = m.cell.at;
      const cols = this.#by.get(sheet) ?? new Map<number, M[]>();
      const cells = cols.get(col) ?? [];
      cells.push(m);
      this.#by.set(sheet, cols.set(col, cells));
    }
  }

  /** The moved cells that any of `ranges` holds: each range counts at its first cell and off after its last. */
  held(ranges: Iterable<RangeAt>): Set<M> {
    const steps = new Map<readonly M[], number[]>();
    for (const r of ranges)
      for (const [col, cells] of this.#by.get(r.sheet) ?? []) {
        if (col < r.left || col > r.right) continue;
        const own = steps.get(cells) ?? [];
        steps.set(cells, own);
        const [from, to] = [placeFrom(cells, r.top), placeFrom(cells, r.bottom + 1)];
        own[from] = (own[from] ?? 0) + 1;
        own[to] = (own[to] ?? 0) - 1;
      }
    const out = new Set<M>();
    for (const [cells, own] of steps) {
      let open = 0;
      cells.forEach((m, k) => {
        open += own[k] ?? 0;
        if (open > 0) out.add(m);
      });
    }
    return out;
  }
}

/** The `most` moved figures to name, the ones a reader looks at first. */
export function lookedAtFirst<M extends Moved>(model: WorkbookModel, moved: readonly M[], most: number): M[] {
  const graph = graphOf(model);
  const columns = new Columns(moved);
  const byKey = new Map(moved.map((m) => [keyOf(m), m] as const));
  const reads = (m: Moved): readonly RangeAt[] => graph.precedents(m.cell.at);
  const read = columns.held(moved.flatMap(reads));

  // A total's shares read the total and what it adds up: they are worked out beside it, not from it alone.
  const besideOnly = (m: Moved): boolean => {
    const { sheet, row, col } = m.cell.at;
    return graph.dependents({ sheet, top: row, bottom: row, left: col, right: col }).every((at) => {
      const reader = byKey.get(`${String(at.sheet)}!${at.row},${at.col}`);
      return reader === undefined || reads(reader).some((r) => reads(m).some((own) => overlap(r, own)));
    });
  };
  const lone = moved.filter(alone);
  const ofItsOwn = new Set<Moved>(lone);
  const totals = lone.filter((m) => read.has(m)).slice(0, LONE).filter(besideOnly);

  const orders = new Map<Moved, readonly number[]>();
  const order = (m: M): readonly number[] => {
    const known = orders.get(m);
    if (known !== undefined) return known;
    const labelled = m.sheet.state === "visible" && labelOf(model, m) !== null;
    const form = ofItsOwn.has(m) ? 0 : reads(m).some(several) ? 1 : 2;
    const is = [Number(!labelled), form, Number(read.has(m)), Number(m.own), -m.by];
    orders.set(m, is);
    return is;
  };
  const sooner = (a: M, b: M): number => {
    const [x, y] = [order(a), order(b)];
    const k = x.findIndex((n, i) => n !== y[i]);
    return k < 0 ? 0 : (x[k] ?? 0) - (y[k] ?? 0);
  };

  const named = new Set<M>();
  let level = [...moved.filter((m) => !read.has(m)), ...totals].toSorted(sooner);
  let shown = 0;
  for (let k = 0; k < LEVELS && level.length > 0 && shown < most; k++) {
    for (const m of level) named.add(m);
    shown += level.filter((m) => order(m)[0] === 0).length;
    level = [...columns.held(level.flatMap(reads))].filter((m) => !named.has(m)).toSorted(sooner);
  }
  // Cells in a circle are read by one another, and no end leads to them.
  const rest = named.size < most ? moved.filter((m) => !named.has(m)).toSorted(sooner) : [];
  return [...named, ...rest].toSorted((a, b) => (order(a)[0] ?? 0) - (order(b)[0] ?? 0)).slice(0, most);
}
