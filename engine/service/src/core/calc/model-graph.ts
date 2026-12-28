// Which formulas of a workbook read a cell, by the forms of its formulas (formula/forms.ts): a list of a hundred thousand
// rows holds a few forms, and where the cells of a form stand says which of them read a cell. Only what a form alone does
// not say is filed formula by formula (formula/graph.ts).
import { MAX_COLS, MAX_ROWS, type Area, type CellAt, type RangeAt, type SheetKey } from "@agentic-office/types";
import {
  dependencyGraph,
  filedReaders,
  readFormula,
  refsResolver,
  WIDE,
  type DependencyGraph,
  type FormulaForm,
  type FormulaReading,
  type Span,
  type FormulaRef,
  type GraphFormula,
  type GraphInput,
  type GraphName,
} from "../formula/index.ts";
import { later } from "../later.ts";
import { rowOf, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { formulaCells, formulasOf, keyOf as cellKey } from "./cells.ts";
import { sheetNamesOf, tableAt, tableCells } from "./ref-cells.ts";

/** A bound of a range: a row or column of the sheet, or so many from the formula's own. */
interface Bound {
  readonly n: number;
  readonly moves: boolean;
}
/** A range that every formula of a form reads, from its own cell. */
interface Reads {
  readonly sheet: SheetKey;
  readonly top: Bound;
  readonly bottom: Bound;
  readonly left: Bound;
  readonly right: Bound;
}
type Moves = readonly [top: boolean, left: boolean, bottom: boolean, right: boolean];

interface Place {
  readonly row: number;
  readonly col: number;
}

/** The cells of one form on one sheet, from the top. */
class Uses {
  readonly sheet: SheetKey;
  /** The sheet's place among the tabs. */
  readonly tab: number;
  readonly rows: Uint32Array;
  readonly cols: Uint16Array;
  /** The rectangle they all stand in. */
  readonly area: Area;

  constructor(sheet: SheetKey, tab: number, at: readonly Place[]) {
    this.sheet = sheet;
    this.tab = tab;
    this.rows = Uint32Array.from(at, (c) => c.row);
    this.cols = Uint16Array.from(at, (c) => c.col);
    let [left, right] = [Infinity, 0];
    for (const c of this.cols) [left, right] = [Math.min(left, c), Math.max(right, c)];
    this.area = { top: this.rows[0] ?? 0, bottom: this.rows.at(-1) ?? 0, left, right };
  }

  /** The first of them on this row or under it. */
  from(row: number): number {
    let [low, high] = [0, this.rows.length];
    while (low < high) {
      const mid = (low + high) >> 1;
      if ((this.rows[mid] ?? 0) < row) low = mid + 1;
      else high = mid;
    }
    return low;
  }

  at(k: number): CellAt {
    return { sheet: this.sheet, row: this.rows[k] ?? 0, col: this.cols[k] ?? 0 };
  }
}

interface Reader {
  readonly uses: Uses;
  readonly reads: Reads;
}

/** A formula that reads a cell, with what the readers of a cell are given in the order of: as they would be filed. */
interface Hit {
  readonly at: CellAt;
  readonly tab: number;
  /** The first column of the cells asked for that it reads; 0 for one that reads a wide range, which comes first. */
  readonly col: number;
}
const inOrder = (a: Hit, b: Hit): number => a.col - b.col || a.tab - b.tab || a.at.row - b.at.row || a.at.col - b.at.col;

/** From where to where the formula cells stand that read a line of `first` to `last`; null for nowhere. */
function linesReading(from: Bound, to: Bound, first: number, last: number): readonly [number, number] | null {
  if ((!from.moves && from.n > last) || (!to.moves && to.n < first)) return null;
  return [to.moves ? first - to.n : 0, from.moves ? last - from.n : Infinity];
}

/** For the cells of a form, the next one not given yet: what is given once is not walked through again. */
class Left {
  readonly #next = new Map<Uses, Uint32Array>();
  /** The readers and the box of their cells that were gone through whole. */
  readonly #told = new Map<Reader, Set<string>>();

  isTold(r: Reader, box: string): boolean {
    const told = this.#told.get(r) ?? new Set<string>();
    this.#told.set(r, told);
    if (told.has(box)) return true;
    told.add(box);
    return false;
  }

  #of(u: Uses): Uint32Array {
    const had = this.#next.get(u) ?? Uint32Array.from({ length: u.rows.length + 1 }, (_, k) => k);
    this.#next.set(u, had);
    return had;
  }

  /** The first from `k` on that is not taken. */
  after(u: Uses, k: number): number {
    const next = this.#of(u);
    let to = k;
    while ((next[to] ?? to) !== to) to = next[to] ?? to;
    for (let at = k; at !== to; ) {
      const on = next[at] ?? to;
      next[at] = to;
      at = on;
    }
    return to;
  }

  take(u: Uses, k: number): void {
    this.#of(u)[k] = k + 1;
  }
}

/** The formulas of a form that read a cell of `of`; with `left`, those not given before. */
function hitsOf(r: Reader, of: RangeAt, left: Left | null): Hit[] {
  const { uses, reads } = r;
  const rows = linesReading(reads.top, reads.bottom, of.top, of.bottom);
  const cols = linesReading(reads.left, reads.right, of.left, of.right);
  if (rows === null || cols === null || left?.isTold(r, `${rows.join()}|${cols.join()}`) === true) return [];
  const isWide = reads.right.n - reads.left.n >= WIDE;
  const out: Hit[] = [];
  for (let k = uses.from(rows[0]); ; k++) {
    if (left !== null) k = left.after(uses, k);
    const row = uses.rows[k];
    if (row === undefined || row > rows[1]) return out;
    const col = uses.cols[k] ?? 0;
    if (col < cols[0] || col > cols[1]) continue;
    left?.take(uses, k);
    out.push({ at: uses.at(k), tab: uses.tab, col: isWide ? 0 : Math.max(reads.left.n + (reads.left.moves ? col : 0), of.left) });
  }
}

/** Whether each end of whole rows or columns, "$A:C", stays where it is. */
function stays(form: FormulaForm, [from, to]: readonly [number, number]): readonly [boolean, boolean] {
  const [a = "", b = a] = form.stored.slice(from, to).replace(/^.*!/su, "").split(":");
  return [a.startsWith("$"), b.startsWith("$")];
}

/**
 * What the formulas of a form read, each range from the formula's own cell; null where that hangs on the cell in another
 * way, and they are looked at one by one.
 */
function readsOf(model: WorkbookModel, form: FormulaForm, refs: readonly FormulaRef[], uses: Uses, named: (ref: FormulaRef) => readonly RangeAt[]): Reads[] | null {
  const { sheet, area } = uses;
  const { row, col } = form.at;
  const own: CellAt = { sheet, row, col };
  const out: Reads[] = [];
  /** Whether the range keeps its corners in every cell of the form: one that stays and one that moves may change places. */
  const put = (r: RangeAt, moves: Moves): boolean => {
    const bound = (n: number, from: number, does: boolean): Bound => ({ n: does ? n - from : n, moves: does });
    const [top, bottom] = [bound(r.top, row, moves[0]), bound(r.bottom, row, moves[2])];
    const [left, right] = [bound(r.left, col, moves[1]), bound(r.right, col, moves[3])];
    out.push({ sheet: r.sheet, top, bottom, left, right });
    const keeps = (a: Bound, b: Bound, at: number): boolean => a.n + (a.moves ? at : 0) <= b.n + (b.moves ? at : 0);
    return keeps(top, bottom, area.top) && keeps(top, bottom, area.bottom) && keeps(left, right, area.left) && keeps(left, right, area.right);
  };
  const read = (ref: FormulaRef): boolean => {
    switch (ref.kind) {
      case "cell":
      case "range": {
        const [top, left, bottom, right] = ref.absolute;
        return put({ sheet: ref.sheet ?? sheet, ...ref.range }, [!top, !left, !bottom, !right]);
      }
      case "whole_cols": {
        const [first, last] = stays(form, ref.span);
        return first === last && put({ sheet: ref.sheet ?? sheet, top: 1, bottom: MAX_ROWS, left: ref.first, right: ref.last }, [false, !first, false, !last]);
      }
      case "whole_rows": {
        const [first, last] = stays(form, ref.span);
        return first === last && put({ sheet: ref.sheet ?? sheet, top: ref.first, bottom: ref.last, left: 1, right: MAX_COLS }, [!first, false, !last, false]);
      }
      case "structured": {
        // A table's own formula is of the table its cell stands in.
        const t = tableAt(model, ref, own);
        const isIn = t !== undefined && t.range.sheet === sheet && t.range.top <= area.top && t.range.bottom >= area.bottom && t.range.left <= area.left && t.range.right >= area.right;
        if (ref.table === null && !isIn) return false;
        const inRow = ref.item === "this_row";
        return (tableCells(model, ref, own) ?? []).every((r) => put(r, [inRow, false, inRow, false]));
      }
      case "name":
        return named(ref).every((r) => put(r, [false, false, false, false]));
      case "external":
        return true;
      case "three_d":
        return false;
    }
  };
  return refs.every(read) ? out : null;
}

/** Whether what a formula reads beyond its references is told by them all the same: a range as large as another that is so in every cell of the form. */
function readsWithin({ refs, beyond }: FormulaReading): boolean {
  if (beyond === undefined) return true;
  const at = ([from, to]: Span): FormulaRef | undefined => refs.find((r) => r.span[0] === from && r.span[1] === to);
  return beyond.between.length === 0 && beyond.sized.every(({ from, like }) => {
    const [a, b] = [at(like), at(from)];
    if (a?.kind === "structured" && b?.kind === "structured") return a.item === b.item && (a.toColumn === null) === (b.toColumn === null) && (a.column === null) === (b.column === null);
    if ((a?.kind !== "cell" && a?.kind !== "range") || (b?.kind !== "cell" && b?.kind !== "range")) return a?.kind === "whole_cols" && b?.kind === "whole_cols" && a.last - a.first === b.last - b.first;
    const size = ({ range: r }: { readonly range: Area }): string => `${r.bottom - r.top} ${r.right - r.left}`;
    return size(a) === size(b) && a.absolute.every((x, k) => x === b.absolute[k]);
  });
}

/** A form with fewer cells on a sheet than this saves nothing by standing for them. */
const FEW = 4;

/** A sheet's formulas by their forms, each with its cells from the top; null for cells that are no file's own. */
function cellsByForm({ cells }: SheetModel): Map<FormulaForm, Place[]> | null {
  const out = new Map<FormulaForm, Place[]>();
  for (const { columns, forms } of cells.parts) {
    if (columns === undefined || forms === undefined) return null;
    for (const [form, places] of forms) {
      const at = places.map((n): Place => ({ row: rowOf(columns, n), col: columns.cols[n] ?? 0 }));
      const had = out.get(form);
      if (had === undefined) out.set(form, at);
      else for (const c of at) had.push(c);
    }
  }
  return out;
}

/** The names whose formulas name a place beside the cell that uses them, or its row of a table, or such a name. */
function namesThatMove(names: readonly GraphName[]): ReadonlySet<string> {
  const out = new Set<string>();
  const moves = (r: FormulaRef): boolean => {
    if (r.kind === "name") return out.has(r.name.toLowerCase());
    return r.kind === "structured" ? r.item === "this_row" : (r.kind === "cell" || r.kind === "range") && r.absolute.includes(false);
  };
  for (let had = -1; had < out.size; ) {
    had = out.size;
    for (const { name, reading } of names) if (reading.refs.some(moves)) out.add(name.toLowerCase());
  }
  return out;
}

const INPUTS = new WeakMap<WorkbookModel, Omit<GraphInput, "formulas">>();
/** What the workbook's formulas are resolved with: its sheets, names and tables. */
function inputOf(model: WorkbookModel): Omit<GraphInput, "formulas"> {
  const names = sheetNamesOf(model);
  const input = INPUTS.get(model) ?? {
    sheets: model.sheets.map((s) => s.key),
    names: model.names.map((n) => ({ name: n.name, scope: n.scope, reading: readFormula(n.formula, names) })),
    table: (ref, at) => tableCells(model, ref, at),
  };
  INPUTS.set(model, input);
  return input;
}

/** All the cells that a formula of the workbook reads where it stands; null for one whose text does not tell them. */
export function rangesRead(model: WorkbookModel, formula: FormulaReading, at: CellAt): readonly RangeAt[] | null {
  const { ranges, isOpaque } = refsResolver(inputOf(model))(formula, at);
  return isOpaque ? null : ranges;
}

/** What a workbook's formulas read, where a question may be of some of them alone. */
export interface ModelGraph extends DependencyGraph {
  /** The formula cells with a range of a sheet among what they read that `test` finds, sheet by sheet from the top. */
  reading(sheet: SheetKey, test: (r: RangeAt) => boolean): readonly CellAt[];
  /** `among`: the cells that the circles are looked for in, all formulas where it is left out. */
  circles(among?: readonly CellAt[]): ReturnType<DependencyGraph["circles"]>;
}

/** `learned`: the cells that some formulas come to read by addresses they make, by the formula's cell, where that was worked out. */
export function modelGraph(model: WorkbookModel, learned: ReadonlyMap<string, readonly RangeAt[]> = new Map()): ModelGraph {
  const names = sheetNamesOf(model);
  const input = inputOf(model);
  const resolver = refsResolver(input);
  const resolved: typeof resolver = (reading, at) => {
    const [r, made] = [resolver(reading, at), learned.get(cellKey(at))];
    return made === undefined ? r : { ranges: [...r.ranges, ...made], isOpaque: false };
  };
  const moving = namesThatMove(input.names);
  const tabs = new Map(model.sheets.map((s, k) => [s.key, k]));
  /** The forms that read a sheet, each range by itself. */
  const readers = new Map<SheetKey, Reader[]>();
  const alone: GraphFormula[] = [];
  const opaque: CellAt[] = [];
  model.sheets.forEach((s, tab) => {
    const byForm = cellsByForm(s);
    if (byForm === null) for (const c of formulasOf(s)) alone.push({ at: c.at, reading: c.formula ?? UNREAD });
    for (const [form, at] of byForm ?? []) {
      const uses = new Uses(s.key, tab, at);
      const reading = readFormula(form.stored, names);
      const { isOpaque } = resolver(reading, { sheet: s.key, ...form.at });
      const isAlone = at.length < FEW || (isOpaque && learned.size > 0) || !readsWithin(reading) || reading.refs.some((r) => r.kind === "name" && moving.has(r.name.toLowerCase()));
      const reads = isAlone ? null : readsOf(model, form, reading.refs, uses, (ref) => resolver({ parsed: true, refs: [ref], functions: [], volatile: "none" }, { sheet: s.key, ...form.at }).ranges);
      if (reads === null) {
        for (const c of at) alone.push({ at: { sheet: s.key, ...c }, reading: s.cells.get(c.row, c.col)?.formula ?? UNREAD });
        continue;
      }
      if (isOpaque) for (let k = 0; k < at.length; k++) opaque.push(uses.at(k));
      for (const r of reads) {
        const list = readers.get(r.sheet);
        if (list === undefined) readers.set(r.sheet, [{ uses, reads: r }]);
        else list.push({ uses, reads: r });
      }
    }
  });
  const formulaAt = (at: CellAt): FormulaReading | null | undefined => model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col)?.formula;
  const byPlace = (a: CellAt, b: CellAt): number => (tabs.get(a.sheet) ?? 0) - (tabs.get(b.sheet) ?? 0) || a.row - b.row || a.col - b.col;
  alone.sort((a, b) => byPlace(a.at, b.at));
  const filed = filedReaders(alone, resolved);
  const found = (of: RangeAt, left: Left | null): Hit[] => {
    const out: Hit[] = filed.readers(of).map(({ at, col }) => ({ at, col, tab: tabs.get(at.sheet) ?? 0 }));
    for (const r of readers.get(of.sheet) ?? []) for (const hit of hitsOf(r, of, left)) out.push(hit);
    return out.length < 2 ? out : out.sort(inOrder);
  };
  const all = later(() =>
    dependencyGraph({
      ...input,
      formulas: formulaCells(model).map((c) => ({ at: c.at, reading: c.formula ?? UNREAD })),
      learned: (at) => learned.get(cellKey(at)),
    }),
  );
  return {
    precedents(at) {
      const formula = formulaAt(at);
      return formula == null ? [] : resolved(formula, at).ranges;
    },
    dependents: (of) => [...new Map(found(of, null).map(({ at }) => [keyOf(at), at])).values()],
    closure(seeds, also) {
      const seen = new Map<string, CellAt>();
      const queue: CellAt[] = [];
      const left = new Left();
      const visit = (c: CellAt): void => {
        const key = keyOf(c);
        if (seen.has(key)) return;
        seen.set(key, c);
        queue.push(c);
      };
      for (const c of seeds) visit(c);
      for (let i = 0; i < queue.length; i++) {
        const c = queue[i] as CellAt;
        for (const { at } of found({ sheet: c.sheet, top: c.row, left: c.col, bottom: c.row, right: c.col }, left)) visit(at);
        for (const m of also?.(c) ?? []) visit(m);
      }
      return [...seen.values()];
    },
    opaque: [...opaque, ...filed.opaque].sort(byPlace),
    // A walk through the formulas, each by itself.
    circles: (among) => (among === undefined ? all() : dependencyGraph({ ...input, formulas: among.flatMap((at) => { const reading = formulaAt(at); return reading == null ? [] : [{ at, reading }]; }), learned: (at) => learned.get(cellKey(at)) })).circles(),
    reading(sheet, test) {
      const out: Hit[] = alone.flatMap(({ at, reading }) => (resolved(reading, at).ranges.some((r) => r.sheet === sheet && test(r)) ? [{ at, tab: tabs.get(at.sheet) ?? 0, col: 0 }] : []));
      for (const { uses, reads } of readers.get(sheet) ?? [])
        for (let k = 0; k < uses.rows.length; k++) {
          const [row, col] = [uses.rows[k] ?? 0, uses.cols[k] ?? 0];
          const at = (b: Bound, own: number): number => (b.moves ? own + b.n : b.n);
          if (test({ sheet, top: at(reads.top, row), bottom: at(reads.bottom, row), left: at(reads.left, col), right: at(reads.right, col) })) out.push({ at: uses.at(k), tab: uses.tab, col: 0 });
        }
      return [...new Map(out.sort(inOrder).map(({ at }) => [keyOf(at), at])).values()];
    },
  };
}

const UNREAD = { parsed: false, refs: [], functions: [], volatile: "indirect" } as const;
const keyOf = (c: CellAt): string => `${String(c.sheet)}!${c.row},${c.col}`;
