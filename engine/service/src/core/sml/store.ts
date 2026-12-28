// The cells of one sheet as CellModel values, made out of the columns of its pieces (columns.ts) as they are asked for:
// each formula read, and each cell's role. A legacy array or a spill over more than one cell makes its formula cell the
// master or anchor and the other cells of its ref members; a data table's ref and a pivot table's location make
// data-table and pivot cells. Members hold results, not input.
import { ERROR_VALUES } from "@agentic-office/contracts";
import { emptiedToo } from "@agentic-office/contracts/marks";
import { MAX_COLS, type Area, type CellAt, type RangeAt, type SheetKey, type XfIndex } from "@agentic-office/types";
import type { FormAbove, Forms, FormulaForm, SheetNames } from "../formula/index.ts";
import { later } from "../later.ts";
import type { TextPiece } from "../xml/pieces.ts";
import { FileCell, type CellSource } from "./cell.ts";
import { FORMULA, HOLDS, HOLDS_BITS, META, RICH, type Columns, type Meta } from "./columns.ts";
import { formOf, formulaOf, masterOf, refOf, shownOf, type Master, type RawFormula } from "./formulas.ts";
import type { DynamicTest } from "./metadata.ts";
import type { CellInput, CellModel, CellRole, CellRows, CellStore, CellValue, FormulaInfo, SharedStrings } from "./model.ts";
import { once } from "./once.ts";
import { cells as cellCount } from "./ranges.ts";

/** What a piece's cells are made with besides its columns. */
interface Around {
  readonly sheet: SheetKey;
  readonly strings: SharedStrings;
  readonly names: SheetNames;
  /** The names and keys of the workbook's sheets, by which `names` finds one. */
  readonly named: string;
  /** The forms of the workbook's formulas. */
  readonly forms: Forms;
  readonly dynamic: DynamicTest;
  /** The master of each shared group of the sheet, by its si. */
  readonly masters: ReadonlyMap<number, SharedMaster>;
  /** The areas of arrays, spills, data tables and pivots that reach into the piece, the first that holds a cell telling. */
  readonly spans: readonly Span[];
}

interface SharedMaster extends Master {
  readonly text: string;
}
interface Span extends Area {
  readonly member: CellRole;
}

/** The formulas of a piece by their forms, and the form of each by its place, in order. */
interface ByForm {
  readonly places: ReadonlyMap<FormulaForm, readonly number[]>;
  readonly at: Uint32Array;
  readonly forms: readonly FormulaForm[];
}

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

/** Of the pieces made last of large sheets so many cells are kept, and no more: a pass over millions makes and lets go. */
const KEPT_CELLS = 300_000;
const kept = new Set<PieceCells>();
let keptCells = 0;
let newest: PieceCells | null = null;
emptiedToo(() => {
  kept.clear();
  [keptCells, newest] = [0, null];
});

function keep(piece: PieceCells): void {
  if (newest === piece) return;
  newest = piece;
  if (kept.delete(piece)) {
    kept.add(piece);
    return;
  }
  kept.add(piece);
  keptCells += piece.count;
  for (const old of kept) {
    if (keptCells <= KEPT_CELLS || old === piece) break;
    kept.delete(old);
    keptCells -= old.count;
    old.letGo();
  }
}

/** The cells made last of a piece's text. */
const OF_TEXT = new WeakMap<TextPiece, PieceCells>();

/** The cells of one piece of a sheet's rows: the same object in each draft whose piece and all it is made with are the same. */
class PieceCells implements CellRows, CellSource {
  readonly columns: Columns;
  readonly around: Around;
  /** A formula cell is one object for as long as the piece is there, whatever it lets go of. */
  readonly #formulas = new Map<number, FileCell>();
  #rows: (readonly CellModel[] | undefined)[] = [];
  #numbers: readonly number[] | null = null;
  #byForm: ByForm | null = null;

  /** The cells made of the same piece's text before, and that text's earlier ones. */
  readonly #before: WeakRef<PieceCells> | undefined;
  readonly #kin: TextPiece["kin"];
  /** What stands for each row, where somebody asked. */
  readonly #same: (object | undefined)[] = [];

  constructor(columns: Columns, around: Around, text: TextPiece) {
    this.columns = columns;
    this.around = around;
    const before = OF_TEXT.get(text);
    this.#before = before === undefined ? undefined : new WeakRef(before);
    this.#kin = text.kin;
    OF_TEXT.set(text, this);
  }

  same(row: number): object | undefined {
    const k = this.columns.rowAt(row);
    return k < 0 ? undefined : (this.#same[k] ??= this.#earlier(k, row) ?? {});
  }

  #earlier(k: number, row: number): object | undefined {
    const own = this.#before?.deref();
    if (own !== undefined && isSameRow(own, k, this, k)) return own.same(row);
    for (const ref of this.#kin) {
      const text = ref.deref();
      const p = text === undefined ? undefined : OF_TEXT.get(text);
      const m = p?.columns.rowAt(row) ?? -1;
      if (p !== undefined && m >= 0 && isSameRow(p, m, this, k)) return p.same(row);
    }
    return undefined;
  }

  get count(): number {
    return this.columns.count;
  }

  get strings(): SharedStrings {
    return this.around.strings;
  }

  get isPlain(): boolean {
    return this.around.spans.length === 0;
  }

  letGo(): void {
    this.#rows = [];
    for (const c of this.#formulas.values()) c.letGo();
  }

  rowNumbers(): readonly number[] {
    return (this.#numbers ??= Array.from(this.columns.rows));
  }

  row(row: number): readonly CellModel[] {
    const k = this.columns.rowAt(row);
    return k < 0 ? NO_CELLS : this.#made(k, row);
  }

  get(row: number, col: number): CellModel | undefined {
    const k = this.columns.rowAt(row);
    const n = k < 0 ? -1 : this.columns.cellIn(k, col);
    // The cell alone, where its row was not asked for: who goes down a column asks for no other of each row.
    return n < 0 ? undefined : (this.#rows[k]?.[n - (this.columns.first[k] ?? 0)] ?? this.#cell(n, row));
  }

  #made(k: number, row: number): readonly CellModel[] {
    const had = this.#rows[k];
    if (had !== undefined) return had;
    keep(this);
    const [from, to] = [this.columns.first[k] ?? 0, this.columns.first[k + 1] ?? 0];
    const out: CellModel[] = [];
    for (let n = from; n < to; n++) out.push(this.#cell(n, row));
    this.#rows[k] = out;
    return out;
  }

  cell(n: number, asValue = false): CellModel {
    const row = rowOf(this.columns, n);
    return asValue ? this.#valueCell(n, row) : this.#cell(n, row);
  }

  isRich(n: number): boolean {
    const { columns, around } = this;
    const kind = columns.kinds[n] ?? 0;
    return (kind & RICH) !== 0 || ((kind & HOLDS_BITS) === HOLDS.shared && around.strings.isRich(columns.values[n] ?? -1));
  }

  xfOf(n: number): XfIndex {
    return (this.columns.xfs[n] ?? 0) as XfIndex;
  }

  metaOf(n: number): Meta | undefined {
    return ((this.columns.kinds[n] ?? 0) & META) === 0 ? undefined : this.columns.metas.get(n);
  }

  #valueCell(n: number, row: number): CellModel {
    const { columns, around } = this;
    const cached = this.value(n);
    const at = { sheet: around.sheet, row, col: columns.cols[n] ?? 0 };
    return { at, input: cached ?? EMPTY, cached, xf: this.xfOf(n), formula: null, cm: null, vm: columns.metas.get(n)?.vm ?? null, rich: this.isRich(n), role: "own" };
  }

  #cell(n: number, row: number): CellModel {
    const { columns, around } = this;
    const isFormula = ((columns.kinds[n] ?? 0) & FORMULA) !== 0;
    if (!isFormula) return new FileCell(this, n, { sheet: around.sheet, row, col: columns.cols[n] ?? 0 }, false);
    keep(this);
    const known = this.#formulas.get(n);
    if (known !== undefined) return known;
    const cell = new FileCell(this, n, { sheet: around.sheet, row, col: columns.cols[n] ?? 0 }, true);
    this.#formulas.set(n, cell);
    return cell;
  }

  formula(n: number, at: CellAt): FormulaInfo {
    const { columns, around } = this;
    const cm = this.metaOf(n)?.cm ?? null;
    return formulaOf(columns.formulas.get(n) as RawFormula, at, around.names, around.forms, around.masters, cm !== null && around.dynamic(cm));
  }

  shown(n: number, f: FormulaInfo): string {
    return shownOf(this.columns.formulas.get(n) as RawFormula, f);
  }

  role(n: number, at: CellAt): CellRole {
    const { columns, around } = this;
    const raw = ((columns.kinds[n] ?? 0) & FORMULA) === 0 ? undefined : columns.formulas.get(n);
    if (raw?.t === "dataTable") return "data_table_member";
    const over = raw?.t === "array" ? refOf(raw, at) : null;
    if (over !== null && cellCount(over) > 1) {
      const cm = this.metaOf(n)?.cm ?? null;
      return cm !== null && around.dynamic(cm) ? "spill_anchor" : "array_master";
    }
    return this.#member(at.row, at.col) ?? "own";
  }

  /** The piece's formulas by their forms, each with the places of its cells in order; data tables, which have none, left out. */
  get forms(): ReadonlyMap<FormulaForm, readonly number[]> {
    return (this.#byForm ??= this.#sorted()).places;
  }

  formAt(n: number): FormulaForm | undefined {
    const { at, forms } = (this.#byForm ??= this.#sorted());
    let [low, high] = [0, at.length - 1];
    while (low <= high) {
      const mid = (low + high) >> 1;
      const place = at[mid] ?? 0;
      if (place === n) return forms[mid];
      if (place < n) low = mid + 1;
      else high = mid - 1;
    }
    return undefined;
  }

  #sorted(): ByForm {
    const { columns, around } = this;
    const places = new Map<FormulaForm, number[]>();
    const all: (readonly [number, FormulaForm])[] = [];
    const above = new Map<number, FormAbove>();
    for (const [n, f] of columns.formulas) {
      if (f.t === "dataTable") continue;
      const at = { sheet: around.sheet, row: rowOf(columns, n), col: columns.cols[n] ?? 0 };
      let column = above.get(at.col);
      if (column === undefined) above.set(at.col, (column = around.forms.above()));
      const form = f.text === "" ? formOf(f, at, around.forms, around.masters).form : column.of(f.text, at);
      all.push([n, form]);
      const had = places.get(form);
      if (had === undefined) places.set(form, [n]);
      else had.push(n);
    }
    all.sort((a, b) => a[0] - b[0]);
    return { places, at: Uint32Array.from(all, ([n]) => n), forms: all.map(([, form]) => form) };
  }

  #member(row: number, col: number): CellRole | undefined {
    const { spans } = this.around;
    return spans.length === 0 ? undefined : spans.find((s) => row >= s.top && row <= s.bottom && col >= s.left && col <= s.right)?.member;
  }

  /** The value a cell stores, by its place. */
  value(n: number): CellValue | null {
    const { kinds, values, texts } = this.columns;
    const v = values[n] ?? 0;
    switch ((kinds[n] ?? 0) & HOLDS_BITS) {
      case HOLDS.number:
        return { kind: "number", n: v };
      case HOLDS.shared: {
        const s = this.around.strings.text(v);
        return s === undefined ? null : { kind: "text", s };
      }
      case HOLDS.text:
        return { kind: "text", s: texts[v] ?? "" };
      case HOLDS.bool:
        return { kind: "bool", b: v === 1 };
      case HOLDS.error:
        return { kind: "error", e: ERROR_VALUES[v] ?? "#N/A" };
      default:
        return null;
    }
  }

  /** Whether the cells made with `now` are the same: what they are made with says the same of each. */
  isMadeWith(now: Around): boolean {
    const was = this.around;
    return sameAround(was, now, groupsIn(this.columns)) && (was.strings === now.strings || sameStrings(this.columns, was.strings, now.strings));
  }
}

/** Whether cells are made alike with either, but for their shared strings. `groups`: the shared groups they are of. */
const sameAround = (was: Around, now: Around, groups: readonly number[]): boolean =>
  sameBook(was, now) && same(was.spans, now.spans) && groups.every((si) => sameMaster(was, now, si));

const sameBook = (was: Around, now: Around): boolean => was.sheet === now.sheet && was.named === now.named && was.dynamic === now.dynamic;

function sameMaster(was: Around, now: Around, si: number): boolean {
  const [a, b] = [was.masters.get(si), now.masters.get(si)];
  return a === b || (a !== undefined && b !== undefined && a.text === b.text && same([a.at, a.ref], [b.at, b.ref]));
}

const NO_CELLS: readonly CellModel[] = [];
const EMPTY: CellInput = { kind: "empty" };

/** The shared groups that cells of the piece are of. */
const groupsIn = (c: Columns): readonly number[] =>
  once(c, "groups", [], () => [...new Set([...c.formulas.values()].flatMap((f) => (f.t === "shared" && f.si !== null ? [f.si] : [])))]);

/** The indexes at which two tables of strings differ, both ways round. */
const apart = (a: SharedStrings, b: SharedStrings): ReadonlySet<number> =>
  once(a, "apart", [b], () => {
    const out = new Set<number>();
    for (let i = 0; i < Math.max(a.unique, b.unique); i++) if (a.text(i) !== b.text(i) || a.runs(i) !== b.runs(i)) out.add(i);
    return out;
  });

function sameStrings(c: Columns, a: SharedStrings, b: SharedStrings): boolean {
  const other = apart(a, b);
  if (other.size === 0) return true;
  for (let n = 0; n < c.count; n++) if (((c.kinds[n] ?? 0) & HOLDS_BITS) === HOLDS.shared && other.has(c.values[n] ?? -1)) return false;
  return true;
}

class SheetCells implements CellStore {
  readonly parts: readonly PieceCells[];
  readonly count: number;
  #numbers: readonly number[] | null = null;

  constructor(parts: readonly PieceCells[]) {
    this.parts = parts;
    this.count = parts.reduce((n, p) => n + p.count, 0);
  }

  pieceOf(row: number): number {
    let [low, high] = [0, this.parts.length - 1];
    while (low < high) {
      const mid = (low + high) >> 1;
      if ((this.parts[mid]?.columns.bottom ?? 0) < row) low = mid + 1;
      else high = mid;
    }
    return low;
  }

  get(row: number, col: number): CellModel | undefined {
    return this.parts[this.pieceOf(row)]?.get(row, col);
  }

  row(row: number): readonly CellModel[] {
    return this.parts[this.pieceOf(row)]?.row(row) ?? NO_CELLS;
  }

  rowNumbers(): readonly number[] {
    return (this.#numbers ??= this.parts.length === 1 ? (this.parts[0]?.rowNumbers() ?? []) : this.parts.flatMap((p) => p.rowNumbers()));
  }

  same(row: number): object | undefined {
    return this.parts[this.pieceOf(row)]?.same(row);
  }

  where(row: number, col: number): ReturnType<CellStore["where"]> {
    const piece = this.pieceOf(row);
    const columns = this.parts[piece]?.columns;
    const n = columns?.cellAt(row, col) ?? -1;
    return columns === undefined || n < 0 ? undefined : { piece, from: columns.starts[n] ?? 0, to: columns.ends[n] ?? 0 };
  }
}

/** Whether two stores hold their formulas in the same cells; a piece that both have is passed over. */
export function sameFormulaCells(a: CellStore, b: CellStore): boolean {
  if (a === b) return true;
  const both = new Set(a.parts).intersection(new Set(b.parts));
  function* places({ parts }: CellStore): Generator<number> {
    for (const p of parts) {
      if (both.has(p)) continue;
      const { columns: c } = p;
      if (c === undefined) for (const r of p.rowNumbers()) for (const x of p.row(r)) if (x.formula !== null) yield r * (MAX_COLS + 1) + x.at.col;
      if (c !== undefined) for (let k = 0; k < c.rows.length; k++) for (let n = c.first[k] ?? 0; n < (c.first[k + 1] ?? 0); n++) if (((c.kinds[n] ?? 0) & FORMULA) !== 0) yield (c.rows[k] ?? 0) * (MAX_COLS + 1) + (c.cols[n] ?? 0);
    }
  }
  const [x, y] = [places(a), places(b)];
  for (;;) {
    const [p, q] = [x.next(), y.next()];
    if (p.done === true || q.done === true) return p.done === q.done;
    if (p.value !== q.value) return false;
  }
}

/** The first text typed in a row that is not empty; undefined for none. */
export function firstTyped(cells: CellStore, row: number): string | undefined {
  const p = cells.parts[cells.pieceOf(row)];
  const { columns: c, strings } = p ?? {};
  if (p === undefined || c === undefined || strings === undefined || p.isPlain !== true) {
    const cell = cells.row(row).find((x) => x.role !== "pivot_cell" && x.formula === null && x.input.kind === "text" && x.input.s !== "");
    return cell?.input.kind === "text" ? cell.input.s : undefined;
  }
  const k = c.rowAt(row);
  for (let n = k < 0 ? Infinity : (c.first[k] ?? 0); n < (c.first[k + 1] ?? 0); n++) {
    const [kind, v] = [c.kinds[n] ?? 0, c.values[n] ?? 0];
    const text = (kind & FORMULA) !== 0 ? undefined : (kind & HOLDS_BITS) === HOLDS.text ? c.texts[v] : (kind & HOLDS_BITS) === HOLDS.shared ? strings.text(v) : undefined;
    if (text !== undefined && text !== "") return text;
  }
  return undefined;
}

/** The places of a piece's formulas, by their column. */
const formulaPlaces = (p: CellRows, c: Columns): ReadonlyMap<number, readonly number[]> =>
  once(p, "formula places", [], () => Map.groupBy([...c.formulas.keys()].sort((a, b) => a - b), (n) => c.cols[n] ?? 0));

const KINDS = {
  shared: (f: FormulaInfo): boolean => f.shared !== null,
  array: (f: FormulaInfo): boolean => f.spill !== null,
  dataTable: (f: FormulaInfo): boolean => f.storage === "data_table",
};
/** The formula cells of a piece that are written so in the file, in order: no other is made. */
export const formulasOfKind = (p: CellRows, kind: keyof typeof KINDS): readonly CellModel[] =>
  once(p, kind, [], () => {
    const { columns } = p;
    if (columns === undefined || p.cell === undefined) return p.rowNumbers().flatMap((r) => p.row(r).filter((c) => c.formula != null && KINDS[kind](c.formula)));
    return [...columns.formulas].flatMap(([n, f]) => (f.t === kind ? [n] : [])).sort((a, b) => a - b).map((n) => p.cell?.(n) as CellModel);
  });

/** The formula cells of a column from one row to another, from the top. */
export function formulasDown(cells: CellStore, col: number, first: number, last: number): CellModel[] {
  return cells.parts.flatMap((p) => {
    const c = p.columns;
    if (c === undefined || p.cell === undefined)
      return p.rowNumbers().flatMap((r) => (r < first || r > last ? [] : p.row(r).filter((x) => x.at.col === col && x.formula !== null)));
    if (c.bottom < first || c.top > last) return [];
    const own = (formulaPlaces(p, c).get(col) ?? []).map((n) => p.cell?.(n) as CellModel);
    return c.top >= first && c.bottom <= last ? own : own.filter((x) => x.at.row >= first && x.at.row <= last);
  });
}

/** A formula cell of a column, told by its form alone. */
export interface FormDown {
  readonly row: number;
  /** What the formula says from its own cell; null for one of several cells, a member's or a data table's. */
  readonly relative: string | null;
  readonly form: FormulaForm | null;
  readonly cell: () => CellModel;
}

/** The formulas of a column from one row to another, from the top, with no cell made for one. */
export function formsDown(cells: CellStore, col: number, first: number, last: number, put: (f: FormDown) => void): void {
  for (const p of cells.parts) {
    const c = p.columns;
    if (c === undefined || p.cell === undefined || p.formAt === undefined || p.isPlain !== true) {
      for (const row of p.rowNumbers()) {
        if (row < first || row > last) continue;
        const cell = p.get(row, col);
        const f = cell?.formula;
        if (cell === undefined || f == null) continue;
        const isOwn = cell.role === "own" && f.storage !== "array" && f.storage !== "dynamic_array" && f.storage !== "data_table";
        put({ row, relative: isOwn ? f.relative : null, form: null, cell: () => cell });
      }
      continue;
    }
    if (c.bottom < first || c.top > last) continue;
    for (const n of formulaPlaces(p, c).get(col) ?? []) {
      const row = rowOf(c, n);
      if (row < first || row > last) continue;
      const form = c.formulas.get(n)?.t === "array" ? undefined : p.formAt(n);
      put({ row, relative: form?.relative ?? null, form: form ?? null, cell: () => p.cell?.(n) as CellModel });
    }
  }
}

/** Whether a column has a formula from one row to another. */
export const holdsFormula = (cells: CellStore, col: number, first: number, last: number): boolean =>
  cells.parts.some((p) => {
    const c = p.columns;
    if (c === undefined) return p.rowNumbers().some((r) => r >= first && r <= last && p.get(r, col)?.formula != null);
    if (c.bottom < first || c.top > last) return false;
    return (formulaPlaces(p, c).get(col) ?? []).some((n) => rowOf(c, n) >= first && rowOf(c, n) <= last);
  });

/** Whether a text that `test` finds may stand among the cells; what it finds has the one name `what`. */
export const mayHold = (p: CellRows, what: string, test: (s: string) => boolean): boolean =>
  once(p, what, [], () => {
    const { columns: c, strings } = p;
    if (c === undefined || strings === undefined) return true;
    if (c.texts.some(test)) return true;
    const found = once(strings, what, [], () => new Set(Array.from({ length: strings.unique }, (_, k) => k).filter((k) => test(strings.text(k) ?? ""))));
    return found.size > 0 && c.values.some((v, n) => ((c.kinds[n] ?? 0) & HOLDS_BITS) === HOLDS.shared && found.has(v));
  });

/** The first and the last column that hold an input or a value from one row to another; null for none. */
export function colsHeld(cells: CellStore, first: number, last: number): readonly [number, number] | null {
  let [left, right] = [Infinity, 0];
  const take = (a: number, b: number): void => void ([left, right] = [Math.min(left, a), Math.max(right, b)]);
  for (const p of cells.parts) {
    const c = p.columns;
    if (c !== undefined && (c.bottom < first || c.top > last)) continue;
    if (p instanceof PieceCells && c !== undefined && c.top >= first && c.bottom <= last) {
      const used = usedIn(c, p.around.strings.unique);
      if (used !== null) take(used.left, used.right);
      continue;
    }
    for (const r of p.rowNumbers())
      if (r >= first && r <= last) for (const x of p.row(r)) if (x.input.kind !== "empty" || x.cached !== null) take(x.at.col, x.at.col);
  }
  return right === 0 ? null : [left, right];
}

/** The rows of the cells, but for those in a piece that the other store has too: these are the same in both. */
export function rowsNotIn(cells: CellStore, other: CellStore): readonly number[] {
  const has = new Set(other.parts);
  return cells.parts.flatMap((p) => (has.has(p) ? [] : p.rowNumbers()));
}

/** What `make` makes of each piece of the cells, named `what`: kept with the piece while each of `beside` is the same. */
export const eachPart = <T>(cells: CellStore, what: string, beside: readonly unknown[], make: (part: CellRows) => T): T[] =>
  cells.parts.map((p) => once(p, what, beside, () => make(p)));

const sameRaw = (a: RawFormula | undefined, b: RawFormula | undefined): boolean =>
  a?.text === b?.text && a?.t === b?.t && a?.si === b?.si && a?.ref === b?.ref && a?.r1 === b?.r1 && a?.r2 === b?.r2 && a?.dt2D === b?.dt2D && a?.dtr === b?.dtr;

/** Whether the row at place `k` of the one piece and that at place `m` of the other hold the same cells; `sameFormula`, by the places of two. */
function sameRow(p: PieceCells, k: number, q: PieceCells, m: number, sameFormula = (n: number, o: number): boolean => sameRaw(p.columns.formulas.get(n), q.columns.formulas.get(o))): boolean {
  const [a, b, texts, others] = [p.columns, q.columns, p.around.strings, q.around.strings];
  const [from, by] = [a.first[k] ?? 0, (b.first[m] ?? 0) - (a.first[k] ?? 0)];
  const to = a.first[k + 1] ?? 0;
  if ((b.first[m + 1] ?? 0) - by !== to) return false;
  for (let n = from; n < to; n++) {
    const [kind, o] = [a.kinds[n] ?? 0, n + by];
    if (kind !== b.kinds[o] || a.cols[n] !== b.cols[o] || a.xfs[n] !== b.xfs[o]) return false;
    const [holds, x, y] = [kind & HOLDS_BITS, a.values[n] ?? 0, b.values[o] ?? 0];
    if (holds === HOLDS.text) {
      if (a.texts[x] !== b.texts[y]) return false;
    } else if (holds === HOLDS.shared && texts !== others) {
      if (texts.text(x) !== others.text(y) || texts.isRich(x) !== others.isRich(y)) return false;
    } else if (!Object.is(x, y)) return false;
    if ((kind & FORMULA) !== 0 && !sameFormula(n, o)) return false;
    if ((kind & META) !== 0 && !same(a.metas.get(n), b.metas.get(o))) return false;
  }
  return true;
}

/** As sameRow, for what the cells come to with what stands round each of the pieces, and with what the row says of itself. */
function isSameRow(p: PieceCells, k: number, q: PieceCells, m: number): boolean {
  const [a, b] = [p.columns, q.columns];
  if (!sameBook(p.around, q.around) || !sameRow(p, k, q, m) || !same(a.saidOf(a.rows[k] ?? 0), b.saidOf(b.rows[m] ?? 0))) return false;
  const [from, to, by] = [a.first[k] ?? 0, a.first[k + 1] ?? 0, (b.first[m] ?? 0) - (a.first[k] ?? 0)];
  for (let n = from; n < to; n++) {
    const si = a.formulas.get(n)?.si;
    if (si != null && !sameMaster(p.around, q.around, si)) return false;
    // The runs of a text in the cell itself are not kept: two such cells may look otherwise.
    const kind = a.kinds[n] ?? 0;
    if ((kind & RICH) !== 0) return false;
    if ((kind & HOLDS_BITS) === HOLDS.shared && p.around.strings.runs(a.values[n] ?? -1) !== q.around.strings.runs(b.values[n + by] ?? -1)) return false;
  }
  if (p.around.spans.length === 0 && q.around.spans.length === 0) return true;
  for (let n = from; n < to; n++) if (p.cell(n).role !== q.cell(n + by).role) return false;
  return true;
}

export interface Apart {
  readonly was: readonly number[];
  readonly now: readonly number[];
}

/**
 * The rows of two pieces that the other does not hold as it does: all of them where a like cell may read otherwise. Asked
 * the other way round it is the same rows.
 */
const apartIn = (a: PieceCells, b: PieceCells): Apart =>
  once(b, "apart", [a], () => {
    const [x, y] = [a.columns, b.columns];
    if (!sameAround(a.around, b.around, [...groupsIn(x), ...groupsIn(y)])) return { was: a.rowNumbers(), now: b.rowNumbers() };
    const [was, now]: [number[], number[]] = [[], []];
    for (let k = 0, m = 0; k < x.rows.length || m < y.rows.length; ) {
      const [r, s] = [x.rows[k] ?? Infinity, y.rows[m] ?? Infinity];
      if (r !== s || !sameRow(a, k, b, m)) {
        if (r <= s) was.push(r);
        if (s <= r) now.push(s);
      }
      if (r <= s) k++;
      if (s <= r) m++;
    }
    return { was, now };
  });

/** The rows that one of two stores of a sheet does not hold as the other does; every other row says the same in both. */
export function rowsApart(was: CellStore, now: CellStore): Apart {
  if (was === now) return { was: [], now: [] };
  const [a, b] = [new Set(was.parts), new Set(now.parts)];
  const [gone, come] = [was.parts.filter((p) => !b.has(p)), now.parts.filter((p) => !a.has(p))];
  // Piece by piece where a write left as many as there were.
  const each = gone.length === come.length ? gone.map((p, k) => [p, come[k]] as const) : [];
  if (each.length > 0 && each.every((x): x is readonly [PieceCells, PieceCells] => x[0] instanceof PieceCells && x[1] instanceof PieceCells)) {
    const apart = each.map(([p, q]) => apartIn(p, q));
    return { was: apart.flatMap((x) => x.was), now: apart.flatMap((x) => x.now) };
  }
  return { was: gone.flatMap((p) => p.rowNumbers()), now: come.flatMap((p) => p.rowNumbers()) };
}

/** Whether two rows hold the same cells, each formula being of one form in both, one that `follows` says goes with its row. */
function isMovedRow(p: PieceCells, k: number, q: PieceCells, m: number, follows: (form: FormulaForm) => boolean): boolean {
  return sameRow(p, k, q, m, (n, o) => {
    const [f, g] = [p.columns.formulas.get(n), q.columns.formulas.get(o)];
    if (f === undefined || g === undefined || f.t === "array" || g.t === "array") return false;
    const form = p.formAt(n);
    return form !== undefined && form === q.formAt(o) && follows(form);
  });
}

/**
 * The rows of two states of a sheet but for those that a change of rows only moved: `to` says where a row of the older one
 * is in the newer; `follows`, whether a formula of a form that goes from a row to another as it is reads there what it read.
 */
export function rowsApartMoved(was: CellStore, now: CellStore, to: (row: number) => number | null, follows: (form: FormulaForm, row: number, at: number) => boolean): Apart {
  const gone: number[] = [];
  /** By piece of the newer state, the places of its rows that hold what one of the older did. */
  const met = now.parts.map((p) => new Uint8Array(p.rowNumbers().length));
  let [piece, next] = [0, 0];
  /** Where a row of the newer state stands: most often behind the one asked for before. */
  const find = (row: number): boolean => {
    if (now.parts[piece]?.rowNumbers()[next] === row) return true;
    if (now.parts[piece + 1]?.rowNumbers()[0] === row) {
      [piece, next] = [piece + 1, 0];
      return true;
    }
    piece = now.pieceOf(row);
    const p = now.parts[piece];
    next = p?.columns?.rowAt(row) ?? p?.rowNumbers().indexOf(row) ?? -1;
    return next >= 0;
  };
  for (const a of was.parts)
    for (const [k, row] of a.rowNumbers().entries()) {
      const at = to(row);
      if (at === null || !find(at)) {
        gone.push(row);
        continue;
      }
      const b = now.parts[piece];
      if (a instanceof PieceCells && b instanceof PieceCells && a.isPlain && b.isPlain && isMovedRow(a, k, b, next, (form) => follows(form, row, at))) (met[piece] as Uint8Array)[next] = 1;
      else gone.push(row);
      next++;
    }
  return { was: gone, now: now.parts.flatMap((p, k) => p.rowNumbers().filter((_, n) => met[k]?.[n] !== 1)) };
}

/** Whether a cell of the columns, by its place, holds an input or a value. `strings`: how many texts there are to name. */
export function isWith(c: Columns, n: number, strings: number): boolean {
  const kind = c.kinds[n] ?? 0;
  if ((kind & FORMULA) !== 0) return true;
  const holds = kind & HOLDS_BITS;
  const v = c.values[n] ?? 0;
  return holds !== HOLDS.nothing && (holds !== HOLDS.shared || (v >= 0 && v < strings));
}

/** A store that shows some cells of another otherwise. */
export const cellsShown = (of: CellStore, cells: CellRows): CellStore => ({
  get: (row, col) => cells.get(row, col),
  row: (row) => cells.row(row),
  rowNumbers: () => cells.rowNumbers(),
  count: cells.count,
  parts: [cells],
  same: (row) => (cells.row(row).length === 0 ? undefined : {}),
  where: (row, col) => of.where(row, col),
  pieceOf: (row) => of.pieceOf(row),
});

/** A store of cells picked from another's, by row, each row's in the order of its columns. */
export function cellsOfRows(rows: ReadonlyMap<number, readonly CellModel[]>): CellStore {
  const numbers = later(() => [...rows.keys()].sort((a, b) => a - b));
  const cells: CellRows = {
    get: (row, col) => rows.get(row)?.find((c) => c.at.col === col),
    row: (row) => rows.get(row) ?? NO_CELLS,
    rowNumbers: () => numbers(),
    count: [...rows.values()].reduce((n, r) => n + r.length, 0),
  };
  return { ...cells, parts: [cells], same: (row) => rows.get(row), where: () => undefined, pieceOf: () => 0 };
}

/** A sheet's rows as read: the pieces of its text, each with its columns, and what stands before them. */
export interface SheetRows {
  readonly head: string;
  readonly pieces: readonly TextPiece[];
  readonly columns: readonly Columns[];
}
export const NO_ROWS: SheetRows = { head: "", pieces: [], columns: [] };

/** The areas whose cells take a role from a formula of the piece. */
function spansIn(c: Columns, sheet: SheetKey, dynamic: DynamicTest): Span[] {
  return once(c, "spans", [sheet, dynamic], () =>
    [...c.formulas].flatMap(([n, f]): Span[] => {
      if (f.t !== "array" && f.t !== "dataTable") return [];
      const at = { sheet, row: rowOf(c, n), col: c.cols[n] ?? 0 };
      const area = refOf(f, at);
      if (f.t === "dataTable") return area === null ? [] : [{ ...plain(area), member: "data_table_member" }];
      if (area === null || cellCount(area) < 2) return [];
      const cm = c.metas.get(n)?.cm ?? null;
      return [{ ...plain(area), member: cm !== null && dynamic(cm) ? "spill_member" : "array_member" }];
    }),
  );
}
const plain = ({ top, left, bottom, right }: Area): Area => ({ top, left, bottom, right });

/** The row of a cell, by the cell's place. */
export function rowOf(c: Columns, n: number): number {
  let [low, high] = [0, c.rows.length - 1];
  while (low < high) {
    const mid = (low + high + 1) >> 1;
    if ((c.first[mid] ?? 0) <= n) low = mid;
    else high = mid - 1;
  }
  return c.rows[low] ?? 0;
}

/** Each shared group's first cell that has the group's text. */
function mastersIn(c: Columns, sheet: SheetKey, forms: Forms): readonly (readonly [number, SharedMaster])[] {
  return once(c, "masters", [sheet, forms], () =>
    [...c.formulas].flatMap(([n, f]) =>
      f.t === "shared" && f.si !== null && f.text !== ""
        ? [[f.si, { ...masterOf(f, { sheet, row: rowOf(c, n), col: c.cols[n] ?? 0 }, forms), text: f.text }] as const]
        : [],
    ),
  );
}

/** The piece's cells that hold an input or a value; null for none. `strings`: how many there are, an index past them being none. */
function usedIn(c: Columns, strings: number): Area | null {
  return once(c, "used", [strings], () => {
    let [top, left, bottom, right] = [0, Infinity, 0, 0];
    for (let k = 0; k < c.rows.length; k++)
      for (let n = c.first[k] ?? 0; n < (c.first[k + 1] ?? 0); n++) {
        if (!isWith(c, n, strings)) continue;
        const col = c.cols[n] ?? 0;
        if (top === 0) top = c.rows[k] ?? 0;
        bottom = c.rows[k] ?? 0;
        if (col < left) left = col;
        if (col > right) right = col;
      }
    return top === 0 ? null : { top, left, bottom, right };
  });
}

/** The xfs of the piece's cells in the order they are first used, each with how many cells have it. */
export const xfsIn = (c: Columns): ReadonlyMap<XfIndex, number> =>
  once(c, "xfs", [], () => {
    const out = new Map<XfIndex, number>();
    for (const xf of c.xfs) out.set(xf as XfIndex, (out.get(xf as XfIndex) ?? 0) + 1);
    return out;
  });

export interface BuiltCells {
  readonly store: CellStore;
  readonly used: RangeAt | null;
}

/** The cells of a sheet: a piece an earlier draft had is that draft's, where all it is made with says the same. */
export function buildCells(rows: SheetRows, around: Omit<Around, "masters" | "spans">, pivots: readonly Area[]): BuiltCells {
  const { sheet, strings, dynamic, forms } = around;
  const masters = new Map<number, SharedMaster>();
  for (const c of rows.columns) for (const [si, m] of mastersIn(c, sheet, forms)) if (!masters.has(si)) masters.set(si, m);
  const all: Span[] = [...rows.columns.flatMap((c) => spansIn(c, sheet, dynamic)), ...pivots.map((p): Span => ({ ...plain(p), member: "pivot_cell" }))];
  const parts = rows.columns.map((c, k) => {
    const spans = all.length === 0 ? all : all.filter((s) => s.top <= c.bottom && s.bottom >= c.top);
    const now = { ...around, masters, spans };
    const last = MADE.get(c)?.find((p) => p.isMadeWith(now));
    const piece = last ?? new PieceCells(c, now, rows.pieces[k] as TextPiece);
    if (last === undefined) MADE.set(c, [piece, ...(MADE.get(c) ?? [])].slice(0, 2));
    return piece;
  });
  let used: Area | null = null;
  for (const c of rows.columns) {
    const own = usedIn(c, strings.unique);
    if (own === null) continue;
    used = used === null ? own : { top: Math.min(used.top, own.top), left: Math.min(used.left, own.left), bottom: Math.max(used.bottom, own.bottom), right: Math.max(used.right, own.right) };
  }
  const area = used === null ? null : { sheet, ...used };
  return once(rows, "store", parts, () => ({ store: new SheetCells(parts), used: area }));
}

const MADE = new WeakMap<Columns, readonly PieceCells[]>();
