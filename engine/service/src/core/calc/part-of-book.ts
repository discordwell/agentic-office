// The part of a workbook that some of its formulas are worked out from: those formulas, and the cells they read. Another
// formula among those cells is there as the value the file stores for it, which stands while nothing it reads changes,
// so a value Excel worked out and ao cannot is read as Excel left it, and the work grows with what is asked and not
// with the workbook. A formula stays one where the file stores no value for it, or where its reader tells a formula
// from a value, as SUBTOTAL passes over another.
import { MAX_COLS, MAX_ROWS, type Area, type CellAt, type RangeAt, type SheetKey } from "@agentic-office/types";
import { cellsOfRows, FORMULA, type CellModel, type CellStore, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { graphOf } from "./affected.ts";
import { cellsCalling, cellsWithout, formulaCells, keyOf } from "./cells.ts";

export interface PartOfBook {
  readonly model: WorkbookModel;
  /** The formulas it holds beside those asked for. */
  readonly beside: readonly CellAt[];
}

/** A range of no more cells than this is taken cell by cell; larger ones are joined by their columns. */
const FEW = 64;
const TOTALS: ReadonlySet<string> = new Set(["SUBTOTAL", "AGGREGATE"]);
/** Functions that answer by whether a cell holds a formula, by its text, or by all it lays out, as C2# does. */
const SEES_FORMULAS: ReadonlySet<string> = new Set(["ANCHORARRAY", "ISFORMULA", "FORMULATEXT", "CELL"]);

const areaCells = (a: Area): number => (a.bottom - a.top + 1) * (a.right - a.left + 1);
const meets = (a: Area, b: Area): boolean => a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
const holds = (a: Area, row: number, col: number): boolean => row >= a.top && row <= a.bottom && col >= a.left && col <= a.right;

/** The cells of one sheet that are read: single ones by row, and larger areas, one for each span of columns. */
class Read {
  readonly cells = new Map<number, Set<number>>();
  readonly areas = new Map<string, Area>();

  /** Whether this is more than was read before. */
  add(r: Area): boolean {
    if (areaCells(r) <= FEW) {
      let grew = false;
      for (let row = r.top; row <= r.bottom; row++) {
        const cols = this.cells.get(row) ?? new Set<number>();
        this.cells.set(row, cols);
        for (let col = r.left; col <= r.right; col++) {
          grew ||= !cols.has(col);
          cols.add(col);
        }
      }
      return grew;
    }
    const span = `${r.left}:${r.right}`;
    const had = this.areas.get(span);
    if (had !== undefined && had.top <= r.top && had.bottom >= r.bottom) return false;
    this.areas.set(span, had === undefined ? r : { ...r, top: Math.min(had.top, r.top), bottom: Math.max(had.bottom, r.bottom) });
    return true;
  }

  meets(area: Area): boolean {
    for (const a of this.areas.values()) if (meets(a, area)) return true;
    for (let row = area.top; row <= area.bottom && this.cells.size > 0; row++)
      for (const col of this.cells.get(row) ?? []) if (col >= area.left && col <= area.right) return true;
    return false;
  }
}

/** A cell as the value the file stores for it. */
const valueOf = (c: CellModel): CellModel => ({ ...c, input: c.cached ?? { kind: "empty" }, formula: null, cm: null, role: "own" });

/** A name whose formula says a place beside the cell that uses it, which the graph takes for one place. */
function placesByCell(model: WorkbookModel): ReadonlySet<string> {
  return new Set(
    model.names
      .filter((n) => n.refs.some((r) => (r.kind === "cell" || r.kind === "range") && r.absolute.includes(false)))
      .map((n) => n.name.toLowerCase()),
  );
}

/** A range whose end a function gives, as C2:INDEX(D:D,9), reads cells its text does not name. */
const RANGE_BY_FUNCTION = /\)\s*:|:\s*[A-Za-z_][\w.]*\(/u;

class Cut {
  readonly #model: WorkbookModel;
  readonly #sheets: ReadonlyMap<SheetKey, SheetModel>;
  readonly #kept = new Set<string>();
  readonly #queue: CellModel[] = [];
  readonly #read = new Map<SheetKey, Read>();
  readonly #spills = new Map<SheetKey, Area[]>();
  readonly #byCell: ReadonlySet<string>;
  readonly #opaque: ReadonlySet<string>;
  /** The formulas whose value the file does not store, with the cells they fill, by sheet. */
  readonly #valueless = new Map<SheetKey, { readonly cell: CellModel; readonly over: Area }[]>();
  /** The formulas that add up as SUBTOTAL does. */
  readonly #totals: readonly CellModel[];
  #whole = false;

  constructor(model: WorkbookModel) {
    this.#model = model;
    this.#sheets = new Map(model.sheets.map((s) => [s.key, s]));
    this.#byCell = placesByCell(model);
    this.#opaque = new Set(graphOf(model).opaque.map(keyOf));
    this.#totals = cellsCalling(model, "adding up", TOTALS);
    for (const cell of cellsWithout(model)) {
      const { row, col, sheet } = cell.at;
      const on = this.#valueless.get(sheet) ?? [];
      this.#valueless.set(sheet, on);
      on.push({ cell, over: cell.formula?.spill ?? { top: row, left: col, bottom: row, right: col } });
    }
  }

  of(wanted: Iterable<CellAt>): PartOfBook {
    for (const at of wanted) this.#keep(this.#sheets.get(at.sheet)?.cells.get(at.row, at.col));
    const asked = this.#kept.size;
    let at = 0;
    for (;;) {
      for (; at < this.#queue.length; at++) this.#follow(this.#queue[at] as CellModel);
      for (const [sheet, cells] of this.#valueless)
        for (const { cell, over } of cells) if (this.#whole || this.#read.get(sheet)?.meets(over) === true) this.#keep(cell);
      if (at === this.#queue.length) break;
    }
    const beside = this.#queue.slice(asked).map((c) => c.at);
    return { model: { ...this.#model, sheets: this.#model.sheets.map((s) => this.#sheet(s)) }, beside };
  }

  #keep(c: CellModel | undefined): void {
    if (c === undefined || c.formula === null || this.#kept.has(keyOf(c.at))) return;
    this.#kept.add(keyOf(c.at));
    this.#queue.push(c);
  }

  /** What a formula reads is read, and its own cells. */
  #follow(c: CellModel): void {
    const f = c.formula;
    if (f === null) return;
    this.#on(c.at.sheet).add({ top: c.at.row, left: c.at.col, bottom: c.at.row, right: c.at.col });
    if (f.spill !== null) {
      this.#spills.set(c.at.sheet, [...(this.#spills.get(c.at.sheet) ?? []), f.spill]);
      // Whatever stands where its answer may come to lie is in its way.
      this.#on(c.at.sheet).add(f.storage === "array" ? f.spill : { ...f.spill, bottom: MAX_ROWS, right: MAX_COLS });
    }
    const unknown = f.refs.some((r) => r.kind === "name" && this.#byCell.has(r.name.toLowerCase()));
    if (unknown || this.#opaque.has(keyOf(c.at)) || RANGE_BY_FUNCTION.test(f.stored)) this.#whole = true;
    const totals = f.functions.some((x) => TOTALS.has(x));
    const all = f.functions.some((x) => SEES_FORMULAS.has(x));
    for (const r of graphOf(this.#model).precedents(c.at)) {
      const grew = this.#on(r.sheet).add(r);
      if (totals || all) this.#formulasIn(r, all ? formulaCells(this.#model) : this.#totals);
      if (grew && areaCells(r) <= FEW) this.#valuelessIn(r);
    }
  }

  #on(sheet: SheetKey): Read {
    const had = this.#read.get(sheet) ?? new Read();
    this.#read.set(sheet, had);
    return had;
  }

  /** Those of `formulas` in a range, whose reader is to find them as formulas. */
  #formulasIn(r: RangeAt, formulas: readonly CellModel[]): void {
    for (const c of formulas) if (c.at.sheet === r.sheet && holds(r, c.at.row, c.at.col)) this.#keep(c);
  }

  /** The formulas of a few cells that have no value; a chain of them is followed so link by link. */
  #valuelessIn(r: RangeAt): void {
    if (!this.#valueless.has(r.sheet)) return;
    const cells = this.#sheets.get(r.sheet)?.cells;
    for (let row = r.top; row <= r.bottom; row++)
      for (let col = r.left; col <= r.right; col++) {
        const c = cells?.get(row, col);
        if (c?.formula != null && c.cached === null) this.#keep(c);
      }
  }

  #sheet(s: SheetModel): SheetModel {
    const read = this.#read.get(s.key);
    if (!this.#whole && read === undefined) return { ...s, cells: NO_CELLS };
    const areas = this.#whole ? [{ top: 1, left: 1, bottom: MAX_ROWS, right: MAX_COLS }] : [...(read?.areas.values() ?? [])];
    const spills = this.#spills.get(s.key) ?? [];
    const rows = new Map<number, CellModel[]>();
    const put = (row: number, c: CellModel): void => {
      const own = rows.get(row);
      if (own === undefined) rows.set(row, [c]);
      else own.push(c);
    };
    const stays = (c: CellModel): boolean =>
      c.formula === null ? c.role === "own" || spills.some((a) => holds(a, c.at.row, c.at.col)) : this.#kept.has(keyOf(c.at));
    for (const p of s.cells.parts) {
      const { columns } = p;
      const [first, last] = [columns?.top ?? 0, columns?.bottom ?? MAX_ROWS];
      const near = areas.filter((a) => a.top <= last && a.bottom >= first);
      const numbers = near.length > 0 ? p.rowNumbers() : [...(read?.cells.keys() ?? [])].filter((n) => n >= first && n <= last).sort((a, b) => a - b);
      for (const row of numbers) {
        const single = read?.cells.get(row);
        const over = near.filter((a) => a.top <= row && row <= a.bottom);
        if (single === undefined && over.length === 0) continue;
        const isRead = (col: number): boolean => single?.has(col) === true || over.some((a) => a.left <= col && col <= a.right);
        if (columns === undefined || p.cell === undefined) {
          for (const c of p.row(row)) if (isRead(c.at.col)) put(row, stays(c) ? c : valueOf(c));
          continue;
        }
        // Only the cells that are read are made, and of a formula that is not worked out only its value.
        const k = columns.rowAt(row);
        for (let n = k < 0 ? Infinity : (columns.first[k] ?? 0); n < (columns.first[k + 1] ?? 0); n++) {
          const col = columns.cols[n] ?? 0;
          if (!isRead(col)) continue;
          const isValue = ((columns.kinds[n] ?? 0) & FORMULA) !== 0 && !this.#kept.has(keyOf({ sheet: s.key, row, col }));
          const c = p.cell(n, isValue);
          put(row, isValue || stays(c) ? c : valueOf(c));
        }
      }
    }
    return { ...s, cells: cellsOfRows(rows) };
  }
}
const NO_CELLS: CellStore = cellsOfRows(new Map());

/** The part of a workbook that the formulas at `wanted` are worked out from; a cell of them that holds none is passed over. */
export const partOfBook = (model: WorkbookModel, wanted: Iterable<CellAt>): PartOfBook => new Cut(model).of(wanted);
