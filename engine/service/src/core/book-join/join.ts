// Three versions of a workbook made into one: what `theirs` did to `base` done to `now`, sheet by sheet, first the sheets
// themselves, then the rows and columns, then the cells. Whatever cannot be done is left out and told, and the rest is
// done without it.
import type { RefusalReason } from "@agentic-office/contracts";
import { MAX_COLS, MAX_ROWS, type CellAt, type OpId, type SheetKey, type XfIndex } from "@agentic-office/types";
import { diffBooks, itemOf, namesOf, sameResult, signOf, type AxisMap, type BookDiff, type CellDiff, type SheetDiff } from "../book-pairs/index.ts";
import { lookOf } from "../book-pairs/looks.ts";
import type { HolderBook } from "../refs/index.ts";
import { applyChange, written } from "../refs/step.ts";
import { usedText } from "../sheet-ops/tabs/delete.ts";
import { readOnlyWhy } from "../sheet-ops/guards.ts";
import { freeName } from "../sheet-ops/sheets.ts";
import { reorderedRows } from "../sheet-ops/sort/index.ts";
import { deleteStep, renameStep } from "../sheet-ops/tabs/index.ts";
import { addSheetEdits, StringTable, writeCells, type CellChange, type CellContent } from "../sheet-write/index.ts";
import type { CellModel, SheetModel } from "../sml/index.ts";
import { ledFormula, grown, growthsOf, linesBy, type Lines, type Route, type Routes } from "./formulas.ts";
import { Looks } from "./ink.ts";
import { mergeLines, type LineAsk, type MergedLines } from "./lines.ts";
import { valued, type Reckoning } from "./values.ts";

/** A place of one of the three files, for the words of a clash. */
export interface JoinClash {
  /** The change of `theirs`, by itemOf. */
  readonly item: string;
  readonly of: "cell" | "row" | "column" | "order" | "sheet";
  /** Its sheet in each file, by key, and the cell or the line there; null where it is gone. */
  readonly base: Spot | null;
  readonly theirs: Spot | null;
  readonly now: Spot | null;
  /** Where it is in the file made. */
  readonly made: Spot | null;
  readonly stands: "now" | "theirs";
}
/** A cell, a line of either axis (the other 0), or a sheet (both 0). */
export interface Spot {
  readonly sheet: SheetKey;
  readonly row: number;
  readonly col: number;
}
/** A change of `theirs` that is not in the file made. */
export interface LeftOut {
  readonly item: string;
  readonly sheet: SheetKey | null;
  readonly at: Spot | null;
  readonly why: RefusalReason | "formula_unread" | "kept_cell";
}

export interface JoinAsk {
  readonly base: HolderBook;
  readonly theirs: HolderBook;
  readonly now: HolderBook;
  readonly prefer: "now" | "theirs";
  /** Whether a change of `theirs` is to come over, by itemOf. */
  readonly wants: (item: string) => boolean;
  readonly reckoning: Reckoning | null;
}
export interface JoinMade {
  readonly book: HolderBook;
  readonly clashes: readonly JoinClash[];
  readonly left: readonly LeftOut[];
  /** What `theirs` did, as it was found. */
  readonly did: BookDiff;
}

const OP = 0 as OpId;
const spot = (sheet: SheetKey, row = 0, col = 0): Spot => ({ sheet, row, col });

/** A sheet all three files have. */
interface Trio {
  readonly t: SheetDiff;
  readonly n: SheetDiff;
  readonly rows: MergedLines;
  readonly cols: MergedLines;
}

/** One try, which stops at the first change that cannot be made. */
class Stop extends Error {
  readonly left: LeftOut;
  constructor(left: LeftOut) {
    super(typeof left.why === "string" ? left.why : left.why.code);
    this.left = left;
  }
}

export async function joinBooks(ask: JoinAsk): Promise<JoinMade> {
  const [did, meanwhile] = [diffBooks(ask.base.model, ask.theirs.model), diffBooks(ask.base.model, ask.now.model)];
  const left: LeftOut[] = [];
  for (;;) {
    const skipped = new Set(left.map((l) => l.item));
    try {
      const j = new Joiner({ ...ask, wants: (item) => ask.wants(item) && !skipped.has(item) }, did, meanwhile);
      const made = j.made();
      const book = made === ask.now ? made : await valued(made, ask.now, ask.theirs, ask.reckoning);
      return { book, clashes: j.clashes, left: [...left, ...j.left], did };
    } catch (error) {
      if (!(error instanceof Stop) || skipped.has(error.left.item)) throw error;
      left.push(error.left);
    }
  }
}

const STILL: Lines = { at: (n) => n, span: (a, b) => [a, b] };
/** What a side did to a cell, or to a formula that follows lines which that side put in or took out. */
const isDone = (c: CellDiff): boolean => !c.followed || c.grew === "longer";
const cellsOf = (s: SheetModel, r: number): readonly CellModel[] => s.cells.row(r);
const holds = (c: CellModel | undefined): c is CellModel => c !== undefined && (signOf(c) !== "" || c.cached !== null);

class Joiner {
  readonly clashes: JoinClash[] = [];
  readonly left: LeftOut[] = [];
  readonly #ask: JoinAsk;
  readonly #did: BookDiff;
  readonly #meanwhile: BookDiff;
  #book: HolderBook;
  /** The sheets that `theirs` put in, by their keys there. */
  readonly #added = new Map<SheetKey, { readonly key: SheetKey; readonly name: string }>();
  readonly #trios: Trio[] = [];

  constructor(ask: JoinAsk, did: BookDiff, meanwhile: BookDiff) {
    this.#ask = ask;
    this.#did = did;
    this.#meanwhile = meanwhile;
    this.#book = ask.now;
  }

  made(): HolderBook {
    this.#sheets();
    for (const t of this.#did.sheetsKept) {
      const n = this.#meanwhile.sheetsKept.find((s) => s.old.key === t.old.key);
      if (n === undefined || !this.#book.model.sheets.some((s) => s.key === n.now.key)) continue;
      const trio = { t, n, rows: this.#lines(t, n, "rows"), cols: this.#lines(t, n, "cols") };
      this.#trios.push(trio);
      this.#moved(trio);
    }
    this.#cells();
    this.#reached();
    return this.#book;
  }

  // Sheets.

  #sheets(): void {
    const { model } = this.#ask.now;
    for (const s of this.#did.sheetsRemoved) {
      const item = itemOf.sheetRemoved(s);
      const its = this.#meanwhile.sheets.get(s.key)?.now;
      if (its === undefined || !this.#ask.wants(item)) continue;
      const n = this.#meanwhile.sheetsKept.find((x) => x.old.key === s.key);
      if (n !== undefined && isTouched(n)) {
        this.clashes.push({ item, of: "sheet", base: spot(s.key), theirs: null, now: spot(its.key), made: this.#ask.prefer === "now" ? spot(its.key) : null, stands: this.#ask.prefer });
        if (this.#ask.prefer === "now") continue;
      }
      const r = deleteStep(this.#book, { op: "delete_sheet", sheet: its.key, expectUsed: usedText(its) }, { id: OP, index: 0 }, true);
      if ("code" in r) throw new Stop({ item, sheet: its.key, at: null, why: r });
      this.#book = r.book;
    }
    for (const t of this.#did.sheetsKept) {
      const item = itemOf.renamed(t);
      const its = this.#meanwhile.sheets.get(t.old.key)?.now;
      if (t.old.name === t.now.name || its === undefined || its.name === t.now.name || !this.#ask.wants(item)) continue;
      if (its.name !== t.old.name) {
        const { prefer } = this.#ask;
        this.clashes.push({ item, of: "sheet", base: spot(t.old.key), theirs: spot(t.now.key), now: spot(its.key), made: spot(its.key), stands: prefer });
        if (prefer === "now") continue;
      }
      const to = freeName(this.#book.model, t.now.name);
      const r = renameStep(this.#book, { op: "rename_sheet", sheet: its.key, to }, { id: OP, index: 0 });
      if ("code" in r) throw new Stop({ item, sheet: its.key, at: null, why: r });
      this.#book = r.book;
    }
    for (const s of this.#did.sheetsAdded) {
      if (!this.#ask.wants(itemOf.sheetAdded(s)) || s.kind !== "worksheet") continue;
      const has = model.sheets.find((x) => x.name.toLowerCase() === s.name.toLowerCase());
      if (has !== undefined && this.#meanwhile.sheetsAdded.includes(has) && isSameSheet(s, has)) {
        this.#added.set(s.key, has);
        continue;
      }
      const name = freeName(this.#book.model, s.name);
      const made = addSheetEdits(this.#book.doc, this.#book.model, name, this.#before(s));
      const book = written(this.#book, made.edits, "sheet_added");
      if ("code" in book) throw new Stop({ item: itemOf.sheetAdded(s), sheet: null, at: null, why: book });
      this.#book = book;
      this.#added.set(s.key, { key: made.key, name });
    }
  }

  /** The sheet of the file made that the one before `s` in `theirs` is. */
  #before(s: SheetModel): SheetKey | null {
    const order = this.#ask.theirs.model.sheets;
    for (let k = order.indexOf(s) - 1; k >= 0; k--) {
      const one = order[k];
      const kept = this.#did.sheetsKept.find((x) => x.now === one);
      const key = kept === undefined ? (one === undefined ? undefined : this.#added.get(one.key)?.key) : this.#meanwhile.sheets.get(kept.old.key)?.now.key;
      if (key !== undefined && this.#book.model.sheets.some((x) => x.key === key)) return key;
    }
    return null;
  }

  // Rows and columns.

  #lines(t: SheetDiff, n: SheetDiff, axis: "rows" | "cols"): MergedLines {
    const { prefer, wants } = this.#ask;
    const isRow = axis === "rows";
    const [added, removed] = isRow ? [t.rowsAdded, t.rowsRemoved] : [t.colsAdded, t.colsRemoved];
    const [isAdded, isRemoved] = [new Set(added), new Set(removed)];
    const most = isRow ? MAX_ROWS : MAX_COLS;
    const [end, filled] = [(s: SheetModel) => Math.min(most, (isRow ? s.used?.bottom : s.used?.right) ?? 0), (s: SheetModel) => filledIn(s, isRow)];
    const [fillsTheirs, fillsNow] = [filled(t.now), filled(n.now)];
    const touched = (d: SheetDiff): ReadonlySet<number> => new Set(d.cells.filter((c) => !c.followed).map((c) => (isRow ? c.was.row : c.was.col)));
    const [byTheirs, byNow] = [touched(t), touched(n)];
    const ask: LineAsk = {
      theirs: t.map[axis],
      now: n.map[axis],
      theirsEnd: end(t.now),
      nowEnd: end(n.now),
      fillsTheirs: (k) => fillsTheirs.has(k),
      fillsNow: (k) => fillsNow.has(k),
      wantsNew: (k) => isAdded.has(k) && wants(itemOf.added(t, axis, k)),
      wantsGone: (k) => !isRemoved.has(k) || wants(itemOf.removed(t, axis, k)),
      goneLast: removed.filter((k) => (t.map[axis].to(k) ?? 0) > end(t.now)),
      wantsOrder: (r) => wants(itemOf.order(t, axis, t.sorts[axis].find((s) => s.first <= r.first && s.last >= r.last) ?? r)),
      touchedNow: (k) => byNow.has(k),
      touchedTheirs: (k) => byTheirs.has(k),
      alike: (a, b) => isAlike(t.now, a, n.now, b, isRow),
      wordTheirs: (k) => wordOf(t.now, k, isRow),
      wordNow: (k) => wordOf(n.now, k, isRow),
      prefer,
    };
    const m = mergeLines(ask);
    const line = (sheet: SheetKey, k: number): Spot => (isRow ? spot(sheet, k) : spot(sheet, 0, k));
    const of = isRow ? "row" : "column";
    for (const c of m.clashes) {
      if (c.kind === "order") {
        const run = t.sorts[axis].find((s) => s.first <= c.run.first && s.last >= c.run.last) ?? c.run;
        this.clashes.push({ item: itemOf.order(t, axis, run), of: "order", base: line(t.old.key, run.first), theirs: line(t.now.key, run.to), now: line(n.now.key, n.map[axis].place(run.first) ?? run.first), made: line(n.now.key, m.ofNow(n.map[axis].place(run.first) ?? run.first) ?? 0), stands: prefer });
        continue;
      }
      const [is, was] = [t.map[axis].to(c.base), n.map[axis].to(c.base)];
      if (c.by === "theirs")
        this.clashes.push({ item: itemOf.removed(t, axis, c.base), of, base: line(t.old.key, c.base), theirs: null, now: was === null ? null : line(n.now.key, was), made: was === null || prefer === "theirs" ? null : line(n.now.key, m.ofNow(was) ?? 0), stands: prefer });
      else
        for (const x of t.cells.filter((d) => !d.followed && (isRow ? d.was.row : d.was.col) === c.base && wants(itemOf.cell(t, d))))
          this.clashes.push({ item: itemOf.cell(t, x), of: "cell", base: spot(t.old.key, x.was.row, x.was.col), theirs: spot(t.now.key, x.is.row, x.is.col), now: null, made: is === null || prefer === "now" ? null : line(n.now.key, m.ofTheirs(is) ?? 0), stands: prefer });
    }
    return m;
  }

  /** The rows and columns of the file taken out, put in another order and put in. */
  #moved({ t, n, rows, cols }: Trio): void {
    const sheet = n.now.key;
    const change = (axis: "row" | "col", at: number, delta: number, item: string): void => {
      const r = applyChange(this.#book, { sheet, axis, at, delta, grow: null, op: OP, index: 0, breaks: true });
      if ("refused" in r) throw new Stop({ item, sheet, at: axis === "row" ? spot(sheet, at) : spot(sheet, 0, at), why: r.refused });
      this.#book = r.book;
    };
    for (const [axis, m, map, now] of [["row", rows, t.map.rows, n.map.rows], ["col", cols, t.map.cols, n.map.cols]] as const) {
      const name = axis === "row" ? "rows" : "cols";
      for (const d of m.deletes) change(axis, d.first, d.first - d.last - 1, itemOf.removed(t, name, firstOf(d, (k) => now.from(k), axis === "row" ? t.rowsRemoved : t.colsRemoved)));
      for (const o of m.orders) this.#ordered(t, sheet, name, map, o);
      const fresh = [...m.fresh].filter((k) => m.ofTheirs(k) !== null);
      for (const i of m.inserts) {
        // The first of `theirs` that comes to stand there, once the lines put in above it are counted.
        const above = m.inserts.reduce((k, x) => (x.at < i.at ? k + x.count : k), 0);
        const its = fresh.find((k) => m.ofTheirs(k) === i.at + above) ?? 0;
        change(axis, i.at, i.count, itemOf.added(t, name, its));
      }
    }
  }

  #ordered(t: SheetDiff, sheet: SheetKey, axis: "rows" | "cols", map: AxisMap, o: MergedLines["orders"][number]): void {
    const run = t.sorts[axis][0];
    const item = run === undefined ? "" : itemOf.order(t, axis, t.sorts[axis].find((s) => (map.place(s.last) ?? 0) >= o.top) ?? run);
    const s = this.#book.model.sheets.find((x) => x.key === sheet);
    if (s === undefined) return;
    const r = axis === "rows" ? reorderedRows(this.#book, s, o.top, o.order) : null;
    if (r !== null && !("code" in r)) {
      this.#book = r;
      return;
    }
    const by = this.#cellByCell(s, axis, o);
    if (by === null) throw new Stop({ item, sheet, at: axis === "rows" ? spot(sheet, o.top) : spot(sheet, 0, o.top), why: r ?? "kept_cell" });
    this.#write(by, null, item);
  }

  /** The cells of the lines, each written where its line comes to stand; null where one belongs to an array or a pivot. */
  #cellByCell(s: SheetModel, axis: "rows" | "cols", { top, order }: MergedLines["orders"][number]): CellChange[] | null {
    const isRow = axis === "rows";
    const to = new Map(order.map((n, k) => [n, top + k]));
    const goes = (n: number): number => to.get(n) ?? n;
    const at = (line: number, cross: number): CellAt => (isRow ? { sheet: s.key, row: line, col: cross } : { sheet: s.key, row: cross, col: line });
    const own = isRow ? order.flatMap((r) => cellsOf(s, r)) : s.cells.rowNumbers().flatMap((r) => cellsOf(s, r).filter((c) => to.has(c.at.col)));
    if (own.some((c) => readOnlyWhy(c) !== null)) return null;
    const out = new Map<string, CellChange>();
    const put = (c: CellChange): void => void out.set(`${c.at.row},${c.at.col}`, c);
    for (const c of own) if (!out.has(`${c.at.row},${c.at.col}`)) put({ at: c.at, xf: 0 as XfIndex, content: { kind: "empty" } });
    const still: Route = { to: { key: s.key, name: s.name }, rows: STILL, cols: STILL };
    for (const c of own) {
      const [line, cross] = isRow ? [c.at.row, c.at.col] : [c.at.col, c.at.row];
      // A formula reads its own line where that comes to stand, and all else where it is.
      const own: Lines = { at: (n) => (n === line ? goes(line) : n), span: (a, b) => (a === b && a === line ? [goes(line), goes(line)] : [a, b]) };
      const routes: Routes = { names: namesOf(this.#book.model), sheets: new Map([[s.key, isRow ? { ...still, rows: own } : { ...still, cols: own }]]) };
      const content = contentOf(c, (stored) => ledFormula(stored, s.key, routes)?.text ?? null);
      if (content === null) return null;
      put({ at: at(goes(line), cross), xf: c.xf, content });
    }
    return [...out.values()];
  }

  // Cells.

  /** Where the cells of each version stand in the file made. */
  #routes(of: "theirs" | "now" | "base"): Routes {
    const sheets = new Map<SheetKey, Route>();
    const made = (key: SheetKey | undefined): Route["to"] => {
      const s = this.#book.model.sheets.find((x) => x.key === key);
      return s === undefined ? null : { key: s.key, name: s.name };
    };
    const model = this.#ask[of].model;
    const end = (s: SheetModel, axis: "rows" | "cols"): number => (axis === "rows" ? s.used?.bottom : s.used?.right) ?? 0;
    for (const s of model.sheets) sheets.set(s.key, { to: null, rows: STILL, cols: STILL });
    for (const { t, n, rows, cols } of this.#trios) {
      const to = made(n.now.key);
      const viaBase = (m: MergedLines, map: AxisMap) => (k: number | null): number | null => {
        const line = k === null ? null : map.to(k);
        return line === null ? null : m.ofNow(line);
      };
      const [baseRows, baseCols] = [viaBase(rows, n.map.rows), viaBase(cols, n.map.cols)];
      const route = (s: SheetModel, byRow: Lines["at"], byCol: Lines["at"]): void =>
        void sheets.set(s.key, { to, rows: linesBy(byRow, end(s, "rows")), cols: linesBy(byCol, end(s, "cols")) });
      if (of === "now") route(n.now, rows.ofNow, cols.ofNow);
      else if (of === "base") route(t.old, baseRows, baseCols);
      else route(t.now, (k) => rows.ofTheirs(k) ?? baseRows(t.map.rows.from(k)), (k) => cols.ofTheirs(k) ?? baseCols(t.map.cols.from(k)));
    }
    if (of === "theirs") for (const [key, to] of this.#added) sheets.set(key, { to, rows: STILL, cols: STILL });
    return { names: namesOf(model), sheets };
  }

  #cells(): void {
    const looks = new Looks(this.#ask.theirs, this.#book);
    const [theirs, now, base] = [this.#routes("theirs"), this.#routes("now"), this.#routes("base")];
    const writes: CellChange[] = [];
    const add = (change: CellChange, item: string, from: Spot): void => {
      const has = this.#book.model.sheets.find((s) => s.key === change.at.sheet)?.cells.get(change.at.row, change.at.col);
      if (has !== undefined && readOnlyWhy(has) !== null) this.left.push({ item, sheet: change.at.sheet, at: from, why: "kept_cell" });
      else writes.push(change);
    };
    /** A cell of `theirs` written whole at its place, for a line or a sheet that is new. */
    const whole = (c: CellModel, at: CellAt | null, item: string): void => {
      if (at === null) return;
      const content = contentOf(c, (stored) => ledFormula(stored, c.at.sheet, theirs)?.text ?? null);
      const from = spot(c.at.sheet, c.at.row, c.at.col);
      if (content === null) this.left.push({ item, sheet: at.sheet, at: from, why: "formula_unread" });
      else if (content.kind !== "empty" || c.xf !== 0) add({ at, xf: looks.of(c.xf), content }, item, from);
    };
    for (const trio of this.#trios) {
      const { t, rows, cols } = trio;
      const key = trio.n.now.key;
      const place = (row: number, col: number): CellAt | null => {
        const route = theirs.sheets.get(t.now.key);
        const [r, c] = [route?.rows.at(row) ?? null, route?.cols.at(col) ?? null];
        return r === null || c === null ? null : { sheet: key, row: r, col: c };
      };
      for (const r of rows.fresh) for (const c of cellsOf(t.now, r)) whole(c, place(r, c.at.col), itemOf.added(t, "rows", r));
      const news = cols.fresh.size === 0 ? [] : t.now.cells.rowNumbers().filter((r) => !rows.fresh.has(r));
      for (const r of news) for (const c of cellsOf(t.now, r)) if (cols.fresh.has(c.at.col)) whole(c, place(r, c.at.col), itemOf.added(t, "cols", c.at.col));
      const changes = [...t.cells.filter(isDone), ...emptiedIn(t)];
      if (changes.length > 0) this.#changed(trio, changes, place, { theirs, now, base }, looks, add);
    }
    for (const [key, to] of this.#added) {
      const s = this.#ask.theirs.model.sheets.find((x) => x.key === key);
      const isMade = this.#ask.now.model.sheets.every((x) => x.key !== to.key);
      if (s !== undefined && isMade) for (const r of s.cells.rowNumbers()) for (const c of cellsOf(s, r)) whole(c, { sheet: to.key, row: r, col: c.at.col }, itemOf.sheetAdded(s));
    }
    this.#write(writes, looks, "");
  }

  /** The cells `theirs` changed in rows and columns that both files have. */
  #changed(
    { t, n, rows, cols }: Trio,
    changes: readonly (CellDiff & { readonly item?: string })[],
    place: (row: number, col: number) => CellAt | null,
    routes: { readonly theirs: Routes; readonly now: Routes; readonly base: Routes },
    looks: Looks,
    add: (change: CellChange, item: string, from: Spot) => void,
  ): void {
    const meanwhile = new Map([...n.cells.filter(isDone), ...emptiedIn(n)].map((c) => [`${c.was.row},${c.was.col}`, c]));
    const [was, is] = [this.#ask.base.model.styles, this.#ask.theirs.model.styles];
    for (const c of changes) {
      const item = c.item ?? itemOf.cell(t, c);
      if (!(this.#ask.wants(item) || (c.grew !== null && this.#bringsLines())) || rows.fresh.has(c.is.row) || cols.fresh.has(c.is.col)) continue;
      const at = place(c.is.row, c.is.col);
      // Its line is gone in `now`: a clash of the line, told there.
      if (at === null) continue;
      const its = meanwhile.get(`${c.was.row},${c.was.col}`);
      const isLed = c.now?.formula == null ? null : ledFormula(c.now.formula.stored, t.now.key, routes.theirs);
      const from = spot(t.now.key, c.is.row, c.is.col);
      let stored = isLed?.text ?? null;
      // Rows that `now` put in at an end of what the formula reads are read by it too, where it had it as it was.
      const [r, k] = [n.map.rows.to(c.was.row), n.map.cols.to(c.was.col)];
      const its_ = its === undefined ? (r === null || k === null ? undefined : n.now.cells.get(r, k)) : its.now;
      if (its !== undefined || (isLed !== null && its_?.formula != null)) {
        const had = c.old?.formula == null ? null : ledFormula(c.old.formula.stored, t.old.key, routes.base);
        const other = its_?.formula == null ? null : ledFormula(its_.formula.stored, n.now.key, routes.now);
        const [mine, others] = had === null || isLed === null || other === null ? [null, null] : [growthsOf(had, isLed), growthsOf(had, other)];
        if (isLed !== null && others !== null) stored = grown(isLed, others);
        else if (its === undefined) stored = isLed?.text ?? null;
        else if (other !== null && mine !== null) stored = grown(other, mine);
        // One side's formula only went along with its lines, and the other wrote something else there.
        else if (c.grew !== null) continue;
        else if (its.grew === null && isSameCell(c.now, isLed?.text ?? null, its_, other?.text ?? null)) continue;
        else if (its.grew === null) {
          const { prefer } = this.#ask;
          this.clashes.push({ item, of: "cell", base: spot(t.old.key, c.was.row, c.was.col), theirs: from, now: spot(n.now.key, its.is.row, its.is.col), made: { ...at }, stands: prefer });
          if (prefer === "now") continue;
        }
      }
      const content: CellContent | null = c.now === undefined ? { kind: "empty" } : contentOf(c.now, () => stored);
      if (content === null) {
        this.left.push({ item, sheet: t.now.key, at: from, why: "formula_unread" });
        continue;
      }
      const look = c.now === undefined || (c.old !== undefined && lookOf(was, c.old.xf) === lookOf(is, c.now.xf)) ? undefined : looks.of(c.now.xf);
      add({ at, content, ...(look === undefined ? {} : { xf: look }) }, item, from);
    }
  }

  /**
   * The formulas of `theirs` that read a line it put in, where that came to stand just outside of what they read here: at
   * the top of a list whose first row `now` took out, or under the last one of a list that `now` sorted.
   */
  #reached(): void {
    const fresh = new Map(this.#trios.filter((x) => x.rows.fresh.size + x.cols.fresh.size > 0).map((x) => [x.t.now.key, x]));
    if (fresh.size === 0) return;
    const theirs = this.#routes("theirs");
    const { model } = this.#book;
    const here: Routes = { names: namesOf(model), sheets: new Map(model.sheets.map((s) => [s.key, { to: { key: s.key, name: s.name }, rows: STILL, cols: STILL }])) };
    const reads = (c: CellModel): boolean =>
      c.formula?.refs.some((r) => {
        const x = r.kind === "range" ? fresh.get(r.sheet ?? c.at.sheet) : undefined;
        if (x === undefined || r.kind !== "range") return false;
        const { top, bottom, left, right } = r.range;
        return (top < bottom && [...x.rows.fresh].some((n) => n >= top && n <= bottom)) || (left < right && [...x.cols.fresh].some((n) => n >= left && n <= right));
      }) === true;
    const writes: CellChange[] = [];
    for (const { t, n } of this.#trios) {
      const route = theirs.sheets.get(t.now.key);
      const sheet = model.sheets.find((s) => s.key === n.now.key);
      for (const r of t.now.cells.rowNumbers())
        for (const c of cellsOf(t.now, r)) {
          if (c.formula === null || c.role !== "own" || !reads(c)) continue;
          const [row, col] = [route?.rows.at(r) ?? 0, route?.cols.at(c.at.col) ?? 0];
          const is = sheet?.cells.get(row, col);
          if (is?.formula == null || is.role !== "own") continue;
          const [led, own] = [ledFormula(c.formula.stored, t.now.key, theirs), ledFormula(is.formula.stored, n.now.key, here)];
          const growths = led === null || own === null ? null : growthsOf(own, led);
          if (own !== null && growths !== null && growths.length > 0) writes.push({ at: is.at, content: { kind: "formula", stored: grown(own, growths) } });
        }
    }
    this.#write(writes, null, "");
  }

  /** Whether any line that `theirs` put in or took out is to come over: the formulas that read it follow. */
  #bringsLines(): boolean {
    const { wants } = this.#ask;
    return this.#did.sheetsKept.some((s) =>
      (["rows", "cols"] as const).some((axis) => (axis === "rows" ? s.rowsAdded : s.colsAdded).some((n) => wants(itemOf.added(s, axis, n))) || (axis === "rows" ? s.rowsRemoved : s.colsRemoved).some((n) => wants(itemOf.removed(s, axis, n)))),
    );
  }

  #write(changes: readonly CellChange[], looks: Looks | null, item: string): void {
    if (changes.length === 0) return;
    const { doc, model } = this.#book;
    const strings = new StringTable(doc, model);
    const edits = writeCells(doc, model, changes, strings);
    for (const e of [strings.edit(), looks?.writer.edit() ?? null]) if (e !== null) edits.push(e);
    const book = written(this.#book, edits, "join_cells");
    if ("code" in book) throw new Stop({ item, sheet: null, at: null, why: book });
    this.#book = book;
  }
}

/** The first of a run of lines whose base line is one that `theirs` took out. */
function firstOf(d: { readonly first: number; readonly last: number }, base: (n: number) => number | null, removed: readonly number[]): number {
  const gone = new Set(removed);
  for (let n = d.first; n <= d.last; n++) {
    const was = base(n);
    if (was !== null && gone.has(was)) return was;
  }
  return base(d.first) ?? 0;
}

/** The cells of rows and columns that stand where they stood and hold nothing any more, each as a cell that was emptied. */
function emptiedIn(s: SheetDiff): (CellDiff & { readonly item: string })[] {
  const out: (CellDiff & { item: string })[] = [];
  const put = (c: CellModel, item: string): void => {
    const [row, col] = [s.map.rows.to(c.at.row), s.map.cols.to(c.at.col)];
    if (row !== null && col !== null && holds(c)) out.push({ old: c, now: undefined, was: { row: c.at.row, col: c.at.col }, is: { row, col }, followed: false, grew: null, emptied: false, item });
  };
  for (const r of s.rowsRemoved) if (s.map.rows.to(r) !== null) for (const c of cellsOf(s.old, r)) put(c, itemOf.removed(s, "rows", r));
  const cols = new Set(s.colsRemoved.filter((c) => s.map.cols.to(c) !== null));
  if (cols.size > 0) for (const r of s.old.cells.rowNumbers()) for (const c of cellsOf(s.old, r)) if (cols.has(c.at.col)) put(c, itemOf.removed(s, "cols", c.at.col));
  return out;
}

/** What a write puts in a cell for this one; `formula` its formula as the file made has it. Null for one no write makes. */
function contentOf(c: CellModel, formula: (stored: string) => string | null): CellContent | null {
  if (c.formula !== null) {
    if (c.role !== "own" || c.formula.storage === "data_table") return null;
    const stored = formula(c.formula.stored);
    return stored === null ? null : { kind: "formula", stored, ...(c.formula.storage === "array" ? { array: true } : {}) };
  }
  const { input } = c;
  // What an array, a table or a pivot of the other file shows is a value here.
  if (input.kind === "empty" && c.cached !== null && c.role !== "own") return c.cached.kind === "number" ? { kind: "number", n: c.cached.n } : c.cached.kind === "text" ? { kind: "text", s: c.cached.s } : c.cached.kind === "bool" ? { kind: "bool", b: c.cached.b } : { kind: "error", e: c.cached.e };
  return input.kind === "formula" ? null : input;
}

function isSameCell(a: CellModel | undefined, fa: string | null, b: CellModel | undefined, fb: string | null): boolean {
  if (!holds(a) || !holds(b)) return !holds(a) && !holds(b);
  if (a.formula !== null || b.formula !== null) return fa !== null && fa === fb;
  return signOf(a) === signOf(b) && sameResult(a.cached, b.cached);
}

/** Whether a side did anything to a sheet but have its results worked out. */
const isTouched = (s: SheetDiff): boolean =>
  s.rowsAdded.length + s.rowsRemoved.length + s.colsAdded.length + s.colsRemoved.length + s.sorts.rows.length + s.sorts.cols.length > 0 || s.cells.some((c) => !c.followed);

const isSameSheet = (a: SheetModel, b: SheetModel): boolean => {
  const rows = a.cells.rowNumbers();
  return rows.length === b.cells.rowNumbers().length && rows.every((r) => isAlike(a, r, b, r, true));
};

const signsOf = (s: SheetModel, n: number, isRow: boolean): string[] =>
  (isRow ? cellsOf(s, n) : s.cells.rowNumbers().flatMap((r) => s.cells.get(r, n) ?? [])).flatMap((c) => (signOf(c) === "" ? [] : [`${isRow ? c.at.col : c.at.row} ${signOf(c)}`]));
/** Whether two lines hold the same, a formula only that it is one. */
const isAlike = (a: SheetModel, x: number, b: SheetModel, y: number, isRow: boolean): boolean => signsOf(a, x, isRow).join("\n") === signsOf(b, y, isRow).join("\n");
/** What a line holds, where that is enough to know it by wherever it stands; else "". */
function wordOf(s: SheetModel, n: number, isRow: boolean): string {
  const signs = signsOf(s, n, isRow);
  return signs.filter((x) => !x.endsWith(" =")).length > 1 ? signs.join("\n") : "";
}

function filledIn(s: SheetModel, isRow: boolean): ReadonlySet<number> {
  const out = new Set<number>();
  for (const r of s.cells.rowNumbers())
    for (const c of cellsOf(s, r))
      if (holds(c)) {
        out.add(isRow ? r : c.at.col);
        if (isRow) break;
      }
  return out;
}

