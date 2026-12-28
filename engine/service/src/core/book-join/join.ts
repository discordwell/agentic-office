// Three versions of a workbook made into one: what `theirs` did to `base` done to `now`, sheet by sheet, first the sheets
// themselves, then the rows and columns, then the cells. Whatever cannot be done is left out and told, and the rest is
// done without it.
import { least, most as mostOf } from "../extent.ts";
import type { RecalcFacts, RefusalReason } from "@agentic-office/contracts";
import { MAX_COLS, MAX_ROWS, type Area, type CellAt, type OpId, type SheetKey, type XfIndex } from "@agentic-office/types";
import { diffBooks, isWithin, itemOf, lookPairs, namesOf, nextRowOf, sameResult, signOf, thingsOf, unsaidIn, type AxisMap, type BookDiff, type CellDiff, type SheetDiff, type ThingsDiff, type Unsaid } from "../book-pairs/index.ts";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { rewriteAll, type Grow, type HolderBook } from "../refs/index.ts";
import { applyChange, written } from "../refs/step.ts";
import { usedText } from "../sheet-ops/tabs/delete.ts";
import { refCells } from "../charts/data.ts";
import { storedAnew } from "../sheet-ops/chart-caches.ts";
import { readOnlyWhy } from "../sheet-ops/guards.ts";
import { freeName } from "../sheet-ops/sheets.ts";
import { carriedBeside } from "../sheet-ops/sort/beside.ts";
import { reorderedRows } from "../sheet-ops/sort/index.ts";
import { deleteStep, renameStep } from "../sheet-ops/tabs/index.ts";
import { addSheetEdits, blankOrphanStrings, StringTable, writeCells, type CellChange, type CellContent } from "../sheet-write/index.ts";
import type { CellModel, SheetModel, TableModel } from "../sml/index.ts";
import { isOneSheet, lineWord, tellingWord } from "./alike.ts";
import { areasBefore, filledFormula, grown, grownBefore, growthsOf, ledFormula, linesBy, readsAlike, rowsOn, STILL, trimmed, united, type Growth, type Led, type Lines, type Rect, type Route, type Routes } from "./formulas.ts";
import { Looks } from "./ink.ts";
import { mergeLines, type LineAsk, type MergedLines } from "./lines.ts";
import { filledCols, nowOf, partsOf, type PartDiff } from "./parts.ts";
import type { FrameWhy } from "./frames.ts";
import { lostIn, strayIn } from "./lost.ts";
import { Runs } from "./runs.ts";
import { draggedColumns, freeTableName, renamedTable } from "./tables.ts";
import { joinThings } from "./things.ts";
import { holds, typedIn, type Typed } from "./typed.ts";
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
/** One thing beside the cells that both sides changed: a look, a rule, a comment, a name, a sheet's own line. */
export interface ThingClash {
  readonly item: string;
  readonly of: "thing";
  /** What `now` did to it, by itemOf between base and now; null for something of it that no word is for. */
  readonly its: string | null;
  /** Where it is in the file made; no sheet for a name. */
  readonly sheet: SheetKey | null;
  readonly over: readonly Area[];
  readonly stands: "now" | "theirs";
}
/** A cell, a line of either axis (the other 0), some cells of a row, or a sheet (both 0); of an order, the lines that stand in it. */
export interface Spot {
  readonly sheet: SheetKey;
  readonly row: number;
  readonly col: number;
  /** The last column of those cells of a row. */
  readonly to?: number;
  /** The last of those lines. */
  readonly last?: number;
}
/** A change of `theirs` that is not in the file made. */
export interface LeftOut {
  readonly item: string;
  readonly sheet: SheetKey | null;
  readonly at: Spot | null;
  readonly why: RefusalReason | "formula_unread" | "kept_cell" | "under_merge" | "pivot_made" | "chart_sheet" | "block_moved" | FrameWhy;
}

export interface JoinAsk {
  readonly base: HolderBook;
  readonly theirs: HolderBook;
  readonly now: HolderBook;
  readonly prefer: "now" | "theirs";
  /** Whether a change of `theirs` is to come over, by itemOf. */
  readonly wants: (item: string) => boolean;
  /** Whether all of them are. */
  readonly isAll: boolean;
  /** Leaves out what `theirs` did in blocks of columns whose rows went by themselves (JoinMade.hasBlocks), and tells it. */
  readonly leavesBlocks?: boolean;
  readonly reckoning: Reckoning | null;
}
export interface JoinMade {
  readonly book: HolderBook;
  readonly clashes: readonly (JoinClash | ThingClash)[];
  readonly left: readonly LeftOut[];
  /** Values that a side has and neither took out, and that stand nowhere in the file made (lost.ts): a fault, but where a clash tells them. */
  readonly lost: readonly string[];
  /** Values that `theirs` typed and that stand in another row than there, likewise. */
  readonly strays: readonly string[];
  /** How the formulas that read changes of both sides were worked out; null where there were none. */
  readonly recalc: RecalcFacts | null;
  /** Whether the rows of some columns went by themselves, on a side or in the file made, on a sheet that all three have. */
  readonly hasBlocks: boolean;
  /** What `theirs` did, as it was found. */
  readonly did: BookDiff;
  /** What `now` did. */
  readonly meanwhile: BookDiff;
}

const OP = 0 as OpId;
const spot = (sheet: SheetKey, row = 0, col = 0): Spot => ({ sheet, row, col });

/** Columns of a sheet whose rows are joined by themselves: all of them, but where a side moved those of some. */
interface Part extends PartDiff {
  readonly rows: MergedLines;
  /** The base's rows and columns that `theirs` took out and that stand, as `now` typed on them. */
  readonly kept: Readonly<Record<"rows" | "cols", ReadonlySet<number>>>;
  /** `theirs` put its rows in an order that does not come over. */
  readonly isUnordered: boolean;
}
/** A sheet all three files have. */
interface Trio {
  readonly t: SheetDiff;
  readonly n: SheetDiff;
  /** The sheet's own rows: those of the first part. */
  readonly rows: MergedLines;
  readonly cols: MergedLines;
  readonly parts: readonly Part[];
}

/** One try, which stops at the first change that cannot be made. */
class Stop extends Error {
  readonly left: LeftOut;
  constructor(left: LeftOut) {
    super(typeof left.why === "string" ? left.why : left.why.code);
    this.left = left;
  }
}

/** Blocks of columns that cannot be joined by themselves. */
class Unparted extends Error {}

export async function joinBooks(ask: JoinAsk): Promise<JoinMade> {
  const [did, meanwhile] = [diffBooks(ask.base.model, ask.theirs.model), diffBooks(ask.base.model, ask.now.model)];
  const hasBlocks = [did, meanwhile].some((d) => d.sheetsKept.some((s) => s.strips.length > 0));
  let { leavesBlocks = false } = ask;
  const left: LeftOut[] = leavesBlocks ? inBlocks(did, meanwhile, ask.wants) : [];
  /** Sheets whose lines all stay as `now` has them. */
  const stays = new Set<SheetKey>();
  for (;;) {
    const skipped = new Set(left.map((l) => l.item));
    try {
      const j = new Joiner({ ...ask, leavesBlocks, stays, wants: (item) => ask.wants(item) && !skipped.has(item) }, did, meanwhile);
      const made = j.made();
      const told = { clashes: j.clashes, left: [...left, ...j.left], did, meanwhile, hasBlocks: hasBlocks || j.isParted };
      if (made === ask.now) return { ...told, book: made, lost: [], strays: [], recalc: null };
      const { book: whole, recalc } = await valued(made, ask.now, ask.theirs, ask.base, ask.reckoning);
      const book = charted(whole, ask.now);
      const typedBy = (d: BookDiff, wants: JoinAsk["wants"]) => d.sheetsKept.map((s) => ({ s, at: typedIn(s, undefined, wants).map((w) => w.at) }));
      const [typed, own] = [typedBy(did, ask.wants), typedBy(meanwhile, () => true)];
      const signs = typed.flatMap(({ s, at }) => at.flatMap(({ row, col }) => { const c = s.now.cells.get(row, col); return c === undefined || c.formula !== null ? [] : [signOf(c)]; }));
      const { words, texts, fewer } = lostIn({ base: ask.base.model, theirs: ask.theirs.model, now: ask.now.model, made: book.model }, ask.isAll ? null : signs);
      const strays = [...typed.flatMap(({ s, at }) => strayIn(s.now, at, book.model, fewer.now)), ...own.flatMap(({ s, at }) => strayIn(s.now, at, book.model, fewer.theirs))].filter((w) => !words.includes(w));
      return { ...told, book: texts ? withoutOldTexts(book, ask.now) : book, lost: words, strays, recalc };
    } catch (error) {
      if (error instanceof Unparted && !leavesBlocks) {
        leavesBlocks = true;
        left.push(...inBlocks(did, meanwhile, ask.wants).filter((l) => !skipped.has(l.item)));
        continue;
      }
      if (!(error instanceof Stop)) throw error;
      // Where it is not that one change alone, what `theirs` did to the lines and cells of the sheet stays out.
      const { item, sheet } = error.left;
      if (!skipped.has(item)) {
        left.push(error.left);
        continue;
      }
      if (sheet === null || stays.has(sheet)) throw error;
      stays.add(sheet);
      left.push(...allOn(error.left, did, meanwhile, ask.wants).filter((l) => !skipped.has(l.item)));
    }
  }
}

/** All that `theirs` did to the lines and cells of the sheet that a change could not be made on, as left out for the same reason. */
const allOn = ({ sheet, why }: LeftOut, did: BookDiff, meanwhile: BookDiff, wants: JoinAsk["wants"]): LeftOut[] =>
  did.sheetsKept.filter((t) => meanwhile.sheets.get(t.old.key)?.now.key === sheet).flatMap((t) => {
    const lines = (["rows", "cols"] as const).flatMap((axis) => [
      ...(axis === "rows" ? t.rowsAdded : t.colsAdded).map((n) => itemOf.added(t, axis, n)),
      ...(axis === "rows" ? t.rowsRemoved : t.colsRemoved).map((n) => itemOf.removed(t, axis, n)),
      ...t.sorts[axis].map((r) => itemOf.order(t, axis, r)),
    ]);
    return [...lines, ...t.strips.map((x) => itemOf.strip(t, x)), ...t.cells.filter(isDone).map((c) => itemOf.cell(t, c))].filter(wants).map((item) => ({ item, sheet, at: null, why }));
  });

/** What `theirs` did in the columns of each block that went by itself on either side, as left out. */
const inBlocks = (did: BookDiff, meanwhile: BookDiff, wants: JoinAsk["wants"]): LeftOut[] =>
  did.sheetsKept.flatMap((t) => {
    const its = meanwhile.sheetsKept.find((n) => n.old.key === t.old.key)?.strips ?? [];
    // A row of base is no one row any more in a file whose blocks went by themselves.
    const rows = its.length === 0 ? [] : [...t.rowsRemoved.map((r) => ({ item: itemOf.removed(t, "rows", r), at: null })), ...t.sorts.rows.map((r) => ({ item: itemOf.order(t, "rows", r), at: null }))];
    const cells = t.cells.filter((c) => !c.followed && (t.strips.some((x) => isWithin(x.now, c.is.col)) || its.some((x) => isWithin(x.old, c.was.col))));
    return [...rows, ...t.strips.map((x) => ({ item: itemOf.strip(t, x), at: null })), ...cells.map((c) => ({ item: itemOf.cell(t, c), at: spot(t.now.key, c.is.row, c.is.col) }))].filter(({ item }) => wants(item)).map((x): LeftOut => ({ ...x, sheet: t.now.key, why: "block_moved" }));
  });

/** The file with each chart that reads another row than in `now` showing what stands there: a chart keeps the words and figures it drew. */
function charted(book: HolderBook, now: HolderBook): HolderBook {
  const isOther = (ref: string | null): boolean => {
    const of = ref === null ? null : refCells(book.model, ref);
    const was = of === null ? undefined : now.model.sheets.find((s) => s.key === of.sheet.key)?.cells;
    return of !== null && of.cells.some((c) => of.sheet.cells.same(c.row) !== was?.same(c.row) || was?.same(c.row) === undefined);
  };
  const r = storedAnew(book, (chart) => chart.series.some((s) => [s.name, s.categories, s.values].some(isOther)));
  return typeof r === "string" ? book : r.book;
}

/** The file without the texts that no cell reads any more: what somebody took out is in none of its parts. */
function withoutOldTexts(book: HolderBook, now: HolderBook): HolderBook {
  const edit = blankOrphanStrings(now, book);
  const r = edit === null ? null : replaceParts(book.doc, [edit]);
  // No cell reads them, so the model is what it was.
  return r?.ok === true ? { doc: r.doc, model: book.model } : book;
}

/** What a side did to a cell, or to a formula that follows lines which that side put in or took out. */
const isDone = (c: CellDiff): boolean => !c.followed || c.grew !== null;
const cellsOf = (s: SheetModel, r: number): readonly CellModel[] => s.cells.row(r);

class Joiner {
  readonly clashes: (JoinClash | ThingClash)[] = [];
  readonly left: LeftOut[] = [];
  readonly #ask: JoinAsk;
  readonly #stays: ReadonlySet<SheetKey>;
  readonly #did: BookDiff;
  readonly #meanwhile: BookDiff;
  #book: HolderBook;
  /** The words of `theirs` that have looks of their own. */
  readonly #runs: Runs;
  /** The sheets that `theirs` put in, by their keys there. */
  readonly #added = new Map<SheetKey, { readonly key: SheetKey; readonly name: string }>();
  readonly #trios: Trio[] = [];
  /** The names in the whole sheet of what a part of it differs in. */
  readonly #told = new Map<string, readonly string[]>();
  #unsaid: readonly Unsaid[] | null = null;
  readonly #notes: { readonly sheet: SheetDiff; readonly item: string; readonly at: Typed["at"] }[] = [];
  /** What the tables of each version, by their names in lower case, are called in the file made. */
  readonly #tables = { theirs: new Map<string, string>(), now: new Map<string, string>(), base: new Map<string, string>() };

  constructor({ stays, ...ask }: JoinAsk & { readonly stays: ReadonlySet<SheetKey> }, did: BookDiff, meanwhile: BookDiff) {
    this.#stays = stays;
    this.#ask = { ...ask, wants: (item) => (this.#told.get(item) ?? [item]).some(ask.wants) };
    this.#did = did;
    this.#meanwhile = meanwhile;
    this.#book = ask.now;
    this.#runs = new Runs(ask.theirs);
  }

  made(): HolderBook {
    this.#sheets();
    this.#tableNames();
    for (const t of this.#did.sheetsKept) {
      const n = this.#meanwhile.sheetsKept.find((s) => s.old.key === t.old.key);
      if (n === undefined || !this.#book.model.sheets.some((s) => s.key === n.now.key)) continue;
      const all = this.#ask.leavesBlocks === true ? [{ block: null, t, n }] : partsOf(this.#did, this.#meanwhile, t, n, this.#told);
      if (all === null) throw new Unparted();
      const keptCols = new Set<number>();
      const cols = this.#lines({ block: null, t, n }, { t, n }, "cols", keptCols, STILL.at);
      const parts = all.map((p): Part => { const kept = new Set<number>(); const rows = this.#lines(p, { t, n }, "rows", kept, cols.ofNow); return { ...p, rows, kept: { rows: kept, cols: keptCols }, isUnordered: this.#isUnordered(p.t, rows) }; });
      const [first] = parts;
      if (first === undefined) continue;
      const trio = { t, n, rows: first.rows, cols, parts };
      this.#trios.push(trio);
      for (const p of parts) this.#noted(p, cols);
      this.#moved(trio, first);
    }
    for (const x of this.#trios) for (const p of x.parts) if (p.block !== null) this.#placed(x, p);
    this.#cells();
    this.#formulas();
    const { theirs, now, prefer, wants } = this.#ask;
    const things = joinThings({
      book: this.#book,
      base: this.#ask.base,
      theirs,
      now,
      did: this.#did,
      meanwhile: this.#meanwhile,
      prefer,
      wants,
      trios: this.#trios.map((x) => {
        const at = (col: number): Part | undefined => x.parts.find((p) => p.t.part?.isIn(col) !== false);
        return { ...x, isFresh: (row, col) => at(col)?.rows.fresh.has(row) === true, rowPutIn: (row, col) => { const p = at(col); return p === undefined || p.t.map.rows.from(row) !== null ? null : this.#named(itemOf.added(p.t, "rows", row)); } };
      }),
      added: new Map([...this.#added].flatMap(([its, to]) => (this.#ask.now.model.sheets.some((s) => s.key === to.key) ? [] : [[its, to.key] as const]))),
      routes: { theirs: this.#routes("theirs"), now: this.#routes("now") },
      before: (s) => this.#before(s),
    });
    this.clashes.push(...things.clashes);
    this.left.push(...things.left);
    return things.book;
  }

  /** Whether the rows of some columns were joined by themselves. */
  get isParted(): boolean {
    return this.#trios.some((x) => x.parts.length > 1);
  }

  /** A name in the whole sheet for what a part of it differs in, as the caller knows it: the first that is asked for. */
  #named(item: string): string {
    const all = this.#told.get(item);
    return all?.find(this.#ask.wants) ?? all?.[0] ?? item;
  }
  #clash(c: JoinClash | ThingClash): void {
    this.clashes.push({ ...c, item: this.#named(c.item) });
  }
  #leave(l: LeftOut): void {
    this.left.push({ ...l, item: this.#named(l.item) });
  }

  // Sheets.

  #sheets(): void {
    for (const s of this.#did.sheetsRemoved) {
      const item = itemOf.sheetRemoved(s);
      const its = this.#meanwhile.sheets.get(s.key)?.now;
      if (its === undefined || !this.#ask.wants(item)) continue;
      const n = this.#meanwhile.sheetsKept.find((x) => x.old.key === s.key);
      const things = n === undefined ? undefined : thingsOf(this.#meanwhile).sheets.get(n);
      const isTyped = n !== undefined && (typedIn(n, things, () => true).length > 0 || sheetTyped(n, things) || this.#isDrawnOn(n));
      if (n !== undefined && (isTyped || isTouched(n) || thingIn(n, things, () => true) !== undefined)) {
        const stands = isTyped ? "now" : this.#ask.prefer;
        this.#clash({ item, of: "sheet", base: spot(s.key), theirs: null, now: spot(its.key), made: stands === "now" ? spot(its.key) : null, stands });
        if (stands === "now") continue;
      }
      const r = deleteStep(this.#book, { op: "delete_sheet", sheet: its.key, expectUsed: usedText(its) }, { id: OP, index: 0 }, true);
      if ("code" in r) throw new Stop({ item: this.#named(item), sheet: its.key, at: null, why: r });
      this.#book = r.book;
    }
    let renames: { readonly item: string; readonly key: SheetKey; readonly to: string }[] = [];
    for (const t of this.#did.sheetsKept) {
      const item = itemOf.sheet(t);
      const its = this.#meanwhile.sheets.get(t.old.key)?.now;
      if (t.old.name === t.now.name || its === undefined || its.name === t.now.name || !this.#ask.wants(item)) continue;
      if (its.name !== t.old.name) {
        const { prefer } = this.#ask;
        this.#clash({ item, of: "sheet", base: spot(t.old.key), theirs: spot(t.now.key), now: spot(its.key), made: spot(its.key), stands: prefer });
        if (prefer === "now") continue;
      }
      renames.push({ item, key: its.key, to: t.now.name });
    }
    while (renames.length > 0) {
      // One whose name another has that is to give it up waits for that; of two that trade theirs one goes by a third meanwhile.
      const names = new Map(this.#book.model.sheets.map((s) => [s.name.toLowerCase(), s.key]));
      const waits = (x: (typeof renames)[number]): boolean => renames.some((y) => y !== x && names.get(x.to.toLowerCase()) === y.key);
      const next = renames.find((x) => !waits(x)) ?? renames[0];
      if (next === undefined) break;
      const isLast = !waits(next);
      const r = renameStep(this.#book, { op: "rename_sheet", sheet: next.key, to: freeName(this.#book.model, next.to) }, { id: OP, index: 0 });
      if ("code" in r) throw new Stop({ item: this.#named(next.item), sheet: next.key, at: null, why: r });
      this.#book = r.book;
      if (isLast) renames = renames.filter((x) => x !== next);
    }
    const back: SheetModel[] = [];
    for (const t of this.#did.sheetsKept) {
      if (this.#meanwhile.sheets.has(t.old.key)) continue;
      const things = thingsOf(this.#did).sheets.get(t);
      const typed = typedIn(t, things, this.#ask.wants)[0]?.item ?? (sheetTyped(t, things) && this.#ask.wants(itemOf.sheet(t)) ? itemOf.sheet(t) : undefined);
      const changed = typed ?? thingIn(t, things, this.#ask.wants);
      if (changed === undefined) continue;
      const stands = typed === undefined ? this.#ask.prefer : "theirs";
      this.#clash({ item: changed, of: "sheet", base: spot(t.old.key), theirs: spot(t.now.key), now: null, made: null, stands });
      if (stands === "theirs") back.push(t.now);
    }
    for (const s of [...this.#did.sheetsAdded.filter((x) => this.#ask.wants(itemOf.sheetAdded(x))), ...back]) {
      if (s.kind !== "worksheet") {
        this.#leave({ item: itemOf.sheetAdded(s), sheet: null, at: null, why: "chart_sheet" });
        continue;
      }
      const has = this.#meanwhile.sheetsAdded.find((x) => (x.name.toLowerCase() === s.name.toLowerCase() || x.name.toLowerCase().startsWith(`${s.name.toLowerCase()} (`)) && isOneSheet(s, x));
      if (has !== undefined) {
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

  /** Whether `now` put a picture or a shape on a sheet, or wrote into one. */
  #isDrawnOn(n: SheetDiff): boolean {
    this.#unsaid ??= unsaidIn(this.#ask.base, this.#ask.now, this.#meanwhile);
    return this.#unsaid.some((u) => u.kind === "pictures" && u.sheet === n.now.name);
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

  #isUnordered(t: SheetDiff, rows: MergedLines): boolean {
    const { prefer, wants } = this.#ask;
    return t.sorts.rows.some((r) => !wants(itemOf.order(t, "rows", r))) || (prefer === "now" && rows.clashes.some((c) => c.kind === "order"));
  }

  /** `whole`: what each side did to the whole sheet; `col`: where a column of `now` stands. */
  #lines({ block, t, n }: PartDiff, whole: Pick<Trio, "t" | "n">, axis: "rows" | "cols", kept: Set<number>, col: Lines["at"]): MergedLines {
    const { prefer, wants } = this.#ask;
    const isRow = axis === "rows";
    // Where `now` typed a cell or two into a blank column, one of `theirs` there comes cell by cell.
    const cellwise = new Set(isRow ? [] : this.#cellwise(t, n));
    // A column that held its heading alone is told by that cell, and is a column all the same where the other side wrote in it.
    const [lone, itsLone] = isRow ? [new Map<number, CellDiff>(), new Map<number, CellDiff>()] : [loneIn(t), loneIn(n)];
    for (const [k, c] of lone) this.#told.set(itemOf.removed(t, "cols", k), [itemOf.cell(t, c)]);
    const [added, removed] = isRow ? [t.rowsAdded, t.rowsRemoved] : [t.colsAdded.filter((c) => !cellwise.has(c)), [...t.colsRemoved, ...lone.keys()]];
    const [isAdded, isRemoved] = [new Set(added), new Set(removed)];
    const most = isRow ? MAX_ROWS : MAX_COLS;
    const end = (s: SheetModel): number => Math.min(most, (isRow ? s.used?.bottom : s.used?.right) ?? 0);
    /** Whether a line holds something; the columns that do are looked for once, where one is asked for. */
    const fills = (s: SheetModel): ((k: number) => boolean) => {
      let cols: ReadonlySet<number> | null = null;
      return (k) => (isRow ? cellsOf(s, k).some(holds) : (cols ??= filledCols(s)).has(k));
    };
    /** One past the last filled line, where nothing stands any more: a line whose cells were emptied still has their looks. */
    const isLastGone = (d: SheetDiff, k: number): boolean => {
      const at = d.map[axis].to(k) ?? 0;
      return at > end(d.now) && !(isRow ? cellsOf(d.now, at).length > 0 : d.now.cells.rowNumbers().some((r) => d.now.cells.get(r, at) !== undefined));
    };
    const by = (typed: readonly Typed[]): ReadonlyMap<number | null, Typed[]> => Map.groupBy(typed, (w) => (isRow ? w.row : w.col));
    const [byTheirs, byNow] = [by(typedIn(t, thingsOf(this.#did).sheets.get(whole.t), wants)), by(typedIn(n, thingsOf(this.#meanwhile).sheets.get(whole.n), () => true))];
    /** A row may be told as one or by its cells: any of them asked for brings the line. */
    const wantsIn = (item: string, s: SheetModel, k: number): boolean => wants(item) || (isRow && cellsOf(s, k).some((c) => wants(itemOf.within(item, c.at.col))));
    const isStill = this.#stays.has(n.now.key);
    const ask: LineAsk = {
      theirs: t.map[axis],
      now: n.map[axis],
      theirsEnd: end(t.now),
      nowEnd: end(n.now),
      fillsTheirs: fills(t.now),
      fillsNow: fills(n.now),
      wantsNew: (k) => !isStill && isAdded.has(k) && wantsIn(itemOf.added(t, axis, k), t.now, k),
      wantsGone: (k) => !isStill && (!isRemoved.has(k) || wantsIn(itemOf.removed(t, axis, k), t.old, k)),
      goneLast: removed.filter((k) => isLastGone(t, k)),
      goneLastNow: (isRow ? n.rowsRemoved : n.colsRemoved).filter((k) => isLastGone(n, k)),
      wantsOrder: (r) => !isStill && wants(itemOf.order(t, axis, t.sorts[axis].find((s) => s.first <= r.first && s.last >= r.last) ?? r)),
      backNow: (isRow ? n.rowsRemoved : [...n.colsRemoved, ...itsLone.keys()]).filter((k) => n.map[axis].to(k) !== null && byTheirs.has(k) && !isRemoved.has(k)),
      typedNow: (k) => byNow.has(k),
      typedTheirs: (k) => byTheirs.has(k),
      alike: (a, b) => lineWord(t, a, isRow, n) === lineWord(n, b, isRow, t),
      wordTheirs: (k) => tellingWord(t, k, isRow, n),
      wordNow: (k) => tellingWord(n, k, isRow, t),
      isTotalTheirs: (k) => isTotal(t.now, k, isRow),
      isTotalNow: (k) => isTotal(n.now, k, isRow),
      prefer,
    };
    const m = mergeLines(ask);
    const line = (s: SheetModel, k: number, at: Lines["at"] = STILL.at): Spot => {
      const [left, right] = block === null || s.used === null ? [null, null] : [at(s.used.left), at(s.used.right)];
      return !isRow ? spot(s.key, 0, k) : left === null || right === null ? spot(s.key, k) : { ...spot(s.key, k, left), to: right };
    };
    const of = isRow ? "row" : "column";
    // The last ones hold nothing any more in `theirs`, and are no lines that went.
    for (const k of removed) if (t.map[axis].to(k) !== null && byNow.has(k) && ask.wantsGone(k)) kept.add(k);
    const met = new Set(m.clashes.flatMap((c) => (c.kind === "gone" ? [c.base] : [])));
    const last = [...kept].filter((k) => !met.has(k));
    for (const c of m.clashes) if (c.kind === "gone" && c.by === "theirs") kept.add(c.base);
    for (const c of [...m.clashes, ...last.map((base) => ({ kind: "gone", by: "theirs", base }) as const)]) {
      if (c.kind === "order") {
        const run = t.sorts[axis].find((s) => s.first <= c.run.first && s.last >= c.run.last) ?? c.run;
        /** The lines of the run where a file has them. */
        const lines = (s: SheetModel, to: Lines["at"], at?: Lines["at"]): Spot => {
          const all = range(run.first, run.last, most).flatMap((k) => to(k) ?? []);
          return { ...line(s, least(all), at), last: mostOf(all) };
        };
        const mine = n.map[axis];
        this.#clash({ item: itemOf.order(t, axis, run), of: "order", base: lines(t.old, STILL.at), theirs: lines(t.now, (k) => t.map[axis].to(k)), now: lines(n.now, (k) => mine.to(k)), made: lines(n.now, (k) => { const is = mine.to(k); return is === null ? null : m.ofNow(is); }, col), stands: prefer });
        continue;
      }
      const [is, was] = [t.map[axis].to(c.base), n.map[axis].to(c.base)];
      if (c.by === "theirs")
        this.#clash({ item: itemOf.removed(t, axis, c.base), of, base: line(t.old, c.base), theirs: null, now: was === null ? null : line(n.now, was), made: was === null ? null : line(n.now, m.ofNow(was) ?? 0, col), stands: "now" });
      else
        for (const [item, w] of new Map((byTheirs.get(c.base) ?? []).map((w) => [w.item, w]))) {
          // A comment or a link is told once it is known where it comes to stand; a line that is new on a blank one took nothing's place.
          if (w.of === "thing") this.#notes.push({ sheet: t, item, at: w.at });
          if (w.of === "thing" || w.of === of) continue;
          // What stands in a new row there, or a new column, had no cell in base.
          const [base, theirs] = [w.of === "cell" ? spot(t.old.key, w.row ?? 0, w.col ?? 0) : null, spot(t.now.key, w.at.row, w.at.col)];
          this.#clash({ item, of: "cell", base, theirs, now: null, made: is === null ? null : line(n.now, m.ofTheirs(is) ?? 0, col), stands: "theirs" });
        }
    }
    return m;
  }

  /** The columns of `theirs` in blank places of the base where `now` typed cells and no column. */
  #cellwise(t: SheetDiff, n: SheetDiff): number[] {
    const typed = new Set(n.cells.flatMap((c) => (c.old === undefined && holds(c.now) ? [c.was.col] : [])));
    return t.colsAdded.filter((c) => typed.has(t.map.cols.from(c) ?? 0));
  }

  /** The comments and links that `theirs` put on a line that `now` took out, each once however many of its lines come back. */
  #noted({ t, n, rows }: Part, cols: MergedLines): void {
    for (const { item, at } of new Map(this.#notes.filter((x) => x.sheet === t).map((x) => [x.item, x])).values()) {
      const [row, col] = [rows.ofTheirs(at.row), cols.ofTheirs(at.col)];
      this.#clash({ item, of: "thing", its: null, sheet: n.now.key, over: row === null || col === null ? [] : [{ top: row, bottom: row, left: col, right: col }], stands: "theirs" });
    }
  }

  /** The rows and columns of the file taken out, put in another order and put in. */
  #moved({ t: whole, n: itsWhole, rows, cols, parts }: Trio, first: Part): void {
    const blocks = parts.flatMap((p) => p.block?.now ?? []);
    const sheet = itsWhole.now.key;
    // What stands over a block of columns goes with the rows of that (#placed).
    const own = blocks.length === 0 ? {} : { moves: (left: number, right: number): boolean => !blocks.some((x) => isWithin(x, left, right)) };
    const change = (axis: "row" | "col", at: number, delta: number, item: string, grow: Grow | null = null): void => {
      const r = applyChange(this.#book, { sheet, axis, at, delta, grow, op: OP, index: 0, breaks: true, keepsSpans: true, ...(axis === "row" ? own : {}) });
      if ("refused" in r) throw new Stop({ item: this.#named(item), sheet, at: axis === "row" ? spot(sheet, at) : spot(sheet, 0, at), why: r.refused });
      this.#book = r.book;
    };
    for (const [axis, m, t, n] of [["row", rows, first.t, first.n], ["col", cols, whole, itsWhole]] as const) {
      const name = axis === "row" ? "rows" : "cols";
      const [map, now] = [t.map[name], n.map[name]];
      for (const d of m.deletes) change(axis, d.first, d.first - d.last - 1, itemOf.removed(t, name, firstOf(d, (k) => now.from(k), axis === "row" ? t.rowsRemoved : t.colsRemoved)));
      for (const o of m.orders) this.#ordered(t, sheet, name, map, o);
      const fresh = [...m.fresh].filter((k) => m.ofTheirs(k) !== null);
      for (const i of m.inserts) {
        // The first of `theirs` that comes to stand there, once the lines put in above it are counted.
        const above = m.inserts.reduce((k, x) => (x.at < i.at ? k + x.count : k), 0);
        const its = fresh.find((k) => m.ofTheirs(k) === i.at + above) ?? 0;
        change(axis, i.at, i.count, itemOf.added(t, name, its), axis === "row" ? underSorted(first, i.at) : null);
      }
    }
  }

  /** A block of columns of `now` with its rows as they come to stand there, and with them all that stands over it or on it. */
  #placed({ rows, cols }: Trio, part: Part): void {
    const { n, rows: own } = part;
    const sheet = n.now.key;
    const made = range(1, n.now.used?.right ?? 0, MAX_COLS).filter((c) => n.part?.isIn(c) === true).flatMap((c) => cols.ofNow(c) ?? []);
    const [left, right] = [Math.min(...made), Math.max(...made)];
    const beside = (at: number, delta: number, grow: Grow | null = null): void => {
      const c = { sheet, axis: "row", at, delta, grow, op: OP, index: 0, breaks: true, keepsSpans: true, moves: (a: number, b: number) => a >= left && b <= right } as const;
      const r = rewriteAll(this.#book, c, true);
      this.#beside("refused" in r ? null : r.edits);
    };
    if (made.length > 0) {
      for (const d of own.deletes) beside(d.first, d.first - d.last - 1);
      for (const { top, order } of own.orders) {
        const s = this.#book.model.sheets.find((x) => x.key === sheet);
        const bottom = top + order.length - 1;
        const to = new Map(order.map((from, k) => [from, top + k]));
        if (s === undefined || s.merges.some((m) => m.left <= right && m.right >= left && m.top <= bottom && m.bottom >= top)) throw new Unparted();
        this.#beside(carriedBeside(this.#book, { sheet: s, top, bottom, left, right, rows: [] }, (row) => to.get(row) ?? row));
      }
      for (const i of own.inserts) beside(i.at, i.count, underSorted(part, i.at));
    }
    // The cells went where the lines of the whole sheet did.
    const cells = n.now.cells.rowNumbers().filter((row) => own.ofNow(row) !== rows.ofNow(row)).flatMap((r) => cellsOf(n.now, r));
    if (cells.some((c) => readOnlyWhy(c) !== null)) throw new Unparted();
    const writes = new Map<string, CellChange>();
    const put = (row: number | null, c: CellModel, change: Omit<CellChange, "at">): void => {
      const col = cols.ofNow(c.at.col);
      if (row !== null && col !== null) writes.set(`${row},${col}`, { at: { sheet, row, col }, ...change });
    };
    for (const c of cells) put(rows.ofNow(c.at.row), c, { xf: 0 as XfIndex, content: { kind: "empty" } });
    const [routes, runs] = [this.#routes("now"), new Runs(this.#ask.now)];
    for (const c of cells) {
      const content = contentOf(c, (stored) => ledFormula(stored, c.at.sheet, routes)?.text ?? null, runs);
      if (content === null) throw new Unparted();
      put(own.ofNow(c.at.row), c, { xf: c.xf, content });
    }
    this.#write([...writes.values()], null, "", true);
  }

  /** What stands beside a block's cells changed with them; null where something of it cannot be. */
  #beside(edits: readonly PartEdit[] | null): void {
    const book = edits === null ? null : written(this.#book, edits, "join_beside");
    if (book === null || "code" in book) throw new Unparted();
    this.#book = book;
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
    if (by === null) throw new Stop({ item: this.#named(item), sheet, at: axis === "rows" ? spot(sheet, o.top) : spot(sheet, 0, o.top), why: r ?? "kept_cell" });
    this.#write(by, null, item, true);
    if (axis === "cols") this.#book = draggedColumns(this.#book, sheet, o.top, o.order);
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
    const runs = new Runs(this.#book);
    const put = (c: CellChange): void => void out.set(`${c.at.row},${c.at.col}`, c);
    for (const c of own) if (!out.has(`${c.at.row},${c.at.col}`)) put({ at: c.at, xf: 0 as XfIndex, content: { kind: "empty" } });
    const still: Route = { to: { key: s.key, name: s.name }, rows: STILL, cols: STILL };
    for (const c of own) {
      const [line, cross] = isRow ? [c.at.row, c.at.col] : [c.at.col, c.at.row];
      // A formula reads its own line where that comes to stand, and all else where it is.
      const own: Lines = { at: (n) => (n === line ? goes(line) : n), span: (a, b) => (a === b && a === line ? [goes(line), goes(line)] : [a, b]), place: (n) => n };
      const routes: Routes = { names: namesOf(this.#book.model), sheets: new Map([[s.key, isRow ? { ...still, rows: own } : { ...still, cols: own }]]) };
      const content = contentOf(c, (stored) => ledFormula(stored, s.key, routes)?.text ?? null, runs);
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
    for (const { t: whole, n: itsWhole, cols, parts } of this.#trios) {
      const to = made(itsWhole.now.key);
      const viaBase = (m: MergedLines, map: AxisMap) => (k: number | null): number | null => {
        const line = k === null ? null : map.to(k);
        return line === null ? null : m.ofNow(line);
      };
      const at = (m: MergedLines, theirs: AxisMap, now: AxisMap): Lines["at"] => {
        const base = viaBase(m, now);
        return of === "now" ? m.ofNow : of === "base" ? base : (k) => m.ofTheirs(k) ?? base(theirs.from(k));
      };
      const own = (p: Pick<Part, "t" | "n">): SheetModel => (of === "now" ? p.n.now : of === "base" ? p.t.old : p.t.now);
      const lines = parts.map((p) => ({ block: p.block, rows: linesBy(at(p.rows, p.t.map.rows, p.n.map.rows), end(own(p), "rows")) }));
      const s = own({ t: whole, n: itsWhole });
      const blocks = lines.flatMap(({ block, rows }) => (block === null ? [] : [{ ...block[of], rows }]));
      sheets.set(s.key, { to, rows: lines[0]?.rows ?? STILL, cols: linesBy(at(cols, whole.map.cols, itsWhole.map.cols), end(s, "cols")), ...(blocks.length === 0 ? {} : { blocks }) });
    }
    if (of === "theirs") for (const [key, to] of this.#added) sheets.set(key, { to, rows: STILL, cols: STILL });
    return { names: namesOf(model), sheets, tables: this.#tables[of] };
  }

  #cells(): void {
    const looks = new Looks(this.#ask.theirs, this.#book);
    const [theirs, now, base] = [this.#routes("theirs"), this.#routes("now"), this.#routes("base")];
    const writes: CellChange[] = [];
    const add = (change: CellChange, item: string, from: Spot): void => {
      const has = this.#book.model.sheets.find((s) => s.key === change.at.sheet)?.cells.get(change.at.row, change.at.col);
      if (has !== undefined && readOnlyWhy(has) !== null) this.#leave({ item, sheet: change.at.sheet, at: from, why: "kept_cell" });
      // Nobody sees what is written under merged cells, but where `theirs` has it there itself.
      else if (change.content !== undefined && change.content.kind !== "empty" && isCovered(this.#book.model.sheets.find((s) => s.key === change.at.sheet), change.at) && !isCovered(this.#ask.theirs.model.sheets.find((s) => s.key === from.sheet), from)) this.#leave({ item, sheet: change.at.sheet, at: from, why: "under_merge" });
      else writes.push(change);
    };
    /** A cell of `theirs` written whole at its place, for a line or a sheet that is new. */
    const whole = (c: CellModel, at: CellAt | null, item: string): void => {
      if (at === null) return;
      const content = contentOf(c, (stored) => ledFormula(stored, c.at.sheet, theirs)?.text ?? null, this.#runs);
      const from = spot(c.at.sheet, c.at.row, c.at.col);
      if (content === null) this.#leave({ item, sheet: at.sheet, at: from, why: "formula_unread" });
      else if (content.kind !== "empty" || c.xf !== 0) add({ at, xf: looks.of(c.xf), content }, item, from);
    };
    for (const { cols, part } of this.#trios.flatMap((x) => x.parts.map((part) => ({ cols: x.cols, part })))) {
      const { t, n, rows } = part;
      const key = n.now.key;
      const place = (row: number, col: number): CellAt | null => {
        const route = theirs.sheets.get(t.now.key);
        const [r, c] = route === undefined ? [null, null] : [rowsOn(route, col).at(row), route.cols.at(col)];
        return r === null || c === null ? null : { sheet: key, row: r, col: c };
      };
      // A column that is new there, not asked for, and that `now` has not either.
      const past = new Set(t.colsAdded.filter((c) => !cols.fresh.has(c) && !this.#ask.wants(itemOf.added(t, "cols", c)) && !n.colsAdded.some((x) => cols.ofNow(x) === cols.ofTheirs(c))));
      for (const r of rows.fresh)
        for (const c of cellsOf(t.now, r)) {
          if (past.has(c.at.col)) continue;
          const [item, own] = [itemOf.added(t, "rows", r), itemOf.within(itemOf.added(t, "rows", r), c.at.col)];
          // A line of base that `now` took out and that stands again is brought whole.
          if (!t.rowsAdded.includes(r) || this.#ask.wants(item) || this.#ask.wants(own)) whole(c, place(r, c.at.col), item);
        }
      // One written on a blank line has the looks that `theirs` gave it: those the blank cells had there are gone.
      for (const r of rows.fresh) {
        const base = t.map.rows.from(r);
        const own = base === null ? null : n.map.rows.to(base);
        if (base === null || own === null || !this.#ask.wants(itemOf.added(t, "rows", r))) continue;
        for (const c of cellsOf(n.now, own)) {
          const [was, is] = [n.map.cols.from(c.at.col), n.map.cols.from(c.at.col) === null ? null : t.map.cols.to(n.map.cols.from(c.at.col) ?? 0)];
          const at = was === null || is === null ? null : place(r, is);
          const { xf } = c;
          if (holds(c) || at === null || was === null || is === null || t.now.cells.get(r, is) !== undefined || t.old.cells.get(base, was) === undefined || lookPairs(this.#meanwhile).changed(xfAt(t.old, { row: base, col: was }), xf).length > 0) continue;
          add({ at, xf: looks.of(xfAt(t.now, { row: r, col: is })), content: { kind: "empty" } }, itemOf.added(t, "rows", r), spot(t.now.key, r, is));
        }
      }
      const news = cols.fresh.size === 0 ? [] : t.now.cells.rowNumbers().filter((r) => !rows.fresh.has(r));
      for (const r of news) for (const c of cellsOf(t.now, r)) if (cols.fresh.has(c.at.col)) whole(c, place(r, c.at.col), itemOf.added(t, "cols", c.at.col));
      const changes = [...t.cells.filter((c) => isDone(c) && !(c.now === undefined && part.kept.cols.has(c.was.col))), ...firstIn(t, this.#cellwise(t, n)), ...emptiedIn(t).filter((c) => !part.kept.rows.has(c.was.row) && !part.kept.cols.has(c.was.col))];
      if (changes.length > 0) this.#changed(part, cols, changes, (c) => place(c.is.row, c.is.col), { theirs, now, base }, looks, add);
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
    part: Part,
    cols: MergedLines,
    changes: readonly (CellDiff & { readonly item?: string })[],
    place: (c: CellDiff) => CellAt | null,
    routes: { readonly theirs: Routes; readonly now: Routes; readonly base: Routes },
    looks: Looks,
    add: (change: CellChange, item: string, from: Spot) => void,
  ): void {
    const { t, n, rows } = part;
    const meanwhile = new Map([...n.cells.filter(isDone), ...firstIn(n, n.colsAdded), ...emptiedIn(n)].map((c) => [`${c.was.row},${c.was.col}`, c]));
    const dressed = lookPairs(this.#did);
    for (const c of changes) {
      // An area that lost lines at its end loses them here as well, once it has those of both sides (#formulas).
      if (c.grew === "shorter") continue;
      if (part.isUnordered && isOfPlace(t, c.now)) continue;
      const item = c.item ?? itemOf.cell(t, c);
      if (!(this.#ask.wants(item) || this.#ask.wants(itemOf.within(item, c.was.col)) || (c.grew !== null && this.#bringsLines())) || rows.fresh.has(c.is.row) || cols.fresh.has(c.is.col)) continue;
      const at = place(c);
      // Its line is gone in `now`: a clash of the line, told there.
      if (at === null) continue;
      const its = meanwhile.get(`${c.was.row},${c.was.col}`);
      const isLed = c.now?.formula == null ? null : ledFormula(c.now.formula.stored, t.now.key, routes.theirs);
      const from = spot(t.now.key, c.is.row, c.is.col);
      // A formula that goes on down its column in every version goes on in the file made, whatever rows went in above it.
      const isRunning = c.now?.formula != null && c.old?.formula != null && c.old.formula.relative === c.now.formula.relative && repeats(t.now, c.now);
      if (isRunning && (its === undefined || its.now?.formula?.relative === c.now?.formula?.relative)) continue;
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
          this.#clash({ item, of: "cell", base: spot(t.old.key, c.was.row, c.was.col), theirs: from, now: spot(n.now.key, its.is.row, its.is.col), made: { ...at }, stands: prefer });
          if (prefer === "now") continue;
        }
      }
      const content: CellContent | null = c.now === undefined ? { kind: "empty" } : contentOf(c.now, () => stored, this.#runs);
      if (content === null) {
        this.#leave({ item, sheet: t.now.key, at: from, why: "formula_unread" });
        continue;
      }
      // Another number format comes with its value, and the whole look with a first or a last one; the rest is told apart.
      const isWhole = c.old === undefined || c.now === undefined;
      const [was, is] = [c.old?.xf ?? xfAt(t.old, c.was), c.now?.xf ?? xfAt(t.now, c.is)];
      const parts = dressed.changed(was, is);
      const had = xfAt(this.#book.model.sheets.find((s) => s.key === at.sheet), at);
      const look = isWhole || parts.every((p) => p === "number") ? looks.onto(had, is, parts) : had;
      // A cell that is not there yet does not take the look of its row or column by itself.
      const isThere = this.#book.model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col) !== undefined;
      add({ at, content, ...(look === had && (isThere || had === 0) ? {} : { xf: look }) }, item, from);
    }
  }

  /**
   * Every formula held against what it is in the versions, once all lines stand where they go. The steps that move lines
   * lead references as Excel does for one person's edit; here two moved lines, and a formula of `theirs` reads what it
   * reads there, one of `now` what it reads there, each with the lines that the other put in at an end of it. One that a
   * column repeats down its rows is repeated on.
   */
  #formulas(): void {
    const isMoved = (m: MergedLines): boolean => m.deletes.length + m.orders.length + m.inserts.length + m.fresh.size > 0;
    const isMovedNow = (s: SheetDiff): boolean => !s.map.rows.same || !s.map.cols.same || s.rowsAdded.length > 0;
    const isGone = this.#ask.now.model.sheets.length > 0 && this.#did.sheetsRemoved.some((s) => this.#ask.wants(itemOf.sheetRemoved(s)));
    const parts = this.#trios.flatMap((x) => x.parts);
    if (!isGone && !this.#trios.some((x) => isMoved(x.cols)) && !parts.some((x) => isMoved(x.rows) || (isMovedNow(x.n) && x.t.cells.some(isDone)) || x.t.cells.some((c) => c.grew === "shorter") || (x.n.cells.some((c) => c.grew === "shorter") && x.t.cells.some(isDone)))) return;
    const [theirs, now, base] = [this.#routes("theirs"), this.#routes("now"), this.#routes("base")];
    const led = (c: CellModel | undefined, routes: Routes) => (c?.formula == null ? null : ledFormula(c.formula.stored, c.at.sheet, routes));
    const growthsIn = (side: "t" | "n", routes: Routes): Growth[] =>
      parts.flatMap((x) => x[side].cells.filter((c) => c.grew === "longer").flatMap((c) => { const [a, b] = [led(c.old, base), led(c.now, routes)]; return a === null || b === null ? [] : (growthsOf(a, b) ?? []); }));
    const [byTheirs, byNow] = [growthsIn("t", theirs), growthsIn("n", now)];
    const { model } = this.#book;
    const here: Routes = { names: namesOf(model), sheets: new Map(model.sheets.map((s) => [s.key, { to: { key: s.key, name: s.name }, rows: STILL, cols: STILL }])) };
    /** A repeated formula, as it is written here, with the whole it reads by "$" over the lines of both sides. */
    const overBoth = (stored: string, on: SheetKey, growths: readonly Growth[]): string => {
      const f = ledFormula(stored, on, here);
      return f === null ? stored : grown(f, growths, true);
    };
    // The last lines that a side took out, where they stood, but those that stand after all.
    const gone = this.#trios.flatMap(({ cols, parts: all }) => all.map(({ t, n, rows, kept }) => {
      const of = (axis: "rows" | "cols", removed: readonly number[], its: readonly number[], m: MergedLines): ReadonlySet<number> =>
        new Set([...removed.filter((k) => !kept[axis].has(k) && this.#ask.wants(itemOf.removed(t, axis, k))), ...its].flatMap((k) => { const at = n.map[axis].to(k); return at === null ? [] : (m.ofNow(at) ?? []); }));
      const own = new Set(range(1, n.now.used?.right ?? 0, MAX_COLS).filter((c) => n.part?.isIn(c) !== false).flatMap((c) => cols.ofNow(c) ?? []));
      // One of two lists side by side may have lost its last row alone.
      const emptied = [...t.cells.filter((c) => c.now === undefined && this.#ask.wants(itemOf.cell(t, c))), ...n.cells.filter((c) => c.now === undefined)];
      const cells = new Set(emptied.flatMap((c) => { const at = nowOf(n, c.was); return at === null ? [] : [`${rows.ofNow(at.row)},${cols.ofNow(at.col)}`]; }));
      return { sheet: n.now.key, cells, isSorted: t.map.rows.reordered.length > 0, isIn: (a: Rect): boolean => n.part === undefined || own.has(a.left), rows: of("rows", t.rowsRemoved, n.rowsRemoved, rows), cols: of("cols", t.colsRemoved, n.colsRemoved, cols) };
    }));
    const sorted = gone.filter((x) => x.isSorted);
    /** A formula over what both sides have, less the lines at its end that are gone. */
    const shortened = (stored: string, on: SheetKey): string => {
      const f = ledFormula(stored, on, here);
      if (f === null) return stored;
      return trimmed(f, (a, axis, line) => {
        const cells = model.sheets.find((s) => s.key === a.sheet)?.cells;
        const across = axis === "rows" ? range(a.left, a.right).map((k) => [line, k] as const) : range(a.top, a.bottom).map((k) => [k, line] as const);
        return gone.some((x) => x.sheet === a.sheet && ((x[axis].has(line) && (axis === "cols" || x.isIn(a))) || across.some((at) => x.cells.has(at.join())))) && !across.some(([row, col]) => holds(cells?.get(row, col)));
      });
    };
    /** The text that both sides have, where it reads what `stored` does but for blank rows: a script writes a wider range than its list. */
    const asWritten = (stored: string, both: string | null, on: SheetKey): string => {
      const [a, b] = [ledFormula(stored, on, here), both === null || both === stored ? null : ledFormula(both, on, here)];
      const isBlank = ({ sheet, top, bottom, left, right }: Rect): boolean => {
        const cells = model.sheets.find((s) => s.key === sheet)?.cells;
        return bottom - top < MOST_BLANK && right - left < MOST_ACROSS && range(top, bottom, MOST_BLANK).every((r) => !range(left, right, MOST_ACROSS).some((c) => holds(cells?.get(r, c))));
      };
      return both !== null && a !== null && b !== null && readsAlike(a, b, isBlank) ? both : stored;
    };
    /** Whether a formula of `theirs` reads a list that it sorted. */
    const readsSorted = (f: Led): boolean => [...f.targets.values()].some(({ rect }) => sorted.some((x) => x.sheet === rect.sheet && x.isIn(rect)));
    const writes: CellChange[] = [];
    for (const { cols, part } of this.#trios.flatMap((x) => x.parts.map((part) => ({ cols: x.cols, part })))) {
      const { t, n, rows } = part;
      const sheet = this.#book.model.sheets.find((s) => s.key === n.now.key);
      if (sheet === undefined) continue;
      /** A formula of a line that one side put in, at its place here. */
      const inNew = (mine: Led, growths: readonly Growth[], c: CellModel, row: number, col: number): string =>
        grownBefore(mine, growths, { sheet: sheet.key, row, col, was: c.at }, (axis, line, over) => {
          const across = axis === "rows" ? range(over.left, over.right).map((k) => sheet.cells.get(line, k)) : range(over.top, over.bottom).map((k) => sheet.cells.get(k, line));
          return across.some((x) => x?.formula != null && areasBefore(x.formula.stored, x.at)[axis]);
        });
      const isNewIn = (d: SheetDiff, c: CellModel): boolean => d.rowsAdded.includes(c.at.row) || d.colsAdded.includes(c.at.col);
      const settle = (row: number | null, col: number | null, stored: string | null): void => {
        const is = row === null || col === null ? undefined : sheet.cells.get(row, col);
        if (is?.formula == null || is.role !== "own" || stored === null || isSpelledAlike(is.formula.stored, stored)) return;
        writes.push({ at: is.at, content: { kind: "formula", stored, ...(is.formula.storage === "array" ? { array: true } : {}) } });
      };
      const [there, itsRoute] = [theirs.sheets.get(t.now.key), now.sheets.get(n.now.key)];
      const [did, meanwhile] = [new Map(t.cells.filter(isDone).map((c) => [`${c.is.row},${c.is.col}`, c])), new Map(n.cells.filter(isDone).map((c) => [`${c.is.row},${c.is.col}`, c]))];
      const settledNow = new Set<string>();
      const [newRows, newCols] = [new Set(t.rowsAdded), new Set(t.colsAdded)];
      // Blocks that went by themselves and are left as `now` has them.
      const isLeft = (col: number): boolean => [...t.strips, ...n.strips].some((x) => isWithin(x.old, col));
      for (const r of t.now.cells.rowNumbers())
        for (const c of cellsOf(t.now, r)) {
          if (c.formula === null || c.role !== "own" || isLeft(t.map.cols.from(c.at.col) ?? 0) || (part.isUnordered && did.has(`${r},${c.at.col}`) && isOfPlace(t, c))) continue;
          const [row, col] = there === undefined ? [null, null] : [rowsOn(there, c.at.col).at(r), there.cols.at(c.at.col)];
          if (row === null || col === null) continue;
          const own = did.get(`${r},${c.at.col}`);
          // A line written on a blank one is new: what the other side wrote there is a line of its own. One that `now` has
          // too is settled with the lines of `now`.
          const isFresh = rows.fresh.has(r) || cols.fresh.has(c.at.col);
          if (!isFresh && (newRows.has(r) || newCols.has(c.at.col))) continue;
          const [wasRow, wasCol] = isFresh ? [null, null] : [t.map.rows.from(r), t.map.cols.from(c.at.col)];
          const was = wasRow === null || wasCol === null ? undefined : t.old.cells.get(wasRow, wasCol);
          const [nowRow, nowCol] = [wasRow === null ? null : n.map.rows.to(wasRow), wasCol === null ? null : n.map.cols.to(wasCol)];
          const its = nowRow === null || nowCol === null ? undefined : n.now.cells.get(nowRow, nowCol);
          if (nowRow !== null && nowCol !== null) settledNow.add(`${nowRow},${nowCol}`);
          if (own !== undefined && own.grew === null && !this.#ask.wants(itemOf.cell(t, own))) continue;
          // One that reads its own row alone, or goes on in its own column, reads as far from its row wherever that stands, and
          // so does one that is filled down a column. Of any other it may be by chance that both sides have it as far, as where
          // each put a row in between two totals. On another sheet its own row is none.
          const isFilled = nextRowOf(c)?.every(([, across]) => across === 0) === true || (was?.formula?.relative === c.formula.relative && repeats(t.now, c));
          const isKept = its?.formula?.relative === c.formula.relative && isFilled && /RC|R\[/u.test(c.formula.relative) && !c.formula.relative.includes("!") && (!READS_ROWS_OVER_IT.test(c.formula.relative) || repeats(t.now, c));
          const isRepeated = isKept || (its?.formula == null && (was !== undefined ? repeats(t.now, c) : goesOnIn(t.now, c, sheet, row, col)));
          const changed = nowRow === null || nowCol === null ? undefined : meanwhile.get(`${nowRow},${nowCol}`);
          const [mine, other] = [led(c, theirs), led(its, now)];
          const both = its?.formula?.stored === c.formula.stored ? c.formula.stored : null;
          // Only `now` changed it: another text, or the same one though the lines it reads moved, as a script leaves it; not
          // one that it filled down once more over a row it put in, as a balance is.
          if (!isKept && own === undefined && changed !== undefined && changed.grew === null) settle(row, col, other === null ? null : grown(other, byTheirs));
          else if (isRepeated) {
            const goesOn = filledFormula(c.formula.stored, t.now.key, r, row, theirs);
            settle(row, col, goesOn === null ? null : overBoth(goesOn, sheet.key, byNow));
          } else if (mine !== null && other !== null && (own === undefined || own.grew !== null) && (changed === undefined || changed.grew !== null)) {
            // One cell of a list that a side sorted: the text stands, as Excel leaves it, and reads what has come there.
            const [a, b] = mine.lost && !other.lost ? [other, other] : other.lost && !mine.lost ? [mine, mine] : [mine, other];
            const whole = united(a, b) ?? (own === undefined && !readsSorted(mine) ? other : mine).text;
            settle(row, col, asWritten(own !== undefined || changed !== undefined ? shortened(whole, sheet.key) : whole, both, sheet.key));
          }
          // What both wrote anew was settled as a clash, or stands as the one side has it.
          else if (changed !== undefined && changed.grew === null && its?.formula?.relative !== c.formula.relative) continue;
          else {
            const had = led(was, base);
            const more = had === null || other === null ? null : growthsOf(had, other);
            settle(row, col, mine === null ? null : isNewIn(t, c) ? inNew(mine, byNow, c, row, col) : grown(mine, [...(more ?? []), ...(was === undefined ? byNow : [])]));
          }
        }
      for (const r of n.now.cells.rowNumbers())
        for (const c of cellsOf(n.now, r)) {
          if (c.formula === null || c.role !== "own" || settledNow.has(`${r},${c.at.col}`) || isLeft(n.map.cols.from(c.at.col) ?? 0)) continue;
          const [row, col] = itsRoute === undefined ? [null, null] : [rowsOn(itsRoute, c.at.col).at(r), itsRoute.cols.at(c.at.col)];
          if (row === null || col === null) continue;
          const mine = led(c, now);
          const goesOn = goesOnIn(n.now, c, sheet, row, col) ? filledFormula(c.formula.stored, n.now.key, r, row, now) : null;
          settle(row, col, goesOn !== null ? overBoth(goesOn, sheet.key, byTheirs) : mine === null ? null : isNewIn(n, c) ? inNew(mine, byTheirs, c, row, col) : grown(mine, byTheirs));
        }
    }
    this.#write(writes, null, "");
  }

  /** What each table is called in the file made: as the side has it that renamed it, or by a free name where two are new. */
  #tableNames(): void {
    const { wants, prefer } = this.#ask;
    const { theirs, now } = this.#tables;
    const fold = (s: string): string => s.toLowerCase();
    const [did, meanwhile] = [thingsOf(this.#did), thingsOf(this.#meanwhile)];
    const news: { readonly table: TableModel; readonly s: SheetDiff | null }[] = [];
    for (const t of this.#did.sheetsKept) {
      const n = this.#meanwhile.sheetsKept.find((s) => s.old.key === t.old.key);
      const [a, b] = [did.sheets.get(t), n === undefined ? undefined : meanwhile.sheets.get(n)];
      const old = new Set<unknown>();
      for (const base of t.old.tables) {
        const [its, own] = [a?.stands.get(base) as TableModel | undefined, b?.stands.get(base) as TableModel | undefined];
        if (its !== undefined) old.add(its);
        if (its === undefined || own === undefined || n === undefined) continue;
        const k = a?.tables.findIndex((x) => x.old === base) ?? -1;
        const isTheirs = fold(its.name) !== fold(base.name) && k >= 0 && wants(itemOf.thing(t, "tables", k)) && (fold(own.name) === fold(base.name) || prefer === "theirs");
        const made = isTheirs ? its.name : own.name;
        theirs.set(fold(its.name), made);
        now.set(fold(own.name), made);
        this.#tables.base.set(fold(base.name), made);
        if (made !== own.name) this.#book = renamedTable(this.#book, n.now.key, own.name, made);
      }
      for (const table of t.now.tables) if (!old.has(table)) news.push({ table, s: n ?? null });
    }
    for (const s of this.#did.sheetsAdded) for (const table of s.tables) news.push({ table, s: null });
    const taken = new Set<string>();
    for (const { table, s } of news) {
      // Both sides made one table of one name on one sheet: it is one.
      const same = s?.now.tables.find((x) => fold(x.name) === fold(table.name) && !s.old.tables.some((o) => meanwhile.sheets.get(s)?.stands.get(o) === x));
      const isOne = same !== undefined && same.range.left === table.range.left && same.range.top === table.range.top;
      const made = isOne || theirs.has(fold(table.name)) ? (theirs.get(fold(table.name)) ?? table.name) : freeTableName(this.#book, table.name, taken);
      taken.add(fold(made));
      theirs.set(fold(table.name), made);
    }
  }

  /** Whether any line that `theirs` put in or took out is to come over: the formulas that read it follow. */
  #bringsLines(): boolean {
    const { wants } = this.#ask;
    return this.#did.sheetsKept.some((s) =>
      (["rows", "cols"] as const).some((axis) => (axis === "rows" ? s.rowsAdded : s.colsAdded).some((n) => wants(itemOf.added(s, axis, n))) || (axis === "rows" ? s.rowsRemoved : s.colsRemoved).some((n) => wants(itemOf.removed(s, axis, n)))),
    );
  }

  /** `areMoved`: the cells are others that come to stand there, so a formula of the same text comes to something else. */
  #write(all: readonly CellChange[], looks: Looks | null, item: string, areMoved = false): void {
    const { doc, model } = this.#book;
    // A formula written as it stands would only lose what it came to.
    const changes = all.filter((c) => {
      if (areMoved) return true;
      const is = c.content?.kind === "formula" ? model.sheets.find((s) => s.key === c.at.sheet)?.cells.get(c.at.row, c.at.col) : undefined;
      return !(is?.formula != null && c.content?.kind === "formula" && isSpelledAlike(is.formula.stored, c.content.stored) && (c.xf === undefined || c.xf === is.xf));
    });
    if (changes.length === 0) return;
    const strings = new StringTable(doc, model);
    const edits = writeCells(doc, model, changes, strings);
    for (const e of [strings.edit(), looks?.writer.edit() ?? null]) if (e !== null) edits.push(e);
    const book = written(this.#book, edits, "join_cells");
    if ("code" in book) throw new Stop({ item: this.#named(item), sheet: null, at: null, why: book });
    this.#book = book;
  }
}

/** Whether a cell is one of merged ones, and not the first of them. */
const isCovered = (s: SheetModel | undefined, { row, col }: { readonly row: number; readonly col: number }): boolean =>
  s?.merges.some((m) => row >= m.top && row <= m.bottom && col >= m.left && col <= m.right && (row !== m.top || col !== m.left)) === true;

/** The look of a place: its cell's, else its row's or its column's. */
const xfAt = (s: SheetModel | undefined, at: { readonly row: number; readonly col: number }): XfIndex => s?.cells.get(at.row, at.col)?.xf ?? s?.rows.get(at.row)?.xf ?? s?.cols.get(at.col)?.xf ?? (0 as XfIndex);

/** An area that begins some rows from the formula's own, as a total's does over its list. */
const READS_ROWS_OVER_IT = /R\[-?\d+\]C(?:\[-?\d+\]|\d*):/u;
/** Whether a column repeats a formula that reads other rows than its own: the cell above or under it has the same. */
function repeats(s: SheetModel, c: CellModel): boolean {
  const own = c.formula?.relative ?? "";
  return /R(?:\[|\d)/u.test(own) && [-1, 1].some((by) => s.cells.get(c.at.row + by, c.at.col)?.formula?.relative === own);
}
/**
 * Whether a formula that one side wrote down a column goes on from row to row there, as a balance does from the one over
 * it, and not from the cell that it read: it reads its own row, the one next to it and what "$" holds, and in the file made,
 * where it stands in `row`, something stands in the row next to it too. One that reads a list elsewhere goes by its cells.
 */
function goesOnIn(s: SheetModel, c: CellModel, made: SheetModel, row: number, col: number): boolean {
  if (!repeats(s, c)) return false;
  return nextRowOf(c)?.every(([down, across]) => holds(made.cells.get(row + down, col + across))) === true;
}
/** So many rows, and columns, of a range are looked at for whether they are blank. */
const MOST_BLANK = 5_000;
const MOST_ACROSS = 64;
const isSpelledAlike = (a: string, b: string): boolean => a === b || a.replace(/\s/gu, "").toUpperCase() === b.replace(/\s/gu, "").toUpperCase();

/** The first of a run of lines whose base line is one that `theirs` took out. */
function firstOf(d: { readonly first: number; readonly last: number }, base: (n: number) => number | null, removed: readonly number[]): number {
  const gone = new Set(removed);
  for (let n = d.first; n <= d.last; n++) {
    const was = base(n);
    if (was !== null && gone.has(was)) return was;
  }
  return base(d.first) ?? 0;
}

/** The columns that held one word alone, a heading, and hold nothing any more, each with that cell. */
function loneIn(d: SheetDiff): ReadonlyMap<number, CellDiff> {
  const isBlank = (s: SheetModel, col: number, but: number): boolean => s.cells.rowNumbers().every((r) => r === but || !holds(s.cells.get(r, col)));
  return new Map(d.cells.flatMap((c) => {
    const to = c.now !== undefined || c.followed || c.old?.input.kind !== "text" ? null : d.map.cols.to(c.was.col);
    return to !== null && !d.colsRemoved.includes(c.was.col) && isBlank(d.old, c.was.col, c.was.row) && isBlank(d.now, to, 0) ? [[c.was.col, c] as const] : [];
  }));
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
function contentOf(c: CellModel, formula: (stored: string) => string | null, runs: Runs): CellContent | null {
  if (c.formula !== null) {
    if (c.role !== "own" || c.formula.storage === "data_table") return null;
    const stored = formula(c.formula.stored);
    return stored === null ? null : { kind: "formula", stored, ...(c.formula.storage === "array" ? { array: true } : {}) };
  }
  const { input } = c;
  // What an array, a table or a pivot of the other file shows is a value here.
  if (input.kind === "empty" && c.cached !== null && c.role !== "own") return c.cached.kind === "number" ? { kind: "number", n: c.cached.n } : c.cached.kind === "text" ? { kind: "text", s: c.cached.s } : c.cached.kind === "bool" ? { kind: "bool", b: c.cached.b } : { kind: "error", e: c.cached.e };
  if (input.kind === "formula") return null;
  const own = input.kind === "text" ? runs.of(c) : undefined;
  return own === undefined || input.kind !== "text" ? input : { ...input, runs: own };
}

function isSameCell(a: CellModel | undefined, fa: string | null, b: CellModel | undefined, fb: string | null): boolean {
  if (!holds(a) || !holds(b)) return !holds(a) && !holds(b);
  if (a.formula !== null || b.formula !== null) return fa !== null && fa === fb;
  return signOf(a) === signOf(b) && sameResult(a.cached, b.cached);
}

/** Whether a side did anything to a sheet but have its results worked out. */
const isTouched = (s: SheetDiff): boolean =>
  s.rowsAdded.length + s.rowsRemoved.length + s.colsAdded.length + s.colsRemoved.length + s.sorts.rows.length + s.sorts.cols.length > 0 || s.cells.some((c) => !c.followed);

const range = (a: number, b: number, most = 64): number[] => Array.from({ length: Math.min(b - a + 1, most) }, (_, k) => a + k);
/**
 * The list that rows put in at `at` come to stand right under, where `now` sorted it and they stood among its rows in
 * `theirs`: what stands over all of it takes them in.
 */
function underSorted({ t, n, rows }: Part, at: number): Grow | null {
  const run = n.sorts.rows.find((r) => { const last = n.map.rows.place(r.last); return last !== null && rows.ofNow(last) === at - 1; });
  if (run === undefined) return null;
  const its = [...rows.fresh].find((r) => rows.ofTheirs(r) === at);
  const [before, after] = its === undefined ? [null, null] : [-1, 1].map((by) => { let r = its + by; while (rows.fresh.has(r)) r += by; return t.map.rows.from(r); });
  const isIn = (r: number | null | undefined): boolean => r != null && r >= run.first && r <= run.last;
  const first = n.map.rows.place(run.first);
  const top = first === null ? null : rows.ofNow(first);
  return top === null || !isIn(before) || !isIn(after) ? null : { first: top, last: at - 1, header: top - 1, filter: true };
}
/** Whether a formula of a sorted list is the one that stood at its place before, as the first of a balance has another than the rest. */
function isOfPlace(t: SheetDiff, c: CellModel | undefined): boolean {
  const col = c === undefined ? null : t.map.cols.from(c.at.col);
  const had = col === null || c === undefined ? undefined : t.old.cells.get(c.at.row, col)?.formula?.relative;
  return c?.formula != null && had === c.formula.relative;
}
/** Whether a line adds up those right before it. */
const isTotal = (s: SheetModel, n: number, isRow: boolean): boolean =>
  (isRow ? cellsOf(s, n) : s.cells.rowNumbers().flatMap((r) => s.cells.get(r, n) ?? [])).some((c) => c.formula !== null && areasBefore(c.formula.stored, c.at)[isRow ? "rows" : "cols"]);

/** Whether a side gave a sheet another name, or words to print on its pages. */
const sheetTyped = (s: SheetDiff, things: ThingsDiff | undefined): boolean =>
  s.old.name !== s.now.name || things?.shown.some((x) => x.key !== "area" && typeof x.is === "string" && x.is !== "") === true;

/** The first thing that a side put on a sheet beside its cells, or changed there, by itemOf: a comment, a chart, a rule, a look. */
function thingIn(s: SheetDiff, t: ThingsDiff | undefined, wants: (item: string) => boolean): string | undefined {
  if (t === undefined) return undefined;
  const all: readonly (readonly [string, readonly { readonly grew?: true }[]])[] = [["notes", t.notes.map(() => ({}))], ["charts", t.charts], ["tables", t.tables], ["colours", t.colours], ["lists", t.lists], ["merges", t.merges], ["links", t.links], ["filter", t.filter === null ? [] : [t.filter]], ["looks", t.looks.map(() => ({}))]];
  return all.flatMap(([kind, list]) => list.flatMap((x, k) => { const item = itemOf.thing(s, kind, k); return x.grew !== true && wants(item) ? [item] : []; }))[0];
}

/**
 * The first cells that a side wrote into blank columns of the base, `cols` of its own, each as a cell that was not there:
 * the other side may have written one there too.
 */
function firstIn(s: SheetDiff, cols: readonly number[]): (CellDiff & { readonly item: string })[] {
  const news = new Set(s.rowsAdded);
  const own = cols.flatMap((n) => { const base = s.map.cols.from(n); return base === null ? [] : [[n, base] as const]; });
  if (own.length === 0) return [];
  return s.now.cells.rowNumbers().flatMap((r) => {
    const row = news.has(r) ? null : s.map.rows.from(r);
    if (row === null) return [];
    return own.flatMap(([n, col]) => {
      const c = s.now.cells.get(r, n);
      return holds(c) ? [{ old: undefined, now: c, was: { row, col }, is: { row: r, col: n }, followed: false, grew: null, emptied: false, item: itemOf.added(s, "cols", n) }] : [];
    });
  });
}

