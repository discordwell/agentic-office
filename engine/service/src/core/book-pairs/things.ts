// What two versions of a sheet differ in beside what its cells hold: looks, widths, hidden lines, merged cells, filters,
// rules, comments, links, tables and charts, each held against the one it was wherever its cells went. A range that got
// longer or shorter with the lines under it only followed them.
import { tokenizeFormula } from "../formula/index.ts";
import { MAX_COLS, MAX_ROWS, type Area, type PartName, type XfIndex } from "@agentic-office/types";
import { rowsNotIn, xfsIn, type CellModel, type ChartModel, type ConditionalFormat, type DefinedName, type Hyperlink, type Note, type SheetArea, type SheetModel, type StyleTable, type TableModel, type Validation, type WorkbookModel } from "../sml/index.ts";
import { isUnder, mergesIn, type BookDiff, type SheetDiff } from "./diff.ts";
import { isOneTable } from "../sml/classes.ts";
import { FormulaReader, linesNow } from "./formulas.ts";
import { rising } from "./line-map.ts";
import { lookPairs, partsOf } from "./look-pairs.ts";
import { lookOf } from "./looks.ts";
import { isDrawnAlike, sheetSettings, type SettingDiff } from "./settings.ts";
import { inverseMap, isWithin, rowsOf, rowsOfNow, type SheetMap } from "./sheet-map.ts";
import { textSign } from "./signs.ts";

/** One thing in both files, null where it is not in one of them; `grew`: only its cells are more or fewer, with their lines. */
export interface Both<T> {
  readonly old: T | null;
  readonly now: T | null;
  readonly grew?: true;
}
export interface LookDiff {
  /** The cells in the newer sheet, all of one look before and of one now, and the first and last of them in the older. */
  readonly now: Area;
  readonly old: Area;
  readonly was: XfIndex;
  readonly is: XfIndex;
}
/** The size of a line in both sheets, or whether it is hidden. */
export interface LineDiff<T> {
  readonly old: number;
  readonly now: number;
  readonly was: T;
  readonly is: T;
}
/** Lines that follow one another in both sheets, all hidden now or all shown again. */
export interface HiddenDiff {
  readonly old: number;
  readonly now: number;
  readonly count: number;
  readonly hidden: boolean;
}
export interface ThingsDiff {
  readonly looks: readonly LookDiff[];
  readonly widths: readonly LineDiff<number>[];
  /** Heights that somebody set; null for a row as tall as its text. */
  readonly heights: readonly LineDiff<number | null>[];
  readonly hidden: { readonly rows: readonly HiddenDiff[]; readonly cols: readonly HiddenDiff[] };
  readonly merges: readonly Both<Area>[];
  readonly filter: Both<Area> | null;
  readonly colours: readonly Both<ConditionalFormat>[];
  readonly lists: readonly Both<Validation>[];
  /** The comments of one cell, the first one first. */
  readonly notes: readonly { readonly old: readonly Note[]; readonly now: readonly Note[] }[];
  readonly links: readonly Both<Hyperlink>[];
  readonly tables: readonly Both<TableModel>[];
  readonly charts: readonly Both<ChartModel>[];
  /** How it shows and prints: whether it is hidden, its panes, its pages. */
  readonly shown: readonly SettingDiff[];
  /** Lines of the older sheet that went from the end of the filled ones and left nothing at their places, not a look. */
  readonly bare: { readonly rows: readonly number[]; readonly cols: readonly number[] };
  /** What each thing of the older sheet that the newer has too is there, changed or not. */
  readonly stands: ReadonlyMap<unknown, unknown>;
}

/** An area where it stands in the newer sheet; null where none of it is there. */
function areaNow(map: SheetMap, a: Area): Area | null {
  const [rows, cols] = [a.top === 1 && a.bottom === MAX_ROWS ? ([1, MAX_ROWS] as const) : linesNow(rowsOf(map, a.left, a.right), a.top, a.bottom), a.left === 1 && a.right === MAX_COLS ? ([1, MAX_COLS] as const) : linesNow(map.cols, a.left, a.right)];
  return rows === null || cols === null ? null : { top: rows[0], bottom: rows[1], left: cols[0], right: cols[1] };
}
/** The area without the lines at its ends that are gone, one past the last line of a sheet too, on whose place nothing stands. */
function within(a: Area, rows: readonly number[], cols: readonly number[]): Area {
  if (rows.length + cols.length === 0) return a;
  const [r, c] = [new Set(rows), new Set(cols)];
  let { top, left, bottom, right } = a;
  while (bottom > top && r.has(bottom)) bottom--;
  while (top < bottom && r.has(top)) top++;
  while (right > left && c.has(right)) right--;
  while (left < right && c.has(left)) left++;
  return { top, left, bottom, right };
}
const isArea = (a: Area | null, b: Area): boolean => a !== null && a.top === b.top && a.bottom === b.bottom && a.left === b.left && a.right === b.right;

/** The areas of a rule, in one order, over one another left out. */
const areasText = (areas: readonly (Area | null)[]): string =>
  areas.flatMap((a) => (a === null ? [] : [`${a.top},${a.left},${a.bottom},${a.right}`])).sort().join(" ");

class Things {
  readonly #d: BookDiff;
  readonly #s: SheetDiff;
  readonly #back: SheetMap;
  readonly #reader: FormulaReader;
  /** Another program wrote the newer file. */
  readonly #isAnew: boolean;
  readonly #stands = new Map<unknown, unknown>();
  #sized: readonly number[] | null = null;
  #ends: Readonly<Record<"rows" | "cols", readonly [ReadonlySet<number>, ReadonlySet<number>]>> | null = null;

  constructor(d: BookDiff, s: SheetDiff, reader: FormulaReader, isAnew: boolean) {
    this.#isAnew = isAnew;
    this.#d = d;
    this.#s = s;
    this.#back = inverseMap(s.map);
    this.#reader = reader;
  }

  /** "same", or "grew" where the areas are the same but for lines new or gone at their ends; else "other". */
  #areas(old: readonly Area[], now: readonly Area[]): "same" | "grew" | "other" {
    const { map, rowsRemoved, colsRemoved, rowsAdded, colsAdded } = this.#s;
    const there = areasText(old.map((a) => areaNow(map, within(a, rowsRemoved, colsRemoved)))) === areasText(now);
    const back = areasText(now.map((a) => areaNow(this.#back, within(a, rowsAdded, colsAdded)))) === areasText(old);
    return there && back ? "same" : there || back ? "grew" : "other";
  }

  /** Each of `old` with the one of `now` that is the same thing: at its own cells, or else by what it says. */
  #paired<T>(old: readonly T[], now: readonly T[], areas: (x: T) => readonly Area[], says: (x: T) => string, isOneAt: (a: T, b: T) => boolean = () => false): Both<T>[] {
    const out: Both<T>[] = [];
    // Most are the same at the same cells: a sheet may have fifty thousand merged ones.
    const at = Map.groupBy(now, (b) => `${says(b)}|${areasText(areas(b))}`);
    const free = new Set(now);
    const left: T[] = [];
    for (const a of old) {
      const same = at.get(`${says(a)}|${areasText(areas(a).map((x) => areaNow(this.#s.map, x)))}`)?.find((b) => free.has(b));
      if (same === undefined) left.push(a);
      else {
        free.delete(same);
        this.#stands.set(a, same);
        if (this.#areas(areas(a), areas(same)) === "grew") out.push({ old: a, now: same, grew: true });
      }
    }
    const words = Map.groupBy(free, says);
    const corner = (x: Area): string => `${x.top},${x.left}`;
    const starting = Map.groupBy(free, (b) => (areas(b)[0] === undefined ? "" : corner(areas(b)[0] as Area)));
    const rest: T[] = [];
    for (const a of left) {
      const [first] = areas(a);
      const is = first === undefined ? null : areaNow(this.#s.map, first);
      const at = (is === null ? [] : (starting.get(corner(is)) ?? [])).filter((b) => free.has(b));
      const here = at.filter((b) => this.#areas(areas(a), areas(b)) !== "other").concat(at.filter((b) => isOneAt(a, b)));
      const b = here.find((x) => says(a) === says(x)) ?? here[0] ?? words.get(says(a))?.find((x) => free.has(x));
      if (b === undefined) rest.push(a);
      else {
        free.delete(b);
        this.#stands.set(a, b);
        out.push(says(a) === says(b) && this.#areas(areas(a), areas(b)) === "grew" ? { old: a, now: b, grew: true } : { old: a, now: b });
      }
    }
    // One whose every cell is gone went with them.
    for (const a of rest) if (areas(a).length === 0 || areas(a).some((x) => areaNow(this.#s.map, x) !== null)) out.push({ old: a, now: null });
    for (const b of free) if (areas(b).length === 0 || areas(b).some((x) => areaNow(this.#back, x) !== null)) out.push({ old: null, now: b });
    return out;
  }

  /** Each look that a cell of a sheet has. */
  static #looksIn(s: SheetModel): XfIndex[] {
    return [...new Set(s.cells.parts.flatMap((p) => (p.columns === undefined ? p.rowNumbers().flatMap((r) => p.row(r).map((c) => c.xf)) : [...xfsIn(p.columns).keys()])))];
  }

  #looks(): LookDiff[] {
    const { old, now, map } = this.#s;
    const [a, b] = [this.#d.old.styles, this.#d.now.styles];
    const looks = lookPairs(this.#d);
    const lineXf = (s: SheetModel, r: number, c: number): XfIndex => s.rows.get(r)?.xf ?? s.cols.get(c)?.xf ?? (0 as XfIndex);
    const changed = new Map(this.#s.cells.filter((c) => !c.followed && c.old !== undefined && c.now !== undefined).map((c) => [`${c.is.row},${c.is.col}`, c]));
    const [newRows, newCols] = [new Set(this.#s.rowsAdded), new Set(this.#s.colsAdded)];
    const [pastRows, past] = [new Set(this.#bare("rows")), new Set(this.#bare("cols"))];
    const found: { row: number; col: number; oldRow: number; oldCol: number; was: XfIndex; is: XfIndex }[] = [];
    const byLine = this.#isAnew ? [] : this.#lineLooks();
    /** Whether the properties `parts` of a look are those of another. */
    const isPart = (parts: readonly string[], is: XfIndex, of: XfIndex): boolean => { const [x, y] = [partsOf(b, is), partsOf(b, of)]; return parts.every((k) => isAlike(x.get(k), y.get(k))); };
    const look = (row: number, col: number, oldRow: number, oldCol: number): void => {
      const [p, q] = [old.cells.get(oldRow, oldCol), now.cells.get(row, col)];
      // A pivot table dresses its own cells, and what stands under a merge nobody sees.
      if (p?.role === "pivot_cell" || q?.role === "pivot_cell" || isUnder(old, { row: oldRow, col: oldCol }) || isUnder(now, { row, col })) return;
      const [was, is] = [p?.xf ?? lineXf(old, oldRow, oldCol), q?.xf ?? lineXf(now, row, col)];
      const parts = looks.changed(was, is);
      if (parts.length === 0) return;
      // The lines round a merge stand on its last cells or on its first, as each program has it.
      const [m, n] = [mergeAt(old, oldRow, oldCol), mergeAt(now, row, col)];
      if (m !== undefined && n !== undefined && isAlikeRound(a, old, m, was, b, now, n, is)) return;
      // Another number format that came with another value is told with the value.
      if (changed.has(`${row},${col}`) && parts.every((p) => p === "number")) return;
      // One that got its first value has the look of the cells beside it, or one that somebody gave it.
      if (!isFilled(p) !== !isFilled(q) && (this.#isAnew || parts.every((x) => x === "number") || isAsBeside(b, now, row, col, is))) return;
      // What a whole column or row was given is told with it.
      if (byLine.some((l) => row >= l.now.top && row <= l.now.bottom && col >= l.now.left && col <= l.now.right && isPart(parts, is, l.is))) return;
      found.push({ row, col, oldRow, oldCol, was, is });
    };
    const { strips } = this.#s;
    const isStill = map.rows.same && map.cols.same && strips.length === 0 && isOneTable(a, b) && !byLine.length;
    // A row that only moved has its looks, where each look it uses is what it was.
    const { apart } = this.#s;
    const [had, has] = isStill ? [rowsNotIn(old.cells, now.cells), rowsNotIn(now.cells, old.cells)] : byLine.length === 0 && Things.#looksIn(now).every((xf) => looks.changed(xf, xf).length === 0) ? [apart.was, apart.now] : [old.cells.rowNumbers(), now.cells.rowNumbers()];
    const gone = had.flatMap((r) => { const to = map.rows.to(r); return to === null || now.cells.row(to).length > 0 ? [] : [to]; });
    for (const row of [...has, ...gone]) {
      const oldRow = map.rows.from(row);
      if (isStill && oldRow !== null) { const own = now.cells.same(row); if (own !== undefined && own === old.cells.same(oldRow)) continue; }
      if (newRows.has(row)) continue;
      const own = strips.flatMap((x) => { const was = x.rows.from(row); return was === null ? [] : old.cells.row(was).filter((c) => isWithin(x.old, c.at.col)); });
      const rest = oldRow === null || pastRows.has(oldRow) ? [] : old.cells.row(oldRow).filter((c) => !strips.some((x) => isWithin(x.old, c.at.col)));
      const cols = new Set([...now.cells.row(row).map((c) => c.at.col), ...[...rest, ...own].flatMap((c) => map.cols.to(c.at.col) ?? [])]);
      for (const col of [...cols].sort((x, y) => x - y)) {
        const [wasRow, oldCol] = [rowsOfNow(map, col).from(row), map.cols.from(col)];
        if (wasRow !== null && !pastRows.has(wasRow) && oldCol !== null && !newCols.has(col) && !past.has(oldCol)) look(row, col, wasRow, oldCol);
      }
    }
    return [...byLine, ...blocksOf(found, (x, y) => lookOf(a, x.was) === lookOf(a, y.was) && lookOf(b, x.is) === lookOf(b, y.is))];
  }

  /** The looks of whole columns and rows, which cells that nobody has filled yet take. */
  #lineLooks(): LookDiff[] {
    const { old, now, map } = this.#s;
    const looks = lookPairs(this.#d);
    const [a, b] = [this.#d.old.styles, this.#d.now.styles];
    const NONE = 0 as XfIndex;
    const of = (axis: "cols" | "rows"): LookDiff[] => {
      const [x, y, m] = [old[axis], now[axis], map[axis]];
      const out: { old: number; now: number; count: number; was: XfIndex; is: XfIndex }[] = [];
      const lines = axis === "rows" && isOneTable(a, b) ? this.#rowsWith() : [...new Set([...y.keys(), ...[...x.keys()].flatMap((k) => m.to(k) ?? [])])].sort((p, q) => p - q);
      for (const n of lines) {
        const was = m.from(n);
        if (was === null || this.#isPast(axis, was, n)) continue;
        const [p, q] = [x.get(was)?.xf ?? NONE, y.get(n)?.xf ?? NONE];
        if (looks.changed(p, q).length === 0) continue;
        const last = out.at(-1);
        if (last !== undefined && last.now + last.count === n && last.old + last.count === was && lookOf(a, last.was) === lookOf(a, p) && lookOf(b, last.is) === lookOf(b, q)) last.count++;
        else out.push({ old: was, now: n, count: 1, was: p, is: q });
      }
      const area = (first: number, count: number): Area => (axis === "cols" ? { top: 1, bottom: MAX_ROWS, left: first, right: first + count - 1 } : { top: first, bottom: first + count - 1, left: 1, right: MAX_COLS });
      return out.map((l) => ({ now: area(l.now, l.count), old: area(l.old, l.count), was: l.was, is: l.is }));
    };
    return [...of("cols"), ...of("rows")];
  }

  /** Whether a line is gone from the end of the filled ones, or new there: nothing at all is at its place on the one side. */
  #isPast(axis: "rows" | "cols", was: number, is: number): boolean {
    const { old, now, rowsRemoved, rowsAdded, colsRemoved, colsAdded } = this.#s;
    this.#ends ??= { rows: [new Set(rowsRemoved), new Set(rowsAdded)], cols: [new Set(colsRemoved), new Set(colsAdded)] };
    const [gone, fresh] = this.#ends[axis];
    return (gone.has(was) && isBare(now, axis, is)) || (fresh.has(is) && isBare(old, axis, was));
  }
  #bare(axis: "rows" | "cols"): number[] {
    const { now, map, rowsRemoved, colsRemoved } = this.#s;
    return (axis === "rows" ? rowsRemoved : colsRemoved).filter((n) => { const to = map[axis].to(n); return to !== null && isBare(now, axis, to); });
  }

  /** The rows of the newer sheet that say something of themselves in one of the two, but for those that are the same. */
  #rowsWith(): readonly number[] {
    if (this.#sized !== null) return this.#sized;
    const { old, now, map } = this.#s;
    const isSame = (n: number): boolean => { const own = map.rows.same ? now.cells.same(n) : undefined; return own !== undefined && own === old.cells.same(n); };
    const gone = [...old.rows.keys()].flatMap((r) => { const to = map.rows.to(r); return to === null || now.rows.has(to) ? [] : [to]; });
    this.#sized = [...now.rows.keys(), ...gone].filter((n) => !isSame(n)).sort((a, b) => a - b);
    return this.#sized;
  }

  #sizes(): Pick<ThingsDiff, "widths" | "heights" | "hidden"> {
    const { old, now, map } = this.#s;
    const widths: LineDiff<number>[] = [];
    const cols: LineDiff<boolean>[] = [];
    const [byOld, byNow] = [old.defaultWidth, now.defaultWidth];
    // Another program rounds each size, and gives those past the last cell sizes of its own.
    const [near, share, points] = this.#isAnew ? [NEAR, NEAR_SHARE, NEAR_POINTS] : [EXACT, 0, EXACT];
    const last = this.#isAnew ? (now.used?.right ?? 0) : Math.max(now.used?.right ?? 0, ...now.cols.keys(), ...[...old.cols.keys()].map((c) => map.cols.to(c) ?? 0));
    for (let n = 1; n <= Math.min(MAX_COLS, last); n++) {
      const was = map.cols.from(n);
      if (was === null || this.#isPast("cols", was, n)) continue;
      const [a, b] = [old.cols.get(was), now.cols.get(n)];
      if ((a?.hidden ?? false) !== (b?.hidden ?? false)) cols.push({ old: was, now: n, was: a?.hidden ?? false, is: b?.hidden ?? false });
      const [x, y] = [a?.size ?? byOld, b?.size ?? byNow];
      // A hidden column has the width it takes when it is shown again, or none.
      const isUnsized = [a, b].some((c) => c?.hidden === true && (this.#isAnew || c.size === 0));
      if (!isUnsized && Math.abs(x - y) > Math.max(near, x * share) && !(a?.size == null && b?.size == null)) widths.push({ old: was, now: n, was: x, is: y });
    }
    const heights: LineDiff<number | null>[] = [];
    const rows: LineDiff<boolean>[] = [];
    for (const n of this.#rowsWith()) {
      const was = map.rows.from(n);
      if (was === null || this.#isPast("rows", was, n)) continue;
      const [a, b] = [old.rows.get(was), now.rows.get(n)];
      if ((a?.hidden ?? false) !== (b?.hidden ?? false)) rows.push({ old: was, now: n, was: a?.hidden ?? false, is: b?.hidden ?? false });
      const [x, y] = [old.heightsByHand.has(was) ? (a?.size ?? null) : null, now.heightsByHand.has(n) ? (b?.size ?? null) : null];
      // One program marks as set by hand what another only notes: the two are held against each other as they stand.
      const [p, q] = [a?.size ?? old.defaultHeight ?? USUAL_HEIGHT, b?.size ?? now.defaultHeight ?? USUAL_HEIGHT];
      if ((x === null && y === null) || Math.abs(p - q) <= Math.max(points, p * share)) continue;
      heights.push({ old: was, now: n, was: x, is: y });
    }
    return { widths, heights: heights.sort((a, b) => a.now - b.now), hidden: { rows: runsOf(rows), cols: runsOf(cols) } };
  }

  /** Whether formulas are the ones they were: "grew" where one only reads lines more or fewer at an end of what it read. */
  #formulas(pairs: readonly (readonly [string, string])[]): Sameness {
    let all: Sameness = "same";
    for (const [old, now] of pairs) {
      const is = old === now ? "same" : this.#reader.sameness(old, this.#s.old.key, now, this.#s.now.key);
      if (is === "other") return "other";
      if (is !== "same") all = "grew";
    }
    return all;
  }

  /** The things that differ, by what `sameness` finds the two of each to be: one that only grew followed its lines. */
  #differing<T>(all: readonly Both<T>[], stood: readonly T[], sameness: (old: T, now: T) => Sameness): Both<T>[] {
    const told = new Map<unknown, Both<T>>(all.flatMap((c) => (c.old === null ? [] : [[c.old, c] as const])));
    const kept = stood.flatMap((old): Both<T>[] => {
      const c = told.get(old);
      const now = this.#stands.get(old) as T | undefined;
      if (now === undefined) return c === undefined ? [] : [c];
      const is = sameness(old, now);
      return is === "other" ? [{ old, now }] : is === "grew" || c?.grew === true ? [{ old, now, grew: true }] : [];
    });
    return [...kept, ...all.filter((c) => c.old === null)];
  }

  #notes(): ThingsDiff["notes"] {
    const { old, now, map } = this.#s;
    const by = (notes: readonly Note[]): Map<string, Note[]> => Map.groupBy(notes, (n) => `${n.at.row},${n.at.col}`);
    const [had, has] = [by(old.notes), by(now.notes)];
    const out: { old: readonly Note[]; now: readonly Note[] }[] = [];
    const met = new Set<string>();
    for (const [, a] of had) {
      const at = a[0]?.at;
      const [row, col] = at === undefined ? [null, null] : [rowsOf(map, at.col).to(at.row), map.cols.to(at.col)];
      if (row === null || col === null) continue;
      const b = has.get(`${row},${col}`) ?? [];
      met.add(`${row},${col}`);
      if (!isSameThread(a, b)) out.push({ old: a, now: b });
    }
    for (const [key, b] of has) {
      const at = b[0]?.at;
      if (met.has(key) || at === undefined || rowsOfNow(map, at.col).from(at.row) === null || map.cols.from(at.col) === null) continue;
      out.push({ old: [], now: b });
    }
    return out;
  }

  diff(): ThingsDiff {
    const { old, now } = this.#s;
    if (old.kind !== "worksheet" || now.kind !== "worksheet") return NOTHING;
    const one = <T>(a: T | null, b: T | null, areas: (x: T) => readonly Area[]): Both<T> | null =>
      this.#paired(a === null ? [] : [a], b === null ? [] : [b], areas, () => "")[0] ?? null;
    const isFilterOfTable = (s: SheetModel, a: Area | null): Area | null => (a !== null && s.tables.some((t) => isArea(t.range, a)) ? null : a);
    return {
      looks: this.#looks(),
      ...this.#sizes(),
      merges: this.#paired(old.merges, now.merges, (m) => [m], () => ""),
      filter: one<Area>(isFilterOfTable(old, old.autoFilter), isFilterOfTable(now, now.autoFilter), (a) => [a]),
      colours: this.#differing(this.#paired(old.conditional, now.conditional, (c) => c.at, coloursSay), old.conditional, (a, b) => this.#colours(a, b)),
      lists: this.#differing(this.#paired(old.validations, now.validations, (v) => v.at, (v) => `${v.type} ${v.listValues?.join() ?? ""}`), old.validations, (a, b) => this.#lists(a, b)),
      notes: this.#notes(),
      links: this.#paired(old.hyperlinks, now.hyperlinks, (h) => [h.at], linkSays).filter((l) => l.grew === true || l.old === null || l.now === null || linkSays(l.old) !== linkSays(l.now)),
      tables: this.#paired(old.tables, now.tables, (t) => [t.range], (t) => t.name.toLowerCase(), (a, b) => a.columns.length === b.columns.length && a.columns.every((c, k) => c.name === b.columns[k]?.name)).filter((t) => t.grew === true || t.old === null || t.now === null || t.old.name !== t.now.name || this.#areas([t.old.range], [t.now.range]) === "other"),
      charts: this.#charts(),
      shown: sheetSettings(old, now, this.#isAnew, (a, b) => this.#areas(a, b), ({ rows, cols }) => ({ rows: rows === 0 ? 0 : (linesNow(this.#s.map.rows, 1, rows)?.[1] ?? 0), cols: cols === 0 ? 0 : (linesNow(this.#s.map.cols, 1, cols)?.[1] ?? 0) })),
      bare: { rows: this.#bare("rows"), cols: this.#bare("cols") },
      stands: this.#stands,
    };
  }

  #colours(old: ConditionalFormat, now: ConditionalFormat): Sameness {
    // Excel has a kind of its own for "not blank", which another program writes as the formula that Excel keeps beside it.
    const isSameRule = (r: ConditionalFormat["rules"][number], s: ConditionalFormat["rules"][number]): boolean =>
      r.fills === s.fills && r.formulas.length === s.formulas.length &&
      (r.formulas.length > 0 && (r.type === "expression" || s.type === "expression") ? lookWords(r.words) === lookWords(s.words) : r.type === s.type && r.operator === s.operator && (r.formulas.length === 0 ? r.words.toLowerCase() === s.words.toLowerCase() : lookWords(r.words) === lookWords(s.words)));
    if (this.#areas(old.at, now.at) === "other" || old.rules.length !== now.rules.length || !old.rules.every((r, k) => { const is = now.rules[k]; return is !== undefined && isSameRule(r, is); })) return "other";
    return this.#formulas(old.rules.flatMap((r, k) => r.formulas.map((f, j) => [f, now.rules[k]?.formulas[j] ?? ""] as const)));
  }

  #lists(old: Validation, now: Validation): Sameness {
    if (old.type !== now.type || this.#areas(old.at, now.at) === "other") return "other";
    // The words that Excel shows beside its cells, line for line however a program breaks them.
    if ([[old.hint, now.hint], [old.error, now.error]].some(([a, b]) => textSign(a ?? "").trim() !== textSign(b ?? "").trim())) return "other";
    if (old.listValues !== null) return old.listValues.join() === now.listValues?.join() ? "same" : "other";
    // Only a rule for figures, days or lengths compares, and only one between two of them has a second.
    const compares = !/^(?:any|list|custom)$/u.test(old.type);
    const by = (v: Validation): string => v.operator ?? "between";
    if (compares && by(old) !== by(now)) return "other";
    return this.#formulas([[old.formula1, now.formula1], ...(compares && /etween$/u.test(by(old)) ? [[old.formula2 ?? "", now.formula2 ?? ""] as const] : [])]);
  }

  #charts(): Both<ChartModel>[] {
    const { old, now } = this.#s;
    const free = new Set(now.charts);
    const out: Both<ChartModel>[] = [];
    type Series = ChartModel["series"][number];
    const series = (x: Series, y: Series): Sameness => this.#formulas([[x.values ?? "", y.values ?? ""], [x.categories ?? "", y.categories ?? ""], [x.name ?? "", y.name ?? ""]]);
    // One program draws the bars first and another the areas: the same series in another order are the same chart.
    const reading = (a: ChartModel, b: ChartModel): Sameness => {
      if (a.series.length !== b.series.length) return "other";
      const found = a.series.map((x) => { const all = b.series.map((y) => series(x, y)); return all.includes("same") ? "same" : all.includes("grew") ? "grew" : "other"; });
      return found.includes("other") ? "other" : found.includes("grew") ? "grew" : "same";
    };
    const reads = (a: ChartModel, b: ChartModel): boolean => reading(a, b) !== "other";
    // A title that the chart takes from a cell or from its series is written out by some programs.
    const isTitle = (a: string | null, b: string | null): boolean => a === b || ((a === null || b === null || a.includes("!") || b.includes("!")) && this.#isAnew);
    // Every program writes a chart's settings its own way.
    const isSame = (a: ChartModel, b: ChartModel): boolean => a.kind === b.kind && isTitle(a.title, b.title) && reads(a, b) && (this.#isAnew || isDrawnAlike(a, b, (x) => areaNow(this.#s.map, x)));
    for (const a of old.charts) {
      const b = [...free].find((x) => isSame(a, x)) ?? [...free].find((x) => reads(a, x)) ?? [...free].find((x) => x.n === a.n);
      if (b === undefined) out.push({ old: a, now: null });
      else {
        free.delete(b);
        this.#stands.set(a, b);
        if (!isSame(a, b)) out.push({ old: a, now: b });
        else if (reading(a, b) === "grew") out.push({ old: a, now: b, grew: true });
      }
    }
    return [...out, ...[...free].map((x) => ({ old: null, now: x }))];
  }
}

type Sameness = "same" | "grew" | "other";
const isFilled = (c: CellModel | undefined): boolean => c !== undefined && (c.input.kind !== "empty" || c.cached !== null);

const NOTHING: ThingsDiff = { looks: [], widths: [], heights: [], hidden: { rows: [], cols: [] }, merges: [], filter: null, colours: [], lists: [], notes: [], links: [], tables: [], charts: [], shown: [], bare: { rows: [], cols: [] }, stands: new Map() };

/** Whether nothing stands on a line, and nobody gave it a size or a look. */
const isBare = (s: SheetModel, axis: "rows" | "cols", n: number): boolean =>
  s[axis].get(n) === undefined && !(axis === "rows" ? s.cells.row(n).length > 0 : s.cells.rowNumbers().some((r) => s.cells.get(r, n) !== undefined));

/** Lines hidden or shown again as runs of those that follow one another. */
function runsOf(lines: readonly LineDiff<boolean>[]): HiddenDiff[] {
  const out: { old: number; now: number; count: number; hidden: boolean }[] = [];
  for (const l of [...lines].sort((a, b) => a.now - b.now)) {
    const last = out.at(-1);
    if (last !== undefined && last.hidden === l.is && last.now + last.count === l.now && last.old + last.count === l.old) last.count++;
    else out.push({ old: l.old, now: l.now, count: 1, hidden: l.is });
  }
  return out;
}

/** Sizes nearer than this are one, as a file writes them. */
const EXACT = 0.005;
/** How near two widths are that two programs give the same column, in characters and as a share. */
const NEAR = 0.35;
const NEAR_SHARE = 0.04;
/** The same of heights, in points, and that of a row nobody gave one. */
const NEAR_POINTS = 1;
const USUAL_HEIGHT = 15;

/** Where a link leads, whichever way a program writes an address, or a place of the workbook. */
function linkSays(h: Hyperlink): string {
  if (!h.external) return `#${h.target.replace(/^#/u, "").replace(/!\$?A\$?1$/iu, "").replaceAll("'", "").toLowerCase()}`;
  const plain = h.target.replaceAll("\\", "/").replace(/\/$/u, "");
  try {
    return decodeURIComponent(plain);
  } catch {
    return plain;
  }
}
/** The look a rule gives, without its test, which its formulas tell. */
const lookWords = (words: string): string => words.replace(/ ?when .*$/su, "").toLowerCase();
const coloursSay = (c: ConditionalFormat): string => c.rules.map((r) => `${lookWords(r.words)} ${r.fills}`).join(";");

/** A thread that another program keeps as one note, under words of Excel's of its own. */
const AS_NOTE = /^\[(?:Threaded comment|Kommentarthread|[^\]]{3,40})\]/u;
/** Whether two names may be one writer's: some programs keep no name, or write one of their own for every note. */
function isSameWriter(a: string, b: string): boolean {
  const [x, y] = [a, b].map((n) => n.replace(/\s+/gu, " ").trim().toLowerCase());
  return x === y || [x, y].some((n) => n === "" || n === "unknown author" || n === "none" || n === "author" || n?.startsWith("tc=") === true);
}
function isSameThread(a: readonly Note[], b: readonly Note[]): boolean {
  const words = (n: Note): string => textSign(n.text).trim();
  if (a.length === b.length && a.every((x, k) => { const y = b[k]; return y !== undefined && words(x) === words(y) && isSameWriter(x.author, y.author); })) return true;
  const [thread, note] = a.some((n) => n.threaded) ? [a, b[0]] : [b, a[0]];
  return thread.some((n) => n.threaded) && note !== undefined && !note.threaded && AS_NOTE.test(note.text) && thread.every((n) => note.text.includes(words(n)));
}

const isAlike = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

/** Whether a cell beside one looks as it does: one typed into a list takes the look of those round it. */
function isAsBeside(styles: StyleTable, s: SheetModel, row: number, col: number, xf: XfIndex): boolean {
  const own = lookOf(styles, xf);
  return [[row - 1, col], [row + 1, col], [row, col - 1], [row, col + 1]].some(([r = 0, c = 0]) => { const x = s.cells.get(r, c); return isFilled(x) && x !== undefined && lookOf(styles, x.xf) === own; });
}

const mergeAt = (s: SheetModel, row: number, col: number): Area | undefined => mergesIn(s).get(row)?.find((m) => m.top === row && m.left === col);

/** Whether two merges look alike, the lines at their right and their foot taken from the cells that stand there. */
function isAlikeRound(a: StyleTable, old: SheetModel, m: Area, was: XfIndex, b: StyleTable, now: SheetModel, n: Area, is: XfIndex): boolean {
  const SIDES = 3;
  const [x, y] = [JSON.parse(lookOf(a, was) || "[]"), JSON.parse(lookOf(b, is) || "[]")] as [unknown[], unknown[]];
  const round = (styles: StyleTable, s: SheetModel, r: Area, own: XfIndex): string => {
    const side = (xf: XfIndex | undefined, k: number): unknown => (xf === undefined ? null : ((JSON.parse(lookOf(styles, xf) || "[]") as unknown[][])[SIDES]?.[k] ?? null));
    const [right, foot] = [s.cells.get(r.top, r.right)?.xf, s.cells.get(r.bottom, r.left)?.xf];
    return JSON.stringify([side(own, 0), side(right, 1) ?? side(own, 1), side(own, 2), side(foot, 3) ?? side(own, 3)]);
  };
  const rest = (z: unknown[]): string => JSON.stringify(z.filter((_, k) => k !== SIDES));
  return rest(x) === rest(y) && round(a, old, m, was) === round(b, now, n, is);
}

interface Found {
  readonly row: number;
  readonly col: number;
  readonly oldRow: number;
  readonly oldCol: number;
  readonly was: XfIndex;
  readonly is: XfIndex;
}
/** The cells as rectangles of one change each, row by row; cells that stood apart before are apart. */
function blocksOf(found: readonly Found[], alike: (a: Found, b: Found) => boolean): LookDiff[] {
  const out: { now: { top: number; left: number; bottom: number; right: number }; old: { top: number; left: number; bottom: number; right: number }; was: XfIndex; is: XfIndex; first: Found }[] = [];
  let open: typeof out = [];
  for (const row of Map.groupBy([...found].sort((a, b) => a.row - b.row || a.col - b.col), (f) => f.row).values()) {
    const runs: typeof out = [];
    for (const f of row) {
      const last = runs.at(-1);
      if (last !== undefined && last.now.right === f.col - 1 && last.old.right === f.oldCol - 1 && alike(last.first, f)) {
        last.now.right = f.col;
        last.old.right = f.oldCol;
      } else runs.push({ now: { top: f.row, left: f.col, bottom: f.row, right: f.col }, old: { top: f.oldRow, left: f.oldCol, bottom: f.oldRow, right: f.oldCol }, was: f.was, is: f.is, first: f });
    }
    const next: typeof out = [];
    for (const r of runs) {
      const above = open.find((o) => o.now.bottom === r.now.top - 1 && o.old.bottom === r.old.top - 1 && o.now.left === r.now.left && o.now.right === r.now.right && alike(o.first, r.first));
      if (above === undefined) {
        out.push(r);
        next.push(r);
      } else {
        above.now.bottom = r.now.bottom;
        above.old.bottom = r.old.bottom;
        next.push(above);
      }
    }
    open = next;
  }
  return out.map(({ now, old, was, is }) => ({ now, old, was, is }));
}

/** A kind of thing that the older file has and the newer, by another program, has none of: that program lost it. */
export type LostKind = "charts" | "tables" | "colours" | "lists" | "notes" | "links" | "names" | "pivots" | "pictures" | "macros";
/** A pivot table: the cells it stands on, and those it counts, null where they are not in the workbook. */
export interface PivotFacts {
  readonly part: PartName;
  readonly at: SheetArea;
  readonly counts: SheetArea | null;
}
export interface BookThings {
  readonly lost: readonly { readonly kind: LostKind; readonly count: number }[];
  readonly sheets: ReadonlyMap<SheetDiff, ThingsDiff>;
  readonly names: readonly Both<DefinedName>[];
  /** The sheet that each file opens on, where it is another one. */
  readonly opens: { readonly old: SheetModel; readonly now: SheetModel } | null;
  /** What pivot tables count, by the cells of the lists. */
  readonly pivots: readonly Both<PivotFacts>[];
  /** Sheets that stand at another place among the others, by their places from 0. */
  readonly places: readonly { readonly sheet: SheetDiff; readonly old: number; readonly now: number }[];
}

/** A sheet that is gone, or new, tells by itself that another one is opened on. */
function opensOn(d: BookDiff): BookThings["opens"] {
  const [old, now] = [d.old.sheets.find((s) => s.key === d.old.opens), d.now.sheets.find((s) => s.key === d.now.opens)];
  const is = old === undefined ? undefined : d.sheets.get(old.key)?.now;
  return old === undefined || now === undefined || is === undefined || is === now || !d.sheetsKept.some((s) => s.now === now) ? null : { old, now };
}

const hasExtended = (m: WorkbookModel): boolean => m.sheets.some((s) => s.conditional.some((c) => c.from === "x14") || s.validations.some((v) => v.from === "x14"));

function lostIn(d: BookDiff): BookThings["lost"] {
  const count = (m: WorkbookModel): Record<LostKind, number> => {
    const all = (of: (s: SheetModel) => number): number => m.sheets.reduce((n, s) => n + of(s), 0);
    const parts = (kinds: readonly string[]): number => m.kept.filter((k) => kinds.includes(k.kind)).length;
    return {
      charts: all((s) => s.charts.length),
      tables: all((s) => s.tables.length),
      colours: all((s) => s.conditional.length),
      lists: all((s) => s.validations.length),
      notes: all((s) => s.notes.length),
      links: all((s) => s.hyperlinks.length),
      names: m.names.filter((n) => !NAMES_OF_ITS_OWN.has(n.builtin) && !n.hidden).length,
      pivots: parts(["pivot_table"]),
      pictures: parts(["image", "drawing"]),
      macros: m.hidden.filter((h) => h.kind === "macros").length,
    };
  };
  const [had, has] = [count(d.old), count(d.now)];
  const out = (Object.keys(had) as LostKind[]).flatMap((kind) => (had[kind] > 0 && has[kind] === 0 ? [{ kind, count: had[kind] }] : []));
  // Rules that Excel keeps apart, as those that read another sheet, go where the others stay.
  const extended = (m: WorkbookModel, of: "conditional" | "validations"): number => m.sheets.reduce((n, s) => n + (s[of] as readonly { readonly from: string }[]).filter((x) => x.from === "x14").length, 0);
  if (!hasExtended(d.now))
    for (const [kind, of] of [["colours", "conditional"], ["lists", "validations"]] as const) {
      const n = extended(d.old, of);
      const mains = (m: WorkbookModel): number => m.sheets.reduce((k, s) => k + s[of].length, 0);
      if (n > 0 && !out.some((l) => l.kind === kind) && mains(d.now) <= mains(d.old) - n) out.push({ kind, count: n });
    }
  return out;
}

/** Whether a name reads a cell by its distance from the one that uses it, so that lines put in or taken out leave its text. */
function isByPlace(formula: string): boolean {
  const t = tokenizeFormula(formula);
  return t.ok && t.tokens.list.some((k) => k.kind === "ref" && ((k.target.kind === "cell" && !(k.target.a.row.abs && k.target.a.col.abs)) || (k.target.kind === "area" && ![k.target.a, k.target.b].every((c) => c.row.abs && c.col.abs))));
}

const NAMES_OF_ITS_OWN: ReadonlySet<string | null> = new Set(["filter_database", "print_titles", "print_area"]);

const pivotsIn = (m: WorkbookModel): PivotFacts[] => m.kept.flatMap((k) => { const [at] = k.occupies; return k.kind !== "pivot_table" || at === undefined ? [] : [{ part: k.part, at, counts: k.reads[0] ?? null }]; });

/** Pivot tables that are new or gone, or that count other cells than the list they counted. */
function pivotsOf(d: BookDiff): Both<PivotFacts>[] {
  const free = new Set(pivotsIn(d.now));
  const out: Both<PivotFacts>[] = [];
  const led = ({ sheet, range }: SheetArea): string | null => {
    const s = d.sheets.get(sheet);
    const area = s === undefined ? null : areaNow(s.map, range);
    return s === undefined || area === null ? null : `${s.now.key} ${area.top},${area.left},${area.bottom},${area.right}`;
  };
  const text = ({ sheet, range: r }: SheetArea): string => `${sheet} ${r.top},${r.left},${r.bottom},${r.right}`;
  for (const a of pivotsIn(d.old)) {
    const on = d.sheets.get(a.at.sheet);
    if (on === undefined) continue;
    const corner = areaNow(on.map, a.at.range);
    const b = [...free].find((x) => x.at.sheet === on.now.key && (corner === null || (x.at.range.top === corner.top && x.at.range.left === corner.left))) ?? [...free].find((x) => x.part === a.part && x.at.sheet === on.now.key);
    if (b === undefined) out.push({ old: a, now: null });
    else {
      free.delete(b);
      if (a.counts === null || b.counts === null ? a.counts !== b.counts : led(a.counts) !== text(b.counts)) out.push({ old: a, now: b });
    }
  }
  return [...out, ...[...free].filter((x) => d.sheetsKept.some((s) => s.now.key === x.at.sheet)).map((now) => ({ old: null, now }))];
}

const THINGS = new WeakMap<BookDiff, BookThings>();
export function thingsOf(d: BookDiff): BookThings {
  const made = THINGS.get(d) ?? thingsIn(d);
  THINGS.set(d, made);
  return made;
}

function thingsIn(d: BookDiff): BookThings {
  const reader = new FormulaReader(d);
  const names = (m: WorkbookModel): DefinedName[] => m.names.filter((n) => !NAMES_OF_ITS_OWN.has(n.builtin) && !n.hidden && !n.name.startsWith("_xl"));
  const free = new Set(names(d.now));
  const changed: Both<DefinedName>[] = [];
  const [first] = d.old.sheets;
  const [firstNow] = d.now.sheets;
  for (const a of names(d.old)) {
    const scope = a.scope === null ? null : (d.sheets.get(a.scope)?.now.key ?? null);
    const b = [...free].find((x) => x.name.toLowerCase() === a.name.toLowerCase() && x.scope === scope);
    if (b === undefined) {
      if (a.scope === null || scope !== null) changed.push({ old: a, now: null });
      continue;
    }
    free.delete(b);
    const same = a.formula === b.formula && (d.sheetsKept.every((s) => s.map.rows.same && s.map.cols.same && s.strips.length === 0) || isByPlace(a.formula)) ? "same" : first === undefined || firstNow === undefined ? "other" : reader.sameness(a.formula, a.scope ?? first.key, b.formula, b.scope ?? firstNow.key);
    if (same === "other") changed.push({ old: a, now: b });
    else if (same !== "same") changed.push({ old: a, now: b, grew: true });
  }
  for (const b of free) if (b.scope === null || !d.sheetsAdded.some((s) => s.key === b.scope)) changed.push({ old: null, now: b });
  const isAnew = JSON.stringify(d.old.savedBy) !== JSON.stringify(d.now.savedBy);
  const lost = isAnew ? lostIn(d) : [];
  const isLost = (kind: LostKind): boolean => lost.some((l) => l.kind === kind);
  const kept = [...d.sheetsKept].map((s) => ({ sheet: s, old: d.old.sheets.indexOf(s.old), now: d.now.sheets.indexOf(s.now) })).sort((a, b) => a.old - b.old);
  // Of two orders the same sheets are told to have moved, whichever is the older.
  const isBack = kept.map((k) => k.sheet.old.name).join("\n") > [...kept].sort((a, b) => a.now - b.now).map((k) => k.sheet.old.name).join("\n");
  const back = [...kept.keys()].sort((a, b) => (kept[a]?.now ?? 0) - (kept[b]?.now ?? 0));
  const inOrder = isBack ? new Set([...rising(back.map((k) => kept[k]?.old ?? 0))].map((k) => back[k])) : rising(kept.map((k) => k.now));
  return {
    sheets: new Map(
      d.sheetsKept.map((s) => {
        const t = new Things(d, s, reader, isAnew).diff();
        const left = <T extends { readonly from: "main" | "x14" }>(all: readonly Both<T>[], kind: LostKind): Both<T>[] => all.filter((x) => x.now !== null || !(isLost(kind) || (isAnew && x.old?.from === "x14" && !hasExtended(d.now))));
        return [s, { ...t, colours: left(t.colours, "colours"), lists: left(t.lists, "lists"), charts: isLost("charts") ? [] : t.charts, tables: isLost("tables") ? [] : t.tables, notes: isLost("notes") ? [] : t.notes, links: isLost("links") ? [] : t.links }] as const;
      }),
    ),
    lost,
    names: isLost("names") ? [] : changed,
    opens: opensOn(d),
    pivots: isLost("pivots") ? [] : pivotsOf(d),
    places: kept.filter((_, k) => !inOrder.has(k)),
  };
}
