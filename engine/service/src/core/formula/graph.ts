// The dependency graph: which cells each formula reads, and which formulas read a cell. A formula whose inputs no
// static graph knows is opaque: OFFSET and INDIRECT, an unparsed formula, a name or a table the workbook does not
// define. The affected set seeds every opaque cell and then closes over readers.
import {
  MAX_COLS,
  MAX_ROWS,
  type CellAt,
  type RangeAt,
  type SheetKey,
} from "@agentic-office/types";
import type { FormulaReading, FormulaRef } from "./types.ts";

export type StructuredRef = Extract<FormulaRef, { readonly kind: "structured" }>;
export interface GraphFormula {
  readonly at: CellAt;
  readonly reading: FormulaReading;
}
export interface GraphName {
  readonly name: string;
  /** null: the workbook's; else the sheet the name is scoped to. */
  readonly scope: SheetKey | null;
  readonly reading: FormulaReading;
}
export interface GraphInput {
  /** Tab order, for the sheets a 3D reference spans. */
  readonly sheets: readonly SheetKey[];
  readonly formulas: Iterable<GraphFormula>;
  readonly names: readonly GraphName[];
  /** The cells a structured reference in the formula at `at` reads; null when no table of that name exists. */
  table(ref: StructuredRef, at: CellAt): readonly RangeAt[] | null;
}
export interface DependencyGraph {
  /** The ranges the formula at `at` reads, names and tables resolved. */
  precedents(at: CellAt): readonly RangeAt[];
  /** The formula cells that read any cell of `of`. */
  dependents(of: RangeAt): readonly CellAt[];
  /** The seeds, and every formula cell that reads one, until none is added; `also` adds a spill's members. */
  closure(seeds: Iterable<CellAt>, also?: (at: CellAt) => Iterable<CellAt>): readonly CellAt[];
  readonly opaque: readonly CellAt[];
  /** Each set of formula cells that read one another through any chain, and each cell alone that names its own; the
   *  cells of each, and the sets by their first cell, in the order the formulas came in. */
  circles(): readonly (readonly CellAt[])[];
}

/** A range this many columns wide or more is checked on every lookup; a narrower one is filed under each of its columns. */
export const WIDE = 32;

const keyOf = (c: CellAt): string => `${String(c.sheet)}!${c.row},${c.col}`;
const overlaps = (r: RangeAt, o: RangeAt): boolean =>
  r.sheet === o.sheet &&
  r.top <= o.bottom &&
  o.top <= r.bottom &&
  r.left <= o.right &&
  o.left <= r.right;

interface Resolved {
  readonly ranges: RangeAt[];
  opaque: boolean;
}

class Resolver {
  private readonly input: Omit<GraphInput, "formulas">;
  private readonly names = new Map<string, GraphName>();
  private readonly positions: ReadonlyMap<SheetKey, number>;

  constructor(input: Omit<GraphInput, "formulas">) {
    this.input = input;
    for (const n of input.names)
      this.names.set(`${n.scope === null ? "" : String(n.scope)}|${n.name.toLowerCase()}`, n);
    this.positions = new Map(input.sheets.map((s, i) => [s, i]));
  }

  private name(name: string, scope: SheetKey, at: CellAt, out: Resolved, seen: Set<string>): void {
    const key = name.toLowerCase();
    const found = this.names.get(`${String(scope)}|${key}`) ?? this.names.get(`|${key}`);
    if (found === undefined || seen.has(key)) {
      out.opaque = true;
      return;
    }
    // `seen` holds the names on the path here, so a name used twice is no cycle.
    seen.add(key);
    this.reading(found.reading, at, out, seen);
    seen.delete(key);
  }

  private threeD(ref: Extract<FormulaRef, { kind: "three_d" }>, out: Resolved): void {
    const x = this.positions.get(ref.sheets[0]);
    const y = this.positions.get(ref.sheets[1]);
    if (x === undefined || y === undefined) {
      out.opaque = true;
      return;
    }
    for (const sheet of this.input.sheets.slice(Math.min(x, y), Math.max(x, y) + 1))
      out.ranges.push({ sheet, ...ref.range });
  }

  private ref(ref: FormulaRef, at: CellAt, out: Resolved, seen: Set<string>): void {
    switch (ref.kind) {
      case "cell":
      case "range":
        out.ranges.push({ sheet: ref.sheet ?? at.sheet, ...ref.range });
        return;
      case "whole_rows":
        out.ranges.push({
          sheet: ref.sheet ?? at.sheet,
          top: ref.first,
          left: 1,
          bottom: ref.last,
          right: MAX_COLS,
        });
        return;
      case "whole_cols":
        out.ranges.push({
          sheet: ref.sheet ?? at.sheet,
          top: 1,
          left: ref.first,
          bottom: MAX_ROWS,
          right: ref.last,
        });
        return;
      case "three_d":
        this.threeD(ref, out);
        return;
      case "structured": {
        const cells = this.input.table(ref, at);
        if (cells === null) out.opaque = true;
        else out.ranges.push(...cells);
        return;
      }
      case "name":
        this.name(ref.name, ref.sheet ?? at.sheet, at, out, seen);
        return;
      case "external":
        return;
    }
  }

  reading(r: FormulaReading, at: CellAt, out: Resolved, seen: Set<string> = new Set()): Resolved {
    if (!r.parsed || r.volatile === "indirect") out.opaque = true;
    const begins = r.refs.map((ref) => {
      const from = out.ranges.length;
      this.ref(ref, at, out, seen);
      return from;
    });
    for (const [looked, summed] of r.sized ?? []) {
      const [a, b] = [begins[looked] ?? 0, begins[summed] ?? 0];
      const [like, own] = [out.ranges[a], out.ranges[b]];
      if (like === undefined || own === undefined) continue;
      const bottom = Math.min(MAX_ROWS, Math.max(own.bottom, own.top + like.bottom - like.top));
      const right = Math.min(MAX_COLS, Math.max(own.right, own.left + like.right - like.left));
      if (bottom !== own.bottom || right !== own.right) out.ranges[b] = { ...own, bottom, right };
    }
    return out;
  }
}

interface Entry {
  readonly reader: CellAt;
  /** Its place among all, in which the readers of a cell are given. */
  readonly n: number;
}

/** The formulas that read one range, or one row's cell of a column. */
interface Readers {
  readonly range: RangeAt;
  readonly entries: Entry[];
}

/** What is filed under one column, or of the wide ranges under one sheet: of a list's many formulas that read the same
 *  range the range is held once, and a cell's own readers are found by its row. */
class Filed {
  private readonly rows = new Map<number, Readers>();
  private readonly taller = new Map<string, Readers>();

  add(range: RangeAt, entry: Entry, isWide: boolean): void {
    if (!isWide && range.top === range.bottom) put(this.rows, range.top, range, entry);
    else put(this.taller, `${range.top}:${range.bottom}${isWide ? `:${range.left}:${range.right}` : ""}`, range, entry);
  }

  /** Those with a cell in the rows of `of`, for a column that `of` holds; for wide ranges those that overlap it. */
  over(of: RangeAt, isWide: boolean): Readers[] {
    const out: Readers[] = [];
    if (of.bottom - of.top < this.rows.size) {
      for (let row = of.top; row <= of.bottom; row++) {
        const one = this.rows.get(row);
        if (one !== undefined) out.push(one);
      }
    } else for (const [row, one] of this.rows) if (of.top <= row && row <= of.bottom) out.push(one);
    for (const one of this.taller.values()) if (isWide ? overlaps(one.range, of) : one.range.top <= of.bottom && of.top <= one.range.bottom) out.push(one);
    return out;
  }
}

function put<K>(to: Map<K, Readers>, key: K, range: RangeAt, entry: Entry): void {
  const had = to.get(key);
  if (had === undefined) to.set(key, { range, entries: [entry] });
  else had.entries.push(entry);
}

class Index {
  private readonly narrow = new Map<SheetKey, Map<number, Filed>>();
  private readonly wide = new Map<SheetKey, Filed>();
  private n = 0;

  add(range: RangeAt, reader: CellAt): void {
    const entry = { reader, n: this.n++ };
    if (range.right - range.left >= WIDE) {
      const filed = this.wide.get(range.sheet) ?? new Filed();
      this.wide.set(range.sheet, filed);
      filed.add(range, entry, true);
      return;
    }
    const columns = this.narrow.get(range.sheet) ?? new Map<number, Filed>();
    this.narrow.set(range.sheet, columns);
    for (let col = range.left; col <= range.right; col++) {
      const filed = columns.get(col) ?? new Filed();
      columns.set(col, filed);
      filed.add(range, entry, false);
    }
  }

  /** The readers of `of`, those of a wide range first, then column by column. */
  filed(of: RangeAt): { readonly at: CellAt; readonly col: number }[] {
    const out: { at: CellAt; col: number }[] = [];
    for (const at of inOrder(this.wide.get(of.sheet)?.over(of, true) ?? [], undefined)) out.push({ at, col: 0 });
    const columns = this.narrow.get(of.sheet);
    for (const [col, filed] of columns ?? [])
      if (col >= of.left && col <= of.right) for (const at of inOrder(filed.over(of, false), undefined)) out.push({ at, col });
    return out;
  }

  /** The lists of those that read one cell. */
  listsAt({ sheet, row, col }: CellAt): Readers[] {
    const of = { sheet, top: row, left: col, bottom: row, right: col };
    return [...(this.wide.get(sheet)?.over(of, true) ?? []), ...(this.narrow.get(sheet)?.get(col)?.over(of, false) ?? [])];
  }

  /** The readers of `of`, some more than once: a formula's ranges are filed with one CellAt, so it is its own key (no
   *  text key per hit). `told`: those lists whose readers were all given before, which are passed over from then on. */
  *readers(of: RangeAt, told?: Set<Readers>): Iterable<CellAt> {
    const columns = this.narrow.get(of.sheet);
    yield* inOrder(this.wide.get(of.sheet)?.over(of, true) ?? [], told);
    if (columns === undefined) return;
    const right = Math.min(of.right, MAX_COLS);
    for (let col = of.left; col <= right; col++) yield* inOrder(columns.get(col)?.over(of, false) ?? [], told);
  }
}

type Step = CellAt | Readers;
/** A step's place in Tarjan's walk: the steps that follow it, the next of them to take, and the first open one it comes back to. */
interface Walked {
  readonly at: Step;
  readonly next: readonly Step[];
  k: number;
  readonly n: number;
  low: number;
  isOpen: boolean;
}

/**
 * Tarjan's walk along who reads whom. Each list of readers is a step of its own between a cell and them, so a column
 * that a thousand formulas read is a thousand steps to the list and a thousand from it, not a million.
 */
function circlesOf(formulas: readonly CellAt[], index: Index): CellAt[][] {
  const walked = new Map<Step, Walked>();
  const stack: Walked[] = [];
  const out: CellAt[][] = [];
  const enter = (at: Step): Walked => {
    const next = "entries" in at ? at.entries.map((e) => e.reader) : index.listsAt(at);
    const w = { at, next, k: 0, n: walked.size, low: walked.size, isOpen: true };
    walked.set(at, w);
    stack.push(w);
    return w;
  };
  for (const root of formulas) {
    if (walked.has(root)) continue;
    const path = [enter(root)];
    for (let on = path.at(-1); on !== undefined; on = path.at(-1)) {
      const to = on.next[on.k++];
      const was = to === undefined ? undefined : walked.get(to);
      if (was?.isOpen === true) on.low = Math.min(on.low, was.n);
      if (to !== undefined) {
        if (was === undefined) path.push(enter(to));
        continue;
      }
      path.pop();
      const from = path.at(-1);
      if (from !== undefined) from.low = Math.min(from.low, on.low);
      if (on.low !== on.n) continue;
      const set = stack.splice(stack.lastIndexOf(on));
      for (const w of set) w.isOpen = false;
      if (set.length > 1) out.push(set.flatMap(({ at }) => ("entries" in at ? [] : [at])));
    }
  }
  const place = new Map(out.length === 0 ? [] : formulas.map((f, i) => [f, i] as const));
  const placeOf = (at: CellAt | undefined): number => (at === undefined ? 0 : (place.get(at) ?? 0));
  return out.map((set) => set.toSorted((x, y) => placeOf(x) - placeOf(y))).toSorted((x, y) => placeOf(x[0]) - placeOf(y[0]));
}

/** The readers of several lists, as they were filed. */
function* inOrder(all: readonly Readers[], told: Set<Readers> | undefined): Iterable<CellAt> {
  const lists = told === undefined ? all : all.filter((l) => !told.has(l));
  for (const l of lists) told?.add(l);
  const [only] = lists;
  if (only === undefined) return;
  const entries = lists.length === 1 ? only.entries : lists.flatMap((l) => l.entries).sort((a, b) => a.n - b.n);
  for (const e of entries) yield e.reader;
}

/** What a formula at a cell reads, names and tables resolved, and whether that is all it may read. */
export type RefsResolver = (reading: FormulaReading, at: CellAt) => { readonly ranges: readonly RangeAt[]; readonly isOpaque: boolean };

export function refsResolver(input: Omit<GraphInput, "formulas">): RefsResolver {
  const resolver = new Resolver(input);
  return (reading, at) => {
    const r = resolver.reading(reading, at, { ranges: [], opaque: false });
    return { ranges: r.ranges, isOpaque: r.opaque };
  };
}

/** Formulas filed one by one under what they read. */
export interface FiledReaders {
  /** Those that read a cell of `of`, some more than once: each with the first column of `of` it reads, 0 for a wide range. */
  readers(of: RangeAt): readonly { readonly at: CellAt; readonly col: number }[];
  readonly opaque: readonly CellAt[];
}

export function filedReaders(formulas: Iterable<GraphFormula>, resolved: RefsResolver): FiledReaders {
  const index = new Index();
  const opaque: CellAt[] = [];
  for (const { at, reading } of formulas) {
    const { ranges, isOpaque } = resolved(reading, at);
    if (isOpaque) opaque.push(at);
    for (const r of ranges) index.add(r, at);
  }
  return { readers: (of) => index.filed(of), opaque };
}

export function dependencyGraph(input: GraphInput): DependencyGraph {
  const resolver = new Resolver(input);
  const reads = new Map<string, readonly RangeAt[]>();
  const opaque: CellAt[] = [];
  const index = new Index();
  const formulas: CellAt[] = [];
  for (const f of input.formulas) {
    formulas.push(f.at);
    const r = resolver.reading(f.reading, f.at, { ranges: [], opaque: false });
    reads.set(keyOf(f.at), r.ranges);
    if (r.opaque) opaque.push(f.at);
    for (const range of r.ranges) index.add(range, f.at);
  }
  return {
    precedents: (at) => reads.get(keyOf(at)) ?? [],
    dependents: (of) => [...new Set(index.readers(of))],
    closure(seeds, also) {
      const seen = new Map<string, CellAt>();
      const queue: CellAt[] = [];
      const told = new Set<Readers>();
      const visit = (c: CellAt): void => {
        if (seen.has(keyOf(c))) return;
        seen.set(keyOf(c), c);
        queue.push(c);
      };
      for (const s of seeds) visit(s);
      for (let i = 0; i < queue.length; i++) {
        const c = queue[i] as CellAt;
        for (const d of index.readers({ sheet: c.sheet, top: c.row, left: c.col, bottom: c.row, right: c.col }, told)) visit(d);
        for (const m of also?.(c) ?? []) visit(m);
      }
      return [...seen.values()];
    },
    opaque,
    circles: () => circlesOf(formulas, index),
  };
}
