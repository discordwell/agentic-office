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
}

// A range at most this many columns wide is filed under each of its columns; a wider one is checked on every lookup.
const NARROW = 32;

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
  private readonly input: GraphInput;
  private readonly names = new Map<string, GraphName>();
  private readonly positions: ReadonlyMap<SheetKey, number>;

  constructor(input: GraphInput) {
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
    for (const ref of r.refs) this.ref(ref, at, out, seen);
    return out;
  }
}

interface Entry {
  readonly range: RangeAt;
  readonly reader: CellAt;
}

class Index {
  private readonly narrow = new Map<string, Entry[]>();
  private readonly wide = new Map<SheetKey, Entry[]>();

  add(range: RangeAt, reader: CellAt): void {
    const entry = { range, reader };
    if (range.right - range.left >= NARROW) {
      const list = this.wide.get(range.sheet);
      if (list === undefined) this.wide.set(range.sheet, [entry]);
      else list.push(entry);
      return;
    }
    for (let col = range.left; col <= range.right; col++) {
      const key = `${String(range.sheet)}:${col}`;
      const list = this.narrow.get(key);
      if (list === undefined) this.narrow.set(key, [entry]);
      else list.push(entry);
    }
  }

  /** Each reader once: a formula's ranges are filed with one CellAt, so it is its own key (no text key per hit). */
  readers(of: RangeAt, found: Set<CellAt>): void {
    const add = (e: Entry): void => {
      if (overlaps(e.range, of)) found.add(e.reader);
    };
    for (const e of this.wide.get(of.sheet) ?? []) add(e);
    const right = Math.min(of.right, MAX_COLS);
    for (let col = of.left; col <= right; col++)
      for (const e of this.narrow.get(`${String(of.sheet)}:${col}`) ?? []) add(e);
  }
}

export function dependencyGraph(input: GraphInput): DependencyGraph {
  const resolver = new Resolver(input);
  const reads = new Map<string, readonly RangeAt[]>();
  const opaque: CellAt[] = [];
  const index = new Index();
  for (const f of input.formulas) {
    const r = resolver.reading(f.reading, f.at, { ranges: [], opaque: false });
    reads.set(keyOf(f.at), r.ranges);
    if (r.opaque) opaque.push(f.at);
    for (const range of r.ranges) index.add(range, f.at);
  }
  const dependents = (of: RangeAt): CellAt[] => {
    const found = new Set<CellAt>();
    index.readers(of, found);
    return [...found];
  };
  return {
    precedents: (at) => reads.get(keyOf(at)) ?? [],
    dependents,
    closure(seeds, also) {
      const seen = new Map<string, CellAt>();
      const queue: CellAt[] = [];
      const visit = (c: CellAt): void => {
        if (seen.has(keyOf(c))) return;
        seen.set(keyOf(c), c);
        queue.push(c);
      };
      for (const s of seeds) visit(s);
      for (let i = 0; i < queue.length; i++) {
        const c = queue[i] as CellAt;
        for (const d of dependents({
          sheet: c.sheet,
          top: c.row,
          left: c.col,
          bottom: c.row,
          right: c.col,
        }))
          visit(d);
        for (const m of also?.(c) ?? []) visit(m);
      }
      return [...seen.values()];
    },
    opaque,
  };
}
