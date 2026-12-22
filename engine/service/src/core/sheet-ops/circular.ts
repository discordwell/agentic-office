// circular_reference: a formula the batch writes may not read itself, through any chain of formulas, unless the
// workbook calculates iteratively. The check runs on the draft as the batch wrote it.
import type { RefusalReason } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { addressOf, graphOf, keyOf } from "../calc/index.ts";
import { callsOf, functionName, tokenizeFormula, type DependencyGraph } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";

/** Functions that take a reference for where it is or how big it is, never for its values (Excel reads no cycle). */
const POSITION_ONLY: ReadonlySet<string> = new Set([
  "ROW",
  "ROWS",
  "COLUMN",
  "COLUMNS",
  "AREAS",
  "ISREF",
]);

/**
 * Whether each reference of the cell's formula that covers the cell lies inside a call of POSITION_ONLY: then the
 * formula names itself, as a running count does with ROWS(A$14:A14) in A14, and reads no value of itself.
 */
function namesItselfOnlyForPosition(model: WorkbookModel, at: CellAt): boolean {
  const f = model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col)?.formula;
  if (f == null || !f.parsed) return false;
  const t = tokenizeFormula(f.stored);
  if (!t.ok) return false;
  const list = t.tokens.list;
  const spans = callsOf(list).flatMap((c) => {
    const fn = list[c.func];
    if (fn?.kind !== "func" || !POSITION_ONLY.has(functionName(fn.name))) return [];
    return c.args.map(([a, b]) => [list[a]?.start ?? 0, list[b - 1]?.end ?? 0] as const);
  });
  const covers = f.refs.filter((r) => {
    if (!("sheet" in r) || (r.sheet !== null && r.sheet !== at.sheet)) return false;
    if ("first" in r) return r.kind === "whole_cols" ? at.col >= r.first && at.col <= r.last : at.row >= r.first && at.row <= r.last;
    if (!("range" in r)) return false;
    const { top, bottom, left, right } = r.range;
    return at.row >= top && at.row <= bottom && at.col >= left && at.col <= right;
  });
  return covers.every((r) => spans.some(([a, b]) => r.span[0] >= a && r.span[1] <= b));
}

const readersOf = (graph: DependencyGraph, at: CellAt): readonly CellAt[] =>
  graph.dependents({ sheet: at.sheet, top: at.row, left: at.col, bottom: at.row, right: at.col });

/** One cell's place in Tarjan's walk: its readers, and the next of them to follow. */
interface Frame {
  readonly at: CellAt;
  readonly key: string;
  readonly readers: readonly CellAt[];
  next: number;
}

/** Tarjan's walk over the cells the written ones reach, each cell's readers looked up once. */
class Walk {
  private readonly index = new Map<string, number>();
  private readonly low = new Map<string, number>();
  private readonly stack: CellAt[] = [];
  private readonly open = new Set<string>();
  private readonly selves = new Set<string>();
  /** The cells on a cycle: a strongly connected set of two or more, or a cell reading itself for more than its place. */
  readonly cyclic = new Set<string>();
  /** The cells of each cycle. */
  readonly circles: CellAt[][] = [];
  private readonly graph: DependencyGraph;
  private readonly selfOk: (at: CellAt) => boolean;

  constructor(graph: DependencyGraph, selfOk: (at: CellAt) => boolean) {
    this.graph = graph;
    this.selfOk = selfOk;
  }

  from(root: CellAt): void {
    if (this.index.has(keyOf(root))) return;
    const frames = [this.enter(root)];
    for (let f = frames.at(-1); f !== undefined; f = frames.at(-1)) {
      const n = f.readers[f.next++];
      if (n === undefined) {
        frames.pop();
        this.leave(f, frames.at(-1));
        continue;
      }
      const k = keyOf(n);
      if (k === f.key) {
        if (!this.selfOk(f.at)) this.selves.add(k);
      } else if (!this.index.has(k)) frames.push(this.enter(n));
      else if (this.open.has(k)) this.lower(f.key, this.index.get(k));
    }
  }

  private enter(at: CellAt): Frame {
    const key = keyOf(at);
    const n = this.index.size;
    this.index.set(key, n);
    this.low.set(key, n);
    this.stack.push(at);
    this.open.add(key);
    return { at, key, readers: readersOf(this.graph, at), next: 0 };
  }

  private lower(key: string, to: number | undefined): void {
    this.low.set(key, Math.min(this.low.get(key) ?? 0, to ?? 0));
  }

  private leave(f: Frame, parent: Frame | undefined): void {
    if (parent !== undefined) this.lower(parent.key, this.low.get(f.key));
    if (this.low.get(f.key) !== this.index.get(f.key)) return;
    const set: CellAt[] = [];
    for (let at = this.stack.pop(); at !== undefined; at = this.stack.pop()) {
      this.open.delete(keyOf(at));
      set.push(at);
      if (keyOf(at) === f.key) break;
    }
    if (set.length === 1 && !this.selves.has(f.key)) return;
    this.circles.push(set);
    for (const at of set) this.cyclic.add(keyOf(at));
  }
}

/** The cycle back to `start` that a walk from it finds first, as a refusal, or null. */
function cycleFrom(
  model: WorkbookModel,
  graph: DependencyGraph,
  start: CellAt,
): RefusalReason | null {
  const parent = new Map<string, CellAt | null>([[keyOf(start), null]]);
  const queue: CellAt[] = [start];
  for (let i = 0; i < queue.length; i++) {
    const from = queue[i] as CellAt;
    for (const next of readersOf(graph, from)) {
      if (keyOf(next) === keyOf(start)) {
        if (from === start && namesItselfOnlyForPosition(model, start)) continue;
        const path: CellAt[] = [];
        for (let at: CellAt | null = from; at !== null; at = parent.get(keyOf(at)) ?? null)
          path.unshift(at);
        const cycle = [...path, start].map((c) => addressOf(model, c));
        return { code: "circular_reference", at: addressOf(model, start), cycle };
      }
      if (parent.has(keyOf(next))) continue;
      parent.set(keyOf(next), from);
      queue.push(next);
    }
  }
  return null;
}

/**
 * The first written formula that reads itself, with its cycle, or null. One walk finds the cells on cycles: a walk
 * from each written cell repeats the whole list's work for every row when each row counts ROWS(G$14:G14).
 */
export function circularRefusal(
  model: WorkbookModel,
  written: readonly CellAt[],
): RefusalReason | null {
  if (model.calc.iterate || written.length === 0) return null;
  const graph = graphOf(model);
  const walk = new Walk(graph, (at) => namesItselfOnlyForPosition(model, at));
  for (const at of written) walk.from(at);
  for (const start of written) {
    if (!walk.cyclic.has(keyOf(start))) continue;
    const r = cycleFrom(model, graph, start);
    if (r !== null) return r;
  }
  return null;
}

/** The circles of formulas in a workbook that does not calculate iteratively: the cells of each, that read one another. */
export function circlesIn(model: WorkbookModel): readonly (readonly CellAt[])[] {
  if (model.calc.iterate) return [];
  const walk = new Walk(graphOf(model), (at) => namesItselfOnlyForPosition(model, at));
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers()) for (const c of s.cells.row(r)) if (c.formula !== null) walk.from(c.at);
  return walk.circles;
}
