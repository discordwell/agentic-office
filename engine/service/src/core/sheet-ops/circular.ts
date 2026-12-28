// circular_reference: a formula the batch writes may not read itself, through any chain of formulas, unless the
// workbook calculates iteratively. The check runs on the draft as the batch wrote it.
import type { RefusalReason } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { addressOf, graphOf, keyOf, type ModelGraph } from "../calc/index.ts";
import { callsOf, functionName, tokenizeFormula, type DependencyGraph } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { once } from "../sml/once.ts";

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

/** The circles of formulas that read one another, or that read their own cell for more than its place. */
const circlesOf = (model: WorkbookModel, graph: ModelGraph, among?: readonly CellAt[]): readonly (readonly CellAt[])[] =>
  graph.circles(among).filter(([at, more]) => at !== undefined && (more !== undefined || !namesItselfOnlyForPosition(model, at)));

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
 * The first written formula that reads itself, with its cycle, or null. The cells on cycles are found at once: a walk
 * from each written cell repeats the whole list's work for every row when each row counts ROWS(G$14:G14).
 */
export function circularRefusal(
  model: WorkbookModel,
  written: readonly CellAt[],
): RefusalReason | null {
  if (model.calc.iterate || written.length === 0) return null;
  const graph = graphOf(model);
  // A circle through a written formula goes along those that read it, and is among them whole.
  const cyclic = new Set(circlesOf(model, graph, graph.closure(written)).flat().map(keyOf));
  for (const start of written) {
    if (!cyclic.has(keyOf(start))) continue;
    const r = cycleFrom(model, graph, start);
    if (r !== null) return r;
  }
  return null;
}

/** Cells from which a way round is looked for, and the cells gone through for it. */
const STARTS = 6;
const WALKED = 2000;

/** The shortest way round found in some cells of a circle, each reading the one after it and the last the first; none where the walk grows too long. */
export function wayRound(model: WorkbookModel, cells: readonly CellAt[]): readonly CellAt[] {
  const graph = graphOf(model);
  const among = new Map(cells.map((c) => [keyOf(c), c] as const));
  const from = (start: CellAt): readonly CellAt[] => {
    const read = new Map<string, CellAt>();
    const queue = [start];
    for (let i = 0; i < queue.length && i < WALKED; i++) {
      const at = queue[i] as CellAt;
      for (const reader of readersOf(graph, at)) {
        const key = keyOf(reader);
        if (!among.has(key) || read.has(key)) continue;
        read.set(key, at);
        if (key !== keyOf(start)) {
          queue.push(reader);
          continue;
        }
        const way = [start];
        for (let c = at; keyOf(c) !== key; c = read.get(keyOf(c)) as CellAt) way.push(c);
        return way;
      }
    }
    return [];
  };
  const step = Math.max(1, Math.floor(cells.length / STARTS));
  return cells.filter((_, i) => i % step === 0).slice(0, STARTS + 1).map(from).filter((w) => w.length > 0).toSorted((a, b) => a.length - b.length)[0] ?? [];
}

/** Those of the circles with a formula that reads a cell of another of them. */
export function readingOthers(model: WorkbookModel, circles: readonly (readonly CellAt[])[]): ReadonlySet<readonly CellAt[]> {
  const graph = graphOf(model);
  const of = new Map(circles.flatMap((circle) => circle.map((at) => [keyOf(at), circle] as const)));
  const out = new Set<readonly CellAt[]>();
  for (const circle of circles)
    for (const at of circle)
      for (const r of readersOf(graph, at)) {
        const other = of.get(keyOf(r));
        if (other !== undefined && other !== circle) out.add(other);
      }
  return out;
}

/** The circles of formulas in a workbook that does not calculate iteratively: the cells of each, that read one another. */
export const circlesIn = (model: WorkbookModel): readonly (readonly CellAt[])[] => (model.calc.iterate ? [] : once(model, "circles", [], () => circlesOf(model, graphOf(model))));
