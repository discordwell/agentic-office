// sheet.find's dependents and precedents: through the dependency graph of core/formula, the formulas that read a
// range, each pattern once with its range and count, and what a cell reads, by group.
import type { FindOutput } from "@agentic-office/contracts";
import { formatA1, type CellAt, type RangeAt, type SheetKey } from "@agentic-office/types";
import {
  dependencyGraph,
  type DependencyGraph,
  type GraphFormula,
  type StructuredRef,
} from "../formula/index.ts";
import type { CellModel, TableModel, WorkbookModel } from "../sml/model.ts";
import { regionAt } from "./find-hits.ts";

type Group = FindOutput["groups"][number];

function tableCells(
  model: WorkbookModel,
  ref: StructuredRef,
  at: CellAt,
): readonly RangeAt[] | null {
  const sheet = model.sheets.find((s) => s.key === at.sheet);
  const tables: TableModel[] = model.sheets.flatMap((s) => [...s.tables]);
  const t =
    ref.table === null
      ? sheet?.tables.find(
          (x) =>
            at.row >= x.range.top &&
            at.row <= x.range.bottom &&
            at.col >= x.range.left &&
            at.col <= x.range.right,
        )
      : tables.find((x) => x.name.toLowerCase() === ref.table?.toLowerCase());
  if (t === undefined) return null;
  const index = (name: string | null): number =>
    name === null ? -1 : t.columns.findIndex((c) => c.name.toLowerCase() === name.toLowerCase());
  const a = index(ref.column);
  const b = ref.toColumn === null ? a : index(ref.toColumn);
  const left = a < 0 ? t.range.left : t.range.left + a;
  const right = b < 0 ? (a < 0 ? t.range.right : left) : t.range.left + b;
  const top =
    ref.item === "all" || ref.item.startsWith("headers") || !t.header
      ? t.range.top
      : t.range.top + 1;
  const bottom =
    ref.item === "all" || ref.item.endsWith("totals") || !t.totals
      ? t.range.bottom
      : t.range.bottom - 1;
  if (ref.item === "this_row")
    return [{ sheet: t.range.sheet, top: at.row, left, bottom: at.row, right }];
  return [{ sheet: t.range.sheet, top, left, bottom, right }];
}

const graphs = new WeakMap<WorkbookModel, DependencyGraph>();
export function graphOf(model: WorkbookModel): DependencyGraph {
  let g = graphs.get(model);
  if (g !== undefined) return g;
  const formulas: GraphFormula[] = [];
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r))
        if (c.formula !== null) formulas.push({ at: c.at, reading: c.formula });
  g = dependencyGraph({
    sheets: model.sheets.map((s) => s.key),
    formulas,
    names: model.names.map((n) => ({
      name: n.name,
      scope: n.scope,
      reading: { parsed: true, refs: n.refs, functions: [], volatile: "none" },
    })),
    table: (ref, at) => tableCells(model, ref, at),
  });
  graphs.set(model, g);
  return g;
}

function cellAt(model: WorkbookModel, at: CellAt): CellModel | undefined {
  return model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
}

const nameOf = (model: WorkbookModel, key: SheetKey): string =>
  model.sheets.find((s) => s.key === key)?.name ?? String(key);

/** Cells of one relative form, one line per column (down) or per row (across), each in reading order. */
function lines(cells: readonly CellAt[], axis: "down" | "across"): CellAt[][] {
  const line = (a: CellAt) => (axis === "down" ? a.col : a.row);
  const along = (a: CellAt) => (axis === "down" ? a.row : a.col);
  const out = new Map<number, CellAt[]>();
  for (const at of [...cells].sort((a, b) => line(a) - line(b) || along(a) - along(b))) {
    const list = out.get(line(at)) ?? [];
    list.push(at);
    out.set(line(at), list);
  }
  return [...out.values()];
}

/**
 * The formula cells by pattern: per sheet and relative form, down each column or across each row, whichever makes
 * fewer groups, so a model's row filled across is one group as a column filled down is.
 */
export function byPattern(model: WorkbookModel, cells: readonly CellAt[]): Group[] {
  const forms = new Map<string, CellAt[]>();
  for (const at of cells) {
    const key = `${String(at.sheet)}|${cellAt(model, at)?.formula?.relative ?? ""}`;
    const list = forms.get(key) ?? [];
    list.push(at);
    forms.set(key, list);
  }
  const groups = [...forms.values()].flatMap((list) => {
    const down = lines(list, "down");
    const across = lines(list, "across");
    return across.length < down.length ? across : down;
  });
  return groups
    .map((g) => ({ first: g[0] as CellAt, last: g.at(-1) as CellAt, cells: g.length }))
    .sort(
      (a, b) =>
        a.first.sheet - b.first.sheet || a.first.col - b.first.col || a.first.row - b.first.row,
    )
    .map(({ first, last, cells: n }) => {
      const c = cellAt(model, first);
      const range = { top: first.row, left: first.col, bottom: last.row, right: last.col };
      return {
        range: formatA1(range, nameOf(model, first.sheet)),
        formula: c?.input.kind === "formula" ? c.input.text : "",
        cells: n,
      };
    });
}

/** The formula cells that read any cell of the range. */
export function dependentsOf(model: WorkbookModel, range: RangeAt): CellAt[] {
  return [...graphOf(model).dependents(range)];
}

/** What the formulas in the range read: each range once, a group's pattern when its cells are one formula group. */
export function precedentsOf(model: WorkbookModel, range: RangeAt): Group[] {
  const seen = new Map<string, RangeAt>();
  const sheet = model.sheets.find((s) => s.key === range.sheet);
  for (const r of sheet?.cells.rowNumbers() ?? [])
    for (const c of sheet?.cells.row(r) ?? [])
      if (
        c.formula !== null &&
        r >= range.top &&
        r <= range.bottom &&
        c.at.col >= range.left &&
        c.at.col <= range.right
      )
        for (const p of graphOf(model).precedents(c.at))
          seen.set(`${String(p.sheet)}|${p.top}|${p.left}|${p.bottom}|${p.right}`, p);
  return [...seen.values()].map((p) => {
    const host = model.sheets.find((s) => s.key === p.sheet);
    const region = host === undefined ? undefined : regionAt(host, model, p.top, p.left);
    const group =
      p.left === p.right ? region?.columns.find((c) => c.col === p.left)?.group : undefined;
    const covers = group != null && group.first.row <= p.top && group.last.row >= p.bottom;
    return {
      range: formatA1(p, nameOf(model, p.sheet)),
      formula: covers ? group.firstFormula : "",
      cells: (p.bottom - p.top + 1) * (p.right - p.left + 1),
    };
  });
}
