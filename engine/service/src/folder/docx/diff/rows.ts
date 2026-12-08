// A table's row lines against its base: cells by grid place, a cell's paragraphs by " ¶ " (cells.ts), a column when
// every row gains or loses one cell at one place, a new row line as a row, cells' fills and vertical merges
// (cell-looks.ts); a merge across columns never changes. Rows of one other width are a new table in its place
// (reshaped); any other shape is table_shape.
import type { InlineToken } from "@agentic-office/contracts";
import type { LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, MarkSpan } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { BaseEntry, BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import type { CellPart, Collect } from "./collect.ts";
import { lineText, rowText, type PartHead, type RowLine } from "./line.ts";
import { atomRefusal, formatRefusal, problem, tableShape, type Refusal } from "./problems.ts";
import type { Entry } from "./seq.ts";
import { markSpans } from "./marks.ts";
import { diffCell, type NewCell } from "./cells.ts";
import { cellLooks, unmergeable } from "./cell-looks.ts";

type Place = readonly (readonly InlineToken[])[];
export interface TableRun {
  /** null: rows with no table above them, a new table. */
  readonly table: AnchorId | null;
  readonly rows: readonly Entry[];
}

const placeWords = (p: Place): string => p.map(tokensMatchText).join(" ¶ ");
const placesEqual = (a: readonly Place[], b: readonly Place[]): boolean =>
  a.length === b.length && a.every((p, k) => placeWords(p) === placeWords(b[k] ?? []));
const without = <T>(xs: readonly T[], k: number): T[] => xs.filter((_, i) => i !== k);

/** The places p for which taking place p out of `longer` leaves `shorter`. */
function columnAt(longer: readonly Place[], shorter: readonly Place[]): number[] {
  return [...longer.keys()].filter((p) => placesEqual(without(longer, p), shorter));
}

export function rowsOf(view: BaseView, group: string, table: AnchorId): BaseEntry[] {
  return (view.groups.get(group) ?? []).filter(
    (b) => b.block.kind === "row" && b.block.table === table,
  );
}

const rowLine = (e: Entry): RowLine => e.line as RowLine;
const SPACE: InlineToken = { t: "text", text: " ", marks: [] };
const baseRow = (e: Entry): RowLine => e.base?.line as RowLine;

/** One place of a new row as the text a cell takes, with its marks, or why it cannot be one. */
function newPlace(p: Place): NewCell | { readonly refused: Refusal } {
  if (p.length === 0) return { text: "", marks: [] };
  if (p.length > 1)
    return {
      refused: tableShape("A new row's cell holds one paragraph: join its parts without ¶."),
    };
  const tokens = p[0] ?? [];
  const atoms = tokens.flatMap((t) => (t.t === "atom" ? [t.token] : []));
  const atom = atomRefusal([], atoms);
  if (atom !== null) return { refused: atom };
  if (tokens.some((t) => t.t === "link"))
    return { refused: formatRefusal("A new row's cell cannot carry a link yet.") };
  return { text: tokensMatchText(tokens), marks: markSpans(tokens) };
}

/** A new row line's cells, or its problems. */
export function newCells(line: RowLine, width: number, out: Collect): NewCell[] | null {
  const wrote = rowText(null, line.cells);
  if (line.cells.length !== width) {
    const said = `This row has ${line.cells.length} cells and the table ${width} columns: write one cell per column, | | for an empty one.`;
    out.problems.push(problem(tableShape(said), line.at, wrote, null));
    return null;
  }
  const cells = line.cells.map(newPlace);
  const refused = cells.flatMap((c) => ("refused" in c ? [c.refused] : []));
  // The line to write: links as their words, and a cell's parts joined into the one paragraph a new cell holds (¶
  // and all, beside "join its parts without ¶").
  const joined = (parts: readonly (readonly InlineToken[])[]): InlineToken[] =>
    parts.flatMap((t, i): InlineToken[] => (i === 0 ? [...t] : [SPACE, ...t]));
  const plain = line.cells.map((p) => {
    const parts = p.map((t): InlineToken[] =>
      t.flatMap((x) => (x.t === "link" ? x.children : [x])),
    );
    return parts.length > 1 ? [joined(parts)] : parts;
  });
  for (const r of refused) out.problems.push(problem(r, line.at, wrote, rowText(null, plain)));
  return refused.length > 0 ? null : cells.map((c) => ("text" in c ? c : { text: "", marks: [] }));
}

/** New cells as a row's texts and, when any is marked, each cell's spans (NewBlock.cellMarks). */
export function cellsOf(cells: readonly NewCell[]): {
  readonly cells: string[];
  readonly marks?: (readonly MarkSpan[])[];
} {
  const texts = cells.map((c) => c.text);
  return cells.some((c) => c.marks.length > 0)
    ? { cells: texts, marks: cells.map((c) => c.marks) }
    : { cells: texts };
}

/** Why a place's merge cannot be written: a place covered across columns, or ⟨merged⟩ typed in a cell. */
const mergeRefusal = (k: number, covered: boolean): Refusal => ({
  code: "not_expressible",
  capability: "table_structure",
  said: covered
    ? `Cell ${k + 1} of this row is covered by the cell before it; a merge across columns stays as it is.`
    : `Cell ${k + 1} of this row is not merged across columns: write ⟨merged above⟩ to merge it into the cell above.`,
});

/**
 * One paired row: each place's paragraphs, edited, inserted or deleted as cell paragraphs; a cell typed ⟨merged
 * above⟩ is emptied, as its merge shows no words of its own. Returns whether a problem holds the row.
 */
function diffRow(view: BaseView, e: Entry, ctx: BlockContext, out: Collect): boolean {
  const was = baseRow(e);
  const now = rowLine(e);
  // A row line as its base has it holds nothing to write, and nothing to refuse.
  const same = (r: RowLine): string =>
    JSON.stringify([r.cells, r.looks ?? [], r.fills ?? [], r.above ?? []]);
  if (same(was) === same(now)) return false;
  const at: LineAt = now.at;
  const anchors = e.base?.cells ?? [];
  const refused: Refusal[] = [];
  const fixed: Place[] = [];
  const heads: (readonly PartHead[])[] = [];
  const kept: { fills: (string | null)[]; above: boolean[] } = { fills: [], above: [] };
  const placed: (readonly (CellPart | null)[])[] = now.cells.map(() => []);
  out.cellParts.set(`${at.file}:${at.line}`, placed);
  now.cells.forEach((written, k) => {
    const [wasAbove, nowAbove] = [was.above?.[k] === true, now.above?.[k] === true];
    const ids = anchors[k] ?? [];
    const base: Place = wasAbove ? ids.map(() => []) : (was.cells[k] ?? []);
    const place: Place = nowAbove && ids.length > 0 ? [[]] : written;
    const keep = (): void => {
      fixed.push(wasAbove ? [] : base);
      heads.push(base.map((_, i) => ({ id: ids[i] ?? null, look: was.looks?.[k]?.[i] ?? [] })));
      kept.fills.push(was.fills?.[k] ?? null);
      kept.above.push(wasAbove);
    };
    if (ids.length === 0 || place.length === 0) {
      if (ids.length !== place.length || nowAbove) refused.push(mergeRefusal(k, ids.length === 0));
      keep();
      return;
    }
    if (wasAbove && nowAbove) {
      keep();
      return;
    }
    const cell = {
      view,
      ids,
      base,
      now: place,
      nowIds: nowAbove ? [] : (now.ids?.[k] ?? []),
      looks: {
        base: wasAbove ? base.map(() => []) : (was.looks?.[k] ?? []),
        now: nowAbove ? [[]] : (now.looks?.[k] ?? []),
      },
      at,
      was: e.base?.line.at ?? at,
      ctx,
    };
    const made = diffCell(cell, out, refused, (part) => newPlace([part]));
    placed[k] = made.placed;
    fixed.push(nowAbove ? [] : made.parts);
    heads.push(made.heads);
    kept.fills.push(now.fills?.[k] ?? null);
    kept.above.push(nowAbove);
  });
  if (refused.length === 0) return false;
  const wrote = lineText(now);
  const instead = rowText(e.base?.anchor ?? null, fixed, undefined, heads, kept);
  for (const r of refused) out.problems.push(problem(r, at, wrote, instead));
  return true;
}

/** How many places of `a` hold what `b`'s do. */
const samePlaces = (a: readonly Place[], b: readonly Place[]): number =>
  a.filter((p, k) => placeWords(p) === placeWords(b[k] ?? [])).length;

interface Column {
  readonly change: "added" | "deleted";
  readonly at: number;
}

/**
 * A column added or deleted at one place in every row, or null when the rows do not say one: the place that leaves
 * every row as it was, else the one place that leaves the most cells as they were and at most one changed a row, the
 * rest written as cell changes.
 */
function column(rows: readonly Entry[]): Column | null {
  const grows = rows.every((e) => rowLine(e).cells.length === baseRow(e).cells.length + 1);
  const shrinks = rows.every((e) => rowLine(e).cells.length === baseRow(e).cells.length - 1);
  if (rows.length === 0 || (!grows && !shrinks)) return null;
  const longer = (e: Entry): Place[] => [...(grows ? rowLine(e) : baseRow(e)).cells];
  const shorter = (e: Entry): Place[] => [...(grows ? baseRow(e) : rowLine(e)).cells];
  const sets = rows.map((e) => columnAt(longer(e), shorter(e)));
  const common = (sets[0] ?? []).filter((p) => sets.every((s) => s.includes(p)));
  const score = (p: number): number =>
    rows.reduce((n, e) => n + samePlaces(without(longer(e), p), shorter(e)), 0);
  const places = [...longer(rows[0] as Entry).keys()];
  const best = Math.max(0, ...places.map(score));
  const top = places.filter((p) => score(p) === best);
  // A table rewritten more than a cell a row is a new table in its place, as before.
  const fits = (p: number): boolean =>
    rows.every((e) => shorter(e).length - samePlaces(without(longer(e), p), shorter(e)) <= 1);
  const near = top.length === 1 && top[0] !== undefined && fits(top[0]) ? top[0] : undefined;
  const p = common[0] ?? near;
  return p === undefined ? null : { change: grows ? "added" : "deleted", at: p };
}

/** A row line without grid place `p`, as a column's change leaves it. */
const narrowed = (r: RowLine, p: number): RowLine => ({
  ...r,
  cells: without(r.cells, p),
  ...(r.looks === undefined ? {} : { looks: without(r.looks, p) }),
  ...(r.ids === undefined ? {} : { ids: without(r.ids, p) }),
  ...(r.fills === undefined ? {} : { fills: without(r.fills, p) }),
  ...(r.above === undefined ? {} : { above: without(r.above, p) }),
});

/** A paired row with the column's place taken out of its longer side, so its other cells compare place by place. */
function besideColumn(e: Entry, col: Column): Entry {
  if (col.change === "added") return { ...e, line: narrowed(rowLine(e), col.at) };
  const base = e.base;
  if (base === null) return e;
  const cells = base.cells === null ? null : without(base.cells, col.at);
  return { ...e, base: { ...base, line: narrowed(baseRow(e), col.at), cells } };
}

/**
 * A table whose row lines no longer fit it: each row line has one cell count other than the table's width, and the
 * rows are not one column added or deleted at one place. walk.ts saves it as a new table in its place.
 */
export function reshaped(view: BaseView, group: string, run: TableRun): boolean {
  if (run.table === null || run.rows.length === 0 || run.rows.some((e) => e.refused)) return false;
  const base = rowsOf(view, group, run.table);
  const width = (base[0]?.line as RowLine | undefined)?.cells.length ?? 0;
  const widths = new Set(run.rows.map((e) => rowLine(e).cells.length));
  if (widths.size !== 1 || widths.has(width)) return false;
  const paired = run.rows.filter((e) => e.base !== null);
  const fresh = run.rows.length - paired.length;
  return !(column(paired) !== null && paired.length === base.length && fresh === 0);
}

/** A column added or deleted in every row, then each row's other cells as cell changes. */
function columnChange(
  view: BaseView,
  table: AnchorId,
  paired: readonly Entry[],
  col: Column,
  ctx: BlockContext,
  out: Collect,
): void {
  const places = paired.map(
    (e) => (col.change === "added" ? rowLine(e) : baseRow(e)).cells[col.at] ?? [],
  );
  // A new column's cells keep the marks their lines show.
  const made = col.change === "added" ? places.map(newPlace) : [];
  const marks = made.map((m) => ("marks" in m ? m.marks : []));
  const at = paired[0]?.line.at as LineAt;
  out.change(out.key(at), {
    c: "column",
    table,
    at,
    change: col.change,
    index: col.at,
    cells: places.map(placeWords),
    ...(marks.some((m) => m.length > 0) ? { marks } : {}),
  });
  for (const e of paired) diffRow(view, besideColumn(e, col), ctx, out);
}

export function diffTable(
  view: BaseView,
  group: string,
  run: TableRun,
  ctx: BlockContext,
  out: Collect,
): void {
  if (run.table === null) return;
  const base = rowsOf(view, group, run.table);
  const width = (base[0]?.line as RowLine | undefined)?.cells.length ?? 0;
  const paired = run.rows.filter((e) => e.base !== null && !e.refused);
  const fresh = run.rows.filter((e) => e.base === null && !e.refused);
  const col = column(paired);
  if (col !== null && paired.length === base.length && fresh.length === 0) {
    columnChange(view, run.table, paired, col, ctx, out);
    return;
  }
  const held = new Set<Entry>();
  const unmerged = unmergeable(run.rows);
  for (const e of paired) {
    const no = unmerged.get(e);
    if (no !== undefined) {
      held.add(e);
      const wrote = lineText(rowLine(e));
      out.problems.push(problem(no, e.line.at, wrote, lineText(baseRow(e))));
    } else if (rowLine(e).cells.length === baseRow(e).cells.length) {
      if (diffRow(view, e, ctx, out)) held.add(e);
    } else {
      held.add(e);
      const said = `This row has ${rowLine(e).cells.length} cells and had ${baseRow(e).cells.length}. A column is added or deleted at one place in every row, with no other change to the table.`;
      out.problems.push(
        problem(
          tableShape(said),
          e.line.at,
          rowText(null, rowLine(e).cells),
          rowText(e.base?.anchor ?? null, baseRow(e).cells),
        ),
      );
    }
  }
  for (const e of fresh) {
    const made = newCells(rowLine(e), width, out);
    if (made === null) continue;
    const above = run.rows
      .slice(0, run.rows.indexOf(e))
      .reverse()
      .find((x) => x.base !== null);
    const index =
      above?.base === null || above === undefined
        ? 0
        : base.findIndex((b) => b.anchor === above.base?.anchor) + 1;
    const fills = rowLine(e).fills;
    out.change(out.key(e.line.at), {
      c: "rows",
      table: run.table,
      at: e.line.at,
      change: "added",
      index,
      ...cellsOf(made),
      ...(fills === undefined ? {} : { fills }),
    });
  }
  const looks = cellLooks(run.table, run.rows, base, held);
  if (looks === null) return;
  out.change(out.key(looks.at), looks);
  // A row merged into the cell above has its words emptied by a text change: it saves with the merge or not at all.
  const op = looks.ops[0];
  const merged = (op?.op === "set_table" ? (op.cells ?? []) : []).flatMap((x, i) =>
    x.merge === "continue" ? [looks.cellsAt?.[i] ?? looks.at] : [],
  );
  if (merged.length > 0) out.joined.push([looks.at, ...merged]);
}

/** The rows a run's new table holds and their cells' marks and fills, or null when one cannot be built. */
export function newTable(
  run: TableRun,
  out: Collect,
): {
  readonly rows: string[][];
  readonly cellMarks?: (readonly MarkSpan[])[];
  readonly fills?: (string | null)[];
} | null {
  const width = rowLine(run.rows[0] as Entry).cells.length;
  const rows = run.rows.map((e) => newCells(rowLine(e), width, out));
  if (!rows.every((r) => r !== null)) {
    // A new table goes in whole, so each row it holds back with a refused one is named too.
    const said =
      "This row goes in with its new table, which a row named here holds back: fix that row and save again.";
    run.rows.forEach((e, k) => {
      const line = rowLine(e);
      if (rows[k] === null) return;
      out.problems.push(problem(tableShape(said), line.at, rowText(null, line.cells), null));
    });
    return null;
  }
  const all = rows.flat();
  const texts = rows.map((r) => r.map((c) => c.text));
  const fills = run.rows.flatMap((e) =>
    rowLine(e).cells.map((_, k) => rowLine(e).fills?.[k] ?? null),
  );
  return {
    rows: texts,
    ...(all.some((c) => c.marks.length > 0) ? { cellMarks: all.map((c) => c.marks) } : {}),
    ...(fills.some((f) => f !== null) ? { fills } : {}),
  };
}
