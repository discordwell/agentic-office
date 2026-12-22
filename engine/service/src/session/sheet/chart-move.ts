// A chart op's ranges, a notes op's cells and a sort's rows, placed again: the base rule maps them to the current draft
// (resolve-call.ts) and a revert's replay through the replayed history (replay.ts), each with its own placer. A
// chart's number names it on its sheet and is checked by its title when the op applies, so it is not mapped.
import type { CellAt, ChartOp, ChartSeriesIn, RangeAt, SetNotes, SortRows } from "@agentic-office/types";

const cellRange = (c: CellAt): RangeAt => ({
  sheet: c.sheet,
  top: c.row,
  left: c.col,
  bottom: c.row,
  right: c.col,
});

/** The op with every range placed by `place`; the first failure `place` gives, when one fails. */
export function chartMoved<E>(
  op: ChartOp,
  place: (r: RangeAt) => RangeAt | E,
  failed: (x: RangeAt | E) => x is E,
): ChartOp | E {
  if (op.op === "delete_chart") return op;
  const first: { failure: E | null } = { failure: null };
  const at = (r: RangeAt): RangeAt => {
    const p = place(r);
    if (!failed(p)) return p;
    first.failure ??= p;
    return r;
  };
  const series = (list: readonly ChartSeriesIn[]): ChartSeriesIn[] =>
    list.map((s) => {
      const values = at(s.values);
      if (s.name === undefined || "text" in s.name) return { ...s, values };
      const n = at(cellRange(s.name));
      return { values, name: { sheet: n.sheet, row: n.top, col: n.left } };
    });
  const categories =
    op.categories === undefined || op.categories === null ? op.categories : at(op.categories);
  const moved: ChartOp =
    op.op === "add_chart"
      ? {
          ...op,
          categories: categories ?? null,
          series: series(op.series),
          at: op.at === null ? null : at(op.at),
        }
      : {
          ...op,
          ...(categories === undefined ? {} : { categories }),
          ...(op.series === undefined ? {} : { series: series(op.series) }),
        };
  return first.failure ?? moved;
}

/** The notes op with each note's cell placed by `place`; the first failure `place` gives, when one fails. */
export function notesMoved<E>(
  op: SetNotes,
  place: (r: RangeAt) => RangeAt | E,
  failed: (x: RangeAt | E) => x is E,
): SetNotes | E {
  const items: SetNotes["items"][number][] = [];
  for (const i of op.items) {
    const p = place(cellRange(i.at));
    if (failed(p)) return p;
    items.push({ ...i, at: { sheet: p.sheet, row: p.top, col: p.left } });
  }
  return { ...op, items };
}

/** The sort with its rows and columns placed by `place`; the first failure `place` gives, when one fails. */
export function sortMoved<E>(
  op: SortRows,
  place: (r: RangeAt) => RangeAt | E,
  failed: (x: RangeAt | E) => x is E,
): SortRows | E {
  const { sheet } = op;
  const [[top, bottom], [left, right]] = [op.rows, op.cols];
  const box = place({ sheet, top, bottom, left, right });
  if (failed(box)) return box;
  const by: SortRows["by"][number][] = [];
  for (const k of op.by) {
    const p = place(cellRange({ sheet, row: top, col: k.col }));
    if (failed(p)) return p;
    by.push({ ...k, col: p.left });
  }
  return { ...op, rows: [box.top, box.bottom], cols: [box.left, box.right], by };
}
