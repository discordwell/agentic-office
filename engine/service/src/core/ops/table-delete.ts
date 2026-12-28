// delete_blocks on a table, a row or a cell: a row anchor deletes its row, a table anchor every row, and a cell
// anchor the grid columns the cell covers. `expect` is the start of the row's (the table's, the column's) cells'
// texts in order, empty cells left out, matched folded with the cells' separators ignored. Each is refused, typed,
// when it would take what deleting a paragraph refuses, another author's pending change, or a shape.
import type { RefusalReason } from "@agentic-office/contracts";
import { closestMiss, foldMap } from "@agentic-office/contracts/fold";
import { child } from "../wml/index.ts";
import { contentProblem } from "./content.ts";
import { isMovedWhole } from "./table-blocks.ts";
import { columnProblem, type Columns } from "./table-column.ts";
import {
  amongColumns,
  rowExpectText,
  shownRows,
  tableTarget,
  under,
  type GridRow,
  type TableTarget,
} from "./table-grid.ts";
import {
  COLUMN_DELETE_KEEPS,
  deletableIn,
  ROW_DELETE_KEEPS,
  shapesIn,
  spanOf,
} from "./table-guard.ts";
import { found, ownBy, refuse, type Context, type Found, type Target } from "./targets.ts";

export type TableDrop =
  | {
      readonly k: "rows";
      readonly t: TableTarget;
      readonly rows: readonly GridRow[];
      /** Every row the reader sees goes, so the table goes too. */
      readonly whole: boolean;
      readonly text: string;
    }
  | {
      readonly k: "columns";
      readonly t: TableTarget;
      readonly cols: Columns;
      readonly text: string;
    };

const flat = (s: string): string =>
  foldMap(s).folded.replace(/\|/gu, " ").replace(/\s+/gu, " ").trim();

function matches(text: string, expect: string): boolean {
  const want = flat(expect);
  return want === "" ? flat(text) === "" : flat(text).startsWith(want);
}

/** The paragraphs, rows, cells and tables under block `index`, each checked as deleting it would take it. */
export function contentUnder(c: Context, t: Target, index: number): RefusalReason | null {
  for (const i of [index, ...under(t.story, index)]) {
    const block = t.story.story.blocks[i];
    const anchor = t.story.anchors[i];
    if (block === undefined || anchor === undefined) continue;
    if (block.body.k === "opaque")
      return { code: "opaque_target", anchor, construct: block.body.construct };
    if (block.source.k !== "p" || block.body.k !== "text") continue;
    const problem = contentProblem(
      c,
      { anchor, story: t.story, index: i, block },
      block.source.para,
    );
    if (problem !== null) return problem;
  }
  return null;
}

function rowsProblem(c: Context, t: TableTarget, rows: readonly GridRow[]): RefusalReason | null {
  const part = t.target.story.story.part;
  const n = c.wdoc.stories.find((s) => s.part === part)?.named;
  if (n === undefined) return { code: "core_fault", guard: "post_write_check", id: "no part" };
  for (const row of rows) {
    const anchor = row.anchor ?? t.target.anchor;
    const at = t.target.story.anchors.indexOf(anchor);
    const anchors = [
      anchor,
      ...under(t.target.story, at).flatMap((i) => t.target.story.anchors[i] ?? []),
    ];
    const stop =
      deletableIn(c, part, [spanOf(n, row.w.at)], anchor, ROW_DELETE_KEEPS) ??
      shapesIn(c, anchors) ??
      contentUnder(c, t.target, at);
    if (stop !== null) return stop;
  }
  return null;
}

/** The texts of the cells a column deletion takes, in the rows the reader sees, from the top. */
function columnText(t: TableTarget, cols: Columns): string {
  return shownRows(t.grid)
    .flatMap((r) =>
      r.cells.filter((s) => cols.from <= s.column && s.column + s.span - 1 <= cols.to),
    )
    .map((s) => s.text)
    .filter((x) => x.trim() !== "")
    .join(" | ");
}

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

function columnsDrop(c: Context, target: TableTarget, index: number): Found<TableDrop> {
  const tt = amongColumns(target);
  const cell = tt.cell;
  if (cell === null) return refuse(issue(`ops[${index}].targets`, "no cell", "a cell anchor"));
  const own = ownBy(c.stamp);
  if (cell.w.mark !== null && cell.w.mark.kind === "del" && own(cell.w.mark))
    return refuse({ code: "no_change", index, why: "already_deleted" });
  const cols = { from: cell.column, to: cell.column + cell.span - 1 };
  for (const [k, row] of tt.grid.rows.entries()) {
    const left = row.cells.filter(
      (s) => !(cols.from <= s.column && s.column + s.span - 1 <= cols.to),
    );
    if (left.length === 0)
      return refuse(
        issue(
          `ops[${index}].targets`,
          `deleting grid columns ${cols.from} to ${cols.to} would leave row ${k + 1} with no cell`,
          "the row's or the table's anchor, to delete it whole",
        ),
      );
  }
  const stop = columnProblem(c, tt, cols, (part, spans, anchor) =>
    deletableIn(c, part, spans, anchor, COLUMN_DELETE_KEEPS),
  );
  if (stop !== null) return refuse(stop);
  for (const row of tt.grid.rows)
    for (const s of row.cells) {
      if (s.anchor === null || !(cols.from <= s.column && s.column + s.span - 1 <= cols.to))
        continue;
      const at = tt.target.story.anchors.indexOf(s.anchor);
      const problem = contentUnder(c, tt.target, at);
      if (problem !== null) return refuse(problem);
    }
  return found({ k: "columns", t: tt, cols, text: columnText(tt, cols) });
}

/** A delete target that names a table, a row or a cell. */
export function resolveTableDrop(
  c: Context,
  t: Target,
  expect: string,
  index: number,
): Found<TableDrop> {
  const tt = tableTarget(c, t);
  if (!tt.ok) return tt;
  const shown = shownRows(tt.value.grid);
  const drop: Found<TableDrop> =
    t.block.kind === "cell"
      ? columnsDrop(c, tt.value, index)
      : rowsDrop(
          c,
          tt.value,
          t.block.source.k === "tbl" ? shown : [tt.value.row].flatMap((r) => r ?? []),
          shown,
        );
  if (!drop.ok) return drop;
  // A table the batch moves is copied as it reads, whatever the save made of its words before.
  const moved = c.batch?.some(
    (o) => o.op === "insert_blocks" && o.blocks.some((b) => isMovedWhole(b) && b.like === t.anchor),
  );
  if (moved !== true && !matches(drop.value.text, expect))
    return refuse({
      code: "expected_text_mismatch",
      anchor: t.anchor,
      expect,
      blockText: drop.value.text,
      closest: closestMiss(drop.value.text, expect),
      elsewhere: [],
    });
  return drop;
}

/** A table that goes whole takes its properties and grid, and any pending change in them, such as Word's grid change. */
function tablePropsProblem(c: Context, tt: TableTarget): RefusalReason | null {
  const part = tt.target.story.story.part;
  const n = c.wdoc.stories.find((s) => s.part === part)?.named;
  if (n === undefined) return null;
  const spans = ["w:tblPr", "w:tblGrid"]
    .map((name) => child(n, tt.grid.w.at, name))
    .filter((el) => el >= 0)
    .map((el) => spanOf(n, el));
  return deletableIn(c, part, spans, tt.grid.anchor, ROW_DELETE_KEEPS);
}

function rowsDrop(
  c: Context,
  tt: TableTarget,
  rows: readonly GridRow[],
  shown: readonly GridRow[],
): Found<TableDrop> {
  const whole = shown.every((r) => rows.includes(r));
  const stop = rowsProblem(c, tt, rows) ?? (whole ? tablePropsProblem(c, tt) : null);
  if (stop !== null) return refuse(stop);
  return found({
    k: "rows",
    t: tt,
    rows,
    whole,
    text: rows
      .map(rowExpectText)
      .filter((x) => x !== "")
      .join(" | "),
  });
}
