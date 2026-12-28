// A column put into a table of a Word file, or taken out, whatever the shape of its rows. A row's line cannot say it
// where rows differ in length or have joined cells, so the edit names a line of the table and the column's number, as
// the rows' own lines count: a ⟨merged⟩ cell is a column too.
import type { GridCell, RowBlock } from "@agentic-office/contracts";
import { attr, cellText, child, viewOf, type Named, type WRow } from "@agentic-office/service/core";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { within, type Laid, type Layout } from "./layout.ts";
import { hasColumnPending } from "./revisions.ts";
import type { Asks, Fault, Now } from "./things.ts";

/** A cell by its place among its row's, struck ones too, the first of the table's columns it covers and the one after its last. */
interface Cell {
  readonly anchor: AnchorId | undefined;
  readonly nth: number;
  readonly from: number;
  readonly to: number;
  /** What it shows in the file given, whatever it holds. */
  readonly words: string;
}
/** A row by the columns of its table. */
interface Row {
  readonly line: Laid;
  readonly cells: readonly Cell[];
  /** The first column it has a cell in, the one after its last, and the columns it leaves out after that. */
  readonly first: number;
  readonly end: number;
  readonly after: number;
}

const no = (code: string, said: string): Fault => ({ code, said });

function leftOut(n: Named, row: WRow, side: "w:gridBefore" | "w:gridAfter"): number {
  const trPr = child(n, row.at, "w:trPr");
  const el = trPr < 0 ? -1 : child(n, trPr, side);
  return el < 0 ? 0 : Number(attr(n, el, "w", "val") ?? 0);
}

/** The rows of a table that its lines show. */
function rowsOf(before: Layout, table: Laid): Row[] {
  const view = viewOf(before.doc);
  const n = view.wdoc.stories.find((s) => s.scope === table.scope)?.named;
  const blocks = view.stories.find((s) => s.scope === table.scope)?.blocks ?? [];
  return before.lines.flatMap((line): Row[] => {
    if (line.kind !== "row" || !within(line, table) || line.path.length !== table.path.length + 1) return [];
    const source = blocks.find((b) => b.kind === "row" && b.path.join(".") === line.path.join("."))?.source;
    if (n === undefined || source?.k !== "row") return [];
    const first = leftOut(n, source.row, "w:gridBefore") + 1;
    let at = first;
    const cells = source.row.cells.flatMap((c, k) => {
      // A struck cell is none of the columns that the rows' lines show.
      if (c.mark?.kind === "del") return [];
      return [{ anchor: before.anchorAt(line.scope, [...line.path, k]), nth: k, words: cellText(c, view.wdoc), from: at, to: (at += c.span) }];
    });
    return [{ line, cells, first, end: at, after: leftOut(n, source.row, "w:gridAfter") }];
  });
}

/** What an edit asks of a table's columns; null for one that asks something else. */
export function columnAsked(e: Readonly<Record<string, unknown>>, before: Layout, author: string): Asks | Fault | null {
  const verb = (["columnAfter", "removeColumn"] as const).find((k) => typeof e[k] === "string");
  const { column, values } = e;
  if (verb === undefined || !Object.keys(e).every((k) => k === verb || k === "column" || (k === "values" && verb === "columnAfter"))) return null;
  const name = String(e[verb]);
  const line = before.lines.find((l) => l.line === name);
  if (line === undefined) return no("line_unknown", `The file has no line ${name}.`);
  const table = line.kind === "table" ? line : before.lines.find((l) => l.kind === "table" && line.kind === "row" && line.path.length === l.path.length + 1 && within(line, l));
  if (table === undefined) return no("no_table", `The line ${name} is no table's and no row's: name the table's own line or one of its rows.`);
  const rows = rowsOf(before, table);
  const wide = Math.max(0, ...rows.map((r) => r.end + r.after - 1));
  const least = verb === "columnAfter" ? 0 : 1;
  if (typeof column !== "number" || !Number.isInteger(column) || column < least || column > wide)
    return no("column_unknown", `The table ${table.line} has ${wide} columns: \`column\` is ${verb === "columnAfter" ? `the number of the one before the new one, from 0 for none to ${wide}` : `one of them, from 1 to ${wide}`}.`);
  const shared = { line: table, of: { thing: `${table.line} column ${column}`, within: table.line }, lines: [table, ...rows.map((r) => r.line)], ...(hasColumnPending(before, table, author) ? { together: TOGETHER(table) } : {}) };
  if (verb === "removeColumn") {
    const why = notOut(rows, column);
    return why ?? { ...shared, does: "narrows", ops: (now) => takenOut(now, table, rows, column) };
  }
  if (!Array.isArray(values) || !values.every((v) => v === null || typeof v === "string")) return no("edit_unread", "`values` is a list: for each row from the top the words of its new cell, \"\" for an empty one, or null for a row that takes none.");
  if (values.length !== rows.length) return no("values_count", `The table ${table.line} has ${rows.length} rows in the file given, and \`values\` holds ${values.length}: give one for each of them from the top, null for a row that takes none.`);
  if (wide >= MOST) return no("too_many_columns", `The table ${table.line} has ${wide} columns, and Word draws no table of more than ${MOST}.`);
  const asked = cellsAsked(rows, column + 1, values as readonly (string | null)[], wide);
  return "code" in asked ? asked : { ...shared, does: "widens", ops: (now) => putIn(now, table, rows, column + 1, asked) };
}

const TOGETHER = (table: Laid): string =>
  `The table ${table.line} has a column that the call's author put in or took out and nobody has decided. Word keeps one record of what a table was before, so \`accept\` or \`reject\` of this change decides that one with it.`;

/** The most columns Word gives a table. */
const MOST = 63;

/** What one row takes of a new column: words for its cell, or no cell. */
interface Taken {
  readonly text: string;
  readonly leaves: boolean;
}

/** What each row takes of the new column whose number is `at`, or why one of the values has no place. */
function cellsAsked(rows: readonly Row[], at: number, values: readonly (string | null)[], wide: number): readonly Taken[] | Fault {
  const out: Taken[] = [];
  for (const [k, r] of rows.entries()) {
    const value = values[k] ?? null;
    const across = r.cells.find((c) => c.from < at && at < c.to);
    const outside = at < r.first || at > r.end;
    if ((value ?? "") !== "" && across !== undefined)
      return no("cell_joined", `The row ${r.line.line} has a cell joined across that place, which grows with the new column and takes no other words: give null for it.`);
    if (value !== null && outside) return no("no_cell_there", `The row ${r.line.line} has no cell in that part of the table, and none beside it: give null for it.`);
    // At its edge a row that leaves columns out can go without this one too.
    const isEdge = (at === r.first && r.first > 1) || (at === r.end && r.end <= wide);
    out.push({ text: (value ?? "").replace(/\r\n?/gu, "\n").replaceAll("\n", "↵").replaceAll("\t", "⇥"), leaves: outside || (value === null && isEdge) });
  }
  if (!rows.some((r) => r.cells.some((c) => c.to === at || c.from === at))) return no("cell_joined", "Every row of the table has a cell joined across that place, so no column begins there.");
  return out;
}

/** A row of the file as the call's other edits leave it, by where it was; undefined for one that they take out. */
const nowAs = (now: Now, r: Row): RowBlock | undefined => {
  const b = now.takenOut(r.line) ? undefined : now.blockOf(r.line.line)?.block;
  return b?.kind === "row" ? b : undefined;
};
/** The cells beside a place, or of a column, in the rows that stand, as they are now; those of a row's copy by their place. */
const cellsNow = (now: Now, rows: readonly Row[], pick: (c: Cell) => boolean): GridCell[] =>
  rows.flatMap((r) => {
    const row = nowAs(now, r);
    const isCopy = row !== undefined && row.anchor !== r.line.line;
    return r.cells.filter(pick).flatMap((c) => (isCopy ? row.grid[c.nth] : row?.grid.find((g) => g.anchor === c.anchor && g.pending?.kind !== "cell_deletion")) ?? []);
  });
const goneSaid = (table: Laid): Fault => no("line_removed", `Another edit takes out the rows of the table ${table.line} that have a cell there.`);

/** The operation that puts a column in whose number is `at`: each row as it stands now takes what was asked for it, and one that the call puts in an empty cell. */
function putIn(now: Now, table: Laid, rows: readonly Row[], at: number, asked: readonly Taken[]): readonly DocOp[] | Fault {
  const own = rows.map((r) => nowAs(now, r)?.anchor);
  const lost = rows.find((r, k) => own[k] === undefined && !now.takenOut(r.line) && asked[k]?.text !== "");
  if (lost !== undefined) return no("line_removed", `The row ${lost.line.line} stands elsewhere after another edit of this call: give its cell words in a call after it.`);
  const cells = now.rowsOf(table.line).map((b): Taken => asked[own.indexOf(b.anchor)] ?? { text: "", leaves: false });
  for (const where of ["after", "before"] as const) {
    const [cell] = cellsNow(now, rows, (c) => (where === "after" ? c.to : c.from) === at);
    if (cell === undefined) continue;
    const leaves = cells.some((c) => c.leaves) ? { leaves: cells.map((c) => c.leaves) } : {};
    return [{ op: "insert_blocks", where, anchor: cell.anchor, blocks: [{ cells: cells.map((c) => c.text), ...leaves }] }];
  }
  return goneSaid(table);
}

const isOwn = (column: number) => (c: Cell): boolean => c.from === column && c.to === column + 1;

/** Why a column cannot be taken out; null where it can. */
function notOut(rows: readonly Row[], column: number): Fault | null {
  const bare = rows.find((r) => r.cells.length === 1 && r.cells.some(isOwn(column)));
  if (bare !== undefined) return no("row_emptied", `The row ${bare.line.line} has no other cell than the one in that column: take the row out in a call before this one, or the whole table.`);
  return rows.some((r) => r.cells.some(isOwn(column))) ? null : no("cell_joined", `In every row the cell in column ${column} is joined with one beside it, so that column has no cell of its own to take out.`);
}

/** The operation that takes a column out, by a cell that is the column and no more, with the first words of it as it stands. */
function takenOut(now: Now, table: Laid, rows: readonly Row[], column: number): readonly DocOp[] | Fault {
  const [cell] = cellsNow(now, rows, isOwn(column));
  if (cell === undefined) return goneSaid(table);
  const there = now.rowsOf(table.line);
  const at = there.flatMap((b) => b.grid).find((c) => c.anchor === cell.anchor)?.column;
  const live = (b: RowBlock) => b.grid.flatMap((c, k) => (c.pending?.kind === "cell_deletion" ? [] : [{ c, k }]));
  if (there.some((b) => live(b).every(({ c }) => c.column === at && c.span === 1)))
    return no("row_emptied", `With the other columns that this call takes out, a row of the table ${table.line} would have no cell left: take the table out by its own line, \`{ remove }\`, or that row in a call before this one.`);
  // A cell that holds more than paragraphs, as a table, shows what it showed: no edit of its line changes that.
  const given = new Map(rows.flatMap((r) => r.cells.map((c) => [c.anchor, c.words] as const)));
  const wordsIn = (c: GridCell, blocks: readonly AnchorId[]): string[] => {
    const all = blocks.map((a) => now.blockOf(a)?.block);
    return all.every((b) => b !== undefined && "text" in b) ? all.flatMap((b) => (b !== undefined && "text" in b ? [b.text] : [])) : [given.get(c.anchor) ?? ""];
  };
  const words = there.flatMap((b) => live(b).flatMap(({ c, k }) => (c.column !== at || c.span !== 1 ? [] : wordsIn(c, b.cells[k] ?? []))));
  return [{ op: "delete_blocks", targets: [{ anchor: cell.anchor, expect: words.map((x) => x.trim()).find((x) => x !== "") ?? "" }] }];
}
