// A column put into a table of a Word file, or taken out, whatever the shape of its rows. A row's line cannot say it
// where rows differ in length or have joined cells, so the edit names a line of the table and the column's number, as
// the rows' own lines count: a ⟨merged⟩ cell is a column too.
import { attr, cellText, child, viewOf, type Named, type WRow } from "@agentic-office/service/core";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { within, type Laid, type Layout } from "./layout.ts";
import type { Asks, Fault, Now } from "./things.ts";

/** A row by the columns of its table: where each cell begins and the column after its last. */
interface Row {
  readonly line: Laid;
  readonly cells: readonly { readonly anchor: AnchorId; readonly from: number; readonly to: number; readonly words: string }[];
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
      const [from, to] = [at, (at += c.span)];
      const anchor = before.anchorAt(line.scope, [...line.path, k]);
      return anchor === undefined ? [] : [{ anchor, from, to, words: cellText(c, view.wdoc) }];
    });
    return [{ line, cells, first, end: at, after: leftOut(n, source.row, "w:gridAfter") }];
  });
}

/** What an edit asks of a table's columns; null for one that asks something else. */
export function columnAsked(e: Readonly<Record<string, unknown>>, before: Layout): Asks | Fault | null {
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
  const shared = { line: table, of: { thing: `${table.line} column ${column}`, within: table.line }, does: verb === "columnAfter" ? "widens" : "narrows", lines: [table, ...rows.map((r) => r.line)] } as const;
  if (verb === "columnAfter") {
    if (!Array.isArray(values) || !values.every((v) => v === null || typeof v === "string")) return no("edit_unread", "`values` is a list: for each row from the top the words of its new cell, \"\" for an empty one, or null for a row that takes none.");
    if (values.length !== rows.length) return no("values_count", `The table ${table.line} has ${rows.length} rows, and \`values\` holds ${values.length}: give one for each row from the top, null for a row that takes none.`);
    const put = putIn(rows, column + 1, values as readonly (string | null)[], wide);
    return "code" in put ? put : { ...shared, ops: () => [put] };
  }
  const out = takenOut(rows, column);
  return "code" in out ? out : { ...shared, ops: (now) => [{ op: "delete_blocks", targets: [{ anchor: out.anchor, expect: textOf(now, rows, column) }] }] };
}

/** The operation that puts a column in whose number is `at`, with these words; or why one of them has no place. */
function putIn(rows: readonly Row[], at: number, values: readonly (string | null)[], wide: number): DocOp | Fault {
  const texts: string[] = [];
  const leaves: boolean[] = [];
  for (const [k, r] of rows.entries()) {
    const value = values[k] ?? null;
    const across = r.cells.find((c) => c.from < at && at < c.to);
    const outside = at < r.first || at > r.end;
    if ((value ?? "") !== "" && across !== undefined)
      return no("cell_joined", `The row ${r.line.line} has a cell joined across that place, which grows with the new column and takes no other words: give null for it.`);
    if (value !== null && outside) return no("no_cell_there", `The row ${r.line.line} has no cell in that part of the table, and none beside it: give null for it.`);
    // At its edge a row that leaves columns out can go without this one too.
    const isEdge = (at === r.first && r.first > 1) || (at === r.end && r.end <= wide);
    leaves.push(outside || (value === null && isEdge));
    texts.push((value ?? "").replace(/\r\n?/gu, "\n").replaceAll("\n", "↵").replaceAll("\t", "⇥"));
  }
  for (const where of ["after", "before"] as const) {
    const cell = rows.flatMap((r) => r.cells).find((c) => (where === "after" ? c.to : c.from) === at);
    if (cell !== undefined) return { op: "insert_blocks", where, anchor: cell.anchor, blocks: [{ cells: texts, ...(leaves.includes(true) ? { leaves } : {}) }] };
  }
  return no("cell_joined", "Every row of the table has a cell joined across that place, so no column begins there.");
}

/** A cell that is the column and no more, by which it is taken out; or why it cannot be. */
function takenOut(rows: readonly Row[], column: number): { readonly anchor: AnchorId } | Fault {
  const own = (r: Row) => r.cells.find((c) => c.from === column && c.to === column + 1);
  const bare = rows.find((r) => r.cells.length === 1 && own(r) !== undefined);
  if (bare !== undefined) return no("row_emptied", `The row ${bare.line.line} has no other cell than the one in that column: take the row out in a call before this one, or the whole table.`);
  const cell = rows.flatMap((r) => own(r) ?? [])[0];
  return cell ?? no("cell_joined", `In every row the cell in column ${column} is joined with one beside it, so that column has no cell of its own to take out.`);
}

/** The words of a column's own cells as the call's other edits leave them, which its removal quotes. */
const textOf = (now: Now, rows: readonly Row[], column: number): string =>
  rows
    .flatMap((r) => {
      const own = r.cells.find((c) => c.from === column && c.to === column + 1);
      if (!now.isReworded(r.line)) return own === undefined || own.words.trim() === "" ? [] : [own.words];
      const row = now.blockOf(r.line.line);
      const place = row?.block.kind === "row" ? row.block.grid.find((g) => g.anchor === own?.anchor)?.column : undefined;
      const words = (place === undefined ? [] : (row?.cells?.[place - 1] ?? [])).map((a) => { const b = now.blockOf(a)?.block; return b !== undefined && "text" in b ? b.text : ""; });
      return words.map((x) => x.trim()).filter((x) => x !== "");
    })
    .slice(0, 1)
    .join("");
