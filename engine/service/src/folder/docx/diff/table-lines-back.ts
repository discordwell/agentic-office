// A table's own ⟦table⟧ line left out while rows of it stay, as in a text typed again without the lines that are no
// words: the table stays, headed where its first row line stands, so that a table whose rows moved moves with them.
// Its lines all left out delete it (deletions.ts).
import type { BaseEntry, BaseView } from "./base.ts";
import { isNested } from "./nested.ts";
import { isWhole, type Entry, type Seq, type Sink } from "./seq.ts";

const isNewRow = (e: Entry | undefined): boolean =>
  e !== undefined && e.base === null && !e.refused && e.line.kind === "row" && e.line.nested !== true;

/** The entry of the first row line under table `t`: a new row right above the first the file has is a row of it too. */
function headOf(seq: Seq, t: BaseEntry): number {
  const isRow = (e: Entry): boolean =>
    e.base?.block.kind === "row" && e.base.block.table === t.anchor && !e.refused;
  let first = seq.entries.findIndex(isRow);
  while (isNewRow(seq.entries[first - 1])) first--;
  // A line of another table above them is that table's, or the line of a new one typed over these rows.
  const above = seq.entries[first - 1];
  const headed = above?.line.kind === "fixed" && !isNested(above) && /^⟦table\b/u.test(above.line.raw);
  return headed || above?.line.kind === "row" ? -1 : first;
}

/** Puts back the line of each table of the sequence that has none among its lines, while rows of it do; the lines put back. */
export function tableLinesBack(view: BaseView, seq: Seq, out: Sink): Entry[] {
  if (isWhole(view, seq)) return [];
  const back: Entry[] = [];
  const there = new Set(seq.entries.flatMap((e) => (e.base === null ? [] : [e.base.anchor])));
  for (const t of view.groups.get(seq.group) ?? []) {
    if (t.block.kind !== "table" || t.line.kind !== "fixed" || t.line.nested === true) continue;
    if (there.has(t.anchor) || seq.spared.has(t.anchor) || seq.movedAway.has(t.anchor)) continue;
    const at = headOf(seq, t);
    const row = seq.entries[at];
    if (row === undefined) continue;
    const line = { ...t.line, at: row.line.at };
    const e: Entry = { line, base: t, refused: false, moved: false };
    seq.entries.splice(at, 0, e);
    back.push(e);
    out.notes.push({ note: "table_line_back", at: t.line.at });
  }
  return back;
}
