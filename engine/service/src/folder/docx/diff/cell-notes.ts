// The new notes typed in a row line's cells (new-notes.ts), each on its cell paragraph's words once the save's text is
// written: a cell paragraph the file has, one the save makes in a cell, or one of a new row or table.
import type { AnchorId, InsertNote } from "@agentic-office/types";
import type { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { noteOps } from "./new-notes.ts";
import { problem, tableShape } from "./problems.ts";
import type { CellNotes, Entry } from "./seq.ts";

/** A row line's new notes in the cells at places `kept`, numbered by their place among those. */
export const notesOfCells = (e: Entry, kept: readonly number[]): CellNotes[] =>
  (e.cellNotes ?? []).flatMap((n) => {
    const cell = kept.indexOf(n.cell);
    return cell < 0 ? [] : [{ ...n, cell }];
  });

/** insert_note for each new note of a new row's cells: row `r` of its insert, its paragraphs as cell-made.ts names them. */
export const madeCellNotes = (e: Entry | undefined, r: number): InsertNote[] =>
  (e?.cellNotes ?? []).flatMap(({ cell, para, refs }) =>
    noteOps(refs, (para === 0 ? `@r${r}c${cell}` : `@r${r}c${cell}.${para - 1}`) as AnchorId),
  );

/** The new notes of a paired row's cells: one of a cell paragraph this save makes rides on that paragraph's insert. */
export function pairedCellNotes(e: Entry, out: Collect): void {
  const { at } = e.line;
  const placed = out.cellParts.get(`${at.file}:${at.line}`);
  for (const { cell, para, refs } of e.cellNotes ?? []) {
    const own = e.base?.cells?.[cell]?.[para];
    const part = placed === undefined ? own && { anchor: own } : placed[cell]?.[para];
    if (!part) {
      const said = tableShape(
        "A new note of this row goes in once its cells stand as you wrote them: save them first, then type the note's mark after its words.",
      );
      out.problems.push(problem(said, at, lineText(e.line), null));
    } else if ("anchor" in part)
      out.change(out.key(at), { c: "format", anchor: part.anchor, at, ops: noteOps(refs, part.anchor) });
    else part.formats.push(...noteOps(refs, part.self));
  }
}
