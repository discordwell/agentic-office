// A cell line, or a cell of a row line, that writes a cell in a row or a column a delete line of the same save deletes:
// the cell goes with its line, so the write would be lost, and the delete would be read against a cell the save had
// just written, as if the workbook had changed under it. The line is named not written, with where its address points
// once the delete is written.
import { columnLetters, parseA1 } from "@agentic-office/types";
import type { Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";

type Delete = Extract<SheetEdit, { kind: "delete" }>;

/** The delete line of the save that deletes the cell's row or column, if any. */
function deleting(c: Ctx, row: number, col: number): Delete | undefined {
  return c.edits.find(
    (e): e is Delete =>
      e.kind === "delete" &&
      e.from.gone !== true &&
      ((e.axis === "rows" && e.first <= row && row <= e.last) ||
        (e.axis === "cols" && e.first <= col && col <= e.last)),
  );
}

/** Each set or note of a cell a delete line of the same save deletes, taken out; one a line writes named not written. */
export function inDeletedLines(c: Ctx): void {
  const out = c.edits.filter((e) => {
    if ((e.kind !== "set" && e.kind !== "note") || e.under !== undefined) return true;
    const p = parseA1(e.at);
    const d = p.ok ? deleting(c, p.range.top, p.range.left) : undefined;
    if (d === undefined || !p.ok) return true;
    if (e.from.gone === true) return false;
    const what = d.axis === "rows" ? "row" : "column";
    const line = d.axis === "rows" ? `row ${p.range.top}` : `column ${columnLetters(p.range.left)}`;
    const [n] = d.from.lines;
    c.problems.push({
      file: c.path,
      line: e.from.lines[0] ?? null,
      text: `${e.at}: ${e.from.after}`,
      why: `${line} is one this save deletes${n === undefined ? "" : ` (line ${n})`}, and its cells go with it: once the delete is written, ${e.at} is the cell of the ${what} that takes its place, so write the line again in the folder laid out anew if that is the cell you meant, or keep the ${what}`,
    });
    return false;
  });
  c.edits.splice(0, c.edits.length, ...out);
}
