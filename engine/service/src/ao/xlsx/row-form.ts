// Several cells' lines typed on one, `A4: Rope | B4: 4 | C4: =B4*2`, are a row in all but form: beside the lines a cell
// each, the refusal gives that row as the folder writes a row, in its block's line where it is in one, else on a line
// under a heading of its own.
import { columnNumber, formatA1 } from "@agentic-office/types";
import { blockOf } from "./blocks.ts";
import type { Ctx } from "./diff-ctx.ts";
import { rowKey } from "./sheet.ts";
import { writtenPart } from "./text.ts";

const CELL_LINE = /^([A-Z]{1,3})(\d{1,7}): (.*)$/u;

/** The sentence that gives `lines`, one a cell, as one row line; "" where they are no cells side by side in one row. */
export function rowForm(c: Ctx, lines: readonly string[] | undefined): string {
  const cells = (lines ?? []).flatMap((l) => {
    const m = CELL_LINE.exec(l);
    return m === null ? [] : [{ col: columnNumber(m[1] ?? "A"), row: Number(m[2]), text: writtenPart((m[3] ?? "").trim()) }];
  });
  const [first] = cells;
  if (first === undefined || cells.length !== lines?.length || cells.some((x) => x.row !== first.row)) return "";
  const { row, col: left } = first;
  const line = (texts: readonly string[]): string => `"${[String(row), ...texts].join(" | ")}"`;
  const block = blockOf(c.base.blocks, row);
  if (block !== undefined) {
    if (cells.some((x) => x.col < block.left || x.col > block.right)) return "";
    const held = c.base.entries.get(rowKey(row));
    const texts = Array.from({ length: block.right - block.left + 1 }, (_, k) => (held?.kind === "row" ? (held.cells[k] ?? "") : ""));
    for (const x of cells) texts[x.col - block.left] = x.text;
    return `. Row ${row} has a line in its block to change instead: ${line(texts)}`;
  }
  if (cells.some((x, k) => x.col !== left + k)) return "";
  const area = formatA1({ top: row, left, bottom: row, right: left + cells.length - 1 }, null);
  return `. A row can be one line too: ${line(cells.map((x) => x.text))} under "## ${area}: a row a line"`;
}
