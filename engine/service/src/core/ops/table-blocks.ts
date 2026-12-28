// The blocks of an insert_blocks with `cells` or `rows` checked before they are placed (table-insert.ts): one kind of
// block, of the kind its anchor takes, no markup in their texts, and a new table's rows even and its looks of its shape.
import type { RefusalReason } from "@agentic-office/contracts";
import type { BlockKind, InsertBlocks, NewBlock } from "@agentic-office/types";
import { linedIssue } from "./table-lined.ts";
import { markupIn } from "./text.ts";

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** True when the block is one of the file's own, moved whole (NewBlock.moved without words). */
export const isMovedWhole = (b: NewBlock): boolean =>
  b.moved === true && b.text === undefined && b.cells === undefined && b.rows === undefined;

/** True when the block is a row, a column or a table rather than a paragraph. */
export const isTableBlock = (b: NewBlock): boolean =>
  b.cells !== undefined || b.rows !== undefined || isMovedWhole(b);

/**
 * Each block has exactly one of text, cells and rows, of the kind its anchor takes: `cells` at a row or cell anchor,
 * else `text`, a picture or a list of contents in every block or one block of `rows`; and no markup in a row's or a column's texts.
 */
export function blocksProblem(
  op: InsertBlocks,
  index: number,
  kind: BlockKind,
  literal?: boolean,
): RefusalReason | null {
  const cells = kind === "row" || kind === "cell";
  if (kind !== "cell" && op.blocks.length === 1 && op.blocks.every(isMovedWhole)) return null;
  const want = cells ? "cells" : op.blocks.some((b) => b.rows !== undefined) ? "rows" : "text";
  for (const [k, b] of op.blocks.entries()) {
    if ((b.picture !== undefined || b.contents !== undefined) && want === "text") continue;
    const path = `ops[${index}].blocks[${k}]`;
    const given = (["text", "cells", "rows"] as const).filter((f) => b[f] !== undefined);
    if (given.length !== 1 || given[0] !== want)
      return issue(
        path,
        `has ${given.join(" and ") || "none of text, cells and rows"}`,
        cells ? "`cells` alone" : "`text` alone, or one block of `rows` for a new table",
      );
    if (want === "text") continue;
    if (want === "cells" && b.heights !== undefined && b.heights.length !== 1)
      return issue(`${path}.heights`, `${b.heights.length} heights`, "one height or null");
    if (b.links !== undefined)
      return issue(
        `${path}.links`,
        `a block of \`${want}\` has no text to link`,
        "links on a block of `text`",
      );
    const texts = want === "cells" ? (b.cells ?? []) : (b.rows ?? []).flat();
    // A copy's token is the one ⟦…⟧ a text may hold.
    const bare = (x: string): string =>
      (b.fields ?? []).reduce((s, f) => s.replaceAll(f, " ".repeat(f.length)), x);
    for (const [j, text] of texts.entries()) {
      const markup = markupIn(bare(text), index, `${path}.${want}[${j}]`, false, "", literal);
      if (markup !== null) return markup;
    }
  }
  return null;
}

/** A new table's block that is not one: uneven or empty rows, tableStyle with like, widths of the wrong count. */
export function tableBlockProblem(b: NewBlock, index: number, width: number): RefusalReason | null {
  const rows = b.rows ?? [];
  const bad = rows.findIndex((r) => r.length !== width || r.length === 0);
  if (rows.length === 0 || bad >= 0)
    return issue(
      `ops[${index}].blocks[0].rows`,
      bad >= 0 ? `row ${bad + 1} has ${rows[bad]?.length ?? 0} cells` : "no rows",
      `rows of ${width || 1} or more cells each, all of one length`,
    );
  if (b.tableStyle !== undefined && b.like !== undefined)
    return issue(
      `ops[${index}].blocks[0].tableStyle`,
      "tableStyle with like",
      "like to copy a table, or tableStyle to name a table style",
    );
  if (b.widths !== undefined && b.widths.length !== width)
    return issue(
      `ops[${index}].blocks[0].widths`,
      `${b.widths.length} widths for ${width} columns`,
      `${width} positive numbers, each column's share of the text width`,
    );
  const lone = b.covered?.findIndex((x, k) => x && (k % width === 0 || (rows.flat()[k] ?? "") !== ""));
  if (lone !== undefined && lone >= 0)
    return issue(
      `ops[${index}].blocks[0].covered`,
      `cell ${(lone % width) + 1} of row ${Math.floor(lone / width) + 1} has words or none before it`,
      "an empty cell after another of its row",
    );
  const over = b.merges?.findIndex((m, k) => m === "continue" && (k < width || (rows.flat()[k] ?? "") !== ""));
  if (over !== undefined && over >= 0)
    return issue(
      `ops[${index}].blocks[0].merges`,
      `cell ${(over % width) + 1} of row ${Math.floor(over / width) + 1} has words or none above it`,
      "an empty cell under another of its column",
    );
  if (b.heights !== undefined && b.heights.length !== rows.length)
    return issue(
      `ops[${index}].blocks[0].heights`,
      `${b.heights.length} heights for ${rows.length} rows`,
      "one height or null per row",
    );
  return linedIssue(b.lined, index, width);
}
