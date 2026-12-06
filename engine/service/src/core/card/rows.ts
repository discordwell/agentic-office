// The rows and columns a turn added and deleted, from the base and the draft, never from the receipts: a row by its
// anchor, and a column by the cells a kept row gained or lost, the most of any row of its table.
import type { ChangeCard, DocState } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors } from "../anchors/bind.ts";
import { viewOf } from "../projection/view.ts";

/** Each row a reader sees: its table and its cells' anchors. */
function rowsOf(state: DocState): Map<AnchorId, { table: AnchorId; cells: Set<AnchorId> }> {
  const out = new Map<AnchorId, { table: AnchorId; cells: Set<AnchorId> }>();
  let bound;
  try {
    bound = bindAnchors(viewOf(state.doc), state.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return out;
    throw error;
  }
  for (const s of bound.stories)
    s.story.blocks.forEach((b, i) => {
      if (b.body.k !== "row") return;
      const at = (k: number): AnchorId => s.anchors[k] ?? ("" as AnchorId);
      // A cell whose deletion is pending is gone from the accepted view, as a row is.
      const kept = b.body.grid.filter((k) => {
        const cell = s.story.blocks[k]?.body;
        return cell?.k !== "cell" || cell.pending?.kind !== "cell_deletion";
      });
      out.set(at(i), { table: at(b.body.table), cells: new Set(kept.map(at)) });
    });
  return out;
}

/** The most cells one kept row of each table gained (or lost), summed over tables. */
function columns(
  from: ReadonlyMap<AnchorId, { table: AnchorId; cells: Set<AnchorId> }>,
  to: ReadonlyMap<AnchorId, { table: AnchorId; cells: Set<AnchorId> }>,
): number {
  const most = new Map<AnchorId, number>();
  for (const [row, was] of from) {
    const now = to.get(row);
    if (now === undefined) continue;
    const gone = [...was.cells].filter((c) => !now.cells.has(c)).length;
    most.set(was.table, Math.max(most.get(was.table) ?? 0, gone));
  }
  return [...most.values()].reduce((a, b) => a + b, 0);
}

export function rowAndColumnCounts(
  base: DocState,
  draft: DocState,
): Pick<ChangeCard, "rows" | "columns"> {
  const b = rowsOf(base);
  const d = rowsOf(draft);
  return {
    rows: {
      added: [...d.keys()].filter((r) => !b.has(r)).length,
      deleted: [...b.keys()].filter((r) => !d.has(r)).length,
    },
    columns: { added: columns(d, b), deleted: columns(b, d) },
  };
}

/** What a new file holds, as a person counts it: its body's paragraphs with text outside tables, each table's rows. */
export function fileCounts(draft: DocState): NonNullable<ChangeCard["made"]> {
  const body = viewOf(draft.doc).stories.find((s) => s.scope === "body")?.blocks ?? [];
  const top = body.filter((b) => b.path.length === 1);
  return {
    paragraphs: top.filter((b) => b.body.k === "text" && b.body.text !== "").length,
    tables: top.flatMap((b) => (b.body.k === "table" ? [b.body.rows] : [])),
  };
}
