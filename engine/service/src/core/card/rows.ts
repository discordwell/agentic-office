// The rows and columns a turn added and deleted, from the base and the draft, never from the receipts: a row by its
// anchor, and a column by the cells a kept row gained or lost, the most of any row of its table.
import type { ChangeCard, DocState } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, type BoundStory } from "../anchors/bind.ts";
import { keptByRun } from "../kept.ts";
import { viewOf } from "../projection/view.ts";

type Rows = ReadonlyMap<AnchorId, { readonly table: AnchorId; readonly cells: ReadonlySet<AnchorId> }>;
const NONE: Rows = new Map();
const rowsBy = keptByRun<readonly (readonly [AnchorId, { readonly table: AnchorId; readonly cells: ReadonlySet<AnchorId> }])[]>();

/** Each row a reader sees: its table and its cells' anchors. */
function rowsOf(state: DocState): Rows {
  try {
    const bound = bindAnchors(viewOf(state.doc), state.anchors);
    return new Map(bound.stories.flatMap((s) => [...rowsBy(s.story.blocks, [s.anchors], [], (from, to) => rowsFrom(s, from, to))].flat()));
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return NONE;
    throw error;
  }
}

const rowsFrom = (s: BoundStory, from: number, to: number): (readonly [AnchorId, { readonly table: AnchorId; readonly cells: ReadonlySet<AnchorId> }])[] =>
  s.story.blocks.slice(from, to).flatMap((b, i) => {
    if (b.body.k !== "row") return [];
    const at = (k: number): AnchorId => s.anchors[k] ?? ("" as AnchorId);
    // A cell whose deletion is pending is gone from the accepted view, as a row is.
    const kept = b.body.grid.filter((k) => {
      const cell = s.story.blocks[k]?.body;
      return cell?.k !== "cell" || cell.pending?.kind !== "cell_deletion";
    });
    return [[at(from + i), { table: at(b.body.table), cells: new Set(kept.map(at)) }] as const];
  });

/** The most cells one kept row of each table gained (or lost), summed over tables. */
function columns(from: Rows, to: Rows): number {
  const most = new Map<AnchorId, number>();
  for (const [row, was] of from) {
    const now = to.get(row);
    if (now === undefined || now === was) continue;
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
