// Rows that no longer fit the table are saved as a new table like the old one, and the old one deleted: a deletion
// and an insertion, tracked as such where changes are tracked. A new table goes at a paragraph
// (core/ops/table-insert.ts), so it goes after the paragraph before the old table, or else before the one after it;
// Word then needs a paragraph between it and the old table, which the core adds (table-look.ts).
import type { AnchorId, NewBlock } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import type { Makes } from "./copies.ts";
import { reshaped, rowsOf, type TableRun } from "./rows.ts";
import { newTable } from "./new-cells.ts";
import type { Entry, Seq } from "./seq.ts";

/** Whether a cell of these rows holds a comment, which goes with the old table. */
function commented(view: BaseView, rows: readonly BaseEntry[]): boolean {
  return rows.some((r) =>
    (r.cells ?? []).flat().some((a) => {
      const b = view.base.blocks.get(a)?.block;
      return b !== undefined && "comments" in b && b.comments.length > 0;
    }),
  );
}

export interface Beside {
  readonly after: AnchorId | null;
  readonly before: AnchorId | null;
}

/** The paragraph beside the old table that the new one goes at; null when a table or nothing is on both sides. */
export function besideOf(view: BaseView, group: string, table: AnchorId): Beside | null {
  const rows = rowsOf(view, group, table);
  const seq = view.groups.get(group) ?? [];
  const prev = seq[seq.findIndex((e) => e.anchor === table) - 1];
  const next = seq[seq.findIndex((e) => e.anchor === rows.at(-1)?.anchor) + 1];
  if (prev !== undefined && "text" in prev.block) return { after: prev.anchor, before: null };
  if (next !== undefined && "text" in next.block) return { after: null, before: next.anchor };
  return null;
}

/** The look a new table takes from its line: rows kept and cells' space after; `rest`, words it cannot take. */
function carried(look: Entry["look"]): {
  readonly block: { readonly kept?: true; readonly cellSpaceAfter?: number };
  readonly rest: boolean;
} {
  const after = look?.cells?.spaceAfter;
  const others = Object.keys(look?.cells ?? {}).some((k) => k !== "spaceAfter");
  return {
    block: {
      ...(look?.kept === true ? { kept: true as const } : {}),
      ...(after === undefined ? {} : { cellSpaceAfter: after }),
    },
    rest: (look?.para ?? null) !== null || others,
  };
}

/** Each table this save replaces, with where its new table goes: one moved whole (seq.ts), or one reshaped in place. */
export function replacements(
  view: BaseView,
  seq: Seq,
  runs: readonly (TableRun & { readonly first: number })[],
): Map<AnchorId, Beside> {
  return new Map(
    runs.flatMap((r) => {
      const moved = seq.entries[r.first]?.relocated;
      const beside =
        moved ??
        (r.table !== null && reshaped(view, seq.group, r)
          ? besideOf(view, seq.group, r.table)
          : null);
      return r.table === null || beside === null ? [] : [[r.table, beside] as const];
    }),
  );
}

/**
 * The old table's rows as a new table like it at `beside`, then the old table deleted, saved together; a row that
 * cannot be a new row is told as a problem. `head`: the table's own line, whose look words the new table takes;
 * `copies`: the tokens a cell's text makes; `keep`: how it keeps on a page (table-keep.ts).
 */
export function replaceTable(
  view: BaseView,
  group: string,
  run: TableRun,
  head: Entry | undefined,
  beside: Beside,
  copies: Makes,
  out: Collect,
  keep: Pick<NewBlock, "kept" | "withNext">,
): void {
  const table = run.table;
  const made = newTable(run.rows, out, copies);
  const at = run.rows.map((e) => e.line.at);
  const line = head?.line.at ?? at[0];
  if (table === null || made === null || line === undefined) return;
  const rows = rowsOf(view, group, table);
  out.replaced.add(table);
  for (const r of rows) out.replaced.add(r.anchor);
  const key = out.key(at[0] ?? line);
  const look = carried(head?.look);
  out.change(key, {
    c: "inserted",
    at,
    ...beside,
    blocks: [{ ...made, like: table, ...keep, ...look.block }],
  });
  out.change(key, { c: "deleted", anchors: [table], was: [line] });
  out.notes.push({ note: "table_replaced", at: line });
  if (look.rest) out.notes.push({ note: "table_look_unset", at: line });
  if (commented(view, rows)) out.notes.push({ note: "table_comments_lost", at: line });
  out.joined.push([line, ...at]);
}
