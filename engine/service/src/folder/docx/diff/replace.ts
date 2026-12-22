// Rows that no longer fit the table are saved as a new table like the old one, and the old one deleted: a deletion
// and an insertion, tracked as such where changes are tracked. A new table goes at a paragraph
// (core/ops/table-insert.ts), so it goes after the paragraph before the old table, or else before the one after it;
// Word then needs a paragraph between it and the old table, which the core adds (table-look.ts).
import type { AnchorId, NewBlock } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import type { Makes } from "./copies.ts";
import { reshaped, rowsOf, type TableRun } from "./rows.ts";
import { newTable, tableFields } from "./new-cells.ts";
import { newTableCells } from "./moved-cells.ts";
import type { Entry, Seq } from "./seq.ts";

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

/** The look a new table takes from its line: rows kept and cells' space; `rest`, words it cannot take. */
function carried(look: Entry["look"]): {
  readonly block: Pick<NewBlock, "kept" | "cellSpaceBefore" | "cellSpaceAfter">;
  readonly rest: boolean;
} {
  const { spaceBefore: before, spaceAfter: after, ...others } = look?.cells ?? {};
  return {
    block: {
      ...(look?.kept === true ? { kept: true as const } : {}),
      ...(before === undefined ? {} : { cellSpaceBefore: before }),
      ...(after === undefined ? {} : { cellSpaceAfter: after }),
    },
    rest: (look?.para ?? null) !== null || Object.keys(others).length > 0,
  };
}

/** Each table this save replaces, its rows of another shape, with where its new table goes: its place, or its lines'. */
export function replacements(
  view: BaseView,
  seq: Seq,
  runs: readonly (TableRun & { readonly first: number })[],
): Map<AnchorId, Beside> {
  return new Map(
    runs.flatMap((r) => {
      const moved = seq.entries[r.first]?.relocated;
      const beside =
        r.table !== null && reshaped(view, seq.group, r)
          ? (moved ?? besideOf(view, seq.group, r.table))
          : null;
      const nowhere = beside === null || (beside.after === null && beside.before === null);
      return r.table === null || nowhere ? [] : [[r.table, beside] as const];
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
  const made = newTable(view, run.rows, out, copies);
  const at = run.rows.map((e) => e.line.at);
  const line = head?.line.at ?? at[0];
  if (table === null || made === null || line === undefined) return;
  const rows = rowsOf(view, group, table);
  out.replaced.add(table);
  for (const r of rows) out.replaced.add(r.anchor);
  const key = out.key(at[0] ?? line);
  const look = carried(head?.look);
  const had = out.copied.size;
  const formats = newTableCells(view, run.rows, made, out, false);
  out.change(key, {
    c: "inserted",
    at,
    ...beside,
    blocks: [
      { ...tableFields(run.rows, made), like: table, replaces: true, ...keep, ...look.block },
    ],
    ...(formats.length === 0 ? {} : { formats }),
  });
  // Its cells' paragraphs the new table copies go after the copies.
  const copied = out.copied.size > had ? { copied: true as const } : {};
  out.change(key, { c: "deleted", anchors: [table], was: [line], ...copied });
  out.notes.push({ note: "table_replaced", at: line });
  if (look.rest) out.notes.push({ note: "table_look_unset", at: line });
  out.joined.push([line, ...at]);
}
