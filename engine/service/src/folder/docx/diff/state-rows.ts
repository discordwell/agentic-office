// What the looks of a Word table's cells go with (contracts/states): its body rows as the base holds them, and the words
// a key gives a colour, another table of the file whose words are coloured alike or a line of coloured dots.
import { keyRows, stateColumns, type StateColumn } from "@agentic-office/contracts/states";
import type { AnchorId } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import type { RowLine } from "./line.ts";
import { bodyOf, cellAt, lineOf } from "./state-cells.ts";
import { keysOf } from "./state-keys.ts";

/** A row that shows its cells' looks: a body row, or a key's word in its column. */
export interface StateRow {
  readonly anchor: AnchorId | null;
  readonly line: RowLine;
  /** Of a key: where it shows the look, as the rest of a sentence. */
  readonly key?: string;
}

/** A table's body rows in the base, then its keys', and what each column's looks go with. */
export interface States {
  readonly rows: readonly StateRow[];
  /** The lines of those the save keeps, as it writes them. */
  readonly now: ReadonlyMap<AnchorId, RowLine>;
  readonly columns: readonly (StateColumn | null)[];
}

/** What the looks of table `base` go with, or null where they go with no words. */
export function statesOf(
  view: BaseView,
  base: readonly BaseEntry[],
  now: ReadonlyMap<AnchorId, RowLine>,
): States | null {
  const body = bodyOf(view, base);
  const cells = body.map((b) => lineOf(b).cells.map((_, k) => cellAt(lineOf(b), k)));
  const table = base[0]?.block.kind === "row" ? base[0].block.table : null;
  const keys = keyRows(cells, keysOf(view).filter((g) => g[0]?.at.table !== table));
  const columns = stateColumns(
    cells,
    keys.map((r) => r.cells),
  );
  if (columns.every((c) => c === null)) return null;
  const rows = [
    ...body.map((b): StateRow => ({ anchor: b.anchor, line: lineOf(b) })),
    ...keys.map((r): StateRow => {
      const at = base[0]?.line.at ?? { file: "body.md", line: 0 };
      const line: RowLine = {
        kind: "row",
        at,
        anchor: "new",
        cells: r.cells.map((_, k) => (k === r.column ? [r.at.tokens] : [])),
        fills: r.cells.map((c) => c?.fill || null),
      };
      return { anchor: null, line, key: r.at.said };
    }),
  ];
  return { rows, now, columns };
}
