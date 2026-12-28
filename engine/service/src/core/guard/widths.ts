// What a write may not leave in a table it made or reshaped: a row whose cells' fixed widths mix dxa and pct, a
// pct row past 5000 (the whole table), a dxa row past the table's width, or a grid wider than it was unless an op set
// its widths (a reshaped entry's `widths`). Word sizes a row by its cells' widths, so such a row draws squeezed. A
// fault the table had before the write is not the write's. A cell a pending change deletes is not counted.
import type { EffectDiff, OpEffect } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import { attr, cellWidth, child, children, type Named, type WTable } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";

interface Found {
  readonly n: Named;
  readonly table: WTable;
}

const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

function gridOf(n: Named, tbl: number): number[] {
  const grid = child(n, tbl, "w:tblGrid");
  if (grid < 0) return [];
  return children(n, grid)
    .filter((c) => n.name[c] === "w:gridCol")
    .map((c) => intAttr(n, c, "w", "w") ?? 0);
}

/** The table's width for a dxa row: its w:tblW when that is a dxa width, else its grid's. */
function tableWidth(n: Named, tbl: number): number {
  const tblPr = child(n, tbl, "w:tblPr");
  const tblW = tblPr < 0 ? -1 : child(n, tblPr, "w:tblW");
  const dxa = tblW >= 0 && (attr(n, tblW, "w", "type") ?? "dxa") === "dxa";
  const value = dxa ? (intAttr(n, tblW, "w", "w") ?? 0) : 0;
  return value > 0 ? value : sum(gridOf(n, tbl));
}

/** The width faults of a table, each named once, with the first row (from 1) that shows it. */
function faults(f: Found): Map<string, number> {
  const out = new Map<string, number>();
  const width = tableWidth(f.n, f.table.at);
  for (const [k, row] of f.table.rows.entries()) {
    const cells = row.cells.filter((c) => c.mark?.kind !== "del");
    const widths = cells.flatMap((c) => {
      const w = cellWidth(f.n, c.at);
      return w === null ? [] : [w];
    });
    // One unit of slack per cell, for an author's rounding.
    const total = sum(widths.map((w) => w.value)) - widths.length;
    const units = new Set(widths.map((w) => w.unit));
    const fault =
      units.size > 1
        ? "mixes dxa and pct widths"
        : units.has("pct") && total > 5000
          ? "has pct widths past 5000"
          : units.has("dxa") && total > width
            ? "has dxa widths past the table's width"
            : null;
    if (fault !== null && !out.has(fault)) out.set(fault, k + 1);
  }
  return out;
}

function tableAt(bound: BoundDoc, anchor: AnchorId): Found | null {
  const at = bound.at.get(anchor);
  const story = at === undefined ? undefined : bound.stories[at.story];
  const block = at === undefined ? undefined : story?.story.blocks[at.block];
  if (story === undefined || block?.source.k !== "tbl") return null;
  const n = bound.view.wdoc.stories.find((s) => s.part === story.story.part)?.named;
  return n === undefined ? null : { n, table: block.source.table };
}

/** The tables a write made or reshaped, by anchor: a reshaped row's or cell's table too. */
function written(
  after: BoundDoc,
  effect: OpEffect,
  tableOf: (anchor: AnchorId) => AnchorId | undefined,
): Set<AnchorId> {
  const out = new Set<AnchorId>();
  for (const x of [...(effect.reshaped ?? []), ...effect.inserted.filter((i) => i.copied !== true)]) {
    const table = tableAt(after, x.anchor) === null ? tableOf(x.anchor) : x.anchor;
    if (table !== undefined) out.add(table);
  }
  return out;
}

/** A diff for each table the write left with a width fault it did not have before; `tableOf` is the after's. */
export function widthDiffs(
  before: BoundDoc,
  after: BoundDoc,
  effect: OpEffect,
  tableOf: (anchor: AnchorId) => AnchorId | undefined,
): EffectDiff[] {
  const out: EffectDiff[] = [];
  for (const anchor of written(after, effect, tableOf)) {
    const now = tableAt(after, anchor);
    if (now === null) continue;
    const was = tableAt(before, anchor);
    const had = was === null ? new Map<string, number>() : faults(was);
    const detail = [...faults(now)].flatMap(([fault, row]) =>
      had.has(fault) ? [] : [`row ${row} ${fault}`],
    );
    const old = was === null ? [] : gridOf(was.n, was.table.at);
    const asked = (effect.reshaped ?? []).some((r) => r.anchor === anchor && r.widths === true);
    if (was !== null && !asked && sum(gridOf(now.n, now.table.at)) > sum(old) + old.length)
      detail.push("its grid is wider than before");
    if (detail.length > 0) out.push({ anchor, what: "table_widths", detail: detail.join("; ") });
  }
  return out;
}
