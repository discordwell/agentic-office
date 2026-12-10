// A section's tables when a set_section changes the width of its text: each body table of the section no wider than
// the old text keeps its share of the new, so a table that filled the text fills it still. Written as a set_table of
// the table's widths (table-format.ts) under the section's own op. A table wider than the old text (one put on a
// landscape page to fit) keeps its widths, as do one whose width is a share of the page already, one inside a content
// control or another table, and one another operation of the batch writes in.
import type { AnchorId, SetTable } from "@agentic-office/types";
import { attr, child, gridWidths, type Named, type WTable } from "../wml/index.ts";
import type { Plan } from "./plan.ts";
import type { SectionPlan } from "./section.ts";
import { bodyChild, sectionFrom } from "./section.ts";
import { tableTouches } from "./table-clash.ts";
import { shares } from "./table-fit.ts";
import { resolveTableFormat, type TableFormatPlan } from "./table-format.ts";
import type { Context } from "./targets.ts";

/** Wider than the old text by more than this share, a table was set past it on purpose. */
const PAST = 0.02;

/** The blocks each plan writes in, by anchor. */
function written(plans: readonly Plan[]): Set<AnchorId> {
  return new Set(
    plans.flatMap((p): AnchorId[] => {
      if (p.k === "replace")
        return [p.target.anchor, ...(p.joined === undefined ? [] : [p.joined.target.anchor])];
      if (p.k === "insert" || p.k === "format" || p.k === "table") return [p.target.anchor];
      if (p.k === "delete")
        return [...p.targets.map((t) => t.target.anchor), ...tableTouches(p).map((t) => t.anchor)];
      if (p.k === "rows" || p.k === "columns") return [p.t.target.anchor, p.t.grid.anchor];
      return p.k === "tablefmt" ? [p.anchor] : [];
    }),
  );
}

/** The table's grid scaled from the old text width to the new, or null when it keeps its widths. */
function scaled(n: Named, table: WTable, text: NonNullable<SectionPlan["text"]>): number[] | null {
  const tblPr = child(n, table.at, "w:tblPr");
  const tblW = tblPr < 0 ? -1 : child(n, tblPr, "w:tblW");
  if (tblW >= 0 && attr(n, tblW, "w", "type") === "pct") return null;
  const grid = gridWidths(n, table.at);
  const total = grid.reduce((a, b) => a + b, 0);
  if (grid.length === 0 || total <= 0 || total > text.was * (1 + PAST)) return null;
  return shares(grid, Math.round((total * text.now) / text.was));
}

/** The set_table plans that keep each table's share of the text width a section plan of the batch changes. */
export function sectionTables(c: Context, plans: readonly Plan[]): TableFormatPlan[] {
  const body = c.bound.stories.find((s) => s.story.scope === "body");
  const n = c.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (body === undefined || n === undefined) return [];
  const busy = written(plans);
  return plans.flatMap((p) => {
    if (p.k !== "section" || p.text === null) return [];
    const text = p.text;
    return body.story.blocks.flatMap((b, i): TableFormatPlan[] => {
      const anchor = body.anchors[i];
      if (b.source.k !== "tbl" || anchor === undefined) return [];
      const table = b.source.table;
      if (bodyChild(n, table.at) !== table.at || sectionFrom(n, table.at) !== p.sect) return [];
      const inside = body.story.blocks.some(
        (x, j) =>
          x.path.length > b.path.length &&
          b.path.every((k, d) => x.path[d] === k) &&
          busy.has(body.anchors[j] as AnchorId),
      );
      const grid = busy.has(anchor) || inside ? null : scaled(n, table, text);
      if (grid === null) return [];
      const op: SetTable = { op: "set_table", anchor, widths: grid.map((w) => w / 20) };
      const plan = resolveTableFormat(c, op, p.index, p.op);
      return plan.ok ? [plan.value] : [];
    });
  });
}
