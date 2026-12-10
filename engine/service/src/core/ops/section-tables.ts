// A section's tables when a set_section changes the width of its text: each body table of the section no wider than
// the old text keeps its share of the new, so a table that filled the text fills it still. Written as a set_table of
// the table's widths (table-format.ts) under the section's own op, with a table_refit note the receipt names it by. A
// table in a content control is a body table too. A table wider than the old text (one put on a landscape page to
// fit) keeps its widths, as do one Word sizes itself (a share of the page, or AutoFit with no fixed width), one inside
// another table, and one another operation of the batch writes in.
import type { AnchorId, SetTable } from "@agentic-office/types";
import { attr, cellWidth, child, gridWidths, type Named, type WTable } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import type { Plan } from "./plan.ts";
import type { SectionPlan } from "./section.ts";
import { bodyChild, sectionFrom } from "./section.ts";
import { tableTouches } from "./table-clash.ts";
import { shares } from "./table-fit.ts";
import { resolveTableFormat, type TableFormatPlan } from "./table-format.ts";
import type { Context } from "./targets.ts";

/** Wider than the old text by more than this share, a table was set past it on purpose. */
const PAST = 0.02;
/** What a body table can sit in and still run in the body's text. */
const WRAPPERS: ReadonlySet<string> = new Set(["w:sdt", "w:sdtContent", "w:customXml"]);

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

/** The table runs in the body's text: each element between it and w:body is a content control or custom XML. */
function inBody(n: Named, at: number): boolean {
  for (let x = n.t.parent[at] ?? -1; x >= 0; x = n.t.parent[x] ?? -1) {
    if (n.name[x] === "w:body") return true;
    if (!WRAPPERS.has(n.name[x] ?? "")) return false;
  }
  return false;
}

/** A w:tblW or w:tcW of a width in twips Word holds to; its type defaults to dxa. */
const fixedWidth = (n: Named, el: number): boolean =>
  el >= 0 && (attr(n, el, "w", "type") ?? "dxa") === "dxa" && (intAttr(n, el, "w", "w") ?? 0) > 0;

/**
 * Word sizes the table itself, so it keeps its widths: its width is a share of the page, or its layout is AutoFit and
 * neither it nor a cell has a fixed width, so Word fits the columns to their words.
 */
function wordSized(n: Named, table: WTable): boolean {
  const tblPr = child(n, table.at, "w:tblPr");
  const tblW = tblPr < 0 ? -1 : child(n, tblPr, "w:tblW");
  if (tblW >= 0 && attr(n, tblW, "w", "type") === "pct") return true;
  const layout = tblPr < 0 ? -1 : child(n, tblPr, "w:tblLayout");
  if (layout >= 0 && attr(n, layout, "w", "type") === "fixed") return false;
  const cells = table.rows.flatMap((r) => r.cells);
  return (
    !fixedWidth(n, tblW) &&
    cells.every((c) => {
      const w = cellWidth(n, c.at);
      return w === null || w.unit !== "dxa" || w.value <= 0;
    })
  );
}

/** The table's grid width and its grid scaled from the old text width to the new, or null when it keeps its widths. */
function scaled(
  n: Named,
  table: WTable,
  text: NonNullable<SectionPlan["text"]>,
): { readonly was: number; readonly grid: number[] } | null {
  if (wordSized(n, table)) return null;
  const grid = gridWidths(n, table.at);
  const total = grid.reduce((a, b) => a + b, 0);
  if (grid.length === 0 || total <= 0 || total > text.was * (1 + PAST)) return null;
  return { was: total, grid: shares(grid, Math.round((total * text.now) / text.was)) };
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
      if (!inBody(n, table.at) || sectionFrom(n, bodyChild(n, table.at)) !== p.sect) return [];
      const inside = body.story.blocks.some(
        (x, j) =>
          x.path.length > b.path.length &&
          b.path.every((k, d) => x.path[d] === k) &&
          busy.has(body.anchors[j] as AnchorId),
      );
      const fit = busy.has(anchor) || inside ? null : scaled(n, table, text);
      if (fit === null) return [];
      const op: SetTable = { op: "set_table", anchor, widths: fit.grid.map((w) => w / 20) };
      const plan = resolveTableFormat(c, op, p.index, p.op);
      if (!plan.ok) return [];
      const now = fit.grid.reduce((a, w) => a + w, 0);
      return [
        { ...plan.value, notes: [{ note: "table_refit", anchor, was: fit.was / 20, now: now / 20 }] },
      ];
    });
  });
}
