// A section's tables when a set_section changes the width of its text: each body table of the section that filled the
// old text fills the new, and one narrower than its new text keeps its widths, narrowed to it where it no longer fits.
// Written as a set_table of the table's widths (table-format.ts) under the section's own op, with a table_refit note
// the receipt names it by. A table in custom XML or a block content control runs in the body's text too; one a control
// holds is written under the control's anchor. A table wider than the old text (one put on a landscape page to fit)
// keeps its widths, as do one Word sizes itself (a share of the page, or AutoFit with no fixed width), one inside
// another table, one another operation of the batch writes in, and one the set_section names (keepWidths).
import type { AnchorId, SetTable } from "@agentic-office/types";
import {
  attr,
  cellWidth,
  child,
  gridWidths,
  type Named,
  type WBlock,
  type WTable,
} from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import type { Plan } from "./plan.ts";
import type { SectionPlan } from "./section.ts";
import { bodyChild, sectionFrom } from "./section.ts";
import { tableTouches } from "./table-clash.ts";
import { shares } from "./table-fit.ts";
import { formatTableAt, resolveTableFormat, type TableFormatPlan } from "./table-format.ts";
import type { Context } from "./targets.ts";

/** Wider than the old text by more than this share, a table was set past it on purpose. */
const PAST = 0.02;
/** Narrower than the old text by more than this share, a table does not fill it: widths typed in whole points do. */
const SHORT = 0.01;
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
export function wordSized(n: Named, table: WTable): boolean {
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

/** How far from the left margin the table's own indent sets it, in twips; 0 for a centred or right-aligned one. */
export function indentOf(n: Named, table: WTable): number {
  const tblPr = child(n, table.at, "w:tblPr");
  const jc = child(n, tblPr, "w:jc");
  if (jc >= 0 && ["center", "right", "end"].includes(attr(n, jc, "w", "val") ?? "")) return 0;
  const ind = child(n, tblPr, "w:tblInd");
  return ind < 0 || (attr(n, ind, "w", "type") ?? "dxa") !== "dxa"
    ? 0
    : (intAttr(n, ind, "w", "w") ?? 0);
}

/** The table's grid width and its grid in the new text's width, or null when it keeps its widths. */
function refitted(
  n: Named,
  table: WTable,
  text: NonNullable<SectionPlan["text"]>,
): { readonly was: number; readonly grid: number[] } | null {
  if (wordSized(n, table)) return null;
  const grid = gridWidths(n, table.at);
  const total = grid.reduce((a, b) => a + b, 0);
  if (grid.length === 0 || total <= 0 || total > text.was * (1 + PAST)) return null;
  const reach = total + Math.max(0, indentOf(n, table));
  const fills = reach >= text.was * (1 - SHORT);
  if (!fills && reach <= text.now) return null;
  const now = total + text.now - (fills ? text.was : reach);
  return now <= 0 ? null : { was: total, grid: shares(grid, now) };
}

/** The tables a block content control holds, in the controls inside it too, and not in a table's cells. */
const heldTables = (blocks: readonly WBlock[]): WTable[] =>
  blocks.flatMap((x) => (x.k === "tbl" ? [x] : x.k === "sdt" ? heldTables(x.blocks) : []));

/** The set_table plans that fit each table to the text width a section plan of the batch changes. */
export function sectionTables(c: Context, plans: readonly Plan[]): TableFormatPlan[] {
  const body = c.bound.stories.find((s) => s.story.scope === "body");
  const n = c.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (body === undefined || n === undefined) return [];
  const busy = written(plans);
  return plans.flatMap((p) => {
    if (p.k !== "section" || p.text === null) return [];
    const text = p.text;
    const own = new Set(p.keepWidths);
    return body.story.blocks.flatMap((b, i): TableFormatPlan[] => {
      const anchor = body.anchors[i];
      const s = b.source;
      if ((s.k !== "tbl" && s.k !== "sdt") || anchor === undefined) return [];
      const inside = body.story.blocks.some(
        (x, j) =>
          x.path.length > b.path.length &&
          b.path.every((k, d) => x.path[d] === k) &&
          busy.has(body.anchors[j] as AnchorId),
      );
      if (busy.has(anchor) || own.has(anchor) || inside) return [];
      // A control's tables have no anchor of their own: each is written under the control's.
      const tables = s.k === "tbl" ? [s.table] : heldTables(s.sdt.blocks);
      return tables.flatMap((table) => {
        if (!inBody(n, table.at) || sectionFrom(n, bodyChild(n, table.at)) !== p.sect) return [];
        const fit = refitted(n, table, text);
        if (fit === null) return [];
        const op: SetTable = { op: "set_table", anchor, widths: fit.grid.map((w) => w / 20) };
        const at = { table, anchor, path: b.path, rows: table.rows };
        const plan =
          s.k === "tbl"
            ? resolveTableFormat(c, op, p.index, p.op)
            : formatTableAt(c, body.story.part, at, [], op, p.index, p.op);
        if (!plan.ok) return [];
        const now = fit.grid.reduce((a, w) => a + w, 0);
        const note = { note: "table_refit" as const, anchor, was: fit.was / 20, now: now / 20 };
        return [{ ...plan.value, notes: [note] }];
      });
    });
  });
}
