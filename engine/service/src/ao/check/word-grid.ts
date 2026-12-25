// The tables of a Word file whose columns are all equally wide while their cells ask for other widths (widthsAsked), and
// those of fixed widths whose cells ask for more than the page has while their columns fit it.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, setupOf, viewOf, type Named } from "../../core/index.ts";
import { bodyChild, sectionFrom } from "../../core/ops/section.ts";
import { gridWidths, rowWidth, widthsAsked } from "../../core/wml/index.ts";

export interface EvenGrid {
  /** Its place among the text's tables, from 0. */
  readonly at: number;
  /** What the cells of a row ask for, in points. */
  readonly cells: readonly number[];
}

export function evenGrids(doc: OpenDocument): EvenGrid[] {
  const body = viewOf(doc).wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  return body.blocks
    .filter((b) => b.k === "tbl")
    .flatMap((t, at) => {
      const cells = widthsAsked(body.named, t.at);
      return cells === null ? [] : [{ at, cells: cells.map((w) => w / 20) }];
    });
}

export interface PastPage {
  /** Its place among the text's tables, from 0. */
  readonly at: number;
  /** What the cells of its narrowest row ask for together, and what the columns are, in points. */
  readonly cells: number;
  readonly columns: readonly number[];
}

/** Whether Word takes the cells' widths as they are: the table's own width is left to them. */
function isFixed(n: Named, tbl: number): boolean {
  const [own, layout] = ["w:tblW", "w:tblLayout"].map((name) => child(n, child(n, tbl, "w:tblPr"), name));
  if (layout === undefined || layout < 0 || attr(n, layout, "w", "type") !== "fixed") return false;
  return own === undefined || own < 0 || attr(n, own, "w", "type") === "auto";
}

export function cellsPastPage(doc: OpenDocument): PastPage[] {
  const body = viewOf(doc).wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  const n = body.named;
  return body.blocks
    .filter((b) => b.k === "tbl")
    .flatMap((t, at): PastPage[] => {
      const sect = sectionFrom(n, bodyChild(n, t.at));
      if (sect < 0 || !isFixed(n, t.at)) return [];
      const columns = gridWidths(n, t.at);
      const rows = t.rows.map((r) => rowWidth(n, r.cells.map((c) => c.at)));
      const cells = Math.min(...rows.map((w) => (w?.unit === "dxa" ? w.value : 0)));
      const { width, margins } = setupOf(n, sect);
      // From the text's left edge on, unless the table is set in the middle or at the right.
      const from = child(n, child(n, t.at, "w:tblPr"), "w:jc") < 0 ? margins.left : 0;
      const fits = (wide: number): boolean => from + wide <= width;
      return columns.length > 0 && !fits(cells) && fits(columns.reduce((a, w) => a + w, 0)) ? [{ at, cells: cells / 20, columns: columns.map((w) => w / 20) }] : [];
    });
}
