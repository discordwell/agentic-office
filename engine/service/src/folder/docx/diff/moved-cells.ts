// A new table's cells (cell-made.ts), and the paragraphs moved into them. A body line rewritten as a row line keeps its
// anchor: its paragraph goes to the cell paragraph whose words are most like its own and that keeps its line's tag
// and marker, and is copied there whole (kinds.ts rowFromLine). Any paragraph a cell paragraph names by its {anchor}
// is copied there too. Each is deleted after its copies, saved with its row or not at all.
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { formKey, lineForm } from "./cell-form.ts";
import { madeFormats } from "./cell-made.ts";
import { likeness } from "./cells.ts";
import type { Collect } from "./collect.ts";
import type { RowLine } from "./line.ts";
import type { MadePart } from "./new-cells.ts";
import { madeCellNotes } from "./cell-notes.ts";
import { textAt } from "./row-new.ts";
import type { Entry } from "./seq.ts";

/** How alike a cell paragraph's words must be to its row line's own paragraph to be it: half its words. */
const SAME = 0.5;

/** The cell paragraph, by place and index, that a row line's own moved paragraph went to; null for none. */
function ownPart(view: BaseView, e: Entry, row: readonly (readonly MadePart[])[]): string | null {
  const own = e.moved && e.line.anchor !== "new" ? e.line.anchor : null;
  const b = own === null ? undefined : view.base.blocks.get(own)?.block;
  if (own === null || b === undefined || !("text" in b)) return null;
  const form = formKey(lineForm(view, own));
  let best: { readonly at: string; readonly score: number } | null = null;
  row.forEach((cell, k) =>
    cell.forEach((part, i) => {
      if (part.id !== null || formKey(part.form) !== form) return;
      const score = likeness(b.text, part.text);
      if (score >= SAME && (best === null || score > best.score)) best = { at: `${k}.${i}`, score };
    }),
  );
  return (best as { readonly at: string } | null)?.at ?? null;
}

/**
 * A new table's cells' operations, the paragraphs moved into them copied; `layout` as madeFormats takes it, `words`
 * those of the table's own line.
 */
export function newTableCells(
  view: BaseView,
  lines: readonly Entry[],
  rows: readonly (readonly (readonly MadePart[])[])[],
  out: Collect,
  layout: boolean,
  words: readonly string[] = [],
): DocOp[] {
  const owns = lines.map((e, r) => ownPart(view, e, rows[r] ?? []));
  const formats = madeFormats(
    view,
    rows,
    {
      face: words,
      near: () => null,
      above: () => null,
      source: (part, r, k, i) => {
        const e = lines[r];
        const own = owns[r] === `${k}.${i}` && e !== undefined ? (e.line.anchor as AnchorId) : null;
        const src = own ?? textAt(view, part.id);
        if (src !== null && e !== undefined) out.follows.push([src, (e.line as RowLine).at]);
        return src;
      },
    },
    out.copied,
    layout,
  );
  return [...formats, ...lines.flatMap(madeCellNotes)];
}
