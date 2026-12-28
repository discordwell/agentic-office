// A paragraph moved by its {anchor} into a table cell the document has: the paragraph itself goes there, each word in
// the run it was in (NewBlock.moved), as a line moved in the body does (moved-line.ts), and what the agent changed in
// its words is written on it there.
import type { TextBlock } from "@agentic-office/contracts";
import type { FolderNote } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, NewBlock } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import { tagOf } from "./block.ts";
import type { ReadCell } from "./cells.ts";
import { metaFace, shownFaces } from "./faces.ts";
import type { BlockLine, RowLine } from "./line.ts";
import { on } from "./moved-line.ts";
import { markerKey } from "../render/lines.ts";
import { diffText, withTrail } from "./text.ts";

/** The line cell paragraph `id` would be in the body, with its block, as the base's row line shows it; null for none. */
export function partEntry(view: BaseView, id: AnchorId): BaseEntry | null {
  const block = view.base.blocks.get(id)?.block;
  if (block === undefined || !("text" in block) || block.inCell === null) return null;
  for (const row of view.entries.values()) {
    const k = (row.cells ?? []).findIndex((c) => c.includes(id));
    const i = row.cells?.[k]?.indexOf(id) ?? -1;
    if (i < 0 || row.line.kind !== "row") continue;
    return { ...row, anchor: id, block, cells: null, line: partLine(view, row.line, block, k, i) };
  }
  return null;
}

/** Part `i` of cell `k` of a row as a body line of block `b`. */
function partLine(view: BaseView, row: RowLine, b: TextBlock, k: number, i: number): BlockLine {
  const form = row.forms?.[k]?.[i] ?? null;
  // Where the body has no line of its kind, no style is the usual one there, and the line says what its row did.
  const usual = view.defaults.get(markerKey(b));
  const tag = usual === undefined ? (form?.tag ?? null) : usual === b.style ? null : b.style;
  return {
    kind: "block",
    at: row.at,
    anchor: b.anchor,
    meta: [...(tag === null ? [] : [tag]), ...(row.looks?.[k]?.[i] ?? [])],
    marker: form?.marker ?? null,
    label: form?.label ?? null,
    text: row.cells[k]?.[i] ?? [],
  };
}

/** A moved paragraph's own line: a body line, or the line its part of a row would be. */
const lineOf = (view: BaseView, id: AnchorId): BlockLine | null => {
  const line = (view.entries.get(id) ?? partEntry(view, id))?.line;
  return line?.kind === "block" ? line : null;
};

export interface MovedPart {
  readonly block: NewBlock;
  /** What the agent changed in its words, on the paragraph once it is there, `self`. */
  readonly formats: readonly DocOp[];
  readonly notes: readonly FolderNote[];
  /** The look words its own line has. */
  readonly look: readonly string[];
}

/** Paragraph `source` moved whole to be part `n` of the cell; null where an object stands in it or its words cannot be written. */
export function movedPart(
  p: ReadCell,
  n: number,
  source: AnchorId,
  self: AnchorId,
): MovedPart | null {
  const was = lineOf(p.view, source);
  const b = p.view.base.blocks.get(source)?.block;
  const now = p.now[n] ?? [];
  if (was === null || b === undefined || !("text" in b)) return null;
  if ([...was.text, ...now].some((t) => t.t === "atom")) return null;
  const look = was.meta.filter((m) => m !== tagOf(was.meta));
  const faces = p.view.base.faces?.get(source) ?? { own: {}, style: {} };
  const own = { ...faces.own, ...metaFace(was.meta) };
  const d = diffText({
    anchor: source,
    at: p.at,
    base: shownFaces(was.text, own, faces.style),
    now: shownFaces(now, { ...own, ...metaFace(p.looks.now[n] ?? []) }, faces.style),
    expressible: p.ctx.expressible,
    elsewhere: p.ctx.elsewhere,
    copies: p.ctx.copies,
    equations: p.ctx.equations(source),
    typedMarks: p.ctx.typedMarks,
  });
  if (d.refused.length > 0) return null;
  const after = d.text === null ? b.text : withTrail(b.text, d.text.after, tokensMatchText(was.text));
  const typed: DocOp[] =
    d.text === null || after === b.text
      ? []
      : [
          {
            op: "replace_text",
            anchor: self,
            expect: b.text,
            replace: after,
            exact: d.text.exact,
            ...(d.marks.length === 0 ? {} : { marks: d.marks }),
            ...(d.fields.length === 0 ? {} : { fields: d.fields }),
            ...(d.words.length === 0 ? {} : { words: d.words }),
          },
        ];
  return {
    block: { text: after, like: source, copy: true, moved: true },
    formats: [...typed, ...d.ops.map((op) => on(op, source, self))],
    notes: d.notes,
    look,
  };
}
