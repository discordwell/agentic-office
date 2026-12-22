// A content control round one whole paragraph or one whole table cell, as Word puts one into an empty line or an empty
// cell (CT_SdtBlock and CT_SdtCell, ECMA-376 17.5.2.29 and 17.5.2.32). It reads as that paragraph holding the control,
// as a control among words does, so the line shows what it holds and a fill or a tick is a change of the paragraph.
import { removes } from "../revisions/read/shape.ts";
import type { ControlKind, ControlProps } from "./controls.ts";
import type { Piece, WPara } from "./model.ts";

/** The kinds that hold one value, which a line can say whole. */
const VALUES: ReadonlySet<ControlKind> = new Set([
  "plain_text",
  "drop_down",
  "combo_box",
  "date",
  "checkbox",
]);

/**
 * Whether the control is a field that a line can say: one that holds a value, or rich text with a prompt, as Word
 * gives each it makes. Rich text with none is a part of the document that a program marked, and stays one unit.
 */
export const holdsLine = (props: ControlProps): boolean =>
  VALUES.has(props.kind) || (props.kind === "rich_text" && (props.prompt || props.placeholder));

/** The paragraph `p` as holding the control at `sdt`; a deleted paragraph's control goes with its words. */
export function heldLine(p: WPara, sdt: number, props: ControlProps): WPara {
  const gone = p.mark !== null && removes([p.mark]) && p.pieces.every(removed);
  const control: Piece = {
    k: "control",
    at: sdt,
    tag: props.tag ?? props.title ?? "",
    props,
    children: p.pieces,
    revs: gone && p.mark !== null ? [p.mark] : [],
  };
  return { ...p, pieces: [control] };
}

const removed = (p: Piece): boolean =>
  p.k === "mark" || (p.k === "link" ? p.children.every(removed) : removes(p.revs));

/** The control round the whole of paragraph `p`, one among its words not being one; undefined for none. */
export function holderOf(p: WPara): Extract<Piece, { k: "control" }> | undefined {
  const [only] = p.pieces;
  return only?.k === "control" && only.at < p.at ? only : undefined;
}
