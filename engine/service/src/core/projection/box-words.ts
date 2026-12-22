// The words of a text box or a block content control as its line shows them: each paragraph's as a reader sees it, once
// its pending changes are accepted, a table's cell by cell, and those of a box inside it after the paragraph that
// holds it. A field shows its stored result, and a tab or a line break is a space. A paragraph with no words is left
// out. A paragraph of a text box itself that is text alone is plain: a save can change its words by the line
// (constructs/box.ts), in each form the file holds the box in.
import { removes } from "../revisions/read/shape.ts";
import {
  blockReader,
  children,
  FieldReader,
  otherForm,
  outermost,
  readBlocks,
  type Named,
  type ObjectPiece,
  type Piece,
  type WBlock,
  type WDoc,
  type WPara,
} from "../wml/index.ts";
import type { ViewBody } from "./model.ts";
import { rowDeleted } from "./table-view.ts";

/** One paragraph's words as its object's line shows them. */
export interface BoxPart {
  readonly words: string;
  readonly para: WPara;
  /** The object's own paragraph, of text, tabs and line breaks alone, in words its quotes can hold. */
  readonly plain: boolean;
}

/** Signs a line writes otherwise, or that would end its quotes or its token. */
export const UNQUOTABLE: RegExp = /[⟦⟧⇥↵\r\n\t]|" · "/u;

function wordsOf(pieces: readonly Piece[]): string {
  return pieces
    .map((p): string => {
      if (p.k === "mark") return "";
      if (p.k === "link") return wordsOf(p.children);
      if (removes(p.revs)) return "";
      if (p.k === "control") return wordsOf(p.children);
      if (p.k === "field") return wordsOf(p.result);
      if (p.props.vanish === true || p.k === "object") return "";
      return p.k === "text" ? p.text : " ";
    })
    .join("");
}

const isText = (p: Piece): boolean =>
  p.k === "mark" || ((p.k === "text" || p.k === "tab" || p.k === "break") && p.props.vanish !== true);

const boxesIn = (pieces: readonly Piece[]): (readonly WBlock[])[] =>
  pieces.flatMap((p) => (p.k === "object" && !removes(p.revs) && p.inner.length > 0 ? [p.inner] : []));

/** The parts of an object's blocks in reading order. `own`: the paragraphs among them are its own. */
export function boxParts(blocks: readonly WBlock[], own = true): BoxPart[] {
  return blocks.flatMap((b) => {
    if (b.k === "sdt") return boxParts(b.blocks, false);
    if (b.k === "tbl")
      return b.rows.flatMap((r) =>
        rowDeleted(r)
          ? []
          : r.cells.flatMap((c) => (c.vmerge === "continue" ? [] : boxParts(c.blocks, false))),
      );
    const words = wordsOf(b.pieces).trim();
    const plain = own && b.pieces.every(isText) && !UNQUOTABLE.test(words);
    return [
      ...(words === "" ? [] : [{ words, para: b, plain }]),
      ...boxesIn(b.pieces).flatMap((x) => boxParts(x, false)),
    ];
  });
}

export const boxWords = (blocks: readonly WBlock[]): string[] =>
  boxParts(blocks).map((p) => p.words);

export const isTextBox = (body: ViewBody): body is Extract<ViewBody, { k: "opaque" }> =>
  body.k === "opaque" && body.construct === "textbox";

/** What a block reads, as the checks compare it: its text, or a text box's words, a paragraph a line; else nothing. */
export function shownText(body: ViewBody): string {
  if (body.k === "text") return body.text;
  return isTextBox(body) ? (body.words ?? []).join("\n") : "";
}

/** The forms beside the one that is read of what the object stands in (mc:AlternateContent), nearest first. */
function formsBeside(n: Named, el: number): number[] {
  const out: number[] = [];
  for (let at = n.t.parent[el] ?? -1; at >= 0 && n.name[at] !== "w:p"; at = n.t.parent[at] ?? -1)
    if (n.name[at] === "mc:AlternateContent") out.push(...children(n, at).filter((c) => otherForm(n, c)));
  return out;
}

/** Whether a part of the object, not the whole, has a second form with a text box of its own. */
function partInTwoForms(n: Named, el: number): boolean {
  for (let at = el; at < (n.t.pair[el] ?? el); at++)
    if (n.name[at] !== "" && otherForm(n, at) && outermost(n, at, "w:txbxContent").length > 0) return true;
  return false;
}

/**
 * A text box's parts in every form the file holds it in, the one that is read first, where all show the same words in
 * the same paragraphs; else the one that is read alone, none of it plain.
 */
export function boxForms(n: Named, wdoc: WDoc, piece: ObjectPiece): readonly (readonly BoxPart[])[] {
  const read = boxParts(piece.inner);
  const reader = blockReader(n, wdoc.sheet, new Map(), new FieldReader());
  const beside = formsBeside(n, piece.el).map((form) =>
    boxParts(outermost(n, form, "w:txbxContent").flatMap((c) => readBlocks(reader, c))),
  );
  const alike = beside.every(
    (parts) => parts.length === read.length && parts.every((p, k) => p.words === read[k]?.words),
  );
  return alike && !partInTwoForms(n, piece.el)
    ? [read, ...beside]
    : [read.map((p) => ({ ...p, plain: false }))];
}

/** Which of a text box's parts, from 0, a save can change: those plain in every form. */
export const plainParts = (forms: readonly (readonly BoxPart[])[]): number[] =>
  (forms[0] ?? []).flatMap((_, k) => (forms.every((parts) => parts[k]?.plain === true) ? [k] : []));
