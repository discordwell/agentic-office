// The words of a text box or a block content control as its line shows them: each paragraph's as a reader sees it, once its pending changes are
// accepted, a table's cell by cell, and those of a box inside it after the paragraph that holds it. A field shows its
// stored result, and a tab or a line break is a space. A paragraph with no words is left out.
import { removes } from "../revisions/read/shape.ts";
import type { Piece, WBlock } from "../wml/index.ts";
import { rowDeleted } from "./table-view.ts";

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

const boxesIn = (pieces: readonly Piece[]): (readonly WBlock[])[] =>
  pieces.flatMap((p) => (p.k === "object" && !removes(p.revs) && p.inner.length > 0 ? [p.inner] : []));

export function boxWords(blocks: readonly WBlock[]): string[] {
  return blocks.flatMap((b) => {
    if (b.k === "sdt") return boxWords(b.blocks);
    if (b.k === "tbl")
      return b.rows.flatMap((r) =>
        rowDeleted(r)
          ? []
          : r.cells.flatMap((c) => (c.vmerge === "continue" ? [] : boxWords(c.blocks))),
      );
    const words = wordsOf(b.pieces).trim();
    return [...(words === "" ? [] : [words]), ...boxesIn(b.pieces).flatMap(boxWords)];
  });
}
