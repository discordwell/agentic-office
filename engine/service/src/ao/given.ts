// What a Word file gives, as the receipt's check of the dates a save writes reads it (cli/src/dates-said.ts): every
// paragraph of its body, headers, footers, notes and comments, and each comment's date, which Word shows beside it and
// no line of the folder does.
import {
  DEFAULT_LIMITS,
  openPackage,
  present,
  readDocument,
  type WBlock,
  type WPara,
} from "../core/index.ts";

function* paragraphs(blocks: readonly WBlock[]): Generator<WPara> {
  for (const b of blocks) {
    if (b.k === "p") yield b;
    else if (b.k === "sdt") yield* paragraphs(b.blocks);
    else for (const row of b.rows) for (const cell of row.cells) yield* paragraphs(cell.blocks);
  }
}

/**
 * The file's paragraphs' words and its comments' dates; none for a file the reader refuses. `self`: the session's
 * author, whose comments are dated by the session's clock, which gives no date.
 */
export function wordGiven(bytes: Uint8Array, self: string): string[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return [];
  const wdoc = readDocument(opened.doc);
  return [
    ...wdoc.stories.flatMap((s) =>
      [...paragraphs(s.blocks)].map((p) => present(p.pieces, wdoc).text),
    ),
    ...[...wdoc.comments.values()].flatMap((c) => (c.author === self ? [] : [c.date])),
  ];
}
