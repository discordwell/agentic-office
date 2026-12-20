// What a Word file gives, as the receipt's check of the dates a save writes reads it (cli/src/dates-said.ts): every
// paragraph of its body, headers, footers, notes and comments, and each comment's and pending change's date, which
// Word shows beside it.
import {
  DEFAULT_LIMITS,
  openPackage,
  present,
  readDocument,
  revisionsIn,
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
 * The file's paragraphs' words and its comments' and pending changes' dates; none for a file the reader refuses.
 * `self`: the session's author, whose comments and changes are dated by the session's clock, which gives no date;
 * null for the file as the session first read it, whose every date is the file's.
 */
export function wordGiven(bytes: Uint8Array, self: string | null): string[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return [];
  const wdoc = readDocument(opened.doc);
  return [
    ...wdoc.stories.flatMap((s) =>
      [...paragraphs(s.blocks)].map((p) => present(p.pieces, wdoc).text),
    ),
    ...[...wdoc.comments.values()].flatMap((c) => (c.author === self ? [] : [c.date])),
    ...revisionsIn(wdoc).entries.flatMap((e) => (e.author === self ? [] : [e.date])),
  ];
}
