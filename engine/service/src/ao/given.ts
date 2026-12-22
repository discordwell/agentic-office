// What a Word file gives, as the receipt's check of the dates a save writes reads it (cli/src/dates-said.ts): every
// paragraph of its body, headers, footers, notes and comments, and each comment's and pending change's date, which
// Word shows beside it.
import {
  DEFAULT_LIMITS,
  headingLevel,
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

/** A heading of a Word file's body with the paragraphs under it, up to the next heading of any level. */
export interface WordSection {
  readonly level: number;
  readonly heading: string;
  readonly texts: readonly string[];
}

/** The body's sections in order; its words before the first heading are in none. None for a file the reader refuses. */
export function wordSections(bytes: Uint8Array): WordSection[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return [];
  const wdoc = readDocument(opened.doc);
  const [body] = wdoc.stories;
  const out: { level: number; heading: string; texts: string[] }[] = [];
  for (const p of paragraphs(body?.blocks ?? [])) {
    const { text } = present(p.pieces, wdoc);
    if (text.trim() === "") continue;
    const level = headingLevel(wdoc.sheet, p.styleId ?? wdoc.sheet.defaultParagraph, p.outlineLvl);
    if (level === null) out.at(-1)?.texts.push(text);
    else out.push({ level, heading: text.trim(), texts: [] });
  }
  return out;
}
