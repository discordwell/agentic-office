// Note numbers as a reader sees them: footnotes and endnotes each count from 1 in the order the body first
// refers to them, whatever their w:id (one writer starts real notes at 1, another at 2).
import type { Piece, Story, WBlock } from "./model.ts";
import { attr, placesOf } from "./names.ts";

function* piecesOf(pieces: readonly Piece[]): Generator<Piece> {
  for (const p of pieces) {
    yield p;
    if (p.k === "link" || p.k === "control") yield* piecesOf(p.children);
    else if (p.k === "field") yield* piecesOf(p.result);
  }
}

/** Every piece of the blocks, through tables, content controls and wrappers, in reading order. */
export function* allPieces(blocks: readonly WBlock[]): Generator<Piece> {
  for (const b of blocks) {
    if (b.k === "p") yield* piecesOf(b.pieces);
    else if (b.k === "sdt") yield* allPieces(b.blocks);
    else for (const row of b.rows) for (const cell of row.cells) yield* allPieces(cell.blocks);
  }
}

const MARKS = ["w:footnoteReference", "w:endnoteReference", "w:footnoteRef", "w:endnoteRef"];

export function noteNumbers(stories: readonly Story[]): ReadonlyMap<string, number> {
  const out = new Map<string, number>();
  if (stories.every((s) => MARKS.every((name) => placesOf(s.named, name).length === 0))) return out;
  const next = { fn: 1, en: 1 };
  const assign = (kind: "fn" | "en", id: string): void => {
    const key = `${kind}:${id}`;
    if (out.has(key)) return;
    out.set(key, next[kind]);
    next[kind] += 1;
  };
  const body = stories.find((s) => s.scope === "body");
  if (body !== undefined)
    for (const p of allPieces(body.blocks))
      if (p.k === "object" && p.note !== null && !p.note.own) assign(p.note.kind, p.note.id);
  for (const s of stories) {
    if (s.scope !== "fn" && s.scope !== "en") continue;
    const note = s.scope === "fn" ? "w:footnote" : "w:endnote";
    for (const c of placesOf(s.named, note))
      if ((attr(s.named, c, "w", "type") ?? "normal") === "normal") assign(s.scope, attr(s.named, c, "w", "id") ?? "");
  }
  return out;
}

/**
 * Rewrites each ⟦fn N⟧ and ⟦en N⟧ of a match text to ⟦fn @name⟧, by the note number N names in this document and the
 * name `names` gives that note by "fn:<w:id>" (else its id), so a text is compared by the note it names, not by its
 * number or its id: a new note renumbers the notes after it, and their ids (note-parts.ts idsInOrder).
 */
export function noteKeyed(
  numbers: ReadonlyMap<string, number>,
  names: ReadonlyMap<string, string>,
): (text: string) => string {
  const byNumber = new Map<string, string>();
  for (const [key, n] of numbers) {
    const [kind, id] = key.split(":") as [string, string];
    byNumber.set(`${kind} ${n}`, names.get(key) ?? id);
  }
  return (text) =>
    text.replace(/⟦(fn|en) (\d+)⟧/gu, (all, kind: string, n: string) => {
      const id = byNumber.get(`${kind} ${n}`);
      return id === undefined ? all : `⟦${kind} @${id}⟧`;
    });
}
