// The lines of a deck by where they stand, and what stood in a line's place before a write.
import type { DeckModel, PieceModel, SlideModel, TextAt } from "../pml/index.ts";
import type { ParagraphModel, TextBody } from "../pml/model-text.ts";

export interface Body {
  readonly at: TextAt;
  readonly text: TextBody;
  /** The piece whose table holds it. */
  readonly table: PieceModel | null;
  /** The piece it is of, by its id in the file, or the notes. */
  readonly home: string;
}

/** Every text of a slide: its pieces', their tables' cells' and its notes'. */
export function bodiesOf(slide: SlideModel): Body[] {
  const inside = (pieces: readonly PieceModel[], path: readonly number[]): Body[] =>
    pieces.flatMap((p, i) => {
      const piece = [...path, i];
      return [
        ...(p.text === null ? [] : [{ at: { piece }, text: p.text, table: null, home: `${p.fileId}` }]),
        ...(p.table?.rows ?? []).flatMap((r, row) =>
          r.cells.map((c, col) => ({ at: { piece, cell: [row, col] as const }, text: c.text, table: p, home: `${p.fileId}` })),
        ),
        ...inside(p.children, piece),
      ];
    });
  const notes = slide.notes?.body ?? null;
  return [...inside(slide.pieces, []), ...(notes === null ? [] : [{ at: { notes: true as const }, text: notes, table: null, home: "notes" }])];
}

export const wordsOf = (p: ParagraphModel): string =>
  p.runs.map((r) => (r.kind === "text" || r.kind === "field" ? r.text : " ")).join("");

/** The lines of each piece's text or table, and of each slide's notes, by slide and piece. */
export function linesIn(deck: DeckModel): ReadonlyMap<string, readonly string[]> {
  const out = new Map<string, string[]>();
  for (const slide of deck.slides)
    for (const { home, text } of bodiesOf(slide)) {
      const place = `${slide.key} ${home}`;
      out.set(place, [...(out.get(place) ?? []), ...text.paragraphs.map(wordsOf)]);
    }
  return out;
}

/** What stood where a line of these words does: itself, the line in its place, or all that went; "" for a new line. */
export function lineBefore(was: readonly string[] | undefined, now: readonly string[], words: string): string {
  if (was === undefined || was.includes(words)) return was === undefined ? "" : words;
  if (was.length === now.length) return was[now.indexOf(words)] ?? "";
  return was.filter((l) => !now.includes(l)).join(" ");
}
