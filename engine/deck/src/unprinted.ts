// The bold and italic every word of a unit has in the file and its line shows without `**` or `*`, by the unit's anchor:
// what its style gives every word (core/pieces views.ts givenMarks). A save's line that types one there asks for nothing.
import type { InlineToken, Mark, ParagraphView, PieceView, SlideView } from "@agentic-office/contracts";
import { parseInline } from "@agentic-office/contracts/marks";
import {
  effectiveRun,
  onceForSlide,
  type DeckModel,
  type PieceModel,
  type SlideModel,
  type TextAt,
  type TextBody,
} from "@agentic-office/service/core/pml";

/** The marks each line leaves unprinted, by its anchor; a line with none has no entry. */
export type Unprinted = ReadonlyMap<string, readonly Mark[]>;

const LOOKS = [
  ["b", "bold"],
  ["i", "italic"],
] as const;

/** Every mark a line's text shows on one of its words. */
const marksShown = (line: string): ReadonlySet<Mark> => {
  const walk = (ts: readonly InlineToken[]): Mark[] =>
    ts.flatMap((t) => (t.t === "link" ? walk(t.children) : t.t === "text" ? t.marks : []));
  return new Set(walk(parseInline(line).tokens));
};

/** The bold and italic every word of the body's paragraphs from..to has and `line` does not show. */
function unshown(on: On, at: TextAt, body: TextBody, [from, to]: readonly [number, number], line: string): Mark[] {
  const looks = body.paragraphs.slice(from, to).flatMap((x, k) =>
    x.runs.flatMap((r, j) =>
      r.kind === "text" && r.text.trim() !== "" ? [effectiveRun(on.deck, on.slide, at, from + k, j)] : [],
    ),
  );
  const shown = marksShown(line);
  return looks.length === 0
    ? []
    : LOOKS.flatMap(([m, look]) => (!shown.has(m) && looks.every((l) => l[look]) ? [m] : []));
}

interface On {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
}
type Found = readonly [anchor: string, marks: readonly Mark[]];

/** Each paragraph of a body by its own anchor, or, alone, by `whole`'s, whose line then holds its words. */
function ofBody(on: On, at: TextAt, body: TextBody | null, views: readonly ParagraphView[], whole: string): Found[] {
  if (body === null) return [];
  return views.flatMap((v, k) => {
    const marks = unshown(on, at, body, [k, k + 1], v.text);
    const names = [...(v.anchor === null ? [] : [v.anchor]), ...(views.length === 1 ? [whole] : [])];
    return names.map((a) => [a, marks] as const);
  });
}

function ofPieces(on: On, views: readonly PieceView[], models: readonly PieceModel[], base: readonly number[]): Found[] {
  const left = new Map(models.entries());
  return views.flatMap((v) => {
    const [k, m] = [...left].find(([, x]) => x.fileId === v.file.id) ?? [];
    if (k === undefined || m === undefined) return [];
    left.delete(k);
    const piece = [...base, k];
    const cells = (v.table ?? []).flatMap((row, r) =>
      row.flatMap((c, j): Found[] => {
        const body = m.table?.rows[r]?.cells[j]?.text;
        if (body === undefined) return [];
        return [[c.anchor, unshown(on, { piece, cell: [r, j] }, body, [0, body.paragraphs.length], c.text)]];
      }),
    );
    const paras = ofBody(on, { piece }, m.text, v.units.flatMap((u) => u.paragraphs), v.anchor);
    return [...paras, ...cells, ...ofPieces(on, v.children, m.children, piece)];
  });
}

/** Every line of the deck's slides and notes that leaves marks unprinted; `slides`: the views the lines print. */
export function unprintedMarks(
  deck: DeckModel,
  slides: readonly Pick<SlideView, "pieces" | "notes">[],
): Unprinted {
  const found = slides.flatMap((s, i): readonly Found[] => {
    const slide = deck.slides[i];
    if (slide === undefined) return [];
    const kept = onceForSlide(deck, slide, "unprinted", () => new WeakMap<object, readonly Found[]>());
    const had = kept.get(s);
    if (had !== undefined) return had;
    const on = { deck, slide };
    const notes = ofBody(on, { notes: true }, slide.notes?.body ?? null, s.notes.paragraphs, s.notes.anchor);
    const made = [...ofPieces(on, s.pieces, slide.pieces, []), ...notes];
    kept.set(s, made);
    return made;
  });
  return new Map(found.filter(([, marks]) => marks.length > 0));
}

/** A mark a line types on words the file has it on already, whose line shows none, since every word there has it. */
export interface Idle {
  /** The file's line. */
  readonly anchor: string;
  readonly mark: "b" | "i";
  /** The words the line types it on, those between them left out as an ellipsis. */
  readonly words: string;
  /** The line's words as the file gives them. */
  readonly now: string;
}

/** The marks `mine` types that the file's line `now` at `anchor` leaves unprinted, `unshown`. */
export function idleMarks(mine: string, now: string, anchor: string, unshown: readonly Mark[]): Idle[] {
  const { tokens } = parseInline(mine);
  return LOOKS.flatMap(([mark]): Idle[] => {
    if (!unshown.includes(mark)) return [];
    const words = markedWords(tokens, mark);
    return words.length === 0 ? [] : [{ anchor, mark, words: words.join(" … "), now }];
  });
}

/** Each stretch of words that shows `mark`, as plain text. */
function markedWords(tokens: readonly InlineToken[], mark: Mark): string[] {
  const out: string[] = [];
  let open = false;
  const walk = (ts: readonly InlineToken[]): void => {
    for (const t of ts) {
      if (t.t === "link") walk(t.children);
      else if (t.t === "text" && t.marks.includes(mark)) {
        out.push(open ? `${out.pop() ?? ""}${t.text}` : t.text);
        open = true;
      } else open = false;
    }
  };
  walk(tokens);
  return out;
}
