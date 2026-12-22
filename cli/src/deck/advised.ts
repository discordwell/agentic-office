// The text size a piece's ⚑ told to write, to keep its words in their box or a table above the foot of its place. A
// piece whose text is then set to that size, or to one between it and the deck's own, did as it was told: its size is no
// departure to answer, nor a fault of a body under its placeholder's size, and its line says why it is smaller.
import type { DeckFlag, DeckProjection, ParagraphView, PieceView } from "@agentic-office/contracts";
import type { FolderDeck, FolderPiece } from "@agentic-office/service/ao/deck";

/** The least size a ⚑ named for a piece's words, in points, by the piece's anchor. */
export type Advised = Readonly<Record<string, number>>;

const named = (f: DeckFlag): number[] =>
  (f.flag === "overflows" || f.flag === "past_place") && f.pt != null ? [f.pt] : [];

/** The sizes the ⚑ of the deck as its folder shows it name, and those named `before` to the pieces that carry none now. */
export function advisedIn(x: FolderDeck, before: Advised): Advised {
  const out: Record<string, number> = {};
  const visit = (v: FolderPiece): void => {
    const pt = v.flags.flatMap(named)[0] ?? before[v.anchor];
    if (pt !== undefined) out[v.anchor] = pt;
    v.children.forEach(visit);
  };
  for (const s of x.slides) s.pieces.forEach(visit);
  return out;
}

/** A ⚑ without the size that was advised, `least` or larger; none where it says nothing else. */
function withoutSize(f: DeckFlag, least: number): DeckFlag[] {
  if (f.flag !== "departs" || f.departure.kind !== "look_differs") return [f];
  const diffs = f.departure.diffs.filter((d) => d.prop !== "sizePt" || Number(d.value) < least);
  return diffs.length === 0 ? [] : [{ ...f, departure: { ...f.departure, diffs } }];
}

function pieceFollowed(v: PieceView, advised: Advised): PieceView {
  const children = v.children.map((c) => pieceFollowed(c, advised));
  const least = advised[v.anchor];
  if (least === undefined) return { ...v, children };
  const told = <T extends PieceView | ParagraphView>(x: T): T => ({ ...x, flags: x.flags.flatMap((f) => withoutSize(f, least)) });
  return { ...told(v), units: v.units.map((u) => ({ ...u, paragraphs: u.paragraphs.map(told) })), children };
}

/** The deck with no ⚑ of a size that was advised. */
export const followed = (x: DeckProjection, advised: Advised): DeckProjection => ({
  ...x,
  slides: x.slides.map((s) => ({ ...s, pieces: s.pieces.map((p) => pieceFollowed(p, advised)) })),
});

/** A body's size set under its placeholder's, where its words do not all fit at that one (ao/deck runs.ts). */
const UNDER = /^((\d+(?:\.\d+)?) pt under its placeholder's \d+(?:\.\d+)? pt)(?!, at which its words fit)/u;

function pieceSaid(v: FolderPiece, advised: Advised): FolderPiece {
  const least = advised[v.anchor];
  const said = (f: string): string => {
    const m = UNDER.exec(f);
    return m === null || least === undefined || Number(m[2]) < least ? f : `${m[1] ?? ""}, which keeps its words in their box`;
  };
  return { ...v, facts: v.facts.map(said), children: v.children.map((c) => pieceSaid(c, advised)) };
}

/** The deck with a body's advised size said as what it is for, where its line said what else would keep the larger one. */
export const saidFollowed = (x: FolderDeck, advised: Advised): FolderDeck => ({
  ...x,
  slides: x.slides.map((s) => ({ ...s, pieces: s.pieces.map((p) => pieceSaid(p, advised)) })),
});
