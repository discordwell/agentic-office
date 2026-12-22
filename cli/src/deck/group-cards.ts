// The new lines among a group's members as the pieces they ask for: a line as far in as the members' lines, and the
// lines deeper under it, which are that piece's paragraphs, as they are under a member that stands.
import { pieceHeadOf, type PieceHead, type PieceNode, type SlideSize } from "@agentic-office/service/ao/deck";

export interface Card {
  readonly line: number;
  /** Every line of it. */
  readonly lines: readonly number[];
  readonly head: PieceHead;
  /** Its paragraphs: its line's words, if it gives any, and the lines under it. */
  readonly texts: readonly string[];
  /** The anchor a line under it starts with: a paragraph of the deck, which no new piece takes. */
  readonly taken: string | null;
  /** A line under it stands deeper than its paragraphs do. */
  readonly deep: boolean;
}

/**
 * A new line's words: after its `: ` when it is written as a piece line, none for a piece line with a box and no
 * words (a copy of a rule or a marker), else the whole line.
 */
const wordsOf = (head: PieceHead, text: string): string => head.text ?? (head.box === null ? text : "");

const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

export function cardsOf(group: PieceNode, size: SlideSize | null): Card[] {
  // A line that is a member's name alone, `rounded rectangle`, is no paragraph over the lines under it.
  const names = new Set(group.members.map(nameOf));
  const out: (Card & { readonly level: number; readonly texts: string[]; readonly lines: number[] })[] = [];
  for (const x of group.paras) {
    const over = out.at(-1);
    if (over !== undefined && x.level > over.level) {
      if (over.lines.length === 1 && over.head.text === null && names.has(over.texts[0] ?? "")) over.texts.pop();
      over.lines.push(x.line);
      over.texts.push(x.text);
      out[out.length - 1] = {
        ...over,
        taken: over.taken ?? x.anchor,
        deep: over.deep || x.level > over.level + 1,
      };
    } else if (x.anchor === null) {
      const head = pieceHeadOf(x.text, size ?? undefined);
      const words = wordsOf(head, x.text);
      const texts = words === "" ? [] : [words];
      out.push({ line: x.line, lines: [x.line], level: x.level, head, texts, taken: null, deep: false });
    }
  }
  return out;
}
