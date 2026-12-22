// The new lines among a group's members as the pieces they ask for: a line as far in as the members' lines, and the
// lines deeper under it, which are that piece's paragraphs, as they are under a member that stands. A card typed as a
// `pieces` line takes it, `- heading: words` over `text: words`, gives those words without the keys before them.
import {
  ITEM_KEYS,
  isShapeName,
  pieceHeadOf,
  type PieceHead,
  type PieceNode,
  type SlideSize,
} from "@agentic-office/service/ao/deck";

export interface Card {
  readonly line: number;
  /** Every line of it. */
  readonly lines: readonly number[];
  readonly head: PieceHead;
  /** The kind its line names, `rounded rectangle`; null for a line of words alone. */
  readonly kind: string | null;
  /** Its paragraphs: its line's words, if it gives any, and the lines under it. */
  readonly texts: readonly string[];
  /** The anchor a line under it starts with: a paragraph of the deck, which no new piece takes. */
  readonly taken: string | null;
  /** A line under it stands deeper than its paragraphs do. */
  readonly deep: boolean;
  /** A key of a new `pieces` line's card that a card added to a group does not take, as `icon`. */
  readonly key: string | null;
}

/** The kind a piece's label starts with, `picture "Logo"` as `picture`. */
export const pieceName = (label: string): string =>
  (label.split(" · ")[0] ?? "").replace(/ ".*"$/u, "").trim();

/** What a line may call a new piece without naming its kind. */
const ANY = /^(?:card|piece|box|shape|member)$/u;

const KEYED = new RegExp(`^(${ITEM_KEYS.join("|")}): *(.*)$`, "u");
/** The keys of a card's words. */
const WORDS: ReadonlySet<string> = new Set(["label", "stat", "heading", "text"]);

/** A card with its lines' keys taken off where it is typed as a `pieces` line's, and the first that gives no words. */
function unkeyed<T extends Card>(x: T): T {
  if (x.kind !== null || !KEYED.test(x.texts[0] ?? "")) return x;
  const read = x.texts.map((t) => KEYED.exec(t));
  const key = read.map((m) => m?.[1] ?? "text").find((k) => !WORDS.has(k)) ?? null;
  return { ...x, key, texts: x.texts.map((t, i) => read[i]?.[2] ?? t).filter((t) => t !== "") };
}

export function cardsOf(group: PieceNode, size: SlideSize | null): Card[] {
  // A line starts with a piece's kind where the group shows it, or it is a shape's name; `May: open` is words.
  const names = new Set(["text box", ...group.members.map((m) => pieceName(m.label))]);
  const out: (Card & { readonly level: number; readonly texts: string[]; readonly lines: number[] })[] = [];
  for (const x of group.paras) {
    const over = out.at(-1);
    if (over !== undefined && x.level > over.level) {
      over.lines.push(x.line);
      over.texts.push(x.text);
      out[out.length - 1] = {
        ...over,
        taken: over.taken ?? x.anchor,
        deep: over.deep || x.level > over.level + 1,
      };
    } else if (x.anchor === null) {
      const head = pieceHeadOf(x.text, size ?? undefined);
      const name = pieceName(head.label);
      const kind = head.box !== null || names.has(name) || isShapeName(name) ? name : null;
      const words = kind === null && !ANY.test(name) ? x.text : (head.text ?? "");
      const texts = words === "" ? [] : [words];
      out.push({ line: x.line, lines: [x.line], level: x.level, head, kind, texts, taken: null, deep: false, key: null });
    }
  }
  return out.map(unkeyed);
}
