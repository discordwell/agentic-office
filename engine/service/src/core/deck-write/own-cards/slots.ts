// What each part of a deck's own card is for: a count that numbers the cards, a figure, a heading, the words under it, or
// a mark with no words, read from what the parts of every card on the slide say and how large they say it. New cards
// put their lines in them by that.
import type { NewShape, PiecePart, ShapeWords } from "@agentic-office/types";
import { NO_SLOTS } from "../shapes/compose/pieces.ts";
import type { Leaf } from "./parts.ts";

export type SlotRole = "count" | "stat" | "heading" | "text" | "mark";
export interface Slot {
  /** The part's place among the card's. */
  readonly k: number;
  readonly role: SlotRole;
}

const ROMAN = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"];
/** The card's number as the deck counts: 1, 01, A or I; null where the words count nothing. */
export function counting(words: readonly string[]): ((i: number) => string) | null {
  const ways: ((i: number) => string)[] = [
    (i) => String(i + 1),
    (i) => String(i + 1).padStart(2, "0"),
    (i) => ROMAN[i] ?? String(i + 1),
    (i) => String.fromCharCode(65 + (i % 26)),
  ];
  const bare = words.map((w) => w.replace(/[.)]$/u, "").trim());
  const tail = /[.)]$/u.exec(words[0] ?? "")?.[0] ?? "";
  const way = words.length < 2 ? undefined : ways.find((f) => bare.every((w, i) => w === f(i)));
  return way === undefined ? null : (i) => `${way(i)}${tail}`;
}

const isFigure = (words: string): boolean => /^[^\p{L}]{0,2}[\d.,]+/u.test(words) && words.length <= 10;

/** Each part of the deck's cards with its role, in the order they are read; every card has the same parts. */
export function slotsOf(cards: readonly (readonly Leaf[])[]): Slot[] {
  const first = cards[0] ?? [];
  const at = (k: number): string[] => cards.map((c) => c[k]?.said ?? "");
  const out: Slot[] = [];
  const worded: { readonly k: number; readonly leaf: Leaf }[] = [];
  first.forEach((leaf, k) => {
    if (!leaf.words) out.push({ k, role: "mark" });
    else if (counting(at(k)) !== null) out.push({ k, role: "count" });
    else worded.push({ k, leaf });
  });
  const weight = (l: Leaf): number => l.sizePt + (l.bold ? 1 : 0);
  const free = [...worded].sort((a, b) => weight(b.leaf) - weight(a.leaf) || a.leaf.box.y - b.leaf.box.y);
  const [big] = free;
  if (big !== undefined && at(big.k).filter(isFigure).length * 2 > cards.length) out.push({ k: big.k, role: "stat" });
  const rest = free.filter((x) => !out.some((s) => s.k === x.k));
  rest.forEach(({ k }, i) => out.push({ k, role: i === 0 && rest.length > 1 ? "heading" : "text" }));
  return out;
}

/** What one new card says in each part, by the part's place; the count's words are the card's own number. */
export type Said = ReadonlyMap<number, readonly ShapeWords[]>;

/** The words of a new card by what they are. */
export function wordsOf(s: NewShape): { readonly [K in Exclude<PiecePart, "text">]: ShapeWords | null } & { readonly text: readonly ShapeWords[]; readonly number: string | null } {
  const { label, heading, stat, number } = s.slots ?? NO_SLOTS;
  return { label, heading, stat, number, text: s.paragraphs.filter((p) => p.text.trim() !== "") };
}

const COUNTS = ["label", "stat"] as const;
/** The heading after its card's number, as a numbered line reads: "2. Watch". */
function numbered(h: ShapeWords, count: ShapeWords): ShapeWords {
  const lead = `${count.text.replace(/[.)]$/u, "")}. `;
  return { ...h, text: `${lead}${h.text}`, ...(h.marks === undefined ? {} : { marks: h.marks.map((m) => ({ ...m, from: m.from + lead.length, to: m.to + lead.length })) }) };
}

/**
 * The new cards with a label or a figure that only counts them (I, 1, 01, A) as the deck's cards count: gone where those
 * number themselves, and a label before its heading where they show no number.
 */
export function uncounted(slots: readonly Slot[], shapes: readonly NewShape[]): readonly NewShape[] {
  const key = COUNTS.find((k) => counting(shapes.map((s) => s.slots?.[k]?.text ?? "")) !== null);
  if (key === undefined) return shapes;
  const shown = slots.some((s) => s.role === "count");
  if (!shown && (key === "stat" || shapes.some((s) => s.slots?.heading == null))) return shapes;
  return shapes.map((s) => {
    const [x, count] = [s.slots, s.slots?.[key]];
    if (x === null || count == null) return s;
    return { ...s, slots: { ...x, [key]: null, ...(shown || x.heading === null ? {} : { heading: numbered(x.heading, count) }) } };
  });
}

const led = (h: ShapeWords): ShapeWords => ({ ...h, marks: [{ from: 0, to: h.text.length, marks: ["b"] }] });

/** Each part of the card with the new card's words for it, or null where the card has words with no part to go in. */
export function saidIn(slots: readonly Slot[], s: NewShape): Said | null {
  const w = wordsOf(s);
  const out = new Map<number, ShapeWords[]>();
  const free = { stat: slots.filter((x) => x.role === "stat"), heading: slots.filter((x) => x.role === "heading"), text: slots.filter((x) => x.role === "text") };
  const put = (role: keyof typeof free, words: readonly ShapeWords[]): boolean => {
    const slot = free[role].shift();
    if (slot !== undefined) out.set(slot.k, [...words]);
    return slot !== undefined;
  };
  // A figure goes in the figure's part, else in the heading's; a label over or under it reads as its words.
  const figure = w.stat;
  if (figure !== null && !put("stat", [figure]) && !(w.heading === null && put("heading", [figure]))) return null;
  // A numbered line has one part for its words: a heading leads them there.
  const leads = w.heading !== null && free.heading.length === 0 && free.stat.length === 0 && free.text.length === 1 ? w.heading : null;
  if (w.heading !== null && leads === null && !put("heading", [w.heading]) && !put(figure === null ? "stat" : "text", [w.heading])) return null;
  const rest = [...(leads === null ? [] : [w.text.length === 0 ? leads : led(leads)]), ...(w.label === null ? [] : [w.label]), ...w.text];
  if (leads !== null) return put("text", rest) ? out : null;
  if (rest.length === 0) return out;
  if (free.text.length >= rest.length && rest.length > 1) return rest.every((x) => put("text", [x])) ? out : null;
  return put("text", rest) || (w.heading === null && figure === null && put("heading", rest)) ? out : null;
}
