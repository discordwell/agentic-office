// The numbers typed before the words of an existing cell's paragraphs, "1. … ¶ 2. … ¶ 3. …": a new paragraph with one
// is a numbered item, as on a body line (lists.ts), and one of the cell's own is an item with them: beside a new one, or
// where the number of the paragraph before or after it goes on by one. A number alone in its cell is the cell's words. A
// paragraph the document numbers by hand keeps its number as words, and so does each new one that goes on from it.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm } from "@agentic-office/contracts/folder";
import { followsOn, kindOfLabel } from "./lists.ts";
import { typedOf } from "./new-cells.ts";

/** A paragraph of a cell as its line writes it. */
interface Written {
  readonly tokens: readonly InlineToken[];
  readonly form: CellForm | null;
}

/** One read with its typed number: where that numbers it, an item's form and the words after the number. */
export interface NumberedPart extends Written {
  /** The number typed before its words, which it is a numbered item by; null for none, or one that is words. */
  readonly typed: string | null;
}

/** A paragraph's typed number as it could be read: an item's, or words the document numbers by hand. */
interface Reading extends NumberedPart {
  readonly fresh: boolean;
  hand: boolean;
}

/** Whether the number of one of two paragraphs goes on from the other's, `a` before `b`. */
const goOn = (a: string | null, b: string | null): boolean => b !== null && followsOn(a, b);

/** The words of each paragraph numbered by hand reach the new ones whose numbers go on from it, up and down. */
function spread(parts: readonly Reading[]): void {
  const pass = (at: number, by: number): void => {
    const [p, q] = [parts[at], parts[at - by]];
    if (p === undefined || q === undefined || !p.fresh || !q.hand) return;
    if (by > 0 ? goOn(q.typed, p.typed) : goOn(p.typed, q.typed)) p.hand = true;
  };
  for (let n = 1; n < parts.length; n++) pass(n, 1);
  for (let n = parts.length - 2; n >= 0; n--) pass(n, -1);
}

/** The number a paragraph has as an item: the one typed, or its ⟨1.⟩. */
const numberOf = (p: Reading | undefined): string | null => {
  if (p === undefined || p.hand) return null;
  const label = p.typed ?? p.form?.label ?? null;
  return kindOfLabel(label) === "number" ? label : null;
};

const newItem = (p: Reading | undefined): boolean =>
  p !== undefined && p.fresh && !p.hand && p.typed !== null;

/**
 * A cell's paragraphs, `now`, each with the base paragraph it is paired with in `was`, undefined for a new one, read
 * with their typed numbers.
 */
export function numberedParts(
  now: readonly Written[],
  was: readonly (Written | undefined)[],
): NumberedPart[] {
  const parts = now.map(({ tokens, form }, n): Reading => {
    const own = was[n];
    const { typed } = typedOf(tokens, form);
    const hand = typed !== null && own !== undefined && typedOf(own.tokens, own.form).typed !== null;
    return { tokens, form, typed, fresh: own === undefined, hand };
  });
  spread(parts);
  return parts.map((p, n): NumberedPart => {
    const words = { tokens: p.tokens, form: p.form, typed: null };
    if (p.typed === null || p.hand) return words;
    const [above, below] = [parts[n - 1], parts[n + 1]];
    const beside =
      newItem(above) ||
      newItem(below) ||
      goOn(numberOf(above), p.typed) ||
      goOn(p.typed, numberOf(below));
    if (!p.fresh && !beside) return words;
    return {
      tokens: typedOf(p.tokens, p.form).tokens,
      form: { ...(p.form ?? {}), marker: { m: "item", level: 1 } },
      typed: p.typed,
    };
  });
}

/** An item's words with its typed number before them again, as its line writes it. */
export function withNumber(
  typed: string | null,
  tokens: readonly InlineToken[],
): readonly InlineToken[] {
  if (typed === null) return tokens;
  const [first, ...rest] = tokens;
  return first?.t === "text" && first.marks.length === 0 && first.look === undefined
    ? [{ ...first, text: `${typed} ${first.text}` }, ...rest]
    : [{ t: "text", text: `${typed} `, marks: [] }, ...tokens];
}
