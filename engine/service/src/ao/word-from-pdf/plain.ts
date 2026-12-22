// A line of a Word file made from a PDF whose marks (bold, italic, raised or lowered words) the save could not write:
// it is written plain, so that a mark never costs the file, and the receipt names it. The save names the word it
// failed on, and every line that holds it is taken for the one. A table's cells are never refused for their marks.
import type { InlineToken } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import { plainText } from "./text.ts";
import type { WordBlock } from "./types.ts";

const REFUSED = /\(the marks of "([^"]*)"\)/gu;
const wordsIn = (text: string): string[] => foldMap(text).folded.split(/\s+/u);

export interface Plain {
  readonly blocks: readonly WordBlock[];
  /** The words of each line now plain, with its page. */
  readonly lines: readonly { readonly page: number; readonly text: string }[];
}

/** The blocks with the marks out of each line that holds a word `refusal` names; null where that changes none. */
export function withoutMarks(blocks: readonly WordBlock[], refusal: string): Plain | null {
  const named = new Set([...refusal.matchAll(REFUSED)].map((m) => m[1] ?? ""));
  const lines: { page: number; text: string }[] = [];
  const plain = (text: readonly InlineToken[], page: number): readonly InlineToken[] => {
    const words = plainText(text);
    const marked = text.some((t) => t.t === "text" && t.marks.length > 0);
    if (!marked || !wordsIn(words).some((w) => named.has(w))) return text;
    lines.push({ page, text: words });
    return [{ t: "text", text: words, marks: [] }];
  };
  const out = blocks.map((b): WordBlock => ("text" in b ? { ...b, text: plain(b.text, b.page) } : b));
  return lines.length === 0 ? null : { blocks: out, lines };
}

const quoted = ({ page, text }: Plain["lines"][number]): string =>
  `"${text.length > 80 ? `${text.slice(0, 79).trimEnd()}…` : text}" on page ${page}`;

/** The receipt's line for them, or none. */
export const plainSaid = (lines: Plain["lines"]): string[] =>
  lines.length === 0
    ? []
    : [
        `Set plain, their bold, italic, raised or lowered words not marked, since the save could not write the marks: ${lines.map(quoted).join("; ")}. The words are all there: mark them as the PDF does.`,
      ];
