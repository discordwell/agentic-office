// A paragraph's words as a save finds them: whether a line of its piece held them before, and the paragraph as it would
// lie with other words.
import { oneLine } from "@agentic-office/service/ao/deck";
import type { ParagraphModel, TextBody } from "@agentic-office/service/core/pml";

/** Whether a paragraph's words stand on one of the piece's lines before the save. */
export const heldBefore = (text: string, lines: readonly string[]): boolean => {
  const words = oneLine(text);
  return lines.some((l) => l === words || l.endsWith(` ${words}`));
};

/** Paragraph i of `text` with its runs as one run of `words`, in its first run's look. */
export function withWords(text: TextBody, i: number, words: string): TextBody {
  const para = text.paragraphs[i];
  const first = para?.runs.find((r) => r.kind === "text");
  if (para === undefined || first === undefined) return text;
  const one: ParagraphModel = { ...para, runs: [{ ...first, text: words }] };
  return { ...text, paragraphs: text.paragraphs.map((x, k) => (k === i ? one : x)) };
}
