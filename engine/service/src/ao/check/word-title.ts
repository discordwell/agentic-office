// The title a Word file begins with, a line in the style Title over all others, and a file in the look of one that has
// none: it begins with what stands under the title there. A person who opens it sees a text of no name.
import type { OpenDocument } from "@agentic-office/contracts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";

const worded = (r: WordRead): TextPara[] => r.paras.filter((p) => /\p{L}/u.test(p.said) && !p.cell);
const styled = (p: TextPara | undefined): boolean => /^title$/iu.test(p?.body?.style ?? "");

/** The words of the title a file begins with; null where its first line is none. */
export function titleOf(doc: OpenDocument): string | null {
  const [first] = worded(wordRead(doc));
  return styled(first) ? (first?.said.trim() ?? null) : null;
}
