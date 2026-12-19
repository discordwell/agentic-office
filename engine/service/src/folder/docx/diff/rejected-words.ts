// A new comment that quotes words a reject of the same save takes out of its line: written before the reviews (plan
// cut.ts), it would be left on no words once the reject takes its insertion away. It is refused, naming the words the
// reject puts back, on which a comment of the same save is written after the reviews (plan/restored.ts).
import type { TextBlock } from "@agentic-office/contracts";
import type { DocOp, RevisionKey } from "@agentic-office/types";

/** The keys of the changes these operations reject. */
export const rejectedKeys = (ops: readonly DocOp[]): Set<RevisionKey> =>
  new Set(
    ops.flatMap((op) =>
      op.op === "review_revisions" && op.choice === "reject" && op.select.by === "keys" ? op.select.keys : [],
    ),
  );

/** The places `words` stands in `text`, by offset; none for no words. */
export function placesOf(text: string, words: string): number[] {
  const out: number[] = [];
  for (let i = text.indexOf(words); i >= 0 && words !== ""; i = text.indexOf(words, i + 1)) out.push(i);
  return out;
}

/**
 * Why a new comment on `quote` under the line of `b` cannot be written beside the save's rejects (`rejected`, by key):
 * every place the line shows it is inside an insertion they take out. null when it can.
 */
export function quotesRejected(
  b: TextBlock,
  rejected: ReadonlySet<RevisionKey>,
  quote: string,
  expect: string,
): string | null {
  const out = b.pending.flatMap((p) =>
    p.kind === "insertion" && rejected.has(p.key) && p.at !== undefined
      ? [{ from: p.at, to: p.at + p.text.length }]
      : [],
  );
  const at = placesOf(b.text, expect);
  if (out.length === 0 || at.length === 0) return null;
  if (!at.every((i) => out.some((s) => i >= s.from && i + expect.length <= s.to))) return null;
  const back = b.pending.flatMap((p) =>
    p.kind === "deletion" && rejected.has(p.key) && p.text.trim() !== "" ? [`"${p.text}"`] : [],
  );
  return `A comment quotes words of the line just above it, and the reject of this save takes "${quote}" out of that line, which would leave the comment on no words: comment on words the line holds after the reject${back.length === 0 ? ", as those beside them" : `, as ${back.join(" or ")}, which it puts back`}.`;
}
