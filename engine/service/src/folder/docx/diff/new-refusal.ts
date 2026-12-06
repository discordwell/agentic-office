// A refused new line's problems, each with the line to write: its words without links or objects, kept marked; none
// when no words are left, since a line of only its tag writes nothing.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderProblem } from "@agentic-office/contracts/folder";
import { FACTS } from "./block.ts";
import { blockText, type BlockLine } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";

const unlinked = (ts: readonly InlineToken[]): InlineToken[] =>
  ts.flatMap((t) => (t.t === "link" ? unlinked(t.children) : t.t === "atom" ? [] : [t]));

/** `plain`: the line has no kind a document line can copy, so the line to write is its words alone. */
export function refusedNew(
  line: BlockLine,
  refused: readonly Refusal[],
  plain: boolean,
): FolderProblem[] {
  const text = unlinked(line.text);
  const written = {
    meta: line.meta.filter((m) => !FACTS.has(m)),
    marker: line.marker,
    label: null,
  };
  const words = text.some((t) => t.t !== "text" || t.text.trim() !== "");
  const instead = !words
    ? null
    : blockText(null, { ...(plain ? { meta: [], marker: null, label: null } : written), text });
  return refused.map((r) => problem(r, line.at, blockText(null, line), instead));
}
