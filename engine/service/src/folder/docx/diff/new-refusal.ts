// A new line's problems, and a refused new line's, each with the line to write: its words without links or objects,
// kept marked; none when no words are left, since a line of only its tag writes nothing.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderProblem } from "@agentic-office/contracts/folder";
import { FACTS } from "./block.ts";
import type { Makes } from "./copies.ts";
import { blockText, type BlockLine } from "./line.ts";
import { atomRefusal, problem, readOnly, type Refusal } from "./problems.ts";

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

/** The problems of one new text line, before its `like` is known; `copies`: the tokens the save makes. */
export function newProblems(line: BlockLine, copies: Makes): Refusal[] {
  const out: Refusal[] = [];
  if (line.meta.some((m) => FACTS.has(m)))
    out.push(
      readOnly(
        "A fact in [ ] belongs to a line ao wrote; write the new line without [all hidden] or [other formatting].",
      ),
    );
  const atoms = line.text.flatMap((t) => (t.t === "atom" ? [t.token] : []));
  const atom = atomRefusal(
    [],
    atoms.filter((a) => !copies.has(a)),
  );
  if (atom !== null) out.push(atom);
  if (!copies.links && line.text.some((t) => t.t === "link"))
    out.push({
      code: "not_expressible",
      capability: "format_change",
      said: "A new line cannot carry a link yet: write its words plain, and say in your reply that the link is not added.",
    });
  return out;
}
