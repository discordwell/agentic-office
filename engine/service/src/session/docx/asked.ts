// The applied receipt's evidence of a text edit and of a format (receipt.ts): the block's text before and after, and
// which of the matches of the quoted words the op took.
import type { AskedChange } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, DocOp, FormatOp, OpId } from "@agentic-office/types";
import { wordCounts } from "../../core/card/index.ts";
import type { Shown } from "../../core/checks/index.ts";

export function count(hay: string, needle: string): number {
  if (needle === "") return 0;
  let n = 0;
  for (let at = hay.indexOf(needle); at !== -1; at = hay.indexOf(needle, at + 1)) n++;
  return n;
}

/** A text edit: the block's text before and after, and which of the matches it took. */
export function replaceAsked(
  op: Extract<DocOp, { op: "replace_text" }>,
  id: OpId,
  before: ReadonlyMap<AnchorId, Shown>,
  after: ReadonlyMap<AnchorId, Shown>,
  held: AskedChange["evidence"]["kept"],
): AskedChange {
  const was = before.get(op.anchor)?.text ?? "";
  const of =
    op.exact === true
      ? count(was, op.expect)
      : count(foldMap(was).folded, foldMap(op.expect).folded);
  const w = wordCounts(op.expect, op.replace);
  return {
    op: id,
    kind: op.op,
    anchors: [op.anchor],
    evidence: {
      before: was,
      after: after.get(op.anchor)?.text ?? "",
      matched: { occurrence: op.occurrence ?? 1, of: Math.max(1, of) },
      landedAs: { insertedWords: w.inserted, deletedWords: w.deleted },
      kept: held,
    },
  };
}

/** A format leaves the block's text as it was: its evidence is the text and, for a run format, the match. */
export function formatAsked(
  op: FormatOp,
  id: OpId,
  before: ReadonlyMap<AnchorId, Shown>,
): AskedChange {
  const was = before.get(op.anchor)?.text ?? "";
  const expect = op.op === "format_runs" ? op.expect : undefined;
  const of =
    op.op !== "format_runs" || expect === undefined
      ? 0
      : op.exact === true
        ? count(was, expect)
        : count(foldMap(was).folded, foldMap(expect).folded);
  return {
    op: id,
    kind: op.op,
    anchors: [op.anchor],
    evidence: {
      before: was,
      after: was,
      matched: of === 0 || op.op !== "format_runs" ? null : { occurrence: op.occurrence ?? 1, of },
      landedAs: { insertedWords: 0, deletedWords: 0 },
      kept: [],
    },
  };
}
