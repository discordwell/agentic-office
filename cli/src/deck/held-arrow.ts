// A connector's line against the file read back after a save: it joins the pieces its line names, by the sides it gives,
// with the arrowheads of its first word, and the words written on its line stand in a text box the save made.
import { arrowOf, type ArrowEnd, type PieceNode } from "@agentic-office/service/ao/deck";

/** Whether an end is the one a line writes: a new piece's, named by its words, is read as whichever the file has. */
const sameEnd = (mine: ArrowEnd | null, now: ArrowEnd | null): boolean =>
  mine === null ||
  (now !== null &&
    (mine.anchor === null || mine.anchor === now.anchor) &&
    (mine.side === null || now.side === null || mine.side === now.side));

const plain = (s: string): string => s.replace(/[⍽\s]+/gu, " ").trim();

/** What the file holds in place of a connector's line, `made` the pieces new in it; undefined where it holds the line. */
export function arrowUnheld(mine: PieceNode, now: PieceNode, made: readonly PieceNode[]): string | undefined {
  const [is, was] = [arrowOf(mine.label), arrowOf(now.label)];
  if (is !== null && (was === null || was.kind !== is.kind || !sameEnd(is.from, was.from) || !sameEnd(is.to, was.to)))
    return now.label;
  const words = plain(mine.text ?? "");
  return words === "" || made.some((p) => plain(p.text ?? p.paras[0]?.text ?? "") === words) ? undefined : "no words beside it";
}
