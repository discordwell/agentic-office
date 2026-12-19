// A new line written in place of what the same save deletes: of a piece, a new piece whose box meets the old one's,
// that has no box, or that holds words of a paragraph of it, or a placeholder's line of its name; of a paragraph, a
// new line that holds its words. Neither is written without the other: a new piece refused as the save reads the
// folder keeps the old piece (heldBack); else the deletion waits for the line (waits.ts), whose add carries the old
// anchor and whose refusal holds it. Words compare without their marks.
import { matchText } from "@agentic-office/contracts/marks";
import { allPieces, type InchBox, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { isDeletion, type Change, type Problem } from "./change.ts";
import { COMES } from "./new-slide.ts";

const meets = (a: InchBox, b: InchBox): boolean =>
  a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

/** A text's words without their marks; "" for none. */
const plain = (t: string | null): string => (t === null ? "" : matchText(t).trim());

const wordsOf = (p: PieceNode): string[] =>
  [p.text, ...p.paras.map((x) => x.text)].map(plain).filter((t) => t !== "");

/** Whether new line `n` is written in place of base piece `old`. */
function replaces(old: PieceNode, n: PieceNode): boolean {
  // A slide's number, date or footer written with no anchor is its own already (placeholders.ts comesBack).
  if (n.kind === "placeholder") return !COMES.has(n.label) && nameOf(old) === n.label;
  if (old.box !== null && (n.box === null || meets(n.box, old.box))) return true;
  const had = new Set(wordsOf(old));
  return wordsOf(n).some((t) => had.has(t));
}

/**
 * The deletions but those of a piece a new piece the save refused as it read the folder is written in place of:
 * neither is written, so the slide keeps the old piece until the new one is right.
 */
export function heldBack(
  file: string,
  base: SlideDoc,
  gone: readonly Change[],
  refused: readonly PieceNode[],
  problems: Problem[],
): Change[] {
  return gone.filter((d) => {
    const old = base.pieces.find((p) => p.anchor !== null && p.anchor === d.anchors[0]);
    const by = old === undefined ? undefined : refused.find((n) => replaces(old, n));
    if (old === undefined || by === undefined) return true;
    problems.push({
      at: { file, line: by.line },
      why: `{${old.anchor ?? ""}} ${old.label}, deleted, is not deleted either, since the ${by.label.split(" · ")[0] ?? ""} written in its place is not written: it is back`,
    });
    return false;
  });
}

/**
 * A slide's changes with each deletion of a piece a new line of `news` is written in place of waiting for that line:
 * the line's add carries the piece's anchor, and the line's refusals among `problems` from index `from` hold it.
 */
export function waitingForNew(
  file: string,
  base: SlideDoc,
  news: readonly PieceNode[],
  changes: readonly Change[],
  problems: Problem[],
  from: number,
): Change[] {
  const deleted = new Set(changes.flatMap((c) => (c.tool === "doc.delete" ? c.anchors : [])));
  const by = new Map<number, string[]>();
  const add = (n: PieceNode, a: string): void => void by.set(n.line, [...(by.get(n.line) ?? []), a]);
  for (const n of news) {
    for (const old of base.pieces)
      if (old.anchor !== null && deleted.has(old.anchor) && replaces(old, n)) add(n, old.anchor);
    const words = new Set(wordsOf(n));
    for (const x of allPieces(base.pieces).flatMap((p) => p.paras))
      if (x.anchor !== null && deleted.has(x.anchor) && words.has(plain(x.text))) add(n, x.anchor);
  }
  if (by.size === 0) return [...changes];
  const replaced = new Set([...by.values()].flat());
  const of = (at: Change["at"]): string[] | undefined =>
    at.file === file && at.line !== null ? by.get(at.line) : undefined;
  const refused = problems.splice(from);
  for (const q of refused) {
    const held = of(q.at);
    problems.push(held === undefined ? q : { ...q, holds: [...(q.holds ?? []), ...held] });
  }
  return changes.map((c) => {
    const own = c.anchors[0] ?? "";
    // A deletion's line is the base's: the number of no line of the agent's.
    if (isDeletion(c))
      return c.tool === "doc.delete" && replaced.has(own) ? { ...c, waits: [...(c.waits ?? []), own] } : c;
    // A new piece's follow-ups (its facts once it is made) carry nothing: its add holds its words.
    const carried = c.after === null ? of(c.at) : undefined;
    return carried === undefined ? c : { ...c, carries: [...(c.carries ?? []), ...carried] };
  });
}
