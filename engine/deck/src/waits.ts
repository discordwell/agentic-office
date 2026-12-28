// A deletion that waits: what it takes out of the file that another line takes elsewhere (a paragraph moved out of a
// box, a row moved to another table) goes only with that line, as does a colour set on a cell of a row moving, and a
// paragraph's move or level with its words' edit, whose words they expect. A line the save does not write holds the
// anchors of the base's words on it: a refused line names them (Problem.holds), a refused change carries them
// (Change.carries, or a paragraph's move its `move`). A change that waits for one held is not written (send.ts holds
// it before each call), so the words stay where they were.
import { allPieces, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { At, Change, Problem } from "./change.ts";
import type { Sent } from "./send.ts";

/** Every anchor on the lines of these pieces: theirs, their members', paragraphs' and cells'. */
export const anchorsUnder = (ps: readonly PieceNode[]): string[] =>
  allPieces(ps)
    .flatMap((p) => [
      p.anchor,
      ...p.paras.map((x) => x.anchor),
      ...p.rows.flatMap((r) => r.cells.map((x) => x.anchor)),
    ])
    .flatMap((a) => (a === null ? [] : [a]));

/** Every anchor on a slide's lines: its pieces', and its notes' paragraphs. */
export const unitsOf = (doc: SlideDoc): string[] => [
  ...anchorsUnder(doc.pieces),
  ...(doc.notes?.paras ?? []).flatMap((x) => (x.anchor === null ? [] : [x.anchor])),
];

/** Each anchor a line not written holds, with that line. */
export type Holds = ReadonlyMap<string, At>;

/** The anchors the lines a diff refused hold. */
export const heldBy = (problems: readonly Problem[]): Holds =>
  new Map(problems.flatMap((p) => (p.holds ?? []).map((a) => [a, p.at] as const)));

/** The anchors a change the engine refused holds: those it carries, and a paragraph's move those it moves. */
export const carriedBy = (c: Change): readonly string[] => [
  ...(c.carries ?? []),
  ...(c.tool === "deck.bullets" && Array.isArray(c.op.move) ? (c.op.move as string[]) : []),
];

/** `holds` and what the changes left out of a pass carry, each held by its change's line. */
export const andCarried = (holds: Holds, out: Iterable<Change>): Holds =>
  new Map([...holds, ...[...out].flatMap((c) => carriedBy(c).map((a): [string, At] => [a, c.at]))]);

const where = (at: At): string => `${at.file}${at.line === null ? "" : ` line ${at.line}`}`;

/** Why a deletion, or a moving cell's colour, is not written while the lines that take `held` of it are not. */
function whyHeld(c: Change, held: readonly string[], holds: Holds): string {
  if (c.tool === "deck.bullets") {
    const at = holds.get(held[0] ?? "");
    const not = "move" in c.op ? "it does not move either" : "its level is not set either";
    return at?.file === c.at.file && at.line === c.at.line
      ? `its words on this line are not written, so ${not}: fix them, then save again`
      : `${at === undefined ? "the line" : `the line on ${where(at)}`} that holds its words is not written, so ${not}: fix that line, then save again`;
  }
  if (c.tool === "deck.style") {
    const at = holds.get(held[0] ?? "");
    const line = at === undefined ? "the row's line" : `the row's line on ${where(at)}`;
    return `${line}, which moves {${held[0] ?? ""}} here, is not written, so its colour is not set either: fix that line, then save again`;
  }
  if ("colorCell" in c.op) return "the cell's words are not written, so its colours stay too: fix that line, then save again";
  if (c.tool === "deck.slides" && "delete" in c.op) {
    const at = holds.get(held[0] ?? "");
    const line = at === undefined ? "another file" : where(at);
    return held[0] === c.op.delete
      ? `the slide written in its file, ${line}, is not written, so this one stays: make that line right, then save again`
      : `{${held[0] ?? ""}} of this slide stands on ${line}, which is not written, so the slide stays and its file is back: do as that line's refusal says, then delete this file again`;
  }
  if ("deleteRow" in c.op) {
    const at = holds.get(held[0] ?? "");
    const line =
      at === undefined ? "the row's line" : `the row's line on ${where(at)}, where it moves,`;
    return `${line} is not written, so the row stays here and its line is back: fix that line, then delete this one again`;
  }
  const at = holds.get(c.anchors[0] ?? "");
  if (held.includes(c.anchors[0] ?? "") && at !== undefined)
    return at.file === c.at.file
      ? `the line written in its place, ${where(at)}, is not written, so this one stays and its line is back`
      : `the line on ${where(at)} that holds its words is not written, so this one stays and its line is back`;
  const [is, it, line] =
    held.length === 1 ? ["is", "it", "that line is"] : ["are", "them", "those lines are"];
  const names = held.map((a) => `{${a}}`).join(" and ");
  return `${names}, moved out of it, ${is} not written, so the piece stays and holds ${it}: once ${line} written, a save deletes this one`;
}

/** The changes but the deletions that wait for an anchor `holds` holds; each of those with why it is not written. */
export function waited(
  changes: readonly Change[],
  holds: Holds,
): { readonly sent: Change[]; readonly held: { readonly change: Change; readonly why: string }[] } {
  const sent: Change[] = [];
  const held: { change: Change; why: string }[] = [];
  for (const c of changes) {
    const by = (c.waits ?? []).filter((a) => holds.has(a));
    if (by.length === 0) sent.push(c);
    else held.push({ change: c, why: whyHeld(c, by, holds) });
  }
  return { sent, held };
}

/** The deletions a pass wrote that wait for what a change it refused carries: written before that change was sent. */
export const writtenEarly = (sent: Sent): Change[] =>
  waited(
    sent.written,
    andCarried(
      new Map(),
      sent.refused.map((r) => r.change),
    ),
  ).held.map((h) => h.change);
