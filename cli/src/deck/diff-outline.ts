// A shape's or a line's `outline 3 pt accent2`: its width and colour, set on its line where it is shown or typed on one
// that shows none, its dashes and arrowheads kept; `no outline` takes it off. A line typed again without the fact keeps it,
// as the shapes that show one are seen by it alone. Beside it `anchored middle`, where the piece's words stand in its
// height, kept too on a line typed again without it.
import { anchoredAsked, isAnchored, isOutline, outlineAsked, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { colourOf } from "./diff-colours.ts";

interface Target {
  readonly anchor: string;
  readonly expect: string;
  readonly slide: string;
}

const outlineOn = (p: PieceNode): string | undefined => p.facts.find(isOutline);

/** The outline a piece's line newly gives it, and the place of its words in its height. */
export const boxLooks = (at: At, t: Target, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] => [
  ...outlineChanges(at, t, base, now, problems),
  ...anchoredChanges(at, t, base, now),
];

function anchoredChanges(at: At, t: Target, base: PieceNode, now: PieceNode): Change[] {
  const [was, is] = [base, now].map((p) => p.facts.find(isAnchored));
  const anchored = is === undefined || is === was ? null : anchoredAsked(is);
  if (anchored === null) return [];
  const op = { set: { anchored }, targets: [{ anchor: t.anchor, expect: t.expect }], departure: true };
  const where = anchored === "middle" ? "in the middle of its height" : `at its ${anchored}`;
  return [change(at, `{${t.anchor}} words ${where}`, "deck.style", op, [t.anchor], t.slide)];
}

function outlineChanges(at: At, t: Target, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  const is = outlineOn(now);
  if (is === undefined || is === outlineOn(base)) return [];
  const o = outlineAsked(is);
  const color = o === null || o === "none" ? null : colourOf(o.color);
  if (o === null || (o !== "none" && (color === null || o.pt <= 0))) {
    problems.push({ at, why: `${q(is)} is no outline a save writes: write \`outline 2 pt accent2\`, the colour a theme colour or six hex digits, or \`no outline\`` });
    return [];
  }
  const outline = o === "none" ? null : { pt: o.pt, color };
  const what = `{${t.anchor}} ${o === "none" ? "drawn with no outline" : `outline set to ${o.pt} pt ${color ?? ""}`}`;
  const op = { set: { outline }, targets: [{ anchor: t.anchor, expect: t.expect }], departure: true };
  return [change(at, what, "deck.style", op, [t.anchor], t.slide)];
}
